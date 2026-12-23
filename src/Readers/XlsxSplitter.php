<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Readers;

use DOMDocument;
use DOMElement;
use ErrorException;
use Illuminate\Support\Str;
use Maatwebsite\Excel\Files\RemoteTemporaryFile;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Files\TemporaryFileFactory;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Reader\Exception;
use PhpOffice\PhpSpreadsheet\Reader\Xlsx\Namespaces;
use SimpleXMLElement;
use XMLReader;
use ZipArchive;

/**
 * Streams the sheets of an XLSX file once and adds the rows and shared strings of
 * each chunk to that file as separate parts, so that reading a chunk doesn't need
 * to parse the rows of all other chunks.
 *
 * @phpstan-type ChunkedSheet array{headingRow: int, startRow: int, endRow: int}
 */
class XlsxSplitter
{
    /**
     * Strings and shared formulas are repeated in every chunk that uses them. A small
     * file can make that grow out of proportion, so limit it relative to the source.
     */
    private const int MAX_GROWTH = 5;

    /**
     * Can have an element per row, and is not used when only reading data.
     */
    private const array STYLE_ELEMENTS = ['conditionalFormatting', 'dataValidations', 'hyperlinks', 'mergeCells'];

    /**
     * @var resource
     */
    private $partsStream;

    /**
     * @var resource
     */
    private $stringsStream;

    /**
     * Offsets of the shared strings in the strings stream, 8 bytes each to
     * keep memory usage low for files with millions of strings.
     */
    private string $stringOffsets = '';

    /**
     * @var list<array{name: string, offset: int, length: int}>
     */
    private array $parts = [];

    /**
     * First cell of each shared formula in the current sheet, by the ID of the formula.
     *
     * @var array<array-key, array{row: int, xml: string}>
     */
    private array $sharedFormulas = [];

    private int $partsSize = 0;

    private int $maxPartsSize = 0;

    public function __construct(
        private readonly TemporaryFileFactory $temporaryFileFactory,
    ) {
    }

    /**
     * Leaves the file and the reader as they are when the file has something that
     * can't be split, every chunk is then read from the whole file.
     *
     * @param  array<array-key, ChunkedSheet>  $sheets  By sheet name
     */
    public function split(ChunkedXlsx $reader, TemporaryFile $file, array $sheets, int $chunkSize): bool
    {
        $partsFile   = $this->temporaryFileFactory->makeLocal();
        $stringsFile = $this->temporaryFileFactory->makeLocal();

        $this->partsStream   = fopen($partsFile->getLocalPath(), 'wb');
        $this->stringsStream = fopen($stringsFile->getLocalPath(), 'w+b');

        $previousErrorHandling = libxml_use_internal_errors(true);
        libxml_clear_errors();

        try {
            $this->splitFile($reader, $file->getLocalPath(), $partsFile->getLocalPath(), $sheets, $chunkSize);
        } catch (Exception|ErrorException) {
            // Laravel turns warnings, for example about a damaged zip entry, into an ErrorException.
            return false;
        } finally {
            libxml_clear_errors();
            libxml_use_internal_errors($previousErrorHandling);

            fclose($this->partsStream);
            fclose($this->stringsStream);
            $partsFile->delete();
            $stringsFile->delete();
        }

        if ($file instanceof RemoteTemporaryFile) {
            $file->updateRemote();
        }

        return true;
    }

    /**
     * @param  array<array-key, ChunkedSheet>  $sheets
     *
     * @throws Exception
     */
    private function splitFile(ChunkedXlsx $reader, string $path, string $partsPath, array $sheets, int $chunkSize): void
    {
        $zip = new ZipArchive;
        if ($zip->open($path) !== true) {
            throw new Exception('Not a zip archive.');
        }

        [$sheetPaths, $stringsPath] = $this->findPaths($zip, $reader->getLoadSheetsOnly());

        if (array_diff_key($sheets, $sheetPaths) !== []) {
            throw new Exception('Sheet not found.');
        }

        $entries = [];
        foreach (array_filter([...array_values($sheetPaths), $stringsPath]) as $entry) {
            $entries[$entry] = $this->findEntry($zip, $entry, $reader->getMaxLength());
        }

        if ($stringsPath !== null) {
            $this->indexStrings($path, $entries[$stringsPath]);
        }

        $folder = 'laravel-excel-' . Str::random(32);
        $index  = 0;
        foreach ($sheetPaths as $name => $sheetPath) {
            $this->splitSheet($path, $entries[$sheetPath], $folder . '/' . $index++, $sheets[$name] ?? null, $chunkSize, $reader->getReadDataOnly());
        }

        fflush($this->partsStream);

        foreach ($this->parts as $part) {
            $zip->addFile($partsPath, $part['name'], $part['offset'], $part['length']);
            // The default is the slowest level, which takes longer than the rest of the split.
            $zip->setCompressionName($part['name'], ZipArchive::CM_DEFLATE, 1);
        }

        if (!@$zip->close()) {
            throw new Exception('Parts could not be added.');
        }

        $reader->useParts($folder, $sheetPaths, $stringsPath);
    }

    /**
     * @param  string[]|null  $loadSheetsOnly
     * @return array{array<array-key, string>, ?string}
     *
     * @throws Exception
     */
    private function findPaths(ZipArchive $zip, ?array $loadSheetsOnly): array
    {
        $workbookPath = null;
        foreach ($this->relationships($zip, '_rels/.rels') as $relationship) {
            if ((string) $relationship['Type'] === Namespaces::OFFICE_DOCUMENT) {
                $workbookPath = ltrim((string) $relationship['Target'], '/');
            }
        }

        if ($workbookPath === null) {
            throw new Exception('Workbook not found.');
        }

        $directory   = dirname($workbookPath);
        $worksheets  = [];
        $stringsPath = null;
        foreach ($this->relationships($zip, $directory . '/_rels/' . basename($workbookPath) . '.rels') as $relationship) {
            $target = (string) $relationship['Target'];
            $path   = str_starts_with($target, '/') ? substr($target, 1) : $directory . '/' . $target;

            if ((string) $relationship['Type'] === Namespaces::WORKSHEET) {
                if (!str_starts_with($path, $directory . '/')) {
                    throw new Exception('Sheet is outside of the workbook directory.');
                }

                $worksheets[(string) $relationship['Id']] = $path;
            } elseif ((string) $relationship['Type'] === Namespaces::SHARED_STRINGS) {
                $stringsPath ??= $path;
            }
        }

        $sheetPaths = [];
        foreach ($this->load($zip, $workbookPath)->children(Namespaces::MAIN)->sheets->sheet ?? [] as $sheet) {
            $name = (string) $sheet->attributes()['name'];
            $path = $worksheets[(string) $sheet->attributes(Namespaces::SCHEMA_OFFICE_DOCUMENT)['id']] ?? null;

            if ($path === null || ($loadSheetsOnly !== null && !in_array($name, $loadSheetsOnly, true))) {
                continue;
            }

            if (isset($sheetPaths[$name])) {
                throw new Exception('Sheet name is not unique.');
            }

            $sheetPaths[$name] = $path;
        }

        if (count(array_unique(array_map(ChunkedXlsx::normalizePath(...), $sheetPaths))) !== count($sheetPaths)) {
            throw new Exception('Sheets share the same part.');
        }

        return [$sheetPaths, $stringsPath];
    }

    /**
     * @return iterable<SimpleXMLElement>
     *
     * @throws Exception
     */
    private function relationships(ZipArchive $zip, string $path): iterable
    {
        foreach ($this->load($zip, $path)->children(Namespaces::RELATIONSHIPS)->Relationship as $relationship) {
            yield $relationship->attributes();
        }
    }

    /**
     * Only for the parts that the reader scanned when listing the worksheets.
     *
     * @throws Exception
     */
    private function load(ZipArchive $zip, string $path): SimpleXMLElement
    {
        $xml = simplexml_load_string((string) $zip->getFromName(ChunkedXlsx::normalizePath($path), 0, ZipArchive::FL_NOCASE));

        return $xml instanceof SimpleXMLElement ? $xml : throw new Exception($path . ' could not be read.');
    }

    /**
     * @throws Exception
     */
    private function findEntry(ZipArchive $zip, string $path, int $maxLength): string
    {
        $stat = $zip->statName(ChunkedXlsx::normalizePath($path), ZipArchive::FL_NOCASE);

        if ($stat === false || $stat['size'] > $maxLength) {
            throw new Exception($path . ' is missing or too large.');
        }

        if (preg_match('/\0|encoding\s*=\s*["\'](?!utf-8["\'])/i', (string) $zip->getFromName($stat['name'], 200)) === 1) {
            throw new Exception($path . ' is not encoded as UTF-8.');
        }

        $this->maxPartsSize += $stat['size'] * self::MAX_GROWTH;

        return $stat['name'];
    }

    /**
     * Opens a part at its root element. External entities are not loaded, and a part
     * with a document type is left to the reader, which refuses it.
     *
     * @throws Exception
     */
    private function open(string $path, string $entry): XMLReader
    {
        $xml = new XMLReader;

        if (!$xml->open('zip://' . $path . '#' . $entry)) {
            throw new Exception($entry . ' could not be opened.');
        }

        while ($xml->read() && $xml->nodeType !== XMLReader::ELEMENT) {
            if ($xml->nodeType === XMLReader::DOC_TYPE) {
                throw new Exception($entry . ' has a document type.');
            }
        }

        if ($xml->namespaceURI !== Namespaces::MAIN) {
            throw new Exception($entry . ' has an unsupported namespace.');
        }

        return $xml;
    }

    /**
     * @throws Exception
     */
    private function close(XMLReader $xml): void
    {
        $xml->close();

        if (libxml_get_last_error() !== false) {
            throw new Exception('Invalid XML.');
        }
    }

    /**
     * @throws Exception
     */
    private function indexStrings(string $path, string $entry): void
    {
        $xml    = $this->open($path, $entry);
        $offset = 0;

        for ($found = $xml->read(); $found && $xml->depth > 0; $found = $xml->next()) {
            if ($this->isElement($xml, 'si')) {
                $this->stringOffsets .= pack('J', $offset);
                $offset += $this->write($this->stringsStream, $this->withoutNamespace('si', $xml->readOuterXml()));
            }
        }

        $this->stringOffsets .= pack('J', $offset);
        $this->close($xml);
    }

    /**
     * @param  ChunkedSheet|null  $sheet
     *
     * @throws Exception
     */
    private function splitSheet(string $path, string $entry, string $folder, ?array $sheet, int $chunkSize, bool $readDataOnly): void
    {
        $xml  = $this->open($path, $entry);
        $root = $xml->name;
        $head = '<' . $root;
        while ($xml->moveToNextAttribute()) {
            $head .= ' ' . $xml->name . '="' . $this->escape($xml->value) . '"';
        }
        $xml->moveToElement();
        $head .= '>';

        $tail           = null;
        $headingStrings = [];
        for ($found = $xml->read(); $found && $xml->depth > 0; $found = $xml->next()) {
            if ($xml->nodeType !== XMLReader::ELEMENT) {
                continue;
            }

            if ($this->isElement($xml, 'sheetData')) {
                if ($tail !== null) {
                    throw new Exception('Sheet has more than one list of rows.');
                }

                $head .= '<sheetData xmlns="' . Namespaces::MAIN . '">';
                $tail = '</sheetData>';

                if ($sheet !== null && !$xml->isEmptyElement) {
                    $headingStrings = $this->splitRows($xml, $folder, $sheet, $chunkSize);
                }
            } elseif (!$readDataOnly || !in_array($xml->localName, self::STYLE_ELEMENTS, true)) {
                if ($tail === null) {
                    $head .= $xml->readOuterXml();
                } else {
                    $tail .= $xml->readOuterXml();
                }
            }
        }

        $this->close($xml);

        if ($tail === null) {
            throw new Exception('Sheet has no list of rows.');
        }

        $this->addPart($folder . '/head.xml', $head);
        $this->addPart($folder . '/tail.xml', $tail . '</' . $root . '>');
        $this->addPart($folder . '/strings-head.xml', '<sst xmlns="' . Namespaces::MAIN . '">' . $this->readStrings($headingStrings));
        $this->addPart($folder . '/strings-tail.xml', '</sst>');
    }

    /**
     * @param  ChunkedSheet  $sheet
     * @return list<int> The shared strings used by the heading row
     *
     * @throws Exception
     */
    private function splitRows(XMLReader $xml, string $folder, array $sheet, int $chunkSize): array
    {
        ['headingRow' => $headingRow, 'startRow' => $startRow, 'endRow' => $endRow] = $sheet;

        // Every chunk continues with the strings of the heading row, so they have to be known first.
        if ($headingRow > $startRow) {
            throw new Exception('Heading row is below the first row.');
        }

        $this->sharedFormulas = [];

        $document       = new DOMDocument;
        $headingStrings = [];
        $strings        = [];
        $formulas       = [];
        $rows           = '';
        $chunk          = null;
        $previousRow    = 0;
        $position       = 0;
        $depth          = $xml->depth;

        for ($found = $xml->read(); $found && $xml->depth > $depth; $found = $xml->next()) {
            if (!$this->isElement($xml, 'row')) {
                continue;
            }

            $position++;
            $rowNumber = (int) $xml->getAttribute('r');

            if ($rowNumber <= $previousRow) {
                throw new Exception('Rows are not numbered in ascending order.');
            }

            $previousRow = $rowNumber;

            if ($rowNumber > $endRow) {
                continue;
            }

            $row = $xml->expand($document);
            if (!$row instanceof DOMElement) {
                throw new Exception('Row could not be read.');
            }

            if ($rowNumber === $headingRow) {
                $headingFormulas = [];
                $heading         = $this->prepareRow($row, $rowNumber, $position, $headingStrings, $headingFormulas);

                $this->addPart($folder . '/heading.xml', $this->definitionsAbove($rowNumber, $headingRow, $headingFormulas) . $heading);

                continue;
            }

            if ($rowNumber < $startRow) {
                // Not part of any chunk, but it can define a formula that is shared with one.
                $ignored = [];
                $this->prepareRow($row, $rowNumber, $position, $ignored, $ignored);

                continue;
            }

            $rowChunk = $rowNumber - ($rowNumber - $startRow) % $chunkSize;

            if ($rowChunk !== $chunk) {
                $this->addChunk($folder, $chunk, $this->definitionsAbove((int) $chunk, $headingRow, $formulas) . $rows, array_diff_key($strings, $headingStrings));

                $chunk    = $rowChunk;
                $rows     = '';
                $strings  = $headingStrings;
                $formulas = [];
            }

            $rows .= $this->prepareRow($row, $rowNumber, $position, $strings, $formulas);
        }

        $this->addChunk($folder, $chunk, $this->definitionsAbove((int) $chunk, $headingRow, $formulas) . $rows, array_diff_key($strings, $headingStrings));

        return array_keys($headingStrings);
    }

    /**
     * Points the cells to the shared strings of the chunk and keeps track of the
     * strings and shared formulas that are used.
     *
     * @param  array<int, int>  $strings  Index in the chunk, by index in the file
     * @param  array<string, true>  $formulas
     *
     * @throws Exception
     */
    private function prepareRow(DOMElement $row, int $rowNumber, int $position, array &$strings, array &$formulas): string
    {
        $column = 0;

        foreach ($row->childNodes as $cell) {
            if (!$cell instanceof DOMElement || $cell->localName !== 'c' || $cell->namespaceURI !== Namespaces::MAIN) {
                continue;
            }

            $column++;
            $coordinate = $cell->getAttribute('r');

            // The reader falls back to the position of the cell and row in the sheet.
            if ($coordinate === '' && $position === $rowNumber) {
                $coordinate = Coordinate::stringFromColumnIndex($column) . $rowNumber;
                $cell->setAttribute('r', $coordinate);
            }

            if (ltrim($coordinate, 'ABCDEFGHIJKLMNOPQRSTUVWXYZ') !== (string) $rowNumber) {
                throw new Exception('Cell does not belong to its row.');
            }

            $value   = null;
            $formula = null;
            foreach ($cell->childNodes as $child) {
                if ($child->localName === 'v') {
                    $value ??= $child;
                } elseif ($child instanceof DOMElement && $child->localName === 'f') {
                    $formula ??= $child;
                }
            }

            if ($value !== null && $value->textContent !== '' && $cell->getAttribute('t') === 's') {
                $string = (int) $value->textContent;

                if ($string < 0 || $string >= $this->stringCount()) {
                    throw new Exception('Shared string not found.');
                }

                $value->nodeValue = (string) ($strings[$string] ??= count($strings));
            }

            if ($formula instanceof DOMElement && strtolower($formula->getAttribute('t')) === 'shared') {
                $id            = $formula->getAttribute('si');
                $formulas[$id] = true;

                $this->sharedFormulas[$id] ??= [
                    'row' => $rowNumber,
                    'xml' => '<row r="' . $rowNumber . '"><c r="' . $coordinate . '">'
                        . '<f t="shared" si="' . $this->escape($id) . '">' . $this->escape($formula->textContent) . '</f></c></row>',
                ];
            }
        }

        return $this->withoutNamespace('row', (string) $row->ownerDocument?->saveXML($row));
    }

    /**
     * Cells that define the given shared formulas in a row above the chunk. The read filter
     * skips these cells, but the reader needs their formula. The heading row is always read.
     *
     * @param  array<string, true>  $formulas
     */
    private function definitionsAbove(int $rowNumber, int $headingRow, array $formulas): string
    {
        $definitions = '';
        foreach (array_intersect_key($this->sharedFormulas, $formulas) as $definition) {
            if ($definition['row'] < $rowNumber && $definition['row'] !== $headingRow) {
                $definitions .= $definition['xml'];
            }
        }

        return $definitions;
    }

    /**
     * @param  array<int, int>  $strings
     *
     * @throws Exception
     */
    private function addChunk(string $folder, ?int $startRow, string $rows, array $strings): void
    {
        if ($startRow === null) {
            return;
        }

        $this->addPart($folder . '/' . $startRow . '.xml', $rows);
        $this->addPart($folder . '/' . $startRow . '-strings.xml', $this->readStrings(array_keys($strings)));
    }

    /**
     * @throws Exception
     */
    private function addPart(string $name, string $contents): void
    {
        // Without a length ZipArchive would add everything up to the end of the file.
        if ($contents === '') {
            return;
        }

        if ($this->partsSize + strlen($contents) > $this->maxPartsSize) {
            throw new Exception('Parts are too large.');
        }

        $length        = $this->write($this->partsStream, $contents);
        $this->parts[] = ['name' => $name, 'offset' => $this->partsSize, 'length' => $length];
        $this->partsSize += $length;
    }

    /**
     * @param  resource  $stream
     *
     * @throws Exception
     */
    private function write($stream, string $contents): int
    {
        if (@fwrite($stream, $contents) !== strlen($contents)) {
            throw new Exception('Temporary file could not be written.');
        }

        return strlen($contents);
    }

    private function stringCount(): int
    {
        return max(0, intdiv(strlen($this->stringOffsets), 8) - 1);
    }

    /**
     * @param  list<int>  $strings
     */
    private function readStrings(array $strings): string
    {
        $contents = '';
        foreach ($strings as $string) {
            ['start' => $start, 'end' => $end] = unpack('Jstart/Jend', $this->stringOffsets, $string * 8);

            fseek($this->stringsStream, $start);
            $contents .= stream_get_contents($this->stringsStream, $end - $start);
        }

        return $contents;
    }

    private function isElement(XMLReader $xml, string $name): bool
    {
        return $xml->nodeType === XMLReader::ELEMENT && $xml->localName === $name && $xml->namespaceURI === Namespaces::MAIN;
    }

    /**
     * Rows and strings are added to an element that declares the same default namespace.
     */
    private function withoutNamespace(string $name, string $xml): string
    {
        $start = '<' . $name . ' xmlns="' . Namespaces::MAIN . '"';

        return str_starts_with($xml, $start) ? '<' . $name . substr($xml, strlen($start)) : $xml;
    }

    private function escape(string $value): string
    {
        return htmlspecialchars($value, ENT_XML1 | ENT_QUOTES);
    }
}
