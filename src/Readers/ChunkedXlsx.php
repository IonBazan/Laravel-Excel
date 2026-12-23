<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Readers;

use PhpOffice\PhpSpreadsheet\Reader\Xlsx;
use PhpOffice\PhpSpreadsheet\Shared\File;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use ZipArchive;

/**
 * Reads a chunk from the parts that XlsxSplitter added to the file, instead of
 * parsing the whole sheet. Without parts it behaves like the regular reader.
 */
class ChunkedXlsx extends Xlsx
{
    private string $folder = '';

    /**
     * @var array<array-key, string>
     */
    private array $sheetPaths = [];

    private ?string $stringsPath = null;

    /**
     * @var array<string, list<string>>
     */
    private array $parts = [];

    /**
     * Zip entries are looked up without regard to case, and may be referred to with
     * a leading slash or parent directories.
     */
    public static function normalizePath(string $path): string
    {
        return strtolower(File::realpath(preg_replace('/^\.\//', '', $path), true));
    }

    /**
     * @param  array<array-key, string>  $sheetPaths  Path of each split sheet, by sheet name
     */
    public function useParts(string $folder, array $sheetPaths, ?string $stringsPath): void
    {
        $this->folder      = $folder;
        $this->sheetPaths  = $sheetPaths;
        $this->stringsPath = $stringsPath;
    }

    public function loadChunk(string $filename, string $sheetName, int $startRow): Spreadsheet
    {
        $index = 0;
        foreach ($this->sheetPaths as $name => $path) {
            $sheet = $this->folder . '/' . $index++;

            if ((string) $name !== $sheetName) {
                $this->parts[self::normalizePath($path)] = [$sheet . '/head.xml', $sheet . '/tail.xml'];

                continue;
            }

            $this->parts[self::normalizePath($path)] = [
                $sheet . '/head.xml',
                $sheet . '/heading.xml',
                $sheet . '/' . $startRow . '.xml',
                $sheet . '/tail.xml',
            ];

            if ($this->stringsPath !== null) {
                $this->parts[self::normalizePath($this->stringsPath)] = [
                    $sheet . '/strings-head.xml',
                    $sheet . '/' . $startRow . '-strings.xml',
                    $sheet . '/strings-tail.xml',
                ];
            }
        }

        try {
            return $this->load($filename);
        } finally {
            $this->parts = [];
        }
    }

    public function getMaxLength(): int
    {
        return $this->maxLength;
    }

    protected function getFromZipArchive(ZipArchive $archive, string $fileName = ''): string
    {
        $parts = $this->parts[self::normalizePath($fileName)] ?? null;

        // Uploading the split file to a remote disk can fail without an exception,
        // the original parts are still complete in that case.
        if ($parts === null || $archive->locateName($this->folder . '/0/head.xml') === false) {
            return parent::getFromZipArchive($archive, $fileName);
        }

        return implode('', array_map(fn (string $part): string => parent::getFromZipArchive($archive, $part), $parts));
    }
}
