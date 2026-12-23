<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Readers;

use Closure;
use Illuminate\Bus\PendingBatch;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\File;
use Illuminate\Support\Facades\Queue;
use Illuminate\Support\Facades\Schema;
use Iterator;
use Maatwebsite\Excel\Columns\Column;
use Maatwebsite\Excel\Columns\Date;
use Maatwebsite\Excel\Columns\Text;
use Maatwebsite\Excel\Concerns\SkipsUnknownSheets;
use Maatwebsite\Excel\Concerns\WithCalculatedFormulas;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Concerns\WithCustomValueBinder;
use Maatwebsite\Excel\Concerns\WithFormatData;
use Maatwebsite\Excel\Concerns\WithGroupedHeadingRow;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Concerns\WithLimit;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Concerns\WithReadFilter;
use Maatwebsite\Excel\Concerns\WithStartRow;
use Maatwebsite\Excel\Excel;
use Maatwebsite\Excel\Facades\Excel as ExcelFacade;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Files\TemporaryFileFactory;
use Maatwebsite\Excel\Jobs\ReadChunk;
use Maatwebsite\Excel\Readers\ChunkedXlsx;
use Maatwebsite\Excel\Readers\XlsxSplitter;
use Maatwebsite\Excel\Tests\Data\Stubs\BatchedChunksImport;
use Maatwebsite\Excel\Tests\Data\Stubs\ChunksImport;
use Maatwebsite\Excel\Tests\Data\Stubs\FirstColumnReadFilter;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedChunksImport;
use Maatwebsite\Excel\Tests\Data\Stubs\UnchainedChunksImport;
use Maatwebsite\Excel\Tests\TestCase;
use Maatwebsite\Excel\Transactions\TransactionHandler;
use Override;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\StringValueBinder;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Reader\IReadFilter;
use PhpOffice\PhpSpreadsheet\Shared\Date as SharedDate;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PHPUnit\Framework\Attributes\DataProvider;
use RuntimeException;
use Throwable;
use ZipArchive;

final class XlsxSplitterTest extends TestCase
{
    private const string MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

    private const string RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

    private const string STRINGS = '<si><t>name</t></si><si><t>amount</t></si><si><t>born</t></si><si><t>total</t></si>'
        . '<si><t>unused</t></si><si><t xml:space="preserve"> Ann &amp; Bob_x000D_ </t></si>'
        . '<si><r><t>plain </t></r><r><rPr><b/><sz val="11"/></rPr><t>bold</t></r></si><si><t>数据</t></si><si/>';

    private const string ROWS = '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>'
        . '<row r="2" spans="1:4"><c r="A2" t="s"><v>5</v></c><c r="B2" s="2"><v>1.5</v></c><c r="C2" s="1"><v>32874</v></c><c r="D2"><f t="shared" ref="D2:D14" si="0">B2*2</f><v>3</v></c></row>'
        . '<row r="3"><c r="A3" t="s"><v>6</v></c><c r="B3" s="2"><v>2</v></c><c r="C3" s="1"><v>32875.5</v></c><c r="D3"><f t="shared" si="0"/><v>4</v></c></row>'
        . '<row r="4"><c r="A4" t="inlineStr"><is><t>inline</t></is></c><c r="B4" t="b"><v>1</v></c><c r="C4" t="e"><v>#N/A</v></c><c r="D4"><f t="shared" si="0"/><v>2</v></c></row>'
        . '<row r="5"><c r="A5" t="str"><v>text</v></c><c r="D5" t="str"><f>UPPER(A5)&amp;"&lt;"</f><v>TEXT&lt;</v></c></row>'
        . '<row r="6"><c><v>6</v></c><c t="s"><v>7</v></c></row>'
        . '<row r="10"><c r="A10" t="s"><v>7</v></c><c r="B10" s="2"><v>10</v></c><c r="D10"><f t="shared" si="0"/><v>20</v></c></row>'
        . '<row r="11"><c r="A11" t="s"><v>8</v></c><c r="B11" s="1"/><c r="C11" t="s"><v>5</v></c></row>'
        . '<row r="12"/>'
        . '<row r="13"><c r="A13" t="s"><v>0</v></c><c r="B13" s="2"><v>13</v></c><c r="D13"><f t="shared" si="0"/><v>26</v></c></row>'
        . '<row r="14"><c r="B14"><f t="array" ref="B14">SUM(B13:B13)</f><v>13</v></c></row>';

    private ?bool $split = null;

    /**
     * @var list<string>
     */
    private array $files = [];

    protected function setUp(): void
    {
        parent::setUp();
        config()->set('excel.temporary_files.local_path', $this->temporaryPath());
    }

    protected function tearDown(): void
    {
        array_map(File::delete(...), array_filter([...$this->files, ...$this->temporaryFiles()], file_exists(...)));
        SharedDate::setExcelCalendar(SharedDate::CALENDAR_WINDOWS_1900);
        parent::tearDown();
    }

    /**
     * @return array<string, array{Closure(): ChunksImport}>
     */
    public static function imports(): array
    {
        return [
            'all rows' => [fn (): ChunksImport => new class extends ChunksImport
            {
            }],
            'heading row' => [fn (): object => new class extends ChunksImport implements WithHeadingRow
            {
            }],
            'custom heading row' => [fn (): object => new class extends ChunksImport implements WithHeadingRow
            {
                public function headingRow(): int
                {
                    return 3;
                }
            }],
            'grouped heading row' => [fn (): object => new class extends ChunksImport implements WithGroupedHeadingRow
            {
            }],
            'start row' => [fn (): object => new class extends ChunksImport implements WithStartRow
            {
                public function startRow(): int
                {
                    return 4;
                }
            }],
            'limit' => [fn (): object => new class extends ChunksImport implements WithHeadingRow, WithLimit
            {
                public function limit(): int
                {
                    return 9;
                }
            }],
            'read filter' => [fn (): object => new class extends ChunksImport implements WithReadFilter
            {
                public function readFilter(): IReadFilter
                {
                    return new FirstColumnReadFilter;
                }
            }],
            'columns' => [fn (): object => new class extends ChunksImport implements WithColumns, WithHeadingRow
            {
                /**
                 * @return Column[]
                 */
                public function columns(): array
                {
                    return [
                        Text::make('name'),
                        Date::make('born'),
                    ];
                }
            }],
            'formatted data' => [fn (): object => new class extends ChunksImport implements WithFormatData
            {
            }],
            'calculated formulas' => [fn (): object => new class extends ChunksImport implements WithCalculatedFormulas
            {
            }],
            'value binder' => [fn (): object => new class extends ChunksImport implements WithCustomValueBinder
            {
                public function bindValue(Cell $cell, mixed $value): bool
                {
                    return (new StringValueBinder)->bindValue($cell, $value);
                }
            }],
        ];
    }

    /**
     * @return Closure(): ChunksImport
     */
    public static function import(string $name): Closure
    {
        return iterator_to_array(self::imports())[$name][0];
    }

    /**
     * @param  Closure(): ChunksImport  $import
     */
    #[DataProvider('imports')]
    public function test_reads_the_same_chunks_as_from_the_whole_file(Closure $import): void
    {
        $file = $this->workbook(['Data' => self::ROWS]);

        foreach ([true, false] as $readOnly) {
            config()->set('excel.imports.read_only', $readOnly);

            foreach ([1, 2, 3, 4] as $chunkSize) {
                $this->assertSplitMatchesWholeFile($file, $import, $chunkSize);
            }
        }
    }

    public function test_reads_values_of_all_types(): void
    {
        $chunks = $this->readChunks($this->workbook(['Data' => self::ROWS]), self::import('all rows'), 3);

        $this->assertTrue($this->split);
        $this->assertSame([
            ['name', 'amount', 'born', 'total'],
            [" Ann & Bob\n ", 1.5, 32874, '=B2*2'],
            ['plain bold', 2, 32875.5, '=B3*2'],
            ['inline', true, '#N/A', '=B4*2'],
            ['text', null, null, '=UPPER(A5)&"<"'],
            [6, '数据', null, null],
            ['数据', 10, null, '=B10*2'],
            ['', null, " Ann & Bob\n ", null],
            ['name', 13, null, '=B13*2'],
            [null, '=SUM(B13:B13)', null, null],
        ], array_merge(...array_column($chunks, 'rows')));
    }

    public function test_reads_a_shared_formula_that_is_defined_above_the_start_row(): void
    {
        $chunks = $this->readChunks($this->workbook(['Data' => self::ROWS]), self::import('start row'), 1);

        $this->assertTrue($this->split);
        $this->assertSame('=B4*2', $chunks[1]['rows'][0][3]);
    }

    public function test_reads_a_shared_formula_that_is_defined_in_the_heading_row(): void
    {
        $file = $this->workbook(['Data' => '<row r="1"><c r="A1" t="str"><f t="shared" ref="A1:A3" si="0">UPPER(B1)</f><v>HEADING</v></c></row>'
            . '<row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3" t="str"><f t="shared" si="0"/><v>THREE</v></c></row>']);

        $cells = $this->assertSplitMatchesWholeFile($file, self::import('all rows'), 1)[6]['cells'];

        $this->assertSame(['=UPPER(B1)', 'HEADING'], [$cells['A1'][0], $cells['A1'][2]]);
        $this->assertSame(['=UPPER(B3)', 'THREE'], [$cells['A3'][0], $cells['A3'][2]]);
    }

    public function test_reads_dates_of_the_1904_calendar(): void
    {
        $file  = $this->workbook(['Data' => self::ROWS], properties: '<workbookPr date1904="1"/>');
        $chunk = $this->assertSplitMatchesWholeFile($file, self::import('columns'), 2)[1];

        $this->assertSame('1994-01-02', $chunk['rows'][0]['born']->format('Y-m-d'));
    }

    public function test_reads_merged_cells_and_hyperlinks(): void
    {
        config()->set('excel.imports.read_only', false);

        $file = $this->workbook(['Data' => self::ROWS], after: '<mergeCells count="1"><mergeCell ref="A2:B3"/></mergeCells>'
            . '<hyperlinks><hyperlink ref="A3" location="Data!A1"/><hyperlink ref="A10" location="Data!A2"/></hyperlinks>');

        $chunks = $this->assertSplitMatchesWholeFile($file, self::import('all rows'), 2);

        $this->assertSame(['A2:B3' => 'A2:B3'], $chunks[0]['merged']);
        $this->assertSame('sheet://Data!A1', $chunks[3]['cells']['A3'][4]);
    }

    public function test_reads_prefixed_elements_and_absolute_paths(): void
    {
        $rows = '<x:row r="1"><x:c r="A1" t="s"><x:v>5</x:v></x:c></x:row><x:row r="2"><x:c r="A2" t="s"><x:v>6</x:v></x:c></x:row><x:row r="3"><x:c r="A3" t="s"><x:v>5</x:v></x:c></x:row>';
        $file = $this->workbook(['Data' => '<x:worksheet xmlns:x="' . self::MAIN . '"><x:sheetData>' . $rows . '</x:sheetData></x:worksheet>'], directory: '/xl/');

        $this->assertCount(3 * 3 + 1, $this->assertSplitMatchesWholeFile($file, self::import('all rows'), 1));
    }

    public function test_reads_rows_with_another_prefix_than_the_sheet(): void
    {
        $file = $this->workbook(['Data' => '<x:worksheet xmlns:x="' . self::MAIN . '"><sheetData xmlns="' . self::MAIN . '">' . self::ROWS . '</sheetData></x:worksheet>']);

        $this->assertSplitMatchesWholeFile($file, self::import('heading row'), 2);
    }

    public function test_reads_strings_that_are_used_in_every_chunk(): void
    {
        $rows = implode('', array_map(fn (int $row): string => '<row r="' . $row . '"><c t="s"><v>7</v></c><c t="s"><v>5</v></c><c t="s"><v>6</v></c></row>', range(2, 60)));

        $this->assertSplitMatchesWholeFile($this->workbook(['Data' => '<row r="1"/>' . $rows]), self::import('all rows'), 1);
    }

    public function test_reads_multiple_sheets(): void
    {
        $file = $this->workbook([
            'First' => self::ROWS,
            '2024'  => '<row r="1"><c r="A1" t="s"><v>7</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>',
            'Third' => '<row r="3"><c r="A3" t="s"><v>5</v></c></row>',
            'Empty' => '',
        ]);

        $this->assertSplitMatchesWholeFile($file, self::import('all rows'), 2);

        $chunks = $this->assertSplitMatchesWholeFile($file, fn (): object => new class extends ChunksImport implements SkipsUnknownSheets, WithMultipleSheets
        {
            /**
             * @return array<int|string, ChunksImport>
             */
            public function sheets(): array
            {
                return ['Unknown' => XlsxSplitterTest::import('all rows')(), 'First' => XlsxSplitterTest::import('heading row')(), 1 => XlsxSplitterTest::import('all rows')()];
            }

            public function onUnknownSheet(string|int $sheetName): void
            {
            }
        }, 2);

        $rows = array_column($chunks, 'rows');
        $this->assertSame(['数据', 2], array_column(end($rows), 0));
    }

    /**
     * @return Iterator<string, array{class-string<BatchedChunksImport|QueuedChunksImport|UnchainedChunksImport>}>
     */
    public static function queuedImports(): Iterator
    {
        yield 'chain' => [QueuedChunksImport::class];
        yield 'without chain' => [UnchainedChunksImport::class];
        yield 'batch' => [BatchedChunksImport::class];
    }

    /**
     * @param  class-string<QueuedChunksImport|UnchainedChunksImport|BatchedChunksImport>  $class
     */
    #[DataProvider('queuedImports')]
    public function test_reads_queued_chunks_on_another_machine(string $class): void
    {
        config()->set('queue.default', 'sync');
        config()->set('queue.batching.database', 'testing');
        Schema::create('job_batches', function (Blueprint $table): void {
            $table->string('id')->primary();
            $table->string('name');
            $table->integer('total_jobs');
            $table->integer('pending_jobs');
            $table->integer('failed_jobs');
            $table->longText('failed_job_ids');
            $table->mediumText('options')->nullable();
            $table->integer('cancelled_at')->nullable();
            $table->integer('created_at');
            $table->integer('finished_at')->nullable();
        });

        $file     = $this->workbook(['Data' => self::ROWS]);
        $expected = $this->readChunks($file, self::import('all rows'), 2, false);

        foreach ([null, 'test'] as $disk) {
            config()->set('excel.temporary_files.remote_disk', $disk);

            if ($disk !== null) {
                Queue::before(fn (): array => array_map(File::delete(...), $this->temporaryFiles()));
            }

            $this->bindSplitter(true);
            ChunksImport::$chunks = [];
            $pending              = (new $class)->import($file);

            if ($pending instanceof PendingBatch) {
                $pending->dispatch();
            }

            // A pending dispatch runs when it's destructed.
            unset($pending);

            $this->assertTrue($this->split);
            $this->assertSame($expected, ChunksImport::$chunks);
            $this->assertSame([], $this->temporaryFiles());
        }
    }

    public function test_can_read_a_chunk_again_and_in_any_order(): void
    {
        Queue::fake();
        $this->bindSplitter(true);

        $file     = $this->workbook(['Data' => self::ROWS]);
        $expected = $this->readChunks($file, self::import('heading row'), 2, false);

        $this->bindSplitter(true);
        (new class extends UnchainedChunksImport implements WithHeadingRow
        {
        })->import($file);
        $this->assertTrue($this->split);

        ChunksImport::$chunks = [];
        foreach (Queue::pushed(ReadChunk::class)->reverse() as $job) {
            for ($attempt = 0; $attempt < 2; $attempt++) {
                (clone $job)->handle($this->app->make(TransactionHandler::class));
            }
        }

        $rows = collect(ChunksImport::$chunks)->whereNotNull('rows')->pluck('rows', 'offset')->sortKeys()->all();
        $this->assertSame(collect($expected)->whereNotNull('rows')->pluck('rows', 'offset')->all(), $rows);
    }

    public function test_leaves_no_extra_files_when_a_chunk_fails(): void
    {
        $import = new class extends ChunksImport
        {
            public function array(array $rows): void
            {
                throw new RuntimeException('Chunk failed');
            }
        };

        $this->bindSplitter(true);

        try {
            ExcelFacade::import($import, $this->workbook(['Data' => self::ROWS]));
            $this->fail('The import should fail.');
        } catch (RuntimeException $e) {
            $this->assertSame('Chunk failed', $e->getMessage());
        }

        $this->assertTrue($this->split);
        // Only the copy of the imported file, which is kept when an import fails.
        $this->assertCount(1, $this->temporaryFiles());
    }

    /**
     * @return Iterator<string, array{0: array<string, string>, 1?: string, 2?: int}>
     */
    public static function unsupportedFiles(): Iterator
    {
        $row = fn (int $number, string $cells = '<c><v>1</v></c>'): string => '<row r="' . $number . '">' . $cells . '</row>';
        yield 'rows in another order' => [['Data' => $row(3, '<c r="A3"><v>3</v></c>') . $row(1, '<c r="A1"><v>1</v></c>') . $row(4, '<c r="A4"><v>4</v></c>')]];
        yield 'row without a number' => [['Data' => '<row><c r="A1"><v>1</v></c></row>' . $row(2, '<c r="A2"><v>1</v></c>') . $row(3, '<c r="A3"><v>1</v></c>')]];
        yield 'cell in another row' => [['Data' => $row(1, '<c r="A2"><v>1</v></c>') . $row(3, '<c r="A3"><v>1</v></c>')]];
        yield 'sparse row without cell coordinates' => [['Data' => $row(2) . $row(5) . $row(6)]];
        yield 'other encoding' => [['Data' => mb_convert_encoding('<?xml version="1.0" encoding="UTF-16LE"?><worksheet xmlns="' . self::MAIN . '"><sheetData>' . $row(1) . $row(2) . $row(3) . '</sheetData></worksheet>', 'UTF-16LE')]];
        yield 'invalid strings' => [['Data' => self::ROWS], '<si><t>name</t>'];
        yield 'document type' => [['Data' => self::ROWS], '<!DOCTYPE sst [<!ENTITY file SYSTEM "file:///etc/hosts">]><sst xmlns="' . self::MAIN . '"><si><t>&file;</t></si></sst>'];
        yield 'missing string' => [['Data' => $row(1) . $row(2) . $row(3, '<c t="s"><v>99</v></c>')]];
        yield 'large string in every chunk' => [['Data' => $row(1) . implode('', array_map(fn (int $number): string => $row($number, '<c t="s"><v>0</v></c>'), range(2, 20)))], '<si><t>' . str_repeat('a', 100000) . '</t></si>', 1];
    }

    /**
     * @param  array<string, string>  $sheets
     */
    #[DataProvider('unsupportedFiles')]
    public function test_reads_every_chunk_from_the_whole_file_when_it_cannot_be_split(array $sheets, string $strings = self::STRINGS, int $chunkSize = 1): void
    {
        $file    = $this->workbook($sheets, $strings);
        $results = [];
        foreach ([true, false] as $split) {
            try {
                $results[] = $this->readChunks($file, self::import('all rows'), $chunkSize, $split);
            } catch (Throwable $e) {
                $results[] = $e->getMessage();
            }

            $this->assertNotTrue($this->split);
        }

        $this->assertSame($results[1], $results[0]);
    }

    public function test_reads_every_chunk_from_the_whole_file_when_the_heading_row_is_below_the_start_row(): void
    {
        $import = fn (): object => new class extends ChunksImport implements WithHeadingRow, WithStartRow
        {
            public function headingRow(): int
            {
                return 5;
            }

            public function startRow(): int
            {
                return 2;
            }
        };

        $file = $this->workbook(['Data' => self::ROWS]);

        $this->assertSame($this->readChunks($file, $import, 2, false), $this->readChunks($file, $import, 2));
        $this->assertFalse($this->split);
    }

    public function test_does_not_split_a_file_with_only_a_few_chunks(): void
    {
        $this->readChunks($this->workbook(['Data' => self::ROWS]), self::import('all rows'), 7);

        $this->assertNull($this->split);
    }

    /**
     * @return Iterator<string, array{string}>
     */
    public static function otherFormats(): Iterator
    {
        yield 'csv' => [Excel::CSV];
        yield 'xls' => [Excel::XLS];
        yield 'ods' => [Excel::ODS];
    }

    #[DataProvider('otherFormats')]
    public function test_reads_other_formats_from_the_whole_file(string $format): void
    {
        $spreadsheet = new Spreadsheet;
        $spreadsheet->getActiveSheet()->fromArray([['a'], ['b'], ['c'], ['d']]);

        $this->files[] = $file = sys_get_temp_dir() . '/' . uniqid('split-', true) . '.' . strtolower($format);
        IOFactory::createWriter($spreadsheet, $format)->save($file);

        $chunks = $this->readChunks($file, self::import('all rows'), 1);

        $this->assertNull($this->split);
        $this->assertSame([[['a']], [['b']], [['c']], [['d']]], array_column($chunks, 'rows'));
    }

    /**
     * @param  Closure(): ChunksImport  $import
     * @return list<array<string, mixed>>
     */
    private function assertSplitMatchesWholeFile(string $file, Closure $import, int $chunkSize): array
    {
        $chunks = $this->readChunks($file, $import, $chunkSize);

        $this->assertTrue($this->split);
        $this->assertNotEmpty($chunks);
        $this->assertEquals($this->readChunks($file, $import, $chunkSize, false), $chunks);

        return $chunks;
    }

    /**
     * @param  Closure(): ChunksImport  $factory
     * @return list<array<string, mixed>>
     */
    private function readChunks(string $file, Closure $factory, int $chunkSize, bool $split = true): array
    {
        $this->bindSplitter($split);

        $import            = $factory();
        $import->chunkSize = $chunkSize;

        ChunksImport::$chunks = [];
        ExcelFacade::import($import, $file);

        return ChunksImport::$chunks;
    }

    private function bindSplitter(bool $enabled): void
    {
        $this->split = null;

        $this->app->bind(XlsxSplitter::class, fn (): XlsxSplitter => new class($this->app->make(TemporaryFileFactory::class), $enabled, function (bool $split): void {
            $this->split = $split;
        }) extends XlsxSplitter
        {

            public function __construct(TemporaryFileFactory $factory, private readonly bool $enabled, private readonly Closure $report)
            {
                parent::__construct($factory);
            }

            #[Override]
            public function split(ChunkedXlsx $reader, TemporaryFile $file, array $sheets, int $chunkSize): bool
            {
                $split = $this->enabled && parent::split($reader, $file, $sheets, $chunkSize);
                ($this->report)($split);

                return $split;
            }
        });
    }

    /**
     * @param  array<array-key, string>  $sheets  Rows or a complete part, by sheet name
     */
    private function workbook(array $sheets, string $strings = self::STRINGS, string $properties = '', string $after = '', string $directory = ''): string
    {
        $this->files[] = $file = sys_get_temp_dir() . '/' . uniqid('split-', true) . '.xlsx';

        $zip = new ZipArchive;
        $zip->open($file, ZipArchive::CREATE);

        $list          = '';
        $relationships = '';
        $index         = 0;
        foreach ($sheets as $name => $sheet) {
            $index++;
            $list .= '<sheet name="' . $name . '" sheetId="' . $index . '" r:id="rId' . $index . '"/>';
            $relationships .= '<Relationship Id="rId' . $index . '" Type="' . self::RELATIONSHIPS . '/worksheet" Target="' . $directory . 'worksheets/sheet' . $index . '.xml"/>';

            $zip->addFromString('xl/worksheets/sheet' . $index . '.xml', str_starts_with($sheet, '<row') || $sheet === ''
                ? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="' . self::MAIN . '"><cols><col min="1" max="4" width="12"/></cols><sheetData>' . $sheet . '</sheetData>' . $after . '</worksheet>'
                : $sheet);
        }

        $zip->addFromString('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' . self::RELATIONSHIPS . '/officeDocument" Target="xl/workbook.xml"/></Relationships>');
        $zip->addFromString('xl/workbook.xml', '<workbook xmlns="' . self::MAIN . '" xmlns:r="' . self::RELATIONSHIPS . '">' . $properties . '<sheets>' . $list . '</sheets></workbook>');
        $zip->addFromString('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' . $relationships
            . '<Relationship Id="rId98" Type="' . self::RELATIONSHIPS . '/styles" Target="styles.xml"/><Relationship Id="rId99" Type="' . self::RELATIONSHIPS . '/sharedStrings" Target="' . $directory . 'sharedStrings.xml"/></Relationships>');
        $zip->addFromString('xl/sharedStrings.xml', str_starts_with($strings, '<si') ? '<sst xmlns="' . self::MAIN . '">' . $strings . '</sst>' : $strings);
        $zip->addFromString('xl/styles.xml', '<styleSheet xmlns="' . self::MAIN . '"><fonts><font><sz val="11"/></font></fonts><fills><fill/></fills><borders><border/></borders><cellStyleXfs><xf/></cellStyleXfs>'
            . '<cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>');
        $zip->close();

        return $file;
    }

    private function temporaryPath(): string
    {
        return sys_get_temp_dir() . '/laravel-excel-split-' . getmypid();
    }

    /**
     * @return list<string>
     */
    private function temporaryFiles(): array
    {
        return glob($this->temporaryPath() . '/*') ?: [];
    }
}
