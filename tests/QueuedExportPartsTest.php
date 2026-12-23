<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests;

use Illuminate\Bus\PendingBatch;
use Illuminate\Contracts\Queue\Job;
use Illuminate\Queue\Events\JobProcessing;
use Illuminate\Support\Facades\Bus;
use Illuminate\Support\Facades\File;
use Illuminate\Support\Facades\Queue;
use Iterator;
use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Excel;
use Maatwebsite\Excel\Facades\Excel as ExcelFacade;
use Maatwebsite\Excel\Files\PartFiles;
use Maatwebsite\Excel\Jobs\AppendDataToSheet;
use Maatwebsite\Excel\Jobs\AppendQueryToSheet;
use Maatwebsite\Excel\Jobs\CloseSheet;
use Maatwebsite\Excel\Jobs\QueueExport;
use Maatwebsite\Excel\Jobs\StoreQueuedExport;
use Maatwebsite\Excel\Jobs\WriteQueuedExport;
use Maatwebsite\Excel\Tests\Data\Stubs\Database\User;
use Maatwebsite\Excel\Tests\Data\Stubs\DummySourceExport;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedExportWithEventLog;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedExportWithEveryType;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedExportWithFailingRow;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedExportWithRichColumns;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedExportWithSheets;
use Maatwebsite\Excel\Tests\Data\Stubs\QueuedExportWithValueBinder;
use Maatwebsite\Excel\Tests\Data\Stubs\ReopeningSourceHandler;
use Maatwebsite\Excel\Tests\Data\Stubs\ShouldBatchExport;
use Maatwebsite\Excel\Writer;
use PhpOffice\PhpSpreadsheet\Reader\Xlsx;
use PhpOffice\PhpSpreadsheet\RichText\RichText;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PHPUnit\Framework\Attributes\DataProvider;
use RuntimeException;

final class QueuedExportPartsTest extends TestCase
{
    private const string DISK_PATH = __DIR__ . '/Data/Disks/Local/';

    private string $temporaryPath;

    private string $remotePath;

    protected function setUp(): void
    {
        parent::setUp();

        $this->temporaryPath = sys_get_temp_dir() . '/laravel-excel-' . uniqid('', true);
        config()->set('excel.temporary_files.local_path', $this->temporaryPath);

        // Other test processes use the same disk.
        $prefix           = 'parts-test-' . uniqid('', true);
        $this->remotePath = __DIR__ . '/Data/Disks/Test/' . $prefix;
        config()->set('excel.temporary_files.remote_prefix', $prefix . '/');

        QueuedExportWithEventLog::$log        = [];
        QueuedExportWithFailingRow::$failures = 0;
        QueuedExportWithFailingRow::$failed   = [];
    }

    protected function tearDown(): void
    {
        File::deleteDirectory($this->temporaryPath);
        File::deleteDirectory($this->remotePath);

        parent::tearDown();
    }

    #[DataProvider('spreadsheetExports')]
    public function test_writes_the_same_workbook_as_an_export_that_is_not_queued(Export $export): void
    {
        ExcelFacade::store($export, 'parts-expected.xlsx');
        ExcelFacade::queue($export, 'parts-queued.xlsx');

        $expected = $this->describe($this->readWorkbook('parts-expected.xlsx'));

        $this->assertNotEmpty($expected[0]['cells']);
        $this->assertSame($expected, $this->describe($this->readWorkbook('parts-queued.xlsx')));
        $this->assertNoTemporaryFiles();
    }

    /**
     * @return Iterator<string, array{Export}>
     */
    public static function spreadsheetExports(): Iterator
    {
        yield 'every type' => [new QueuedExportWithEveryType('Types')];
        yield 'columns' => [new QueuedExportWithRichColumns];
        yield 'value binder' => [new QueuedExportWithValueBinder];
        yield 'multiple sheets' => [new QueuedExportWithSheets([
            new QueuedExportWithEveryType('First'),
            new QueuedExportWithRichColumns,
            new QueuedExportWithEveryType('Last'),
        ])];
    }

    public function test_keeps_the_charts_and_drawings_of_every_sheet(): void
    {
        ExcelFacade::queue(new QueuedExportWithSheets([
            new QueuedExportWithEveryType('First'),
            new QueuedExportWithEveryType('Second'),
        ]), 'parts-charts.xlsx');

        foreach ($this->readWorkbook('parts-charts.xlsx')->getAllSheets() as $sheet) {
            $this->assertCount(1, $sheet->getChartCollection());
            $this->assertCount(1, $sheet->getDrawingCollection());
        }
    }

    /**
     * @param  array<string, mixed>  $csvSettings
     */
    #[DataProvider('textExports')]
    public function test_writes_the_same_text_file_as_an_export_that_is_not_queued(Export $export, string $writerType, array $csvSettings = []): void
    {
        config()->set('excel.exports.csv', [...config('excel.exports.csv'), ...$csvSettings]);

        ExcelFacade::store($export, 'parts-expected.txt', null, $writerType);
        ExcelFacade::queue($export, 'parts-queued.txt', null, $writerType);

        $this->assertNotEmpty(File::get(self::DISK_PATH . 'parts-expected.txt'));
        $this->assertFileEquals(self::DISK_PATH . 'parts-expected.txt', self::DISK_PATH . 'parts-queued.txt');
    }

    /**
     * @return Iterator<string, array{0: Export, 1: string, 2?: array<string, mixed>}>
     */
    public static function textExports(): Iterator
    {
        yield 'csv' => [new QueuedExportWithEveryType('Types'), Excel::CSV];
        yield 'csv with columns' => [new QueuedExportWithRichColumns, Excel::CSV];
        yield 'csv with another encoding' => [new QueuedExportWithEveryType('Types'), Excel::CSV, ['output_encoding' => 'ISO-8859-1']];
        yield 'csv without enclosure' => [new QueuedExportWithEveryType('Types'), Excel::CSV, ['enclosure' => '', 'delimiter' => ';']];
        yield 'csv of the first sheet' => [new QueuedExportWithSheets([new QueuedExportWithEveryType('A'), new QueuedExportWithRichColumns]), Excel::CSV];
        yield 'html' => [new QueuedExportWithRichColumns, Excel::HTML];
    }

    public function test_keeps_text_that_looks_like_a_number_in_csv(): void
    {
        ExcelFacade::queue(new QueuedExportWithRichColumns, 'parts-text.csv');

        $this->assertStringContainsString('"1.10","https://example.com/user1@example.com"', File::get(self::DISK_PATH . 'parts-text.csv'));
    }

    #[DataProvider('otherWriterTypes')]
    public function test_writes_the_same_cells_for_other_writer_types(string $writerType): void
    {
        $export = new QueuedExportWithSheets([new QueuedExportWithEveryType('A'), new QueuedExportWithRichColumns]);

        ExcelFacade::store($export, 'parts-expected.dat', null, $writerType);
        ExcelFacade::queue($export, 'parts-queued.dat', null, $writerType);

        foreach ([0, 1] as $sheetIndex) {
            $this->assertSame(
                $this->readAsArray(self::DISK_PATH . 'parts-expected.dat', $writerType, $sheetIndex),
                $this->readAsArray(self::DISK_PATH . 'parts-queued.dat', $writerType, $sheetIndex)
            );
        }
    }

    /**
     * @return Iterator<string, array{string}>
     */
    public static function otherWriterTypes(): Iterator
    {
        yield 'xls' => [Excel::XLS];
        yield 'ods' => [Excel::ODS];
    }

    public function test_events_see_the_sheet_with_the_rows_written_so_far(): void
    {
        $this->loadLaravelMigrations(['--database' => 'testing']);
        User::factory()->count(3)->create();

        ExcelFacade::queue(new QueuedExportWithEventLog, 'parts-events.xlsx');

        $this->assertSame([
            'BeforeExport',
            'BeforeSheet',
            'map',
            'map',
            'map',
            'AfterChunk from 0, rows 3',
            'AfterChunk from 2, rows 4',
            'AfterSheet, rows 4',
            'BeforeWriting, rows 4',
        ], QueuedExportWithEventLog::$log);

        $spreadsheet = $this->readWorkbook('parts-events.xlsx');
        $sheet       = $spreadsheet->getSheet(0);

        // Changes made by the listeners end up in the file.
        $this->assertSame('From BeforeExport', $spreadsheet->getProperties()->getTitle());
        $this->assertSame('From BeforeSheet', $sheet->getTitle());
        $this->assertSame(
            [false, false, true, true],
            array_map(fn (int $row): ?bool => $sheet->getStyle('A' . $row)->getFont()->getItalic(), [1, 2, 3, 4])
        );
    }

    #[DataProvider('temporaryDisks')]
    public function test_running_every_job_twice_does_not_duplicate_rows(?string $disk): void
    {
        config()->set('excel.temporary_files.remote_disk', $disk);

        $repeated = [];
        Queue::before(function (JobProcessing $event) use (&$repeated): void {
            $job = $this->unserializeJob($event->job);

            if ($job instanceof QueueExport || $job instanceof AppendDataToSheet || $job instanceof WriteQueuedExport) {
                $job->handle($this->app->make(Writer::class));
                $repeated[] = class_basename($job);
            }
        });

        ExcelFacade::queue(new QueuedExportWithFailingRow, 'parts-repeated.xlsx');

        $this->assertSame(['QueueExport', 'AppendDataToSheet', 'AppendDataToSheet', 'AppendDataToSheet', 'WriteQueuedExport'], $repeated);
        $this->assertSame(
            [['Row 1'], ['Row 2'], ['Row 3'], ['Row 4'], ['Row 5'], ['Row 6']],
            $this->readAsArray(self::DISK_PATH . 'parts-repeated.xlsx', Excel::XLSX)
        );
        $this->assertNoTemporaryFiles();
    }

    /**
     * @return Iterator<string, array{?string}>
     */
    public static function temporaryDisks(): Iterator
    {
        yield 'local' => [null];
        yield 'remote' => ['test'];
    }

    public function test_a_retried_job_does_not_lose_or_duplicate_rows(): void
    {
        $this->useDatabaseQueue();

        QueuedExportWithFailingRow::$failures = 1;

        $this->dispatch(new QueuedExportWithFailingRow, 'parts-retried.xlsx');
        $this->work();

        $this->assertSame([], QueuedExportWithFailingRow::$failed);
        $this->assertSame(
            [['Row 1'], ['Row 2'], ['Row 3'], ['Row 4'], ['Row 5'], ['Row 6']],
            $this->readAsArray(self::DISK_PATH . 'parts-retried.xlsx', Excel::XLSX)
        );
        $this->assertNoTemporaryFiles();
    }

    #[DataProvider('temporaryDisks')]
    public function test_deletes_the_parts_when_a_job_keeps_failing(?string $disk): void
    {
        config()->set('excel.temporary_files.remote_disk', $disk);
        $this->useDatabaseQueue();

        QueuedExportWithFailingRow::$failures = 10;

        $this->dispatch(new QueuedExportWithFailingRow, 'parts-failed.xlsx');
        $this->work();

        $this->assertSame(['Row failed'], QueuedExportWithFailingRow::$failed);
        $this->assertSame([], $this->partDirectories($disk));
    }

    public function test_tells_the_export_when_the_workbook_cannot_be_written(): void
    {
        $this->useDatabaseQueue();

        Queue::before(function (JobProcessing $event): void {
            if ($event->job->resolveName() === WriteQueuedExport::class) {
                foreach ($this->partDirectories() as $directory) {
                    File::delete($directory . '/1');
                }
            }
        });

        $this->dispatch(new QueuedExportWithFailingRow, 'parts-incomplete.xlsx');
        $this->work();

        $this->assertCount(1, QueuedExportWithFailingRow::$failed);
        $this->assertStringContainsString('does not exist', QueuedExportWithFailingRow::$failed[0]);
        $this->assertSame([], $this->partDirectories());
    }

    public function test_deletes_the_parts_of_a_cancelled_batch(): void
    {
        $this->useDatabaseQueue();

        $batch = ExcelFacade::queue(new ShouldBatchExport, 'parts-cancelled.xlsx');
        $this->assertInstanceOf(PendingBatch::class, $batch);
        $batch = $batch->dispatch();

        Queue::before(function (JobProcessing $event) use ($batch): void {
            if ($event->job->resolveName() === WriteQueuedExport::class) {
                $this->assertCount(1, $this->partDirectories());
                $batch->cancel();
            }
        });

        File::delete(self::DISK_PATH . 'parts-cancelled.xlsx');
        $this->work();

        $this->assertTrue($batch->fresh()?->cancelled());
        $this->assertSame([], $this->partDirectories());
        $this->assertFileDoesNotExist(self::DISK_PATH . 'parts-cancelled.xlsx');
    }

    public function test_does_not_need_local_files_of_earlier_jobs_with_a_remote_disk(): void
    {
        config()->set('excel.temporary_files.remote_disk', 'test');

        $export = new QueuedExportWithSheets([new QueuedExportWithEveryType('A'), new QueuedExportWithRichColumns]);
        ExcelFacade::store($export, 'parts-expected.xlsx');

        Queue::before(fn () => File::deleteDirectory($this->temporaryPath));
        ExcelFacade::queue($export, 'parts-remote.xlsx');

        $this->assertSame(
            $this->describe($this->readWorkbook('parts-expected.xlsx')),
            $this->describe($this->readWorkbook('parts-remote.xlsx'))
        );
        $this->assertNoTemporaryFiles();
    }

    #[DataProvider('temporaryDisks')]
    public function test_fails_when_a_part_cannot_be_written(?string $disk): void
    {
        // Writing over this directory fails without an exception of its own.
        $directory = $disk === null ? $this->temporaryPath : basename($this->remotePath);
        File::ensureDirectoryExists(($disk === null ? $this->temporaryPath : $this->remotePath) . '/0');

        $this->expectException(RuntimeException::class);
        $this->expectExceptionMessage('Unable to write the export part');

        (new PartFiles($directory, $disk))->put('0', 'contents');
    }

    public function test_reopens_the_workbook_for_every_job_when_a_handler_adds_its_own_jobs(): void
    {
        ExcelFacade::registerSourceHandler(new ReopeningSourceHandler);

        $jobs = [];
        Queue::before(function (JobProcessing $event) use (&$jobs): void {
            $jobs[] = $event->job->resolveName();
        });

        ExcelFacade::queue(new DummySourceExport, 'parts-custom-job.xlsx');

        $this->assertContains(CloseSheet::class, $jobs);
        $this->assertNotContains(WriteQueuedExport::class, $jobs);
        $this->assertSame(
            [['Name', 'Age'], ['Alice', '30'], ['Bob', '25'], ['Carol', '35'], ['Rows: 4', null]],
            $this->readAsArray(self::DISK_PATH . 'parts-custom-job.xlsx', Excel::XLSX)
        );
    }

    public function test_saves_the_workbook_in_one_job_for_all_sheets(): void
    {
        $this->loadLaravelMigrations(['--database' => 'testing']);
        User::factory()->count(3)->create();

        Bus::fake();

        ExcelFacade::queue(new QueuedExportWithSheets([new QueuedExportWithEventLog, new QueuedExportWithFailingRow]), 'parts-chain.xlsx');

        Bus::assertChained([
            QueueExport::class,
            AppendQueryToSheet::class,
            AppendQueryToSheet::class,
            AppendDataToSheet::class,
            AppendDataToSheet::class,
            AppendDataToSheet::class,
            WriteQueuedExport::class,
            StoreQueuedExport::class,
        ]);
    }

    private function useDatabaseQueue(): void
    {
        $this->loadLaravelMigrations(['--database' => 'testing']);
        config()->set('queue.default', 'database');
        config()->set('queue.connections.database.connection', 'testing');
        config()->set('queue.failed.driver', 'null');
        config()->set('queue.batching.database', 'testing');
    }

    private function dispatch(Export $export, string $filePath): void
    {
        // The pending dispatch pushes the jobs when it's destroyed.
        ExcelFacade::queue($export, $filePath);
    }

    private function work(): void
    {
        $this->artisan('queue:work', ['--stop-when-empty' => true, '--tries' => 2, '--sleep' => 0])->run();
    }

    private function unserializeJob(Job $job): object
    {
        return unserialize($job->payload()['data']['command']);
    }

    private function assertNoTemporaryFiles(): void
    {
        foreach ([$this->temporaryPath, $this->remotePath] as $path) {
            $this->assertSame([], File::isDirectory($path) ? File::allFiles($path) : []);
        }
    }

    /**
     * @return list<string>
     */
    private function partDirectories(?string $disk = null): array
    {
        return File::glob(($disk === null ? $this->temporaryPath : $this->remotePath) . '/*-parts');
    }

    private function readWorkbook(string $fileName): Spreadsheet
    {
        return (new Xlsx)->setIncludeCharts(true)->load(self::DISK_PATH . $fileName);
    }

    /**
     * @return list<array<string, mixed>>
     */
    private function describe(Spreadsheet $spreadsheet): array
    {
        return array_map(function (Worksheet $sheet): array {
            $cells = [];
            foreach ($sheet->getCoordinates() as $coordinate) {
                $cell  = $sheet->getCell($coordinate);
                $value = $cell->getValue();

                $cells[$coordinate] = [
                    $value instanceof RichText ? serialize($value) : $value,
                    $cell->getDataType(),
                    $cell->getStyle()->exportArray(),
                    $cell->hasHyperlink() ? $cell->getHyperlink()->getUrl() : null,
                ];
            }

            $drawings = [];
            foreach ($sheet->getDrawingCollection() as $drawing) {
                $drawings[] = [$drawing->getCoordinates(), $drawing->getWidth(), $drawing->getHeight()];
            }

            $widths = [];
            foreach ($sheet->getColumnDimensions() as $column => $dimension) {
                $widths[$column] = $dimension->getWidth();
            }

            $heights = [];
            foreach ($sheet->getRowDimensions() as $row => $dimension) {
                $heights[$row] = $dimension->getRowHeight();
            }

            return [
                'title'    => $sheet->getTitle(),
                'cells'    => $cells,
                'comments' => array_map(strval(...), $sheet->getComments()),
                'drawings' => $drawings,
                'charts'   => $sheet->getChartCount(),
                'widths'   => $widths,
                'heights'  => $heights,
            ];
        }, $spreadsheet->getAllSheets());
    }
}
