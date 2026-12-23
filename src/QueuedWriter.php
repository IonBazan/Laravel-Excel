<?php

namespace Maatwebsite\Excel;

use Illuminate\Bus\PendingBatch;
use Illuminate\Foundation\Bus\PendingDispatch;
use Illuminate\Support\Collection;
use Illuminate\Support\Facades\Bus;
use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Concerns\ShouldBatch;
use Maatwebsite\Excel\Concerns\WithCustomChunkSize;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Contracts\QueuedSheetSourceHandler;
use Maatwebsite\Excel\Files\PartFiles;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Files\TemporaryFileFactory;
use Maatwebsite\Excel\Jobs\AppendDataToSheet;
use Maatwebsite\Excel\Jobs\AppendPaginatedToSheet;
use Maatwebsite\Excel\Jobs\AppendQueryToSheet;
use Maatwebsite\Excel\Jobs\AppendViewToSheet;
use Maatwebsite\Excel\Jobs\CloseSheet;
use Maatwebsite\Excel\Jobs\QueueExport;
use Maatwebsite\Excel\Jobs\StoreQueuedExport;
use Maatwebsite\Excel\Jobs\WriteQueuedExport;

class QueuedWriter
{
    private const array PART_JOBS = [
        AppendDataToSheet::class,
        AppendPaginatedToSheet::class,
        AppendQueryToSheet::class,
        AppendViewToSheet::class,
    ];

    protected int $chunkSize;

    public function __construct(
        protected Writer $writer,
        protected TemporaryFileFactory $temporaryFileFactory,
        protected HandlerRegistry $handlerRegistry,
    ) {
        $this->chunkSize = config('excel.exports.chunk_size', 1000);
    }

    /**
     * @param  array<string, mixed>|string  $diskOptions
     */
    public function store(Export $export, string $filePath, ?string $disk = null, ?string $writerType = null, array|string $diskOptions = []): PendingDispatch|PendingBatch
    {
        $extension     = pathinfo($filePath, PATHINFO_EXTENSION);
        $temporaryFile = $this->temporaryFileFactory->make($extension);

        $sheetExports   = $export instanceof WithMultipleSheets ? array_values($export->sheets()) : [$export];
        $jobsPerSheet   = $this->buildSheetJobs($export, $sheetExports, $temporaryFile, $writerType);
        $queueExportJob = new QueueExport($export, $temporaryFile, $writerType);
        $storeJob       = new StoreQueuedExport($temporaryFile, $filePath, $disk, $diskOptions);

        if ($this->canUseParts($sheetExports, $jobsPerSheet)) {
            $parts = $this->temporaryFileFactory->makeParts();
            $jobs  = $this->buildPartJobs($export, $sheetExports, $jobsPerSheet, $temporaryFile, $writerType, $parts);

            $queueExportJob->withParts($parts);
            $storeJob->withParts($parts);
        } else {
            $jobs = $this->buildReopeningJobs($export, $sheetExports, $jobsPerSheet, $temporaryFile, $writerType);
        }

        $jobs->push($storeJob);

        // Check if the export class is batchable
        if ($export instanceof ShouldBatch) {
            return Bus::batch([
                $jobs->prepend($queueExportJob)
                    ->toArray(),
            ]);
        }

        return new PendingDispatch(
            $queueExportJob->chain($jobs->toArray())
        );
    }

    /**
     * @param  list<Export>  $sheetExports
     * @return list<list<object>>
     */
    private function buildSheetJobs(Export $export, array $sheetExports, TemporaryFile $temporaryFile, string $writerType): array
    {
        $jobsPerSheet = [];

        foreach ($sheetExports as $sheetIndex => $sheetExport) {
            $handler = $this->handlerRegistry->findQueuedHandler($sheetExport);
            $jobs    = [];

            if ($handler instanceof QueuedSheetSourceHandler) {
                foreach ($handler->buildJobs(
                    $sheetExport,
                    $temporaryFile,
                    $writerType,
                    $sheetIndex,
                    $export,
                    $this->getChunkSize($sheetExport),
                ) as $job) {
                    $jobs[] = $job;
                }
            }

            $jobsPerSheet[] = $jobs;
        }

        return $jobsPerSheet;
    }

    /**
     * A custom handler can return jobs that reopen the temporary file and expect the
     * rows of earlier jobs in it. The parts only work when all jobs are our own.
     *
     * @param  list<Export>  $sheetExports
     * @param  list<list<object>>  $jobsPerSheet
     */
    private function canUseParts(array $sheetExports, array $jobsPerSheet): bool
    {
        foreach ($jobsPerSheet as $sheetIndex => $jobs) {
            foreach ($jobs as $job) {
                if (!in_array($job::class, self::PART_JOBS, true)
                    || $job->sheetExport !== $sheetExports[$sheetIndex]
                    || $job->sheetIndex !== $sheetIndex) {
                    return false;
                }
            }
        }

        return true;
    }

    /**
     * Every append job writes its rows to a part, and one job builds the workbook.
     *
     * @param  list<Export>  $sheetExports
     * @param  list<list<object>>  $jobsPerSheet
     * @return Collection<int, object>
     */
    private function buildPartJobs(Export $export, array $sheetExports, array $jobsPerSheet, TemporaryFile $temporaryFile, string $writerType, PartFiles $parts): Collection
    {
        $jobs   = new Collection;
        $sheets = [];

        foreach ($sheetExports as $sheetIndex => $sheetExport) {
            $sheetParts = [];

            foreach ($jobsPerSheet[$sheetIndex] as $job) {
                $sheetParts[] = $jobs->count();
                $jobs->push($job->toPart($parts, $jobs->count()));
            }

            $sheets[] = ['export' => $sheetExport, 'parts' => $sheetParts];
        }

        return $jobs->push(new WriteQueuedExport($export, $temporaryFile, $writerType, $parts, $sheets));
    }

    /**
     * Every job reopens the workbook and saves it again.
     *
     * @param  list<Export>  $sheetExports
     * @param  list<list<object>>  $jobsPerSheet
     * @return Collection<int, object>
     */
    private function buildReopeningJobs(Export $export, array $sheetExports, array $jobsPerSheet, TemporaryFile $temporaryFile, string $writerType): Collection
    {
        $jobs = new Collection;

        foreach ($sheetExports as $sheetIndex => $sheetExport) {
            $jobs->push(...$jobsPerSheet[$sheetIndex]);
            $jobs->push(new CloseSheet($sheetExport, $temporaryFile, $writerType, $sheetIndex, $export));
        }

        return $jobs;
    }

    private function getChunkSize(Export $export): int
    {
        if ($export instanceof WithCustomChunkSize) {
            return $export->chunkSize();
        }

        return $this->chunkSize;
    }
}
