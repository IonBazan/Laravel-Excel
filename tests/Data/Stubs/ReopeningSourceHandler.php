<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Contracts\QueuedSheetSourceHandler;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Jobs\AppendDataToSheet;

/**
 * Follows the append jobs of the package with a job of its own.
 */
class ReopeningSourceHandler implements QueuedSheetSourceHandler
{
    public function canHandle(Export $sheetExport): bool
    {
        return $sheetExport instanceof FromDummySource;
    }

    public function buildJobs(Export $sheetExport, TemporaryFile $temporaryFile, string $writerType, int $sheetIndex, Export $export, int $chunkSize): iterable
    {
        assert($sheetExport instanceof FromDummySource);

        yield new AppendDataToSheet($sheetExport, $temporaryFile, $writerType, $sheetIndex, $sheetExport->data(), $export);
        yield new ReopeningJob($export, $temporaryFile, $writerType, $sheetIndex);
    }
}
