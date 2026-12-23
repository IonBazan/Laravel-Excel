<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Bus\Queueable;
use Illuminate\Contracts\Queue\ShouldQueue;
use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Writer;

class ReopeningJob implements ShouldQueue
{
    use Queueable;

    public function __construct(
        private readonly Export $export,
        private readonly TemporaryFile $temporaryFile,
        private readonly string $writerType,
        private readonly int $sheetIndex,
    ) {
    }

    public function handle(Writer $writer): void
    {
        $writer->reopen($this->temporaryFile, $this->writerType);

        $worksheet = $writer->getSheetByIndex($this->sheetIndex)->getDelegate();
        $worksheet->setCellValue('A' . ($worksheet->getHighestRow() + 1), 'Rows: ' . $worksheet->getHighestRow());

        $writer->write($this->export, $this->temporaryFile, $this->writerType);
    }
}
