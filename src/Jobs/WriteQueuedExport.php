<?php

namespace Maatwebsite\Excel\Jobs;

use Illuminate\Bus\Batchable;
use Illuminate\Bus\Queueable;
use Illuminate\Contracts\Queue\ShouldQueue;
use Illuminate\Foundation\Bus\Dispatchable;
use Illuminate\Queue\InteractsWithQueue;
use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Concerns\WithCustomValueBinder;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Events\AfterChunk;
use Maatwebsite\Excel\Files\PartFiles;
use Maatwebsite\Excel\Files\TemporaryFile;
use Maatwebsite\Excel\Jobs\Middleware\LocalizeJob;
use Maatwebsite\Excel\Sheet;
use Maatwebsite\Excel\Writer;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Exception;
use Throwable;

/**
 * Builds the workbook from the parts that the append jobs wrote, so it's saved only once.
 */
class WriteQueuedExport implements ShouldQueue
{
    use Batchable, Dispatchable, InteractsWithQueue, Queueable;

    /**
     * @param  list<array{export: Export, parts: list<int>}>  $sheets
     */
    public function __construct(
        private readonly Export $export,
        private readonly TemporaryFile $temporaryFile,
        private readonly string $writerType,
        private readonly PartFiles $parts,
        private readonly array $sheets,
    ) {
    }

    /**
     * @throws Exception
     * @throws \PhpOffice\PhpSpreadsheet\Reader\Exception
     */
    public function handle(Writer $writer): void
    {
        // Determine if the batch has been cancelled...
        if ($this->batch()?->cancelled()) {
            return;
        }

        $previousValueBinder = Cell::getValueBinder();
        $writer->setDefaultValueBinder();

        try {
            $writer->openFromParts($this->export, $this->parts);

            foreach ($this->sheets as $sheetIndex => ['export' => $sheetExport, 'parts' => $parts]) {
                $writer->setDefaultValueBinder();

                if ($sheetExport instanceof WithCustomValueBinder) {
                    Cell::setValueBinder($sheetExport);
                } elseif ($this->export instanceof WithCustomValueBinder) {
                    Cell::setValueBinder($this->export);
                }

                $sheet = $writer->getSheetByIndex($sheetIndex);

                if ($sheetExport instanceof WithEvents) {
                    $sheet->registerListeners($sheetExport->registerEvents());
                }

                (new LocalizeJob($sheetExport))->handle($this, function () use ($sheet, $sheetExport, $sheetIndex, $parts): void {
                    foreach ($parts as $part) {
                        $this->appendPart($sheet, $sheetExport, $sheetIndex, $part);
                    }
                });

                $sheet->close($sheetExport);
            }

            $writer->write($this->export, $this->temporaryFile, $this->writerType);
        } finally {
            Cell::setValueBinder($previousValueBinder);
        }
    }

    public function failed(Throwable $e): void
    {
        $this->parts->delete();

        $exports = [$this->export];

        foreach ($this->sheets as ['export' => $sheetExport]) {
            if (!in_array($sheetExport, $exports, true)) {
                $exports[] = $sheetExport;
            }
        }

        foreach ($exports as $export) {
            if (method_exists($export, 'failed')) {
                $export->failed($e);
            }
        }
    }

    private function appendPart(Sheet $sheet, Export $sheetExport, int $sheetIndex, int $part): void
    {
        $content = unserialize($this->parts->get((string) $part));

        if (isset($content['html'])) {
            $sheet->fromHtml($content['html'], $sheetIndex);

            return;
        }

        $sheet->appendMappedRows($content['rows'], $sheetExport);

        if ($content['chunkOffset'] !== null) {
            $sheet->raise(new AfterChunk($sheet, $sheetExport, $content['chunkOffset']));
        }
    }
}
