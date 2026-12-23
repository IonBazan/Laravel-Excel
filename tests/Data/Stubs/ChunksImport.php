<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Support\Arr;
use Maatwebsite\Excel\Concerns\RemembersChunkOffset;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithChunkReading;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Events\AfterChunk;
use Maatwebsite\Excel\Events\AfterImport;
use Maatwebsite\Excel\Events\BeforeSheet;
use PhpOffice\PhpSpreadsheet\RichText\RichText;

/**
 * Records everything that was loaded for a chunk. Static, because queued imports are serialized.
 */
abstract class ChunksImport implements ToArray, WithChunkReading, WithEvents
{
    use RemembersChunkOffset;

    /**
     * @var list<array<string, mixed>>
     */
    public static array $chunks = [];

    public int $chunkSize = 2;

    public function chunkSize(): int
    {
        return $this->chunkSize;
    }

    /**
     * @param  array<array-key, mixed>  $rows
     */
    public function array(array $rows): void
    {
        ChunksImport::$chunks[] = ['offset' => $this->getChunkOffset(), 'rows' => $rows];
    }

    /**
     * @return array<class-string, callable>
     */
    public function registerEvents(): array
    {
        return [
            BeforeSheet::class => function (BeforeSheet $event): void {
                $worksheet = $event->sheet->getDelegate();

                $cells = [];
                foreach ($worksheet->getCoordinates() as $coordinate) {
                    $cell  = $worksheet->getCell($coordinate);
                    $value = $cell->getValue();

                    $cells[$coordinate] = [
                        $value instanceof RichText ? Arr::map($value->getRichTextElements(), fn ($element): array => [$element->getText(), $element->getFont()?->getBold()]) : $value,
                        $cell->getDataType(),
                        $cell->getOldCalculatedValue(),
                        $cell->getStyle()->getNumberFormat()->getFormatCode(),
                        $cell->hasHyperlink() ? $cell->getHyperlink()->getUrl() : null,
                    ];
                }

                ChunksImport::$chunks[] = [
                    'event'  => BeforeSheet::class,
                    'sheet'  => $worksheet->getTitle(),
                    'sheets' => $worksheet->getParent()->getSheetNames(),
                    'cells'  => $cells,
                    'merged' => $worksheet->getMergeCells(),
                    'end'    => $worksheet->getHighestRowAndColumn(),
                ];
            },
            AfterChunk::class => function (AfterChunk $event): void {
                ChunksImport::$chunks[] = ['event' => AfterChunk::class, 'startRow' => $event->getStartRow()];
            },
            AfterImport::class => function (): void {
                ChunksImport::$chunks[] = ['event' => AfterImport::class];
            },
        ];
    }
}
