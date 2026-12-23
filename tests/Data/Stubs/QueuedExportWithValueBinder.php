<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Support\Collection;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\WithCustomChunkSize;
use Maatwebsite\Excel\Concerns\WithCustomValueBinder;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use PhpOffice\PhpSpreadsheet\Cell\Cell;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Cell\DefaultValueBinder;

/**
 * Binds every value as text with its coordinate. The second sheet
 * has no value binder of its own, so it uses this one too.
 *
 * @implements FromCollection<int, array{int, float|string}>
 */
class QueuedExportWithValueBinder extends DefaultValueBinder implements FromCollection, WithCustomChunkSize, WithCustomValueBinder, WithHeadings, WithMultipleSheets
{
    use Exportable;

    public function bindValue(Cell $cell, mixed $value): bool
    {
        $cell->setValueExplicit($cell->getCoordinate() . ': ' . json_encode($value), DataType::TYPE_STRING);
        $cell->getStyle()->getFont()->setBold(is_int($value));

        return true;
    }

    /**
     * @return Collection<int, array{int, float|string}>
     */
    public function collection(): Collection
    {
        return new Collection([[1, '1.10'], [2, 2.5], [3, '003']]);
    }

    public function headings(): array
    {
        return ['Number', 'Text'];
    }

    public function sheets(): array
    {
        return [$this, new QueuedExportWithFailingRow];
    }

    public function chunkSize(): int
    {
        return 2;
    }
}
