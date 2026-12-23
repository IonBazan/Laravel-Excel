<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use DateTimeImmutable;
use Illuminate\Support\Carbon;
use Illuminate\Support\Collection;
use Illuminate\Support\Stringable;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\ShouldAutoSize;
use Maatwebsite\Excel\Concerns\WithCharts;
use Maatwebsite\Excel\Concerns\WithCustomChunkSize;
use Maatwebsite\Excel\Concerns\WithCustomStartCell;
use Maatwebsite\Excel\Concerns\WithDrawings;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithMapping;
use Maatwebsite\Excel\Concerns\WithStrictNullComparison;
use Maatwebsite\Excel\Concerns\WithStyles;
use Maatwebsite\Excel\Concerns\WithTitle;
use PhpOffice\PhpSpreadsheet\Chart\Chart;
use PhpOffice\PhpSpreadsheet\Chart\DataSeries;
use PhpOffice\PhpSpreadsheet\Chart\DataSeriesValues;
use PhpOffice\PhpSpreadsheet\Chart\PlotArea;
use PhpOffice\PhpSpreadsheet\RichText\RichText;
use PhpOffice\PhpSpreadsheet\Worksheet\Drawing;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

/**
 * @implements FromCollection<int, int>
 * @implements WithMapping<int>
 */
class QueuedExportWithEveryType implements FromCollection, ShouldAutoSize, WithCharts, WithCustomChunkSize, WithCustomStartCell, WithDrawings, WithHeadings, WithMapping, WithStrictNullComparison, WithStyles, WithTitle
{
    use Exportable;

    public function __construct(
        private readonly string $title,
    ) {
    }

    /**
     * @return Collection<int, int>
     */
    public function collection(): Collection
    {
        return new Collection([0, 1, 2, 3, 4]);
    }

    /**
     * @param  int  $row
     * @return list<list<mixed>>
     */
    public function map($row): array
    {
        $richText = new RichText;
        $richText->createText('plain ');
        $richText->createTextRun('bold')->getFont()?->setBold(true);

        // Two sheet rows for each row, the first one with a blank first cell.
        return [
            [null, $row, $row / 3, $row % 2 === 0, '', 'text ' . $row, '0', 0, '00123'],
            [
                new Carbon('2024-05-0' . ($row + 1) . ' 12:30:00'),
                new DateTimeImmutable('2024-06-01'),
                $richText,
                '=B4*2',
                new Stringable('stringable'),
                "line\nbreak \"quoted\" é",
                ['nested' => 'array'],
            ],
        ];
    }

    public function headings(): array
    {
        return ['1.10', 'Heading é'];
    }

    public function startCell(): string
    {
        return 'B3';
    }

    public function chunkSize(): int
    {
        return 2;
    }

    public function title(): string
    {
        return $this->title;
    }

    /**
     * @return array<int, array<string, array<string, bool>>>
     */
    public function styles(Worksheet $sheet): array
    {
        return [3 => ['font' => ['bold' => true]]];
    }

    public function charts(): Chart
    {
        $values = [new DataSeriesValues('Number', "'" . $this->title . "'!\$C\$4:\$C\$8", null, 5)];

        return new Chart('chart', null, null, new PlotArea(null, [
            new DataSeries(DataSeries::TYPE_BARCHART, DataSeries::GROUPING_CLUSTERED, [0], [], [], $values),
        ]));
    }

    public function drawings(): Drawing
    {
        $drawing = new Drawing;
        $drawing->setPath(__DIR__ . '/../Disks/Local/avatar.jpg');
        $drawing->setCoordinates('M2');

        return $drawing;
    }
}
