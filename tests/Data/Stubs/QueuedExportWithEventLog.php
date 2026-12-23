<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Database\Eloquent\Builder;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromQuery;
use Maatwebsite\Excel\Concerns\WithCustomChunkSize;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithMapping;
use Maatwebsite\Excel\Events\AfterChunk;
use Maatwebsite\Excel\Events\AfterSheet;
use Maatwebsite\Excel\Events\BeforeExport;
use Maatwebsite\Excel\Events\BeforeSheet;
use Maatwebsite\Excel\Events\BeforeWriting;
use Maatwebsite\Excel\Tests\Data\Stubs\Database\User;

/**
 * @implements WithMapping<User>
 */
class QueuedExportWithEventLog implements FromQuery, WithCustomChunkSize, WithEvents, WithHeadings, WithMapping
{
    use Exportable;

    /** @var list<string> */
    public static array $log = [];

    /**
     * @return Builder<User>
     */
    public function query(): Builder
    {
        return User::query()->orderBy('id');
    }

    /**
     * @param  User  $user
     */
    public function map($user): array
    {
        self::$log[] = 'map';

        return [$user->email];
    }

    public function headings(): array
    {
        return ['Email'];
    }

    public function chunkSize(): int
    {
        return 2;
    }

    public function registerEvents(): array
    {
        return [
            BeforeExport::class => function (BeforeExport $event): void {
                self::$log[] = 'BeforeExport';
                $event->getWriter()->getDelegate()->getProperties()->setTitle('From BeforeExport');
            },
            BeforeSheet::class => function (BeforeSheet $event): void {
                self::$log[] = 'BeforeSheet';
                $event->getSheet()->getDelegate()->setTitle('From BeforeSheet');
            },
            AfterChunk::class => function (AfterChunk $event): void {
                $sheet       = $event->getSheet()->getDelegate();
                self::$log[] = 'AfterChunk from ' . $event->getStartRow() . ', rows ' . $sheet->getHighestRow();
                $sheet->getStyle('A' . $sheet->getHighestRow())->getFont()->setItalic(true);
            },
            AfterSheet::class => function (AfterSheet $event): void {
                self::$log[] = 'AfterSheet, rows ' . $event->getSheet()->getDelegate()->getHighestRow();
            },
            BeforeWriting::class => function (BeforeWriting $event): void {
                self::$log[] = 'BeforeWriting, rows ' . $event->getWriter()->getDelegate()->getSheet(0)->getHighestRow();
            },
        ];
    }
}
