<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Support\Collection;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\WithCustomChunkSize;
use Maatwebsite\Excel\Concerns\WithMapping;
use RuntimeException;
use Throwable;

/**
 * @implements FromCollection<int, int>
 * @implements WithMapping<int>
 */
class QueuedExportWithFailingRow implements FromCollection, WithCustomChunkSize, WithMapping
{
    use Exportable;

    /** How many more times the fourth row fails. */
    public static int $failures = 0;

    /** @var list<string> */
    public static array $failed = [];

    /**
     * @return Collection<int, int>
     */
    public function collection(): Collection
    {
        return new Collection([1, 2, 3, 4, 5, 6]);
    }

    /**
     * @param  int  $row
     */
    public function map($row): array
    {
        if ($row === 4 && self::$failures-- > 0) {
            throw new RuntimeException('Row failed');
        }

        return ['Row ' . $row];
    }

    public function chunkSize(): int
    {
        return 2;
    }

    public function failed(Throwable $exception): void
    {
        self::$failed[] = $exception->getMessage();
    }
}
