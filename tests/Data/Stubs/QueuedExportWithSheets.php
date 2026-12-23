<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;

class QueuedExportWithSheets implements Export, WithMultipleSheets
{
    use Exportable;

    /**
     * @param  array<array-key, Export>  $sheets
     */
    public function __construct(
        private readonly array $sheets,
    ) {
    }

    /**
     * @return array<array-key, Export>
     */
    public function sheets(): array
    {
        return $this->sheets;
    }
}
