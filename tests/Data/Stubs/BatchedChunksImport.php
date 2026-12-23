<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Contracts\Queue\ShouldQueue;
use Maatwebsite\Excel\Concerns\Importable;
use Maatwebsite\Excel\Concerns\ShouldBatch;

class BatchedChunksImport extends ChunksImport implements ShouldBatch, ShouldQueue
{
    use Importable;
}
