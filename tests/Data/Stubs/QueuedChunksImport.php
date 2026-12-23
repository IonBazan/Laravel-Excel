<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Contracts\Queue\ShouldQueue;
use Maatwebsite\Excel\Concerns\Importable;

class QueuedChunksImport extends ChunksImport implements ShouldQueue
{
    use Importable;
}
