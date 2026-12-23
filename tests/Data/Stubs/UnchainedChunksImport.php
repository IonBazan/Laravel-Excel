<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Maatwebsite\Excel\Concerns\Importable;
use Maatwebsite\Excel\Concerns\ShouldQueueWithoutChain;

class UnchainedChunksImport extends ChunksImport implements ShouldQueueWithoutChain
{
    use Importable;
}
