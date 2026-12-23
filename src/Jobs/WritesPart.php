<?php

namespace Maatwebsite\Excel\Jobs;

use Maatwebsite\Excel\Files\PartFiles;
use Throwable;

trait WritesPart
{
    use ProxyFailures {
        failed as private proxyFailure;
    }

    /**
     * Where to leave the rows for WriteQueuedExport. Without it, the job
     * appends them to the workbook in the temporary file itself.
     */
    protected ?PartFiles $parts = null;

    protected int $part = 0;

    public function toPart(PartFiles $parts, int $part): static
    {
        $this->parts = $parts;
        $this->part  = $part;

        return $this;
    }

    public function failed(Throwable $e): void
    {
        $this->parts?->delete();

        $this->proxyFailure($e);
    }

    /**
     * @param  iterable<array-key, mixed>  $rows
     * @param  int|null  $chunkOffset  Raises AfterChunk with this offset once the rows are on the sheet.
     */
    protected function putRows(iterable $rows, ?int $chunkOffset = null): void
    {
        $this->parts->put((string) $this->part, serialize([
            'rows'        => is_array($rows) ? $rows : iterator_to_array($rows, false),
            'chunkOffset' => $chunkOffset,
        ]));
    }

    protected function putHtml(string $html): void
    {
        $this->parts->put((string) $this->part, serialize(['html' => $html]));
    }
}
