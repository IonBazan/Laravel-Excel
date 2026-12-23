<?php

namespace Maatwebsite\Excel\Files;

use Illuminate\Support\Facades\File;
use RuntimeException;

/**
 * The parts of a queued export, kept in one directory on the temporary disk
 * until the last job builds the workbook from them.
 */
class PartFiles
{
    public function __construct(
        private readonly string $directory,
        private readonly ?string $disk = null,
    ) {
    }

    public function put(string $name, string $contents): void
    {
        $path = $this->path($name);

        if ($this->disk !== null) {
            $written = $this->disk()->put($path, $contents);
        } else {
            File::ensureDirectoryExists($this->directory, config('excel.temporary_files.local_permissions.dir', 0o777));

            $written = @file_put_contents($path, $contents) === strlen($contents);

            if ($written && ($rights = config('excel.temporary_files.local_permissions.file')) !== null) {
                chmod($path, $rights);
            }
        }

        if (!$written) {
            throw new RuntimeException(sprintf('Unable to write the export part [%s].', $path));
        }
    }

    public function get(string $name): string
    {
        $path     = $this->path($name);
        $contents = $this->disk !== null ? $this->disk()->get($path) : @file_get_contents($path);

        if (!is_string($contents)) {
            throw new RuntimeException(sprintf('The export part [%s] does not exist. Parts are deleted when an export fails, so start the export again.', $path));
        }

        return $contents;
    }

    public function delete(): void
    {
        if ($this->disk !== null) {
            $this->disk()->deleteDirectory($this->directory);
        } else {
            File::deleteDirectory($this->directory);
        }
    }

    private function path(string $name): string
    {
        return $this->directory . '/' . $name;
    }

    private function disk(): Disk
    {
        return app(Filesystem::class)->disk($this->disk);
    }
}
