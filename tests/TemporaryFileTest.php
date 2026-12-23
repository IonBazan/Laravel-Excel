<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests;

use Illuminate\Support\Facades\File;
use Maatwebsite\Excel\Files\RemoteTemporaryFile;
use Maatwebsite\Excel\Files\TemporaryFileFactory;
use Maatwebsite\Excel\Tests\Helpers\FileHelper;
use RuntimeException;

final class TemporaryFileTest extends TestCase
{
    private readonly string $defaultDirectoryPermissions;

    private readonly string $defaultFilePermissions;

    /**
     * Setup the test environment.
     */
    protected function setUp(): void
    {
        parent::setUp();

        $path = FileHelper::absolutePath('rights-test-permissions', 'local');
        mkdir($path);
        $this->defaultDirectoryPermissions = substr(sprintf('%o', fileperms($path)), -4);

        $filePath = $path . DIRECTORY_SEPARATOR . 'file-permissions';
        touch($filePath);
        $this->defaultFilePermissions = substr(sprintf('%o', fileperms($filePath)), -4);

        File::delete($filePath);
        @rmdir($path);
    }

    public function test_can_use_default_rights(): void
    {
        $path = FileHelper::absolutePath('rights-test', 'local');
        FileHelper::recursiveDelete($path);

        config()->set('excel.temporary_files.local_path', $path);

        $temporaryFileFactory = app(TemporaryFileFactory::class);

        $temporaryFile = $temporaryFileFactory->makeLocal(null, 'txt');
        $temporaryFile->put('data-set');

        $this->assertFileExists($temporaryFile->getLocalPath());
        $this->assertSame($this->defaultDirectoryPermissions, substr(sprintf('%o', fileperms(dirname($temporaryFile->getLocalPath()))), -4));
        $this->assertSame($this->defaultFilePermissions, substr(sprintf('%o', fileperms($temporaryFile->getLocalPath())), -4));
    }

    public function test_can_use_dir_rights(): void
    {
        $path = FileHelper::absolutePath('rights-test', 'local');
        FileHelper::recursiveDelete($path);

        config()->set('excel.temporary_files.local_path', $path);
        config()->set('excel.temporary_files.local_permissions.dir', 0o700);

        $temporaryFileFactory = app(TemporaryFileFactory::class);

        $temporaryFile = $temporaryFileFactory->makeLocal(null, 'txt');
        $temporaryFile->put('data-set');

        $this->assertFileExists($temporaryFile->getLocalPath());
        $this->assertSame('0700', substr(sprintf('%o', fileperms(dirname($temporaryFile->getLocalPath()))), -4));
        $this->assertSame($this->defaultFilePermissions, substr(sprintf('%o', fileperms($temporaryFile->getLocalPath())), -4));
    }

    public function test_can_use_file_rights(): void
    {
        $path = FileHelper::absolutePath('rights-test', 'local');
        FileHelper::recursiveDelete($path);

        config()->set('excel.temporary_files.local_path', $path);
        config()->set('excel.temporary_files.local_permissions.file', 0o600);

        $temporaryFileFactory = app(TemporaryFileFactory::class);

        $temporaryFile = $temporaryFileFactory->makeLocal(null, 'txt');
        $temporaryFile->put('data-set');

        $this->assertFileExists($temporaryFile->getLocalPath());
        $this->assertSame($this->defaultDirectoryPermissions, substr(sprintf('%o', fileperms(dirname($temporaryFile->getLocalPath()))), -4));
        $this->assertSame('0600', substr(sprintf('%o', fileperms($temporaryFile->getLocalPath())), -4));
    }

    public function test_cannot_use_file_as_temporary_directory(): void
    {
        $path = FileHelper::absolutePath('temporary-directory-file', 'local');
        FileHelper::recursiveDelete($path);

        touch($path);
        config()->set('excel.temporary_files.local_path', $path);

        try {
            app(TemporaryFileFactory::class)->makeLocal(null, 'txt');

            $this->fail('Expected temporary file creation to fail.');
        } catch (RuntimeException $e) {
            $this->assertSame(sprintf('Directory "%s" was not created', $path), $e->getMessage());
        } finally {
            File::delete($path);
        }
    }

    public function test_fails_when_the_remote_file_cannot_be_written(): void
    {
        // The disk does not throw on write errors, so writing
        // over this directory makes the write return false.
        $path = FileHelper::absolutePath('unwritable-temporary-file.xlsx', 'test');
        File::ensureDirectoryExists($path);

        $localFile  = app(TemporaryFileFactory::class)->makeLocal(null, 'xlsx');
        $remoteFile = new RemoteTemporaryFile('test', 'unwritable-temporary-file.xlsx', $localFile);

        $this->expectException(RuntimeException::class);
        $this->expectExceptionMessage('Unable to write the temporary file [unwritable-temporary-file.xlsx] to disk [test].');

        try {
            $remoteFile->updateRemote();
        } finally {
            $localFile->delete();
            File::deleteDirectory($path);
        }
    }
}
