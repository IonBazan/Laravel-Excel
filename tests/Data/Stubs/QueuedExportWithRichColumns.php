<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests\Data\Stubs;

use Illuminate\Support\Carbon;
use Illuminate\Support\Collection;
use Maatwebsite\Excel\Columns\Column;
use Maatwebsite\Excel\Columns\Date;
use Maatwebsite\Excel\Columns\Formula;
use Maatwebsite\Excel\Columns\Hyperlink;
use Maatwebsite\Excel\Columns\Image;
use Maatwebsite\Excel\Columns\RichText;
use Maatwebsite\Excel\Columns\Text;
use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromCollection;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Concerns\WithCustomChunkSize;
use Maatwebsite\Excel\Tests\Data\Stubs\Database\User;
use PhpOffice\PhpSpreadsheet\Cell\Cell;

/**
 * @implements FromCollection<int, User>
 */
class QueuedExportWithRichColumns implements FromCollection, WithColumns, WithCustomChunkSize
{
    use Exportable;

    /**
     * @return Collection<int, User>
     */
    public function collection(): Collection
    {
        return Collection::times(5, fn (int $number): User => (new User)->forceFill([
            'name'       => $number . '.10',
            'email'      => 'user' . $number . '@example.com',
            'created_at' => new Carbon('2024-01-0' . $number),
        ]));
    }

    /**
     * @return Column[]
     */
    public function columns(): array
    {
        return [
            Text::make('Name')->comment(fn (User $user): string => 'Comment on ' . $user->name),
            Hyperlink::make('Email', fn (User $user): string => 'https://example.com/' . $user->email),
            Date::make('Created at')->width(20),
            Formula::make('Row', fn (): string => '=ROW()')->writing(function (Cell $cell): void {
                $cell->setValue('=C' . $cell->getRow() . '+1');
            }),
            RichText::make('Html', fn (User $user): string => $user->name),
            Image::make('Avatar', fn (): string => __DIR__ . '/../Disks/Local/avatar.jpg')->height(30),
        ];
    }

    public function chunkSize(): int
    {
        return 2;
    }
}
