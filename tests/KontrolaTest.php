<?php

declare(strict_types=1);

namespace Maatwebsite\Excel\Tests;

use Illuminate\Contracts\Queue\ShouldQueue;
use Illuminate\Support\Collection;
use Maatwebsite\Excel\Concerns\Importable;
use Maatwebsite\Excel\Concerns\OnEachRow;
use Maatwebsite\Excel\Concerns\SkipsEmptyRows;
use Maatwebsite\Excel\Concerns\ToCollection;
use Maatwebsite\Excel\Concerns\ToModel;
use Maatwebsite\Excel\Concerns\WithBatchInserts;
use Maatwebsite\Excel\Concerns\WithCalculatedFormulas;
use Maatwebsite\Excel\Concerns\WithChunkReading;
use Maatwebsite\Excel\Concerns\WithColumnLimit;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Concerns\WithGroupedHeadingRow;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Concerns\WithValidation;
use Maatwebsite\Excel\Events\AfterBatch;
use Maatwebsite\Excel\Row;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

abstract class KBase
{
    use Importable;

    public static array $log = [];

    public function endColumn(): string
    {
        return 'B';
    }

    public function chunkSize(): int
    {
        return 2;
    }

    public function batchSize(): int
    {
        return 2;
    }

    public function rules(): array
    {
        return ['a' => 'required'];
    }

    public function model(array $row): null
    {
        self::$log[] = $row;

        return null;
    }

    public function collection(Collection $rows): void
    {
        foreach ($rows as $r) {
            self::$log[] = $r->toArray();
        }
    }

    public function onRow(Row $row): void
    {
        self::$log[] = [$row->getIndex(), $row->isEmpty(false, 'B'), $row->isEmpty(), $row->isEmpty(false, 'B'), $row->toArray()];
    }

    public function registerEvents(): array
    {
        return [AfterBatch::class => function (AfterBatch $e) {
            self::$log[] = 'batch@' . $e->getStartRow();
        }];
    }
}

final class KontrolaTest extends TestCase
{
    private function run_(string $label, object $import, array $cells): void
    {
        $s = new Spreadsheet;
        $s->getActiveSheet()->fromArray($cells, null, 'A1', true);
        $path = sys_get_temp_dir() . '/k' . uniqid() . '.xlsx';
        (new Xlsx($s))->save($path);
        KBase::$log = [];
        try {
            $import->import($path);
        } catch (\Throwable $e) {
            KBase::$log[] = get_class($e) . ': ' . $e->getMessage();
        }
        fwrite(STDERR, "K| $label " . json_encode(KBase::$log) . "\n");
    }

    public function test_all(): void
    {
        $plain = [['x', 1, 'r'], [null, null, 'r'], [null, 0, 'r'], [null, null, null], ['y', null, null], [null, null, 'r'], ['z', 2, null]];
        $head  = array_merge([['a', 'b', 'c']], $plain);
        $calc  = [['x', 1, 'r'], ['=""', null, 'r'], ['=1+1', null, 'r'], [null, null, 'r']];

        $this->run_('model', new class extends KBase implements SkipsEmptyRows, ToModel, WithColumnLimit {}, $plain);
        $this->run_('model-nolimit', new class extends KBase implements SkipsEmptyRows, ToModel {}, $plain);
        $this->run_('model-limit-noskip', new class extends KBase implements ToModel, WithColumnLimit {}, $plain);
        $this->run_('model-heading', new class extends KBase implements SkipsEmptyRows, ToModel, WithColumnLimit, WithHeadingRow {}, $head);
        $this->run_('model-chunk', new class extends KBase implements SkipsEmptyRows, ToModel, WithChunkReading, WithColumnLimit, WithHeadingRow {}, $head);
        $this->run_('model-queue-chunk', new class extends KBase implements ShouldQueue, SkipsEmptyRows, ToModel, WithChunkReading, WithColumnLimit {}, $plain);
        $this->run_('model-batch', new class extends KBase implements SkipsEmptyRows, ToModel, WithBatchInserts, WithColumnLimit, WithEvents {}, $plain);
        $this->run_('model-calc', new class extends KBase implements SkipsEmptyRows, ToModel, WithCalculatedFormulas, WithColumnLimit {}, $calc);
        $this->run_('model-grouped', new class extends KBase implements SkipsEmptyRows, ToModel, WithColumnLimit, WithGroupedHeadingRow {}, array_merge([['a', 'a', 'c']], $plain));
        $valid = [['a', 'b', 'c'], ['x', 1, 'r'], [null, null, 'r'], ['z', 2, null], [null, 5, null]];
        $this->run_('model-validation', new class extends KBase implements SkipsEmptyRows, ToModel, WithColumnLimit, WithHeadingRow, WithValidation {}, $valid);
        $this->run_('row-validation', new class extends KBase implements OnEachRow, SkipsEmptyRows, WithColumnLimit, WithHeadingRow, WithValidation {}, $valid);
        $this->run_('row', new class extends KBase implements OnEachRow, SkipsEmptyRows, WithColumnLimit {}, $plain);
        $this->run_('row-chunk', new class extends KBase implements OnEachRow, SkipsEmptyRows, WithChunkReading, WithColumnLimit {}, $plain);
        $this->run_('row-nolimit', new class extends KBase implements OnEachRow, SkipsEmptyRows {}, $plain);
        $this->run_('collection', new class extends KBase implements SkipsEmptyRows, ToCollection, WithColumnLimit {}, $plain);
        $this->run_('collection-calc', new class extends KBase implements SkipsEmptyRows, ToCollection, WithCalculatedFormulas, WithColumnLimit {}, $calc);
        $this->assertTrue(true);
    }
}
