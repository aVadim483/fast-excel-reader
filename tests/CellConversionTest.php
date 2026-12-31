<?php

declare(strict_types=1);

namespace avadim\FastExcelReader\Tests;

use avadim\FastExcelReader\Excel;
use avadim\FastExcelReader\Tests\Support\TemporaryFilesTestCase;
use avadim\FastExcelReader\Tests\Support\XlsxBuilder;

final class CellConversionTest extends TemporaryFilesTestCase
{
    public function testXlsxDateConversion(): void
    {
        $file = XlsxBuilder::withRows([2 => ['A' => 25568, 'B' => 25569, 'C' => 25570, 'D' => 1e25, 'E' => -1e25]])
            ->withCellFormats(['A2' => 14, 'B2' => 14, 'C2' => 14, 'D2' => 14, 'E2' => 14])
            ->build();
        $book = Excel::open($file);
        $raw = $book->dateFormatter(null)->readCells();
        $dates = $book->dateFormatter('Y-m-d')->readCells();
        $seconds = $book->dateFormatter(false)->readCells();
        $book->close();

        self::assertSame('25569', $raw['B2']);
        self::assertSame(0, $seconds['B2']);
        self::assertSame('1969-12-31', $dates['A2']);
        self::assertSame('1970-01-01', $dates['B2']);
        self::assertSame('1970-01-02', $dates['C2']);
        foreach (['D2', 'E2'] as $cell) {
            self::assertSame($raw[$cell], $seconds[$cell]);
            self::assertSame($raw[$cell], $dates[$cell]);
        }
    }

    public function testXlsDateConversion(): void
    {
        // Replace the two date values in the MULRK record without changing its size.
        $xls = file_get_contents(__DIR__ . '/test_files/xls/number-format-index.xls');
        $old = pack('vVvV', 22, 0x2bf22, 23, 0x2bf22);
        $new = pack('vVv', 22, (25569 << 2) | 2, 23) . substr(pack('e', 2 ** 80), 4);
        $xls = str_replace($old, $new, $xls, $count);
        self::assertSame(1, $count);
        $book = Excel::open($this->temporaryFile($xls, 'dates.xls'));
        $raw = $book->dateFormatter(null)->sheet()->readCells();
        $dates = $book->dateFormatter('Y-m-d')->sheet()->readCells();
        $seconds = $book->dateFormatter(false)->sheet()->readCells();
        $book->close();

        self::assertEquals(25569, $raw['B2']);
        self::assertSame('1970-01-01', $dates['B2']);
        self::assertSame(0, $seconds['B2']);
        self::assertGreaterThan(1e20, $raw['C2']);
        self::assertSame($raw['C2'], $seconds['C2']);
        self::assertSame($raw['C2'], $dates['C2']);
    }

    public function testInvalidDatesDoNotBecomeTheUnixEpoch(): void
    {
        $file = $this->workbook(['xl/worksheets/sheet1.xml' => <<<'XML'
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <dimension ref="A1:C1"/>
              <sheetData><row r="1">
                <c r="A1" t="d"><v>invalid</v></c>
                <c r="B1" t="d"><v>1E+400</v></c>
                <c r="C1" t="d"><v>1970-01-01</v></c>
              </row></sheetData>
            </worksheet>
            XML
        ]);
        $book = Excel::open($file);
        $dates = $book->dateFormatter('d/m/Y')->readCells();
        $book->close();

        self::assertSame('invalid', $dates['A1']);
        self::assertSame('1E+400', $dates['B1']);
        self::assertSame('01/01/1970', $dates['C1']);
    }

    public function testScientificZeroAndLeadingZeros(): void
    {
        $file = $this->workbook(['xl/worksheets/sheet1.xml' => <<<'XML'
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <dimension ref="A1:E1"/>
              <sheetData><row r="1">
                <c r="A1"><v>0E+00</v></c>
                <c r="B1" t="n"><v>0e-5</v></c>
                <c r="C1"><v>00123</v></c>
                <c r="D1" t="inlineStr"><is><t>0E+00</t></is></c>
                <c r="E1"><v>1E+03</v></c>
              </row></sheetData>
            </worksheet>
            XML
        ]);
        $book = Excel::open($file);
        $cells = $book->sheet()->readCells(true);
        $book->close();

        self::assertSame(0.0, $cells['A1']['v']);
        self::assertSame('number', $cells['A1']['t']);
        self::assertSame(0.0, $cells['B1']['v']);
        self::assertSame('00123', $cells['C1']['v']);
        self::assertSame('0E+00', $cells['D1']['v']);
        self::assertSame(1000.0, $cells['E1']['v']);
    }
}
