<?php

declare(strict_types=1);

namespace avadim\FastExcelReader\Tests;

use avadim\FastExcelReader\Excel;
use avadim\FastExcelReader\Tests\Support\TemporaryFilesTestCase;

final class XlsxColumnWidthBoundsTest extends TemporaryFilesTestCase
{
    public function testColumnWidthRangesAreLimitedToExcelColumns(): void
    {
        $file = $this->workbook([
            'xl/worksheets/sheet1.xml' => <<<'XML'
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                    <dimension ref="A1:A1"/>
                    <cols>
                        <col min="0" max="2" width="15"/>
                        <col min="2" max="3" width="20"/>
                        <col min="3" max="2" width="21"/>
                        <col min="16384" max="16385" width="25"/>
                        <col min="16385" max="16386" width="30"/>
                    </cols>
                    <sheetData>
                        <row r="1" ht="18"><c r="A1"><v>42</v></c></row>
                    </sheetData>
                </worksheet>
                XML,
        ]);
        $book = Excel::openXlsx($file);
        $sheet = $book->sheet('Sheet1');

        // Row height also triggers the column-width metadata pass.
        self::assertSame(18.0, $sheet->getRowHeight(1));
        self::assertSame(15.0, $sheet->getColumnWidth(1));
        self::assertSame(20.0, $sheet->getColumnWidth(2));
        self::assertSame(20.0, $sheet->getColumnWidth(3));
        self::assertNull($sheet->getColumnWidth(4));
        self::assertSame(25.0, $sheet->getColumnWidth(16384));
        self::assertNull($sheet->getColumnWidth(0));
        self::assertNull($sheet->getColumnWidth(16385));
        $book->close();
    }
}
