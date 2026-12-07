<?php

declare(strict_types=1);

namespace avadim\FastExcelReader\Tests;

use avadim\FastExcelReader\Excel;
use avadim\FastExcelReader\Tests\Support\TemporaryFilesTestCase;

final class XlsxVisibilityAndProtectionTest extends TemporaryFilesTestCase
{
    private const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

    private function worksheet(string $content): string
    {
        return '<worksheet xmlns="' . self::SPREADSHEET_NS . '">' . $content . '</worksheet>';
    }

    public function testVisibilityUsesPhysicalRowsAndWholeColumnRanges(): void
    {
        $file = $this->workbook([
            'xl/worksheets/sheet1.xml' => $this->worksheet(<<<'XML'
                <dimension ref="A1:F7"/>
                <sheetFormatPr defaultRowHeight="15" zeroHeight="true"/>
                <cols>
                    <col min="2" max="4" width="15" hidden="true"/>
                    <col min="5" max="6" width="15" hidden="false"/>
                </cols>
                <sheetData>
                    <row r="1"><c r="A1"><v>10</v></c></row>
                    <row r="2" hidden="1"/>
                    <row r="4" hidden="0"/>
                    <row r="7" hidden="true"><c r="A7"><v>70</v></c></row>
                </sheetData>
                XML),
            'xl/worksheets/sheet2.xml' => $this->worksheet('<sheetData><row r="2" hidden="false"/></sheetData>'),
        ]);
        $book = Excel::openXlsx($file);
        $sheet = $book->sheet('Sheet1')->setReadArea('A4:A4');

        self::assertFalse($sheet->isRowHidden(1));
        self::assertTrue($sheet->isRowHidden(2));
        self::assertTrue($sheet->isRowHidden(3));
        self::assertFalse($sheet->isRowHidden(4));
        self::assertTrue($sheet->isRowHidden(7));
        self::assertFalse($sheet->isRowHidden(0));
        self::assertFalse($sheet->isRowHidden(1048577));
        self::assertFalse($sheet->isColumnHidden('A'));
        self::assertTrue($sheet->isColumnHidden(2));
        self::assertTrue($sheet->isColumnHidden('c'));
        self::assertTrue($sheet->isColumnHidden('4'));
        self::assertFalse($sheet->isColumnHidden('E'));
        self::assertFalse($sheet->isColumnHidden('XFE'));
        self::assertFalse($sheet->isColumnHidden('B2'));
        self::assertSame(['min' => '2', 'max' => '4', 'width' => '15', 'hidden' => 'true'], $sheet->getColumnAttributes('C'));

        self::assertSame([1, 2, 4, 7], array_keys($sheet->getAllRowAttributes()));
        self::assertSame('1', $sheet->getRowAttributes(2)['hidden']);
        self::assertTrue($sheet->isRowHidden(3));
        $otherSheet = $book->sheet('Filters');
        self::assertSame('false', $otherSheet->getRowAttributes(2)['hidden']);
        self::assertFalse($otherSheet->isRowHidden(2));
        self::assertFalse($otherSheet->isRowHidden(3));
        self::assertFalse($otherSheet->isColumnHidden('B'));
        $book->close();
    }

    public function testSkippingHiddenRowsWorksWithHeadersAndLimits(): void
    {
        $file = $this->workbook([
            'xl/worksheets/sheet1.xml' => $this->worksheet(<<<'XML'
                <dimension ref="A1:A6"/>
                <sheetData>
                    <row r="1" hidden="1"><c r="A1" t="inlineStr"><is><t>ignored</t></is></c></row>
                    <row r="2"><c r="A2" t="inlineStr"><is><t>name</t></is></c></row>
                    <row r="3" hidden="true"/>
                    <row r="4" hidden="false"><c r="A4" t="inlineStr"><is><t>Alice</t></is></c></row>
                    <row r="5" hidden="true"><c r="A5" t="inlineStr"><is><t>ignored</t></is></c></row>
                    <row r="6"><c r="A6" t="inlineStr"><is><t>Bob</t></is></c></row>
                </sheetData>
                XML),
        ]);
        $book = Excel::openXlsx($file);
        $sheet = $book->sheet();

        self::assertSame(['A' => 'ignored'], $sheet->readFirstRow());
        self::assertSame($sheet, $sheet->skipHiddenRows());
        self::assertSame([2 => ['A' => 'name']], iterator_to_array($sheet->nextRow([], 0, false, 1)));
        self::assertSame([4 => ['name' => 'Alice'], 6 => ['name' => 'Bob']], $sheet->readRows(true));
        self::assertSame([2, 4, 6], array_keys(iterator_to_array($sheet->nextRow([], Excel::RESULT_MODE_ROW))));
        self::assertSame([1, 2, 3, 4, 5, 6], array_keys($sheet->getAllRowAttributes()));
        self::assertSame(['A' => 'ignored'], $sheet->skipHiddenRows(false)->readFirstRow());
        $book->close();
    }

    public function testReadingProtectionAndRowMetadataDoesNotMoveTheRowIterator(): void
    {
        $file = $this->workbook([
            'xl/workbook.xml' => '<workbook xmlns="' . self::SPREADSHEET_NS . '" '
                . 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                . '<workbookProtection lockStructure="0" lockWindows="false" lockRevision="true"/>'
                . '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/>'
                . '<sheet name="Filters" sheetId="2" r:id="rId2"/></sheets></workbook>',
            'xl/worksheets/sheet1.xml' => $this->worksheet(<<<'XML'
                <dimension ref="A1:B2"/>
                <sheetData>
                    <row r="1"><c r="A1"><v>10</v></c></row>
                    <row r="2" hidden="1"><c r="A2"><v>20</v></c></row>
                </sheetData>
                <sheetProtection sheet="true" objects="0" formatCells="false"/>
                <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
                XML),
            'xl/worksheets/sheet2.xml' => $this->worksheet('<sheetData/><sheetProtection sheet="0"/>'),
        ]);
        $book = Excel::openXlsx($file);
        $sheet = $book->sheet('Sheet1');
        $iterator = $sheet->nextRow();
        self::assertSame(['A' => 10], $iterator->current());
        self::assertSame(['lockStructure' => '0', 'lockWindows' => 'false', 'lockRevision' => 'true'], $book->getProtection());
        self::assertTrue($book->isProtected());
        self::assertSame(['sheet' => 'true', 'objects' => '0', 'formatCells' => 'false'], $sheet->getProtection());
        self::assertTrue($sheet->isProtected());
        self::assertTrue($sheet->isRowHidden(2));
        self::assertSame('1', $sheet->getRowAttributes(2)['hidden']);
        self::assertSame(['A1' => 'A1:B1'], $sheet->getMergedCells());
        $iterator->next();
        self::assertSame(['A' => 20], $iterator->current());
        $iterator->next();
        self::assertFalse($iterator->valid());

        $emptySheet = $book->sheet('Filters');
        self::assertSame([], $emptySheet->getMergedCells());
        self::assertSame(['sheet' => '0'], $emptySheet->getProtection());
        self::assertFalse($emptySheet->isProtected());
        self::assertSame([], $emptySheet->getAllRowAttributes());
        $book->close();
    }

    public function testMissingProtectionReturnsEmptyAttributes(): void
    {
        $book = Excel::openXlsx($this->workbook());

        self::assertSame([], $book->getProtection());
        self::assertFalse($book->isProtected());
        self::assertSame([], $book->sheet()->getProtection());
        self::assertFalse($book->sheet()->isProtected());
        $book->close();
    }
}
