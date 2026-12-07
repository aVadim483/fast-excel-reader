<?php

namespace avadim\FastExcelReader;

use avadim\FastExcelReader\Interfaces\InterfaceXmlReader;
use avadim\FastExcelReader\Internal\PackagePath;
use avadim\FastExcelReader\Internal\StreamIO;

/**
 * Class Reader
 *
 * @package avadim\FastExcelReader
 */
class Reader extends \XMLReader implements InterfaceXmlReader
{
    protected bool $alterMode = false;

    protected string $xlsxFile;

    protected ?string $innerFile = null;

    protected ?\ZipArchive $zip;

    protected array $xmlParserProperties = [];

    /** @var string[] */
    protected array $tmpFiles = [];

    /** @var string|null */
    protected static string $tempDir = '';


    /**
     * @param string $file
     * @param array|null $parserProperties
     */
    public function __construct(string $file, ?array $parserProperties = [])
    {
        $this->xlsxFile = $file;
        $this->zip = new \ZipArchive();
        if ($parserProperties) {
            $this->xmlParserProperties = $parserProperties;
        }
    }

    public function __destruct()
    {
        $this->close();
    }

    /**
     * @param string|null $tempDir
     */
    public static function setTempDir(?string $tempDir = '')
    {
        if ($tempDir) {
            self::$tempDir = $tempDir;
            if (!is_dir($tempDir)) {
                $res = @mkdir($tempDir, 0755, true);
                if (!$res) {
                    throw new Exception('Cannot create directory "' . $tempDir . '"');
                }
            }
            self::$tempDir = realpath($tempDir);
        }
        else {
            self::$tempDir = '';
        }
    }

    /**
     * Create an empty temporary file and return its path
     *
     * Honours the directory set by setTempDir(), falling back to the system temp
     * directory (or the current working directory when that is not writable). The
     * caller owns the returned file and is responsible for deleting it; the
     * instance method makeTempFile() wraps this and ties the lifetime to close().
     *
     * @return string
     */
    public static function tempFilename(): string
    {
        $name = uniqid('xlsx_reader_', true);
        if (!self::$tempDir) {
            $tempDir = sys_get_temp_dir();
            if (!is_writable($tempDir)) {
                $tempDir = getcwd();
            }
        }
        else {
            $tempDir = self::$tempDir;
        }
        $filename = $tempDir . '/' . $name . '.tmp';
        if (touch($filename, time(), time()) && is_writable($filename)) {
            return realpath($filename);
        }

        $error = 'Warning: tempdir ' . $tempDir . ' is not writeable';
        if (!self::$tempDir) {
            $error .= ', use ->setTempDir()';
        }
        throw new Exception($error);
    }

    /**
     * @return bool|string
     */
    protected function makeTempFile()
    {
        $filename = self::tempFilename();
        $this->tmpFiles[] = $filename;

        return $filename;
    }

    /**
     * Get list of all entries in the ZIP archive
     *
     * @return array
     */
    public function entryList(): array
    {
        $result = [];

        $zip = new \ZipArchive();
        if (defined('\ZipArchive::RDONLY')) {
            $res = $zip->open($this->xlsxFile, \ZipArchive::RDONLY);
        }
        else {
            $res = $zip->open($this->xlsxFile);
        }
        if ($res === true) {
            for ($i = 0; $i < $zip->numFiles; $i++) {
                $result[] = $zip->getNameIndex($i);
            }
            $zip->close();
        }
        else {
            switch ($res) {
                case \ZipArchive::ER_NOENT:
                    $error = 'No such file';
                    $code = $res;
                    break;
                case \ZipArchive::ER_OPEN:
                    $error = 'Can\'t open file';
                    $code = $res;
                    break;
                case \ZipArchive::ER_READ:
                    $error = '';
                    $code = $res;
                    break;
                case \ZipArchive::ER_NOZIP:
                    $error = 'Not a zip archive';
                    $code = $res;
                    break;
                case \ZipArchive::ER_INCONS:
                    $error = 'Zip archive inconsistent';
                    $code = $res;
                    break;
                case \ZipArchive::ER_MEMORY:
                    $error = 'Malloc failure';
                    $code = $res;
                    break;
                default:
                    $error = 'Unknown error';
                    $code = -1;
            }
            $error = 'Error reading file "' . $this->xlsxFile . '" - ' . $error;
            throw new Exception($error, $code);
        }

        return $result;
    }

    /**
     * Get list of files in the ZIP archive
     *
     * @return array
     */
    public function fileList(): array
    {
        $result = [];
        foreach ($this->entryList() as $entry) {
            if (substr($entry, -1) !== '/') {
                $result[] = $entry;
            }
        }

        return $result;
    }

    /**
     * Open an inner file of the ZIP archive
     *
     * @param string $innerFile
     * @param string|null $encoding
     * @param int|null $options
     *
     * @return bool
     */
    public function openZip(string $innerFile, ?string $encoding = null, ?int $options = null): bool
    {
        if ($options === null) {
            $options = 0;
            if (defined('LIBXML_NONET')) {
                $options = $options | LIBXML_NONET;
            }
            if (defined('LIBXML_COMPACT')) {
                $options = $options | LIBXML_COMPACT;
            }
        }
        // libxml may accept an ambiguous zip:// URI at open(), then fail only
        // during read(). Use the archive stream directly for URI metacharacters.
        $ambiguousPath = strpbrk($this->xlsxFile, '#%?') !== false;
        $result = (!$this->alterMode && !$ambiguousPath) && $this->openXmlWrapper($innerFile, $encoding, $options);
        if (!$result) {
            $result = $this->openXmlStream($innerFile, $encoding, $options);
            $this->alterMode = $result;
        }

        return $result;
    }

    /**
     * @param string $innerFile
     * @param string|null $encoding
     * @param int|null $options
     *
     * @return bool
     */
    protected function openXmlWrapper(string $innerFile, ?string $encoding = null, ?int $options = 0): bool
    {
        $this->innerFile = $innerFile;
        $result = @$this->open('zip://' . $this->xlsxFile . '#' . $innerFile, $encoding, $options);
        if ($result) {
            foreach ($this->xmlParserProperties as $property => $value) {
                $this->setParserProperty($property, $value);
            }
        }

        return (bool)$result;
    }

    /**
     * Opens the INTERNAL XML file from XLSX as XMLReader
     * Example: openXml('xl/workbook.xml')
     *
     * @param string $innerPath
     * @param string|null $encoding
     * @param int|null $options
     *
     * @return bool
     */
    protected function openXmlStream(string $innerPath, ?string $encoding = null, ?int $options = 0): bool
    {
        $this->zip = new \ZipArchive();

        if ($this->zip->open($this->xlsxFile) !== true) {
            throw new Exception('Failed to open archive: ' . $this->xlsxFile);
        }

        $st = null;
        $tmp = null;
        try {
            $st = $this->zip->getStream($innerPath);
            if ($st === false) {
                throw new Exception("Internal file not found: {$innerPath}");
            }
            $tmp = $this->makeTempFile();
            StreamIO::copyToFile($st, $tmp);
            if (!$this->open($tmp, $encoding, $options)) {
                throw new Exception("XMLReader::open() failed to open {$tmp}");
            }
            foreach ($this->xmlParserProperties as $property => $value) {
                $this->setParserProperty($property, $value);
            }

            return true;
        }
        catch (\Throwable $e) {
            parent::close();
            if ($tmp !== null) {
                @unlink($tmp);
                $this->tmpFiles = array_values(array_diff($this->tmpFiles, [$tmp]));
            }
            throw $e;
        }
        finally {
            if (is_resource($st)) {
                fclose($st);
            }
            $this->zip->close();
        }
    }

    /**
     * @return bool
     */
    #[\ReturnTypeWillChange]
    public function close(): bool
    {
        $result = parent::close();
        if ($result) {
            if ($this->innerFile) {
                $this->innerFile = null;
            }
            foreach ($this->tmpFiles as $key => $tmp) {
                if (!is_file($tmp) || @unlink($tmp)) {
                    unset($this->tmpFiles[$key]);
                }
            }
        }

        return $result;
    }

    /**
     * xl/workbook.xml
     *
     * @return bool
     */
    public function openWorkbook(): bool
    {
        return $this->openZip('xl/workbook.xml');
    }

    /**
     * xl/sharedStrings.xml (the file may be missing)
     *
     * @return bool
     */
    public function openSharedStrings(): bool
    {
        return in_array('xl/sharedStrings.xml', $this->fileList(), true)
            && $this->openZip('xl/sharedStrings.xml');
    }

    /**
     * Returns a list of sheets from workbook.xml: [[name, sheetId, rId] ...]
     *
     * @return array
     */
    public function sheetList(): array
    {
        $sheets = [];
        $this->openWorkbook();

        while ($this->read()) {
            if ($this->nodeType === \XMLReader::ELEMENT && $this->name === 'sheet') {
                $sheets[] = [
                    'name' => $this->getAttribute('name'),
                    'sheetId' => $this->getAttribute('sheetId'),
                    'rId' => $this->getAttribute('r:id'),
                ];
            }
        }
        $this->close();

        return $sheets;
    }

    /**
     * Open a sheet by index (0..n-1) or name (string).
     * Automatically reads workbook.xml.rels to map rId -> worksheets/sheetN.xml
     *
     * @param int $index
     *
     * @return bool
     */
    public function openSheetByIndex(int $index): bool
    {
        $sheets = $this->sheetList();
        if (!isset($sheets[$index])) {
            throw new Exception("Sheet with index {$index} not found");
        }
        return $this->openSheetByRelId($sheets[$index]['rId']);
    }

    /**
     * @param string $name
     *
     * @return bool
     */
    public function openSheetByName(string $name): bool
    {
        foreach ($this->sheetList() as $s) {
            if ($s['name'] === $name) {
                return $this->openSheetByRelId($s['rId']);
            }
        }
        throw new Exception("Sheet named '{$name}' not found");
    }

    /**
     * Opens xl/_rels/workbook.xml.rels and finds Target by rId
     *
     * @param string $rId
     *
     * @return bool
     */
    protected function openSheetByRelId(string $rId): bool
    {
        $this->openZip('xl/_rels/workbook.xml.rels');
        $target = null;

        while ($this->read()) {
            if ($this->nodeType === \XMLReader::ELEMENT && $this->name === 'Relationship') {
                if ($this->getAttribute('Id') === $rId
                    && strcasecmp((string)$this->getAttribute('TargetMode'), 'External') !== 0) {
                    $target = $this->getAttribute('Target'); // "worksheets/sheet1.xml"
                    break;
                }
            }
        }
        $this->close();

        if ($target === null) {
            throw new Exception("Target not found by rId={$rId} in workbook.xml.rels");
        }

        $inner = PackagePath::resolve('xl/workbook.xml', $target);

        return $this->openZip($inner);
    }

    /**
     * @param string $tagName
     *
     * @return bool
     */
    public function seekOpenTag(string $tagName): bool
    {
        while ($this->read()) {
            if ($this->nodeType === \XMLReader::ELEMENT && $this->name === $tagName) {
                return true;
            }
        }
        return false;
    }

    /** @internal Read the current element's attributes and leave the cursor on the element. */
    public function attributes(): array
    {
        $attributes = [];
        if ($this->moveToFirstAttribute()) {
            do {
                $attributes[$this->name] = $this->value;
            } while ($this->moveToNextAttribute());
            $this->moveToElement();
        }

        return $attributes;
    }

    public function validate()
    {
        $this->setParserProperty(self::VALIDATE, true);
        foreach ($this->fileList() as $file) {
            echo $file, '<br>';
        }
    }
}

// EOF
