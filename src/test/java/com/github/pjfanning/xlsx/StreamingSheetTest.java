package com.github.pjfanning.xlsx;

import com.github.pjfanning.xlsx.exceptions.MissingSheetException;
import com.github.pjfanning.xlsx.impl.XlsxHyperlink;
import org.apache.commons.io.IOUtils;
import org.apache.commons.io.output.UnsynchronizedByteArrayOutputStream;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.PaneInformation;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFHyperlink;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.AfterClass;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCol;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.CTCols;
import org.junit.BeforeClass;
import org.junit.Test;

import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.util.Iterator;
import java.util.List;
import java.util.Locale;
import java.util.NoSuchElementException;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;
import java.util.zip.ZipOutputStream;

import static com.github.pjfanning.xlsx.TestUtils.getInputStream;
import static com.github.pjfanning.xlsx.TestUtils.nextRow;
import static org.junit.Assert.*;

public class StreamingSheetTest {
  private static Locale defaultLocale;

  @BeforeClass
  public static void init() {
    defaultLocale = Locale.getDefault();
    Locale.setDefault(Locale.ENGLISH);
  }

  @AfterClass
  public static void tearDown() {
    Locale.setDefault(defaultLocale);
  }

  @Test
  public void testLastRowNum() throws Exception {
    try(
        InputStream is = getInputStream("large.xlsx");
        Workbook workbook = StreamingReader.builder().open(is)
    ) {
      assertEquals(1, workbook.getNumberOfSheets());
      Sheet sheet = workbook.getSheetAt(0);
      assertEquals(0, sheet.getFirstRowNum());
      assertEquals(24, sheet.getLastRowNum());
      assertEquals(workbook, sheet.getWorkbook());
    }

    try(
        InputStream is = getInputStream("empty_sheet.xlsx");
        Workbook workbook = StreamingReader.builder().open(is)
    ) {
      assertEquals(1, workbook.getNumberOfSheets());
      Sheet sheet = workbook.getSheetAt(0);
      assertEquals(0, sheet.getFirstRowNum());
      assertEquals(0, sheet.getLastRowNum());
      assertEquals(workbook, sheet.getWorkbook());
    }
  }

  @Test(expected = MissingSheetException.class)
  public void testMissingSheet() throws Exception {
    try(
            InputStream is = getInputStream("empty_sheet.xlsx");
            Workbook workbook = StreamingReader.builder().open(is)
    ) {
      Sheet sheet = workbook.getSheet("non-existent");
    }
  }

  @Test(expected = MissingSheetException.class)
  public void testMissingSheetIndex() throws Exception {
    try(
            InputStream is = getInputStream("empty_sheet.xlsx");
            Workbook workbook = StreamingReader.builder().open(is)
    ) {
      Sheet sheet = workbook.getSheetAt(1000);
    }
  }

  @Test
  public void testSheetIndexForMissingSheet() throws Exception {
    try(
            InputStream is = getInputStream("empty_sheet.xlsx");
            Workbook workbook = StreamingReader.builder().open(is)
    ) {
      assertEquals(-1, workbook.getSheetIndex("non-existent"));
    }
  }

  @Test
  public void testEmptyCellShouldHaveGeneralStyle() throws Exception {
    try(
        InputStream is = getInputStream("large.xlsx");
        Workbook workbook = StreamingReader.builder().open(is)
    ) {
      assertEquals(1, workbook.getNumberOfSheets());
      Sheet sheet = workbook.getSheetAt(0);
      Row row = sheet.iterator().next();
      assertEquals(CellType.NUMERIC, row.getCell(0).getCellType());
      assertNotNull(row.getCell(0).getCellStyle());
    }
  }

  @Test
  public void testMergedRegion() throws IOException {
    try (UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()) {
      try (XSSFWorkbook wb = new XSSFWorkbook()) {
        XSSFSheet sheet = wb.createSheet();
        CellRangeAddress region = new CellRangeAddress(1, 1, 1, 2);
        assertEquals(0, sheet.addMergedRegion(region));
        wb.write(bos);
      }
      try (Workbook workbook = StreamingReader.builder().open(bos.toInputStream())) {
        Sheet sheet = workbook.getSheetAt(0);
        for (Row row : sheet) {
          //need to iterate over all rows before merged region data is read (it is at end of sheet data)
        }
        assertEquals(1, sheet.getMergedRegions().size());
        assertEquals(1, sheet.getNumMergedRegions());
        for (Row row : sheet) {
          //iterate again to make sure we don't duplicate the merged region data
        }
        assertEquals(1, sheet.getMergedRegions().size());
        assertEquals(1, sheet.getNumMergedRegions());
      }
    }
  }

  @Test
  public void testMergedRegionIndexOutOfRange() throws IOException {
    try (UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()) {
      try (XSSFWorkbook wb = new XSSFWorkbook()) {
        XSSFSheet sheet = wb.createSheet();
        assertEquals(0, sheet.addMergedRegion(new CellRangeAddress(1, 1, 1, 2)));
        wb.write(bos);
      }
      try (Workbook workbook = StreamingReader.builder().open(bos.toInputStream())) {
        Sheet sheet = workbook.getSheetAt(0);
        for (Row row : sheet) {
          //need to iterate over all rows before merged region data is read (it is at end of sheet data)
        }
        assertEquals(1, sheet.getNumMergedRegions());
        assertNotNull(sheet.getMergedRegion(0));
        //index == size used to raise IndexOutOfBoundsException instead
        assertThrows(NoSuchElementException.class, () -> sheet.getMergedRegion(1));
        assertThrows(NoSuchElementException.class, () -> sheet.getMergedRegion(-1));
      }
    }
  }

  @Test
  public void testSheetIndexEqualToSheetCount() throws Exception {
    try(
            InputStream is = getInputStream("empty_sheet.xlsx");
            Workbook workbook = StreamingReader.builder().open(is)
    ) {
      int numberOfSheets = workbook.getNumberOfSheets();
      assertEquals(1, numberOfSheets);
      //index == number of sheets used to raise IndexOutOfBoundsException instead
      assertThrows(MissingSheetException.class, () -> workbook.getSheetAt(numberOfSheets));
      assertThrows(MissingSheetException.class, () -> workbook.getSheetAt(-1));
    }
  }

  // This sheet has a <col> element with no min/max attributes. It used to trigger a
  // NullPointerException; the bad element should be ignored and the valid ones still applied.
  @Test
  public void testColWithoutMinAndMaxIgnored() throws Exception {
    try(
            InputStream is = getInputStream("col_missing_min_max.xlsx");
            Workbook wb = StreamingReader.builder().open(is)
    ) {
      Sheet sheet = wb.getSheetAt(0);
      for (Row row : sheet) {
        assertNotNull(row);
      }
      assertEquals(5120, sheet.getColumnWidth(0));
      assertEquals(2048, sheet.getColumnWidth(1));
      assertEquals(0, sheet.getColumnWidth(2));
      assertFalse(sheet.isColumnHidden(0));
      assertTrue(sheet.isColumnHidden(2));
    }
  }

  // A <col> element whose range goes beyond the columns that xlsx supports should only be
  // applied to the columns that can exist.
  @Test(timeout = 30000)
  public void testColWithOversizedRangeIsTruncated() throws Exception {
    try (
            XSSFWorkbook xssfWorkbook = new XSSFWorkbook();
            UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()
    ) {
      XSSFSheet xssfSheet = xssfWorkbook.createSheet("s1");
      xssfSheet.createRow(0).createCell(0).setCellValue("a");
      CTCols cols = xssfSheet.getCTWorksheet().addNewCols();
      CTCol hiddenCol = cols.addNewCol();
      hiddenCol.setMin(2);
      hiddenCol.setMax(2_000_000_000L);
      hiddenCol.setHidden(true);
      hiddenCol.setWidth(8);
      CTCol zeroMinCol = cols.addNewCol();
      zeroMinCol.setMin(0);
      zeroMinCol.setMax(1);
      zeroMinCol.setWidth(20);
      zeroMinCol.setCustomWidth(true);
      xssfWorkbook.write(bos);
      try (Workbook wb = StreamingReader.builder().open(bos.toInputStream())) {
        Sheet sheet = wb.getSheetAt(0);
        int rowCount = 0;
        for (Row row : sheet) {
          assertNotNull(row);
          rowCount++;
        }
        assertEquals(1, rowCount);
        int lastColumnIndex = SpreadsheetVersion.EXCEL2007.getLastColumnIndex();
        assertEquals(5120, sheet.getColumnWidth(0));
        assertFalse(sheet.isColumnHidden(0));
        assertTrue(sheet.isColumnHidden(1));
        assertEquals(2048, sheet.getColumnWidth(lastColumnIndex));
        assertTrue(sheet.isColumnHidden(lastColumnIndex));
        assertFalse(sheet.isColumnHidden(lastColumnIndex + 1));
      }
    }
  }

  // A row with an r attribute that is not a valid row number used to cause a NumberFormatException
  // (or a negative row number). Such a row is now treated as following on from the previous row.
  @Test
  public void testRowWithInvalidRowNumber() throws Exception {
    for (String badRowNum : new String[]{"abc", "0", "-5", ""}) {
      byte[] xlsx = replaceInSheetXml(createThreeRowWorkbook(), "<row r=\"2\"", "<row r=\"" + badRowNum + "\"");
      try (Workbook wb = StreamingReader.builder().open(new ByteArrayInputStream(xlsx))) {
        Iterator<Row> rowIterator = wb.getSheetAt(0).rowIterator();
        Row row0 = nextRow(rowIterator);
        assertEquals(0, row0.getRowNum());
        assertEquals("r0", row0.getCell(0).getStringCellValue());
        Row row1 = nextRow(rowIterator);
        assertEquals("row number when r=[" + badRowNum + "]", 1, row1.getRowNum());
        assertEquals("r1", row1.getCell(0).getStringCellValue());
        Row row2 = nextRow(rowIterator);
        assertEquals(2, row2.getRowNum());
        assertEquals("r2", row2.getCell(0).getStringCellValue());
        assertFalse(rowIterator.hasNext());
      }
    }
  }

  // A dimension element with a ref that does not start with a valid column should not stop the
  // sheet from being read or affect the column numbers of the cells.
  @Test
  public void testDimensionWithInvalidRef() throws Exception {
    for (String badRef : new String[]{"1:3", ":", "$A$1:$A$3", "ZZZZZZZZZZZZ1:A3", "\u00e91:A3"}) {
      byte[] xlsx = replaceInSheetXml(createThreeRowWorkbook(), "<dimension ref=\"A1:A3\"", "<dimension ref=\"" + badRef + "\"");
      //remove the cell references so that the column numbers are derived from the dimension
      xlsx = replaceInSheetXml(xlsx, "<c r=\"A2\"", "<c");
      try (Workbook wb = StreamingReader.builder().open(new ByteArrayInputStream(xlsx))) {
        int rowCount = 0;
        for (Row row : wb.getSheetAt(0)) {
          assertEquals("first cell num when ref=[" + badRef + "]", 0, row.getFirstCellNum());
          assertEquals("r" + rowCount, row.getCell(0).getStringCellValue());
          rowCount++;
        }
        assertEquals(3, rowCount);
      }
    }
  }

  private static byte[] createThreeRowWorkbook() throws IOException {
    try (
            XSSFWorkbook xssfWorkbook = new XSSFWorkbook();
            UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()
    ) {
      XSSFSheet xssfSheet = xssfWorkbook.createSheet("s1");
      for (int i = 0; i < 3; i++) {
        xssfSheet.createRow(i).createCell(0).setCellValue("r" + i);
      }
      xssfWorkbook.write(bos);
      return bos.toByteArray();
    }
  }

  // rewrites the xlsx, replacing some text in the XML of the first sheet (the text must be present)
  private static byte[] replaceInSheetXml(byte[] xlsx, String target, String replacement) throws IOException {
    boolean replaced = false;
    try (
            ZipInputStream zis = new ZipInputStream(new ByteArrayInputStream(xlsx));
            UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()
    ) {
      try (ZipOutputStream zos = new ZipOutputStream(bos)) {
        ZipEntry entry;
        while ((entry = zis.getNextEntry()) != null) {
          byte[] data = IOUtils.toByteArray(zis);
          if (entry.getName().equals("xl/worksheets/sheet1.xml")) {
            String xml = new String(data, StandardCharsets.UTF_8);
            replaced = xml.contains(target);
            data = xml.replace(target, replacement).getBytes(StandardCharsets.UTF_8);
          }
          zos.putNextEntry(new ZipEntry(entry.getName()));
          zos.write(data);
          zos.closeEntry();
        }
      }
      assertTrue("sheet XML should contain " + target, replaced);
      return bos.toByteArray();
    }
  }

  // The parsed cell reference behind a hyperlink is cached, so repeated calls to the
  // row/column getters must keep returning the same answer.
  @Test
  public void testHyperlinkBoundsAreStableAcrossCalls() throws Exception {
    try(
            InputStream is = getInputStream("59775.xlsx");
            Workbook wb = StreamingReader.builder().setReadHyperlinks(true).open(is)
    ) {
      Sheet sheet = wb.getSheetAt(0);
      for (Row row : sheet) {
        //hyperlink data is at the end of the sheet, so it has to be fully read first
      }
      List<? extends Hyperlink> links = sheet.getHyperlinkList();
      assertFalse(links.isEmpty());
      for (Hyperlink link : links) {
        int firstRow = link.getFirstRow();
        int lastRow = link.getLastRow();
        int firstColumn = link.getFirstColumn();
        int lastColumn = link.getLastColumn();
        for (int i = 0; i < 3; i++) {
          assertEquals(firstRow, link.getFirstRow());
          assertEquals(lastRow, link.getLastRow());
          assertEquals(firstColumn, link.getFirstColumn());
          assertEquals(lastColumn, link.getLastColumn());
        }
        assertTrue(lastRow >= firstRow);
        assertTrue(lastColumn >= firstColumn);
      }
    }
  }

  @Test
  public void testRowIteratorNext() throws Exception {
    try(
            InputStream is = getInputStream("large.xlsx");
            Workbook workbook = StreamingReader.builder().rowCacheSize(5).open(is)
    ) {
      assertEquals(1, workbook.getNumberOfSheets());
      Sheet sheet = workbook.getSheetAt(0);
      Iterator<Row> iter = sheet.rowIterator();
      int count = 0;
      while(iter.hasNext()) {
        iter.next();
        count++;
      }
      assertEquals(25, count);
    }
  }

  @Test
  public void testHyperlinksEnabled() throws Exception {
    try (
            InputStream is = getInputStream("59775.xlsx");
            Workbook workbook = StreamingReader.builder().setReadHyperlinks(true).open(is)
    ) {
      Sheet sheet = workbook.getSheetAt(0);
      Iterator<Row> rowIterator = sheet.rowIterator();
      Cell a2 = null, a3 = null, a4 = null, a7 = null, a8 = null, a9 = null, a12 = null;
      while(rowIterator.hasNext()) {
        Row row = nextRow(rowIterator);
        if (row.getRowNum() == 1) {
          a2 = row.getCell(0);
        } else if (row.getRowNum() == 2) {
          a3 = row.getCell(0);
        } else if (row.getRowNum() == 3) {
          a4 = row.getCell(0);
        } else if (row.getRowNum() == 6) {
          a7 = row.getCell(0);
        } else if (row.getRowNum() == 7) {
          a8 = row.getCell(0);
        } else if (row.getRowNum() == 8) {
          a9 = row.getCell(0);
        } else if (row.getRowNum() == 11) {
          a12 = row.getCell(0);
        }
      }

      assertNotNull( "a2 found", a2);
      assertNotNull( "a3 found", a3);
      assertNotNull( "a4 found", a4);
      assertNotNull( "a7 found", a7);
      assertNotNull( "a8 found", a8);
      assertNotNull( "a9 found", a9);
      assertNotNull( "a12 found", a12);

      assertEquals("http://google.com", a2.getStringCellValue());
      assertEquals("https://apache.org/", a3.getStringCellValue());
      assertEquals("https://en.wikipedia.org/", a4.getStringCellValue());
      assertEquals("http://twitter.com/#!/apacheorg", a7.getStringCellValue());
      assertEquals("http://www.bailii.org/databases.html#ie", a8.getStringCellValue());
      assertEquals("https://en.wikipedia.org/wiki/Apache_POI#See_also", a9.getStringCellValue());
      assertEquals("#Sheet1", a12.getStringCellValue());

      for (Row row : sheet) {
        //iterate again to make sure we don't duplicate the hyperlink data
      }

      List<? extends Hyperlink> hps = sheet.getHyperlinkList();
      assertEquals(7, hps.size());

      CellAddress A2 = new CellAddress("A2");
      CellAddress A3 = new CellAddress("A3");
      CellAddress A4 = new CellAddress("A4");
      CellAddress A7 = new CellAddress("A7");
      CellAddress A8 = new CellAddress("A8");
      CellAddress A9 = new CellAddress("A9");
      CellAddress A12 = new CellAddress("A12");

      XlsxHyperlink link1 = (XlsxHyperlink)sheet.getHyperlink(A2);
      assertEquals("A2", link1.getCellRef());
      assertEquals(HyperlinkType.URL, link1.getType());
      assertEquals("http://google.com/", link1.getAddress());
      assertEquals(null, link1.getLocation());
      assertTrue(hps.contains(link1));

      XlsxHyperlink link2 = (XlsxHyperlink)sheet.getHyperlink(A3);
      assertEquals("A3", link2.getCellRef());
      assertEquals(HyperlinkType.URL, link2.getType());
      assertEquals("https://apache.org/", link2.getAddress());
      assertEquals(null, link2.getLocation());
      assertTrue(hps.contains(link2));

      XlsxHyperlink link3 = (XlsxHyperlink)sheet.getHyperlink(A4);
      assertEquals("A4", link3.getCellRef());
      assertEquals(HyperlinkType.URL, link3.getType());
      assertEquals("https://en.wikipedia.org/", link3.getAddress());
      assertEquals(null, link3.getLocation());
      assertTrue(hps.contains(link3));

      XlsxHyperlink link4 = (XlsxHyperlink)sheet.getHyperlink(A7);
      assertEquals("A7", link4.getCellRef());
      assertEquals(HyperlinkType.URL, link4.getType());
      assertEquals("http://twitter.com/#!/apacheorg", link4.getAddress());
      assertEquals("!/apacheorg", link4.getLocation());
      assertTrue(hps.contains(link4));

      XlsxHyperlink link5 = (XlsxHyperlink)sheet.getHyperlink(A8);
      assertEquals("A8", link5.getCellRef());
      assertEquals(HyperlinkType.URL, link5.getType());
      assertEquals("http://www.bailii.org/databases.html#ie", link5.getAddress());
      assertEquals("ie", link5.getLocation());
      assertTrue(hps.contains(link5));

      XlsxHyperlink link6 = (XlsxHyperlink)sheet.getHyperlink(A9);
      assertEquals("A9", link6.getCellRef());
      assertEquals(HyperlinkType.URL, link6.getType());
      assertEquals("https://en.wikipedia.org/wiki/Apache_POI#See_also", link6.getAddress());
      assertEquals("See_also", link6.getLocation());
      assertTrue(hps.contains(link6));

      XlsxHyperlink link7 = (XlsxHyperlink)sheet.getHyperlink(A12);
      assertEquals("A12", link7.getCellRef());
      assertEquals(HyperlinkType.DOCUMENT, link7.getType());
      assertEquals("Sheet1", link7.getAddress());
      assertEquals("Sheet1", link7.getLocation());
      assertTrue(hps.contains(link7));

      assertEquals(hps, sheet.getHyperlinkList());

      XlsxHyperlink link1a = (XlsxHyperlink) link1.copy();
      assertEquals(link1, link1a);
      assertEquals(link1.hashCode(), link1a.hashCode());

      XSSFHyperlink link1b = link1.createXSSFHyperlink();
      assertEquals(link1.getAddress(), link1b.getAddress());
      assertEquals(link1.getLocation(), link1b.getLocation());
      assertEquals(link1.getCellRef(), link1b.getCellRef());
      assertEquals(link1.getType(), link1b.getType());
      assertEquals(link1.getLabel(), link1b.getLabel());
      assertEquals(link1.getTooltip(), link1b.getTooltip());

      XSSFHyperlink link4b = link4.createXSSFHyperlink();
      assertEquals(link4.getAddress(), link4b.getAddress() + "#" + link4b.getLocation());
      assertEquals(link4.getLocation(), link4b.getLocation());
      assertEquals(link4.getCellRef(), link4b.getCellRef());
      assertEquals(link4.getType(), link4b.getType());
      assertEquals(link4.getLabel(), link4b.getLabel());
      assertEquals(link4.getTooltip(), link4b.getTooltip());
    }
  }

  @Test
  public void testXSSFHyperlinks() throws Exception {
    try (
            InputStream is = getInputStream("59775.xlsx");
            XSSFWorkbook workbook = new XSSFWorkbook(is)
    ) {
      XSSFSheet sheet = workbook.getSheetAt(0);
      Iterator<Row> rowIterator = sheet.rowIterator();
      Cell a2 = null, a3 = null, a4 = null, a7 = null, a8 = null, a9 = null, a12 = null;
      while(rowIterator.hasNext()) {
        Row row = nextRow(rowIterator);
        if (row.getRowNum() == 1) {
          a2 = row.getCell(0);
        } else if (row.getRowNum() == 2) {
          a3 = row.getCell(0);
        } else if (row.getRowNum() == 3) {
          a4 = row.getCell(0);
        } else if (row.getRowNum() == 6) {
          a7 = row.getCell(0);
        } else if (row.getRowNum() == 7) {
          a8 = row.getCell(0);
        } else if (row.getRowNum() == 8) {
          a9 = row.getCell(0);
        } else if (row.getRowNum() == 11) {
          a12 = row.getCell(0);
        }
      }

      assertNotNull( "a2 found", a2);
      assertNotNull( "a3 found", a3);
      assertNotNull( "a4 found", a4);
      assertNotNull( "a7 found", a7);
      assertNotNull( "a8 found", a8);
      assertNotNull( "a9 found", a9);
      assertNotNull( "a12 found", a12);

      assertEquals("http://google.com", a2.getStringCellValue());
      assertEquals("https://apache.org/", a3.getStringCellValue());
      assertEquals("https://en.wikipedia.org/", a4.getStringCellValue());
      assertEquals("http://twitter.com/#!/apacheorg", a7.getStringCellValue());
      assertEquals("http://www.bailii.org/databases.html#ie", a8.getStringCellValue());
      assertEquals("https://en.wikipedia.org/wiki/Apache_POI#See_also", a9.getStringCellValue());
      assertEquals("#Sheet1", a12.getStringCellValue());

      for (Row row : sheet) {
        //iterate again to make sure we don't duplicate the hyperlink data
      }

      List<? extends Hyperlink> hps = sheet.getHyperlinkList();
      assertEquals(7, hps.size());

      CellAddress A2 = new CellAddress("A2");
      CellAddress A3 = new CellAddress("A3");
      CellAddress A4 = new CellAddress("A4");
      CellAddress A7 = new CellAddress("A7");
      CellAddress A8 = new CellAddress("A8");
      CellAddress A9 = new CellAddress("A9");
      CellAddress A12 = new CellAddress("A12");

      XSSFHyperlink link1 = sheet.getHyperlink(A2);
      assertEquals("A2", link1.getCellRef());
      assertEquals(HyperlinkType.URL, link1.getType());
      assertEquals("http://google.com/", link1.getAddress());
      assertEquals(null, link1.getLocation());
      assertTrue(hps.contains(link1));

      XSSFHyperlink link2 = sheet.getHyperlink(A3);
      assertEquals("A3", link2.getCellRef());
      assertEquals(HyperlinkType.URL, link2.getType());
      assertEquals("https://apache.org/", link2.getAddress());
      assertEquals(null, link2.getLocation());
      assertTrue(hps.contains(link2));

      XSSFHyperlink link3 = sheet.getHyperlink(A4);
      assertEquals("A4", link3.getCellRef());
      assertEquals(HyperlinkType.URL, link3.getType());
      assertEquals("https://en.wikipedia.org/", link3.getAddress());
      assertEquals(null, link3.getLocation());
      assertTrue(hps.contains(link3));

      XSSFHyperlink link4 = sheet.getHyperlink(A7);
      assertEquals("A7", link4.getCellRef());
      assertEquals(HyperlinkType.URL, link4.getType());
      assertEquals("http://twitter.com/#!/apacheorg", link4.getAddress());
      assertEquals("!/apacheorg", link4.getLocation());
      assertTrue(hps.contains(link4));

      XSSFHyperlink link5 = sheet.getHyperlink(A8);
      assertEquals("A8", link5.getCellRef());
      assertEquals(HyperlinkType.URL, link5.getType());
      assertEquals("http://www.bailii.org/databases.html#ie", link5.getAddress());
      assertEquals("ie", link5.getLocation());
      assertTrue(hps.contains(link5));

      XSSFHyperlink link6 = sheet.getHyperlink(A9);
      assertEquals("A9", link6.getCellRef());
      assertEquals(HyperlinkType.URL, link6.getType());
      assertEquals("https://en.wikipedia.org/wiki/Apache_POI#See_also", link6.getAddress());
      assertEquals("See_also", link6.getLocation());
      assertTrue(hps.contains(link6));

      XSSFHyperlink link7 = sheet.getHyperlink(A12);
      assertEquals("A12", link7.getCellRef());
      assertEquals(HyperlinkType.DOCUMENT, link7.getType());
      assertEquals("Sheet1", link7.getAddress());
      assertEquals("Sheet1", link7.getLocation());
      assertTrue(hps.contains(link7));

      assertEquals(hps, sheet.getHyperlinkList());
    }
  }


  @Test
  public void testHyperlinksDisabled() throws Exception {
    try (
            InputStream is = getInputStream("59775.xlsx");
            Workbook workbook = StreamingReader.builder().open(is)
    ) {
      Sheet sheet = workbook.getSheetAt(0);
      Iterator<Row> rowIterator = sheet.rowIterator();
      while(rowIterator.hasNext()) {
        nextRow(rowIterator);
        //ignore - just need to read through all rows
      }
      try {
        sheet.getHyperlinkList();
        fail("expected IllegalStateException");
      } catch (IllegalStateException ise) {
        //expected
      }
    }
  }

  @Test
  public void testSharedHyperlink() throws Exception {
    try (
            InputStream is = getInputStream("sharedhyperlink.xlsx");
            Workbook workbook = StreamingReader.builder().setReadHyperlinks(true).open(is)
    ) {
      Sheet sheet = workbook.getSheetAt(0);
      Iterator<Row> rowIterator = sheet.rowIterator();
      while(rowIterator.hasNext()) {
        nextRow(rowIterator);
      }

      Hyperlink hyperlink3 = sheet.getHyperlink(new CellAddress("A3"));
      Hyperlink hyperlink4 = sheet.getHyperlink(new CellAddress("A4"));
      Hyperlink hyperlink5 = sheet.getHyperlink(new CellAddress("A5"));
      assertNotNull("hyperlink found?", hyperlink3);
      assertEquals(hyperlink3, hyperlink4);
      assertEquals(hyperlink3, hyperlink5);
    }
  }

  @Test
  public void testGetActiveCell() throws Exception {
    try (
            InputStream is = getInputStream("59775.xlsx");
            Workbook workbook = StreamingReader.builder().open(is)
    ) {
      Sheet sheet = workbook.getSheetAt(0);
      nextRow(sheet.rowIterator()); //need to force a read of first row before getActiveCell works
      assertEquals(new CellAddress("B2"), sheet.getActiveCell());
    }
  }

  @Test
  public void testCustomWidthAndHeight() throws IOException {
    try (
            InputStream is = getInputStream("WidthsAndHeights.xlsx");
            Workbook wb = StreamingReader.builder().open(is)
    ) {
      Sheet sheet = wb.getSheetAt(0);
      Row row0 = null, row1 = null, row2 = null;
      for (Row row : sheet) {
        if (row.getRowNum() == 0) {
          row0 = row;
        } else if (row.getRowNum() == 1) {
          row1 = row;
        } else if (row.getRowNum() == 2) {
          row2 = row;
        }
      }
      assertEquals(8, sheet.getDefaultColumnWidth());
      assertEquals(300, sheet.getDefaultRowHeight());
      assertEquals(15.0, sheet.getDefaultRowHeightInPoints(), 0.00001);
      assertEquals(5120, sheet.getColumnWidth(0));
      assertEquals(2048, sheet.getColumnWidth(1));
      assertEquals(0, sheet.getColumnWidth(2));
      assertEquals(140.034, sheet.getColumnWidthInPixels(0), 0.00001);
      assertEquals(56.0136, sheet.getColumnWidthInPixels(1), 0.00001);
      assertEquals(0.0, sheet.getColumnWidthInPixels(2), 0.00001);
      assertFalse(sheet.isColumnHidden(0));
      assertFalse(sheet.isColumnHidden(1));
      assertTrue(sheet.isColumnHidden(2));
      assertNotNull(row0);
      assertNotNull(row1);
      assertNotNull(row2);
      assertEquals(750, row0.getHeight());
      assertEquals(37.5, row0.getHeightInPoints(), 0.00001);
      assertFalse(row0.getZeroHeight());
      assertEquals(300, row1.getHeight());
      assertEquals(15.0, row1.getHeightInPoints(), 0.00001);
      assertFalse(row1.getZeroHeight());
      assertEquals(15, row2.getHeight());
      assertEquals(0.75, row2.getHeightInPoints(), 0.00001);
      assertTrue(row2.getZeroHeight());
    }
  }

  @Test
  public void testPaneInformation() throws IOException {
    try (
            XSSFWorkbook xssfWorkbook = new XSSFWorkbook();
            UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()
    ) {
      int leftmostColumn = 3;
      int topRow = 4;

      Sheet s = xssfWorkbook.createSheet();

      // Populate
      for (int rn = 0; rn <= topRow; rn++) {
        Row r = s.createRow(rn);
        for (int cn = 0; cn < leftmostColumn; cn++) {
          Cell c = r.createCell(cn, CellType.NUMERIC);
          c.setCellValue(100 * rn + cn);
        }
      }

      // Now a column only freezepane
      s.createFreezePane(4, 0);
      PaneInformation paneInfo = s.getPaneInformation();

      assertEquals(4, paneInfo.getVerticalSplitPosition());
      assertEquals(0, paneInfo.getHorizontalSplitPosition());
      assertEquals(4, paneInfo.getVerticalSplitLeftColumn());
      assertEquals(0, paneInfo.getHorizontalSplitTopRow());
      assertTrue(paneInfo.isFreezePane());
      assertEquals(1, paneInfo.getActivePane());

      xssfWorkbook.write(bos);

      try (Workbook wb = StreamingReader.builder().open(bos.toInputStream())) {
        Sheet sheet = wb.getSheetAt(0);
        PaneInformation streamPane = sheet.getPaneInformation();
        assertEquals(4, streamPane.getVerticalSplitPosition());
        assertEquals(0, streamPane.getHorizontalSplitPosition());
        assertEquals(4, streamPane.getVerticalSplitLeftColumn());
        assertEquals(0, streamPane.getHorizontalSplitTopRow());
        assertTrue(streamPane.isFreezePane());
        assertEquals(1, streamPane.getActivePane());
        Iterator<Row> rowIterator = sheet.rowIterator();
        if (rowIterator.hasNext()) {
          rowIterator.next();
        }
      }
    }
  }

  @Test
  public void testRowStyle() throws IOException {
    try (
        InputStream is = getInputStream("row-style.xlsx");
        Workbook wb = StreamingReader.builder().open(is)
    ) {
      Sheet sheet = wb.getSheetAt(0);
      Row row0 = null, row1 = null;
      for (Row row : sheet) {
        if (row.getRowNum() == 0) {
          row0 = row;
        } else if (row.getRowNum() == 1) {
          row1 = row;
        }
      }
      assertNotNull(row0);
      assertNotNull(row1);
      assertFalse(row0.isFormatted());
      assertTrue(row1.isFormatted());
    }
  }

  @Test
  public void testCellWithLineBreak() throws IOException {
    final String testValue = "1\n2\r\n3";
    try (
            XSSFWorkbook xssfWorkbook = new XSSFWorkbook();
            UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()
    ) {
      Sheet xssfSheet = xssfWorkbook.createSheet();
      xssfSheet.createRow(0).createCell(0).setCellValue(testValue);

      xssfWorkbook.write(bos);

      try (Workbook wb = StreamingReader.builder().open(bos.toInputStream())) {
        Sheet sheet = wb.getSheetAt(0);
        Iterator<Row> rowIterator = sheet.rowIterator();
        if (rowIterator.hasNext()) {
          Row row = rowIterator.next();
          if (row.getRowNum() == 0) {
            Cell cell0 = row.getCell(0);
            assertNotNull(cell0);
            assertEquals(testValue, cell0.getStringCellValue());
          }
        }
      }
    }
  }

  @Test
  public void testCellWithLineBreakNoSharedStrings() throws IOException {
    //SXSSFWorkbook does not use SharedStrings by default
    final String testValue = "1\n2\r\n3";
    try (
            SXSSFWorkbook sxssfWorkbook = new SXSSFWorkbook();
            UnsynchronizedByteArrayOutputStream bos = UnsynchronizedByteArrayOutputStream.builder().get()
    ) {
      Sheet xssfSheet = sxssfWorkbook.createSheet();
      xssfSheet.createRow(0).createCell(0).setCellValue(testValue);

      sxssfWorkbook.write(bos);

      try (Workbook wb = StreamingReader.builder().open(bos.toInputStream())) {
        Sheet sheet = wb.getSheetAt(0);
        Iterator<Row> rowIterator = sheet.rowIterator();
        if (rowIterator.hasNext()) {
          Row row = rowIterator.next();
          if (row.getRowNum() == 0) {
            Cell cell0 = row.getCell(0);
            assertNotNull(cell0);
            assertEquals(testValue, cell0.getStringCellValue());
          }
        }
      }
    }
  }
}
