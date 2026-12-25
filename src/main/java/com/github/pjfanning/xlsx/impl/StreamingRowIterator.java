package com.github.pjfanning.xlsx.impl;

import com.github.pjfanning.xlsx.CloseableIterator;
import com.github.pjfanning.xlsx.SharedFormula;
import com.github.pjfanning.xlsx.StreamingReader;
import com.github.pjfanning.xlsx.XmlUtils;
import com.github.pjfanning.xlsx.exceptions.CloseException;
import com.github.pjfanning.xlsx.exceptions.NotSupportedException;
import com.github.pjfanning.xlsx.exceptions.ParseException;
import com.github.pjfanning.xlsx.impl.ooxml.HyperlinkData;
import org.apache.poi.ooxml.POIXMLException;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaRenderer;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellAddress;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.ss.util.PaneInformation;
import org.apache.poi.xssf.model.SharedStrings;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.usermodel.*;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STPane;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import javax.xml.namespace.QName;
import javax.xml.stream.XMLEventReader;
import javax.xml.stream.XMLStreamConstants;
import javax.xml.stream.XMLStreamException;
import javax.xml.stream.events.Attribute;
import javax.xml.stream.events.EndElement;
import javax.xml.stream.events.StartElement;
import javax.xml.stream.events.XMLEvent;
import java.time.LocalDateTime;
import java.util.*;

import static com.github.pjfanning.xlsx.impl.NumberUtil.parseDouble;
import static com.github.pjfanning.xlsx.impl.NumberUtil.parseInt;

class StreamingRowIterator implements CloseableIterator<Row> {
  private static final Logger LOG = LoggerFactory.getLogger(StreamingRowIterator.class);
  private static final int MAX_COLUMN_INDEX = SpreadsheetVersion.EXCEL2007.getLastColumnIndex();
  private static final QName QNAME_HIDDEN = QName.valueOf("hidden");
  private static final QName QNAME_HT = QName.valueOf("ht");
  private static final QName QNAME_MAX = QName.valueOf("max");
  private static final QName QNAME_MIN = QName.valueOf("min");
  private static final QName QNAME_R = QName.valueOf("r");
  private static final QName QNAME_REF = QName.valueOf("ref");
  private static final QName QNAME_S = QName.valueOf("s");
  private static final QName QNAME_SI = QName.valueOf("si");
  private static final QName QNAME_T = QName.valueOf("t");
  private static final QName QNAME_WIDTH = QName.valueOf("width");

  private final StreamingSheetReader streamingSheetReader;
  private final SharedStrings sst;
  private final boolean usesPoiSharedStrings;
  private final StylesTable stylesTable;
  private final XMLEventReader parser;
  private final boolean use1904Dates;
  private final int rowCacheSize;
  private final StreamingSheet sheet;
  private final Set<Integer> hiddenColumns;
  private final Map<Integer, Float> columnWidths;
  private final Set<CellRangeAddress> mergedCells;
  private final Set<HyperlinkData> hyperlinks;
  private final DataFormatter dataFormatter = new DataFormatter();
  private final List<Row> rowCache = new ArrayList<>();
  private final StringBuilder contentBuilder = new StringBuilder(64);
  private final StringBuilder formulaBuilder = new StringBuilder(64);

  private Map<String, SharedFormula> sharedFormulaMap;
  private int currentRowNum;
  private int firstColNum;
  private int currentColNum;
  private float defaultRowHeight;
  private Iterator<Row> rowCacheIterator;

  private StreamingRow currentRow;
  private StreamingCell currentCell;
  private boolean insideCharElement;
  private boolean insideFormulaElement;
  private boolean insideIS;

  StreamingRowIterator(final StreamingSheetReader streamingSheetReader,
                       final SharedStrings sst, final StylesTable stylesTable,
                       final XMLEventReader parser, final boolean use1904Dates, final int rowCacheSize,
                       final Set<Integer> hiddenColumns, final Map<Integer, Float> columnWidths,
                       final Set<CellRangeAddress> mergedCells, final Set<HyperlinkData> hyperlinks,
                       final Map<String, SharedFormula> sharedFormulaMap, final float defaultRowHeight,
                       final StreamingSheet sheet) throws ParseException {
    this.streamingSheetReader = streamingSheetReader;
    this.sst = sst;
    this.usesPoiSharedStrings = sst != null && sst.getClass().getName().startsWith("com.github.pjfanning.poi.xssf");
    this.stylesTable = stylesTable;
    this.parser = parser;
    this.use1904Dates = use1904Dates;
    this.rowCacheSize = rowCacheSize;
    this.hiddenColumns = hiddenColumns;
    this.columnWidths = columnWidths;
    this.mergedCells = mergedCells;
    this.hyperlinks = hyperlinks;
    this.sharedFormulaMap = sharedFormulaMap;
    this.defaultRowHeight = defaultRowHeight;
    this.sheet = sheet;

    if (!getRow()) {
      LOG.debug("there appear to be no rows");
    }
  }

  private float getDefaultRowHeight() {
    return defaultRowHeight;
  }

  /**
   * Parses the <code>r</code> attribute of a <code>c</code> element. Some tools write cell
   * references with no row number (eg <code>r="B"</code>) - such a reference is treated as
   * pointing at the row that is currently being read.
   *
   * @param ref the cell reference to parse
   * @return the cell address to use for the current cell (never null)
   * @throws ParseException if the reference does not even start with a valid column
   */
  private CellAddress parseCellAddress(String ref) {
    try {
      return new CellAddress(ref);
    } catch (RuntimeException e) {
      int colNum = parseColumn(ref);
      if (colNum < 0) {
        throw new ParseException("Invalid cell reference [" + ref + "]", e);
      }
      LOG.warn("Cell reference [{}] has no valid row number, assuming row {}", ref, currentRowNum + 1);
      return new CellAddress(currentRowNum, colNum);
    }
  }

  /**
   * @param ref a cell reference
   * @return the 0-based index of the column that the reference starts with, or -1 if the
   * reference does not start with a valid column
   */
  private static int parseColumn(String ref) {
    int pos = 0;
    while (pos < ref.length() && Character.isLetter(ref.charAt(pos))) {
      pos++;
    }
    if (pos == 0) {
      return -1;
    }
    try {
      return CellReference.convertColStringToIndex(ref.substring(0, pos).toUpperCase(Locale.ROOT));
    } catch (RuntimeException e) {
      return -1;
    }
  }

  private static boolean isAsciiLetters(String s) {
    for (int i = 0; i < s.length(); i++) {
      final char c = s.charAt(i);
      if (!((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z'))) {
        return false;
      }
    }
    return !s.isEmpty();
  }

  /**
   * Read through a number of rows equal to the rowCacheSize field or until there is no more data to read
   *
   * @return true if data was read
   */
  private boolean getRow() throws ParseException {
    try {
      rowCache.clear();
      while(rowCache.size() < rowCacheSize && parser.hasNext()) {
        handleEvent(parser.nextEvent());
      }
      rowCacheIterator = rowCache.iterator();
      return rowCacheIterator.hasNext();
    } catch(XMLStreamException e) {
      throw new ParseException("Error reading XML stream", e);
    }
  }

  private void handleEvent(XMLEvent event) {
    if (event.getEventType() == XMLStreamConstants.CHARACTERS) {
      if (insideCharElement) {
        contentBuilder.append(event.asCharacters().getData());
      }
      if (insideFormulaElement) {
        formulaBuilder.append(event.asCharacters().getData());
      }
    } else if (event.getEventType() == XMLStreamConstants.START_ELEMENT
            && isSpreadsheetTag(event.asStartElement().getName())) {
      StartElement startElement = event.asStartElement();
      String tagLocalName = startElement.getName().getLocalPart();

      if ("row".equals(tagLocalName)) {
        Attribute rowNumAttr = startElement.getAttributeByName(QNAME_R);
        int rowIndex = currentRowNum;
        if (rowNumAttr != null) {
          try {
            final int parsedRowIndex = parseInt(rowNumAttr.getValue()) - 1;
            if (parsedRowIndex < 0) {
              LOG.warn("Ignoring invalid row number {}, assuming row {}", rowNumAttr.getValue(), currentRowNum + 1);
            } else {
              rowIndex = parsedRowIndex;
              currentRowNum = rowIndex;
            }
          } catch (NumberFormatException nfe) {
            LOG.warn("Ignoring invalid row number {}, assuming row {}", rowNumAttr.getValue(), currentRowNum + 1);
          }
        }
        Attribute isHiddenAttr = startElement.getAttributeByName(QNAME_HIDDEN);
        Attribute htAttr = startElement.getAttributeByName(QNAME_HT);
        float height = getDefaultRowHeight();
        if (htAttr != null) {
          try {
            height = Float.parseFloat(htAttr.getValue());
          } catch (Exception e) {
            LOG.warn("unable to parse row {} height {}", rowIndex, htAttr.getValue());
          }
        }
        boolean isHidden = isHiddenAttr != null && XmlUtils.evaluateBoolean(isHiddenAttr.getValue());
        currentRow = new StreamingRow(sheet, rowIndex, isHidden);
        currentRow.setStreamingSheetReader(streamingSheetReader);
        currentRow.setHeight(height);
        if (stylesTable != null) {
          Attribute styleAttr = startElement.getAttributeByName(QNAME_S);
          if (styleAttr != null) {
            String indexStr = styleAttr.getValue();
            try {
              final int index = parseInt(indexStr);
              currentRow.setRowStyle(stylesTable.getStyleAt(index));
            } catch (NumberFormatException nfe) {
              LOG.warn("Ignoring invalid row style index {}", indexStr);
            }
          }
        }
        currentColNum = firstColNum;
      } else if ("col".equals(tagLocalName)) {
        Attribute isHiddenAttr = startElement.getAttributeByName(QNAME_HIDDEN);
        Attribute widthAttr = startElement.getAttributeByName(QNAME_WIDTH);
        float width = -1;
        if (widthAttr != null) {
          try {
            width = Float.parseFloat(widthAttr.getValue());
          } catch (Exception e) {
            LOG.warn("Failed to parse column width {}", width);
          }
        }
        boolean isHidden = isHiddenAttr != null && XmlUtils.evaluateBoolean(isHiddenAttr.getValue());
        if (isHidden || width >= 0) {
          Attribute minAttr = startElement.getAttributeByName(QNAME_MIN);
          Attribute maxAttr = startElement.getAttributeByName(QNAME_MAX);
          if (minAttr == null || maxAttr == null) {
            LOG.warn("Ignoring col element that has no min and/or max attribute");
          } else {
            try {
              int min = parseInt(minAttr.getValue()) - 1;
              int max = parseInt(maxAttr.getValue()) - 1;
              if (min < 0 || max > MAX_COLUMN_INDEX) {
                //the xlsx format does not allow columns outside this range
                LOG.warn("Truncating col element range (min {}, max {}) to the columns supported by xlsx",
                        minAttr.getValue(), maxAttr.getValue());
                min = Math.max(min, 0);
                max = Math.min(max, MAX_COLUMN_INDEX);
              }
              for (int columnIndex = min; columnIndex <= max; columnIndex++) {
                if (isHidden) hiddenColumns.add(columnIndex);
                if (width >= 0) columnWidths.put(columnIndex, width);
              }
            } catch (NumberFormatException nfe) {
              LOG.warn("Ignoring col element with invalid min {} and/or max {}",
                      minAttr.getValue(), maxAttr.getValue());
            }
          }
        }
      } else if ("c".equals(tagLocalName)) {
        Attribute ref = startElement.getAttributeByName(QNAME_R);

        if (ref != null) {
          CellAddress cellAddress = parseCellAddress(ref.getValue());
          currentColNum = cellAddress.getColumn();
          if (currentRow != null && currentRow.getRowNum() == currentRowNum) {
            currentCell = new StreamingCell(sheet, currentColNum, currentRow, use1904Dates);
          } else {
            currentCell = new StreamingCell(sheet, currentColNum, cellAddress.getRow(), use1904Dates);
          }
        } else if (currentRow != null) {
          currentCell = new StreamingCell(sheet, currentColNum, currentRow, use1904Dates);
        } else {
          currentCell = new StreamingCell(sheet, currentColNum, currentRowNum, use1904Dates);
        }
        //resolves the style once and applies it to both the cell style and the numeric format
        streamingSheetReader.applyCellStyle(startElement, currentCell);

        Attribute type = startElement.getAttributeByName(QNAME_T);
        if (type != null) {
          currentCell.setType(type.getValue());
        } else {
          currentCell.setType("n");
        }
      } else if ("pane".equals(tagLocalName)) {
        parsePane(startElement);
      } else if ("v".equals(tagLocalName) || "t".equals(tagLocalName)) {
        insideCharElement = true;
      } else if ("is".equals(tagLocalName)) {
        insideIS = true;
      } else if ("dimension".equals(tagLocalName)) {
        Attribute refAttr = startElement.getAttributeByName(QNAME_REF);
        String ref = refAttr != null ? refAttr.getValue() : null;
        if (ref != null) {
          // ref is formatted as A1 or A1:F25. Take the last numbers of this string and use it as lastRowNum
          for (int i = ref.length() - 1; i >= 0; i--) {
            if (!Character.isDigit(ref.charAt(i))) {
              try {
                streamingSheetReader.setLastRowNum(parseInt(ref.substring(i + 1)) - 1);
              } catch (NumberFormatException ignore) {
              }
              break;
            }
          }
          int colonPos = ref.indexOf(':');
          if (colonPos > 0) {
            String firstPart = ref.substring(0, colonPos);
            try {
              CellReference cellReference = new CellReference(firstPart);
              streamingSheetReader.setFirstRowNum(cellReference.getRow());
            } catch (Exception e) {
              LOG.warn("Failed to parse cell reference {}", firstPart);
            }
          }
          for (int i = 0; i < ref.length(); i++) {
            if (!Character.isAlphabetic(ref.charAt(i))) {
              final String colStr = ref.substring(0, i);
              final int parsedColNum = isAsciiLetters(colStr) ? parseColumn(colStr) : -1;
              if (parsedColNum < 0 || parsedColNum > SpreadsheetVersion.EXCEL2007.getLastColumnIndex()) {
                LOG.warn("Ignoring invalid first column in dimension ref {}", ref);
              } else {
                firstColNum = parsedColNum;
              }
              break;
            }
          }
        }
      } else if ("f".equals(tagLocalName)) {
        insideFormulaElement = true;
        if (currentCell != null) {
          currentCell.setFormulaType(true);
          Attribute tAttr = startElement.getAttributeByName(QNAME_T);
          if (tAttr != null && tAttr.getValue().equals("shared")) {
            currentCell.setSharedFormula(true);
          }
          Attribute siAttr = startElement.getAttributeByName(QNAME_SI);
          if (siAttr != null) {
            currentCell.setFormulaSI(siAttr.getValue());
          }
        }
      } else if ("mergeCell".equals(tagLocalName)) {
        parseMergeCell(startElement);
      } else if ("selection".equals(tagLocalName)) {
        Attribute activeCellAttr = startElement.getAttributeByName(QName.valueOf("activeCell"));
        if (activeCellAttr != null) {
          String activeCellRef = getAttributeValue(activeCellAttr);
          try {
            streamingSheetReader.setActiveCell(new CellAddress(activeCellRef));
          } catch (Exception e) {
            LOG.warn("unable to parse active cell reference {}", activeCellRef);
          }
        }
      } else if ("hyperlink".equals(tagLocalName)) {
        parseHyperlink(startElement);
      } else if ("sheetFormatPr".equals(tagLocalName)) {
        parseSheetFormatPr(startElement);
      }

      if (!insideIS) {
        contentBuilder.setLength(0);
      }
      formulaBuilder.setLength(0);
    } else if (event.getEventType() == XMLStreamConstants.END_ELEMENT
            && isSpreadsheetTag(event.asEndElement().getName())) {
      EndElement endElement = event.asEndElement();
      String tagLocalName = endElement.getName().getLocalPart();

      if ("v".equals(tagLocalName) || "t".equals(tagLocalName)) {
        if (currentCell == null) {
          throw new ParseException("Found value/text element outside of cell, this may be caused by malformed XML");
        }

        insideCharElement = false;
        Supplier formattedContentSupplier = formattedContents();
        currentCell.setRawContents(unformattedContents(formattedContentSupplier));
        currentCell.setContentSupplier(formattedContentSupplier);
      } else if ("row".equals(tagLocalName) && currentRow != null) {
        rowCache.add(currentRow);
        currentRowNum++;
      } else if ("c".equals(tagLocalName)) {
        if (currentRow == null) {
          final CellAddress cellAddress = currentCell == null ? null : currentCell.getAddress();
          LOG.warn("failed to add cell {} to cell map because currentRow is null", cellAddress);
        } else if (currentCell == null) {
          LOG.warn("failed to add cell to row {} because currentCell is null", currentRow.getRowNum());
        } else {
          currentRow.getCellMap().put(currentCell.getColumnIndex(), currentCell);
        }
        currentCell = null;
        currentColNum++;
      } else if ("is".equals(tagLocalName)) {
        insideIS = false;
      } else if ("f".equals(tagLocalName)) {
        insideFormulaElement = false;
        if (currentCell != null) {
          final String formula = formulaBuilder.toString();
          currentCell.setFormula(formula);
          if (currentCell.isSharedFormula() && currentCell.getFormulaSI() != null && getBuilder().readSharedFormulas()) {
            if (sharedFormulaMap == null) {
              sharedFormulaMap = new HashMap<>();
            }
            String formulaSI = currentCell.getFormulaSI();
            if (!sharedFormulaMap.containsKey(formulaSI) && !formula.isEmpty()) {
              SharedFormula sharedFormula = new SharedFormula(currentCell.getAddress(), formula);
              sharedFormulaMap.put(formulaSI, sharedFormula);
              streamingSheetReader.addSharedFormula(formulaSI, sharedFormula);
            } else if (formula.isEmpty()) {
              Workbook wb = getWorkbook();
              if (wb != null) {
                SharedFormula sf = sharedFormulaMap.get(formulaSI);
                if (sf == null) {
                  LOG.warn("No SharedFormula found for si={}", formulaSI);
                } else {
                  final CurrentRowEvaluationWorkbook evaluationWorkbook =
                          new CurrentRowEvaluationWorkbook(wb, currentRow);
                  int sheetIndex = wb.getSheetIndex(sheet);
                  if (sheetIndex < 0) {
                    LOG.warn("Failed to find correct sheet index; defaulting to zero");
                    sheetIndex = 0;
                  }
                  try {
                    Ptg[] ptgs = FormulaParser.parse(
                        sf.getFormula(), evaluationWorkbook, FormulaType.CELL, sheetIndex, currentRow.getRowNum());
                    final int rowsToMove = currentRowNum - sf.getCellAddress().getRow();
                    final int colsToMove = currentColNum - sf.getCellAddress().getColumn();
                    org.apache.poi.ss.formula.SharedFormula formulaShifter = new org.apache.poi.ss.formula.SharedFormula(
                            SpreadsheetVersion.EXCEL2007);
                    ptgs = formulaShifter.convertSharedFormulas(ptgs, rowsToMove, colsToMove);
                    // There are some corner cases regarding formulas in this PR
                    // https://github.com/pjfanning/excel-streaming-reader/issues/151
                    String shiftedFmla = FormulaRenderer.toFormulaString(evaluationWorkbook, ptgs);

                    LOG.debug("cell {} should have formula {} based on shared formula {} (rowsToMove={} colsToMove={})",
                            currentCell.getAddress(), shiftedFmla, sf.getFormula(), rowsToMove, colsToMove);
                    currentCell.setFormula(shiftedFmla);
                  } catch (Exception e) {
                    LOG.warn("cell {} has a shared formula but excel-streaming-reader has an issue parsing it - will ignore the formula",
                            currentCell.getAddress(), e);
                  }
                }
              }
            }
          }
        }
      }
    }
  }

  private void parseHyperlink(StartElement startElement) {
    String id = null;
    Iterator<Attribute> attributeIterator = startElement.getAttributes();
    while (attributeIterator.hasNext()) {
      Attribute att = attributeIterator.next();
      QName qn = att.getName();
      if ("id".equals(qn.getLocalPart()) && qn.getNamespaceURI().endsWith("relationships")) {
        id = att.getValue();
      }
    }
    Attribute ref = startElement.getAttributeByName(QNAME_REF);
    Attribute location = startElement.getAttributeByName(QName.valueOf("location"));
    Attribute display = startElement.getAttributeByName(QName.valueOf("display"));
    Attribute tooltip = startElement.getAttributeByName(QName.valueOf("tooltip"));
    hyperlinks.add(new HyperlinkData(id, getAttributeValue(ref), getAttributeValue(location),
            getAttributeValue(display), getAttributeValue(tooltip)));
  }

  private void parseMergeCell(StartElement startElement) {
    Attribute ref = startElement.getAttributeByName(QNAME_REF);
    if (ref != null) {
      mergedCells.add(CellRangeAddress.valueOf(ref.getValue()));
    }
  }

  private void parsePane(final StartElement startElement) {
    final Attribute stateAtt = startElement.getAttributeByName(QName.valueOf("state"));
    final Attribute activePaneAtt = startElement.getAttributeByName(QName.valueOf("activePane"));
    final Attribute topLeftCellAtt = startElement.getAttributeByName(QName.valueOf("topLeftCell"));
    final Float xValue = parseAttValueAsFloat("xSplit", startElement);
    final short x = xValue == null ? 0 : xValue.shortValue();
    final Float yValue = parseAttValueAsFloat("ySplit", startElement);
    final short y = yValue == null ? 0 : yValue.shortValue();
    short row = 0;
    short col = 0;
    if (topLeftCellAtt != null) {
      try {
        final CellReference cellRef = new CellReference(topLeftCellAtt.getValue());
        row = (short)cellRef.getRow();
        col = cellRef.getCol();
      } catch (Exception e) {
        LOG.warn("unable to parse topLeftCell {}", topLeftCellAtt.getValue());
      }
    }
    final boolean frozen = stateAtt != null && "frozen".equals(stateAtt.getValue());
    byte active = 0;
    if (activePaneAtt != null) {
      try {
        STPane.Enum stPaneEnum = STPane.Enum.forString(activePaneAtt.getValue());
        active = (byte)(stPaneEnum.intValue() - 1);
      } catch (Exception e) {
        LOG.warn("unable to parse activePane {}", activePaneAtt.getValue());
      }
    }
    streamingSheetReader.setPane(new PaneInformation(x, y, row, col, active, frozen));
  }

  private Float parseAttValueAsFloat(final String name, final StartElement startElement) {
    final Attribute att = startElement.getAttributeByName(QName.valueOf(name));
    if (att != null) {
      try {
        return Float.parseFloat(att.getValue());
      } catch (Exception e) {
        LOG.warn("unable to parse {} {}", name, att.getValue());
      }
    }
    return null;
  }

  private void parseSheetFormatPr(final StartElement startElement) {
    final Attribute defaultRowHeightAtt = startElement.getAttributeByName(QName.valueOf("defaultRowHeight"));
    if (defaultRowHeightAtt != null) {
      try {
        defaultRowHeight = Float.parseFloat(defaultRowHeightAtt.getValue());
        streamingSheetReader.setDefaultRowHeight(defaultRowHeight);
      } catch (Exception e) {
        LOG.warn("unable to parse defaultRowHeight {}", defaultRowHeightAtt.getValue());
      }
    }
    final Attribute baseColWidthAtt = startElement.getAttributeByName(QName.valueOf("baseColWidth"));
    if (baseColWidthAtt != null) {
      try {
        streamingSheetReader.setBaseColWidth(parseInt(baseColWidthAtt.getValue()));
      } catch (Exception e) {
        LOG.warn("unable to parse baseColWidth {}", baseColWidthAtt.getValue());
      }
    }
  }

  /**
   * Returns true if a tag is part of the main namespace for SpreadsheetML:
   * <ul>
   * <li>http://schemas.openxmlformats.org/spreadsheetml/2006/main
   * <li>http://purl.oclc.org/ooxml/spreadsheetml/main
   * </ul>
   * As opposed to http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing, etc.
   */
  private boolean isSpreadsheetTag(QName name) {
    return (name.getNamespaceURI() != null
        && name.getNamespaceURI().endsWith("/main"));
  }

  /**
   * Tries to format the contents of the last contents appropriately based on
   * the type of cell and the discovered numeric format.
   */
  private Supplier formattedContents() {
    return getFormatterForType(currentCell.getType());
  }

  /**
   * Tries to format the contents of the last contents appropriately based on
   * the provided type and the discovered numeric format.
   */
  private Supplier getFormatterForType(String type) {
    final String lastContents = contentBuilder.toString();
    switch(type) {
      case "s":           //string stored in shared table
        if (!lastContents.isEmpty()) {
          final int idx = parseInt(lastContents);
          if (!getBuilder().fullFormatRichText()) {
            if (usesPoiSharedStrings) {
              return new LazySupplier<>(() -> PoiSharedStringsSupport.getSharedString(sst, idx));
            }
            return new LazySupplier<>(() -> sst.getItemAt(idx).getString());
          }
          return new LazySupplier<>(() -> sst.getItemAt(idx));
        }
        return new StringSupplier(lastContents);
      case "inlineStr":   //inline string (not in sst)
      case "str":
        return new StringSupplier(lastContents);
      case "e":           //error type
        return new StringSupplier("ERROR:  " + lastContents);
      case "n":           //numeric type
        if(currentCell.getNumericFormat() != null && !lastContents.isEmpty()) {
          // the formatRawCellContents operation incurs a significant overhead on large sheets,
          // and we want to defer the execution of this method until the value is actually needed.
          // it is not needed in all cases..
          final int currentNumericFormatIndex = currentCell.getNumericFormatIndex();
          final String currentNumericFormat = currentCell.getNumericFormat();

          return new LazySupplier<>(() -> dataFormatter.formatRawCellContents(
                  parseDouble(lastContents),
                  currentNumericFormatIndex,
                  currentNumericFormat));

        } else {
          return new StringSupplier(lastContents);
        }
      case "d":           //date type (Strict OOXML format)
        if(currentCell.getNumericFormat() != null && !lastContents.isEmpty()) {
          // the formatRawCellContents operation incurs a significant overhead on large sheets,
          // and we want to defer the execution of this method until the value is actually needed.
          // it is not needed in all cases..
          final int currentNumericFormatIndex = currentCell.getNumericFormatIndex();
          final String currentNumericFormat = currentCell.getNumericFormat();

          return new LazySupplier<>(() -> {
            try {
              Double dv;
              try {
                LocalDateTime dt = DateTimeUtil.parseDateTime(lastContents);
                dv = DateUtil.getExcelDate(dt, use1904Dates);
              } catch (Exception e) {
                dv = DateTimeUtil.convertTime(lastContents);
              }
              return dataFormatter.formatRawCellContents(
                      dv,
                      currentNumericFormatIndex,
                      currentNumericFormat);
            } catch (Exception e) {
              LOG.warn("cannot format strict format date/time {}", lastContents);
              return lastContents;
            }
          });
        } else {
          return new StringSupplier(lastContents);
        }
      default:
        return new StringSupplier(lastContents);
    }
  }

  /**
   * Returns the contents of the cell, with no formatting applied
   *
   * @param formattedContentSupplier the supplier of the formatted content
   * @return the unformatted contents
   * @throws POIXMLException if there is a problem building the contents
   */
  private String unformattedContents(Supplier formattedContentSupplier) throws POIXMLException {
    final String lastContents = contentBuilder.toString();
    switch(currentCell.getType()) {
      case "s":           //string stored in shared table
        Object formattedContent = formattedContentSupplier.getContent();
        if (formattedContent instanceof RichTextString) {
          return ((RichTextString) formattedContent).getString();
        } else if (formattedContent != null) {
          return formattedContent.toString();
        }
        if (!lastContents.isEmpty()) {
          final int idx = parseInt(lastContents);
          if (sst == null) throw new NullPointerException("sst is null");
          if (usesPoiSharedStrings) {
            return PoiSharedStringsSupport.getSharedString(sst, idx);
          }
          return sst.getItemAt(idx).getString();
        }
        return lastContents;
      case "inlineStr":   //inline string (not in sst)
        return new XSSFRichTextString(lastContents).getString();
      default:
        return lastContents;
    }
  }

  @Override
  public void close() throws CloseException {
    close(true);
  }

  //we avoid ConcurrentModificationException when closing all iterators by setting removeFromReader=false
  void close(final boolean removeFromReader) throws CloseException {
    try {
      if (removeFromReader) streamingSheetReader.removeIterator(this);
      parser.close();
    } catch(XMLStreamException e) {
      throw new CloseException(e);
    }
  }

  private StreamingReader.Builder getBuilder() {
    return streamingSheetReader.getBuilder();
  }

  private Workbook getWorkbook() {
    return streamingSheetReader.getWorkbook();
  }

  private String getAttributeValue(Attribute att) {
    return att == null ? null : att.getValue();
  }

  @Override
  public boolean hasNext() throws ParseException {
    return (rowCacheIterator != null && rowCacheIterator.hasNext()) || getRow();
  }

  @Override
  public Row next() {
    try {
      return rowCacheIterator.next();
    } catch(NoSuchElementException nsee) {
      //see https://github.com/monitorjbl/excel-streaming-reader/issues/176
      if (hasNext()) {
        return rowCacheIterator.next();
      }
      throw nsee;
    }
  }

  @Override
  public void remove() {
    throw new NotSupportedException();
  }
}
