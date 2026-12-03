package me.jiniworld.fastexcel.service;

import java.util.HashMap;
import java.util.Map;
import me.jiniworld.fastexcel.domain.Cell;
import me.jiniworld.fastexcel.domain.CustomStyle;
import org.dhatim.fastexcel.*;

public class ExcelTable {

  private static final double LINE_HEIGHT = 16.5; // 10pt 맑은 고딕 기준 한 줄 높이

  private final Worksheet ws;
  private final int totalColSize;
  private final int columnWidth;
  private final boolean autoLineWrap; //  자동 row 바꿈 (지정한 col 수를 채웠을 경우 다음 row로 자동 이동)
  private final Map<Integer, Double> rowHeights = new HashMap<>(); // row 별 지정된 높이
  private int top;
  private int left;
  private int bottom;
  private int right;
  private Cell tempCell; // autoLine() 에서 활용하기 위해 임시 저장하는 값

  public ExcelTable(Worksheet ws, int totalColSize, int columWidth, boolean autoLineWrap) {
    this.ws = ws;
    this.totalColSize = totalColSize;
    this.columnWidth = columWidth;
    this.autoLineWrap = autoLineWrap;

    for (int i = 0; i < totalColSize; i++) {
      ws.width(i, columWidth);
    }
  }

  public void applyTh(Cell cell) {
    commonStyleSetter(
            Cell.of(
                cell.colSize(), cell.rowSize(), cell.value(), CustomStyle.titleStyle(cell.style())))
        .set();
  }

  public void applyTd(Cell cell) {
    commonStyleSetter(cell).set();
  }

  private void applyStyle(Cell cell, StyleSetter style) {
    if (cell.style() == null) {
      return;
    }
    var customStyle = cell.style();
    if (customStyle.horizontalAlignment() != null) {
      style.horizontalAlignment(customStyle.horizontalAlignment());
    }
    if (customStyle.fillColor() != null) {
      style.fillColor(customStyle.fillColor());
    }
    if (customStyle.fontColor() != null) {
      style.fontColor(customStyle.fontColor());
    }
    if (customStyle.fontSize() != null) {
      style.fontSize(customStyle.fontSize());
    }
    if (customStyle.isBold()) {
      style.bold();
    }
    if (customStyle.isWrapText()) {
      style.wrapText(true);
      adjustRowHeight(cell);
    }
    if (customStyle.isLink()) {
      ws.hyperlink(top, left, new HyperLink(cell.value(), cell.value()));
      style.fontColor("0000FF").underlined();
    }
  }

  /**
   * 병합된 셀은 엑셀에서 행 높이 자동 맞춤이 동작하지 않으므로, 줄 수를 계산하여 행 높이를 직접 지정한다. (같은 row 의 다른 셀보다 낮아지지 않도록 최대값 유지)
   */
  private void adjustRowHeight(Cell cell) {
    if (cell.value() == null) {
      return;
    }
    int lines = countLines(cell.value(), cell.colSize() * columnWidth);
    double heightPerRow = lines * LINE_HEIGHT / cell.rowSize();
    for (int row = top; row < top + cell.rowSize(); row++) {
      double height = Math.max(rowHeights.getOrDefault(row, LINE_HEIGHT), heightPerRow);
      rowHeights.put(row, height);
      ws.rowHeight(row, height);
    }
  }

  /** 수동 줄바꿈(\n) + 셀 너비를 넘는 자동 줄바꿈을 고려한 줄 수 (한글 등 전각 문자는 너비 2로 계산) */
  private static int countLines(String value, int cellWidth) {
    int lines = 0;
    for (String line : value.split("\n", -1)) {
      int width = line.codePoints().map(c -> c > 0x7F ? 2 : 1).sum();
      lines += Math.max(1, (int) Math.ceil((double) width / cellWidth));
    }
    return lines;
  }

  private StyleSetter commonStyleSetter(Cell cell) {
    tempCell = cell;
    bottom = top + cell.rowSize() - 1;
    right = left + cell.colSize() - 1;
    var result =
        ws.range(top, left, bottom, right)
            .style()
            .fontSize(CustomStyle.DEFAULT_FONT_SIZE)
            .borderColor("d4d4d4")
            .borderStyle(BorderStyle.THIN)
            .horizontalAlignment("left")
            .verticalAlignment(CustomStyle.DEFAULT_ALIGNMENT)
            .merge();
    if (Cell.CellType.NUMERIC == cell.cellType()) {
      ws.value(top, left, Long.parseLong(cell.value()));
    } else {
      ws.value(top, left, cell.value());
    }
    // top/left 가 다음 셀 위치로 이동하기 전에 스타일(행 높이, 하이퍼링크 등)을 적용
    applyStyle(cell, result);

    left += cell.colSize();
    if (this.autoLineWrap && right >= totalColSize - 1) {
      lineWrap();
    }
    return result;
  }

  public void lineWrap() {
    top += this.tempCell.rowSize();
    left = 0;
    bottom = top;
    right = 0;
  }
}
