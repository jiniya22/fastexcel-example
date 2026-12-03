package me.jiniworld.fastexcel.service;

import java.util.BitSet;
import java.util.HashMap;
import java.util.HashSet;
import java.util.Map;
import java.util.Set;
import lombok.Builder;
import me.jiniworld.fastexcel.domain.Cell;
import me.jiniworld.fastexcel.domain.CustomStyle;
import org.dhatim.fastexcel.*;

public class ExcelTable {

  /**
   * 테이블 레이아웃 설정
   *
   * @param columnWidth 열 너비 (파일 저장값. 엑셀 [열 너비] 창 기준 값은 {@link BaseFont#width(double)} 로 변환)
   * @param marginColumnWidth 왼쪽 여백 열(A열) 너비. null 이면 여백 열 없이 A열부터 테이블 시작
   * @param columnWidths 특정 열 너비 (key: 엑셀 열 이름. 예: "F")
   * @param defaultRowHeight 기본 행 높이 (pt). null 이면 엑셀 기본값 사용
   * @param fontName 셀 글꼴. null 이면 통합 문서 기본 글꼴 사용
   * @param fontSize 기본 글꼴 크기
   * @param indentLeftAligned 왼쪽 정렬 셀 1번 들여쓰기 여부 ({@link CustomStyle#noIndent()} 셀은 제외)
   */
  @Builder
  public record Layout(
      double columnWidth,
      Double marginColumnWidth,
      Map<String, Double> columnWidths,
      Double defaultRowHeight,
      String fontName,
      Integer fontSize,
      boolean indentLeftAligned) {

    public static Layout basic(int columnWidth) {
      return Layout.builder().columnWidth(columnWidth).build();
    }

    int fontSizeOrDefault() {
      return fontSize == null ? CustomStyle.DEFAULT_FONT_SIZE : fontSize;
    }
  }

  /**
   * 통합 문서 기본 글꼴 (표준 스타일).
   *
   * <p>엑셀 열 너비의 단위는 기본 글꼴의 숫자 한 자 너비이고, [열 너비] 창에는 셀 안쪽 여백을 뺀 값이 표시된다. 파일에는 여백을 포함한 값이 저장되므로 {@link
   * #width(double)} 로 변환하여 사용한다. (padding 은 MCPC-476 참조 파일에서 확인한 값)
   */
  public enum BaseFont {
    /** 발매 공지 수정 후.xlsx : 10.07 → 10.6640625, 1.07 → 1.6640625 */
    MALGUN_GOTHIC_10("Malgun Gothic", 10, 0.5940625),
    /** 트랙리스트_예시.xlsx : 15 → 15.6640625, 6 → 6.6640625 */
    CALIBRI_11("Calibri", 11, 0.6640625);

    private final String fontName;
    private final double fontSize;
    private final double padding;

    BaseFont(String fontName, double fontSize, double padding) {
      this.fontName = fontName;
      this.fontSize = fontSize;
      this.padding = padding;
    }

    public String fontName() {
      return fontName;
    }

    public double fontSize() {
      return fontSize;
    }

    /** 엑셀 [열 너비] 창에 표시되는 값 → 파일 저장값 */
    public double width(double displayWidth) {
      return displayWidth + padding;
    }
  }

  private final Worksheet ws;
  private final int totalColSize;
  private final int startCol; // 테이블 시작 col (여백 열이 있으면 1)
  private final Layout layout;
  private final double lineHeight; // 줄바꿈 셀 행 높이 계산용 한 줄 높이 (pt)
  private final boolean autoLineWrap; //  자동 row 바꿈 (지정한 col 수를 채웠을 경우 다음 row로 자동 이동)
  private final Map<Integer, Double> rowHeights = new HashMap<>(); // row 별 지정된 높이
  private final Set<Integer> fixedRows = new HashSet<>(); // 높이를 직접 지정한 row (자동 높이 계산 제외)
  private final Map<Integer, BitSet> occupied = new HashMap<>(); // row 별 이미 채워진 col (row 병합 셀 처리용)
  private int top;
  private int left;
  private int bottom;
  private int right;

  public ExcelTable(Worksheet ws, int totalColSize, int columWidth, boolean autoLineWrap) {
    this(ws, totalColSize, autoLineWrap, Layout.basic(columWidth));
  }

  public ExcelTable(Worksheet ws, int totalColSize, boolean autoLineWrap, Layout layout) {
    this.ws = ws;
    this.totalColSize = totalColSize;
    this.autoLineWrap = autoLineWrap;
    this.layout = layout;
    this.startCol = layout.marginColumnWidth() == null ? 0 : 1;
    this.lineHeight = layout.fontSizeOrDefault() * 1.65;
    this.left = startCol;

    if (layout.marginColumnWidth() != null) {
      ws.width(0, layout.marginColumnWidth());
    }
    for (int i = startCol; i < startCol + totalColSize; i++) {
      ws.width(i, layout.columnWidth());
    }
    if (layout.columnWidths() != null) {
      layout.columnWidths().forEach((column, width) -> ws.width(columnIndex(column), width));
    }
  }

  /** 엑셀 열 이름 → 0부터 시작하는 col index (예: "A" → 0, "AA" → 26) */
  private static int columnIndex(String column) {
    int index = 0;
    for (char c : column.toUpperCase().toCharArray()) {
      index = index * 26 + (c - 'A' + 1);
    }
    return index - 1;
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

  /** 현재 작성 중인 row 의 높이(pt)를 직접 지정한다. (기본 행 높이, 줄바꿈 자동 높이 계산보다 우선) */
  public void rowHeight(double height) {
    fixedRows.add(top);
    setRowHeight(top, height);
  }

  private void setRowHeight(int row, double height) {
    rowHeights.put(row, height);
    ws.rowHeight(row, height);
  }

  private void applyStyle(Cell cell, StyleSetter style) {
    var customStyle = cell.style();
    if (layout.indentLeftAligned() && isLeftAligned(customStyle)) {
      style.indent(1);
    }
    if (customStyle == null) {
      return;
    }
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

  private static boolean isLeftAligned(CustomStyle customStyle) {
    if (customStyle == null) {
      return true;
    }
    return !customStyle.noIndent()
        && (customStyle.horizontalAlignment() == null
            || "left".equals(customStyle.horizontalAlignment()));
  }

  /**
   * 병합된 셀은 엑셀에서 행 높이 자동 맞춤이 동작하지 않으므로, 줄 수를 계산하여 행 높이를 직접 지정한다. (같은 row 의 다른 셀보다 낮아지지 않도록 최대값 유지,
   * {@link #rowHeight(double)} 로 직접 지정한 row 는 제외)
   */
  private void adjustRowHeight(Cell cell) {
    if (cell.value() == null) {
      return;
    }
    int fontSize =
        cell.style().fontSize() == null ? layout.fontSizeOrDefault() : cell.style().fontSize();
    int lines = countLines(cell.value(), cell.colSize() * layout.columnWidth());
    double heightPerRow = lines * fontSize * 1.65 / cell.rowSize();
    for (int row = top; row < top + cell.rowSize(); row++) {
      if (fixedRows.contains(row)) {
        continue;
      }
      double height = Math.max(rowHeights.getOrDefault(row, lineHeight), heightPerRow);
      setRowHeight(row, height);
    }
  }

  /** 수동 줄바꿈(\n) + 셀 너비를 넘는 자동 줄바꿈을 고려한 줄 수 (한글 등 전각 문자는 너비 2로 계산) */
  private static int countLines(String value, double cellWidth) {
    int lines = 0;
    for (String line : value.split("\n", -1)) {
      int width = line.codePoints().map(c -> c > 0x7F ? 2 : 1).sum();
      lines += Math.max(1, (int) Math.ceil(width / cellWidth));
    }
    return lines;
  }

  private StyleSetter commonStyleSetter(Cell cell) {
    skipOccupied();
    bottom = top + cell.rowSize() - 1;
    right = left + cell.colSize() - 1;
    applyDefaultRowHeight();
    var result =
        ws.range(top, left, bottom, right)
            .style()
            .fontSize(layout.fontSizeOrDefault())
            .borderColor("d4d4d4")
            .borderStyle(BorderStyle.THIN)
            .horizontalAlignment("left")
            .verticalAlignment(CustomStyle.DEFAULT_ALIGNMENT)
            .merge();
    if (layout.fontName() != null) {
      result.fontName(layout.fontName());
    }
    if (Cell.CellType.NUMERIC == cell.cellType()) {
      ws.value(top, left, Long.parseLong(cell.value()));
    } else {
      ws.value(top, left, cell.value());
    }
    markOccupied();
    // top/left 가 다음 셀 위치로 이동하기 전에 스타일(행 높이, 하이퍼링크 등)을 적용
    applyStyle(cell, result);

    left += cell.colSize();
    if (this.autoLineWrap && right >= startCol + totalColSize - 1) {
      lineWrap();
    }
    return result;
  }

  /** 아직 높이가 지정되지 않은 row 에 기본 행 높이 적용 */
  private void applyDefaultRowHeight() {
    if (layout.defaultRowHeight() == null) {
      return;
    }
    for (int row = top; row <= bottom; row++) {
      if (!rowHeights.containsKey(row)) {
        setRowHeight(row, layout.defaultRowHeight());
      }
    }
  }

  /** 다음 row 로 이동 (위쪽 row 에서 병합되어 내려온 col 은 다음 셀 배치 시 건너뜀) */
  public void lineWrap() {
    // 셀 없이 넘어가는 빈 row 에도 기본 행 높이 적용
    if (layout.defaultRowHeight() != null && !rowHeights.containsKey(top)) {
      setRowHeight(top, layout.defaultRowHeight());
    }
    // fastexcel 은 셀이 없는 row 는 파일에 기록하지 않아 행 높이가 누락되므로, 빈 셀(서식만)을 하나 생성
    if (rowHeights.containsKey(top) && !occupied.containsKey(top)) {
      ws.style(top, 0).set();
    }
    top++;
    left = startCol;
    bottom = top;
    right = startCol;
  }

  /** 현재 위치가 위쪽 row 의 병합 셀로 이미 채워져 있으면 비어있는 위치까지 이동 */
  private void skipOccupied() {
    while (occupied.getOrDefault(top, new BitSet()).get(left)) {
      left++;
      if (left >= startCol + totalColSize) {
        lineWrap();
      }
    }
  }

  private void markOccupied() {
    for (int row = top; row <= bottom; row++) {
      occupied.computeIfAbsent(row, k -> new BitSet()).set(left, right + 1);
    }
  }
}
