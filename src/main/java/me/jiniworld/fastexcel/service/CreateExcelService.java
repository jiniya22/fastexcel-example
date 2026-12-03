package me.jiniworld.fastexcel.service;

import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;
import java.util.EnumSet;
import java.util.List;
import java.util.Map;
import java.util.stream.Collectors;
import me.jiniworld.fastexcel.common.ExcelCreateException;
import me.jiniworld.fastexcel.domain.*;
import org.dhatim.fastexcel.*;
import org.springframework.stereotype.Service;

@Service
public class CreateExcelService {

  /** 발매 공지 서식 (MCPC-476) 타이틀 행 높이 */
  private static final double RELEASE_LETTER_TITLE_ROW_HEIGHT = 42;

  /** 발매 공지 서식 (MCPC-476) : 열 너비 10.07 / A열 1.07, 기본 행 높이 18, Tahoma 9, 왼쪽 정렬 셀 들여쓰기 */
  private static ExcelTable.Layout releaseLetterLayout() {
    final ExcelTable.BaseFont baseFont = ExcelTable.BaseFont.MALGUN_GOTHIC_10;
    return ExcelTable.Layout.builder()
        .columnWidth(baseFont.width(10.07))
        .marginColumnWidth(baseFont.width(1.07))
        .defaultRowHeight(18.0)
        .fontName("Tahoma")
        .fontSize(9)
        .indentLeftAligned(true)
        .build();
  }

  /** mcp-mds-scheduler AlbumReleaseLetterServiceImpl 양식 */
  public void createExcel1() {
    Content content = Content.sample();
    List<Track> tracks = Track.samples();
    List<Video> videos = Video.samples();
    try (OutputStream os = new FileOutputStream("output1.xlsx");
        Workbook workbook = createWorkbook(os);
        Worksheet ws = workbook.newWorksheet("Sheet1")) {
      final int TOTAL_COL_SIZE = 10;
      final double NOTICE_ROW_HEIGHT = 36;

      ws.setZoom(85);
      ExcelTable e = new ExcelTable(ws, TOTAL_COL_SIZE, true, releaseLetterLayout());
      e.rowHeight(RELEASE_LETTER_TITLE_ROW_HEIGHT);
      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, "Dreamus Release Letter", CustomStyle.style6(18)));

      // 앨범 정보
      e.applyTh(Cell.of(1, 1, "아티스트명"));
      e.applyTd(Cell.of(4, 1, content.data1()));
      e.applyTh(Cell.of(1, 1, "발매일"));
      e.applyTd(Cell.of(3, 1, content.data2()));
      e.applyTd(Cell.of(1, 1, content.data3(), CustomStyle.style1()));

      e.applyTh(Cell.of(1, 1, "앨범명"));
      e.applyTd(Cell.of(TOTAL_COL_SIZE - 1, 1, content.data4()));

      e.applyTh(Cell.of(1, 1, "타이틀 곡"));
      e.applyTd(
          Cell.of(
              TOTAL_COL_SIZE - 1,
              1,
              tracks.stream()
                  .filter(t -> t.title() != null)
                  .map(t -> String.format("(%s) %s", t.title(), t.trackFullName()))
                  .collect(Collectors.joining(", "))));

      e.applyTh(Cell.of(1, 1, "앨범 타입"));
      e.applyTd(Cell.of(4, 1, content.data6()));
      e.applyTh(Cell.of(1, 1, "앨범 코드"));
      e.applyTd(Cell.of(4, 1, content.data7()));

      e.applyTh(Cell.of(1, 1, "앨범 장르"));
      e.applyTd(Cell.of(4, 1, content.data8()));
      e.applyTh(Cell.of(1, 1, "뮤직비디오"));
      e.applyTd(Cell.of(3, 1, "없음 / 추후 공지 / 동시 공개"));
      e.applyTd(
          Cell.of(
              1,
              1,
              videos.stream().filter(v -> Video.VideoType.RELEASE_MV == v.videoType()).count(),
              CustomStyle.style1()));

      e.applyTh(Cell.of(1, 1, "기획사"));
      e.applyTd(Cell.of(4, 1, content.data10()));
      e.applyTh(Cell.of(1, 1, "유통사"));
      e.applyTd(Cell.of(4, 1, "Dreamus"));

      e.applyTh(Cell.of(1, 1, "발매 자료"));
      e.applyTd(Cell.of(4, 1, "https://mds.dreamuscompany.com", CustomStyle.style4()));
      e.applyTh(Cell.of(1, 1, "서비스 범위"));
      e.applyTd(Cell.of(2, 1, null));
      e.applyTh(Cell.of(1, 1, "정산 구분"));
      e.applyTd(Cell.of(1, 1, null));

      e.applyTh(Cell.of(1, 2, "앨범 소개"));
      e.applyTd(Cell.of(9, 2, "(중략)"));

      // 곡 정보
      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, "곡 정보"));
      e.applyTh(Cell.of(1, 1, "Track", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "타이틀", CustomStyle.style7()));
      e.applyTh(Cell.of(3, 1, "곡명", CustomStyle.style7()));
      e.applyTh(Cell.of(2, 1, "곡 코드", CustomStyle.style7()));
      e.applyTh(Cell.of(3, 1, "아티스트명", CustomStyle.style7()));
      for (Track track : tracks) {
        e.applyTd(Cell.of(1, 1, track.trackNo(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.title(), CustomStyle.style1()));
        e.applyTd(Cell.of(3, 1, track.trackFullName(), CustomStyle.style1()));
        e.applyTd(Cell.of(2, 1, track.trackId(), CustomStyle.style1()));
        e.applyTd(Cell.of(3, 1, track.trackArtistName(), CustomStyle.style1()));
      }

      // 영상 정보 (RELEASE_MV, TEASER 만)
      var validVideos =
          videos.stream()
              .filter(
                  v ->
                      EnumSet.of(Video.VideoType.RELEASE_MV, Video.VideoType.TEASER)
                          .contains(v.videoType()))
              .toList();
      if (!validVideos.isEmpty()) {
        e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, "영상 정보"));
        for (Video video : validVideos) {
          e.applyTh(Cell.of(1, 1, "영상명"));
          e.applyTd(Cell.of(TOTAL_COL_SIZE - 1, 1, video.videoName()));

          e.applyTh(Cell.of(1, 1, "곡명"));
          e.applyTd(Cell.of(4, 1, video.trackFullName()));
          e.applyTh(Cell.of(1, 1, "정산 곡 코드"));
          e.applyTd(Cell.of(4, 1, video.trackId()));

          e.applyTh(Cell.of(1, 1, "영상 타입"));
          e.applyTd(Cell.of(4, 1, video.videoType().getDescription()));
          e.applyTh(Cell.of(1, 1, "심의 기관"));
          e.applyTd(Cell.of(4, 1, video.ratingOrgType()));

          e.applyTh(Cell.of(1, 1, "심의 일자"));
          e.applyTd(Cell.of(4, 1, null));
          e.applyTh(Cell.of(1, 1, "심의 등급"));
          e.applyTd(Cell.of(4, 1, video.ratingLevelType()));
        }
      }

      // 공지 및 요청 사항
      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, "공지 및 요청 사항"));
      e.rowHeight(NOTICE_ROW_HEIGHT);
      e.applyTd(
          Cell.of(
              5,
              1,
              "* 모든 앨범 정보는 기재된 그대로 반영 필수\n" + "(표기 순서 / 띄어쓰기 / 영문 대소문자 등 모든 텍스트)",
              CustomStyle.wrapText()));
      e.applyTd(Cell.of(5, 1, "1. 최신 앨범 WEB / APP 1면 노출 요청 드립니다.", CustomStyle.style8()));

      e.rowHeight(NOTICE_ROW_HEIGHT);
      e.applyTd(Cell.of(5, 1, "* 발매 시간 엄수 요망"));
      e.applyTd(Cell.of(5, 1, getNoticeForTitleTracks(tracks)));

      e.rowHeight(NOTICE_ROW_HEIGHT);
      e.applyTd(Cell.of(5, 1, "* 국내/해외 서비스 가능 || * 국내 서비스 한정 오픈"));
      e.applyTd(Cell.of(5, 1, "3. 발매 시간에 맞추어 전체 트랙의 실시간 가사 서비스 (싱크 적용) 잘 부탁 드립니다."));

      e.rowHeight(NOTICE_ROW_HEIGHT);
      e.applyTd(
          Cell.of(
              5,
              2,
              "* UCI 코드는 본 메일에 첨부된 트랙리스트 참조\n" + "**발매 시간 전 모든 앨범 DB 정보 및 음원 유출에 각별히 유의해 주시기 바랍니다.",
              CustomStyle.wrapText()));
      e.applyTd(Cell.of(5, 1, "4. 첨부 파일 참조하시어 저작권자 정보 반영 요청 드리며, 크레딧 표기는 트랙리스트 순서대로 노출 요청 드립니다."));
      e.rowHeight(NOTICE_ROW_HEIGHT);
      e.applyTd(Cell.of(5, 1, "5. 장르 '인디' 추가 반영 부탁드립니다.")); // indieMusicYn == Y 인 경우

      for (int i = 0; i < 3; i++) {
        e.rowHeight(NOTICE_ROW_HEIGHT);
        e.applyTd(Cell.of(5, 1, null));
        e.applyTd(Cell.of(5, 1, null));
      }

      // Dreamus 담당자 안내
      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, "Dreamus 담당자 안내"));
      e.applyTd(Cell.of(1, 2, "공지/자료", CustomStyle.style1()));
      e.applyTd(Cell.of(2, 1, null));
      e.applyTd(Cell.of(4, 1, null));
      e.applyTd(Cell.of(3, 1, null));

      e.applyTd(Cell.of(2, 1, null));
      e.applyTd(Cell.of(4, 1, null));
      e.applyTd(Cell.of(3, 1, null));
      e.rowHeight(49.5);
      e.applyTd(
          Cell.of(
              TOTAL_COL_SIZE,
              1,
              "※ 본 메일 내에 포함된 정보는 지정된 수신자가 계약 등을 통해 정해진 범위에서만 사용할 목적으로 제공되는 정보입니다. 따라서, 권한 없이 본 메일에 포함된 정보의 전부 또는 일부를 무단으로 배포 또는 공개할 경우 법적인 책임이 발생할 수 있음을 알려 드립니다. 만약 메일을 잘못 발송하였거나 수신하였다면, 해당 사실을 발신자에게 알려 주시기 바라며, 해당 메일을 즉시 삭제해 주시기 바랍니다.",
              CustomStyle.footerStyle()));
    } catch (IOException e) {
      throw new ExcelCreateException();
    }
  }

  private String getNoticeForTitleTracks(List<Track> tracks) {
    var titleTracks = tracks.stream().filter(t -> t.title() != null).toList();
    if (titleTracks.isEmpty()) return null;
    StringBuilder sb = new StringBuilder("2. ");
    for (int i = 0; i < titleTracks.size(); i++) {
      if (i != 0) sb.append(", ");
      var titleTrack = titleTracks.get(i);
      sb.append(
          String.format(
              "%s번 트랙 '%s' 타이틀 표기 요청 드립니다.", titleTrack.trackNo(), titleTrack.trackFullName()));
    }
    return sb.toString();
  }

  /** mcp-mds-scheduler AlbumTrackListListReleaseLetterServiceImpl 양식 */
  public void createExcel2() {
    Content content = Content.sample();
    List<Track> tracks = Track.samples();
    List<Video> videos = Video.samples();
    try (OutputStream os = new FileOutputStream("output2.xlsx");
        Workbook workbook = createWorkbook(os, ExcelTable.BaseFont.CALIBRI_11);
        Worksheet ws = workbook.newWorksheet("Sheet1")) {
      final int TOTAL_COL_SIZE = 17;
      final double ALBUM_ROW_HEIGHT = 25.5;
      final ExcelTable.BaseFont baseFont = ExcelTable.BaseFont.CALIBRI_11;

      ws.setZoom(85);
      ExcelTable e =
          new ExcelTable(
              ws,
              TOTAL_COL_SIZE,
              false,
              ExcelTable.Layout.builder()
                  .columnWidth(baseFont.width(15))
                  .marginColumnWidth(baseFont.width(4.27))
                  .columnWidths(
                      Map.of(
                          "F", baseFont.width(10),
                          "G", baseFont.width(6),
                          "H", baseFont.width(10),
                          "I", baseFont.width(10),
                          "K", baseFont.width(21),
                          "L", baseFont.width(10),
                          "O", baseFont.width(6),
                          "P", baseFont.width(6),
                          "Q", baseFont.width(10)))
                  .defaultRowHeight(16.5)
                  .fontName("Malgun Gothic")
                  .fontSize(9)
                  .indentLeftAligned(true)
                  .build());
      e.rowHeight(21); // 1번 행 (빈 행)
      e.lineWrap();

      e.rowHeight(21.75); // 타이틀 (문서 21.8 → 엑셀은 0.75pt(1px) 단위로 저장)
      e.applyTd(
          Cell.of(
              11,
              1,
              "Dreamus TRACK LIST",
              CustomStyle.builder().fontColor("002060").isBold(true).fontSize(14).build()));
      e.lineWrap();

      // 앨범 정보
      e.rowHeight(18);
      e.applyTh(Cell.of(11, 1, "앨범 정보"));
      e.lineWrap();

      e.rowHeight(ALBUM_ROW_HEIGHT);
      e.applyTh(Cell.of(2, 1, "아티스트명"));
      e.applyTd(Cell.of(2, 1, content.data1(), CustomStyle.style1()));
      e.applyTh(Cell.of(3, 1, "기획사명"));
      e.applyTd(Cell.of(2, 1, content.data10(), CustomStyle.style1()));
      e.applyTh(Cell.of(1, 1, "해외 발매 가능 지역"));
      e.applyTd(Cell.of(1, 1, null, CustomStyle.style1()));
      e.lineWrap();

      e.rowHeight(ALBUM_ROW_HEIGHT);
      e.applyTh(Cell.of(2, 1, "영문 아티스트명"));
      e.applyTd(Cell.of(2, 1, "Apink, Whee In, HUI", CustomStyle.style1()));
      e.applyTh(Cell.of(3, 1, "영문 기획사명"));
      e.applyTd(Cell.of(2, 1, null, CustomStyle.style1()));
      e.lineWrap();

      e.rowHeight(ALBUM_ROW_HEIGHT);
      e.applyTh(Cell.of(2, 1, "앨범명"));
      e.applyTd(Cell.of(2, 1, content.data4(), CustomStyle.style1()));
      e.applyTh(Cell.of(3, 1, "앨범 코드"));
      e.applyTd(Cell.of(2, 1, content.data7(), CustomStyle.style1()));
      e.lineWrap();

      e.rowHeight(ALBUM_ROW_HEIGHT);
      e.applyTh(Cell.of(2, 1, "영문 앨범명"));
      e.applyTd(Cell.of(2, 1, content.data4(), CustomStyle.style1()));
      e.applyTh(Cell.of(3, 1, "UPC"));
      e.applyTd(Cell.of(2, 1, "8800000000000", CustomStyle.style1()));
      e.lineWrap();

      e.rowHeight(ALBUM_ROW_HEIGHT);
      e.applyTh(Cell.of(2, 1, "앨범 장르"));
      e.applyTd(Cell.of(2, 1, content.data8(), CustomStyle.style1()));
      e.applyTh(Cell.of(3, 1, "앨범 타입"));
      e.applyTd(Cell.of(2, 1, content.data6(), CustomStyle.style1()));
      e.lineWrap();

      e.rowHeight(ALBUM_ROW_HEIGHT);
      e.applyTh(Cell.of(2, 1, "뮤직비디오"));
      e.applyTd(
          Cell.of(
              2,
              1,
              videos.stream().filter(v -> v.videoType() == Video.VideoType.RELEASE_MV).count(),
              CustomStyle.style1()));
      e.applyTh(Cell.of(3, 1, "티저"));
      e.applyTd(
          Cell.of(
              2,
              1,
              videos.stream().filter(v -> v.videoType() == Video.VideoType.TEASER).count(),
              CustomStyle.style1()));
      e.lineWrap();
      e.lineWrap();

      // 곡 정보
      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, "곡 정보"));
      e.lineWrap();

      e.rowHeight(29.25); // 곡 정보 필드명 (문서 29.3)
      e.applyTh(Cell.of(1, 1, "장르 중분류", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "장르", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "아티스트명", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "영문 아티스트명", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "타이틀", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "Track", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "곡명", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "영문 곡명", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "발매일", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "곡 코드", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "UCI", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "ISRC", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "작사", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "작곡", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "편곡", CustomStyle.style7()));
      e.applyTh(Cell.of(1, 1, "기발매 여부", CustomStyle.style7()));
      e.applyTh(
          Cell.of(
              1,
              1,
              "타사 권리일 경우\n(유통사명 기재)",
              CustomStyle.builder()
                  .fillColor("f2f2f2")
                  .isBold(true)
                  .fontColor(Color.BLACK)
                  .isWrapText(true)
                  .build()));
      e.lineWrap();

      for (Track track : tracks) {
        e.applyTd(Cell.of(1, 1, track.parentGenreName(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.genreName(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.trackArtistName()));
        e.applyTd(Cell.of(1, 1, track.trackArtistNameEn()));
        e.applyTd(Cell.of(1, 1, track.title(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.trackNo(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.trackFullName()));
        e.applyTd(Cell.of(1, 1, track.trackNameEn()));
        e.applyTd(Cell.of(1, 1, content.data2(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.trackId(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.uci(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.isrc(), CustomStyle.style1()));
        e.applyTd(Cell.of(1, 1, track.lyricist()));
        e.applyTd(Cell.of(1, 1, track.composed()));
        e.applyTd(Cell.of(1, 1, track.arranged()));
        e.applyTd(Cell.of(1, 1, null));
        e.applyTd(Cell.of(1, 1, null));
        e.lineWrap();
      }
    } catch (IOException e) {
      throw new ExcelCreateException();
    }
  }

  public void createExcel4() {
    Title title = Title.sample();
    Content content = Content.sample();
    try (OutputStream os = new FileOutputStream("output4.xlsx");
        Workbook workbook = createWorkbook(os);
        Worksheet ws = workbook.newWorksheet("Sheet1")) {
      final int TOTAL_COL_SIZE = 8;
      ws.setZoom(85);
      ExcelTable e = new ExcelTable(ws, TOTAL_COL_SIZE, true, releaseLetterLayout());
      e.rowHeight(RELEASE_LETTER_TITLE_ROW_HEIGHT);
      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, "Title", CustomStyle.style6(18)));

      e.applyTh(Cell.of(1, 1, title.title1()));
      e.applyTd(Cell.of(3, 1, content.data1()));
      e.applyTh(Cell.of(1, 1, title.title2()));
      e.applyTd(Cell.of(2, 1, content.data2()));
      e.applyTd(Cell.of(1, 1, content.data2()));

      e.applyTh(Cell.of(1, 1, title.title3()));
      e.applyTd(Cell.of(3, 1, content.data3()));
      e.applyTh(Cell.of(1, 1, title.title4()));
      e.applyTd(Cell.of(3, 1, content.data4()));

      e.applyTh(Cell.of(1, 1, title.title5()));
      e.applyTd(Cell.of(3, 1, content.data5()));
      e.applyTh(Cell.of(1, 1, title.title6()));
      e.applyTd(Cell.of(3, 1, content.data6()));

      e.applyTh(Cell.of(1, 1, title.title7()));
      e.applyTd(Cell.of(7, 1, content.data7()));

      e.applyTh(Cell.of(1, 1, title.title8()));
      e.applyTd(Cell.of(3, 1, content.data8()));
      e.applyTh(Cell.of(1, 1, title.title9()));
      e.applyTd(Cell.of(3, 1, content.data9()));

      e.applyTh(Cell.of(1, 1, title.title10()));
      e.applyTd(Cell.of(3, 1, content.data10()));
      e.applyTh(Cell.of(1, 1, title.title11()));
      e.applyTd(Cell.of(3, 1, content.data11()));

      e.applyTh(Cell.of(1, 1, title.title12()));
      e.applyTd(Cell.of(3, 1, content.data12()));
      e.applyTh(Cell.of(1, 1, title.title13()));
      e.applyTd(Cell.of(3, 1, content.data13()));

      e.applyTh(Cell.of(1, 1, title.title14()));
      e.applyTd(Cell.of(3, 1, content.data14(), CustomStyle.style4()));
      e.applyTh(Cell.of(1, 1, title.title15()));
      e.applyTd(Cell.of(1, 1, content.data15()));
      e.applyTh(Cell.of(1, 1, title.title16()));
      e.applyTd(Cell.of(1, 1, content.data16()));

      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, title.title17()));
      e.applyTd(Cell.of(TOTAL_COL_SIZE, 1, content.data17(), CustomStyle.style1()));
      e.applyTd(Cell.of(TOTAL_COL_SIZE, 1, content.data17(), CustomStyle.style1()));
      e.applyTd(Cell.of(TOTAL_COL_SIZE, 1, content.data17(), CustomStyle.style2()));
      e.applyTd(Cell.of(TOTAL_COL_SIZE, 1, content.data17(), CustomStyle.style3()));

      e.applyTh(Cell.of(TOTAL_COL_SIZE, 1, title.title18()));

      e.applyTd(Cell.of(1, 2, "공지/자료", CustomStyle.style1()));
      e.applyTd(Cell.of(2, 1, null));
      e.applyTd(Cell.of(3, 1, null));
      e.applyTd(Cell.of(2, 1, null));

      e.applyTd(Cell.of(2, 1, null));
      e.applyTd(Cell.of(3, 1, null));
      e.applyTd(Cell.of(2, 1, null));
    } catch (IOException e) {
      throw new ExcelCreateException();
    }
  }

  public Workbook createWorkbook(OutputStream os) {
    return createWorkbook(os, ExcelTable.BaseFont.MALGUN_GOTHIC_10);
  }

  /** 기본 글꼴(표준 스타일)은 열 너비의 단위가 되므로, 서식 기준 파일과 동일하게 지정 */
  public Workbook createWorkbook(OutputStream os, ExcelTable.BaseFont baseFont) {
    Workbook workbook = new Workbook(os, "fastexcel-example", "1.0");
    workbook.setGlobalDefaultFont(baseFont.fontName(), baseFont.fontSize());
    return workbook;
  }
}
