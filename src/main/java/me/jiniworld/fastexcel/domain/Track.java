package me.jiniworld.fastexcel.domain;

import java.util.List;

/**
 * mcp-mds-scheduler 의 TrackDetailDto 대응 샘플 데이터
 *
 * @param title 타이틀 표기 (타이틀곡이 아니면 null)
 */
public record Track(
    int trackNo,
    String title,
    String trackFullName,
    String trackNameEn,
    String trackId,
    String trackArtistName,
    String trackArtistNameEn,
    String parentGenreName,
    String genreName,
    String uci,
    String isrc,
    String lyricist,
    String composed,
    String arranged) {

  public static List<Track> samples() {
    return List.of(
        new Track(
            1,
            "TITLE",
            "크리스마스 레시피 (Christmas Recipe)",
            "Christmas Recipe",
            "T0001",
            "박초롱 (에이핑크), 윤보미 (에이핑크)",
            "Park Cho Rong, Yoon Bo Mi",
            "가요",
            "Dance",
            "G7101234567890",
            "KRA382612345",
            "작사가1",
            "작곡가1",
            "편곡가1"),
        new Track(
            2,
            "SUB TITLE",
            "Christmas Candlelight",
            "Christmas Candlelight",
            "T0002",
            "김남주 (에이핑크), 오하영 (에이핑크)",
            "Kim Nam Joo, Oh Ha Young",
            "가요",
            "Ballad",
            "G7101234567891",
            "KRA382612346",
            "작사가2",
            "작곡가2",
            "편곡가2"),
        new Track(
            3,
            null,
            "Close To Midnight (23:59)",
            "Close To Midnight (23:59)",
            "T0003",
            "휘인 (Whee In), 후이(HUI)",
            "Whee In, HUI",
            "가요",
            "R&B",
            "G7101234567892",
            "KRA382612347",
            "작사가3",
            "작곡가3",
            "편곡가3"));
  }
}
