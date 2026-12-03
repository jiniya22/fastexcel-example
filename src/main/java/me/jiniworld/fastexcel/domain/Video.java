package me.jiniworld.fastexcel.domain;

import java.util.List;

/** mcp-mds-scheduler 의 VideoSimple 대응 샘플 데이터 */
public record Video(
    String videoName,
    String trackFullName,
    String trackId,
    VideoType videoType,
    String ratingOrgType,
    String ratingLevelType) {

  public enum VideoType {
    RELEASE_MV("뮤직비디오"),
    TEASER("티저"),
    ETC("기타");

    private final String description;

    VideoType(String description) {
      this.description = description;
    }

    public String getDescription() {
      return description;
    }
  }

  public static List<Video> samples() {
    return List.of(
        new Video(
            "크리스마스 레시피 (Christmas Recipe) M/V",
            "크리스마스 레시피 (Christmas Recipe)",
            "T0001",
            VideoType.RELEASE_MV,
            "영상물등급위원회",
            "전체관람가"),
        new Video(
            "크리스마스 레시피 (Christmas Recipe) Teaser",
            "크리스마스 레시피 (Christmas Recipe)",
            "T0001",
            VideoType.TEASER,
            "영상물등급위원회",
            "전체관람가"),
        new Video("Behind Film", "Christmas Candlelight", "T0002", VideoType.ETC, null, null));
  }
}
