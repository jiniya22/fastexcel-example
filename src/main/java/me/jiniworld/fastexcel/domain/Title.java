package me.jiniworld.fastexcel.domain;

public record Title(
    String title1,
    String title2,
    String title3,
    String title4,
    String title5,
    String title6,
    String title7,
    String title8,
    String title9,
    String title10,
    String title11,
    String title12,
    String title13,
    String title14,
    String title15,
    String title16,
    String title17,
    String title18,
    String title19,
    String title20) {
  public static Title sample() {
    return new Title(
        "아티스트명",
        "발매일",
        "앨범명",
        "타이틀 곡",
        "앨범 타입",
        "앨범 코드",
        "앨범 장르",
        "뮤직비디오",
        "기획사",
        "유통사",
        "발매 자료",
        "서비스 범위",
        "정산 구분",
        "앨범 소개",
        "곡 정보",
        "공지 및 요청 사항",
        "Dreamus 담당자 안내",
        "t18",
        "공지/자료",
        "t20");
  }
}
