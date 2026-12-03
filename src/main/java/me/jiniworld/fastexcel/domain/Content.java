package me.jiniworld.fastexcel.domain;

public record Content(
    String data1,
    String data2,
    String data3,
    String data4,
    String data5,
    String data6,
    String data7,
    String data8,
    String data9,
    String data10,
    String data11,
    String data12,
    String data13,
    String data14,
    String data15,
    String data16,
    String data17,
    String data18) {
  public static Content sample() {
    return new Content(
        "박초롱 (에이핑크),  윤보미 (에이핑크), 김남주 (에이핑크), 오하영 (에이핑크), 휘인 (Whee In), 후이(HUI)",
        "2026-12-01",
        "18:00",
        "2026 Winter With US : Christmas Recipe",
        "(Main) Close To Midnight (23:59), (Sub) 크리스마스 레시피 (Christmas Recipe), (Sub) Christmas Candlelight",
        "EP/미니",
        "SJB074506",
        "Dance",
        "없음 / 추후 공지 / 동시 공개",
        "위드어스 엔터테인먼트",
        "Dreamus",
        "https://mds.dreamuscompany.com",
        "d13",
        "d14",
        "(중략)",
        "d16",
        "d17",
        "d18");
  }
}
