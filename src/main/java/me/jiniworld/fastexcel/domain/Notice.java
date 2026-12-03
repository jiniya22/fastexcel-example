package me.jiniworld.fastexcel.domain;

public record Notice(
    String notice1,
    String notice2,
    String notice3,
    String notice4,
    String request1,
    String request2,
    String request3,
    String request4) {
  public static Notice sample() {
    return new Notice(
        """
            * 모든 앨범 정보는 기재된 그대로 반영 필수
            (표기 순서 / 띄어쓰기 / 영문 대소문자 등 모든 텍스트)
            """,
        "* 발매 시간 엄수 요망",
        "* 국내/해외 서비스 가능 || * 국내 서비스 한정 오픈",
        """
            * UCI 코드는 본 메일에 첨부된 트랙리스트 참조
            **발매 시간 전 모든 앨범 DB 정보 및 음원 유출에 각별히 유의해 주시기 바랍니다.
            """,
        "1. 최신 앨범 WEB / APP 1면 노출 요청 드립니다.",
        "2. 1번 트랙 '크리스마스 레시피 (Christmas Recipe)' 타이틀 표기 요청 드립니다., 2번 트랙 'Christmas Candlelight' 타이틀 표기 요청 드립니다., 3번 트랙 'Close To Midnight (23:59)' 타이틀 표기 요청 드립니다.",
        "3. 발매 시간에 맞추어 전체 트랙의 실시간 가사 서비스 (싱크 적용) 잘 부탁 드립니다.",
        "4. 첨부 파일 참조하시어 저작권자 정보 반영 요청 드리며, 크레딧 표기는 트랙리스트 순서대로 노출 요청 드립니다.");
  }
}
