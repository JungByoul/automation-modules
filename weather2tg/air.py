"""에어코리아(한국환경공단) 측정소별 실시간 미세먼지."""
import requests

URL = "http://apis.data.go.kr/B552584/ArpltnInforInqireSvc/getMsrstnAcctoRltmMesureDnsty"
GRADE = {"1": "좋음", "2": "보통", "3": "나쁨", "4": "매우 나쁨"}


def _grade_from_value(value: int, cuts: tuple[int, int, int]) -> str:
    for cut, name in zip(cuts, ("좋음", "보통", "나쁨")):
        if value <= cut:
            return name
    return "매우 나쁨"


def _grade(item: dict, kind: str, cuts: tuple[int, int, int]) -> str | None:
    g = item.get(f"{kind}Grade1h") or item.get(f"{kind}Grade")
    if g in GRADE:
        return GRADE[g]
    v = item.get(f"{kind}Value")
    if v and v.isdigit():  # 등급이 비어 있으면 농도로 직접 판정
        return _grade_from_value(int(v), cuts)
    return None


def fine_dust(key: str, station: str) -> dict:
    try:
        r = requests.get(
            URL,
            params={
                "serviceKey": key, "returnType": "json", "numOfRows": 1, "pageNo": 1,
                "stationName": station, "dataTerm": "DAILY", "ver": "1.3",
            },
            timeout=20,
        )
    except requests.RequestException as e:  # 메시지에 serviceKey 포함 URL이 들어가므로 유형만 남긴다
        raise RuntimeError(f"에어코리아 연결 실패 ({type(e).__name__})") from None
    if r.status_code != 200:  # URL에 serviceKey가 있으므로 예외 메시지에 URL을 넣지 않는다
        raise RuntimeError(f"에어코리아 HTTP {r.status_code}")
    try:
        items = r.json()["response"]["body"]["items"]
    except (ValueError, KeyError):
        raise RuntimeError(f"에어코리아 응답 이상: {r.text[:200]}")
    if not items:
        raise RuntimeError(f"에어코리아: 측정소 '{station}' 데이터 없음")
    it = items[0]
    return {
        "pm10": _grade(it, "pm10", (30, 80, 150)),
        "pm25": _grade(it, "pm25", (15, 35, 75)),
        "time": it.get("dataTime"),
    }
