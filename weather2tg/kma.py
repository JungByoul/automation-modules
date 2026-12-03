"""기상청 단기예보 조회서비스 (공공데이터포털) 호출.

- 단기예보 getVilageFcst  : 오늘 최저/최고(TMN/TMX), 하늘(SKY), 강수확률(POP), 강수형태(PTY)
- 초단기실황 getUltraSrtNcst : 지금 기온(T1H)
"""
import math
from datetime import datetime, timedelta

import requests

BASE = "http://apis.data.go.kr/1360000/VilageFcstInfoService_2.0"

SKY = {"1": "맑음", "3": "구름 많음", "4": "흐림"}
PTY = {"1": "비", "2": "비나 눈", "3": "눈", "4": "소나기", "5": "빗방울", "6": "빗방울과 눈날림", "7": "눈날림"}


def latlon_to_grid(lat: float, lon: float) -> tuple[int, int]:
    """위경도 → 기상청 격자(nx, ny). 기상청 제공 LCC 변환식."""
    RE, GRID = 6371.00877, 5.0
    SLAT1, SLAT2, OLON, OLAT = 30.0, 60.0, 126.0, 38.0
    XO, YO = 43, 136
    DEG = math.pi / 180.0
    re = RE / GRID
    slat1, slat2, olon, olat = SLAT1 * DEG, SLAT2 * DEG, OLON * DEG, OLAT * DEG
    sn = math.log(math.cos(slat1) / math.cos(slat2)) / math.log(
        math.tan(math.pi * 0.25 + slat2 * 0.5) / math.tan(math.pi * 0.25 + slat1 * 0.5)
    )
    sf = math.tan(math.pi * 0.25 + slat1 * 0.5) ** sn * math.cos(slat1) / sn
    ro = re * sf / math.tan(math.pi * 0.25 + olat * 0.5) ** sn
    ra = re * sf / math.tan(math.pi * 0.25 + lat * DEG * 0.5) ** sn
    theta = lon * DEG - olon
    if theta > math.pi:
        theta -= 2.0 * math.pi
    if theta < -math.pi:
        theta += 2.0 * math.pi
    theta *= sn
    nx = int(math.floor(ra * math.sin(theta) + XO + 0.5))
    ny = int(math.floor(ro - ra * math.cos(theta) + YO + 0.5))
    return nx, ny


def _call(op: str, key: str, params: dict) -> list[dict]:
    try:
        r = requests.get(
            f"{BASE}/{op}",
            params={"serviceKey": key, "pageNo": 1, "numOfRows": 1000, "dataType": "JSON", **params},
            timeout=20,
        )
    except requests.RequestException as e:  # 메시지에 serviceKey 포함 URL이 들어가므로 유형만 남긴다
        raise RuntimeError(f"기상청 {op} 연결 실패 ({type(e).__name__})") from None
    if r.status_code != 200:  # URL에 serviceKey가 있으므로 예외 메시지에 URL을 넣지 않는다
        raise RuntimeError(f"기상청 {op} HTTP {r.status_code}")
    try:
        body = r.json()
    except ValueError:  # 키 오류 등은 XML로 옴
        raise RuntimeError(f"기상청 {op} 응답이 JSON이 아님: {r.text[:200]}")
    header = body["response"]["header"]
    if header["resultCode"] != "00":
        raise RuntimeError(f"기상청 {op} 오류 {header['resultCode']}: {header['resultMsg']}")
    return body["response"]["body"]["items"]["item"]


def today_forecast(key: str, nx: int, ny: int, now: datetime) -> dict:
    """오늘 06~21시 예보 요약. 02시 발표분(02:10 이후 제공)을 써야 오늘 TMN이 들어 있다."""
    today = now.strftime("%Y%m%d")
    items = _call("getVilageFcst", key, {"base_date": today, "base_time": "0200", "nx": nx, "ny": ny})
    out = {"tmn": None, "tmx": None, "pop_max": 0, "pop_max_time": None, "sky_am": None, "sky_pm": None, "pty": []}
    for it in items:
        if it["fcstDate"] != today:
            continue
        cat, val, hh = it["category"], it["fcstValue"], int(it["fcstTime"][:2])
        if cat == "TMN":
            out["tmn"] = round(float(val))
        elif cat == "TMX":
            out["tmx"] = round(float(val))
        if not 6 <= hh <= 21:
            continue
        if cat == "POP" and int(val) > out["pop_max"]:
            out["pop_max"], out["pop_max_time"] = int(val), hh
        elif cat == "SKY":
            if hh == 9:
                out["sky_am"] = SKY.get(val)
            elif hh == 15:
                out["sky_pm"] = SKY.get(val)
        elif cat == "PTY" and val != "0":
            out["pty"].append((hh, PTY.get(val, "강수")))
    return out


def current_temp(key: str, nx: int, ny: int, now: datetime) -> float | None:
    """초단기실황 기온. 매시 정시 관측분이 약 40분 뒤 제공되므로 40분 전 기준 시각을 쓴다."""
    base = now - timedelta(minutes=40)
    items = _call(
        "getUltraSrtNcst", key,
        {"base_date": base.strftime("%Y%m%d"), "base_time": base.strftime("%H00"), "nx": nx, "ny": ny},
    )
    for it in items:
        if it["category"] == "T1H":
            return float(it["obsrValue"])
    return None
