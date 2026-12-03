"""평일 아침 날씨 음성 알림: 기상청 + 에어코리아 → 한국어 멘트 → TTS → 텔레그램.

사용:
    python main.py            # 수집 → 음성 생성 → 텔레그램 전송
    python main.py --dry-run  # 전송 없이 멘트 출력 + 음성 파일만 생성
"""
import argparse
import asyncio
import os
import shutil
import subprocess
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

import edge_tts

import air
import kma
import notify

KST = timezone(timedelta(hours=9))
HERE = Path(__file__).resolve().parent
WEEKDAY = "월화수목금토일"

try:  # 로컬 실행 시 .env 사용 (Actions에서는 Secrets/Variables가 환경변수로 들어옴)
    from dotenv import load_dotenv
    load_dotenv(HERE / ".env")
except ImportError:
    pass


def env(name: str, default: str | None = None) -> str | None:
    v = os.environ.get(name, "").strip()
    return v or default


def deg(t: float | int) -> str:
    t = round(t)
    return f"영하 {-t}도" if t < 0 else f"{t}도"


def hour(h: int) -> str:
    if h < 12:
        return f"오전 {h}시"
    return "낮 12시" if h == 12 else f"오후 {h - 12}시"


def section(place: str, cur: float | None, fc: dict, dust: dict | None, dust_err: str | None) -> str:
    """한 지역의 날씨 멘트."""
    lines = [f"{place}입니다."]

    temps = []
    if cur is not None:
        temps.append(f"지금 기온은 {deg(cur)}")
    if fc["tmn"] is not None and fc["tmx"] is not None:
        temps.append(f"오늘 최저 {deg(fc['tmn'])}, 최고 {deg(fc['tmx'])}")
    if temps:
        lines.append(", ".join(temps) + "입니다.")

    am, pm = fc["sky_am"], fc["sky_pm"]
    if am and pm:
        lines.append(f"하늘은 하루 종일 {am}." if am == pm else f"하늘은 오전 {am}, 오후 {pm}.")

    if fc["pty"]:
        first_h, kind = fc["pty"][0]
        lines.append(f"{hour(first_h)}쯤부터 {kind} 소식이 있어요. 우산 꼭 챙기세요.")
    elif fc["pop_max"] >= 60:
        lines.append(f"{hour(fc['pop_max_time'])} 강수확률이 {fc['pop_max']}퍼센트예요. 우산 챙기세요.")
    elif fc["pop_max"] >= 30:
        lines.append(f"강수확률은 최대 {fc['pop_max']}퍼센트예요. 작은 우산이 있으면 든든하겠어요.")
    else:
        lines.append("비 소식은 없어요.")

    if dust:
        parts = [f"미세먼지 {dust['pm10']}" if dust["pm10"] else None,
                 f"초미세먼지 {dust['pm25']}" if dust["pm25"] else None]
        parts = [p for p in parts if p]
        if parts:
            bad = any(g in ("나쁨", "매우 나쁨") for g in (dust["pm10"], dust["pm25"]))
            lines.append(", ".join(parts) + "." + (" 마스크 챙기세요." if bad else ""))
    elif dust_err:
        lines.append("미세먼지 정보는 지금 가져오지 못했어요.")
    return " ".join(lines)


def compose(now: datetime, sections: list[str]) -> str:
    head = f"좋은 아침이에요. {now.month}월 {now.day}일 {WEEKDAY[now.weekday()]}요일 날씨입니다."
    return "\n\n".join([head, *sections, "오늘도 좋은 하루 보내세요."])


def parse_locations() -> list[dict]:
    """LOCATIONS="이름,nx,ny,측정소;이름,nx,ny,측정소" 우선. 없으면 단일 지역 변수(LAT/LON 또는 NX/NY) 사용."""
    raw = env("LOCATIONS")
    if raw:
        locs = []
        for chunk in raw.split(";"):
            if not chunk.strip():
                continue
            name, nx, ny, *rest = [p.strip() for p in chunk.split(",")]
            locs.append({"name": name, "nx": int(nx), "ny": int(ny), "station": rest[0] if rest and rest[0] else None})
        return locs
    if env("NX") and env("NY"):
        nx, ny = int(env("NX")), int(env("NY"))
    else:
        nx, ny = kma.latlon_to_grid(float(env("LAT", "37.5665")), float(env("LON", "126.9780")))
    return [{"name": env("LOCATION_NAME", "우리 동네"), "nx": nx, "ny": ny, "station": env("AIR_STATION")}]


def build_section(loc: dict, key: str, air_key: str, now: datetime) -> str:
    fc = kma.today_forecast(key, loc["nx"], loc["ny"], now)
    try:
        cur = kma.current_temp(key, loc["nx"], loc["ny"], now)
    except Exception as e:  # 실황은 없어도 멘트는 가능
        print(f"[경고] {loc['name']} 현재 기온 조회 실패: {e}", file=sys.stderr)
        cur = None
    dust, dust_err = None, None
    if loc["station"]:
        try:
            dust = air.fine_dust(air_key, loc["station"])
        except Exception as e:
            dust_err = str(e)
            print(f"[경고] {loc['name']} 미세먼지 조회 실패: {e}", file=sys.stderr)
    return section(loc["name"], cur, fc, dust, dust_err)


async def _tts(text: str, voice: str, path: Path) -> None:
    await edge_tts.Communicate(text, voice).save(str(path))


def make_audio(text: str, voice: str, out_dir: Path) -> Path:
    """mp3 생성 후 ffmpeg가 있으면 텔레그램 음성메시지용 OGG/Opus로 변환."""
    mp3 = out_dir / "weather.mp3"
    asyncio.run(_tts(text, voice, mp3))
    if shutil.which("ffmpeg"):
        ogg = out_dir / "weather.ogg"
        subprocess.run(
            ["ffmpeg", "-y", "-loglevel", "error", "-i", str(mp3), "-c:a", "libopus", "-b:a", "48k", str(ogg)],
            check=True,
        )
        return ogg
    return mp3


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true", help="전송하지 않고 멘트 출력 + 음성 파일만 생성")
    args = ap.parse_args()

    token, chat_id = env("TELEGRAM_BOT_TOKEN"), env("TELEGRAM_CHAT_ID")
    if not args.dry_run and not (token and chat_id):
        sys.exit("TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID 가 필요합니다.")

    key = env("KMA_SERVICE_KEY")
    if not key:
        sys.exit("KMA_SERVICE_KEY 가 필요합니다.")
    now = datetime.now(KST)
    sections, errors = [], []
    try:
        for loc in parse_locations():
            try:
                sections.append(build_section(loc, key, env("AIR_SERVICE_KEY", key), now))
            except Exception as e:  # 한 지역이 실패해도 나머지는 보낸다
                errors.append(f"{loc['name']}: {e}")
                print(f"[경고] {loc['name']} 예보 조회 실패: {e}", file=sys.stderr)
    except Exception as e:  # LOCATIONS 형식 오류 등
        errors.append(f"설정 오류: {e}")

    if not sections:
        msg = "⚠️ 아침 날씨 알림 실패\n" + "\n".join(errors)
        print(msg, file=sys.stderr)
        if not args.dry_run:
            notify.send_text(token, chat_id, msg)
        return 1
    text = compose(now, sections)

    print(text)
    out_dir = HERE / "out"
    out_dir.mkdir(exist_ok=True)
    audio = None
    try:
        audio = make_audio(text, env("TTS_VOICE", "ko-KR-SunHiNeural"), out_dir)
        print(f"[음성] {audio}")
    except Exception as e:  # 음성 실패해도 텍스트는 보낸다
        print(f"[경고] 음성 생성 실패: {e}", file=sys.stderr)

    if args.dry_run:
        return 0
    notify.send_text(token, chat_id, f"🌤 {text}" + ("\n\n⚠️ " + " / ".join(errors) if errors else ""))
    if audio:
        notify.send_audio(token, chat_id, audio)
    return 0


if __name__ == "__main__":
    sys.exit(main())
