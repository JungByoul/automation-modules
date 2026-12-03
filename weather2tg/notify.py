"""텔레그램 Bot API 전송."""
from pathlib import Path

import requests


def _api(token: str, method: str, **kw) -> dict:
    try:
        r = requests.post(f"https://api.telegram.org/bot{token}/{method}", timeout=60, **kw)
        data = r.json()
    except (requests.RequestException, ValueError) as e:  # URL에 봇 토큰이 있으므로 유형만 남긴다
        raise RuntimeError(f"텔레그램 {method} 연결 실패 ({type(e).__name__})") from None
    if not data.get("ok"):
        raise RuntimeError(f"텔레그램 {method} 실패: {data}")
    return data


def send_text(token: str, chat_id: str, text: str) -> None:
    _api(token, "sendMessage", data={"chat_id": chat_id, "text": text})


def send_audio(token: str, chat_id: str, path: Path) -> None:
    """.ogg(Opus)는 음성메시지로, 그 외(mp3)는 오디오 파일로 보낸다."""
    method, field = ("sendVoice", "voice") if path.suffix == ".ogg" else ("sendAudio", "audio")
    with open(path, "rb") as f:
        _api(token, method, data={"chat_id": chat_id, "title": "오늘의 날씨"}, files={field: f})
