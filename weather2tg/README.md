# weather2tg — 평일 아침 날씨 음성 알림

평일(월~금) 06:20, 오늘 날씨를 한국어 음성메시지로 텔레그램에 보내준다. 폰 알림을 탭하면 바로 들을 수 있다.
GitHub Actions에서 돌아가서 PC가 꺼져 있어도 동작한다.

> 예시 멘트(지역별로 이어서 읽음): "좋은 아침이에요. 12월 4일 금요일 날씨입니다. 서울입니다. 지금 기온은 영하 1도, 오늘 최저 영하 3도, 최고 6도입니다.
> 하늘은 오전 맑음, 오후 흐림. 오후 3시 강수확률이 70퍼센트예요. 우산 챙기세요. 미세먼지 나쁨, 초미세먼지 보통. 마스크 챙기세요."

## 동작 흐름

```
GitHub Actions (cron: 평일 06:20 KST)
 → 기상청 단기예보(02시 발표분): 오늘 최저/최고, 오전·오후 하늘, 06~21시 강수확률·강수형태
 → 기상청 초단기실황: 지금 기온
 → 에어코리아: 측정소 실시간 미세먼지·초미세먼지 등급
 → 멘트 생성 → edge-tts(ko-KR-SunHiNeural) mp3 → ffmpeg로 OGG/Opus
 → 텔레그램 텍스트 + 음성메시지
```

- 우산 알림: 강수형태 예보가 있으면 "몇 시쯤부터 비", 없더라도 강수확률 60% 이상이면 "우산 챙기세요", 30% 이상이면 "작은 우산".
- 미세먼지·현재기온 조회가 실패해도 나머지로 알림은 보낸다. 기상청 예보 자체가 실패하면 텔레그램으로 실패 메시지를 보낸다.
- 에러 메시지에는 API 키·봇 토큰이 들어간 URL을 남기지 않는다.

## 준비 (최초 1회)

1. **공공데이터포털** (data.go.kr) 에서 활용신청 — 같은 인증키로 둘 다 사용
   - `기상청_단기예보 ((구)_동네예보) 조회서비스`
   - `한국환경공단_에어코리아_대기오염정보`
   - 마이페이지의 **일반 인증키(Decoding)** 를 사용. 승인 직후엔 1~2시간 동안 403/인증오류가 날 수 있음.
2. **텔레그램 봇**
   - @BotFather → `/newbot` → 봇 토큰 받기
   - 만든 봇에게 아무 메시지나 보낸 뒤 `https://api.telegram.org/bot<토큰>/getUpdates` 열어서 `chat.id` 확인
3. **GitHub 레포 설정** → Settings → Secrets and variables → Actions
   - Secrets: `KMA_SERVICE_KEY`, `TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_ID` (선택: `AIR_SERVICE_KEY`)
   - Variables:

     | 이름 | 예시 | 설명 |
     |---|---|---|
     | `LOCATIONS` | `용두동,61,127,동대문구;여의도동,59,126,영등포구` | 여러 지역을 한 번에. `이름,격자X,격자Y,측정소`를 `;`로 구분. 있으면 아래 단일 지역 설정은 무시 |
     | `LAT`, `LON` | `37.5665`, `126.9780` | 동네 위경도 (자동으로 기상청 격자로 변환). 비우면 서울시청 |
     | `NX`, `NY` | `60`, `127` | (선택) 기상청 격자를 직접 지정하면 LAT/LON보다 우선 |
     | `LOCATION_NAME` | `서울` | 멘트에 읽어줄 지역 이름 |
     | `AIR_STATION` | `중구` | 에어코리아 측정소명. 비우면 미세먼지 생략 |
     | `TTS_VOICE` | `ko-KR-SunHiNeural` | (선택) 남성 목소리는 `ko-KR-InJoonNeural` |

4. Actions 탭 → `morning-weather` → **Run workflow** 로 수동 실행해서 폰에 도착하는지 확인.

## 로컬 실행

```bash
cd weather2tg
pip install -r requirements.txt
cp .env.example .env   # 값 채우기
python main.py --dry-run   # 전송 없이 멘트 출력 + out/ 에 음성 파일 생성
python main.py             # 실제 전송
```

로컬에 ffmpeg가 없으면 mp3를 오디오 파일로 보낸다(음성메시지 대신 음악 플레이어 형태).

## 참고 / 제약

- 실행 시각은 `.github/workflows/morning-weather.yml` 의 cron(UTC 기준). `20 21 * * 0-4` = KST 월~금 06:20.
- GitHub 예약 실행은 혼잡 시 수 분~십수 분 늦을 수 있다. 정시가 중요하면 cron을 조금 앞당긴다.
- 레포에 60일간 커밋이 없으면 GitHub가 예약 워크플로를 자동 비활성화한다. 그 경우 Actions 탭에서 다시 Enable.
- 공휴일도 평일이면 발송된다.
