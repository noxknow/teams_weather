#!/usr/bin/env python3
"""매일 아침 날씨를 MS Teams 채널에 올리는 스크립트 (기상청 API허브 버전).

- 날씨: 기상청 API허브(apihub.kma.go.kr) 단기예보 조회서비스 (초단기실황 + 단기예보)
- 전송: Teams Workflows(Power Automate) 웹훅으로 Adaptive Card 전송
- 의존성: 표준 라이브러리만 사용 (Python 3.9+)
- 토요일·일요일(KST)에는 보내지 않는다.

환경 변수
  KMA_API_KEY        (필수) 기상청 API허브 인증키 (authKey)
  TEAMS_WEBHOOK_URL  (필수) Teams Workflows 웹훅 URL (--dry-run 시 불필요)
  WEATHER_LAT        (선택) 위도, 기본 37.545040 (성수)
  WEATHER_LON        (선택) 경도, 기본 127.055124 (성수)
  WEATHER_LOCATION   (선택) 카드에 표시할 지역명, 기본 "성수"

옵션
  --dry-run  Teams로 보내지 않고 카드 JSON만 출력한다. (요일 상관없이 동작)
  --force    주말이어도 전송한다. (테스트용)
"""

import json
import math
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

KST = ZoneInfo("Asia/Seoul")
WEEKDAYS = "월화수목금토일"

DEFAULT_LAT = "37.545040"
DEFAULT_LON = "127.055124"
DEFAULT_LOCATION = "성수"

# 기상청 API허브 운영 서버 (해외 IP 차단 없음)
KMA_BASE_URL = "https://apihub.kma.go.kr/api/typ02/openApi/VilageFcstInfoService_2.0"
HOURLY_HOURS = range(8, 21, 2)  # 08, 10, 12, 14, 16, 18, 20시

# 기상청 강수형태(PTY) -> (이모지, 설명)
PTY_MAP = {
    1: ("🌧️", "비"),
    2: ("🌨️", "비/눈"),
    3: ("❄️", "눈"),
    4: ("🌦️", "소나기"),
    5: ("🌦️", "빗방울"),
    6: ("🌨️", "빗방울/눈날림"),
    7: ("🌨️", "눈날림"),
}

# 기상청 하늘상태(SKY) -> (이모지, 설명)
SKY_MAP = {
    1: ("☀️", "맑음"),
    3: ("⛅", "구름 많음"),
    4: ("☁️", "흐림"),
}

SNOW_PTY_CODES = {2, 3, 6, 7}


def latlon_to_grid(lat: float, lon: float) -> tuple[int, int]:
    """위도·경도를 기상청 단기예보 격자 좌표(nx, ny)로 변환한다 (LCC 투영)."""
    RE = 6371.00877  # 지구 반경(km)
    GRID = 5.0       # 격자 간격(km)
    SLAT1 = 30.0     # 투영 위도1(degree)
    SLAT2 = 60.0     # 투영 위도2(degree)
    OLON = 126.0     # 기준점 경도(degree)
    OLAT = 38.0      # 기준점 위도(degree)
    XO = 43.0        # 기준점 X좌표(GRID)
    YO = 136.0       # 기준점 Y좌표(GRID)

    degrad = math.pi / 180.0
    re_grid = RE / GRID
    slat1 = SLAT1 * degrad
    slat2 = SLAT2 * degrad
    olon = OLON * degrad
    olat = OLAT * degrad

    sn = math.tan(math.pi * 0.25 + slat2 * 0.5) / math.tan(math.pi * 0.25 + slat1 * 0.5)
    sn = math.log(math.cos(slat1) / math.cos(slat2)) / math.log(sn)
    sf = math.tan(math.pi * 0.25 + slat1 * 0.5)
    sf = (sf ** sn) * math.cos(slat1) / sn
    ro = math.tan(math.pi * 0.25 + olat * 0.5)
    ro = re_grid * sf / (ro ** sn)

    ra = math.tan(math.pi * 0.25 + lat * degrad * 0.5)
    ra = re_grid * sf / (ra ** sn)
    theta = lon * degrad - olon
    if theta > math.pi:
        theta -= 2.0 * math.pi
    if theta < -math.pi:
        theta += 2.0 * math.pi
    theta *= sn

    nx = int(math.floor(ra * math.sin(theta) + XO + 0.5))
    ny = int(math.floor(ro - ra * math.cos(theta) + YO + 0.5))
    return nx, ny


def calc_apparent_temp(temp_c: float, humidity: float, wind_ms: float, month: int) -> float:
    """기상청 공식 체감온도 계산 (5~9월 하절기 / 10~4월 동절기)."""
    if 5 <= month <= 9:
        rh = max(0.0, min(100.0, humidity))
        tw = (
            temp_c * math.atan(0.151977 * math.sqrt(rh + 8.313659))
            + math.atan(temp_c + rh)
            - math.atan(rh - 1.67633)
            + 0.00391838 * (rh ** 1.5) * math.atan(0.023101 * rh)
            - 4.686035
        )
        return -0.2442 + 0.55399 * tw + 0.45535 * temp_c - 0.0022 * (tw ** 2) + 0.00278 * tw * temp_c + 3.0

    wind_kmh = wind_ms * 3.6
    if temp_c <= 10.0 and wind_kmh >= 4.8:
        v16 = wind_kmh ** 0.16
        return 13.12 + 0.6215 * temp_c - 11.37 * v16 + 0.3965 * v16 * temp_c
    return temp_c


def weather_icon_desc(sky: int, pty: int) -> tuple[str, str]:
    """SKY(하늘상태)와 PTY(강수형태)를 조합해 (이모지, 설명)을 반환한다."""
    if pty in PTY_MAP:
        return PTY_MAP[pty]
    return SKY_MAP.get(sky, ("🌡️", "정보 없음"))


def parse_pcp(raw: str) -> float:
    """기상청 1시간 강수량 문자열('강수없음', '1mm 미만', '3.0mm', '30.0~50.0mm' 등)을 float(mm)로 변환."""
    if not raw or "없음" in raw:
        return 0.0
    if "미만" in raw:
        return 0.5
    nums = re.findall(r"\d+(?:\.\d+)?", raw)
    if not nums:
        return 0.0
    if "~" in raw and len(nums) >= 2:
        return (float(nums[0]) + float(nums[1])) / 2.0
    return float(nums[0])


def _kma_get(endpoint: str, api_key: str, params: dict, retries: int = 3) -> list[dict]:
    """기상청 API허브 호출 (일시 지연 대비 재시도 포함)."""
    query_params = {"authKey": api_key.strip(), **params}
    url = f"{KMA_BASE_URL}/{endpoint}?{urllib.parse.urlencode(query_params)}"
    req = urllib.request.Request(url, headers={"User-Agent": "weather-to-teams/1.0"})

    last_err = None
    for attempt in range(1, retries + 1):
        try:
            with urllib.request.urlopen(req, timeout=15) as resp:
                data = json.load(resp)
            header = data.get("response", {}).get("header", {})
            code = header.get("resultCode")
            if code != "00":
                raise RuntimeError(f"기상청 API 오류({endpoint}): [{code}] {header.get('resultMsg')}")
            items = data.get("response", {}).get("body", {}).get("items", {}).get("item", [])
            return items if isinstance(items, list) else [items]
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as e:
            last_err = e
            if attempt < retries:
                time.sleep(attempt * 2)
    raise RuntimeError(f"기상청 API 호출 실패({endpoint}): {last_err}")


def fetch_weather(lat: float, lon: float, now: datetime, api_key: str) -> dict:
    """초단기실황(현재) + 단기예보(오늘 일간·시간대별)를 조합해 반환한다."""
    nx, ny = latlon_to_grid(lat, lon)
    today_str = now.strftime("%Y%m%d")

    # 1) 초단기실황: 매시 정각 발표, 10분 이후 안정 제공 -> 15분 전이면 1시간 전 사용
    ncst_dt = now - timedelta(hours=1) if now.minute < 15 else now
    ncst_items = _kma_get(
        "getUltraSrtNcst",
        api_key,
        {
            "pageNo": 1,
            "numOfRows": 20,
            "dataType": "JSON",
            "base_date": ncst_dt.strftime("%Y%m%d"),
            "base_time": ncst_dt.strftime("%H00"),
            "nx": nx,
            "ny": ny,
        },
    )
    ncst = {item["category"]: item["obsrValue"] for item in ncst_items}

    # 2) 단기예보: 당일 0200 발표분(02:15 전에는 전일 2300) 사용 -> TMN/TMX 및 08~20시 전체 포함
    if now.hour > 2 or (now.hour == 2 and now.minute >= 15):
        fcst_base_date = today_str
        fcst_base_time = "0200"
    else:
        fcst_base_date = (now - timedelta(days=1)).strftime("%Y%m%d")
        fcst_base_time = "2300"

    fcst_items = _kma_get(
        "getVilageFcst",
        api_key,
        {
            "pageNo": 1,
            "numOfRows": 500,
            "dataType": "JSON",
            "base_date": fcst_base_date,
            "base_time": fcst_base_time,
            "nx": nx,
            "ny": ny,
        },
    )

    hourly: dict[int, dict[str, str]] = {}
    t_min_val = None
    t_max_val = None
    for item in fcst_items:
        if item.get("fcstDate") != today_str:
            continue
        cat = item["category"]
        val = item["fcstValue"]
        if cat == "TMN":
            t_min_val = float(val)
        elif cat == "TMX":
            t_max_val = float(val)
        hour = int(item["fcstTime"][:2])
        hourly.setdefault(hour, {})[cat] = val

    temps = [float(v["TMP"]) for v in hourly.values() if "TMP" in v]
    cur_temp = float(ncst["T1H"])
    cur_hum = float(ncst["REH"])
    cur_wind = float(ncst["WSD"])
    cur_pty = int(float(ncst.get("PTY", 0)))

    cur_slot = hourly.get(now.hour) or (hourly[min(hourly, key=lambda h: abs(h - now.hour))] if hourly else {})
    cur_sky = int(cur_slot.get("SKY", 1))

    t_min = t_min_val if t_min_val is not None else min(temps or [cur_temp])
    t_max = t_max_val if t_max_val is not None else max(temps or [cur_temp])

    day_hours = [h for h in sorted(hourly) if 8 <= h <= 20] or sorted(hourly)
    day_ptys = [int(hourly[h].get("PTY", 0)) for h in day_hours]
    day_skys = [int(hourly[h].get("SKY", 1)) for h in day_hours]

    snow_ptys = [p for p in day_ptys if p in SNOW_PTY_CODES]
    rain_ptys = [p for p in day_ptys if p > 0 and p not in SNOW_PTY_CODES]
    if snow_ptys:
        daily_pty = snow_ptys[0]
    elif rain_ptys:
        daily_pty = rain_ptys[0]
    else:
        daily_pty = 0
    daily_sky = max(day_skys) if day_skys else cur_sky

    rain_prob_max = max((int(hourly[h].get("POP", 0)) for h in day_hours), default=0)
    max_prob_hour = (
        max(day_hours, key=lambda h: int(hourly[h].get("POP", 0)))
        if day_hours and rain_prob_max > 0
        else None
    )
    rain_hours = [h for h in day_hours if int(hourly[h].get("POP", 0)) >= 50]
    wet_hours = [h for h in day_hours if int(hourly[h].get("PTY", 0)) > 0]
    rain_sum = sum(parse_pcp(hourly[h].get("PCP", "")) for h in day_hours)
    brief_rain = bool(rain_ptys) and len(wet_hours) <= 2 and rain_sum < 2.0

    return {
        "grid": (nx, ny),
        "current": {
            "temp": cur_temp,
            "apparent": calc_apparent_temp(cur_temp, cur_hum, cur_wind, now.month),
            "humidity": int(round(cur_hum)),
            "wind_ms": cur_wind,
            "sky": cur_sky,
            "pty": cur_pty,
        },
        "daily": {
            "sky": daily_sky,
            "pty": daily_pty,
            "snowy": daily_pty in SNOW_PTY_CODES,
            "brief_rain": brief_rain,
            "t_min": t_min,
            "t_max": t_max,
            "rain_prob_max": rain_prob_max,
            "max_prob_hour": max_prob_hour,
            "rain_hours": rain_hours,
            "rain_sum": rain_sum,
        },
        "hourly": hourly,
    }


def _wrap(emoji: str, text: str) -> str:
    return f"{emoji} {text} {emoji}"

def _format_rain_hours(hours: list[int]) -> str:
    """강수 예상 시간 목록을 읽기 쉽게 묶는다 (예: [8] -> '8시쯤', [8, 9, 10] -> '8~10시쯤')."""
    if not hours:
        return ""
    if len(hours) >= 6:
        return "하루 중 여러 시간대에"

    ranges: list[tuple[int, int]] = []
    start = prev = hours[0]
    for h in hours[1:]:
        if h == prev + 1:
            prev = h
        else:
            ranges.append((start, prev))
            start = prev = h
    ranges.append((start, prev))

    parts = [f"{s}시" if s == e else f"{s}~{e}시" for s, e in ranges]
    return "·".join(parts) + "쯤"

def advice(
    snowy: bool,
    rain_prob: int,
    rain_sum: float,
    rain_hours: list[int],
    t_min: float,
    t_max: float,
) -> list[str]:
    """오늘 챙길 것. 강수확률·강수량·시간대를 함께 고려한다."""
    tips = []
    when = _format_rain_hours(rain_hours)
    prefix = f"{when} " if when else ""

    if snowy:
        tips.append(_wrap("❄️", f"{prefix}눈 예보가 있어요. 출근길 미끄럼 조심하세요"))
    elif rain_prob >= 60 and (rain_sum >= 2.0 or len(rain_hours) >= 3):
        tips.append(_wrap("☂️", f"{prefix}비 예보가 있어요. 우산 챙기세요"))
    elif rain_prob >= 50 and rain_sum < 2.0:
        tips.append(_wrap("🌂", f"{prefix}약한 비가 잠깐 지나갈 수 있어요 (접이식 우산 정도면 충분해요)"))
    elif rain_prob >= 50:
        tips.append(_wrap("🌂", f"{prefix}비 올 수 있으니 작은 우산 하나 챙기면 좋아요"))

    if t_min <= 0:
        tips.append(_wrap("🧣", "아침 기온이 영하예요. 따뜻하게 입으세요"))
    elif t_max >= 30:
        tips.append(_wrap("🥤", "낮에 많이 더워요. 물 자주 드세요"))
    if t_max - t_min >= 10:
        tips.append(_wrap("🧥", "일교차가 커서 겉옷이 필요해요"))
    return tips or [_wrap("😊", "특별히 챙길 건 없어요")]


def hourly_block(hourly: dict[int, dict[str, str]]) -> dict:
    """08~20시 2시간 간격 강수확률·강수량을 가로 표로 만든다."""
    columns = []
    for h in HOURLY_HOURS:
        slot = hourly.get(h)
        if not slot:
            continue
        sky = int(slot.get("SKY", 1))
        pty = int(slot.get("PTY", 0))
        emoji, _ = weather_icon_desc(sky, pty)
        prob = int(slot.get("POP", 0))
        mm = parse_pcp(slot.get("PCP", ""))
        columns.append(
            {
                "type": "Column",
                "width": "stretch",
                "items": [
                    {"type": "TextBlock", "text": f"{h}시", "horizontalAlignment": "Center",
                     "size": "Small", "isSubtle": True},
                    {"type": "TextBlock", "text": emoji, "horizontalAlignment": "Center",
                     "spacing": "None"},
                    {"type": "TextBlock", "text": f"{prob}%", "horizontalAlignment": "Center",
                     "size": "Small", "spacing": "None",
                     "weight": "Bolder" if prob >= 50 else "Default",
                     "color": "Accent" if prob >= 50 else "Default"},
                    {"type": "TextBlock", "text": f"{mm:.1f}mm" if mm > 0 else "-",
                     "horizontalAlignment": "Center", "size": "Small", "spacing": "None",
                     "isSubtle": mm == 0},
                ],
            }
        )
    return {
        "type": "Container",
        "separator": True,
        "spacing": "Medium",
        "items": [
            {"type": "TextBlock", "text": "🕗 시간대별 강수 (확률 · 강수량)",
             "weight": "Bolder", "size": "Small"},
            {"type": "ColumnSet", "spacing": "Small", "columns": columns},
        ],
    }


def build_card(weather: dict, location: str, now: datetime) -> dict:
    cur, day = weather["current"], weather["daily"]
    cur_emoji, cur_desc = weather_icon_desc(cur["sky"], cur["pty"])
    if day["brief_rain"]:
        day_emoji, day_desc = "🌦️", "한때 약한 비"
    else:
        day_emoji, day_desc = weather_icon_desc(day["sky"], day["pty"])
    date_str = f"{now.month}월 {now.day}일 ({WEEKDAYS[now.weekday()]})"

    rain_prob = day["rain_prob_max"]
    rain_sum = day["rain_sum"]
    if rain_prob == 0:
        rain_text = "0%"
    else:
        details = []
        if day["max_prob_hour"] is not None:
            details.append(f"{day['max_prob_hour']}시")
        if rain_sum > 0:
            details.append(f"예상 {rain_sum:.1f}mm")
        rain_text = f"최대 {rain_prob}%" + (f" ({' · '.join(details)})" if details else "")

    tip_blocks = [
        {"type": "TextBlock", "text": tip, "wrap": True, "spacing": "Small", "weight": "Bolder"}
        for tip in advice(
            day["snowy"],
            rain_prob,
            rain_sum,
            day["rain_hours"],
            day["t_min"],
            day["t_max"],
        )
    ]
    tip_blocks[0]["separator"] = True
    tip_blocks[0]["spacing"] = "Medium"

    card = {
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "type": "AdaptiveCard",
        "version": "1.4",
        "msteams": {"width": "Full"},
        "body": [
            {
                "type": "TextBlock",
                "text": f"{day_emoji} {date_str} {location} 날씨",
                "weight": "Bolder",
                "size": "Large",
                "wrap": True,
            },
            {
                "type": "TextBlock",
                "text": f"지금 {cur['temp']:.0f}°C · {cur_emoji} {cur_desc} "
                f"(체감 {cur['apparent']:.0f}°C)",
                "size": "Medium",
                "spacing": "Small",
                "wrap": True,
            },
            {
                "type": "FactSet",
                "facts": [
                    {"title": "🗓️ 오늘 날씨", "value": f"{day_emoji} {day_desc}"},
                    {"title": "🌡️ 최저 / 최고", "value": f"{day['t_min']:.0f}°C / {day['t_max']:.0f}°C"},
                    {"title": "☔ 강수확률", "value": rain_text},
                    {"title": "💧 습도", "value": f"{cur['humidity']}%"},
                    {"title": "🍃 바람", "value": f"{cur['wind_ms']:.1f} m/s"},
                ],
            },
            hourly_block(weather["hourly"]),
            *tip_blocks,
        ],
    }
    return {
        "type": "message",
        "attachments": [
            {
                "contentType": "application/vnd.microsoft.card.adaptive",
                "contentUrl": None,
                "content": card,
            }
        ],
    }


def send_to_teams(webhook_url: str, payload: dict) -> None:
    req = urllib.request.Request(
        webhook_url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=15) as resp:
        if resp.status not in (200, 202):
            raise RuntimeError(f"Teams 전송 실패: HTTP {resp.status}")


def main() -> int:
    dry_run = "--dry-run" in sys.argv
    force = "--force" in sys.argv
    now = datetime.now(KST)

    # 토(5)·일(6)은 건너뜀
    if now.weekday() >= 5 and not (dry_run or force):
        print(f"{WEEKDAYS[now.weekday()]}요일이라 전송하지 않습니다.")
        return 0

    api_key = os.environ.get("KMA_API_KEY")
    if not api_key:
        print("KMA_API_KEY 환경 변수가 없습니다.", file=sys.stderr)
        return 1

    lat = float(os.environ.get("WEATHER_LAT", DEFAULT_LAT))
    lon = float(os.environ.get("WEATHER_LON", DEFAULT_LON))
    location = os.environ.get("WEATHER_LOCATION", DEFAULT_LOCATION)

    payload = build_card(fetch_weather(lat, lon, now, api_key), location, now)

    if dry_run:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0

    webhook_url = os.environ.get("TEAMS_WEBHOOK_URL")
    if not webhook_url:
        print("TEAMS_WEBHOOK_URL 환경 변수가 없습니다.", file=sys.stderr)
        return 1
    send_to_teams(webhook_url, payload)
    print("전송 완료")
    return 0


if __name__ == "__main__":
    sys.exit(main())
