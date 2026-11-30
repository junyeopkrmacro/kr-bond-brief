import os
import json
import requests
import feedparser
from datetime import datetime, timedelta, timezone
import google.generativeai as genai

KST = timezone(timedelta(hours=9))
now = datetime.now(KST)
today_str = now.strftime("%Y%m%d")
yesterday_str = (now - timedelta(days=1)).strftime("%Y%m%d")
five_days_ago = (now - timedelta(days=7)).strftime("%Y%m%d")
weekdays_kr = ["월", "화", "수", "목", "금", "토", "일"]
cover_date = f"{now.strftime('%y.%m.%d')}({weekdays_kr[now.weekday()]})"
auction_date = f"{now.strftime('%Y년 %m월 %d일')} ({weekdays_kr[now.weekday()]})"

def format_rate(rate, diff_bp):
    rate_str = f"{rate:.3f}%"
    if diff_bp > 0:
        return rate_str, f"▲{diff_bp:.1f}bp", "up"
    elif diff_bp < 0:
        return rate_str, f"▼{abs(diff_bp):.1f}bp", "down"
    else:
        return rate_str, "-", "flat"

def get_kr_rates():
    api_key = os.environ["ECOS_API_KEY"]
    url = f"https://ecos.bok.or.kr/api/StatisticSearch/{api_key}/json/kr/1/100/817Y002/D/{five_days_ago}/{today_str}"
    res = requests.get(url).json()
    rows = res.get("StatisticSearch", {}).get("row", [])
    
    codes = {
        "kr_2y": "010195000", "kr_3y": "010200000", "kr_5y": "010200001",
        "kr_10y": "010210000", "kr_30y": "010220000",
        "msb_1y": "010400000", "msb_2y": "010400001", "cd_91d": "010502000"
    }
    result = {}
    for key, code in codes.items():
        items = [r for r in rows if r["ITEM_CODE1"] == code]
        items.sort(key=lambda x: x["TIME"], reverse=True)
        if len(items) >= 2:
            curr = float(items[0]["DATA_VALUE"])
            prev = float(items[1]["DATA_VALUE"])
            diff_bp = round((curr - prev) * 100, 1)
            result[key] = format_rate(curr, diff_bp)
        elif len(items) == 1:
            result[key] = format_rate(float(items[0]["DATA_VALUE"]), 0.0)
        else:
            result[key] = ("-", "-", "flat")
    return result

def get_us_rates():
    api_key = os.environ["FRED_API_KEY"]
    series = {"us_2y": "DGS2", "us_3y": "DGS3", "us_5y": "DGS5", "us_10y": "DGS10", "us_30y": "DGS30"}
    result = {}
    for key, sid in series.items():
        url = f"https://api.stlouisfed.org/fred/series/observations?series_id={sid}&api_key={api_key}&file_type=json&sort_order=desc&limit=5"
        obs = requests.get(url).json().get("observations", [])
        valid = [float(o["value"]) for o in obs if o["value"] != "."]
        if len(valid) >= 2:
            diff_bp = round((valid[0] - valid[1]) * 100, 1)
            result[key] = format_rate(valid[0], diff_bp)
        elif len(valid) == 1:
            result[key] = format_rate(valid[0], 0.0)
        else:
            result[key] = ("-", "-", "flat")
    return result

def get_auction_info():
    api_key = os.environ["DATA_GO_API_KEY"]
    url = "https://apis.data.go.kr/1160100/service/GetBondIssuInfoService/getBondBasiInfo"
    params = {"serviceKey": api_key, "numOfRows": 30, "pageNo": 1, "resultType": "json", "basDt": yesterday_str}
    try:
        res = requests.get(url, params=params, timeout=10).json()
        items = res.get("response", {}).get("body", {}).get("items", {}).get("item", [])
        if not items:
            return "[금일 입찰예정]\n금일 예정된 주요 국고채·통안증권 입찰 공시 내역이 없습니다."
        lines = ["[금일 발행·입찰 내역]"]
        for it in items[:5]:
            name = it.get("isinCdNm", "채권")
            amt = it.get("bondIssuAmt", "-")
            rate = it.get("bondSrfcInrt", "-")
            lines.append(f"*{name}\n발행액 : {amt}원 / 표면금리 : {rate}%\n")
        return "\n".join(lines)
    except Exception:
        return "[금일 입찰예정]\n입찰 데이터 조회 중 일시적 지연이 발생했습니다."

def get_news_headlines():
    rss_url = "https://news.google.com/rss/search?q=국고채+OR+연준+OR+금리+OR+FOMC+OR+한은+when:1d&hl=ko&gl=KR&ceid=KR:ko"
    feed = feedparser.parse(rss_url)
    entries = feed.entries[:15]
    return "\n".join([f"- {e.title}" for e in entries])

def generate_ai_content(news_text):
    genai.configure(api_key=os.environ["GEMINI_API_KEY"])
    model = genai.GenerativeModel("gemini-2.5-flash", generation_config={"response_mime_type": "application/json"})
    
    monday = now - timedelta(days=now.weekday())
    week_days = [f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})" for i in range(5)]

    prompt = f"""
너는 KR투자증권 매크로본부의 수석 채권 애널리스트다.
오늘 날짜는 {now.strftime('%Y-%m-%d')}({weekdays_kr[now.weekday()]})이다.
아래 밤사이 뉴스 헤드라인을 참고하여 기관 펀드매니저용 데일리 시황 리포트 텍스트를 JSON 형식으로 작성하라.

[뉴스 헤드라인]
{news_text}

[작성 조건]
- news_1_title ~ news_3_title: 채권·금리 시장에 가장 파급력이 큰 핵심 테마 3개를 선정하여 "1. 제목" 형식으로 작성.
- news_1_body ~ news_3_body: 각 테마별 핵심 배경, 수치(금리/지수 등), 서울 채권시장에 미치는 영향을 애널리스트 톤으로 4~5줄(공백 포함 280~320자) 작성.
- today_summary: 위 3가지 재료를 종합해 오늘 서울 채권시장의 예상 흐름(강세/약세/커브 방향성)을 2~3줄(공백 포함 140자 내외)로 요약.
- cal_event_1 ~ cal_event_5: 금주 월({week_days[0]})~금({week_days[4]})에 발표되는 한국·미국·중국·일본 주요 경제지표 일정을 줄바꿈(\\n)으로 구분해 작성.

[필수 출력 JSON 키]
{{
  "news_1_title": "", "news_1_body": "",
  "news_2_title": "", "news_2_body": "",
  "news_3_title": "", "news_3_body": "",
  "today_summary": "",
  "cal_event_1": "", "cal_event_2": "", "cal_event_3": "", "cal_event_4": "", "cal_event_5": ""
}}
"""
    response = model.generate_content(prompt)
    data = json.loads(response.text)
    for i in range(5):
        data[f"cal_day_{i+1}"] = week_days[i]
    return data

def build_html():
    kr = get_kr_rates()
    us = get_us_rates()
    auction_body = get_auction_info()
    news_text = get_news_headlines()
    ai_data = generate_ai_content(news_text)

    with open("template.html", "r", encoding="utf-8") as f:
        html = f.read()

    replacements = {
        "{{cover_date}}": cover_date,
        "{{auction_date}}": auction_date,
        "{{auction_body}}": auction_body,
    }
    for k, (r, c, cls) in {**kr, **us}.items():
        replacements[f"{{{{{k}_rate}}}}"] = r
        replacements[f"{{{{{k}_chg}}}}"] = c
        replacements[f"{{{{{k}_cls}}}}"] = cls

    for k, v in ai_data.items():
        replacements[f"{{{{{k}}}}}"] = str(v)

    for placeholder, value in replacements.items():
        html = html.replace(placeholder, value)

    filename = f"{today_str}.html"
    with open(filename, "w", encoding="utf-8") as f:
        f.write(html)

    # 최신 시황을 항상 메인 주소(index.html)에서도 바로 열 수 있도록 동시 저장
    with open("index.html", "w", encoding="utf-8") as f:
        f.write(html)

if __name__ == "__main__":
    build_html()
