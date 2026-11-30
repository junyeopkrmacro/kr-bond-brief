import os
import json
import glob
import requests
import feedparser
import openpyxl
from datetime import datetime, timedelta, timezone
from google import genai
from google.genai import types

KST = timezone(timedelta(hours=9))
now = datetime.now(KST)
today_str = now.strftime("%Y%m%d")
yesterday_str = (now - timedelta(days=1)).strftime("%Y%m%d")
seven_days_ago = (now - timedelta(days=7)).strftime("%Y%m%d")
weekdays_kr = ["월", "화", "수", "목", "금", "토", "일"]
w_day = weekdays_kr[now.weekday()]
cover_date = f"{now.strftime('%y.%m.%d')}({w_day})"
auction_date = f"{now.strftime('%Y년 %m월 %d일')} ({w_day})"


def format_rate(rate, diff_bp):
    r_str = f"{rate:.3f}%"
    if diff_bp > 0:
        return r_str, f"▲{diff_bp:.1f}bp", "up"
    elif diff_bp < 0:
        return r_str, f"▼{abs(diff_bp):.1f}bp", "down"
    return r_str, "-", "flat"


def format_chg_only(chg):
    if not isinstance(chg, (int, float)):
        return "-", "flat"
    if chg > 0:
        return f"▲{chg:.1f}", "up"
    elif chg < 0:
        return f"▼{abs(chg):.1f}", "down"
    return "-", "flat"


def get_kr_rates():
    codes = {
        "kr_2y": "010195000",
        "kr_3y": "010200000",
        "kr_5y": "010200001",
        "kr_10y": "010210000",
        "kr_30y": "010220000",
        "msb_1y": "010400000",
        "msb_2y": "010400001",
        "cd_91d": "010502000",
    }
    res_map = {k: ("-", "-", "flat") for k in codes}
    try:
        key = os.environ.get("ECOS_API_KEY", "")
        base = "https://ecos.bok.or.kr/api/StatisticSearch"
        url = (
            f"{base}/{key}/json/kr/1/100/817Y002/D/"
            f"{seven_days_ago}/{today_str}"
        )
        res = requests.get(url, timeout=15).json()
        rows = res.get("StatisticSearch", {}).get("row", [])
        for k, code in codes.items():
            items = [r for r in rows if r.get("ITEM_CODE1") == code]
            items.sort(key=lambda x: x.get("TIME", ""), reverse=True)
            if len(items) >= 2:
                c = float(items[0]["DATA_VALUE"])
                p = float(items[1]["DATA_VALUE"])
                res_map[k] = format_rate(c, round((c - p) * 100, 1))
            elif len(items) == 1:
                c = float(items[0]["DATA_VALUE"])
                res_map[k] = format_rate(c, 0.0)
    except Exception as e:
        print("ECOS Error:", e)
    return res_map


def get_us_rates():
    series = {
        "us_2y": "DGS2",
        "us_3y": "DGS3",
        "us_5y": "DGS5",
        "us_10y": "DGS10",
        "us_30y": "DGS30",
    }
    res_map = {k: ("-", "-", "flat") for k in series}
    try:
        key = os.environ.get("FRED_API_KEY", "")
        base = "https://api.stlouisfed.org/fred/series/observations"
        for k, sid in series.items():
            params = {
                "series_id": sid,
                "api_key": key,
                "file_type": "json",
                "sort_order": "desc",
                "limit": 5,
            }
            obs = requests.get(
                base, params=params, timeout=15
            ).json().get("observations", [])
            valid = [
                float(o["value"])
                for o in obs
                if o.get("value") not in (".", None, "")
            ]
            if len(valid) >= 2:
                diff = round((valid[0] - valid[1]) * 100, 1)
                res_map[k] = format_rate(valid[0], diff)
            elif len(valid) == 1:
                res_map[k] = format_rate(valid[0], 0.0)
    except Exception as e:
        print("FRED Error:", e)
    return res_map


def get_auction_info():
    try:
        key = os.environ.get("DATA_GO_API_KEY", "")
        url = (
            "https://apis.data.go.kr/1160100/service/"
            "GetBondIssuInfoService/getBondBasiInfo"
        )
        params = {
            "serviceKey": key,
            "numOfRows": 30,
            "pageNo": 1,
            "resultType": "json",
            "basDt": yesterday_str,
        }
        res = requests.get(url, params=params, timeout=15).json()
        body = res.get("response", {}).get("body", {})
        items = body.get("items", {}).get("item", [])
        if isinstance(items, dict):
            items = [items]
        if not items:
            return (
                "[금일 입찰예정]\n"
                "금일 예정된 주요 국고채·통안증권 입찰 내역이 없습니다."
            )
        lines = ["[금일 발행·입찰 내역]"]
        for it in items[:5]:
            nm = it.get("isinCdNm", "채권")
            amt = it.get("bondIssuAmt", "-")
            rt = it.get("bondSrfcInrt", "-")
            lines.append(f"*{nm}\n발행액 : {amt}원 / 표면금리 : {rt}%\n")
        return "\n".join(lines)
    except Exception as e:
        print("Auction Error:", e)
        return "[금일 입찰예정]\n금일 채권 입찰 내역을 확인 중입니다."


def get_news_headlines():
    try:
        q = "국고채+OR+연준+OR+금리+OR+FOMC+OR+한은+when:1d"
        url = (
            f"https://news.google.com/rss/search?"
            f"q={q}&hl=ko&gl=KR&ceid=KR:ko"
        )
        feed = feedparser.parse(url)
        entries = feed.entries[:15]
        if not entries:
            return "- 글로벌 채권시장 및 연준 통화정책 동향"
        return "\n".join([f"- {e.title}" for e in entries])
    except Exception as e:
        print("RSS Error:", e)
        return "- 글로벌 채권시장 및 연준 통화정책 동향"


def generate_ai_content(news_text):
    monday = now - timedelta(days=now.weekday())
    w_days = [
        f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})"
        for i in range(5)
    ]
    key = os.environ.get("GEMINI_API_KEY", "")
    client = genai.Client(api_key=key)

    prompt = (
        f"너는 KR투자증권 매크로본부의 수석 채권 애널리스트다.\n"
        f"오늘 날짜는 {now.strftime('%Y-%m-%d')}({w_day})이다.\n"
        f"아래 뉴스 헤드라인을 참고해 기관 펀드매니저용 시황을 "
        f"JSON 형식으로 작성하라.\n\n"
        f"[뉴스 헤드라인]\n{news_text}\n\n"
        f"[작성 조건]\n"
        f"- news_1_title ~ news_3_title: 핵심 테마 3개를 선정해 "
        f"'1. 제목' 형식으로 작성.\n"
