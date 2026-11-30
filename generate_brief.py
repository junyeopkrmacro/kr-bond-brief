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

def format_chg_only(chg):
    if not isinstance(chg, (int, float)):
        return "-", "flat"
    if chg > 0:
        return "▲" + f"{chg:.1f}", "up"
    elif chg < 0:
        return "▼" + f"{abs(chg):.1f}", "down"
    else:
        return "-", "flat"

def get_kr_rates():
    codes = {
        "kr_2y": "010195000", "kr_3y": "010200000", "kr_5y": "010200001",
        "kr_10y": "010210000", "kr_30y": "010220000",
        "msb_1y": "010400000", "msb_2y": "010400001", "cd_91d": "010502000"
    }
    result = {k: ("-", "-", "flat") for k in codes}
    try:
        api_key = os.environ["ECOS_API_KEY"]
        url = f"https://ecos.bok.or.kr/api/StatisticSearch/{api_key}/json/kr/1/100/817Y002/D/{seven_days_ago}/{today_str}"
        res = requests.get(url, timeout=15).json()
        rows = res.get("StatisticSearch", {}).get("row", [])
        for key, code in codes.items():
            items = [r for r in rows if r.get("ITEM_CODE1") == code]
            items.sort(key=lambda x: x.get("TIME", ""), reverse=True)
            if len(items) >= 2:
                curr = float(items[0]["DATA_VALUE"])
                prev = float(items[1]["DATA_VALUE"])
                diff_bp = round((curr - prev) * 100, 1)
                result[key] = format_rate(curr, diff_bp)
            elif len(items) == 1:
                result[key] = format_rate(float(items[0]["DATA_VALUE"]), 0.0)
    except Exception as e:
        print("ECOS Error:", e)
    return result

def get_us_rates():
    series = {"us_2y": "DGS2", "us_3y": "DGS3", "us_5y": "DGS5", "us_10y": "DGS10", "us_30y": "DGS30"}
    result = {k: ("-", "-", "flat") for k in series}
    try:
        api_key = os.environ["FRED_API_
