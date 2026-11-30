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
cover_date = now.strftime("%y.%m.%d") + "(" + w_day + ")"
auction_date = now.strftime("%Y년 %m월 %d일") + " (" + w_day + ")"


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
    print("1. Fetching ECOS KR rates...", flush=True)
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
        p1 = f"{base}/{key}/json/kr/1/100/817Y002/D"
        url = f"{p1}/{seven_days_ago}/{today_str}"
        res = requests.get(url, timeout=6).json()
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
        print("ECOS Error:", e, flush=True)
    return res_map


def get_us_rates():
    print("2. Fetching FRED US rates...", flush=True)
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
            r = requests.get(base, params=params, timeout=6).json()
            obs = r.get("observations", [])
            valid = []
            for o in obs:
                val = o.get("value")
                if val not in (".", None, ""):
                    valid.append(float(val))
            if len(valid) >= 2:
                diff = round((valid[0] - valid[1]) * 100, 1)
                res_map[k] = format_rate(valid[0], diff)
            elif len(valid) == 1:
                res_map[k] = format_rate(valid[0], 0.0)
    except Exception as e:
        print("FRED Error:", e, flush=True)
    return res_map


def get_auction_info():
    print("3. Fetching Data.go.kr auction info...", flush=True)
    key = os.environ.get("DATA_GO_API_KEY1", "")
    if not key:
        return "[금일 입찰예정]\n입찰 공시 내역을 확인 중입니다."
    try:
        u1 = "
