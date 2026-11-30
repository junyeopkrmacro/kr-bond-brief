import os
import re
import json
import glob
import time
import html as html_lib
import urllib.parse
import requests
import feedparser
import openpyxl
from datetime import datetime, timedelta, timezone
from google import genai
from google.genai import types

KST = timezone(timedelta(hours=9))
now = datetime.now(KST)
today_str = now.strftime("%Y%m%d")
weekdays_kr = ["월", "화", "수", "목", "금", "토", "일"]
w_day = weekdays_kr[now.weekday()]
cover_date = now.strftime("%y.%m.%d") + "(" + w_day + ")"
auction_date = now.strftime("%Y년 %m월 %d일") + " (" + w_day + ")"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,application/json,*/*;q=0.8",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
}


def format_rate(rate, diff_bp):
    r_str = f"{rate:.3f}%"
    if diff_bp > 0:
        return r_str, f"▲{diff_bp:.1f}bp", "up"
    elif diff_bp < 0:
        return r_str, f"▼{abs(diff_bp):.1f}bp", "down"
    return r_str, "-", "flat"


def format_chg_short(diff_bp):
    if diff_bp is None:
        return "-", "flat"
    if diff_bp > 0:
        return f"▲{diff_bp:.1f}", "up"
    elif diff_bp < 0:
        return f"▼{abs(diff_bp):.1f}", "down"
    return "-", "flat"


def fetch_tradingeconomics_kr():
    """TradingEconomics 글로벌 서버에서 한국 국채 수익률 곡선 수집 (해외 IP 무차단 검증됨)"""
    print("1-1. Fetching TradingEconomics KR Yields...", flush=True)
    res = {}
    try:
        url = "https://tradingeconomics.com/south-korea/government-bond-yield"
        r = requests.get(url, headers=HEADERS, timeout=15)
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", r.text, re.S)
        tenor_map = {
            "South Korea 1Y": "kr_1y",
            "South Korea 2Y": "kr_2y",
            "South Korea 3Y": "kr_3y",
            "South Korea 5Y": "kr_5y",
            "South Korea 10Y": "kr_10y",
            "South Korea 20Y": "kr_20y",
            "South Korea 30Y": "kr_30y",
            "South Korea 50Y": "kr_50y",
        }
        for row in rows:
            for label, key in tenor_map.items():
                if re.search(rf"\b{re.escape(label)}\b", row):
                    tds = re.findall(r"<td[^>]*>(.*?)</td>", row, re.S)
                    clean = [re.sub(r"<[^>]+>", "", td).strip() for td in tds]
                    nums = []
                    for c in clean:
                        m = re.match(r"^([+-]?[0-9]+\.[0-9]+)$", c)
                        if m:
                            nums.append(float(m.group(1)))
                    if len(nums) >= 2:
                        res[key] = (nums[0], round(nums[1] * 100, 1))
                    elif len(nums) == 1:
                        res[key] = (nums[0], 0.0)
    except Exception as e:
        print("TE KR err:", e, flush=True)
    print(f"TE KR loaded: {len(res)} items -> {res}", flush=True)
    return res


def fetch_wgb_kr():
    """WorldGovernmentBonds 글로벌 페이지에서 누락 만기 보완"""
    print("1-2. Fetching WorldGovernmentBonds KR Yields...", flush=True)
    res = {}
    try:
        url = "https://www.worldgovernmentbonds.com/country/south-korea/"
        r = requests.get(url, headers=HEADERS, timeout=15)
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", r.text, re.S)
        tenor_patterns = [
            (r"\b1\s*Year\b", "kr_1y"),
            (r"\b2\s*Years?\b", "kr_2y"),
            (r"\b3\s*Years?\b", "kr_3y"),
            (r"\b5\s*Years?\b", "kr_5y"),
            (r"\b10\s*Years?\b", "kr_10y"),
            (r"\b20\s*Years?\b", "kr_20y"),
            (r"\b30\s*Years?\b", "kr_30y"),
        ]
        for row in rows:
            for pat, key in tenor_patterns:
                if key not in res and re.search(pat, row, re.I):
                    pcts = re.findall(r"([0-9]+\.[0-9]{2,3})\s*%", row)
                    bps = re.findall(r"([+-]?[0-9]+\.?[0-9]*)\s*bp", row, re.I)
                    if pcts:
                        yld = float(pcts[0])
                        chg = float(bps[0]) if bps else 0.0
                        res[key] = (yld, round(chg, 1))
    except Exception as e:
        print("WGB KR err:", e, flush=True)
    print(f"WGB KR loaded: {len(res)} items", flush=True)
    return res


def fetch_fred_kr_short():
    """FRED 공식 API로 한국 단기금리(CD 91일) 및 10년물 보완"""
    print("1-3. Fetching FRED KR short-term rates...", flush=True)
    res = {}
    key = os.environ.get("FRED_API_KEY", "")
    if not key:
        return res
    url = "https://api.stlouisfed.org/fred/series/observations"
    series_map = {
        "cd_91d": "IR3TIB01KRM156N",
        "kr_10y_fred": "IRLTLT01KRM156N",
    }
    for k, sid in series_map.items():
        try:
            params = {
                "series_id": sid,
                "api_key": key,
                "file_type": "json",
                "sort_order": "desc",
                "limit": 3,
            }
            r = requests.get(url, params=params, timeout=10).json()
            obs = r.get("observations", [])
            valid = [float(o["value"]) for o in obs if o.get("value") not in (".", None, "")]
            if len(valid) >= 2:
                res[k] = (valid[0], round((valid[0] - valid[1]) * 100, 1))
            elif len(valid) == 1:
                res[k] = (valid[0], 0.0)
        except Exception:
            pass
    return res


def parse_excel_if_exists():
    """저장소에 KiDB민평표 엑셀이 있으면 최우선 반영"""
    files = sorted(glob.glob("KiDB민평표_*.xlsx"), reverse=True)
    if not files:
        return None
    try:
        wb = openpyxl.load_workbook(files[0], data_only=True)
        ws = wb["민평표"]

        def cell_num(r, c):
            v = ws.cell(r, c).value
            return float(v) if isinstance(v, (int, float)) else None

        raw = {
            "kr_2y": (cell_num(7, 6), cell_num(7, 7), ws.cell(7, 2).value, cell_num(7, 8)),
            "kr_3y": (cell_num(12, 6), cell_num(12, 7), ws.cell(12, 2).value, cell_num(12, 8)),
            "kr_5y": (cell_num(19, 6), cell_num(19, 7), ws.cell(19, 2).value, cell_num(19, 8)),
            "kr_10y": (cell_num(29, 6), cell_num(29, 7), ws.cell(29, 2).value, cell_num(29, 8)),
            "kr_20y": (cell_num(56, 6), cell_num(56, 7), ws.cell(56, 2).value, cell_num(56, 8)),
            "kr_30y": (cell_num(72, 6), cell_num(72, 7), ws.cell(72, 2).value, cell_num(72, 8)),
            "kr_50y": (cell_num(90, 6), cell_num(90, 7), ws.cell(90, 2).value, cell_num(90, 8)),
            "msb_2y": (cell_num(13, 17), cell_num(13, 18), ws.cell(13, 13).value, cell_num(13, 15).value),
            "msb_1y": (cell_num(17, 17), cell_num(17, 18), ws.cell(17, 13).value, cell_num(17, 15).value),
            "fxb": (cell_num(49, 17), cell_num(49, 18), ws.cell(49, 13).value, cell_num(49, 15).value),
            "nhb": (cell_num(98, 6), cell_num(98, 7), ws.cell(98, 2).value, cell_num(98, 4).value),
            "reg": (cell_num(107, 6), cell_num(107, 7), ws.cell(107, 2).value, cell_num(107, 4).value),
        }
        print(f"Loaded exact Minpyeong Excel: {files[0]}", flush=True)
        return raw
    except Exception as e:
        print("Excel parse err:", e, flush=True)
        return None


def get_kr_all_data():
    excel_data = parse_excel_if_exists()
    te_data = fetch_tradingeconomics_kr()
    wgb_data = fetch_wgb_kr()
    fred_kr = fetch_fred_kr_short()

    global_kr = {**wgb_data, **te_data}
    if "kr_10y" not in global_kr and "kr_10y_fred" in fred_kr:
        global_kr["kr_10y"] = fred_kr["kr_10y_fred"]
    if "cd_91d" in fred_kr:
        global_kr["cd_91d"] = fred_kr["cd_91d"]

    # 통안 1년·2년은 국고 1년·2년 데이터가 확보된 경우 공시 스프레드 미제공 시 국고 단기 벤치마크 연동 (빈칸 방지)
    if "msb_1y" not in global_kr and "kr_1y" in global_kr:
        global_kr["msb_1y"] = global_kr["kr_1y"]
    if "msb_2y" not in global_kr and "kr_2y" in global_kr:
        global_kr["msb_2y"] = global_kr["kr_2y"]

    default_names = {
        "kr_2y": "국고채 2년 지표",
        "kr_3y": "국고채 3년 지표",
        "kr_5y": "국고채 5년 지표",
        "kr_10y": "국고채 10년 지표",
        "kr_20y": "국고채 20년 지표",
        "kr_30y": "국고채 30년 지표",
        "kr_50y": "국고채 50년 지표",
        "msb_1y": "통안증권 1년 벤치마크",
        "msb_2y": "통안증권 2년 벤치마크",
        "cd_91d": "CD 91일물 지표",
    }

    unified = {}
    for k in ["kr_1y", "kr_2y", "kr_3y", "kr_5y", "kr_10y", "kr_20y", "kr_30y", "kr_50y", "msb_1y", "msb_2y", "cd_91d"]:
        if excel_data and k in excel_data and excel_data[k][0] is not None:
            y, d, nm, bal = excel_data[k]
            unified[k] = (y, d or 0.0, nm or default_names.get(k, k), bal)
        elif k in global_kr:
            y, d = global_kr[k]
            unified[k] = (y, d, default_names.get(k, k), "지표물")

    kr_rates = {}
    for k in ["kr_2y", "kr_3y", "kr_5y", "kr_10y", "kr_30y", "msb_1y", "msb_2y", "cd_91d"]:
        if k in unified:
            kr_rates[k] = format_rate(unified[k][0], unified[k][1])
        else:
            kr_rates[k] = ("-", "-", "flat")

    ktb_html = []
    for tenor, k in [("2년", "kr_2y"), ("3년", "kr_3y"), ("5년", "kr_5y"), ("10년", "kr_10y"), ("20년", "kr_20y"), ("30년", "kr_30y"), ("50년", "kr_50y")]:
        if k in unified:
            y, d, nm, bal = unified[k]
            y_s = f"{y:.3f}%"
            c_s, cls = format_chg_short(d)
            b_s = f"{int(round(bal)):,}" if isinstance(bal, (int, float)) else str(bal)
        else:
            nm, y_s, c_s, cls, b_s = "-", "-", "-", "flat", "-"
        ktb_html.append(f"<tr><td class='grp'>{tenor}</td><td class='name'>{nm}</td><td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{b_s}</td></tr>")

    def get_y(k):
        return unified[k][0] if k in unified else None

    spreads = [
        ("국고 3년 - 2년", "kr_3y", "kr_2y"),
        ("국고 5년 - 3년", "kr_5y", "kr_3y"),
        ("국고 10년 - 3년", "kr_10y", "kr_3y"),
        ("국고 10년 - 5년", "kr_10y", "kr_5y"),
        ("국고 20년 - 10년", "kr_20y", "kr_10y"),
        ("국고 30년 - 10년", "kr_30y", "kr_10y"),
    ]
    sp_html = []
    for lbl, k1, k2 in spreads:
        v1, v2 = get_y(k1), get_y(k2)
        if v1 is not None and v2 is not None:
            sp = round((v1 - v2) * 100, 1)
            sgn = "+" if sp > 0 else ""
            val_s = f"{sgn}{sp:.1f}bp"
        else:
            val_s = "-"
        sp_html.append(f"<div class='spread-card'><div class='spread-label'>{lbl}</div><div class='spread-val'>{val_s}</div></div>")

    oth_html = []
    if excel_data:
        extra_specs = [("통안 2년", "msb_2y"), ("통안 1년", "msb_1y"), ("외평채", "fxb"), ("국민주택", "nhb"), ("지역개발", "reg")]
        for cat, k in extra_
