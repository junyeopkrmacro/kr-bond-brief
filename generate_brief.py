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
    "Accept": "text/html,application/json,*/*;q=0.8",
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
    print("1-1. Fetching TE KR Yields...", flush=True)
    res = {}
    try:
        u1 = "https://tradingeconomics.com"
        url = u1 + "/south-korea/government-bond-yield"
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
                pat = rf"\b{re.escape(label)}\b"
                if re.search(pat, row):
                    tds = re.findall(
                        r"<td[^>]*>(.*?)</td>", row, re.S
                    )
                    clean = [
                        re.sub(r"<[^>]+>", "", td).strip()
                        for td in tds
                    ]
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
    print(f"TE KR loaded: {len(res)} items", flush=True)
    return res


def fetch_wgb_kr():
    print("1-2. Fetching WGB KR Yields...", flush=True)
    res = {}
    try:
        u1 = "https://www.worldgovernmentbonds.com"
        url = u1 + "/country/south-korea/"
        r = requests.get(url, headers=HEADERS, timeout=15)
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", r.text, re.S)
        pats = [
            (r"\b1\s*Year\b", "kr_1y"),
            (r"\b2\s*Years?\b", "kr_2y"),
            (r"\b3\s*Years?\b", "kr_3y"),
            (r"\b5\s*Years?\b", "kr_5y"),
            (r"\b10\s*Years?\b", "kr_10y"),
            (r"\b20\s*Years?\b", "kr_20y"),
            (r"\b30\s*Years?\b", "kr_30y"),
        ]
        for row in rows:
            for pat, key in pats:
                if key not in res and re.search(pat, row, re.I):
                    pcts = re.findall(
                        r"([0-9]+\.[0-9]{2,3})\s*%", row
                    )
                    bps = re.findall(
                        r"([+-]?[0-9]+\.?[0-9]*)\s*bp", row, re.I
                    )
                    if pcts:
                        yld = float(pcts[0])
                        chg = float(bps[0]) if bps else 0.0
                        res[key] = (yld, round(chg, 1))
    except Exception as e:
        print("WGB KR err:", e, flush=True)
    print(f"WGB KR loaded: {len(res)} items", flush=True)
    return res


def fetch_fred_kr_short():
    print("1-3. Fetching FRED KR short-term...", flush=True)
    res = {}
    key = os.environ.get("FRED_API_KEY", "")
    if not key:
        return res
    u1 = "https://api.stlouisfed.org"
    url = u1 + "/fred/series/observations"
    s_map = {
        "cd_91d": "IR3TIB01KRM156N",
        "kr_10y_fred": "IRLTLT01KRM156N",
    }
    for k, sid in s_map.items():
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
            valid = []
            for o in obs:
                v = o.get("value")
                if v not in (".", None, ""):
                    valid.append(float(v))
            if len(valid) >= 2:
                diff = round((valid[0] - valid[1]) * 100, 1)
                res[k] = (valid[0], diff)
            elif len(valid) == 1:
                res[k] = (valid[0], 0.0)
        except Exception:
            pass
    return res


def parse_excel_if_exists():
    files = sorted(glob.glob("KiDB민평표_*.xlsx"), reverse=True)
    if not files:
        return None
    try:
        wb = openpyxl.load_workbook(files[0], data_only=True)
        ws = wb["민평표"]

        def c_num(r, c):
            v = ws.cell(r, c).value
            return float(v) if isinstance(v, (int, float)) else None

        raw = {
            "kr_2y": (
                c_num(7, 6),
                c_num(7, 7),
                ws.cell(7, 2).value,
                c_num(7, 8),
            ),
            "kr_3y": (
                c_num(12, 6),
                c_num(12, 7),
                ws.cell(12, 2).value,
                c_num(12, 8),
            ),
            "kr_5y": (
                c_num(19, 6),
                c_num(19, 7),
                ws.cell(19, 2).value,
                c_num(19, 8),
            ),
            "kr_10y": (
                c_num(29, 6),
                c_num(29, 7),
                ws.cell(29, 2).value,
                c_num(29, 8),
            ),
            "kr_20y": (
                c_num(56, 6),
                c_num(56, 7),
                ws.cell(56, 2).value,
                c_num(56, 8),
            ),
            "kr_30y": (
                c_num(72, 6),
                c_num(72, 7),
                ws.cell(72, 2).value,
                c_num(72, 8),
            ),
            "kr_50y": (
                c_num(90, 6),
                c_num(90, 7),
                ws.cell(90, 2).value,
                c_num(90, 8),
            ),
            "msb_2y": (
                c_num(13, 17),
                c_num(13, 18),
                ws.cell(13, 13).value,
                c_num(13, 15).value,
            ),
            "msb_1y": (
                c_num(17, 17),
                c_num(17, 18),
                ws.cell(17, 13).value,
                c_num(17, 15).value,
            ),
            "fxb": (
                c_num(49, 17),
                c_num(49, 18),
                ws.cell(49, 13).value,
                c_num(49, 15).value,
            ),
            "nhb": (
                c_num(98, 6),
                c_num(98, 7),
                ws.cell(98, 2).value,
                c_num(98, 4).value,
            ),
            "reg": (
                c_num(107, 6),
                c_num(107, 7),
                ws.cell(107, 2).value,
                c_num(107, 4).value,
            ),
        }
        print(f"Loaded Excel: {files[0]}", flush=True)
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

    all_keys = [
        "kr_1y",
        "kr_2y",
        "kr_3y",
        "kr_5y",
        "kr_10y",
        "kr_20y",
        "kr_30y",
        "kr_50y",
        "msb_1y",
        "msb_2y",
        "cd_91d",
    ]
    unified = {}
    for k in all_keys:
        if (
            excel_data
            and k in excel_data
            and excel_data[k][0] is not None
        ):
            y, d, nm, bal = excel_data[k]
            unified[k] = (
                y,
                d or 0.0,
                nm or default_names.get(k, k),
                bal,
            )
        elif k in global_kr:
            y, d = global_kr[k]
            unified[k] = (y, d, default_names.get(k, k), "지표물")

    summary_keys = [
        "kr_2y",
        "kr_3y",
        "kr_5y",
        "kr_10y",
        "kr_30y",
        "msb_1y",
        "msb_2y",
        "cd_91d",
    ]
    kr_rates = {}
    for k in summary_keys:
        if k in unified:
            kr_rates[k] = format_rate(unified[k][0], unified[k][1])
        else:
            kr_rates[k] = ("-", "-", "flat")

    ktb_specs = [
        ("2년", "kr_2y"),
        ("3년", "kr_3y"),
        ("5년", "kr_5y"),
        ("10년", "kr_10y"),
        ("20년", "kr_20y"),
        ("30년", "kr_30y"),
        ("50년", "kr_50y"),
    ]
    ktb_html = []
    for tenor, k in ktb_specs:
        if k in unified:
            y, d, nm, bal = unified[k]
            y_s = f"{y:.3f}%"
            c_s, cls = format_chg_short(d)
            if isinstance(bal, (int, float)):
                b_s = f"{int(round(bal)):,}"
            else:
                b_s = str(bal)
        else:
            nm, y_s, c_s, cls, b_s = "-", "-", "-", "flat", "-"
        row = (
            f"<tr><td class='grp'>{tenor}</td>"
            f"<td class='name'>{nm}</td>"
            f"<td>{y_s}</td>"
            f"<td class='{cls}'>{c_s}</td>"
            f"<td>{b_s}</td></tr>"
        )
        ktb_html.append(row)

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
        card = (
            "<div class='spread-card'>"
            f"<div class='spread-label'>{lbl}</div>"
            f"<div class='spread-val'>{val_s}</div>"
            "</div>"
        )
        sp_html.append(card)

    oth_html = []
    if excel_data:
        xl_specs = [
            ("통안 2년", "msb_2y"),
            ("통안 1년", "msb_1y"),
            ("외평채", "fxb"),
            ("국민주택", "nhb"),
            ("지역개발", "reg"),
        ]
        for cat, k in xl_specs:
            if k in excel_data and excel_data[k][0] is not None:
                y, d, nm, mat = excel_data[k]
                y_s = f"{y:.3f}%"
                c_s, cls = format_chg_short(d or 0.0)
                m_s = str(mat or "-")[2:10]
            else:
                nm, y_s, c_s, cls, m_s = "-", "-", "-", "flat", "-"
            row = (
                f"<tr><td class='grp'>{cat}</td>"
                f"<td class='name'>{nm}</td>"
                f"<td>{y_s}</td>"
                f"<td class='{cls}'>{c_s}</td>"
                f"<td>{m_s}</td></tr>"
            )
            oth_html.append(row)
    else:
        web_specs = [
            ("통안 2년", "msb_2y", "2년 만기"),
            ("통안 1년", "msb_1y", "1년 만기"),
            ("국고 1년", "kr_1y", "1년 만기"),
            ("CD 91일", "cd_91d", "91일물"),
        ]
        for cat, k, mat_txt in web_specs:
            if k in unified:
                y, d, nm, _ = unified[k]
                y_s = f"{y:.3f}%"
                c_s, cls = format_chg_short(d)
            else:
                nm, y_s, c_s, cls = "-", "-", "-", "flat"
            row = (
                f"<tr><td class='grp'>{cat}</td>"
                f"<td class='name'>{nm}</td>"
                f"<td>{y_s}</td>"
                f"<td class='{cls}'>{c_s}</td>"
                f"<td>{mat_txt}</td></tr>"
            )
            oth_html.append(row)

    return (
        kr_rates,
        "\n".join(ktb_html),
        "\n".join(sp_html),
        "\n".join(oth_html),
    )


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
    key = os.environ.get("FRED_API_KEY", "")
    u1 = "https://api.stlouisfed.org"
    url = u1 + "/fred/series/observations"
    for k, sid in series.items():
        for attempt in range(2):
            try:
                params = {
                    "series_id": sid,
                    "api_key": key,
                    "file_type": "json",
                    "sort_order": "desc",
                    "limit": 5,
                }
                r = requests.get(
                    url, params=params, timeout=15
                ).json()
                obs = r.get("observations", [])
                valid = []
                for o in obs:
                    v = o.get("value")
                    if v not in (".", None, ""):
                        valid.append(float(v))
                if len(valid) >= 2:
                    diff = round((valid[0] - valid[1]) * 100, 1)
                    res_map[k] = format_rate(valid[0], diff)
                elif len(valid) == 1:
                    res_map[k] = format_rate(valid[0], 0.0)
                break
            except Exception as e:
                if attempt == 1:
                    print(f"FRED {sid} err:", e, flush=True)
                time.sleep(1)
    return res_map


def fetch_weekly_bond_calendar():
    print("3-1. Fetching Weekly Bond Calendar...", flush=True)
    monday = now - timedelta(days=now.weekday())
    week_dates = [
        (monday + timedelta(days=i)).strftime("%Y-%m-%d")
        for i in range(5)
    ]
    w_days = [
        f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})"
        for i in range(5)
    ]
    cal_by_date = {d: [] for d in week_dates}

    for i, d_str in enumerate(week_dates):
        dt_obj = monday + timedelta(days=i)
        if dt_obj.weekday() == 0:
            cal_by_date[d_str].append(
                "한국 기재부 국고채 경쟁입찰 / 한은 통안채 입찰"
            )
        elif dt_obj.weekday() == 2:
            cal_by_date[d_str].append(
                "한국은행 통안증권(91일·1년·2년) 정례 입찰"
            )
        if dt_obj.weekday() == 3 and 8 <= dt_obj.day <= 14:
            cal_by_date[d_str].append(
                "★ 지급준비금 적립 마감일 (지준일)"
            )

    try:
        u1 = "https://nfs.faireconomy.media"
        cal_url = u1 + "/ff_calendar_thisweek.json"
        r = requests.get(cal_url, headers=HEADERS, timeout=12)
        events = r.json()
        target_ccy = {"USD", "KRW", "EUR", "JPY", "CNY"}
        t_map = {
            "CPI": "소비자물가지수(CPI)",
            "Core CPI": "근원 소비자물가지수(Core CPI)",
            "PPI": "생산자물가지수(PPI)",
            "Non-Farm Employment Change": "미국 비농업부문 고용(NFP)",
            "Unemployment Rate": "실업률",
            "FOMC": "미 연준 FOMC 회의/의사록",
            "Federal Funds Rate": "미국 기준금리 결정 (FOMC)",
            "ISM Manufacturing PMI": "미국 ISM 제조업 PMI",
            "ISM Services PMI": "미국 ISM 서비스업 PMI",
            "Core PCE Price Index": "미국 근원 PCE 물가지수",
            "Retail Sales": "소매판매",
            "GDP": "국내총생산(GDP)",
            "Trade Balance": "무역수지",
            "Interest Rate Decision": "기준금리 결정",
            "Monetary Policy Statement": "통화정책방향 결정문",
            "ADP Non-Farm Employment Change": "미국 ADP 민간고용",
            "Unemployment Claims": "미국 주간 신규실업수당 청구",
            "JOLTS Job Openings": "미국 JOLTS 구인건수",
        }
        ccy_kr = {
            "USD": "미국",
            "KRW": "한국",
            "EUR": "유로존",
            "JPY": "일본",
            "CNY": "중국",
        }

        for ev in events:
            ccy = ev.get("country", "")
            impact = ev.get("impact", "")
            date_iso = str(ev.get("date", ""))[:10]
            title = str(ev.get("title", "")).strip()
            if (
                ccy in target_ccy
                and date_iso in cal_by_date
                and impact in ("High", "Medium")
            ):
                ko_title = title
                for en_k, kr_v in t_map.items():
                    if en_k.lower() in title.lower():
                        ko_title = kr_v
                        break
                prefix = ccy_kr.get(ccy, ccy)
                fc = ev.get("forecast", "")
                fc_txt = f" (예상 {fc})" if fc else ""
                item_str = f"{prefix} {ko_title}{fc_txt}"
                if item_str not in cal_by_date[date_iso]:
                    cal_by_date[date_iso].append(item_str)
        print("Calendar JSON loaded.", flush=True)
    except Exception as e:
        print("Calendar JSON err:", e, flush=True)

    return week_dates, w_days, cal_by_date


def clean_html_text(raw_html):
    txt = re.sub(r"<[^>]+>", " ", raw_html or "")
    txt = html_lib.unescape(txt)
    return re.sub(r"\s+", " ", txt).strip()


def fetch_rss_entries(query, limit=15):
    q = urllib.parse.quote(query)
    u1 = "https://news.google.com/rss/search?"
    url = f"{u1}q={q}&hl=ko&gl=KR&ceid=KR:ko"
    resp = requests.get(url, headers=HEADERS, timeout=12)
    feed = feedparser.parse(resp.content)
    results = []
    for e in feed.entries[:limit]:
        title = clean_html_text(getattr(e, "title", ""))
        summary = clean_html_text(getattr(e, "summary", ""))
        title = re.sub(r"\s*-\s*[^-]+$", "", title).strip()
        if title:
            results.append((title, summary))
    return results


def get_rss_bundles():
    print("3-2. Fetching Bond News & Auction RSS...", flush=True)
    bond_news, auction_news = [], []
    try:
        q1 = "국고채 금리 OR 미국채 금리 OR 연준 금리 OR 한국은행 기준금리 when:1d"
        bond_news = fetch_rss_entries(q1, limit=20)
    except Exception as e:
        print("Bond RSS err:", e, flush=True)

    try:
        q2 = "국고채 입찰 OR 통안증권 입찰 OR 공사채 발행 OR 회사채 수요예측 when:2d"
        auction_news = fetch_rss_entries(q2, limit=12)
    except Exception as e:
        print("Auction RSS err:", e, flush=True)

    return bond_news, auction_news


def build_rich_fallback(
    bond_news, auction_news, cal_by_date, week_dates, w_days, kr_rates, us_rates
):
    if auction_news:
        auc_lines = ["[금일 채권 입찰·발행 점검]"]
        for t, _ in auction_news[:5]:
            auc_lines.append(f"• {t}")
        auction_body = "\n".join(auc_lines)
    else:
        auction_body = (
            "[금일 입찰예정]\n"
            "금일 공시된 주요 국고채·통안증권 경쟁입찰 특이사항이 없습니다."
        )

    def build_long_body(idx, fallback_title, market_context):
        if idx < len(bond_news):
            t, s = bond_news[idx]
            related = [x[0] for x in bond_news[idx + 1 : idx + 3]]
            extra = (
                f" 연관 동향으로는 {', '.join(related)} 등이 시장에 반영되고 있습니다."
                if related
                else ""
            )
            body = (
                f"{t}. {s} {market_context}{extra} "
                "이에 따라 서울 채권시장에서는 외국인 국채선물 매매 동향과 "
                "장단기 스프레드 변동성을 주시하며 구간별 저가 매수 유입 "
                "여부를 탐색하는 흐름이 전개될 전망입니다."
            )
            return f"{idx+1}. {t}", body[:420]
        return fallback_title, market_context

    us2 = f"{us_rates['us_2y'][0]}({us_rates['us_2y'][1]})"
    us10 = f"{us_rates['us_10y'][0]}({us_rates['us_10y'][1]})"
    us30 = f"{us_rates['us_30y'][0]}({us_rates['us_30y'][1]})"
    kr3 = f"{kr_rates['kr_3y'][0]}({kr_rates['kr_3y'][1]})"
    kr10 = f"{kr_rates['kr_10y'][0]}({kr_rates['kr_10y'][1]})"

    n1_t, n1_b = build_long_body(
        0,
        "1. 미국 국채 금리 변동성과 연준 통화정책 경로 점검",
        f"간밤 뉴욕 채권시장에서 미 국채 2년물은 {us2}, 10년물은 {us10}, 30년물은 {us30}를 기록했습니다.",
    )
    n2_t, n2_b = build_long_body(
        1,
        "2. 국내 국고채 수익률 곡선 및 외국인 국채선물 수급 동향",
        f"국내 채권시장에서 국고채 3년물은 {kr3}, 10년물은 {kr10} 수준을 형성하고 있습니다.",
    )
    n3_t, n3_b = build_long_body(
        2,
        "3. 크레딧 시장 발행 물량 소화 및 단기자금 추이",
        f"단기자금시장에서는 통안 1년({kr_rates['msb_1y'][0]}), 통안 2년({kr_rates['msb_2y'][0]}), CD 91일({kr_rates['cd_91d'][0]}) 금리 흐름 속에 우량 크레딧 중심의 선별적 매수세가 이어지고 있습니다.",
    )

    summary = (
        f"미 국채 10년물({us10}) 움직임과 국고 3년({kr_rates['kr_3y'][0]})·"
        f"10년({kr_rates['kr_10y'][0]}) 금리 레벨을 반영해 외국인 선물 수급과 "
        "입찰 소화 여부에 따른 커브 방향성 탐색 장세가 예상됩니다."
    )

    data = {
        "auction_body": auction_body,
        "news_1_title": n1_t,
        "news_1_body": n1_b,
        "news_2_title": n2_t,
        "news_2_body": n2_b,
        "news_3_title": n3_t,
        "news_3_body": n3_b,
        "today_summary": summary,
    }
    for i, d_str in enumerate(week_dates):
        data[f"cal_day_{i+1}"] = w_days[i]
        evs = cal_by_date.get(d_str, [])
        if evs:
            data[f"cal_event_{i+1}"] = "\n".join(
                [f"• {e}" for e in evs[:4]]
            )
        else:
            data[f"cal_event_{i+1}"] = "• 주요 채권·거시 지표 일정 없음"
    return data


def generate_ai_content(
    bond_news, auction_news, cal_by_date, week_dates, w_days, kr_rates, us_rates
):
    print("4. Calling Gemini Bond Analyst...", flush=True)
    rate_summary = (
        f"미국채 2년 {us_rates['us_2y'][0]}({us_rates['us_2y'][1]}), "
        f"10년 {us_rates['us_10y'][0]}({us_rates['us_10y'][1]}), "
        f"30년 {us_rates['us_30y'][0]}({us_rates['us_30y'][1]}) / "
        f"국고채 2년 {kr_rates['kr_2y'][0]}({kr_rates['kr_2y'][1]}), "
        f"3년 {kr_rates['kr_3y'][0]}({kr_rates['kr_3y'][1]}), "
        f"10년 {kr_rates['kr_10y'][0]}({kr_rates['kr_10y'][1]}), "
        f"통안 1년 {kr_rates['msb_1y'][0]}, 통안 2년 {kr_rates['msb_2y'][0]}"
    )

    news_block = "\n".join(
        [f"- {t}: {s[:180]}" for t, s in bond_news[:15]]
    )
    auc_block = "\n".join(
        [f"- {t}: {s[:150]}" for t, s in auction_news[:10]]
    )

    cal_raw_lines = []
    for i, d_str in enumerate(week_dates):
        evs = cal_by_date.get(d_str, [])
        ev_str = ", ".join(evs) if evs else "특이 지표 없음"
        cal_raw_lines.append(f"{w_days[i]} ({d_str}): {ev_str}")
    cal_block = "\n".join(cal_raw_lines)

    schema_keys = [
        "auction_body",
        "news_1_title",
        "news_1_body",
        "news_2_title",
        "news_2_body",
        "news_3_title",
        "news_3_body",
        "today_summary",
        "cal_event_1",
        "cal_event_2",
        "cal_event_3",
        "cal_event_4",
        "cal_event_5",
    ]
    sample_json = json.dumps({k: "" for k in schema_keys})

    lines = [
        "너는 KR투자증권 매크로본부의 수석 채권 애널리스트다.",
        f"오늘 날짜는 {now.strftime('%Y-%m-%d')}({w_day})이다.",
        f"실제 시장 금리 현황: {rate_summary}",
        "",
        "[수집된 채권·금리 뉴스]",
        news_block,
        "",
        "[수집된 입찰·발행 뉴스]",
        auc_block,
        "",
        "[확정된 금주 요일별 채권·거시 캘린더 원데이터]",
        cal_block,
        "",
        "[엄격한 작성 규칙]",
        "1. auction_body: 금일 및 금주 국고채·통안증권 입찰, 공사채·회사채 발행 일정을 불릿(•)으로 명확히 정리하라.",
        "2. news_1_title ~ news_3_title: 채권시장 핵심 재료 3개를 '1. 구체적 제목' 형식으로 작성하라.",
        "3. news_1_body ~ news_3_body: 반드시 각 항목당 공백 포함 330~400자(5~6줄) 분량으로 깊이 있게 작성하라. ① 원인/지표 수치 ② 연준/한은 정책 함의 ③ 서울 채권시장(외국인 국채선물 수급, 장단기 스프레드, 커브 방향성) 영향을 모두 포함하라.",
        "4. today_summary: 오늘 서울 채권시장 예상 흐름(강세/약세/보합, 커브 스티프닝/플래트닝 여부)을 2~3줄(150자 내외)로 명확히 제시하라.",
        "5. cal_event_1 ~ cal_event_5: 위 [확정된 금주 요일별 채권·거시 캘린더 원데이터]의 각 요일 이벤트를 깔끔한 채권 캘린더 표기(예: '• 미국 소비자물가(CPI)\\n• 한국 국고채 30년물 입찰\\n• 지준일')로 다듬어 그대로 넣어라. 일반 뉴스 기사 제목은 절대 넣지 마라.",
        "",
        "[필수 출력 JSON]",
        sample_json,
    ]
    prompt = "\n".join(lines)

    key = os.environ.get("GEMINI_API_KEY", "")
    if not key:
        return build_rich_fallback(
            bond_news,
            auction_news,
            cal_by_date,
            week_dates,
            w_days,
            kr_rates,
            us_rates,
        )

    client = genai.Client(
        api_key=key,
        http_options=types.HttpOptions(timeout=50000),
    )
    for model_name in ["gemini-3.8-flash", "gemini-3.8-flash-lite"]:
        try:
            resp = client.models.generate_content(
                model=model_name,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=0.2,
                ),
            )
            data = json.loads(resp.text)
            for i in range(5):
                data[f"cal_day_{i+1}"] = w_days[i]
            print(f"AI generated with {model_name}", flush=True)
            return data
        except Exception as e:
            print(f"Gemini {model_name} err:", e, flush=True)
            time.sleep(2)

    return build_rich_fallback(
        bond_news,
        auction_news,
        cal_by_date,
        week_dates,
        w_days,
        kr_rates,
        us_rates,
    )


def build_html():
    kr, mp_ktb, mp_sp, mp_oth = get_kr_all_data()
    us = get_us_rates()
    week_dates, w_days, cal_by_date = fetch_weekly_bond_calendar()
    bond_news, auction_news = get_rss_bundles()
    ai_data = generate_ai_content(
        bond_news,
        auction_news,
        cal_by_date,
        week_dates,
        w_days,
        kr,
        us,
    )

    print("5. Writing HTML...", flush=True)
    with open("template.html", "r", encoding="utf-8") as f:
        html = f.read()

    reps = {
        "{{cover_date}}": cover_date,
        "{{auction_date}}": auction_date,
        "{{mp_ktb_rows}}": mp_ktb,
        "{{mp_spread_cards}}": mp_sp,
        "{{mp_other_rows}}": mp_oth,
    }
    for k, (r, c, cls) in {**kr, **us}.items():
        reps[f"{{{{{k}_rate}}}}"] = r
        reps[f"{{{{{k}_chg}}}}"] = c
        reps[f"{{{{{k}_cls}}}}"] = cls

    for k, v in ai_data.items():
        reps[f"{{{{{k}}}}}"] = str(v)

    for ph, val in reps.items():
        html = html.replace(ph, val)

    fname = f"{today_str}.html"
    with open(fname, "w", encoding="utf-8") as f:
        f.write(html)

    with open("index.html", "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Done: {fname} & index.html", flush=True)


if __name__ == "__main__":
    build_html()
