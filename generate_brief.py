import os
import re
import csv
import io
import json
import time
import html as html_lib
import urllib.parse
import requests
import feedparser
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
    "Accept": "text/html,application/json,text/csv,*/*;q=0.8",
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


def fetch_smbs_kr_bonds():
    """서울외국환중개(smbs.biz) 채권시장 공식 최종호가수익률 (소수점 셋째자리, 해외 IP 개방)"""
    print("1-1. Fetching SMBS KR Bond Yields (3 decimals)...", flush=True)
    res = {}
    try:
        url = "http://www.smbs.biz/Bond/BondMajor.jsp"
        r = requests.get(url, headers=HEADERS, timeout=12)
        text = r.content.decode("euc-kr", errors="ignore")
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", text, re.S)
        name_map = {
            "국고1년": "kr_1y",
            "국고2년": "kr_2y",
            "국고3년": "kr_3y",
            "국고5년": "kr_5y",
            "국고10년": "kr_10y",
            "국고20년": "kr_20y",
            "국고30년": "kr_30y",
            "국고50년": "kr_50y",
            "통안1년": "msb_1y",
            "통안2년": "msb_2y",
            "산금1년": "kdb_1y",
            "회사채3년AA-": "corp_aa",
            "CD(91)": "cd_91d",
            "CP(91)": "cp_91d",
        }
        for row in rows:
            tds = re.findall(r"<td[^>]*>(.*?)</td>", row, re.S)
            clean = [re.sub(r"<[^>]+>", "", td).strip() for td in tds]
            if len(clean) >= 3:
                label = clean[0].replace(" ", "")
                for k_lbl, k_key in name_map.items():
                    if k_lbl == label or k_lbl in label:
                        nums = []
                        for c in clean[1:]:
                            m = re.search(r"([0-9]+\.[0-9]{2,3})", c)
                            if m:
                                nums.append(float(m.group(1)))
                        if len(nums) >= 2:
                            curr, prev = nums[0], nums[1]
                            diff_bp = round((curr - prev) * 100, 1)
                            res[k_key] = (curr, diff_bp)
                        elif len(nums) == 1:
                            res[k_key] = (nums[0], 0.0)
    except Exception as e:
        print("SMBS err:", e, flush=True)
    print(f"SMBS loaded: {len(res)} items -> {res}", flush=True)
    return res


def fetch_yna_infomax_kr_bonds():
    """연합인포맥스/연합뉴스 채권 금리표 피드에서 전일 최종호가수익률(3자리) 보완 수집"""
    print("1-2. Fetching Yonhap/Infomax Bond Table...", flush=True)
    res = {}
    try:
        q = urllib.parse.quote("국고채권(3년) 국고채권(10년) 통안증권(2년) when:3d")
        rss_url = f"https://news.google.com/rss/search?q={q}&hl=ko&gl=KR&ceid=KR:ko"
        feed = feedparser.parse(requests.get(rss_url, headers=HEADERS, timeout=10).content)
        target_labels = {
            "국고채권(1년)": "kr_1y",
            "국고채권(2년)": "kr_2y",
            "국고채권(3년)": "kr_3y",
            "국고채권(5년)": "kr_5y",
            "국고채권(10년)": "kr_10y",
            "국고채권(20년)": "kr_20y",
            "국고채권(30년)": "kr_30y",
            "국고채권(50년)": "kr_50y",
            "통안증권(1년)": "msb_1y",
            "통안증권(2년)": "msb_2y",
            "회사채(무보증3년) AA-": "corp_aa",
            "회사채(무보증3년)AA-": "corp_aa",
        }
        for entry in feed.entries[:6]:
            link = getattr(entry, "link", "")
            if not link:
                continue
            try:
                art = requests.get(link, headers=HEADERS, timeout=10)
                txt = art.text
                for lbl, key in target_labels.items():
                    if key in res:
                        continue
                    pat = (
                        rf"{re.escape(lbl)}\s*</td>\s*"
                        r"<td[^>]*>\s*([0-9]+\.[0-9]{3})\s*</td>\s*"
                        r"<td[^>]*>\s*([0-9]+\.[0-9]{3})\s*</td>\s*"
                        r"<td[^>]*>\s*([+-]?[0-9]+\.?[0-9]*)\s*</td>"
                    )
                    m = re.search(pat, txt, re.S)
                    if m:
                        # 오전 기사인 경우 두 번째 열이 전일 최종호가, 마감 기사인 경우 첫 번째 열이 당일 최종호가
                        today_v = float(m.group(1))
                        prev_v = float(m.group(2))
                        chg_v = float(m.group(3))
                        if "오전" in txt[:3000]:
                            res[key] = (prev_v, 0.0)
                        else:
                            res[key] = (today_v, round(chg_v, 1))
                if len(res) >= 6:
                    break
            except Exception:
                continue
    except Exception as e:
        print("YNA/Infomax err:", e, flush=True)
    print(f"YNA/Infomax loaded: {len(res)} items -> {res}", flush=True)
    return res


def get_kr_all_data():
    smbs = fetch_smbs_kr_bonds()
    yna = fetch_yna_infomax_kr_bonds()
    raw = {**smbs, **yna}

    default_names = {
        "kr_2y": "국고채권 2년 지표물",
        "kr_3y": "국고채권 3년 지표물",
        "kr_5y": "국고채권 5년 지표물",
        "kr_10y": "국고채권 10년 지표물",
        "kr_20y": "국고채권 20년 지표물",
        "kr_30y": "국고채권 30년 지표물",
        "kr_50y": "국고채권 50년 지표물",
        "msb_1y": "통안증권 1년물",
        "msb_2y": "통안증권 2년물",
        "corp_aa": "무보증 회사채(AA-) 3년",
        "cd_91d": "CD 91일물 최종호가",
    }

    summary_keys = [
        "kr_2y", "kr_3y", "kr_5y", "kr_10y", "kr_30y",
        "msb_1y", "msb_2y", "cd_91d",
    ]
    kr_rates = {}
    for k in summary_keys:
        if k in raw:
            kr_rates[k] = format_rate(raw[k][0], raw[k][1])
        else:
            kr_rates[k] = ("-", "-", "flat")

    ktb_specs = [
        ("2년", "kr_2y"), ("3년", "kr_3y"), ("5년", "kr_5y"),
        ("10년", "kr_10y"), ("20년", "kr_20y"), ("30년", "kr_30y"), ("50년", "kr_50y"),
    ]
    ktb_html = []
    for tenor, k in ktb_specs:
        if k in raw:
            y, d = raw[k]
            y_s = f"{y:.3f}%"
            c_s, cls = format_chg_short(d)
            b_s = "KOFIA 최종호가"
        else:
            y_s, c_s, cls, b_s = "-", "-", "flat", "-"
        nm = default_names.get(k, k)
        ktb_html.append(
            f"<tr><td class='grp'>{tenor}</td><td class='name'>{nm}</td>"
            f"<td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{b_s}</td></tr>"
        )

    def get_y(k):
        return raw[k][0] if k in raw else None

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
        sp_html.append(
            "<div class='spread-card'>"
            f"<div class='spread-label'>{lbl}</div>"
            f"<div class='spread-val'>{val_s}</div></div>"
        )

    oth_specs = [
        ("통안 2년", "msb_2y", "2년 만기"),
        ("통안 1년", "msb_1y", "1년 만기"),
        ("회사채 AA-", "corp_aa", "3년 만기"),
        ("CD 91일", "cd_91d", "91일물"),
    ]
    oth_html = []
    for cat, k, mat_txt in oth_specs:
        if k in raw:
            y, d = raw[k]
            y_s = f"{y:.3f}%"
            c_s, cls = format_chg_short(d)
        else:
            y_s, c_s, cls = "-", "-", "flat"
        nm = default_names.get(k, k)
        oth_html.append(
            f"<tr><td class='grp'>{cat}</td><td class='name'>{nm}</td>"
            f"<td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{mat_txt}</td></tr>"
        )

    return kr_rates, "\n".join(ktb_html), "\n".join(sp_html), "\n".join(oth_html)


def fetch_cnbc_us_yields():
    """CNBC 글로벌 채권 Quote API에서 미 국채 소수점 셋째자리 실시간/전일종가 수집"""
    print("2-1. Fetching CNBC US Treasury Yields (3 decimals)...", flush=True)
    symbols = {
        "us_2y": "US2Y",
        "us_3y": "US3Y",
        "us_5y": "US5Y",
        "us_10y": "US10Y",
        "us_30y": "US30Y",
    }
    res = {}
    try:
        sym_str = "|".join(symbols.values())
        url = (
            "https://quote.cnbc.com/quote-html-webservice/restQuote/symbolType/symbol"
            f"?symbols={sym_str}&requestMethod=itv&noform=1&partnerId=2&fund=1&exthrs=1&output=json"
        )
        r = requests.get(url, headers=HEADERS, timeout=12).json()
        quotes = r.get("FormattedQuoteResult", {}).get("FormattedQuote", [])
        rev_map = {v: k for k, v in symbols.items()}
        for q in quotes:
            sym = q.get("symbol", "")
            if sym in rev_map:
                last_s = str(q.get("last", "")).replace("%", "").strip()
                chg_s = str(q.get("change", "")).replace("%", "").strip()
                try:
                    yld = float(last_s)
                    chg_bp = round(float(chg_s) * 100, 1) if chg_s not in ("", "UNCH") else 0.0
                    res[rev_map[sym]] = (yld, chg_bp)
                except ValueError:
                    pass
    except Exception as e:
        print("CNBC US err:", e, flush=True)
    print(f"CNBC US loaded: {len(res)} items -> {res}", flush=True)
    return res


def fetch_treasury_gov_csv():
    """미 재무부(Treasury.gov) 공식 일별 Par Yield Curve CSV 피드 (보완용)"""
    print("2-2. Fetching US Treasury.gov Official CSV...", flush=True)
    res = {}
    try:
        ym = now.strftime("%Y%m")
        url = (
            "https://home.treasury.gov/resource-center/data-chart-center/"
            f"interest-rates/daily-treasury-rates.csv/all/{ym}"
            f"?type=daily_treasury_yield_curve&field_tdr_date_value_month={ym}&page&_format=csv"
        )
        r = requests.get(url, headers=HEADERS, timeout=12)
        reader = csv.DictReader(io.StringIO(r.text))
        rows = list(reader)
        if len(rows) >= 1:
            col_map = {
                "us_2y": "2 Yr",
                "us_3y": "3 Yr",
                "us_5y": "5 Yr",
                "us_10y": "10 Yr",
                "us_30y": "30 Yr",
            }
            curr_row = rows[0]
            prev_row = rows[1] if len(rows) >= 2 else rows[0]
            for k, col in col_map.items():
                if col in curr_row and curr_row[col]:
                    c = float(curr_row[col])
                    p = float(prev_row[col]) if prev_row.get(col) else c
                    res[k] = (c, round((c - p) * 100, 1))
    except Exception as e:
        print("Treasury.gov CSV err:", e, flush=True)
    print(f"Treasury.gov loaded: {len(res)} items", flush=True)
    return res


def get_us_rates():
    cnbc = fetch_cnbc_us_yields()
    ust = fetch_treasury_gov_csv()
    merged = {**ust, **cnbc}

    series_keys = ["us_2y", "us_3y", "us_5y", "us_10y", "us_30y"]
    res_map = {}
    for k in series_keys:
        if k in merged:
            res_map[k] = format_rate(merged[k][0], merged[k][1])
        else:
            res_map[k] = ("-", "-", "flat")
    return res_map


def fetch_weekly_bond_calendar():
    print("3-1. Fetching Weekly Bond Calendar...", flush=True)
    monday = now - timedelta(days=now.weekday())
    week_dates = [(monday + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(5)]
    w_days = [f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})" for i in range(5)]
    cal_by_date = {d: [] for d in week_dates}

    for i, d_str in enumerate(week_dates):
        dt_obj = monday + timedelta(days=i)
        if dt_obj.weekday() == 0:
            cal_by_date[d_str].append("한국 기재부 국고채 경쟁입찰 / 한은 통안채 입찰")
        elif dt_obj.weekday() == 2:
            cal_by_date[d_str].append("한국은행 통안증권(91일·1년·2년) 정례 입찰")
        if dt_obj.weekday() == 3 and 8 <= dt_obj.day <= 14:
            cal_by_date[d_str].append("★ 지급준비금 적립 마감일 (지준일)")

    try:
        cal_url = "https://nfs.faireconomy.media/ff_calendar_thisweek.json"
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
        ccy_kr = {"USD": "미국", "KRW": "한국", "EUR": "유로존", "JPY": "일본", "CNY": "중국"}

        for ev in events:
            ccy = ev.get("country", "")
            impact = ev.get("impact", "")
            date_iso = str(ev.get("date", ""))[:10]
            title = str(ev.get("title", "")).strip()
            if ccy in target_ccy and date_iso in cal_by_date and impact in ("High", "Medium"):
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
    except Exception as e:
        print("Calendar JSON err:", e, flush=True)

    return week_dates, w_days, cal_by_date


def clean_html_text(raw_html):
    txt = re.sub(r"<[^>]+>", " ", raw_html or "")
    txt = html_lib.unescape(txt)
    return re.sub(r"\s+", " ", txt).strip()


def fetch_rss_entries(query, limit=15):
    q = urllib.parse.quote(query)
    url = f"https://news.google.com/rss/search?q={q}&hl=ko&gl=KR&ceid=KR:ko"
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
            data[f"cal_event_{i+1}"] = "\n".join([f"• {e}" for e in evs[:4]])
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

    news_block = "\n".join([f"- {t}: {s[:180]}" for t, s in bond_news[:15]])
    auc_block = "\n".join([f"- {t}: {s[:150]}" for t, s in auction_news[:10]])

    cal_raw_lines = []
    for i, d_str in enumerate(week_dates):
        evs = cal_by_date.get(d_str, [])
        ev_str = ", ".join(evs) if evs else "특이 지표 없음"
        cal_raw_lines.append(f"{w_days[i]} ({d_str}): {ev_str}")
    cal_block = "\n".join(cal_raw_lines)

    schema_keys = [
        "auction_body",
        "news_1_title", "news_1_body",
        "news_2_title", "news_2_body",
        "news_3_title", "news_3_body",
        "today_summary",
        "cal_event_1", "cal_event_2", "cal_event_3", "cal_event_4", "cal_event_5",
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
            bond_news, auction_news, cal_by_date, week_dates, w_days, kr_rates, us_rates
        )

    client = genai.Client(api_key=key, http_options=types.HttpOptions(timeout=50000))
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
        bond_news, auction_news, cal_by_date, week_dates, w_days, kr_rates, us_rates
    )


def build_html():
    kr, mp_ktb, mp_sp, mp_oth = get_kr_all_data()
    us = get_us_rates()
    week_dates, w_days, cal_by_date = fetch_weekly_bond_calendar()
    bond_news, auction_news = get_rss_bundles()
    ai_data = generate_ai_content(
        bond_news, auction_news, cal_by_date, week_dates, w_days, kr, us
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
