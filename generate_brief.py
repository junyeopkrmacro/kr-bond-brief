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
    "Accept": "application/json, text/javascript, */*; q=0.01",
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


def fetch_krx_bond_market():
    """한국거래소(KRX) 국채전문유통시장 지표종목 시세 및 상장잔액 조회 (해외 IP 허용)"""
    print("1-1. Fetching KRX KTS Benchmark Bonds...", flush=True)
    url = "http://data.krx.co.kr/comm/bldAttendant/getJsonData.cmd"
    krx_headers = {
        **HEADERS,
        "Referer": "http://data.krx.co.kr/contents/MDC/MDI/mdiLoader/index.cmd?menuId=MDC0201040201",
        "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
    }
    records = []
    for offset in range(0, 6):
        trd_dd = (now - timedelta(days=offset)).strftime("%Y%m%d")
        payload = {
            "bld": "dbms/MDC/STAT/standard/MDCSTAT10501",
            "locale": "ko_KR",
            "trdDd": trd_dd,
            "share": "1",
            "money": "1",
            "csvxls_isNo": "false",
        }
        try:
            r = requests.post(url, data=payload, headers=krx_headers, timeout=12)
            js = r.json()
            out = js.get("output", [])
            if out and len(out) > 3:
                print(f"KRX KTS loaded for {trd_dd}: {len(out)} rows", flush=True)
                records = out
                break
        except Exception as e:
            print(f"KRX {trd_dd} err:", e, flush=True)
    return records


def fetch_krx_otc_yields():
    """한국거래소(KRX) 장외 채권 최종호가수익률(국고·통안·회사채·CD) 조회"""
    print("1-2. Fetching KRX OTC Final Yields...", flush=True)
    url = "http://data.krx.co.kr/comm/bldAttendant/getJsonData.cmd"
    krx_headers = {
        **HEADERS,
        "Referer": "http://data.krx.co.kr/contents/MDC/MDI/mdiLoader/index.cmd?menuId=MDC0201040501",
        "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
    }
    yields = {}
    for offset in range(0, 6):
        trd_dd = (now - timedelta(days=offset)).strftime("%Y%m%d")
        payload = {
            "bld": "dbms/MDC/STAT/standard/MDCSTAT11401",
            "locale": "ko_KR",
            "trdDd": trd_dd,
        }
        try:
            r = requests.post(url, data=payload, headers=krx_headers, timeout=12)
            out = r.json().get("output", [])
            if out:
                for row in out:
                    nm = (row.get("BND_CLSS_NM") or row.get("ITEM_NM") or "").strip()
                    rt_s = str(row.get("END_PRCE_YLD") or row.get("CLSPRC_YLD") or "").replace(",", "")
                    df_s = str(row.get("CMPPRV_DD_YLD") or row.get("FLUC_YLD") or "0").replace(",", "")
                    if nm and rt_s and rt_s != "-":
                        try:
                            rt = float(rt_s)
                            df_bp = round(float(df_s) * 100, 1) if df_s not in ("", "-") else 0.0
                            yields[nm] = (rt, df_bp)
                        except ValueError:
                            pass
                if yields:
                    print(f"KRX OTC loaded for {trd_dd}: {len(yields)} items", flush=True)
                    break
        except Exception as e:
            print(f"KRX OTC {trd_dd} err:", e, flush=True)
    return yields


def parse_excel_if_exists():
    """저장소에 KiDB민평표 엑셀이 있으면 최우선 사용"""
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
            "msb_2y": (cell_num(13, 17), cell_num(13, 18), ws.cell(13, 13).value, ws.cell(13, 15).value),
            "msb_1y": (cell_num(17, 17), cell_num(17, 18), ws.cell(17, 13).value, ws.cell(17, 15).value),
            "fxb": (cell_num(49, 17), cell_num(49, 18), ws.cell(49, 13).value, ws.cell(49, 15).value),
            "nhb": (cell_num(98, 6), cell_num(98, 7), ws.cell(98, 2).value, ws.cell(98, 4).value),
            "reg": (cell_num(107, 6), cell_num(107, 7), ws.cell(107, 2).value, ws.cell(107, 4).value),
        }
        print(f"Loaded exact Minpyeong Excel: {files[0]}", flush=True)
        return raw
    except Exception as e:
        print("Excel parse err:", e, flush=True)
        return None


def get_kr_all_data():
    excel_data = parse_excel_if_exists()
    krx_otc = fetch_krx_otc_yields()
    krx_kts = fetch_krx_bond_market()

    # KRX 장외수익률 매핑
    otc_map = {}
    alias = {
        "kr_1y": ["국고채권(1년)", "국고채 1년"],
        "kr_2y": ["국고채권(2년)", "국고채 2년"],
        "kr_3y": ["국고채권(3년)", "국고채 3년"],
        "kr_5y": ["국고채권(5년)", "국고채 5년"],
        "kr_10y": ["국고채권(10년)", "국고채 10년"],
        "kr_20y": ["국고채권(20년)", "국고채 20년"],
        "kr_30y": ["국고채권(30년)", "국고채 30년"],
        "kr_50y": ["국고채권(50년)", "국고채 50년"],
        "msb_1y": ["통안증권(1년)", "통화안정증권(1년)"],
        "msb_2y": ["통안증권(2년)", "통화안정증권(2년)"],
        "cd_91d": ["CD(91일)", "양도성예금증서(91일)"],
        "corp_aa": ["회사채(무보증3년)AA-", "무보증3년(AA-)"],
    }
    for k, cands in alias.items():
        for c in cands:
            for nm, val in krx_otc.items():
                if c in nm:
                    otc_map[k] = val
                    break
            if k in otc_map:
                break

    # KRX KTS 지표물 매핑 (종목명, 수익률, 전일비, 상장잔액)
    kts_map = {}
    for row in krx_kts:
        nm = (row.get("ISU_ABBRV") or row.get("ISU_NM") or "").strip()
        yr_nm = (row.get("BND_EXP_TP_NM") or "").strip()
        yld_s = str(row.get("CLSPRC_YLD") or row.get("TDD_CLSPRC_YLD") or "").replace(",", "")
        df_s = str(row.get("CMPPRV_DD_YLD") or "0").replace(",", "")
        bal_s = str(row.get("LIST_AMT") or row.get("ISU_AMT") or "").replace(",", "")
        try:
            yld = float(yld_s)
            df_bp = round(float(df_s) * 100, 1) if df_s not in ("", "-") else 0.0
            # KRX 상장금액(원/백만원 단위 보정 -> 억원)
            bal_ok = int(round(float(bal_s) / 100000000)) if bal_s.isdigit() and float(bal_s) > 10000000 else (int(round(float(bal_s) / 100)) if bal_s.isdigit() else None)
        except Exception:
            continue

        for y_tag, k_key in [("2년", "kr_2y"), ("3년", "kr_3y"), ("5년", "kr_5y"), ("10년", "kr_10y"), ("20년", "kr_20y"), ("30년", "kr_30y"), ("50년", "kr_50y")]:
            if y_tag in yr_nm and k_key not in kts_map:
                kts_map[k_key] = (yld, df_bp, nm, bal_ok)

    # 통합 데이터 구성 (엑셀 존재 시 최우선, 없으면 KRX KTS + KRX OTC 결합)
    unified = {}
    for k in ["kr_2y", "kr_3y", "kr_5y", "kr_10y", "kr_20y", "kr_30y", "kr_50y", "msb_1y", "msb_2y", "cd_91d", "corp_aa"]:
        if excel_data and k in excel_data and excel_data[k][0] is not None:
            y, d, nm, bal = excel_data[k]
            unified[k] = (y, d or 0.0, nm or k, bal)
        elif k in kts_map:
            unified[k] = kts_map[k]
        elif k in otc_map:
            y, d = otc_map[k]
            default_names = {
                "kr_2y": "국고채 2년 지표", "kr_3y": "국고채 3년 지표", "kr_5y": "국고채 5년 지표",
                "kr_10y": "국고채 10년 지표", "kr_20y": "국고채 20년 지표", "kr_30y": "국고채 30년 지표",
                "kr_50y": "국고채 50년 지표", "msb_1y": "통안증권 1년물", "msb_2y": "통안증권 2년물",
                "cd_91d": "CD 91일물", "corp_aa": "회사채 AA- 3년"
            }
            unified[k] = (y, d, default_names.get(k, k), None)

    # 상단 요약표용 포맷
    kr_rates = {}
    for k in ["kr_2y", "kr_3y", "kr_5y", "kr_10y", "kr_30y", "msb_1y", "msb_2y", "cd_91d"]:
        if k in unified:
            kr_rates[k] = format_rate(unified[k][0], unified[k][1])
        else:
            kr_rates[k] = ("-", "-", "flat")

    # 하단 민평 요약표 (국고채 만기별 지표물)
    ktb_html = []
    for tenor, k in [("2년", "kr_2y"), ("3년", "kr_3y"), ("5년", "kr_5y"), ("10년", "kr_10y"), ("20년", "kr_20y"), ("30년", "kr_30y"), ("50년", "kr_50y")]:
        if k in unified:
            y, d, nm, bal = unified[k]
            y_s = f"{y:.3f}%"
            c_s, cls = format_chg_short(d)
            b_s = f"{int(round(bal)):,}" if isinstance(bal, (int, float)) else "지표물"
        else:
            nm, y_s, c_s, cls, b_s = "-", "-", "-", "flat", "-"
        ktb_html.append(f"<tr><td class='grp'>{tenor}</td><td class='name'>{nm}</td><td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{b_s}</td></tr>")

    # 기간물 스프레드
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

    # 통안·외평·국주·지역/크레딧 주요물
    oth_html = []
    if excel_data:
        extra_specs = [
            ("통안 2년", "msb_2y"), ("통안 1년", "msb_1y"),
            ("외평채", "fxb"), ("국민주택", "nhb"), ("지역개발", "reg")
        ]
        for cat, k in extra_specs:
            if k in excel_data and excel_data[k][0] is not None:
                y, d, nm, mat = excel_data[k]
                y_s = f"{y:.3f}%"
                c_s, cls = format_chg_short(d or 0.0)
                m_s = str(mat or "-")[2:10]
            else:
                nm, y_s, c_s, cls, m_s = "-", "-", "-", "flat", "-"
            oth_html.append(f"<tr><td class='grp'>{cat}</td><td class='name'>{nm}</td><td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{m_s}</td></tr>")
    else:
        for cat, k, mat_txt in [("통안 2년", "msb_2y", "2년 만기"), ("통안 1년", "msb_1y", "1년 만기"), ("회사 AA-", "corp_aa", "3년 만기"), ("CD 91일", "cd_91d", "91일물")]:
            if k in unified:
                y, d, nm, _ = unified[k]
                y_s = f"{y:.3f}%"
                c_s, cls = format_chg_short(d)
            else:
                nm, y_s, c_s, cls = "-", "-", "-", "flat"
            oth_html.append(f"<tr><td class='grp'>{cat}</td><td class='name'>{nm}</td><td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{mat_txt}</td></tr>")

    return kr_rates, "\n".join(ktb_html), "\n".join(sp_html), "\n".join(oth_html)


def get_us_rates():
    print("2. Fetching FRED US rates...", flush=True)
    series = {"us_2y": "DGS2", "us_3y": "DGS3", "us_5y": "DGS5", "us_10y": "DGS10", "us_30y": "DGS30"}
    res_map = {k: ("-", "-", "flat") for k in series}
    key = os.environ.get("FRED_API_KEY", "")
    url = "https://api.stlouisfed.org/fred/series/observations"
    for k, sid in series.items():
        for attempt in range(2):
            try:
                params = {"series_id": sid, "api_key": key, "file_type": "json", "sort_order": "desc", "limit": 5}
                r = requests.get(url, params=params, timeout=15).json()
                obs = r.get("observations", [])
                valid = [float(o["value"]) for o in obs if o.get("value") not in (".", None, "")]
                if len(valid) >= 2:
                    res_map[k] = format_rate(valid[0], round((valid[0] - valid[1]) * 100, 1))
                elif len(valid) == 1:
                    res_map[k] = format_rate(valid[0], 0.0)
                break
            except Exception as e:
                if attempt == 1:
                    print(f"FRED {sid} err:", e, flush=True)
                time.sleep(1)
    return res_map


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
    print("3. Fetching Bond News, Auction & Bond Calendar RSS...", flush=True)
    bond_news, auction_news, cal_news = [], [], []
    try:
        bond_news = fetch_rss_entries("국고채 금리 OR 미국채 금리 OR 연준 금리 OR 한국은행 기준금리 when:1d", limit=20)
    except Exception as e:
        print("Bond RSS err:", e, flush=True)

    try:
        auction_news = fetch_rss_entries("국고채 입찰 OR 통안증권 입찰 OR 공사채 발행 OR 회사채 수요예측 when:2d", limit=12)
    except Exception as e:
        print("Auction RSS err:", e, flush=True)

    try:
        cal_news = fetch_rss_entries("국고채 입찰 일정 OR FOMC OR 금통위 OR 소비자물가 발표 OR 비농업고용 when:3d", limit=15)
    except Exception as e:
        print("Cal RSS err:", e, flush=True)

    return bond_news, auction_news, cal_news


def build_rich_fallback(bond_news, auction_news, cal_news, kr_rates, us_rates, w_days):
    if auction_news:
        auc_lines = ["[금일 채권 입찰·발행 점검]"]
        for t, _ in auction_news[:5]:
            auc_lines.append(f"• {t}")
        auction_body = "\n".join(auc_lines)
    else:
        auction_body = "[금일 입찰예정]\n금일 공시된 주요 국고채·통안증권 경쟁입찰 특이사항이 없습니다."

    def build_long_body(idx, fallback_title, market_context):
        if idx < len(bond_news):
            t, s = bond_news[idx]
            related = [x[0] for x in bond_news[idx + 1:idx + 3]]
            extra = f" 연관 동향으로는 {', '.join(related)} 등이 시장에 반영되고 있습니다." if related else ""
            body = (
                f"{t}. {s} "
                f"{market_context}{extra} "
                "이에 따라 서울 채권시장에서는 외국인 국채선물 매매 동향과 장단기 스프레드 변동성을 주시하며 "
                "구간별 저가 매수 유입 여부를 탐색하는 흐름이 전개될 전망입니다."
            )
            return f"{idx+1}. {t}", body[:420]
        return fallback_title, market_context

    n1_t, n1_b = build_long_body(
        0,
        "1. 미국 국채 금리 변동성과 연준 통화정책 경로 점검",
        f"간밤 뉴욕 채권시장에서 미 국채 2년물은 {us_rates['us_2y'][0]}({us_rates['us_2y'][1]}), 10년물은 {us_rates['us_10y'][0]}({us_rates['us_10y'][1]}), 30년물은 {us_rates['us_30y'][0]}({us_rates['us_30y'][1]})를 기록했습니다.",
    )
    n2_t, n2_b = build_long_body(
        1,
        "2. 국내 국고채 수익률 곡선 및 외국인 국채선물 수급 동향",
        f"국내 채권시장에서 국고채 3년물은 {kr_rates['kr_3y'][0]}({kr_rates['kr_3y'][1]}), 10년물은 {kr_rates['kr_10y'][0]}({kr_rates['kr_10y'][1]}) 수준을 형성하고 있습니다.",
    )
    n3_t, n3_b = build_long_body(
        2,
        "3. 크레딧 시장 발행 물량 소화 및 스프레드 추이",
        f"단기자금시장에서는 통안 1년({kr_rates['msb_1y'][0]}), 통안 2년({kr_rates['msb_2y'][0]}), CD 91일({kr_rates['cd_91d'][0]}) 금리 흐름 속에 우량 크레딧 중심의 선별적 매수세가 이어지고 있습니다.",
    )

    summary = (
        f"미 국채 10년물({us_rates['us_10y'][0]}, {us_rates['us_10y'][1]}) 움직임과 "
        f"국고 3년({kr_rates['kr_3y'][0]})·10년({kr_rates['kr_10y'][0]}) 금리 레벨을 반영해 "
        "외국인 선물 수급과 입찰 소화 여부에 따른 커브 방향성 탐색 장세가 예상됩니다."
    )

    # 채권 관련 일정 키워드 필터링
    bond_kw = ("입찰", "국고채", "통안", "FOMC", "금통위", "물가", "CPI", "PCE", "고용", "GDP", "연준", "한은", "발행", "금리")
    filtered_cal = [t for t, _ in cal_news if any(k in t for k in bond_kw)]
    default_cal = [
        "기획재정부 국고채 발행 계획 및 단기자금 수급 점검",
        "한국은행 통안증권 정례 입찰 및 공개시장운영",
        "미국 주요 거시경제 지표(물가·고용) 발표",
        "연준(Fed) 주요 인사 통화정책 발언 점검",
        "주간 국고채·크레딧 발행 마감 및 수익률곡선 점검",
    ]
    for d_item in default_cal:
        if len(filtered_cal) >= 5:
            break
        filtered_cal.append(d_item)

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
    for i in range(5):
        data[f"cal_day_{i+1}"] = w_days[i]
        data[f"cal_event_{i+1}"] = f"• {filtered_cal[i]}"
    return data


def generate_ai_content(bond_news, auction_news, cal_news, kr_rates, us_rates):
    print("4. Calling Gemini Bond Analyst...", flush=True)
    monday = now - timedelta(days=now.weekday())
    w_days = [f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})" for i in range(5)]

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
    cal_block = "\n".join([f"- {t}" for t, _ in cal_news[:12]])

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
        "[수집된 채권·거시 일정 뉴스]",
        cal_block,
        "",
        "[엄격한 작성 규칙]",
        "1. auction_body: 오늘({now.strftime('%Y-%m-%d')}) 및 금주 국고채·통안증권 입찰, 공사채·회사채 발행 일정을 불릿(•)으로 명확히 정리하라.",
        "2. news_1_title ~ news_3_title: 채권시장 핵심 재료 3개를 '1. 구체적 제목' 형식으로 작성하라.",
        "3. news_1_body ~ news_3_body: 반드시 각 항목당 공백 포함 330~400자(5~6줄) 분량으로 길고 깊이 있게 작성하라. 단순 요약이 아니라 ① 원인/지표 수치 ② 연준/한은 정책 함의 ③ 서울 채권시장(외국인 국채선물 수급, 장단기 스프레드, 커브 방향성) 영향을 모두 포함하라.",
        "4. today_summary: 오늘 서울 채권시장 예상 흐름(강세/약세/보합, 커브 스티프닝/플래트닝 여부)을 2~3줄(150자 내외)로 명확히 제시하라.",
        f"5. cal_event_1 ~ cal_event_5: 일반 증시/기업 뉴스는 절대 쓰지 말고, 오직 '채권시장에 직접 영향을 주는 일정'(국고채 입찰, 통안증권 입찰, FOMC/금통위, 한국·미국 CPI/PCE/고용지표, 연준/한은 총재 발언)만 요일별({w_days[0]}~{w_days[4]})로 줄바꿈(\\n)해 작성하라.",
        "",
        "[필수 출력 JSON]",
        sample_json,
    ]
    prompt = "\n".join(lines)

    key = os.environ.get("GEMINI_API_KEY", "")
    if not key:
        return build_rich_fallback(bond_news, auction_news, cal_news, kr_rates, us_rates, w_days)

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

    return build_rich_fallback(bond_news, auction_news, cal_news, kr_rates, us_rates, w_days)


def build_html():
    kr, mp_ktb, mp_sp, mp_oth = get_kr_all_data()
    us = get_us_rates()
    bond_news, auction_news, cal_news = get_rss_bundles()
    ai_data = generate_ai_content(bond_news, auction_news, cal_news, kr, us)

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
