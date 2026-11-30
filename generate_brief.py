import os
import re
import json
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


def format_rate(rate, diff_bp):
    if rate is None:
        return "-", "-", "flat"
    r_str = f"{rate:.3f}%"
    if diff_bp is None or abs(diff_bp) < 0.05:
        return r_str, "-", "flat"
    if diff_bp > 0:
        return r_str, f"▲{diff_bp:.1f}bp", "up"
    return r_str, f"▼{abs(diff_bp):.1f}bp", "down"


def format_chg_short(diff_bp):
    if diff_bp is None or abs(diff_bp) < 0.05:
        return "-", "flat"
    if diff_bp > 0:
        return f"▲{diff_bp:.1f}", "up"
    return f"▼{abs(diff_bp):.1f}", "down"


def to_float(val):
    if isinstance(val, (int, float)):
        return float(val)
    if val is None:
        return None
    s = re.sub(r"[^0-9.+-]", "", str(val))
    try:
        return float(s) if s else None
    except ValueError:
        return None


def load_prev_rates(path="prev_rates.json"):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def save_today_rates(curr_dict, path="prev_rates.json"):
    if not curr_dict:
        return
    prev = load_prev_rates(path)
    if prev == curr_dict:
        return
    with open(path, "w", encoding="utf-8") as f:
        json.dump(curr_dict, f, ensure_ascii=False, indent=2)


def fetch_cnbc_us_diff_fallback():
    symbols = {
        "us_2y": "US2Y", "us_3y": "US3Y", "us_5y": "US5Y", "us_10y": "US10Y", "us_30y": "US30Y",
    }
    diffs = {}
    try:
        sym_str = "|".join(symbols.values())
        u1 = "https://quote.cnbc.com/quote-html-webservice/"
        url = (
            f"{u1}restQuote/symbolType/symbol?symbols={sym_str}"
            "&requestMethod=itv&noform=1&partnerId=2&fund=1&exthrs=1&output=json"
        )
        r = requests.get(url, timeout=10).json()
        quotes = r.get("FormattedQuoteResult", {}).get("FormattedQuote", [])
        rev = {v: k for k, v in symbols.items()}
        for q in quotes:
            sym = q.get("symbol", "")
            if sym in rev:
                chg_s = str(q.get("change", "")).replace("%", "").strip()
                if chg_s not in ("", "UNCH", "-"):
                    diffs[rev[sym]] = round(float(chg_s) * 100, 1)
    except Exception:
        pass
    return diffs


def read_infomax_files():
    print("1. Reading 4101 & 6543 Infomax Excel files...", flush=True)
    prev_rates = load_prev_rates()
    today_to_save = {}
    rates_raw = {}
    rates_fmt = {}

    wb1 = openpyxl.load_workbook("4101__채권_종합.xlsx", data_only=True)
    ws1 = wb1["Sheet1"]
    ws1_data = wb1["data"] if "data" in wb1.sheetnames else None

    kr_row_map = {
        "kr_2y": 7, "kr_3y": 8, "kr_5y": 9, "kr_10y": 10, "kr_20y": 11, "kr_30y": 12,
        "msb_91d": 13, "msb_1y": 14, "msb_2y": 15, "msb_3y": 16,
        "kdb_1y": 17, "corp_aa": 18, "cd_91d": 19, "cp_91d": 20, "call_1d": 22,
    }

    for code, r_idx in kr_row_map.items():
        c_val = to_float(ws1.cell(r_idx, 3).value)
        e_val = to_float(ws1.cell(r_idx, 5).value)
        f_val = to_float(ws1.cell(r_idx, 6).value)
        if f_val is None and ws1_data is not None:
            f_val = to_float(ws1_data.cell(r_idx - 3, 30).value)

        if c_val is not None:
            yld = c_val
            if f_val is not None:
                diff_bp = round((c_val - f_val) * 100, 1)
            elif e_val is not None and abs(e_val) < 50:
                diff_bp = round(e_val, 1)
            elif code in prev_rates and prev_rates[code] is not None:
                diff_bp = round((c_val - float(prev_rates[code])) * 100, 1)
            else:
                diff_bp = 0.0
        elif f_val is not None:
            # C열 배열수식 미저장 시 전일 민평(F열)만 표시하고 전일비는 0으로 고정(왜곡 방지)
            yld = f_val
            diff_bp = 0.0
        else:
            yld = None
            diff_bp = 0.0

        # 비정상 전일비(±50bp 초과) 방어
        if abs(diff_bp) > 50:
            diff_bp = 0.0

        if yld is not None:
            today_to_save[code] = round(yld, 4)

        rates_raw[code] = (yld, diff_bp)
        rates_fmt[code] = format_rate(yld, diff_bp)

    excel_events = []
    for r_idx in range(37, 47):
        dt_val = ws1.cell(r_idx, 2).value
        ev_val = ws1.cell(r_idx, 4).value
        if dt_val and ev_val:
            dt_s = str(dt_val).strip()[:16]
            excel_events.append((dt_s, str(ev_val).strip()))

    wb2 = openpyxl.load_workbook("6543__국가별_금리_및_spread.xlsx", data_only=True)
    ws2 = wb2["Sheet1"]

    us_row_map = {
        "us_2y": 14, "us_3y": 15, "us_5y": 16, "us_10y": 18, "us_30y": 20,
    }
    us_diff_fallback = {}
    if not any(k in prev_rates for k in us_row_map):
        us_diff_fallback = fetch_cnbc_us_diff_fallback()

    for code, r_idx in us_row_map.items():
        yld = to_float(ws2.cell(r_idx, 4).value)
        if yld is not None:
            today_to_save[code] = round(yld, 4)
            if code in prev_rates and prev_rates[code] is not None:
                diff_bp = round((yld - float(prev_rates[code])) * 100, 1)
            else:
                diff_bp = us_diff_fallback.get(code, 0.0)
        else:
            diff_bp = 0.0

        if abs(diff_bp) > 50:
            diff_bp = 0.0

        rates_raw[code] = (yld, diff_bp)
        rates_fmt[code] = format_rate(yld, diff_bp)

    save_today_rates(today_to_save)

    # 국고채 요약표 (4열: 구분 | 종목명 | 민평금리 | 전일비 — 상장잔액 및 인포맥스4101 제거)
    ktb_specs = [
        ("2년", "kr_2y", "국고채 2년 지표물"),
        ("3년", "kr_3y", "국고채 3년 지표물"),
        ("5년", "kr_5y", "국고채 5년 지표물"),
        ("10년", "kr_10y", "국고채 10년 지표물"),
        ("20년", "kr_20y", "국고채 20년 지표물"),
        ("30년", "kr_30y", "국고채 30년 지표물"),
    ]
    ktb_rows = []
    for tenor, code, label in ktb_specs:
        yld, diff = rates_raw.get(code, (None, 0.0))
        y_s = f"{yld:.3f}%" if yld is not None else "-"
        c_s, cls = format_chg_short(diff)
        ktb_rows.append(
            f"<tr><td class='grp'>{tenor}</td><td class='name'>{label}</td>"
            f"<td>{y_s}</td><td class='{cls}'>{c_s}</td></tr>"
        )

    def get_y(c):
        return rates_raw.get(c, (None, 0.0))[0]

    spread_specs = [
        ("국고 3년 - 2년", "kr_3y", "kr_2y"),
        ("국고 5년 - 3년", "kr_5y", "kr_3y"),
        ("국고 10년 - 3년", "kr_10y", "kr_3y"),
        ("국고 10년 - 5년", "kr_10y", "kr_5y"),
        ("국고 20년 - 10년", "kr_20y", "kr_10y"),
        ("국고 30년 - 10년", "kr_30y", "kr_10y"),
    ]
    sp_cards = []
    for lbl, c1, c2 in spread_specs:
        y1, y2 = get_y(c1), get_y(c2)
        if y1 is not None and y2 is not None:
            sp = round((y1 - y2) * 100, 1)
            sgn = "+" if sp > 0 else ""
            val_s = f"{sgn}{sp:.1f}bp"
        else:
            val_s = "-"
        sp_cards.append(
            "<div class='spread-card'>"
            f"<div class='spread-label'>{lbl}</div>"
            f"<div class='spread-val'>{val_s}</div></div>"
        )

    # 통안·크레딧 요약표 (위 국고채 표와 완전히 동일한 4열 규격)
    oth_specs = [
        ("통안 1년", "msb_1y", "통안증권 1년물"),
        ("통안 2년", "msb_2y", "통안증권 2년물"),
        ("산금 1년", "kdb_1y", "산업금융채권 1년물"),
        ("회사채 AA-", "corp_aa", "무보증 회사채 (AA-)"),
        ("CD 91일", "cd_91d", "CD 91일 최종호가"),
    ]
    oth_rows = []
    for cat, code, label in oth_specs:
        yld, diff = rates_raw.get(code, (None, 0.0))
        y_s = f"{yld:.3f}%" if yld is not None else "-"
        c_s, cls = format_chg_short(diff)
        oth_rows.append(
            f"<tr><td class='grp'>{cat}</td><td class='name'>{label}</td>"
            f"<td>{y_s}</td><td class='{cls}'>{c_s}</td></tr>"
        )

    return rates_fmt, "\n".join(ktb_rows), "\n".join(sp_cards), "\n".join(oth_rows), excel_events


def fetch_weekly_bond_calendar(excel_events):
    print("2. Building Weekly Bond Calendar...", flush=True)
    monday = now - timedelta(days=now.weekday())
    week_dates = [(monday + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(5)]
    w_days = [f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})" for i in range(5)]
    cal_map = {d: [] for d in week_dates}

    for i, d_str in enumerate(week_dates):
        dt_obj = monday + timedelta(days=i)
        if dt_obj.weekday() == 0:
            cal_map[d_str].append("한국 기재부 국고채 경쟁입찰 / 한은 통안채 입찰")
        elif dt_obj.weekday() == 2:
            cal_map[d_str].append("한국은행 통안증권(91일·1년·2년) 정례 입찰")
        if dt_obj.weekday() == 3 and 8 <= dt_obj.day <= 14:
            cal_map[d_str].append("★ 지급준비금 적립 마감일 (지준일)")

    for dt_s, ev_name in excel_events:
        norm_dt = dt_s[:10].replace(".", "-")
        if norm_dt in cal_map and ev_name not in cal_map[norm_dt]:
            cal_map[norm_dt].append(ev_name)

    try:
        cal_url = "https://nfs.faireconomy.media/ff_calendar_thisweek.json"
        events = requests.get(cal_url, timeout=10).json()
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
            "Interest Rate Decision": "기준금리 결정",
            "ADP Non-Farm Employment Change": "미국 ADP 민간고용",
            "Unemployment Claims": "미국 주간 신규실업수당 청구",
        }
        ccy_kr = {"USD": "미국", "KRW": "한국", "EUR": "유로존", "JPY": "일본", "CNY": "중국"}
        for ev in events:
            ccy = ev.get("country", "")
            impact = ev.get("impact", "")
            date_iso = str(ev.get("date", ""))[:10]
            title = str(ev.get("title", "")).strip()
            if ccy in target_ccy and date_iso in cal_map and impact in ("High", "Medium"):
                ko_title = title
                for en_k, kr_v in t_map.items():
                    if en_k.lower() in title.lower():
                        ko_title = kr_v
                        break
                fc = ev.get("forecast", "")
                fc_txt = f" (예상 {fc})" if fc else ""
                item = f"{ccy_kr.get(ccy, ccy)} {ko_title}{fc_txt}"
                if item not in cal_map[date_iso]:
                    cal_map[date_iso].append(item)
    except Exception as e:
        print("Calendar JSON err:", e, flush=True)

    cal_data = {}
    for i, d_str in enumerate(week_dates):
        cal_data[f"cal_day_{i+1}"] = w_days[i]
        evs = cal_map[d_str]
        cal_data[f"cal_event_{i+1}"] = "\n".join([f"• {e}" for e in evs[:4]]) if evs else "• 주요 채권·거시 일정 없음"
    return cal_data


def clean_html(raw):
    txt = re.sub(r"<[^>]+>", " ", raw or "")
    return re.sub(r"\s+", " ", html_lib.unescape(txt)).strip()


def fetch_rss_list(query, limit=15):
    q = urllib.parse.quote(query)
    url = f"https://news.google.com/rss/search?q={q}&hl=ko&gl=KR&ceid=KR:ko"
    try:
        feed = feedparser.parse(requests.get(url, timeout=12).content)
        out = []
        for e in feed.entries[:limit]:
            t = re.sub(r"\s*-\s*[^-]+$", "", clean_html(getattr(e, "title", ""))).strip()
            s = clean_html(getattr(e, "summary", ""))
            if t:
                out.append((t, s))
        return out
    except Exception:
        return []


def generate_news_and_auction(rates_fmt):
    print("3. Generating Bond News & Auction Section...", flush=True)
    bond_news = fetch_rss_list("국고채 금리 OR 미국채 금리 OR 연준 OR 한국은행 금리 when:1d", limit=18)
    auction_news = fetch_rss_list("국고채 입찰 OR 통안증권 입찰 OR 공사채 발행 OR 회사채 수요예측 when:2d", limit=10)

    def r_txt(k):
        v = rates_fmt.get(k, ("-", "-", "flat"))
        return f"{v[0]}({v[1]})"

    rate_line = (
        f"미국채 2년 {r_txt('us_2y')}, 10년 {r_txt('us_10y')}, 30년 {r_txt('us_30y')} / "
        f"국고채 2년 {r_txt('kr_2y')}, 3년 {r_txt('kr_3y')}, 10년 {r_txt('kr_10y')}, 30년 {r_txt('kr_30y')}, "
        f"통안 1년 {r_txt('msb_1y')}, 통안 2년 {r_txt('msb_2y')}, CD 91일 {r_txt('cd_91d')}"
    )

    def make_fallback():
        if auction_news:
            auc_lines = ["[금일 채권 입찰·발행 동향]"] + [f"• {t}" for t, _ in auction_news[:5]]
            auc_body = "\n".join(auc_lines)
        else:
            auc_body = "[금일 입찰예정]\n금일 공시된 주요 국고채·통안증권 경쟁입찰 특이사항이 없습니다."

        res = {"auction_body": auc_body}
        contexts = [
            f"뉴욕 채권시장에서 미 국채 2년물은 {r_txt('us_2y')}, 10년물은 {r_txt('us_10y')}, 30년물은 {r_txt('us_30y')} 수준을 나타냈습니다.",
            f"국내 채권시장에서 국고채 3년물은 {r_txt('kr_3y')}, 10년물은 {r_txt('kr_10y')}, 30년물은 {r_txt('kr_30y')}에 호가되고 있습니다.",
            f"크레딧 및 단기자금시장에서는 통안 1년 {r_txt('msb_1y')}, 통안 2년 {r_txt('msb_2y')}, 회사채 AA- {r_txt('corp_aa')}, CD 91일 {r_txt('cd_91d')} 흐름 속에 기관별 만기 수급이 엇갈리고 있습니다.",
        ]
        for idx in range(3):
            if idx < len(bond_news):
                t, s = bond_news[idx]
                rel = [x[0] for x in bond_news[idx + 1 : idx + 3]]
                rel_s = f" 아울러 {', '.join(rel)} 등의 재료도 시장에 반영되고 있습니다." if rel else ""
                body = (
                    f"{t}. {s} {contexts[idx]}{rel_s} "
                    "이에 따라 서울 채권시장은 외국인 국채선물 매매 동향과 장단기 스프레드 변동성을 "
                    "주시하며 구간별 저가 매수 유입 여부를 탐색할 전망입니다."
                )
                res[f"news_{idx+1}_title"] = f"{idx+1}. {t}"
                res[f"news_{idx+1}_body"] = body[:420]
            else:
                res[f"news_{idx+1}_title"] = f"{idx+1}. 글로벌 및 국내 채권시장 주요 동향"
                res[f"news_{idx+1}_body"] = contexts[idx]
        res["today_summary"] = (
            f"미 국채 10년물({r_txt('us_10y')}) 움직임과 국고 3년({r_txt('kr_3y')})·"
            f"10년({r_txt('kr_10y')}) 금리 레벨을 반영해 외국인 선물 수급에 연동된 탐색 장세가 예상됩니다."
        )
        return res

    key = os.environ.get("GEMINI_API_KEY", "")
    if not key or not bond_news:
        return make_fallback()

    news_block = "\n".join([f"- {t}: {s[:180]}" for t, s in bond_news[:15]])
    auc_block = "\n".join([f"- {t}" for t, _ in auction_news[:8]])
    sample_json = json.dumps({
        "auction_body": "",
        "news_1_title": "", "news_1_body": "",
        "news_2_title": "", "news_2_body": "",
        "news_3_title": "", "news_3_body": "",
        "today_summary": "",
    })

    prompt = "\n".join([
        "너는 KR투자증권 매크로본부의 수석 채권 애널리스트다.",
        f"오늘 날짜: {now.strftime('%Y-%m-%d')}({w_day})",
        f"인포맥스 확정 금리 데이터: {rate_line}",
        "",
        "[수집된 채권 뉴스]",
        news_block,
        "",
        "[수집된 입찰·발행 뉴스]",
        auc_block or "- 최근 입찰 특이사항 없음",
        "",
        "[작성 규칙]",
        "1. auction_body: 금일 국고채·통안증권 입찰 및 공사채·회사채 발행 동향을 불릿(•)으로 정리하라.",
        "2. news_1_title ~ news_3_title: 채권시장 핵심 재료 3개를 '1. 구체적 제목' 형식으로 작성하라.",
        "3. news_1_body ~ news_3_body: 각 항목당 공백 포함 330~400자(5~6줄)로 깊이 있게 작성하라. ① 원인/지표 수치 ② 연준/한은 정책 함의 ③ 서울 채권시장(외국인 국채선물 수급, 장단기 스프레드, 커브 방향성) 영향을 모두 포함하라.",
        "4. today_summary: 오늘 서울 채권시장 예상 흐름(강세/약세/보합, 커브 스티프닝/플래트닝)을 2~3줄(150자 내외)로 작성하라.",
        "",
        "[출력 JSON]",
        sample_json,
    ])

    client = genai.Client(api_key=key, http_options=types.HttpOptions(timeout=45000))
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
            return json.loads(resp.text)
        except Exception as e:
            print(f"Gemini {model_name} err:", e, flush=True)
            time.sleep(2)

    return make_fallback()


def build_html():
    rates_fmt, mp_ktb, mp_sp, mp_oth, excel_events = read_infomax_files()
    cal_data = fetch_weekly_bond_calendar(excel_events)
    ai_news = generate_news_and_auction(rates_fmt)

    print("4. Writing HTML...", flush=True)
    with open("template.html", "r", encoding="utf-8") as f:
        html = f.read()

    # 요약표 열 규격 완전 통일 (상장잔액/만기 열 제거 및 4열 고정 폭 적용)
    html = re.sub(
        r"<th>\s*상장잔액\s*</th>", "", html
    )
    html = re.sub(
        r"<th>\s*만기\s*</th>", "", html
    )
    html = html.replace(
        "<table class='mp-table'>",
        "<table class='mp-table' style='table-layout:fixed; width:100%;'>"
        "<colgroup><col style='width:18%'><col style='width:42%'><col style='width:20%'><col style='width:20%'></colgroup>"
    )

    reps = {
        "{{cover_date}}": cover_date,
        "{{auction_date}}": auction_date,
        "{{mp_ktb_rows}}": mp_ktb,
        "{{mp_spread_cards}}": mp_sp,
        "{{mp_other_rows}}": mp_oth,
    }
    for k, (r, c, cls) in rates_fmt.items():
        reps[f"{{{{{k}_rate}}}}"] = r
        reps[f"{{{{{k}_chg}}}}"] = c
        reps[f"{{{{{k}_cls}}}}"] = cls

    for k, v in {**cal_data, **ai_news}.items():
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
