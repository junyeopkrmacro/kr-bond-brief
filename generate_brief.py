import os
import re
import json
import time
import html as html_lib
import urllib.parse
import xml.etree.ElementTree as ET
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


def fetch_us_treasury_official():
    """미 재무부 공식 XML 수익률 곡선 피드 (GitHub Actions에서 100% 접속 보장)"""
    res = {}
    ym = now.strftime("%Y%m")
    url = (
        "https://home.treasury.gov/resource-center/data-chart-center/interest-rates/"
        f"pages/xml?data=daily_treasury_yield_curve&field_tdr_date_value_month={ym}"
    )
    try:
        resp = requests.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        root = ET.fromstring(resp.content)
        entries = root.findall(".//{http://www.w3.org/2005/Atom}entry")
        if not entries:
            prev_ym = (now.replace(day=1) - timedelta(days=1)).strftime("%Y%m")
            url2 = (
                "https://home.treasury.gov/resource-center/data-chart-center/interest-rates/"
                f"pages/xml?data=daily_treasury_yield_curve&field_tdr_date_value_month={prev_ym}"
            )
            resp = requests.get(url2, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
            root = ET.fromstring(resp.content)
            entries = root.findall(".//{http://www.w3.org/2005/Atom}entry")

        tag_map = {
            "BC_2YEAR": "us_2y",
            "BC_3YEAR": "us_3y",
            "BC_5YEAR": "us_5y",
            "BC_10YEAR": "us_10y",
            "BC_30YEAR": "us_30y",
        }
        rows = []
        for ent in entries:
            d_row = {}
            for elem in ent.iter():
                local = elem.tag.split("}")[-1]
                if local in tag_map and elem.text:
                    try:
                        d_row[tag_map[local]] = float(elem.text.strip())
                    except ValueError:
                        pass
            if d_row:
                rows.append(d_row)

        if rows:
            latest = rows[-1]
            prev = rows[-2] if len(rows) >= 2 else {}
            for k, yld in latest.items():
                diff_bp = round((yld - prev[k]) * 100, 1) if k in prev else 0.0
                res[k] = (yld, diff_bp)
    except Exception as e:
        print("US Treasury XML err:", e, flush=True)
    return res


def read_infomax_files():
    print("1. Reading 채권시장종합.xlsx & 6543...", flush=True)
    prev_rates = load_prev_rates()
    today_to_save = {}
    rates_raw = {}
    rates_fmt = {}

    wb = openpyxl.load_workbook("채권시장종합.xlsx", data_only=True)
    ws = wb["채권시장종합"]

    # 좌측 한국 최종호가수익률 (Rows 7~17: F열 구분, G열 금리, H열 전일대비bp)
    kr_row_map = {
        "kr_1y": 7,
        "kr_2y": 8,
        "kr_3y": 9,
        "kr_5y": 10,
        "kr_10y": 11,
        "kr_20y": 12,
        "kr_30y": 13,
        "kdb_1y": 14,
        "corp_aa": 15,
        "cd_91d": 16,
        "cp_91d": 17,
    }

    for code, r_idx in kr_row_map.items():
        yld = to_float(ws.cell(r_idx, 7).value)
        diff = to_float(ws.cell(r_idx, 8).value)
        diff_bp = round(diff, 1) if diff is not None else 0.0
        if abs(diff_bp) > 50:
            diff_bp = 0.0
        if yld is not None:
            today_to_save[code] = round(yld, 4)
        rates_raw[code] = (yld, diff_bp)
        rates_fmt[code] = format_rate(yld, diff_bp)

    # 우측 국가별 금리 비교표에서 US10Y 탐색
    us10_excel = None
    for r_idx in range(7, 25):
        ticker = str(ws.cell(r_idx, 13).value or "").strip()
        if ticker == "US10Y":
            y_u = to_float(ws.cell(r_idx, 16).value)
            d_u = to_float(ws.cell(r_idx, 17).value)
            if y_u is not None:
                us10_excel = (round(y_u, 3), round(d_u, 1) if d_u is not None else 0.0)
            break

    # 6543__국가별_금리_및_spread.xlsx 읽기 (미국 2Y, 3Y, 5Y, 10Y, 30Y)
    us_from_6543 = {}
    if os.path.exists("6543__국가별_금리_및_spread.xlsx"):
        try:
            wb2 = openpyxl.load_workbook("6543__국가별_금리_및_spread.xlsx", data_only=True)
            ws2 = wb2["Sheet1"]
            for code, r_idx in [("us_2y", 14), ("us_3y", 15), ("us_5y", 16), ("us_10y", 18), ("us_30y", 20)]:
                y2 = to_float(ws2.cell(r_idx, 4).value)
                # E열 또는 F열 대비가 있으면 우선 확인
                d_cell = to_float(ws2.cell(r_idx, 5).value)
                if y2 is not None:
                    if d_cell is not None and abs(d_cell) < 50:
                        d2 = round(d_cell, 1)
                    elif code in prev_rates and prev_rates[code] is not None:
                        d2 = round((y2 - float(prev_rates[code])) * 100, 1)
                    else:
                        d2 = None
                    us_from_6543[code] = (y2, d2)
        except Exception as e:
            print("6543 read err:", e, flush=True)

    ust_official = fetch_us_treasury_official()

    for code in ["us_2y", "us_3y", "us_5y", "us_10y", "us_30y"]:
        if code in us_from_6543:
            yld, d_6543 = us_from_6543[code]
            if d_6543 is not None:
                diff_bp = d_6543
            elif code == "us_10y" and us10_excel is not None:
                diff_bp = us10_excel[1]
            else:
                diff_bp = ust_official.get(code, (None, 0.0))[1]
        elif code == "us_10y" and us10_excel is not None:
            yld, diff_bp = us10_excel
        elif code in ust_official:
            yld, diff_bp = ust_official[code]
        else:
            yld, diff_bp = None, 0.0

        if abs(diff_bp) > 50:
            diff_bp = 0.0
        if yld is not None:
            today_to_save[code] = round(yld, 4)
        rates_raw[code] = (yld, diff_bp)
        rates_fmt[code] = format_rate(yld, diff_bp)

    save_today_rates(today_to_save)

    # 국고채 요약표 (4열: 구분 | 종목명 | 민평금리 | 전일비)
    ktb_specs = [
        ("1년", "kr_1y", "국고채 1년 지표물"),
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

    # 통안 1년·2년 삭제 -> 산금 1년 · 회사채 AA- · CD 91일 · CP 91일 (동일 4열 규격)
    oth_specs = [
        ("산금 1년", "kdb_1y", "산업금융채권 1년물"),
        ("회사채 AA-", "corp_aa", "무보증 회사채 (AA-)"),
        ("CD 91일", "cd_91d", "CD 91일 최종호가"),
        ("CP 91일", "cp_91d", "CP 91일 최종호가"),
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

    return rates_fmt, "\n".join(ktb_rows), "\n".join(sp_cards), "\n".join(oth_rows)


def fetch_weekly_bond_calendar():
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
        f"산금 1년 {r_txt('kdb_1y')}, 회사채 AA- {r_txt('corp_aa')}, CD 91일 {r_txt('cd_91d')}"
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
            f"크레딧 및 단기자금시장에서는 산금 1년 {r_txt('kdb_1y')}, 회사채 AA- {r_txt('corp_aa')}, CD 91일 {r_txt('cd_91d')}, CP 91일 {r_txt('cp_91d')} 흐름 속에 기관별 만기 수급이 엇갈리고 있습니다.",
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
    rates_fmt, mp_ktb, mp_sp, mp_oth = read_infomax_files()
    cal_data = fetch_weekly_bond_calendar()
    ai_news = generate_news_and_auction(rates_fmt)

    print("4. Writing HTML...", flush=True)
    with open("template.html", "r", encoding="utf-8") as f:
        html = f.read()

    # 요약표 열 규격 완전 통일 (상장잔액/만기 열 제거 + 위아래 표 동일한 4열 고정 비율)
    html = re.sub(r"<th[^>]*>\s*상장잔액\s*</th>", "", html)
    html = re.sub(r"<th[^>]*>\s*만기\s*</th>", "", html)
    html = re.sub(
        r"<table([^>]*class=['\"][^'\"]*mp-table[^'\"]*['\"][^>]*)>",
        r"<table\1 style='table-layout:fixed; width:100%;'>"
        r"<colgroup><col style='width:20%'><col style='width:40%'><col style='width:20%'><col style='width:20%'></colgroup>",
        html,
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
