import os
import json
import glob
import time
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
    print("1. ECOS...", flush=True)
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
        host = "ecos.bok.or.kr"
        path = f"/api/StatisticSearch/{key}/json/kr/1/100/817Y002/D/{seven_days_ago}/{today_str}"
        url = "https://" + host + path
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
        print("ECOS Error:", e, flush=True)
    return res_map


def get_us_rates():
    print("2. FRED...", flush=True)
    series = {
        "us_2y": "DGS2",
        "us_3y": "DGS3",
        "us_5y": "DGS5",
        "us_10y": "DGS10",
        "us_30y": "DGS30",
    }
    res_map = {k: ("-", "-", "flat") for k in series}
    key = os.environ.get("FRED_API_KEY", "")
    host = "api.stlouisfed.org"
    url = "https://" + host + "/fred/series/observations"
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
                r = requests.get(url, params=params, timeout=15).json()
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
                break
            except Exception as e:
                if attempt == 1:
                    print(f"FRED {sid} Error:", e, flush=True)
                time.sleep(1)
    return res_map


def get_auction_info():
    print("3. Auction...", flush=True)
    key = os.environ.get("DATA_GO_API_KEY1", "")
    if not key:
        return "[금일 입찰예정]\n입찰 공시 내역을 확인 중입니다."
    try:
        host = "apis.data.go.kr"
        path = "/1160100/service/GetBondIssuInfoService/getBondBasiInfo"
        url = "https://" + host + path
        params = {
            "serviceKey": key,
            "numOfRows": 30,
            "pageNo": 1,
            "resultType": "json",
            "basDt": yesterday_str,
        }
        res = requests.get(url, params=params, timeout=10).json()
        body = res.get("response", {}).get("body", {})
        items = body.get("items", {}).get("item", [])
        if isinstance(items, dict):
            items = [items]
        if not items:
            return "[금일 입찰예정]\n금일 예정된 주요 입찰 내역이 없습니다."
        lines = ["[금일 발행·입찰 내역]"]
        for it in items[:5]:
            nm = it.get("isinCdNm", "채권")
            amt = it.get("bondIssuAmt", "-")
            rt = it.get("bondSrfcInrt", "-")
            lines.append(f"*{nm}\n발행액 : {amt}원 / 표면금리 : {rt}%\n")
        return "\n".join(lines)
    except Exception as e:
        print("Auction Error:", e, flush=True)
        return "[금일 입찰예정]\n금일 채권 입찰 내역을 확인 중입니다."


def get_news_headlines():
    print("4. RSS...", flush=True)
    try:
        q = urllib.parse.quote("국고채 OR 연준 OR 금리 OR FOMC OR 한은 when:1d")
        host = "news.google.com"
        url = "https://" + host + f"/rss/search?q={q}&hl=ko&gl=KR&ceid=KR:ko"
        resp = requests.get(url, timeout=10)
        feed = feedparser.parse(resp.content)
        entries = feed.entries[:10]
        if not entries:
            return "- 글로벌 채권시장 및 연준 통화정책 동향"
        return "\n".join([f"- {e.title}" for e in entries])
    except Exception as e:
        print("RSS Error:", e, flush=True)
        return "- 글로벌 채권시장 및 연준 통화정책 동향"


def generate_ai_content(news_text):
    print("5. Gemini...", flush=True)
    monday = now - timedelta(days=now.weekday())
    w_days = []
    for i in range(5):
        d_num = (monday + timedelta(days=i)).day
        w_days.append(f"{d_num}({weekdays_kr[i]})")

    fallback = {
        "news_1_title": "1. 글로벌 국채 금리 및 연준 통화정책 동향",
        "news_1_body": "간밤 미국채 시장은 주요 경제지표와 연준 위원들의 발언을 소화하며 변동성을 보였습니다. 금일 서울 채권시장은 대외 금리 흐름과 외국인 국채선물 수급에 연동된 장세가 예상됩니다.",
        "news_2_title": "2. 국내 통화정책 및 수급 여건 점검",
        "news_2_body": "한국은행의 통화정책 스탠스와 단기 자금시장 유동성 흐름이 주목받고 있습니다. 기관별 만기 구간 매수세 유입 여부에 따라 커브 방향성이 결정될 전망입니다.",
        "news_3_title": "3. 크레딧 및 특수채 발행 시장 동향",
        "news_3_body": "공사채 및 은행채 발행 물량 소화 여부가 크레딧 스프레드에 영향을 미치고 있습니다. 우량물 중심의 선별적 수요가 이어지는 가운데 발행 금리 수준에 관심이 집중됩니다.",
        "today_summary": "대외 금리 변동성과 외국인 선물 수급을 주시하며 보합권 내 탐색 장세가 예상됩니다.",
        "cal_event_1": "국내외 주요 경제지표 점검",
        "cal_event_2": "주요국 제조업·서비스업 지표",
        "cal_event_3": "중앙은행 통화정책 관련 일정",
        "cal_event_4": "미국 주간 고용·물가 지표",
        "cal_event_5": "주간 수급 및 지표 마감 점검",
    }
    for i in range(5):
        fallback[f"cal_day_{i+1}"] = w_days[i]

    try:
        key = os.environ.get("GEMINI_API_KEY", "")
        client = genai.Client(
            api_key=key,
            http_options=types.HttpOptions(timeout=60000),
        )

        schema_keys = [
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
            "아래 뉴스 헤드라인을 참고해 기관 펀드매니저용 시황을 JSON 형식으로 작성하라.",
            "",
            "[뉴스 헤드라인]",
            news_text,
            "",
            "[작성 조건]",
            "- news_1_title ~ news_3_title: 핵심 테마 3개를 선정해 '1. 제목' 형식으로 작성.",
            "- news_1_body ~ news_3_body: 각 테마별 핵심 배경, 수치, 서울 채권시장 영향을 3~4줄(200~250자)로 간결하게 작성.",
            "- today_summary: 오늘 서울 채권시장 예상 흐름을 2줄(120자 내외)로 요약.",
            f"- cal_event_1 ~ cal_event_5: 금주 월({w_days[0]})~금({w_days[4]}) 한국·미국·중국·일본 주요 경제지표 일정을 줄바꿈으로 구분해 작성.",
            "",
            "[필수 JSON 키]",
            sample_json,
        ]
        prompt = "\n".join(lines)

        resp = client.models.generate_content(
            model="gemini-3.8-flash",
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json"
            ),
        )
        data = json.loads(resp.text)
        for i in range(5):
            data[f"cal_day_{i+1}"] = w_days[i]
        return data
    except Exception as e:
        print("Gemini Error (using fallback):", e, flush=True)
        return fallback


def parse_minpyeong_excel():
    print("6. Excel...", flush=True)
    files = sorted(glob.glob("KiDB민평표_*.xlsx"), reverse=True)
    if not files:
        msg = "금일 업로드된 민평표 엑셀 데이터가 없습니다."
        empty_row = f"<tr><td colspan='5'>{msg}</td></tr>"
        return empty_row, "", "<tr><td colspan='5'>-</td></tr>"
    try:
        wb = openpyxl.load_workbook(files[0], data_only=True)
        ws = wb["민평표"]

        ktb_list = [
            ("2년", 7),
            ("3년", 12),
            ("5년", 19),
            ("10년", 29),
            ("20년", 56),
            ("30년", 72),
            ("50년", 90),
        ]
        ktb_html = []
        for tenor, r in ktb_list:
            nm = ws.cell(r, 2).value or "-"
            yld = ws.cell(r, 6).value
            chg = ws.cell(r, 7).value
            bal = ws.cell(r, 8).value
            y_s = f"{float(yld):.3f}%" if isinstance(yld, (int, float)) else "-"
            c_s, cls = format_chg_only(chg)
            b_s = f"{int(round(float(bal))):,}" if isinstance(bal, (int, float)) else "-"
            row = f"<tr><td class='grp'>{tenor}</td><td class='name'>{nm}</td><td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{b_s}</td></tr>"
            ktb_html.append(row)

        def get_y(r):
            v = ws.cell(r, 6).value
            return float(v) if isinstance(v, (int, float)) else 0.0

        spreads = [
            ("국고 3년 - 2년", round((get_y(12) - get_y(7)) * 100, 1)),
            ("국고 5년 - 3년", round((get_y(19) - get_y(12)) * 100, 1)),
            ("국고 10년 - 3년", round((get_y(29) - get_y(12)) * 100, 1)),
            ("국고 10년 - 5년", round((get_y(29) - get_y(19)) * 100, 1)),
            ("국고 20년 - 10년", round((get_y(56) - get_y(29)) * 100, 1)),
            ("국고 30년 - 10년", round((get_y(72) - get_y(29)) * 100, 1)),
        ]
        sp_html = []
        for lbl, sp in spreads:
            sgn = "+" if sp > 0 else ""
            card = f"<div class='spread-card'><div class='spread-label'>{lbl}</div><div class='spread-val'>{sgn}{sp:.1f}bp</div></div>"
            sp_html.append(card)

        others = [
            ("통안 2년", 13, 13),
            ("통안 1년", 17, 13),
            ("외평채", 49, 13),
            ("국민주택", 98, 2),
            ("지역개발", 107, 2),
        ]
        oth_html = []
        for cat, r, sc in others:
            nm = ws.cell(r, sc).value or "-"
            mat = str(ws.cell(r, sc + 2).value or "-")[2:10]
            yld = ws.cell(r, sc + 4).value
            chg = ws.cell(r, sc + 5).value
            y_s = f"{float(yld):.3f}%" if isinstance(yld, (int, float)) else "-"
            c_s, cls = format_chg_only(chg)
            row = f"<tr><td class='grp'>{cat}</td><td class='name'>{nm}</td><td>{y_s}</td><td class='{cls}'>{c_s}</td><td>{mat}</td></tr>"
            oth_html.append(row)

        return "\n".join(ktb_html), "\n".join(sp_html), "\n".join(oth_html)
    except Exception as e:
        print("Excel Error:", e, flush=True)
        err_msg = "민평표 파싱 중 오류가 발생했습니다."
        err_row = f"<tr><td colspan='5'>{err_msg}</td></tr>"
        return err_row, "", "<tr><td colspan='5'>-</td></tr>"


def build_html():
    kr = get_kr_rates()
    us = get_us_rates()
    auction_body = get_auction_info()
    news_text = get_news_headlines()
    ai_data = generate_ai_content(news_text)
    mp_ktb, mp_sp, mp_oth = parse_minpyeong_excel()

    print("7. Writing HTML...", flush=True)
    with open("template.html", "r", encoding="utf-8") as f:
        html = f.read()

    reps = {
        "{{cover_date}}": cover_date,
        "{{auction_date}}": auction_date,
        "{{auction_body}}": auction_body,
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
