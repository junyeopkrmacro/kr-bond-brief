import os
import json
import glob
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
    print("2. FRED...", flush=True)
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
        host = "api.stlouisfed.org"
        url = "https://" + host + "/fred/series/observations"
        for k, sid in series.items():
            params = {
                "series_id": sid,
                "api_key": key,
                "file_type": "json",
                "sort_order": "desc",
                "limit": 5,
            }
            r = requests.get(url, params=params, timeout=6).json()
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
        res = requests.get(url, params=params, timeout=5).json()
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
        resp = requests.get(url, timeout=6)
        feed = feedparser.parse(resp.content)
        entries = feed.entries[:15]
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

    key = os.environ.get("GEMINI_API_KEY", "")
    client = genai.Client(
        api_key=key,
        http_options=types.HttpOptions(timeout=20000),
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
        "- news_1_body ~ news_3_body: 각 테마별 핵심 배경, 수치, 서울 채권시장 영향을 4~5줄(280~320자)로 작성.",
        "- today_summary: 오늘 서울 채권시장 예상 흐름을 2~3줄(140자 내외)로 요약.",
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
