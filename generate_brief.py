import os
import re
import json
import time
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
        "Chrome/124.0.0.0 Safari/537.36"
    ),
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


def fetch_naver_marketindex():
    """네이버 금융 시장지표(해외 IP 개방)에서 한국 금리 일별 종가·전일비 수집"""
    print("1-1. Fetching Naver Market Index...", flush=True)
    codes = {
        "ktb_1y": "IRR_GOVT01Y",
        "ktb_2y": "IRR_GOVT02Y",
        "ktb_3y": "IRR_GOVT03Y",
        "ktb_5y": "IRR_GOVT05Y",
        "ktb_10y": "IRR_GOVT10Y",
        "ktb_20y": "IRR_GOVT20Y",
        "ktb_30y": "IRR_GOVT30Y",
        "msb_1y": "IRR_MSB01Y",
        "msb_2y": "IRR_MSB02Y",
        "corp_aa": "IRR_CORP03Y",
        "corp_bbb": "IRR_CORP03Y_BBB",
        "cd_91d": "IRR_CD91",
        "cp_91d": "IRR_CP91",
    }
    res = {}
    base = "https://finance.naver.com/marketindex/interestDailyQuote.naver"
    for k, cd in codes.items():
        try:
            url = f"{base}?marketindexCd={cd}&page=1"
            r = requests.get(url, headers=HEADERS, timeout=10)
            nums = re.findall(r"<td>([0-9]+\.[0-9]+)</td>", r.text)
            if len(nums) >= 2:
                c, p = float(nums[0]), float(nums[1])
                res[k] = (c, round((c - p) * 100, 1))
            elif len(nums) == 1:
                res[k] = (float(nums[0]), 0.0)
        except Exception as e:
            print(f"Naver {cd} err:", e, flush=True)
    print(f"Naver loaded: {len(res)} items", flush=True)
    return res


def fetch_tradingeconomics_kr():
    """TradingEconomics 글로벌 서버(해외 IP 차단 없음)에서 한국 국채 수익률 곡선 보완 수집"""
    print("1-2. Fetching TradingEconomics KR Yields...", flush=True)
    res = {}
    try:
        url = "https://tradingeconomics.com/south-korea/government-bond-yield"
        r = requests.get(url, headers=HEADERS, timeout=12)
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", r.text, re.S)
        tenor_map = {
            "South Korea 1Y": "ktb_1y",
            "South Korea 2Y": "ktb_2y",
            "South Korea 3Y": "ktb_3y",
            "South Korea 5Y": "ktb_5y",
            "South Korea 10Y": "ktb_10y",
            "South Korea 20Y": "ktb_20y",
            "South Korea 30Y": "ktb_30y",
        }
        for row in rows:
            for label, key in tenor_map.items():
                if label in row:
                    tds = re.findall(r"<td[^>]*>(.*?)</td>", row, re.S)
                    clean = [re.sub(r"<[^>]+>", "", td).strip() for td in tds]
                    nums = []
                    for c in clean:
                        m = re.match(r"^([+-]?[0-9]+\.[0-9]+)$", c)
                        if m:
                            nums.append(float(m.group(1)))
                    if len(nums) >= 2:
                        # nums[0]: 현재 수익률(%), nums[1]: 일간 변동(%p -> bp 변환)
                        res[key] = (nums[0], round(nums[1] * 100, 1))
                    elif len(nums) == 1:
                        res[key] = (nums[0], 0.0)
    except Exception as e:
        print("TE KR err:", e, flush=True)
    print(f"TE loaded: {len(res)} items", flush=True)
    return res


def get_kr_all_data():
    naver_data = fetch_naver_marketindex()
    te_data = fetch_tradingeconomics_kr()

    # 네이버 금융 우선, 누락된 만기(예: 2년·20년·30년)는 TradingEconomics로 빈틈없이 채움
    raw = {**te_data, **naver_data}

    summary_keys = {
        "kr_2y": "ktb_2y",
        "kr_3y": "ktb_3y",
        "kr_5y": "ktb_5y",
        "kr_10y": "ktb_10y",
        "kr_30y": "ktb_30y",
        "msb_1y": "msb_1y",
        "msb_2y": "msb_2y",
        "cd_91d": "cd_91d",
    }
    kr_rates = {}
    for out_k, src_k in summary_keys.items():
        if src_k in raw:
            kr_rates[out_k] = format_rate(raw[src_k][0], raw[src_k][1])
        else:
            kr_rates[out_k] = ("-", "-", "flat")

    # 하단 '전일 민평 요약표 (KR투자증권 버전)'
    ktb_rows_spec = [
        ("1년", "국고채 1년 지표물", "ktb_1y", "12개월"),
        ("2년", "국고채 2년 지표물", "ktb_2y", "24개월"),
        ("3년", "국고채 3년 지표물", "ktb_3y", "36개월"),
        ("5년", "국고채 5년 지표물", "ktb_5y", "60개월"),
        ("10년", "국고채 10년 지표물", "ktb_10y", "120개월"),
        ("20년", "국고채 20년 지표물", "ktb_20y", "240개월"),
        ("30년", "국고채 30년 지표물", "ktb_30y", "360개월"),
    ]
    ktb_html = []
    for tenor, label, key, dur in ktb_rows_spec:
        if key in raw:
            yld, diff = raw[key]
            y_s = f"{yld:.3f}%"
            c_s, cls = format_chg_short(diff)
        else:
            y_s, c_s, cls = "-", "-", "flat"
        row = (
            f"<tr><td class='grp'>{tenor}</td>"
            f"<td class='name'>{label}</td>"
            f"<td>{y_s}</td>"
            f"<td class='{cls}'>{c_s}</td>"
            f"<td>{dur}</td></tr>"
        )
        ktb_html.append(row)

    def get_v(k):
        return raw[k][0] if k in raw else None

    spread_pairs = [
        ("국고 3년 - 2년", "ktb_3y", "ktb_2y"),
        ("국고 5년 - 3년", "ktb_5y", "ktb_3y"),
        ("국고 10년 - 3년", "ktb_10y", "ktb_3y"),
        ("국고 10년 - 5년", "ktb_10y", "ktb_5y"),
        ("국고 20년 - 10년", "ktb_20y", "ktb_10y"),
        ("국고 30년 - 10년", "ktb_30y", "ktb_10y"),
    ]
    sp_html = []
    for lbl, k1, k2 in spread_pairs:
        v1, v2 = get_v(k1), get_v(k2)
        if v1 is not None and v2 is not None:
            sp = round((v1 - v2) * 100, 1)
            sgn = "+" if sp > 0 else ""
            val_str = f"{sgn}{sp:.1f}bp"
        else:
            val_str = "-"
        card = (
            "<div class='spread-card'>"
            f"<div class='spread-label'>{lbl}</div>"
            f"<div class='spread-val'>{val_str}</div>"
            "</div>"
        )
        sp_html.append(card)

    other_spec = [
        ("통안 1년", "통화안정증권 1년물", "msb_1y", "1년"),
        ("통안 2년", "통화안정증권 2년물", "msb_2y", "2년"),
        ("회사채 AA-", "무보증 회사채 (AA-)", "corp_aa", "3년"),
        ("회사채 BBB-", "무보증 회사채 (BBB-)", "corp_bbb", "3년"),
        ("CD 91일", "양도성예금증서 91일", "cd_91d", "91일"),
    ]
    oth_html = []
    for cat, nm, key, mat in other_spec:
        if key in raw:
            yld, diff = raw[key]
            y_s = f"{yld:.3f}%"
            c_s, cls = format_chg_short(diff)
        else:
            y_s, c_s, cls = "-", "-", "flat"
        row = (
            f"<tr><td class='grp'>{cat}</td>"
            f"<td class='name'>{nm}</td>"
            f"<td>{y_s}</td>"
            f"<td class='{cls}'>{c_s}</td>"
            f"<td>{mat}</td></tr>"
        )
        oth_html.append(row)

    return kr_rates, "\n".join(ktb_html), "\n".join(sp_html), "\n".join(oth_html)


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
    url = "https://api.stlouisfed.org/fred/series/observations"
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
                valid = [
                    float(o["value"])
                    for o in obs
                    if o.get("value") not in (".", None, "")
                ]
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


def get_news_and_auction():
    print("3. Fetching Bond News & Auction RSS...", flush=True)
    news_items = []
    auction_items = []
    try:
        q1 = urllib.parse.quote("국고채 OR 미국채 OR 연준 OR 금리 OR 한은 OR FOMC when:1d")
        u1 = f"https://news.google.com/rss/search?q={q1}&hl=ko&gl=KR&ceid=KR:ko"
        f1 = feedparser.parse(requests.get(u1, timeout=10).content)
        news_items = [e.title for e in f1.entries[:15]]
    except Exception as e:
        print("News RSS Error:", e, flush=True)

    try:
        q2 = urllib.parse.quote("국고채 입찰 OR 통안증권 입찰 OR 공사채 발행 OR 회사채 수요예측 when:2d")
        u2 = f"https://news.google.com/rss/search?q={q2}&hl=ko&gl=KR&ceid=KR:ko"
        f2 = feedparser.parse(requests.get(u2, timeout=10).content)
        auction_items = [e.title for e in f2.entries[:10]]
    except Exception as e:
        print("Auction RSS Error:", e, flush=True)

    news_str = "\n".join([f"- {t}" for t in news_items]) or "- 간밤 미 국채 금리 및 연준 통화정책 동향"
    auc_str = "\n".join([f"- {t}" for t in auction_items]) or "- 최근 채권 발행 및 입찰 일정 확인"
    return news_str, auc_str


def generate_ai_content(news_text, auc_text, kr_rates, us_rates):
    print("4. Calling Gemini with Real-time Search Grounding...", flush=True)
    monday = now - timedelta(days=now.weekday())
    w_days = [f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})" for i in range(5)]

    rate_summary = (
        f"미국채 2년 {us_rates['us_2y'][0]}({us_rates['us_2y'][1]}), "
        f"10년 {us_rates['us_10y'][0]}({us_rates['us_10y'][1]}), "
        f"30년 {us_rates['us_30y'][0]}({us_rates['us_30y'][1]}) / "
        f"국고채 3년 {kr_rates['kr_3y'][0]}({kr_rates['kr_3y'][1]}), "
        f"10년 {kr_rates['kr_10y'][0]}({kr_rates['kr_10y'][1]}), "
        f"CD 91일 {kr_rates['cd_91d'][0]}"
    )

    key = os.environ.get("GEMINI_API_KEY", "")
    client = genai.Client(api_key=key)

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
        f"수집된 금리 현황: {rate_summary}",
        "",
        "[밤사이 채권·매크로 뉴스 헤드라인]",
        news_text,
        "",
        "[입찰·발행 뉴스 헤드라인]",
        auc_text,
        "",
        "[작성 지침 - 반드시 구글 검색 도구로 오늘/간밤 실제 시장 팩트를 검증하여 작성할 것]",
        "1. 추상적이거나 교과서적인 일반론을 절대 쓰지 말고, 실제 수치(금리, 경제지표 예상치/발표치, 유가, 환율, 입찰 규모)와 고유명사를 넣어 기관 펀드매니저용 모닝 브리프를 작성하라.",
        "2. auction_body: 오늘({now.strftime('%Y-%m-%d')}) 예정된 기획재정부 국고채 경쟁입찰, 한국은행 통안증권 입찰, 또는 주요 공사채·은행채·회사채 수요예측/발행 일정을 검색해 구체적 종목·만기·규모를 정리하라.",
        "3. news_1_title ~ news_3_title: 간밤 뉴욕 채권시장 및 서울 채권시장의 핵심 재료 3가지를 '1. 구체적 제목' 형식으로 작성하라.",
        "4. news_1_body ~ news_3_body: 각 이슈의 실제 배경, 수치 변화, 서울 채권시장(국채선물 수급 및 수익률곡선)에 미치는 영향을 전문 애널리스트 톤으로 4~5줄(260~320자) 상세히 작성하라.",
        "5. today_summary: 오늘 서울 채권시장의 예상 흐름(강세/약세/보합 및 커브 방향성)을 2~3줄(140자 내외)로 명확히 제시하라.",
        f"6. cal_event_1 ~ cal_event_5: 이번 주 월({w_days[0]})~금({w_days[4]})에 실제로 예정된 한국·미국·유로존·중국·일본의 핵심 경제지표 발표 및 중앙은행 일정을 검색하여 줄바꿈(\\n)으로 구분해 정확히 기입하라.",
        "",
        "[필수 출력 JSON 형식 - 마크다운 코드블록 없이 순수 JSON 객체만 출력]",
        sample_json,
    ]
    prompt = "\n".join(lines)

    resp = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
        config=types.GenerateContentConfig(
            tools=[{"google_search": {}}],
            temperature=0.2,
        ),
    )

    raw_text = resp.text.strip()
    m = re.search(r"\{.*\}", raw_text, re.S)
    if not m:
        raise ValueError("JSON not found in Gemini response")
    data = json.loads(m.group(0))
    for i in range(5):
        data[f"cal_day_{i+1}"] = w_days[i]
    return data


def build_html():
    kr, mp_ktb, mp_sp, mp_oth = get_kr_all_data()
    us = get_us_rates()
    news_text, auc_text = get_news_and_auction()
    ai_data = generate_ai_content(news_text, auc_text, kr, us)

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
