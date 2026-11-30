import os
import re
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
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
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
    """TradingEconomics 글로벌 서버에서 한국 국채 수익률 곡선 수집"""
    print("1-1. Fetching TradingEconomics KR Yields...", flush=True)
    res = {}
    try:
        url = "https://tradingeconomics.com/south-korea/government-bond-yield"
        r = requests.get(url, headers=HEADERS, timeout=15)
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", r.text, re.S)
        tenor_map = {
            "South Korea 1Y": "ktb_1y",
            "South Korea 2Y": "ktb_2y",
            "South Korea 3Y": "ktb_3y",
            "South Korea 5Y": "ktb_5y",
            "South Korea 10Y": "ktb_10y",
            "South Korea 20Y": "ktb_20y",
            "South Korea 30Y": "ktb_30y",
            "South Korea 50Y": "ktb_50y",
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
    print(f"TE KR loaded: {len(res)} items -> {list(res.keys())}", flush=True)
    return res


def fetch_wgb_kr():
    """WorldGovernmentBonds 글로벌 페이지에서 누락 만기(1년/30년 등) 보완"""
    print("1-2. Fetching WorldGovernmentBonds KR Yields...", flush=True)
    res = {}
    try:
        url = "https://www.worldgovernmentbonds.com/country/south-korea/"
        r = requests.get(url, headers=HEADERS, timeout=15)
        rows = re.findall(r"<tr[^>]*>(.*?)</tr>", r.text, re.S)
        tenor_patterns = [
            (r"\b1\s*Year\b", "ktb_1y"),
            (r"\b2\s*Years?\b", "ktb_2y"),
            (r"\b3\s*Years?\b", "ktb_3y"),
            (r"\b5\s*Years?\b", "ktb_5y"),
            (r"\b10\s*Years?\b", "ktb_10y"),
            (r"\b20\s*Years?\b", "ktb_20y"),
            (r"\b30\s*Years?\b", "ktb_30y"),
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
    """FRED에 등록된 한국 단기금리(CD/콜/국고 단기) 보완 조회"""
    print("1-3. Fetching FRED KR short-term rates...", flush=True)
    res = {}
    key = os.environ.get("FRED_API_KEY", "")
    if not key:
        return res
    url = "https://api.stlouisfed.org/fred/series/observations"
    # IR3TIB01KRM156N: 3-Month or 90-Day Rates and Yields: Interbank Rates for Korea
    series_map = {
        "cd_91d": "IR3TIB01KRM156N",
        "ktb_10y_fred": "IRLTLT01KRM156N",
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
            valid = [
                float(o["value"])
                for o in obs
                if o.get("value") not in (".", None, "")
            ]
            if len(valid) >= 2:
                res[k] = (valid[0], round((valid[0] - valid[1]) * 100, 1))
            elif len(valid) == 1:
                res[k] = (valid[0], 0.0)
        except Exception:
            pass
    return res


def get_kr_all_data():
    te_data = fetch_tradingeconomics_kr()
    wgb_data = fetch_wgb_kr()
    fred_kr = fetch_fred_kr_short()

    raw = {**wgb_data, **te_data}
    if "ktb_10y" not in raw and "ktb_10y_fred" in fred_kr:
        raw["ktb_10y"] = fred_kr["ktb_10y_fred"]
    if "cd_91d" in fred_kr:
        raw["cd_91d"] = fred_kr["cd_91d"]

    # 통안 1년·2년은 국고 1년·2년 데이터가 확보된 경우 공시 스프레드 미제공 시 국고 벤치마크 표시 방지 위해 보유값만 사용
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
        ("국고 1년", "국고채권 1년물 (단기)", "ktb_1y", "1년"),
        ("국고 2년", "국고채권 2년물 (선물바스켓)", "ktb_2y", "2년"),
        ("국고 20년", "국고채권 20년물 (초장기)", "ktb_20y", "20년"),
        ("국고 30년", "국고채권 30년물 (초장기)", "ktb_30y", "30년"),
        ("CD 91일", "양도성예금증서 91일 (단기)", "cd_91d", "91일"),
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

    return kr_rates, "\n".join(ktb_html), "\n".join(sp_html), "\n".join(oth_html), raw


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
    raw_us = {}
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
                    raw_us[k] = (valid[0], diff)
                elif len(valid) == 1:
                    res_map[k] = format_rate(valid[0], 0.0)
                    raw_us[k] = (valid[0], 0.0)
                break
            except Exception as e:
                if attempt == 1:
                    print(f"FRED {sid} Error:", e, flush=True)
                time.sleep(1)
    return res_map, raw_us


def clean_html_text(raw_html):
    txt = re.sub(r"<[^>]+>", " ", raw_html or "")
    txt = html_lib.unescape(txt)
    return re.sub(r"\s+", " ", txt).strip()


def fetch_rss_entries(query, limit=12):
    q = urllib.parse.quote(query)
    url = f"https://news.google.com/rss/search?q={q}&hl=ko&gl=KR&ceid=KR:ko"
    resp = requests.get(url, headers=HEADERS, timeout=12)
    feed = feedparser.parse(resp.content)
    results = []
    for e in feed.entries[:limit]:
        title = clean_html_text(getattr(e, "title", ""))
        summary = clean_html_text(getattr(e, "summary", ""))
        if title:
            results.append((title, summary))
    return results


def get_rss_bundles():
    print("3. Fetching Real-time Bond, Auction & Calendar RSS...", flush=True)
    bond_news = []
    auction_news = []
    cal_news = []
    try:
        bond_news = fetch_rss_entries(
            "국고채 OR 미국채 OR 연준 금리 OR 한국은행 금리 when:1d", limit=15
        )
    except Exception as e:
        print("Bond RSS err:", e, flush=True)

    try:
        auction_news = fetch_rss_entries(
            "국고채 입찰 OR 통안증권 입찰 OR 공사채 발행 OR 회사채 수요예측 when:2d",
            limit=10,
        )
    except Exception as e:
        print("Auction RSS err:", e, flush=True)

    try:
        cal_news = fetch_rss_entries(
            "이번주 경제지표 OR 이번주 증시 채권 일정 OR FOMC 일정 when:3d",
            limit=10,
        )
    except Exception as e:
        print("Cal RSS err:", e, flush=True)

    return bond_news, auction_news, cal_news


def build_deterministic_fallback(bond_news, auction_news, cal_news, kr_rates, us_rates, w_days):
    """Gemini API 429 할당량 초과 시에도 실제 크롤링된 RSS 뉴스/수치만으로 빈틈없이 조립"""
    if auction_news:
        auc_lines = ["[최근 채권 입찰·발행 동향]"]
        for t, _ in auction_news[:4]:
            auc_lines.append(f"• {t}")
        auction_body = "\n".join(auc_lines)
    else:
        auction_body = "금일 공시된 주요 국고채·통안증권 입찰 특이사항이 없습니다."

    def make_article(idx, default_title, default_body):
        if idx < len(bond_news):
            t, s = bond_news[idx]
            clean_t = re.sub(r"\s*-\s*[^-]+$", "", t).strip()
            body = s if len(s) > 40 else t
            return f"{idx+1}. {clean_t}", body[:280]
        return default_title, default_body

    n1_t, n1_b = make_article(
        0,
        "1. 미 국채 금리 및 연준 통화정책 동향",
        f"미 국채 2년물은 {us_rates['us_2y'][0]}({us_rates['us_2y'][1]}), 10년물은 {us_rates['us_10y'][0]}({us_rates['us_10y'][1]})에 마감했습니다.",
    )
    n2_t, n2_b = make_article(
        1,
        "2. 국내 국고채 수익률 곡선 및 수급 여건",
        f"국고채 3년물은 {kr_rates['kr_3y'][0]}({kr_rates['kr_3y'][1]}), 10년물은 {kr_rates['kr_10y'][0]}({kr_rates['kr_10y'][1]}) 수준에서 등락하고 있습니다.",
    )
    n3_t, n3_b = make_article(
        2,
        "3. 크레딧 및 특수채 발행 시장 점검",
        "공사채 및 우량 회사채 발행 물량 소화 여부에 따라 크레딧 스프레드 방향성이 결정될 전망입니다.",
    )

    summary = (
        f"미 국채 10년물({us_rates['us_10y'][0]}, {us_rates['us_10y'][1]}) 흐름과 "
        f"국고 3년({kr_rates['kr_3y'][0]})·10년({kr_rates['kr_10y'][0]}) 레벨을 반영한 "
        "외국인 국채선물 수급에 연동된 장세가 예상됩니다."
    )

    cal_lines = [t for t, _ in cal_news[:5]]
    while len(cal_lines) < 5:
        cal_lines.append("주요국 거시경제 지표 및 중앙은행 동향 점검")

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
        data[f"cal_event_{i+1}"] = re.sub(r"\s*-\s*[^-]+$", "", cal_lines[i]).strip()
    return data


def generate_ai_content(bond_news, auction_news, cal_news, kr_rates, us_rates):
    print("4. Generating Analyst Commentary via Gemini...", flush=True)
    monday = now - timedelta(days=now.weekday())
    w_days = [f"{(monday + timedelta(days=i)).day}({weekdays_kr[i]})" for i in range(5)]

    rate_summary = (
        f"미국채 2년 {us_rates['us_2y'][0]}({us_rates['us_2y'][1]}), "
        f"10년 {us_rates['us_10y'][0]}({us_rates['us_10y'][1]}), "
        f"30년 {us_rates['us_30y'][0]}({us_rates['us_30y'][1]}) / "
        f"국고채 3년 {kr_rates['kr_3y'][0]}({kr_rates['kr_3y'][1]}), "
        f"10년 {kr_rates['kr_10y'][0]}({kr_rates['kr_10y'][1]}), "
        f"30년 {kr_rates['kr_30y'][0]}({kr_rates['kr_30y'][1]})"
    )

    news_block = "\n".join([f"- {t} | {s[:140]}" for t, s in bond_news[:12]])
    auc_block = "\n".join([f"- {t} | {s[:120]}" for t, s in auction_news[:8]])
    cal_block = "\n".join([f"- {t} | {s[:120]}" for t, s in cal_news[:8]])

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
        f"현재 시장 금리 데이터: {rate_summary}",
        "",
        "[실시간 수집된 채권·금리 뉴스]",
        news_block or "- 미 국채 금리 및 연준 통화정책 동향",
        "",
        "[실시간 수집된 입찰·발행 뉴스]",
        auc_block or "- 최근 입찰 공시 내역 없음",
        "",
        "[실시간 수집된 주간 경제일정 뉴스]",
        cal_block or "- 주간 국내외 경제지표 일정",
        "",
        "[작성 규칙 - 제공된 팩트와 수치만 사용하여 기관 펀드매니저용 모닝 브리프 작성]",
        "1. auction_body: 위 입찰·발행 뉴스에서 확인되는 국고채·통안채·공사채·회사채 입찰/발행 내역을 간결한 불릿(•)으로 정리하라.",
        "2. news_1_title ~ news_3_title: 위 채권 뉴스에서 가장 파급력이 큰 실제 재료 3개를 '1. 제목' 형식으로 뽑아라.",
        "3. news_1_body ~ news_3_body: 뉴스 본문과 수집된 금리 수치를 인용해 배경·수치·서울 채권시장 영향을 애널리스트 문체로 4줄(240~300자) 작성하라.",
        "4. today_summary: 오늘 서울 채권시장의 예상 흐름(강세/약세/보합 및 커브 방향성)을 2줄(130자 내외)로 요약하라.",
        f"5. cal_event_1 ~ cal_event_5: 이번 주 월({w_days[0]})~금({w_days[4]})에 발표되는 실제 한국·미국·주요국 경제지표 및 통화정책 일정을 요일별로 배분해 줄바꿈(\\n)으로 작성하라.",
        "",
        "[필수 출력 JSON]",
        sample_json,
    ]
    prompt = "\n".join(lines)

    key = os.environ.get("GEMINI_API_KEY", "")
    if not key:
        return build_deterministic_fallback(
            bond_news, auction_news, cal_news, kr_rates, us_rates, w_days
        )

    client = genai.Client(
        api_key=key,
        http_options=types.HttpOptions(timeout=45000),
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
            print(f"AI generated successfully with {model_name}", flush=True)
            return data
        except Exception as e:
            print(f"Gemini {model_name} err:", e, flush=True)
            time.sleep(2)

    print("Using deterministic RSS fallback due to API quota...", flush=True)
    return build_deterministic_fallback(
        bond_news, auction_news, cal_news, kr_rates, us_rates, w_days
    )


def build_html():
    kr, mp_ktb, mp_sp, mp_oth, _ = get_kr_all_data()
    us, _ = get_us_rates()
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
