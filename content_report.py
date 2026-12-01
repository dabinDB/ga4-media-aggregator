# -*- coding: utf-8 -*-
import datetime as dt
import html
import re
import zipfile
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from io import BytesIO
from urllib.parse import parse_qs, quote, urlsplit
from xml.sax.saxutils import escape

import pandas as pd

PROPERTY_ID = "310948970"
WEEK1_START = dt.date(2026, 11, 9)
N_WEEKS = 8

# 값은 엑셀 '콘텐츠' 열과 정확히 일치해야 함
CONTENTS = {
    "1884": "알뜰폰이란? 가입 전에 알아두면 좋은 것들",
    "1886": "알뜰폰 가입 전 무엇을 확인해야 하나요?",
    "1888": "알뜰폰 어떻게 시작하나요? 요금제 선택과 개통",
}
URL_REGEX = r"tips\.do\?(.*&)?ntcartSeq={seq}(&.*)?$"

START_EVENTS = [
    "esim_가입신청서_작성_시작__pc_공통_",
    "가입신청서_작성_시작__pc_공통_",
    "가입신청서_작성_시작__mo_공통_",
    "esim_가입신청서_작성_시작__mo_공통_",
]
COMPLETE_EVENTS = [
    "가입신청서_작성_완료__mo_공통_",
    "가입신청서_작성_완료__pc_공통_",
    "esim_가입신청서_작성_완료__mo_공통_",
    "esim_가입신청서_작성_완료__pc_공통_",
]
TARGET_EVENTS = START_EVENTS + COMPLETE_EVENTS
CONVERSION_METRIC = "keyEvents"

AI_SOURCES = [
    ("ChatGPT", r"chatgpt|openai"),
    ("Perplexity", r"perplexity"),
    ("Gemini", r"gemini|bard"),
    ("기타 AI", r"claude|copilot|deepseek|grok|you\.com|wrtn|mistral|meta\.ai|poe\.com|phind|liner|clova-x|cue\.naver"),
]
AI_CHANNEL = "AI Assistant"

CHANNELS = ["Direct", "Organic Search", "Referral", "AI Assistant", "Organic Social"]
OTHER_CHANNEL = "기타"

SHEET_DAILY = "GA4 일별"
SHEET_REFERRER = "리퍼러 데이터"
SHEET_GSC = "GSC 주간"
GSC_TOTAL = "(전체)"

AI_COLS = [name for name, _ in AI_SOURCES]
DAILY_KEYS = ["날짜", "콘텐츠", "유입채널"]
DAILY_COLS = ["세션", "참여 세션", "페이지뷰 수", "참여시간(초)", "유입 세션", "오가닉 세션"] + AI_COLS + ["가입시작", "가입완료"]
REFERRER_COLS = ["주차", "일자", "콘텐츠", "세션 채널 그룹", "리퍼러 구분", "페이지 리퍼러", "페이지뷰 수", "세션"]
REFERRER_TABLE = "tbl_refdata"

# 수식 열을 덮어쓰지 않도록 리포트 시트의 연속된 입력 칸 단위로 복사
DAILY_COPY_BLOCKS = [
    ("E:N", ["세션", "참여 세션", "페이지뷰 수", "참여시간(초)", "유입 세션", "오가닉 세션"] + AI_COLS),
    ("P", ["가입시작"]),
    ("R", ["가입완료"]),
]
REFERRER_COPY_BLOCKS = [("A:H", REFERRER_COLS)]

SITE_HOST = "ktmmobile.com"
AI_UTM_REGEX = r"utm_source=[^&]*(chatgpt|openai|perplexity|gemini|claude|copilot)"
SEARCH_HOSTS = (
    r"^(www\.)?google\.[a-z.]+$|^com\.google\.android\.googlequicksearchbox$"
    r"|(^|\.)search\.(naver\.com|daum\.net|zum\.com|yahoo\.com|yahoo\.co\.jp|brave\.com)$"
    r"|^(www\.|m\.)?naver\.com$|^(www\.|m\.)?daum\.net$|(^|\.)bing\.com$|(^|\.)duckduckgo\.com$"
    r"|^(www\.)?yandex\.[a-z.]+$|(^|\.)baidu\.com$|(^|\.)ecosia\.org$")

GSC_TABLE = "tbl_gsc"
GSC_API = "https://www.googleapis.com/webmasters/v3"
GSC_SITE_KEYWORD = "ktmmobile.com"
GSC_DELAY_DAYS = 3
GSC_SUMMARY_COLS = ["노출수", "클릭수", "평균 순위"]
GSC_QUERY_COLS = ["주차", "콘텐츠", "검색어", "노출수", "클릭수", "평균 순위"]
GSC_CONTENT_COPY_BLOCKS = [
    ("D:E", ["노출수", "클릭수"]),
    ("G", ["평균 순위"]),
]
GSC_QUERY_COPY_BLOCKS = [
    ("A:E", ["주차", "콘텐츠", "검색어", "노출수", "클릭수"]),
    ("G", ["평균 순위"]),
]


# ── GA4 ──────────────────────────────────────────────────────────────────────
def _filter(field, regex):
    from google.analytics.data_v1beta.types import Filter, FilterExpression
    sf = Filter.StringFilter(match_type=Filter.StringFilter.MatchType.PARTIAL_REGEXP, value=regex)
    return FilterExpression(filter=Filter(field_name=field, string_filter=sf))


def _in_list(field, values):
    from google.analytics.data_v1beta.types import Filter, FilterExpression
    return FilterExpression(filter=Filter(
        field_name=field,
        in_list_filter=Filter.InListFilter(values=values, case_sensitive=True),
    ))


def _and(*exprs):
    from google.analytics.data_v1beta.types import FilterExpression, FilterExpressionList
    return FilterExpression(and_group=FilterExpressionList(expressions=list(exprs)))


def _not(expr):
    from google.analytics.data_v1beta.types import FilterExpression
    return FilterExpression(not_expression=expr)


def run(client, property_id, start, end, dims, mets, flt):
    from google.analytics.data_v1beta.types import DateRange, Dimension, Metric, RunReportRequest
    rows, offset = [], 0
    while True:
        req = RunReportRequest(
            property=f"properties/{property_id}",
            date_ranges=[DateRange(start_date=start.isoformat(), end_date=end.isoformat())],
            dimensions=[Dimension(name=d) for d in dims],
            metrics=[Metric(name=m) for m in mets],
            dimension_filter=flt, limit=100000, offset=offset)
        res = client.run_report(req)
        for r in res.rows:
            row = {d: v.value for d, v in zip(dims, r.dimension_values)}
            row.update({m: float(v.value or 0) for m, v in zip(mets, r.metric_values)})
            rows.append(row)
        offset += len(res.rows)
        if offset >= res.row_count or not res.rows:
            return rows


def classify_ai(source, channel):
    s = (source or "").lower()
    for name, pat in AI_SOURCES:
        if re.search(pat, s):
            return name
    return "기타 AI" if channel == AI_CHANNEL else None


def channel_bucket(channel):
    return channel if channel in CHANNELS else OTHER_CHANNEL


def classify_referrer(referrer, ai_utm):
    """(리퍼러 구분, 페이지 리퍼러) 반환. ai_utm: 조회된 콘텐츠 URL의 utm_source가 AI인지"""
    ref = (referrer or "").strip()
    if ref in ("", "(not set)"):
        if ai_utm:
            return "AI", "(리퍼러 없음 · utm으로 AI 판별)"
        return "리퍼러 없음", "(리퍼러 없음)"
    u = urlsplit(ref if "://" in ref else "https://" + ref)
    host = u.netloc.lower()
    address = f"{u.scheme}://{host}{u.path}"
    seq = parse_qs(u.query).get("ntcartSeq")
    if seq:
        address += f"?ntcartSeq={seq[0]}"
    if SITE_HOST in host:
        return "사이트 내부", address
    if any(re.search(pat, host) for _, pat in AI_SOURCES):
        return "AI", address
    if re.search(SEARCH_HOSTS, host):
        return "검색", address
    return "외부 사이트", address


def collect_day(client, property_id, day):
    """하루치 ({(날짜, 콘텐츠, 채널): {컬럼: 값}}, [리퍼러 행], 집계된 이벤트명 set) 반환"""
    daily, referrers, seen_events = {}, [], set()
    for seq, name in CONTENTS.items():
        url = URL_REGEX.format(seq=seq)
        for ch in CHANNELS + [OTHER_CHANNEL]:
            daily[(day, name, ch)] = dict.fromkeys(DAILY_COLS, 0)
        on_page = _filter("pagePathPlusQueryString", url)
        on_landing = _filter("landingPagePlusQueryString", url)

        for r in run(client, property_id, day, day, ["sessionDefaultChannelGroup"],
                     ["sessions", "engagedSessions", "screenPageViews", "userEngagementDuration"], on_page):
            d = daily[(day, name, channel_bucket(r["sessionDefaultChannelGroup"]))]
            d["세션"] += r["sessions"]
            d["참여 세션"] += r["engagedSessions"]
            d["페이지뷰 수"] += r["screenPageViews"]
            d["참여시간(초)"] += r["userEngagementDuration"]

        for r in run(client, property_id, day, day, ["sessionDefaultChannelGroup", "sessionSource"],
                     ["sessions"], on_landing):
            ch = r["sessionDefaultChannelGroup"]
            d = daily[(day, name, channel_bucket(ch))]
            d["유입 세션"] += r["sessions"]
            if ch == "Organic Search":
                d["오가닉 세션"] += r["sessions"]
            ai = classify_ai(r["sessionSource"], ch)
            if ai:
                d[ai] += r["sessions"]

        for r in run(client, property_id, day, day, ["sessionDefaultChannelGroup", "eventName"],
                     [CONVERSION_METRIC], _and(on_landing, _in_list("eventName", TARGET_EVENTS))):
            seen_events.add(r["eventName"])
            d = daily[(day, name, channel_bucket(r["sessionDefaultChannelGroup"]))]
            d["가입시작" if r["eventName"] in START_EVENTS else "가입완료"] += r[CONVERSION_METRIC]

        # 페이지 URL을 차원으로 넣으면 세션이 쪼개져, AI utm 여부만 필터로 나눠 조회
        grouped = defaultdict(lambda: [0, 0])
        ai_utm_page = _filter("pagePathPlusQueryString", AI_UTM_REGEX)
        for ai_utm, page_filter in ((False, _not(ai_utm_page)), (True, ai_utm_page)):
            for r in run(client, property_id, day, day, ["sessionDefaultChannelGroup", "pageReferrer"],
                         ["screenPageViews", "sessions"], _and(on_page, page_filter)):
                kind, address = classify_referrer(r["pageReferrer"], ai_utm)
                g = grouped[(r["sessionDefaultChannelGroup"], kind, address)]
                g[0] += r["screenPageViews"]
                g[1] += r["sessions"]
        for (channel, kind, address), (views, sessions) in sorted(grouped.items(), key=lambda x: (-x[1][0], x[0])):
            if views:
                referrers.append([week_label(week_of(day)), day_label(day), name, channel, kind, address,
                                  views, sessions])
    return daily, referrers, seen_events


def collect_daily(client, property_id, start, end, on_progress=None):
    days = [start + dt.timedelta(days=i) for i in range((end - start).days + 1)]
    parts = {}
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = {pool.submit(collect_day, client, property_id, d): d for d in days}
        try:
            for f in as_completed(futures):
                parts[futures[f]] = f.result()
                if on_progress:
                    on_progress(len(parts), len(days))
        except Exception:
            pool.shutdown(wait=False, cancel_futures=True)
            raise
    daily, referrers, seen_events = {}, [], set()
    for d in days:
        daily.update(parts[d][0])
        referrers += parts[d][1]
        seen_events |= parts[d][2]
    return daily, referrers, seen_events


def daily_frames(daily, referrers):
    ga4 = pd.DataFrame([{"주차": week_label(week_of(d)), "날짜": d.isoformat(), "콘텐츠": name, "유입채널": ch, **vals}
                        for (d, name, ch), vals in daily.items()])
    return ga4, pd.DataFrame(referrers, columns=REFERRER_COLS)


# ── Search Console ───────────────────────────────────────────────────────────
def pick_gsc_site(session):
    res = session.get(f"{GSC_API}/sites", timeout=30)
    res.raise_for_status()
    sites = [s["siteUrl"] for s in res.json().get("siteEntry", [])
             if s.get("permissionLevel") != "siteUnverifiedUser" and GSC_SITE_KEYWORD in s["siteUrl"]]
    if not sites:
        raise ValueError(f"로그인 계정에서 {GSC_SITE_KEYWORD} Search Console 속성을 찾지 못했습니다.")
    return next((s for s in sites if s.startswith("sc-domain:")), sites[0])


def gsc_query(session, site, start, end, dimension, url_regex):
    rows, offset = [], 0
    while True:
        res = session.post(
            f"{GSC_API}/sites/{quote(site, safe='')}/searchAnalytics/query",
            json={
                "startDate": start.isoformat(), "endDate": end.isoformat(),
                "dimensions": [dimension], "type": "web", "rowLimit": 25000, "startRow": offset,
                "dimensionFilterGroups": [{"filters": [{
                    "dimension": "page", "operator": "includingRegex", "expression": url_regex,
                }]}],
            },
            timeout=60,
        )
        res.raise_for_status()
        batch = res.json().get("rows", [])
        rows += batch
        offset += len(batch)
        if len(batch) < 25000:
            return rows


def collect_gsc_week(session, site, week, top_n):
    """({콘텐츠: 요약}, [검색어 행], [URL 행]) 반환. 합계는 익명 검색어가 포함되는 page 기준"""
    start, end = week_range(week)
    label = week_label(week)
    summary, queries, pages = {}, [], []
    for seq, name in CONTENTS.items():
        url = URL_REGEX.format(seq=seq)
        page_rows = gsc_query(session, site, start, end, "page", url)
        impressions = sum(r["impressions"] for r in page_rows)
        clicks = sum(r["clicks"] for r in page_rows)
        # 평균 순위는 노출수 가중 평균
        position = sum(r["position"] * r["impressions"] for r in page_rows) / impressions if impressions else 0
        summary[name] = {"노출수": impressions, "클릭수": clicks, "평균 순위": round(position, 2)}
        pages += [{"주차": label, "콘텐츠": name, "URL": r["keys"][0], "노출수": r["impressions"],
                   "클릭수": r["clicks"]} for r in page_rows]

        query_rows = gsc_query(session, site, start, end, "query", url)
        query_rows.sort(key=lambda r: (-r["clicks"], -r["impressions"]))
        queries += [{"주차": label, "콘텐츠": name, "검색어": r["keys"][0], "노출수": r["impressions"],
                     "클릭수": r["clicks"], "평균 순위": round(r["position"], 2)}
                    for r in query_rows[:top_n]]
    return summary, queries, pages


def gsc_frames(gsc):
    """gsc: {주차번호: (summary, queries, pages)}"""
    summary, queries, pages = [], [], []
    for i in sorted(gsc):
        s, q, p = gsc[i]
        summary += [{"주차": week_label(i), "콘텐츠": name, **s[name]} for name in CONTENTS.values()]
        queries += q
        pages += p
    return (pd.DataFrame(summary, columns=["주차", "콘텐츠"] + GSC_SUMMARY_COLS),
            pd.DataFrame(queries, columns=GSC_QUERY_COLS),
            pd.DataFrame(pages, columns=["주차", "콘텐츠", "URL", "노출수", "클릭수"]))


def gsc_error_message(e):
    response = getattr(e, "response", None)
    if response is None:
        return f"Search Console 조회 실패: {e}"
    try:
        detail = response.json()["error"]["message"]
    except (ValueError, KeyError, TypeError):
        detail = response.text[:200]
    lowered = detail.lower()
    if "insufficient" in lowered and "scope" in lowered:
        return "Search Console 권한이 없습니다. GA4 API 연동 탭에서 로그아웃 후 다시 로그인해주세요."
    if "has not been used" in lowered or "is disabled" in lowered:
        return "Google Cloud 프로젝트에서 Google Search Console API를 사용 설정해주세요."
    return f"Search Console 조회 실패 ({response.status_code}): {detail}"


# ── 주차 ─────────────────────────────────────────────────────────────────────
def week_range(i):
    s = WEEK1_START + dt.timedelta(days=7 * (i - 1))
    return s, s + dt.timedelta(days=6)


def week_label(i):
    s, e = week_range(i)
    return f"{i:02d}주차 ({s.month}/{s.day}~{e.month}/{e.day})"


def finished_weeks(today):
    return [i for i in range(1, N_WEEKS + 1) if week_range(i)[1] < today]


def week_of(day):
    return (day - WEEK1_START).days // 7 + 1


def report_end():
    return week_range(N_WEEKS)[1]


def daily_start_row(day):
    """'GA4 일별' 시트에서 해당 날짜의 첫 행"""
    return 2 + (day - WEEK1_START).days * len(CONTENTS) * (len(CHANNELS) + 1)


def day_label(day):
    return f"{day.isoformat()}({'월화수목금토일'[day.weekday()]})"


def excel_serial(day):
    return (day - dt.date(1899, 12, 30)).days


def _copy_value(col, v):
    if isinstance(v, str):
        return " ".join(v.split())
    if v is None or pd.isna(v):
        return ""
    return str(int(v)) if float(v).is_integer() else str(v)


def block_tsv(df, cols):
    return "\n".join("\t".join(_copy_value(c, row[c]) for c in cols) for _, row in df.iterrows())


# ── 엑셀 (XML 직접 수정: 피벗·슬라이서 보존) ─────────────────────────────────
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
ROW_RE = re.compile(r'<row r="(\d+)"([^>]*?)(?:/>|>(.*?)</row>)', re.S)


def col_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def new_cell(col, row, attrs, value):
    style = re.search(r'\bs="(\d+)"', attrs or "")
    s = f' s="{style.group(1)}"' if style else ""
    if value is None:
        return f'<c r="{col}{row}"{s}/>'
    if isinstance(value, str):
        return f'<c r="{col}{row}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>'
    v = int(value) if float(value).is_integer() else round(float(value), 6)
    return f'<c r="{col}{row}"{s}><v>{v}</v></c>'


class Workbook:
    def __init__(self, data: bytes):
        with zipfile.ZipFile(BytesIO(data)) as z:
            self.files = {n: z.read(n) for n in z.namelist()}
        self.shared = self._shared_strings()
        self.sheet_paths = self._sheet_paths()

    def _shared_strings(self):
        data = self.files.get("xl/sharedStrings.xml")
        if not data:
            return []
        out = []
        for si in re.findall(r"<si>(.*?)</si>|<si/>", data.decode("utf-8"), re.S):
            # 윗주(rPh) 텍스트가 섞이면 라벨 매칭이 깨짐
            si = re.sub(r"<rPh\b.*?</rPh>", "", si, flags=re.S)
            out.append(html.unescape("".join(re.findall(r"<t(?:\s[^>]*)?>(.*?)</t>", si, re.S))))
        return out

    def _sheet_paths(self):
        wb = self.files["xl/workbook.xml"].decode("utf-8")
        rels = self.files["xl/_rels/workbook.xml.rels"].decode("utf-8")
        rid2target = {}
        for m in re.finditer(r"<Relationship\b([^>]*)/?>", rels):
            attrs = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
            rid2target[attrs.get("Id")] = attrs.get("Target", "")
        out = {}
        for m in re.finditer(r"<sheet\b([^>]*)/>", wb):
            attrs = dict(re.findall(r'([\w:]+)="([^"]*)"', m.group(1)))
            t = rid2target[attrs["r:id"]].lstrip("/")
            out[html.unescape(attrs["name"])] = t if t.startswith("xl/") else "xl/" + t
        return out

    def _cell_text(self, attrs, inner):
        inner = inner or ""
        if 't="s"' in attrs:
            m = re.search(r"<v>(\d+)</v>", inner)
            return self.shared[int(m.group(1))] if m else ""
        m = re.search(r"<t(?:\s[^>]*)?>(.*?)</t>", inner, re.S) or re.search(r"<v>(.*?)</v>", inner, re.S)
        return html.unescape(m.group(1)) if m else ""

    def find_rows(self, sheet, key_cols):
        xml = self.files[self.sheet_paths[sheet]].decode("utf-8")
        out = {}
        for rm in ROW_RE.finditer(xml):
            vals = {}
            for cm in CELL_RE.finditer(rm.group(3) or ""):
                if cm.group(1) in key_cols:
                    vals[cm.group(1)] = self._cell_text(cm.group(3), cm.group(4))
            out[tuple(vals.get(k, "") for k in key_cols)] = int(rm.group(1))
        return out

    def header(self, sheet):
        xml = self.files[self.sheet_paths[sheet]].decode("utf-8")
        rm = next(m for m in ROW_RE.finditer(xml) if m.group(1) == "1")
        return {self._cell_text(cm.group(3), cm.group(4)): cm.group(1) for cm in CELL_RE.finditer(rm.group(3) or "")}

    def read_cells(self, sheet, cols, first, last):
        xml = self.files[self.sheet_paths[sheet]].decode("utf-8")
        out = []
        for rm in ROW_RE.finditer(xml):
            if first <= int(rm.group(1)) <= last:
                vals = {cm.group(1): self._cell_text(cm.group(3), cm.group(4))
                        for cm in CELL_RE.finditer(rm.group(3) or "") if cm.group(1) in cols}
                if any(vals.values()):
                    out.append([vals.get(c, "") for c in cols])
        return out

    def table_last_row(self, table):
        for n, data in self.files.items():
            if n.startswith("xl/tables/") and n.endswith(".xml"):
                xml = data.decode("utf-8")
                if re.search(rf'<table\b[^>]*\bname="{table}"', xml):
                    return int(re.search(r'\bref="[A-Z]+\d+:[A-Z]+(\d+)"', xml).group(1))
        raise ValueError(f"엑셀에서 표를 못 찾음: {table}")

    def replace_table_rows(self, sheet, table, letters, rows):
        """2행부터 전부 다시 쓰고 표 범위를 행 수에 맞춤 (서식은 기존 2행 기준)"""
        path = self.sheet_paths[sheet]
        xml = self.files[path].decode("utf-8")
        template = next(m for m in ROW_RE.finditer(xml) if m.group(1) == "2")
        attrs = {cm.group(1): cm.group(3) for cm in CELL_RE.finditer(template.group(3) or "")}
        header = next(m for m in ROW_RE.finditer(xml) if m.group(1) == "1").group(0)
        body = "".join(
            f'<row r="{r}"{template.group(2)}>'
            + "".join(new_cell(c, r, attrs.get(c, ""), v) for c, v in zip(letters, row)) + "</row>"
            for r, row in enumerate(rows, 2))
        xml = xml[:xml.index("<sheetData>")] + "<sheetData>" + header + body + xml[xml.index("</sheetData>"):]
        ref = f"{letters[0]}1:{letters[-1]}{len(rows) + 1}"
        self.files[path] = re.sub(r'<dimension ref="[^"]*"', f'<dimension ref="{ref}"', xml).encode("utf-8")
        for n, data in self.files.items():
            if n.startswith("xl/tables/") and f' name="{table}"' in data.decode("utf-8"):
                t = re.sub(r'(<(?:table|autoFilter)\b[^>]*?\bref=")[^"]*"', rf'\g<1>{ref}"', data.decode("utf-8"))
                self.files[n] = t.encode("utf-8")
                return
        raise ValueError(f"엑셀에서 표를 못 찾음: {table}")

    def write_numbers(self, sheet, values):
        path = self.sheet_paths[sheet]
        xml = self.files[path].decode("utf-8")
        by_row = defaultdict(dict)
        for (r, c), v in values.items():
            by_row[r][c] = v

        def fix_row(rm):
            r = int(rm.group(1))
            if r not in by_row:
                return rm.group(0)
            todo = dict(by_row[r])
            cells = []
            for cm in CELL_RE.finditer(rm.group(3) or ""):
                col, attrs = cm.group(1), cm.group(3)
                if col in todo:
                    cells.append((col_num(col), new_cell(col, r, attrs, todo.pop(col))))
                else:
                    cells.append((col_num(col), cm.group(0)))
            for col, v in todo.items():
                cells.append((col_num(col), new_cell(col, r, "", v)))
            cells.sort(key=lambda x: x[0])
            return f'<row r="{r}"{rm.group(2)}>' + "".join(c for _, c in cells) + "</row>"

        self.files[path] = ROW_RE.sub(fix_row, xml).encode("utf-8")

    def to_bytes(self) -> bytes:
        wb = self.files["xl/workbook.xml"].decode("utf-8")
        if "<calcPr" in wb:
            if "fullCalcOnLoad" not in wb:
                wb = wb.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1)
        else:
            wb = wb.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
        self.files["xl/workbook.xml"] = wb.encode("utf-8")
        self.files.pop("xl/calcChain.xml", None)
        ct = self.files["[Content_Types].xml"].decode("utf-8")
        self.files["[Content_Types].xml"] = re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', "", ct).encode("utf-8")
        rels = self.files["xl/_rels/workbook.xml.rels"].decode("utf-8")
        self.files["xl/_rels/workbook.xml.rels"] = re.sub(r'<Relationship[^>]*calcChain[^>]*/>', "", rels).encode("utf-8")
        out = BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for n in ["[Content_Types].xml"] + [n for n in self.files if n != "[Content_Types].xml"]:
                z.writestr(n, self.files[n])
        return out.getvalue()


def _num(v):
    try:
        return float(v)
    except ValueError:
        return None


def _header(wb, sheet, cols):
    if sheet not in wb.sheet_paths:
        raise ValueError(f"엑셀에서 시트를 못 찾음: {sheet}")
    h = wb.header(sheet)
    missing = [c for c in cols if c not in h]
    if missing:
        raise ValueError(f"'{sheet}' 시트에서 헤더를 못 찾음: {missing}")
    return h


def _write_table(wb, sheet, letters, first, last, rows, warnings):
    capacity = last - first + 1
    if len(rows) > capacity:
        warnings.append(f"'{sheet}' 표는 {capacity}행까지라 {len(rows) - capacity}행이 입력되지 않았습니다.")
    out = {}
    for k in range(capacity):
        row = rows[k] if k < len(rows) else [None] * len(letters)
        for col, v in zip(letters, row):
            out[(first + k, col)] = v if v != "" else None
    wb.write_numbers(sheet, out)


def _fill_daily(wb, daily, warnings):
    h = _header(wb, SHEET_DAILY, DAILY_KEYS + DAILY_COLS)
    rows = wb.find_rows(SHEET_DAILY, [h[c] for c in DAILY_KEYS])
    out = {}
    for (d, name, ch), vals in daily.items():
        r = rows.get((str(excel_serial(d)), name, ch))
        if not r:
            warnings.append(f"'{SHEET_DAILY}'에 행 없음: {d} / {name} / {ch}")
            continue
        for col in DAILY_COLS:
            out[(r, h[col])] = vals[col]
    wb.write_numbers(SHEET_DAILY, out)


def _fill_referrers(wb, daily, referrers):
    h = _header(wb, SHEET_REFERRER, REFERRER_COLS)
    letters = [h[c] for c in REFERRER_COLS]
    refreshed = {day_label(d) for d, _, _ in daily}
    kept = [[*row[:6], _num(row[6]), _num(row[7])]
            for row in wb.read_cells(SHEET_REFERRER, letters, 2, 1048576) if row[1] not in refreshed]
    merged = sorted(kept + referrers, key=lambda x: x[1])
    wb.replace_table_rows(SHEET_REFERRER, REFERRER_TABLE, letters, merged or [[None] * len(letters)])


def _fill_gsc(wb, gsc, warnings):
    h = _header(wb, SHEET_GSC, GSC_QUERY_COLS)
    letters = [h[c] for c in GSC_QUERY_COLS]
    refreshed, new = set(), []
    for i, (summary, queries, pages) in gsc.items():
        label = week_label(i)
        found = {p["콘텐츠"] for p in pages}
        for name, vals in summary.items():
            # 빈 응답(집계 지연 등)으로 기존 입력값을 지우지 않음
            if name not in found:
                warnings.append(f"Search Console 데이터가 없어 기존 값을 유지했습니다: {label} / {name}")
                continue
            refreshed.add((label, name))
            new.append([label, name, GSC_TOTAL] + [vals[c] for c in GSC_SUMMARY_COLS])
        new += [[q[c] for c in GSC_QUERY_COLS] for q in queries if (label, q["콘텐츠"]) in refreshed]

    last = wb.table_last_row(GSC_TABLE)
    kept = [[a, b, q, _num(im), _num(cl), _num(po)]
            for a, b, q, im, cl, po in wb.read_cells(SHEET_GSC, letters, 2, last) if (a, b) not in refreshed]
    order = {n: k for k, n in enumerate(CONTENTS.values())}
    merged = sorted(kept + new, key=lambda x: (x[2] != GSC_TOTAL, x[0], order.get(x[1], len(order))))
    _write_table(wb, SHEET_GSC, letters, 2, last, merged, warnings)


def fill_report(xlsx: bytes, daily, referrers, gsc=None) -> tuple[bytes, list[str]]:
    """조회한 날짜의 GA4·리퍼러 칸과 조회한 주차의 GSC 칸을 채운 엑셀 bytes, 경고 목록 반환"""
    wb, warnings = Workbook(xlsx), []
    _fill_daily(wb, daily, warnings)
    _fill_referrers(wb, daily, referrers)
    if gsc:
        _fill_gsc(wb, gsc, warnings)
    return wb.to_bytes(), warnings
