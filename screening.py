import base64
import json
import os
import re
import shutil
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone

import openpyxl
import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ==============================================================================
# 0. 기본 설정 및 상수
# ==============================================================================
KST = timezone(timedelta(hours=9))
ACCOUNT_EQUITY = 10_000_000  # 기준 계좌총액 1,000만 원
MAX_POS_WEIGHT = 0.25        # 단일 종목 최대 비중 25%
DEFAULT_RISK_PCT = 0.005     # 기본 Step 2 (0.5R = 50,000원)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Referer": "https://finance.naver.com/",
}

DAUM_HEADERS = {
    "User-Agent": HEADERS["User-Agent"],
    "Referer": "https://finance.daum.net/",
}

EXCLUDED_KEYWORDS = [
    "스팩", "SPAC", "ETF", "ETN", "KODEX", "TIGER", "KBSTAR", "RISE",
    "ACE", "SOL", "HANARO", "KOSEF", "PLUS", "ARIRANG", "TIMEFOLIO",
    "WOORI", "TREX", "SMART", "FOCUS", "KOACT", "BNK", "인버스", "레버리지",
    "선물", "채권", "국채", "통안", "회사채", "리츠", "맥쿼리인프라"
]

# 스타일 팔레트
NAVY_DARK = "1B365D"
NAVY_MED = "2C4D75"
SLATE_SUB = "E8EEF5"
ZEBRA_FILL = "F7F9FC"
INPUT_YELLOW = "FFF9DB"
WHITE = "FFFFFF"
BORDER_GRAY = "D0D7DE"

GREEN_BG, GREEN_TXT = "E6F4EA", "137333"
YELLOW_BG, YELLOW_TXT = "FEF7E0", "B06000"
RED_BG, RED_TXT = "FCE8E6", "C5221F"
BLUE_BG, BLUE_TXT = "E8F0FE", "1967D2"
GRAY_BG, GRAY_TXT = "F1F3F4", "5F6368"

THIN_SIDE = Side(style="thin", color=BORDER_GRAY)
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FONT_TITLE = Font(name="Malgun Gothic", size=14, bold=True, color=WHITE)
FONT_SUB = Font(name="Malgun Gothic", size=9.5, italic=True, color="333333")
FONT_SEC = Font(name="Malgun Gothic", size=11, bold=True, color=NAVY_DARK)
FONT_HDR = Font(name="Malgun Gothic", size=9.5, bold=True, color=WHITE)
FONT_DATA = Font(name="Malgun Gothic", size=9.5, color="222222")
FONT_BOLD = Font(name="Malgun Gothic", size=9.5, bold=True, color="222222")

FILL_TITLE = PatternFill("solid", fgColor=NAVY_DARK)
FILL_HDR = PatternFill("solid", fgColor=NAVY_MED)
FILL_SEC = PatternFill("solid", fgColor=SLATE_SUB)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA_FILL)
FILL_YELLOW = PatternFill("solid", fgColor=INPUT_YELLOW)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center", wrap_text=True)

# 업종 마스터 캐시 (시작 시 1회 로드)
NAVER_UPJONG_MAP: dict[str, str] = {}
KIND_SECTOR_MAP: dict[str, str] = {}


def style_range(ws, min_col, min_row, max_col, max_row, font=None, fill=None, border=None, alignment=None):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if border:
                cell.border = border
            if alignment:
                cell.alignment = alignment


def krx_tick_size(price: float) -> int:
    if price < 2000:
        return 1
    if price < 5000:
        return 5
    if price < 20000:
        return 10
    if price < 50000:
        return 50
    if price < 200000:
        return 100
    if price < 500000:
        return 500
    return 1000


def krx_round(price: float) -> int:
    if not price or price <= 0:
        return 0
    t = krx_tick_size(price)
    return int(round(price / t) * t)


def krx_up_one_tick(price: float) -> int:
    base = krx_round(price)
    return base + krx_tick_size(base)


def krx_sl_formula(r: int) -> str:
    t = f"(H{r}*0.925)"
    return (
        f'=IF(H{r}="","",IF({t}<2000,ROUND({t},0),'
        f'IF({t}<5000,ROUND({t}/5,0)*5,'
        f'IF({t}<20000,ROUND({t}/10,0)*10,'
        f'IF({t}<50000,ROUND({t}/50,0)*50,'
        f'IF({t}<200000,ROUND({t}/100,0)*100,'
        f'IF({t}<500000,ROUND({t}/500,0)*500,ROUND({t}/1000,0)*1000)))))))'
    )


def parse_number(val) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = re.sub(r"[^0-9.\-]", "", str(val))
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def set_cached(cache_map: dict, sheet_name: str, coord: str, val):
    if val is None:
        return
    cache_map.setdefault(sheet_name, {})[coord] = val


def inject_cached_values(xlsx_path: str, cache_map: dict):
    """openpyxl 저장 후 수식 셀에 XML <v> 캐시값을 주입해 미리보기·재로딩 시 값 누락 방지"""
    if not cache_map:
        return

    tmp_path = xlsx_path + ".tmp"
    NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    NS_REL_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS_MAIN)
    ET.register_namespace("r", NS_REL_OFFICE)

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

        rid_to_target = {}
        for rel in rels_xml:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "").lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            rid_to_target[rid] = target

        path_to_sheet_name = {}
        for sh in wb_xml.findall(f".//{{{NS_MAIN}}}sheet"):
            name = sh.attrib.get("name")
            rid = sh.attrib.get(f"{{{NS_REL_OFFICE}}}id")
            if name in cache_map and rid in rid_to_target:
                path_to_sheet_name[rid_to_target[rid]] = name

        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename in path_to_sheet_name:
                    sheet_name = path_to_sheet_name[item.filename]
                    cell_vals = cache_map[sheet_name]
                    root = ET.fromstring(raw)
                    for c_elem in root.findall(f".//{{{NS_MAIN}}}c"):
                        ref = c_elem.attrib.get("r")
                        if ref not in cell_vals:
                            continue
                        val = cell_vals[ref]
                        v_elem = c_elem.find(f"{{{NS_MAIN}}}v")
                        if v_elem is None:
                            v_elem = ET.SubElement(c_elem, f"{{{NS_MAIN}}}v")
                        if isinstance(val, bool):
                            c_elem.attrib["t"] = "b"
                            v_elem.text = "1" if val else "0"
                        elif isinstance(val, (int, float)):
                            c_elem.attrib.pop("t", None)
                            if isinstance(val, float) and val.is_integer():
                                v_elem.text = str(int(val))
                            else:
                                v_elem.text = repr(round(float(val), 8)) if isinstance(val, float) else str(val)
                        else:
                            c_elem.attrib["t"] = "str"
                            v_elem.text = str(val)
                    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, raw)

    shutil.move(tmp_path, xlsx_path)


# ==============================================================================
# 1. 업종 마스터 로드 & 네이버/다음/KIND 4중 업종 조회
# ==============================================================================
def load_industry_maps():
    """실행 시작 시 네이버 업종코드표 및 KRX KIND 상장법인 업종표를 1회 선로드"""
    # 1) 네이버 PC 업종 전체 목록 (no -> 업종명)
    try:
        r = requests.get("https://finance.naver.com/sise/sise_group.naver?type=upjong", headers=HEADERS, timeout=12)
        if r.status_code == 200:
            r.encoding = "euc-kr"
            pairs = re.findall(
                r'sise_group_detail\.(?:naver|nhn)\?[^"\']*no=(\d+)[^"\']*["\'][^>]*>\s*([^<]+?)\s*</a>',
                r.text,
                re.IGNORECASE,
            )
            for no, nm in pairs:
                nm_clean = nm.strip()
                if nm_clean and nm_clean not in ("업종", "전체"):
                    NAVER_UPJONG_MAP[no] = nm_clean
    except Exception:
        pass

    # 2) 네이버 모바일 업종 API 보완
    try:
        r2 = requests.get("https://m.stock.naver.com/api/stocks/industry?page=1&pageSize=120", headers=HEADERS, timeout=12)
        if r2.status_code == 200:
            d2 = r2.json()
            for g in (d2.get("groups") or d2.get("industries") or []):
                no = str(g.get("no") or g.get("code") or g.get("industryCode") or "").strip()
                nm = str(g.get("name") or g.get("industryName") or "").strip()
                if no and nm:
                    NAVER_UPJONG_MAP[no] = nm
    except Exception:
        pass

    # 3) KRX KIND 상장법인 목록 (최후 폴백용)
    try:
        r3 = requests.get(
            "https://kind.krx.co.kr/corpgeneral/corpList.do?method=download&searchType=13",
            headers=HEADERS,
            timeout=12,
        )
        if r3.status_code == 200 and "<table" in r3.text.lower():
            soup = BeautifulSoup(r3.text, "html.parser")
            for tr in soup.select("tr")[1:]:
                tds = [td.get_text(strip=True) for td in tr.select("td")]
                if len(tds) >= 4:
                    code_k = tds[2].zfill(6) if tds[2].isdigit() else tds[2]
                    sec_k = tds[3]
                    if code_k and sec_k:
                        KIND_SECTOR_MAP[code_k] = sec_k
    except Exception:
        pass

    print(f"[업종 마스터 로드] 네이버 업종 {len(NAVER_UPJONG_MAP)}개 / KIND {len(KIND_SECTOR_MAP)}종목")


def extract_upjong_from_naver_html(html: str) -> str:
    """네이버 PC 종목 페이지 HTML에서 상단 메뉴를 건너뛰고 실제 동일업종 링크만 추출"""
    m = re.search(
        r'href=["\'][^"\']*sise_group_detail\.(?:naver|nhn)\?[^"\']*type=upjong[^"\']*["\'][^>]*>\s*([^<]+?)\s*</a>',
        html,
        re.IGNORECASE,
    )
    if m:
        txt = m.group(1).strip()
        if txt and txt not in ("업종", "전체"):
            return txt
    try:
        soup = BeautifulSoup(html, "html.parser")
        for a in soup.select('a[href*="sise_group_detail"][href*="type=upjong"]'):
            txt = a.get_text(strip=True)
            if txt and txt not in ("업종", "전체"):
                return txt
    except Exception:
        pass
    return ""


def fetch_daum_sector(code: str) -> str:
    """다음 금융 API에서 WICS/표준 업종명 조회"""
    try:
        r = requests.get(f"https://finance.daum.net/api/quotes/A{code}", headers=DAUM_HEADERS, timeout=8)
        if r.status_code == 200:
            d = r.json()
            for k in ("wicsSectorName", "sectorName"):
                v = d.get(k)
                if isinstance(v, str) and v.strip():
                    return v.strip()
    except Exception:
        pass
    return ""


def fetch_daily_ohlcv(symbol: str, count: int = 260) -> pd.DataFrame:
    url = (
        f"https://fchart.stock.naver.com/sise.nhn"
        f"?symbol={symbol}&timeframe=day&count={count}&requestType=0"
    )
    resp = requests.get(url, headers=HEADERS, timeout=15)
    resp.raise_for_status()
    root = ET.fromstring(resp.text)
    rows = []
    for item in root.iter("item"):
        parts = item.attrib.get("data", "").split("|")
        if len(parts) < 6:
            continue
        dt_str = parts[0]
        if len(dt_str) != 8:
            continue
        rows.append({
            "date": f"{dt_str[:4]}-{dt_str[4:6]}-{dt_str[6:8]}",
            "open": parse_number(parts[1]),
            "high": parse_number(parts[2]),
            "low": parse_number(parts[3]),
            "close": parse_number(parts[4]),
            "volume": parse_number(parts[5]),
        })
    df = pd.DataFrame(rows)
    if not df.empty:
        df = df.drop_duplicates(subset=["date"]).sort_values("date").reset_index(drop=True)
    return df


def check_market_open_and_get_date() -> tuple[str, pd.DataFrame, pd.DataFrame]:
    today_kst = datetime.now(KST).strftime("%Y-%m-%d")
    kospi_df = fetch_daily_ohlcv("KOSPI", count=260)
    kosdaq_df = fetch_daily_ohlcv("KOSDAQ", count=260)
    if kospi_df.empty or kosdaq_df.empty:
        raise RuntimeError("코스피/코스닥 지수 데이터를 조회할 수 없습니다.")

    latest_date = str(kospi_df.iloc[-1]["date"])
    event_name = os.environ.get("GITHUB_EVENT_NAME", "")

    if latest_date != today_kst:
        if event_name == "schedule":
            print(f"오늘은 대한민국 주식시장 휴장일입니다. (오늘: {today_kst}, 최근 개장일: {latest_date})")
            sys.exit(0)
        print(f"[수동 실행] 오늘({today_kst})은 휴장/장전 상태이므로 최근 개장일({latest_date}) 기준으로 실행합니다.")
        return latest_date, kospi_df, kosdaq_df

    return today_kst, kospi_df, kosdaq_df


def is_preferred_or_excluded_by_name(code: str, name: str) -> tuple[bool, str]:
    if re.search(r"(우|우B|우C|\d우B|\d우\(전환\))$", name):
        return True, "우선주"
    if len(code) == 6 and code.isdigit() and code[-1] != "0":
        if not code.startswith(("900", "950")):
            return True, "우선주(코드)"
    upper_name = name.upper()
    for kw in EXCLUDED_KEYWORDS:
        if kw.upper() in upper_name:
            return True, f"제외유형({kw})"
    return False, ""


def _find_first_str_key(obj, keys: tuple[str, ...]) -> str:
    if isinstance(obj, dict):
        for k in keys:
            v = obj.get(k)
            if isinstance(v, str) and v.strip():
                return v.strip()
        for v in obj.values():
            found = _find_first_str_key(v, keys)
            if found:
                return found
    elif isinstance(obj, list):
        for item in obj:
            found = _find_first_str_key(item, keys)
            if found:
                return found
    return ""


def fetch_stock_basic_info(code: str) -> dict:
    """네이버 모바일 API + 업종코드표 + PC sise_group_detail + 다음금융 + KIND 4중 업종 교차 조회"""
    info = {
        "excluded": False,
        "exclude_reason": "",
        "sector": "",
        "trading_value_eok": 0.0,
        "high52": 0.0,
        "short_overheat_notice": False,
    }
    found_industry_code = ""

    try:
        r = requests.get(f"https://m.stock.naver.com/api/stock/{code}/basic", headers=HEADERS, timeout=10)
        if r.status_code == 200:
            data = r.json()
            raw_text = json.dumps(data, ensure_ascii=False)
            stock_end_type = str(data.get("stockEndType", "")).lower()
            if stock_end_type in ("etf", "etn", "fund"):
                info["excluded"] = True
                info["exclude_reason"] = stock_end_type.upper()
                return info

            for kw, label in [
                ("관리종목", "관리종목"),
                ("투자주의환기", "투자주의환기종목"),
                ("환기종목", "투자주의환기종목"),
                ("투자경고", "투자경고종목"),
                ("투자위험", "투자위험종목"),
                ("거래정지", "매매거래정지"),
            ]:
                if kw in raw_text:
                    info["excluded"] = True
                    info["exclude_reason"] = label
                    return info

            if "단기과열" in raw_text:
                info["short_overheat_notice"] = True

            alert_type = str(data.get("marketWarningType", "") or data.get("investmentAlertType", "")).upper()
            if any(k in alert_type for k in ("WARNING", "RISK", "CAUTION_VENTILATION", "MANAGEMENT")):
                info["excluded"] = True
                info["exclude_reason"] = f"시장조치({alert_type})"
                return info

            tv_raw = data.get("accumulatedTradingValue")
            if tv_raw:
                tv_num = parse_number(tv_raw)
                info["trading_value_eok"] = (tv_num / 1e8) if tv_num > 10_000_000 else (tv_num / 100.0)

            sec_try = _find_first_str_key(data, ("industryName", "sectorName", "wicsSectorName", "industryGroupName"))
            if sec_try:
                info["sector"] = sec_try
            found_industry_code = _find_first_str_key(data, ("industryCode", "sectorCode"))
    except Exception:
        pass

    try:
        r2 = requests.get(f"https://m.stock.naver.com/api/stock/{code}/integration", headers=HEADERS, timeout=10)
        if r2.status_code == 200:
            d2 = r2.json()
            raw2 = json.dumps(d2, ensure_ascii=False)
            for kw, label in [
                ("관리종목", "관리종목"),
                ("투자주의환기", "투자주의환기종목"),
                ("투자경고종목", "투자경고종목"),
                ("투자위험종목", "투자위험종목"),
            ]:
                if kw in raw2:
                    info["excluded"] = True
                    info["exclude_reason"] = label
                    return info
            if "단기과열" in raw2:
                info["short_overheat_notice"] = True

            if not info["sector"]:
                sec_try = _find_first_str_key(d2, ("industryName", "sectorName", "wicsSectorName", "industryGroupName"))
                if sec_try:
                    info["sector"] = sec_try
            if not found_industry_code:
                found_industry_code = _find_first_str_key(d2, ("industryCode", "sectorCode"))

            for item in d2.get("totalInfos", []):
                code_k = str(item.get("code", ""))
                if code_k == "highPriceOf52Weeks":
                    info["high52"] = parse_number(item.get("value"))
                elif code_k == "accumulatedTradingValue" and info["trading_value_eok"] <= 0:
                    val_str = str(item.get("value", ""))
                    num = parse_number(val_str)
                    if "백만" in val_str:
                        info["trading_value_eok"] = num / 100.0
                    elif "억" in val_str:
                        info["trading_value_eok"] = num
    except Exception:
        pass

    # 1차: industryCode -> 네이버 업종 마스터 매핑
    if not info["sector"] and found_industry_code and found_industry_code in NAVER_UPJONG_MAP:
        info["sector"] = NAVER_UPJONG_MAP[found_industry_code]

    # 2차: 네이버 PC 종목 페이지의 실제 동일업종 링크(sise_group_detail + type=upjong) 추출
    if not info["sector"]:
        try:
            r3 = requests.get(f"https://finance.naver.com/item/main.naver?code={code}", headers=HEADERS, timeout=10)
            if r3.status_code == 200:
                r3.encoding = "euc-kr"
                sec_html = extract_upjong_from_naver_html(r3.text)
                if sec_html:
                    info["sector"] = sec_html
        except Exception:
            pass

    # 3차: 다음 금융 API (wicsSectorName / sectorName)
    if not info["sector"]:
        sec_daum = fetch_daum_sector(code)
        if sec_daum:
            info["sector"] = sec_daum

    # 4차: KRX KIND 상장법인 업종표 폴백
    if not info["sector"] and code in KIND_SECTOR_MAP:
        info["sector"] = KIND_SECTOR_MAP[code]

    if not info["sector"]:
        info["sector"] = "기타"

    return info


def fetch_market_rise_candidates(market: str, limit: int = 75) -> list[dict]:
    candidates = []
    try:
        url = f"https://m.stock.naver.com/api/stocks/up/{market}?page=1&pageSize={limit}"
        resp = requests.get(url, headers=HEADERS, timeout=15)
        if resp.status_code == 200:
            stocks = resp.json().get("stocks", [])
            for rank_idx, s in enumerate(stocks, start=1):
                code = str(s.get("itemCode", "")).strip()
                name = str(s.get("stockName", "")).strip()
                close_p = parse_number(s.get("closePrice"))
                chg_pct = parse_number(s.get("fluctuationsRatio")) / 100.0
                vol = parse_number(s.get("accumulatedTradingVolume"))
                tv = parse_number(s.get("accumulatedTradingValue"))
                tv_eok = (tv / 1e8) if tv > 10_000_000 else (tv / 100.0)
                if code and name and close_p > 0:
                    candidates.append({
                        "raw_rank": rank_idx,
                        "code": code,
                        "name": name,
                        "market": market,
                        "close": close_p,
                        "chg_pct": chg_pct,
                        "volume": vol,
                        "trading_value_eok": tv_eok,
                    })
    except Exception as e:
        print(f"[{market}] 모바일 API 조회 실패, HTML 폴백 전환: {e}")

    if len(candidates) < 25:
        candidates = []
        sosok = "0" if market == "KOSPI" else "1"
        url = f"https://finance.naver.com/sise/sise_rise.naver?sosok={sosok}"
        resp = requests.get(url, headers=HEADERS, timeout=15)
        resp.encoding = "euc-kr"
        soup = BeautifulSoup(resp.text, "html.parser")
        table = soup.select_one("table.type_2")
        if table:
            rank_idx = 0
            for tr in table.select("tr"):
                a = tr.select_one("a.tltle")
                if not a:
                    continue
                tds = tr.select("td")
                if len(tds) < 7:
                    continue
                href = a.get("href", "")
                m = re.search(r"code=([0-9A-Za-z]{6})", href)
                if not m:
                    continue
                rank_idx += 1
                code = m.group(1)
                name = a.get_text(strip=True)
                close_p = parse_number(tds[2].get_text(strip=True))
                chg_pct = parse_number(tds[4].get_text(strip=True)) / 100.0
                vol = parse_number(tds[5].get_text(strip=True))
                candidates.append({
                    "raw_rank": rank_idx,
                    "code": code,
                    "name": name,
                    "market": market,
                    "close": close_p,
                    "chg_pct": chg_pct,
                    "volume": vol,
                    "trading_value_eok": (close_p * vol) / 1e8,
                })
                if len(candidates) >= limit:
                    break

    return candidates


# ==============================================================================
# 2. 추세추종 지표 계산 · 4분류 · 패턴 판별
# ==============================================================================
def build_weekly_df(df_daily: pd.DataFrame) -> pd.DataFrame:
    tmp = df_daily.copy()
    tmp["dt"] = pd.to_datetime(tmp["date"])
    iso = tmp["dt"].dt.isocalendar()
    tmp["yw"] = iso.year.astype(str) + "-W" + iso.week.astype(str).str.zfill(2)
    w = tmp.groupby("yw", sort=True).agg(
        start_date=("date", "first"),
        end_date=("date", "last"),
        open=("open", "first"),
        high=("high", "max"),
        low=("low", "min"),
        close=("close", "last"),
        volume=("volume", "sum"),
        days=("date", "count"),
    ).reset_index()
    w["wcr"] = (w["close"] - w["low"]) / (w["high"] - w["low"]).replace(0, pd.NA)
    w["wcr"] = w["wcr"].fillna(1.0)
    w["sma4"] = w["close"].rolling(4).mean()
    return w


def analyze_single_stock(cand: dict, basic: dict, index_df: pd.DataFrame, target_date: str) -> dict:
    code = cand["code"]
    df = fetch_daily_ohlcv(code, count=260)
    if df.empty or str(df.iloc[-1]["date"]) != target_date:
        return None

    last = df.iloc[-1]
    prev_close = df.iloc[-2]["close"] if len(df) >= 2 else last["open"]
    close_p = float(last["close"])
    high_p = float(last["high"])
    low_p = float(last["low"])
    open_p = float(last["open"])
    vol = float(last["volume"])
    chg_pct = (close_p - prev_close) / prev_close if prev_close > 0 else cand["chg_pct"]

    est_tv_eok = (close_p * vol) / 1e8
    tv_eok = max(basic.get("trading_value_eok", 0.0), cand.get("trading_value_eok", 0.0), est_tv_eok)

    high52 = max(float(df["high"].tail(250).max()), basic.get("high52", 0.0), high_p)
    low52 = float(df["low"].tail(250).min())
    dd_from_52h = (close_p - high52) / high52 if high52 > 0 else -1.0
    dcr = 1.0 if high_p == low_p else (close_p - low_p) / (high_p - low_p)

    # 이동평균선 (20일선=4주선 대체, 50일선=10주선 대체, 150일선=30주선 대체)
    df["prev_close"] = df["close"].shift(1)
    df["sma20"] = df["close"].rolling(20).mean()
    df["sma50"] = df["close"].rolling(50).mean()
    df["sma150"] = df["close"].rolling(150).mean()

    tr1 = df["high"] - df["low"]
    tr2 = (df["high"] - df["prev_close"]).abs()
    tr3 = (df["low"] - df["prev_close"]).abs()
    df["tr"] = pd.concat([tr1, tr2, tr3], axis=1).max(axis=1)
    df["atr14"] = df["tr"].rolling(14).mean()

    sma20 = float(df["sma20"].iloc[-1]) if pd.notna(df["sma20"].iloc[-1]) else 0.0
    sma50 = float(df["sma50"].iloc[-1]) if pd.notna(df["sma50"].iloc[-1]) else 0.0
    sma150 = float(df["sma150"].iloc[-1]) if pd.notna(df["sma150"].iloc[-1]) else 0.0
    sma150_prev = float(df["sma150"].iloc[-6]) if len(df) >= 156 and pd.notna(df["sma150"].iloc[-6]) else sma150

    is_ipo_2w = "Y" if len(df) <= 10 else "N"
    is_aligned = "Y" if (len(df) >= 150 and close_p > sma50 > sma150 and sma150 >= sma150_prev * 0.995) else "N"

    # 4대 핵심 선별지표 실측
    df["day_range_pct"] = (df["high"] / df["low"].replace(0, pd.NA)) - 1.0
    adr20 = float(df["day_range_pct"].tail(20).mean()) if len(df) >= 20 else float(df["day_range_pct"].mean())
    adr10 = float(df["day_range_pct"].tail(10).mean()) if len(df) >= 10 else adr20

    recent50 = df.tail(50)
    up_vol = float(recent50.loc[recent50["close"] > recent50["prev_close"], "volume"].sum())
    dn_vol = float(recent50.loc[recent50["close"] < recent50["prev_close"], "volume"].sum())
    ud_vol = round(up_vol / dn_vol, 2) if dn_vol > 0 else (9.99 if up_vol > 0 else 0.0)

    merged = pd.merge(df[["date", "close"]], index_df[["date", "close"]], on="date", suffixes=("_s", "_i"))
    rsnh = "N"
    if len(merged) >= 20:
        merged["rs"] = merged["close_s"] / merged["close_i"].replace(0, pd.NA)
        lookback = merged["rs"].tail(130)
        if float(lookback.iloc[-1]) >= float(lookback.max()) * 0.999:
            rsnh = "Y"

    atr14 = float(df["atr14"].iloc[-1]) if pd.notna(df["atr14"].iloc[-1]) else float(df["tr"].mean())
    atr_ext = round((close_p - sma50) / atr14, 2) if (sma50 > 0 and atr14 > 0) else 0.0
    avg_vol_50 = float(recent50["volume"].mean()) if len(recent50) > 0 else vol
    vol_ratio = round(vol / avg_vol_50, 2) if avg_vol_50 > 0 else 1.0

    # 4분류 및 패턴 판정
    if close_p < 2000:
        group, pattern = "탈락", "탈락-저가/유동성"
    elif tv_eok < 50:
        group, pattern = "탈락", "탈락-유동성"
    elif dcr < 0.40:
        group, pattern = "탈락", "탈락-윗꼬리(DCR)"
    elif is_ipo_2w == "Y":
        group, pattern = "B군(신규상장관찰)", "B-신규상장"
    elif dd_from_52h >= -0.25 and is_aligned == "Y":
        group = "A군(타점대기)"
        df_w = build_weekly_df(df)
        pattern = "A-IW"
        if len(df_w) >= 4:
            c3 = df_w["close"].tail(3).values
            if min(c3) > 0 and (max(c3) - min(c3)) / min(c3) <= 0.025:
                pattern = "A-3WT"
            elif close_p <= sma20 * 1.05:
                pattern = "A-재시험"
    elif tv_eok >= 100:
        group = "C군(CC추적)"
        pattern = "C-CC승격" if (sma50 > sma150 > 0) else "C-CC1단계"
    else:
        group, pattern = "탈락", "탈락-역배열"

    if group != "탈락":
        entry_p = krx_up_one_tick(high_p)
        stop_p = krx_round(entry_p * 0.925)
        sl_pct = (entry_p - stop_p) / entry_p if entry_p > 0 else 0.075
        risk_qty = int((ACCOUNT_EQUITY * DEFAULT_RISK_PCT) / max(entry_p - stop_p, 1))
        cap_qty = int((ACCOUNT_EQUITY * MAX_POS_WEIGHT) / entry_p)
        rec_qty = min(risk_qty, cap_qty)
        target_7atr = krx_round(sma50 + 7 * atr14) if (sma50 > 0 and atr14 > 0) else krx_round(entry_p * 1.25)
        target_8atr = krx_round(sma50 + 8 * atr14) if (sma50 > 0 and atr14 > 0) else krx_round(entry_p * 1.30)
    else:
        entry_p, stop_p, sl_pct, rec_qty, target_7atr, target_8atr = None, None, None, 0, None, None

    score = (
        (1 if 0.035 <= adr20 <= 0.08 else 0)
        + (1 if ud_vol >= 1.2 else 0)
        + (1 if rsnh == "Y" else 0)
        + (1 if (sma50 > 0 and atr_ext <= 5.0) else 0)
    )

    if group == "탈락":
        reason_map = {
            "탈락-저가/유동성": f"주가 {int(close_p):,}원(<2,000원) 1차 컷",
            "탈락-유동성": f"거래대금 {tv_eok:.1f}억 (< 50억 유동성 컷)",
            "탈락-윗꼬리(DCR)": f"당일 DCR {dcr*100:.1f}% (< 40% 긴 윗꼬리 컷)",
            "탈락-역배열": f"고점대비 {dd_from_52h*100:.1f}% 역배열 및 거래대금 {tv_eok:.1f}억(<100억)",
        }
        memo = f"{cand['raw_rank']}위 | 탈락: {reason_map.get(pattern, pattern)}"
    elif group == "A군(타점대기)":
        memo = (
            f"{cand['raw_rank']}위 | ★ A군({pattern}) · 50일SMA {int(sma50):,}원, ATR14 {int(atr14):,}원, "
            f"ADR20 {adr20*100:.1f}%, U/D {ud_vol:.2f}, RSNH={rsnh}, 이격 {atr_ext:.2f}ATR · "
            f"예상진입 {entry_p:,} / 손절 {stop_p:,} (-{sl_pct*100:.1f}%, 0.5R {rec_qty}주) · 1차목표 {target_7atr:,}"
        )
    elif group == "B군(신규상장관찰)":
        memo = (
            f"{cand['raw_rank']}위 | B군 신규상장(상장 {len(df)}거래일, {tv_eok:,.1f}억) · "
            f"첫 베이스 형성 후 돌파 대기 · 예상진입 {entry_p:,} / 손절 {stop_p:,} (-{sl_pct*100:.1f}%, 0.5R {rec_qty}주)"
        )
    else:
        memo = (
            f"{cand['raw_rank']}위 | C군 {pattern} · 통합 {tv_eok:,.1f}억, 고점대비 {dd_from_52h*100:.1f}% · "
            f"주봉 HL 확인 대기 · 예상진입 {entry_p:,} / 손절 {stop_p:,} (-{sl_pct*100:.1f}%, 0.5R {rec_qty}주)"
        )

    return {
        "date": target_date, "raw_rank": cand["raw_rank"], "code": code, "name": cand["name"],
        "market": cand["market"], "sector": basic.get("sector", "기타"),
        "short_overheat": basic.get("short_overheat_notice", False),
        "open": open_p, "close": close_p, "chg_pct": chg_pct, "high": high_p, "low": low_p,
        "high52": high52, "low52": low52, "tv_eok": round(tv_eok, 1),
        "dd_from_52h": dd_from_52h, "dcr": dcr, "vol": vol, "vol_ratio": vol_ratio,
        "aligned": is_aligned, "ipo_2w": is_ipo_2w, "group": group, "pattern": pattern,
        "adr20": round(adr20, 4), "adr10": round(adr10, 4),
        "ud_vol": ud_vol, "up_vol_50": up_vol, "dn_vol_50": dn_vol,
        "rsnh": rsnh, "atr_ext": atr_ext, "score": score,
        "sma20": round(sma20, 0), "sma50": round(sma50, 0),
        "sma150": round(sma150, 0), "atr14": round(atr14, 0),
        "entry_p": entry_p, "stop_p": stop_p, "sl_pct": sl_pct, "rec_qty": rec_qty,
        "target_7atr": target_7atr, "target_8atr": target_8atr,
        "memo": memo, "df_daily": df,
    }


def collect_market_top20(market: str, index_df: pd.DataFrame, target_date: str) -> tuple[list[dict], list[dict]]:
    raw_cands = fetch_market_rise_candidates(market, limit=75)
    confirmed, excluded_log = [], []

    for c in raw_cands:
        if len(confirmed) >= 20:
            break
        ex_name, reason = is_preferred_or_excluded_by_name(c["code"], c["name"])
        if ex_name:
            excluded_log.append({"rank": c["raw_rank"], "code": c["code"], "name": c["name"], "reason": reason})
            continue

        basic = fetch_stock_basic_info(c["code"])
        if basic["excluded"]:
            excluded_log.append({"rank": c["raw_rank"], "code": c["code"], "name": c["name"], "reason": basic["exclude_reason"]})
            continue

        analyzed = analyze_single_stock(c, basic, index_df, target_date)
        if analyzed is None:
            excluded_log.append({"rank": c["raw_rank"], "code": c["code"], "name": c["name"], "reason": "정규장 시세 미확정"})
            continue

        confirmed.append(analyzed)
        time.sleep(0.15)

    mapped_cnt = sum(1 for x in confirmed if x["sector"] != "기타")
    sample_secs = ", ".join([f"{x['name']}:{x['sector']}" for x in confirmed[:4]])
    print(f" -> [{market}] 업종 매핑 완료: {mapped_cnt}/{len(confirmed)}종목 ({sample_secs})")
    return confirmed, excluded_log


# ==============================================================================
# 3. Google Apps Script 웹 앱 연동 (매매일지 로드 · 날짜 폴더 업로드)
# ==============================================================================
def gas_call(payload: dict) -> dict:
    url = os.environ.get("GAS_WEBAPP_URL", "").strip()
    secret = os.environ.get("GAS_SECRET", "").strip()
    root_folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "").strip()
    if not url or not secret or not root_folder_id:
        raise ValueError("환경변수 GAS_WEBAPP_URL, GAS_SECRET, GOOGLE_DRIVE_FOLDER_ID 설정을 확인하세요.")
    if not url.endswith("/exec"):
        print(f"[경고] GAS_WEBAPP_URL 이 '/exec' 로 끝나지 않습니다: {url}")

    body = {**payload, "secret": secret, "root_folder_id": root_folder_id}
    resp = requests.post(url, json=body, timeout=90, allow_redirects=True)
    resp.raise_for_status()
    try:
        data = resp.json()
    except ValueError as e:
        raise RuntimeError(
            "Apps Script가 JSON 대신 HTML/일반 텍스트를 반환했습니다. "
            "웹 앱 배포 시 '액세스 권한이 있는 사용자: 모든 사용자' 설정과 '/exec' URL 여부를 확인하세요. "
            f"응답 일부: {resp.text[:300]}"
        ) from e

    if not data.get("ok"):
        raise RuntimeError(f"Apps Script 오류: {data.get('error', data)}")
    return data


def load_latest_journal_via_gas(target_date: str) -> list[dict]:
    ym = target_date.replace("-", "")[:6]
    sheet_name = f"매매일지_{ym}"
    tmp_path = "_prev_journal.xlsx"
    try:
        res = gas_call({"action": "latest_journal", "target_date": target_date})
        if not res.get("found"):
            print("[매매일지 로드] 직전 거래일 파일 없음 (신규 시작)")
            return []

        with open(tmp_path, "wb") as fh:
            fh.write(base64.b64decode(res["content_base64"]))

        wb_val = openpyxl.load_workbook(tmp_path, data_only=True)
        wb_raw = openpyxl.load_workbook(tmp_path, data_only=False)
        if sheet_name not in wb_val.sheetnames:
            print(f"[매매일지 로드] 직전 파일에 '{sheet_name}' 시트 없음 (신규 월 시작)")
            return []

        ws_val = wb_val[sheet_name]
        ws_raw = wb_raw[sheet_name]
        entries = []
        for r in range(5, 105):
            no = ws_val.cell(row=r, column=1).value
            name = ws_val.cell(row=r, column=4).value
            if not no or not name:
                continue

            entry_p = parse_number(ws_val.cell(row=r, column=8).value)
            raw_sl = ws_raw.cell(row=r, column=9).value
            val_sl = ws_val.cell(row=r, column=9).value
            init_sl = parse_number(val_sl) if val_sl not in (None, "") else (
                parse_number(raw_sl) if isinstance(raw_sl, (int, float)) else krx_round(entry_p * 0.925)
            )

            raw_tsl = ws_raw.cell(row=r, column=15).value
            val_tsl = ws_val.cell(row=r, column=15).value
            trail_sl_manual = isinstance(raw_tsl, (int, float))
            trail_sl = parse_number(val_tsl) if val_tsl not in (None, "") else (
                float(raw_tsl) if trail_sl_manual else init_sl
            )

            entries.append({
                "no": int(no),
                "entry_date": str(ws_val.cell(row=r, column=2).value or "")[:10],
                "exit_date": str(ws_val.cell(row=r, column=3).value or "")[:10],
                "name": str(name).strip(),
                "pattern": str(ws_val.cell(row=r, column=5).value or "A-IW"),
                "acct": parse_number(ws_val.cell(row=r, column=6).value) or ACCOUNT_EQUITY,
                "risk_pct": parse_number(ws_val.cell(row=r, column=7).value) or DEFAULT_RISK_PCT,
                "entry_p": entry_p,
                "init_sl": init_sl,
                "qty": int(parse_number(ws_val.cell(row=r, column=12).value)),
                "cur_p": parse_number(ws_val.cell(row=r, column=14).value) or entry_p,
                "trail_sl": trail_sl,
                "trail_sl_manual": trail_sl_manual or (trail_sl > init_sl and init_sl > 0),
                "status": str(ws_val.cell(row=r, column=16).value or "미보유").strip(),
                "target1": parse_number(ws_val.cell(row=r, column=21).value),
            })
        print(f"[매매일지 로드] {res['folder_name']} / {res['filename']} ({len(entries)}건)")
        return entries
    except Exception as e:
        print(f"[매매일지 로드 참고] 직전 일지 로드 스킵: {e}")
        return []
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def upload_xlsx_via_gas(date_str: str, local_path: str) -> str:
    with open(local_path, "rb") as fh:
        b64 = base64.b64encode(fh.read()).decode("ascii")
    res = gas_call({
        "action": "upload",
        "date_str": date_str,
        "filename": os.path.basename(local_path),
        "content_base64": b64,
    })
    return res.get("link", "")


def lookup_code_by_name(stock_name: str) -> str:
    try:
        r = requests.get(
            "https://ac.stock.naver.com/ac",
            params={"q": stock_name, "target": "stock"},
            headers=HEADERS,
            timeout=10,
        )
        if r.status_code == 200:
            for item in r.json().get("items", []):
                if item.get("name") == stock_name and item.get("nationCode") == "KOR":
                    return str(item.get("code", ""))
    except Exception:
        pass
    return ""


def update_journal_entries(entries: list[dict], new_a_stocks: list[dict], target_date: str) -> list[dict]:
    updated, active_names = [], set()
    for e in entries:
        e = dict(e)
        status = e["status"]
        if status in ("보유중", "미보유") and e["entry_date"] < target_date:
            active_names.add(e["name"])
            code = lookup_code_by_name(e["name"])
            if code:
                df = fetch_daily_ohlcv(code, count=5)
                if not df.empty and str(df.iloc[-1]["date"]) == target_date:
                    row = df.iloc[-1]
                    open_p, low_p, close_p = float(row["open"]), float(row["low"]), float(row["close"])
                    applied_sl = e["trail_sl"] if e["trail_sl"] > 0 else (
                        e["init_sl"] if e["init_sl"] > 0 else krx_round(e["entry_p"] * 0.925)
                    )
                    if low_p <= applied_sl:
                        e["exit_date"] = target_date
                        e["cur_p"] = open_p if open_p < applied_sl else applied_sl
                        e["status"] = "청산" if status == "보유중" else "가상청산"
                    else:
                        e["cur_p"] = close_p
        updated.append(e)

    next_no = max([x["no"] for x in updated], default=0) + 1
    for st in new_a_stocks:
        if st["name"] in active_names:
            continue
        entry_p = st["close"]
        init_sl = krx_round(entry_p * 0.925)
        risk_qty = int((ACCOUNT_EQUITY * DEFAULT_RISK_PCT) / max(entry_p - init_sl, 1))
        cap_qty = int((ACCOUNT_EQUITY * MAX_POS_WEIGHT) / entry_p)
        updated.append({
            "no": next_no, "entry_date": target_date, "exit_date": "",
            "name": st["name"], "pattern": st["pattern"],
            "acct": ACCOUNT_EQUITY, "risk_pct": DEFAULT_RISK_PCT,
            "entry_p": entry_p, "init_sl": init_sl, "qty": min(risk_qty, cap_qty),
            "cur_p": entry_p, "trail_sl": init_sl, "trail_sl_manual": False,
            "status": "미보유",
            "target1": st["target_7atr"] or krx_round(entry_p * 1.25),
        })
        active_names.add(st["name"])
        next_no += 1

    return updated


# ==============================================================================
# 4. 5시트 메인 엑셀 생성 (기존 템플릿 양식 100% 복원 · 코스피/코스닥 분리)
# ==============================================================================
def build_main_workbook(
    market_kr: str,
    target_date: str,
    top20: list[dict],
    excluded_log: list[dict],
    journal_entries: list[dict],
    kospi_df: pd.DataFrame,
    kosdaq_df: pd.DataFrame,
) -> str:
    wb = openpyxl.Workbook()
    cache_map = {}
    mmdd = target_date.replace("-", "")[4:8]
    yyyymm = target_date.replace("-", "")[:6]
    sheet1_name = f"1_일일스크리닝_{mmdd}"
    journal_name = f"매매일지_{yyyymm}"

    k_last, k_prev = kospi_df.iloc[-1], kospi_df.iloc[-2]
    q_last, q_prev = kosdaq_df.iloc[-1], kosdaq_df.iloc[-2]
    k_chg = (k_last["close"] - k_prev["close"]) / k_prev["close"] * 100
    q_chg = (q_last["close"] - q_prev["close"]) / q_prev["close"] * 100

    sec_map = {}
    for st in top20:
        s = st["sector"]
        sec_map.setdefault(s, []).append(st)
    top_secs = sorted(
        sec_map.items(),
        key=lambda kv: (-len(kv[1]), -sum(1 for x in kv[1] if x["group"] == "A군(타점대기)")),
    )[:7]

    # --- Sheet 0: 0_시장진단_포스처 ---
    ws0 = wb.active
    ws0.title = "0_시장진단_포스처"
    ws0.merge_cells("A1:K1")
    ws0["A1"] = f"추세추종 v3 — {target_date} {market_kr} 시장 환경 진단 · 랠리 품질 9대 점검 · 5단계 포스처 (0_시장진단_포스처)"
    style_range(ws0, 1, 1, 11, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws0.row_dimensions[1].height = 30

    ws0.merge_cells("A2:K2")
    ws0["A2"] = f"원칙: 개별 종목 차트를 보기 전에 반드시 ① 랠리 품질 9대 기준, ② 스트레스 테스트/호재 반응, ③ 섹터 건강도를 먼저 점검하세요. | 마감({target_date}): 코스피 {k_last['close']:,.2f}({k_chg:+.2f}%) · 코스닥 {q_last['close']:,.2f}({q_chg:+.2f}%)"
    style_range(ws0, 1, 2, 11, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)
    ws0.row_dimensions[2].height = 22

    ws0.merge_cells("A4:E4")
    ws0["A4"] = "1. 스트레스 테스트 · 기대치 파괴 & 매매 모드 판별"
    style_range(ws0, 1, 4, 5, 4, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws0["A5"], ws0["B5"] = "진단 항목", "현재 상태 (드롭다운)"
    ws0.merge_cells("C5:E5")
    ws0["C5"] = f"세부 해석 및 {target_date} 기준 메모"
    style_range(ws0, 1, 5, 5, 5, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    a_cnt = sum(1 for x in top20 if x["group"] == "A군(타점대기)")
    top_sec_names = ", ".join([x[0] for x in top_secs[:3]]) or "해당없음"
    rally_items = [
        (1, "신규 돌파의 후속 강세 유지", "충족(Met)" if a_cnt >= 2 else "형성중(Forming)", f"{target_date} {market_kr} A군(52주 신고가 근접 정배열) {a_cnt}종목 출현"),
        (2, "FTD 이후 52주 신고가 > 신저가 지속", "형성중(Forming)", f"코스피 {k_last['close']:,.2f}({k_chg:+.2f}%) · 코스닥 {q_last['close']:,.2f}({q_chg:+.2f}%) 마감"),
        (3, "유동성 복귀에 따른 일간 변동폭 축소", "미충족(Not Met)", "개별 주도주 일중 변동성(ADR) 확대 구간 여부 지속 점검"),
        (4, "고성장 그룹의 시장 주도", "충족(Met)" if a_cnt >= 1 else "형성중(Forming)", f"당일 {market_kr} 상위 업종 군집: {top_sec_names}"),
        (5, "오버나잇 갭 1% 미만 축소", "형성중(Forming)", "지수 시초가 갭 안정 여부 지속 점검"),
        (6, "결정적인 주봉 양봉 (Decisive Candle)", "충족(Met)" if (k_chg > 0 and q_chg > 0) else "형성중(Forming)", f"{target_date} 지수 종가 흐름 반영"),
        (7, "주도 성장 섹터의 30주선 회복 및 유지", "충족(Met)", "주도 섹터 내 150일선(30주선) 상회 유지 여부 점검"),
        (8, "하락 주도 섹터 20일선(4주선) 돌파", "형성중(Forming)", "주요 하락 업종 단기 추세 전환 테스트 구간"),
        (9, "약세(눌림) 시 즉각적인 매수 유입", "형성중(Forming)", "장중 눌림목 지지 및 스트레스 테스트 지속 관찰"),
    ]
    met_cnt = sum(1 for r in rally_items if r[2] == "충족(Met)")
    form_cnt = sum(1 for r in rally_items if r[2] == "형성중(Forming)")
    exec_mode_str = "공격모드(Step 3~5: 1.0R 정상)" if met_cnt >= 6 else "테스트모드(Step 2: 0.5R 파일럿)"

    s1_rows = [
        ("첫 스트레스 테스트 (갭하락일)", "통과(음전->양전)", "초기 반등 후 첫 갭하락일 매수 유입 여부 (실패 시 부정적 기대치 파괴 → 현금 확보)", True, None),
        ("실적/호재 반응 (Catalyst)", "혼조(선별적)", "좋은 뉴스/실적에 매도가 쏟아지면 '호재에매도(경고)' 선택 → RS 추적 전용", True, None),
        ("3:1 브레드스 스러스트 (+4%/-4%)", "미발생", "약세장 돌파 전환 트리거: 하루 +4%↑ vs -4%↓ 비율 3:1 이상 출현 여부", True, None),
        ("랠리 품질 9대 점수 (자동)", '=COUNTIF(C14:C22,"충족(Met)")&"충족 / "&COUNTIF(C14:C22,"형성중(Forming)")&"형성중"', "하단 9대 체크리스트 실시간 집계 (6개 이상 충족 시 본격 추세 확증)", False, f"{met_cnt}충족 / {form_cnt}형성중"),
        ("★ 시장 환경 실행 모드 (자동)", '=IF(OR(B6="실패(기대치파괴)",B7="호재에매도(경고)"),"RS추적전용(Step 1: 매수중단)",IF(COUNTIF(C14:C22,"충족(Met)")>=6,"공격모드(Step 3~5: 1.0R 정상)","테스트모드(Step 2: 0.5R 파일럿)"))', "예측 배제: 시장이 보상을 증명할 때만 노출도 확대 (Step 2 권장 15~35%)", False, exec_mode_str),
    ]
    for idx, (item, val, memo, is_inp, cached) in enumerate(s1_rows, start=6):
        ws0[f"A{idx}"], ws0[f"B{idx}"] = item, val
        if cached is not None:
            set_cached(cache_map, ws0.title, f"B{idx}", cached)
        ws0.merge_cells(f"C{idx}:E{idx}")
        ws0[f"C{idx}"] = memo
        style_range(ws0, 1, idx, 5, idx, font=FONT_BOLD if idx == 10 else FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws0[f"B{idx}"].alignment = ALIGN_C
        if is_inp:
            ws0[f"B{idx}"].fill = FILL_YELLOW
        elif idx == 10:
            ws0[f"B{idx}"].fill = PatternFill("solid", fgColor=YELLOW_BG)
            ws0[f"B{idx}"].font = Font(name="Malgun Gothic", size=9.5, bold=True, color=YELLOW_TXT)
        ws0.row_dimensions[idx].height = 24

    ws0.merge_cells("G4:K4")
    ws0["G4"] = f"4. 섹터 반등 건강도 판별 ({target_date} {market_kr} 상위 업종)"
    style_range(ws0, 7, 4, 11, 4, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for i, h in enumerate(["섹터 / 업종명", "50일선(10주) 상회%", "150일선(30주) 상회%", "52주 신고가 (Y/N)", "건강도 자동 판정 (수식)"], start=7):
        ws0.cell(row=5, column=i, value=h)
    style_range(ws0, 7, 5, 11, 5, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    for idx, (sec_name, st_list) in enumerate(top_secs, start=6):
        n_s = len(st_list)
        pct_50 = sum(1 for x in st_list if x["sma50"] > 0 and x["close"] > x["sma50"]) / n_s
        pct_150 = sum(1 for x in st_list if x["sma150"] > 0 and x["close"] > x["sma150"]) / n_s
        has_nh = "Y" if any(x["dd_from_52h"] >= -0.05 or x["group"] == "A군(타점대기)" for x in st_list) else "N"
        health_lbl = (
            "건강(Green: 주도섹터)" if (pct_50 >= 0.6 and pct_150 >= 0.6 and has_nh == "Y")
            else ("보통(Yellow: 선별관찰)" if (pct_50 >= 0.4 and pct_150 >= 0.4) else "위험(Red: 과매도/투기)")
        )
        ws0.cell(row=idx, column=7, value=f"{sec_name} ({n_s}종목)")
        ws0.cell(row=idx, column=8, value=pct_50).number_format = "0.0%"
        ws0.cell(row=idx, column=9, value=pct_150).number_format = "0.0%"
        ws0.cell(row=idx, column=10, value=has_nh)
        ws0.cell(row=idx, column=11, value=f'=IF(AND(H{idx}>=0.6,I{idx}>=0.6,J{idx}="Y"),"건강(Green: 주도섹터)",IF(AND(H{idx}>=0.4,I{idx}>=0.4),"보통(Yellow: 선별관찰)","위험(Red: 과매도/투기)"))')
        set_cached(cache_map, ws0.title, f"K{idx}", health_lbl)
        style_range(ws0, 7, idx, 11, idx, font=FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws0.cell(row=idx, column=7).alignment = ALIGN_L
        if idx > 10:
            ws0.row_dimensions[idx].height = 22

    ws0.conditional_formatting.add("K6:K12", CellIsRule(operator="equal", formula=['"건강(Green: 주도섹터)"'], fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(bold=True, color=GREEN_TXT)))
    ws0.conditional_formatting.add("K6:K12", CellIsRule(operator="equal", formula=['"보통(Yellow: 선별관찰)"'], fill=PatternFill("solid", fgColor=YELLOW_BG), font=Font(bold=True, color=YELLOW_TXT)))
    ws0.conditional_formatting.add("K6:K12", CellIsRule(operator="equal", formula=['"위험(Red: 과매도/투기)"'], fill=PatternFill("solid", fgColor=RED_BG), font=Font(bold=True, color=RED_TXT)))

    ws0.merge_cells("A12:F12")
    ws0["A12"] = f"2. 랠리 품질 9대 체크리스트 (Rally Quality Checklist — {target_date} 기준)"
    style_range(ws0, 1, 12, 6, 12, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws0["A13"], ws0["B13"], ws0["C13"] = "No", "랠리 품질 검증 항목", "현재 판정 (드롭다운)"
    ws0.merge_cells("D13:K13")
    ws0["D13"] = f"판단 기준 및 {target_date} 시장 관찰 메모"
    style_range(ws0, 1, 13, 11, 13, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    for idx, (no, title, st_val, memo) in enumerate(rally_items, start=14):
        ws0[f"A{idx}"], ws0[f"B{idx}"], ws0[f"C{idx}"] = no, title, st_val
        ws0.merge_cells(f"D{idx}:K{idx}")
        ws0[f"D{idx}"] = memo
        style_range(ws0, 1, idx, 11, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws0[f"A{idx}"].alignment = ALIGN_C
        ws0[f"C{idx}"].alignment = ALIGN_C
        ws0[f"C{idx}"].fill = FILL_YELLOW
        ws0.row_dimensions[idx].height = 22

    ws0.merge_cells("A24:K24")
    ws0["A24"] = "3. 5단계 포스처(Posture) & 점진적 노출(Progressive Exposure) 기준표"
    style_range(ws0, 1, 24, 11, 24, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws0["A25"], ws0["B25"], ws0["C25"], ws0["D25"] = "포스처 단계", "신호등", "권장 노출도", "허용 리스크"
    ws0.merge_cells("E25:K25")
    ws0["E25"] = "핵심 실행 전술"
    style_range(ws0, 1, 25, 11, 25, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)
    postures = [
        ("Step 1: Defensive", "RED", "0% ~ 10%", "0% (중단)", "현금 90~100%, Open Heat 2%↓, 약세장 RS 리스트 추적 전용"),
        ("Step 2: Testing", "YELLOW", "15% ~ 35%", "0.5R", "초기 반등/휩소 구간: 돌파 추격 금지, 주도 섹터 수축·눌림 파일럿"),
        ("Step 3: Building", "GREEN", "40% ~ 60%", "0.75~1.0R", "+1R 쿠션 확보 & 스트레스 테스트 통과 시 핵심 주도주 비중 확대"),
        ("Step 4: Pressing", "GREEN", "65% ~ 85%", "1.0R", "브레드스 확산 확인: 정피라미드 불타기 & 20일/50일선 트레일링"),
        ("Step 5: Full Offense", "GREEN", "90% ~ 100%", "1.0R", "강한 추세 극대화 (Open Heat 5%↓, 7~8ATR 과열 시 강세 분할 익절)"),
    ]
    for idx, (step, sig, exp, rsk, tact) in enumerate(postures, start=26):
        ws0[f"A{idx}"], ws0[f"B{idx}"], ws0[f"C{idx}"], ws0[f"D{idx}"] = step, sig, exp, rsk
        ws0.merge_cells(f"E{idx}:K{idx}")
        ws0[f"E{idx}"] = tact
        style_range(ws0, 1, idx, 11, idx, font=FONT_BOLD if idx == 27 else FONT_DATA, fill=PatternFill("solid", fgColor=YELLOW_BG) if idx == 27 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws0[f"A{idx}"].alignment = ALIGN_L
        ws0[f"E{idx}"].alignment = ALIGN_L
        ws0.row_dimensions[idx].height = 22

    dv_r = DataValidation(type="list", formula1='"충족(Met),형성중(Forming),미충족(Not Met)"', allow_blank=True)
    ws0.add_data_validation(dv_r)
    dv_r.add("C14:C22")
    for i, w in enumerate([28, 22, 18, 16, 16, 4, 24, 15, 15, 15, 22], start=1):
        ws0.column_dimensions[get_column_letter(i)].width = w
    ws0.freeze_panes = "A3"

    # --- Sheet 1: 1_일일스크리닝_MMDD ---
    ws1 = wb.create_sheet(sheet1_name)
    ws1.merge_cells("A1:AA1")
    ws1["A1"] = f"추세추종 v3 — {target_date} 정규장 종가 기준 {market_kr} 상승률 TOP 20 스크리닝 ({sheet1_name})"
    style_range(ws1, 1, 1, 27, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws1.row_dimensions[1].height = 30

    ex_summary = ", ".join([f"{x['name']}({x['reason']})" for x in excluded_log[:6]])
    if len(excluded_log) > 6:
        ex_summary += f" 외 {len(excluded_log)-6}종목"
    ws1.merge_cells("A2:T2")
    ws1["A2"] = f"기준: 네이버 증권 {market_kr} 정규장 상승률 TOP 20 (제외 {len(excluded_log)}종목 순차 대체: {ex_summary or '없음'}) | 계좌 10,000,000원(비중상한 25%, Step 2 0.5R)"
    style_range(ws1, 1, 2, 20, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)

    ws1.merge_cells("U2:AA2")
    ws1["U2"] = '="현재 시장 모드: "&\'0_시장진단_포스처\'!B10'
    set_cached(cache_map, ws1.title, "U2", f"현재 시장 모드: {exec_mode_str}")
    style_range(ws1, 21, 2, 27, 2, font=Font(name="Malgun Gothic", size=9.5, bold=True, color=YELLOW_TXT), fill=PatternFill("solid", fgColor=YELLOW_BG), alignment=ALIGN_C)
    ws1.row_dimensions[2].height = 24

    ws1.merge_cells("A3:P3"); ws1["A3"] = f"1. {target_date} {market_kr} 상승률 TOP 20 & 4분류 (A군 / B군 / C군 / 탈락)"
    style_range(ws1, 1, 3, 16, 3, font=FONT_SEC, fill=FILL_SEC, border=BORDER_ALL, alignment=ALIGN_L)
    ws1.merge_cells("Q3:U3"); ws1["Q3"] = "2. ★ 4대 선별지표 (50거래일 실측)"
    style_range(ws1, 17, 3, 21, 3, font=FONT_SEC, fill=PatternFill("solid", fgColor=BLUE_BG), border=BORDER_ALL, alignment=ALIGN_C)
    ws1.merge_cells("V3:AA3"); ws1["V3"] = "3. 조건부 타점 · 8% 리스크 & 최종 진입 판정"
    style_range(ws1, 22, 3, 27, 3, font=FONT_SEC, fill=PatternFill("solid", fgColor=GREEN_BG), border=BORDER_ALL, alignment=ALIGN_C)

    headers_s1 = [
        "기준일", "종목코드", "종목명", "시장", "테마/섹터",
        "종가(원)", "등락률", "고가(원)", "저가(원)", "52주 고가",
        "거래대금\n(통합,억원)", "52주 고점대비\n(수식)", "당일 DCR\n(수식)", "정배열\n(50>150)", "신규상장\n2주내",
        "자동 분류\n(수식)", "ADR%\n(20일)", "U/D Vol\n(50일)", "RSNH\n(26주)", "50일선 ATR\n이격도",
        "지표점수\n(수식)", "예상 진입가\n(원)", "예상 손절가\n(원)", "예상 손절폭\n(수식)", "최종 진입 판정\n(수식)",
        "수급 · 섹터건강도 · 타점 전략 메모", "등급/패턴"
    ]
    for ci, h in enumerate(headers_s1, start=1):
        ws1.cell(row=4, column=ci, value=h)
    style_range(ws1, 1, 4, 27, 4, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)
    ws1.row_dimensions[4].height = 30

    for idx in range(5, 25):
        pos = idx - 5
        if pos < len(top20):
            st = top20[pos]
            ws1.cell(row=idx, column=1, value=st["date"])
            ws1.cell(row=idx, column=2, value=st["code"])
            ws1.cell(row=idx, column=3, value=st["name"])
            ws1.cell(row=idx, column=4, value=st["market"])
            ws1.cell(row=idx, column=5, value=st["sector"])
            ws1.cell(row=idx, column=6, value=st["close"]).number_format = "#,##0"
            ws1.cell(row=idx, column=7, value=st["chg_pct"]).number_format = "+0.0%;-0.0%;0.0%"
            ws1.cell(row=idx, column=8, value=st["high"]).number_format = "#,##0"
            ws1.cell(row=idx, column=9, value=st["low"]).number_format = "#,##0"
            ws1.cell(row=idx, column=10, value=st["high52"]).number_format = "#,##0"
            ws1.cell(row=idx, column=11, value=st["tv_eok"]).number_format = "#,##0.0"
            ws1.cell(row=idx, column=14, value=st["aligned"])
            ws1.cell(row=idx, column=15, value=st["ipo_2w"])
            if st["group"] == "A군(타점대기)":
                ws1.cell(row=idx, column=17, value=st["adr20"]).number_format = "0.0%"
                ws1.cell(row=idx, column=18, value=st["ud_vol"]).number_format = "0.00"
                ws1.cell(row=idx, column=19, value=st["rsnh"])
                ws1.cell(row=idx, column=20, value=st["atr_ext"]).number_format = '0.00"배"'
            if st["entry_p"] is not None:
                ws1.cell(row=idx, column=22, value=st["entry_p"]).number_format = "#,##0"
                ws1.cell(row=idx, column=23, value=st["stop_p"]).number_format = "#,##0"
            ws1.cell(row=idx, column=26, value=st["memo"])
            ws1.cell(row=idx, column=27, value=st["pattern"])

            set_cached(cache_map, ws1.title, f"L{idx}", st["dd_from_52h"])
            set_cached(cache_map, ws1.title, f"M{idx}", st["dcr"])
            set_cached(cache_map, ws1.title, f"P{idx}", st["group"])
            set_cached(cache_map, ws1.title, f"U{idx}", f"{st['score']}/4" if st["group"] == "A군(타점대기)" else "0/4")
            if st["sl_pct"] is not None:
                set_cached(cache_map, ws1.title, f"X{idx}", st["sl_pct"])
            if st["group"] == "탈락":
                final_j = "탈락제외"
            elif st["group"] == "B군(신규상장관찰)":
                final_j = "B군관찰(첫베이스대기)"
            elif st["group"] == "C군(CC추적)":
                final_j = "CC관찰(매수보류)"
            elif st["sl_pct"] > 0.08 or st["atr_ext"] > 7:
                final_j = "추격금지(리스크/과열)"
            elif st["score"] >= 3:
                final_j = "최우선진입(S)"
            elif st["score"] == 2:
                final_j = "진입가능(A)"
            else:
                final_j = "보류(지표미달)"
            set_cached(cache_map, ws1.title, f"Y{idx}", final_j)

        ws1.cell(row=idx, column=12, value=f'=IF(J{idx}="","",(F{idx}-J{idx})/J{idx})').number_format = "0.0%"
        ws1.cell(row=idx, column=13, value=f'=IF(F{idx}="","",IF(H{idx}=I{idx},1,(F{idx}-I{idx})/(H{idx}-I{idx})))').number_format = "0.0%"
        ws1.cell(row=idx, column=16, value=f'=IF(C{idx}="","",IF(OR(F{idx}<2000,K{idx}<50,M{idx}<0.4),"탈락",IF(O{idx}="Y","B군(신규상장관찰)",IF(AND(L{idx}>=-0.25,N{idx}="Y"),"A군(타점대기)",IF(K{idx}>=100,"C군(CC추적)","탈락")))))')
        ws1.cell(row=idx, column=21, value=f'=IF(C{idx}="","",IF(AND(ISNUMBER(Q{idx}),Q{idx}>=0.035,Q{idx}<=0.08),1,0)+IF(AND(ISNUMBER(R{idx}),R{idx}>=1.2),1,0)+IF(S{idx}="Y",1,0)+IF(AND(ISNUMBER(T{idx}),T{idx}<=5),1,0)&"/4")')
        ws1.cell(row=idx, column=24, value=f'=IF(OR(V{idx}="",W{idx}=""),"",(V{idx}-W{idx})/V{idx})').number_format = "0.0%"
        ws1.cell(row=idx, column=25, value=f'=IF(P{idx}="","",IF(P{idx}="탈락","탈락제외",IF(P{idx}="B군(신규상장관찰)","B군관찰(첫베이스대기)",IF(P{idx}="C군(CC추적)","CC관찰(매수보류)",IF(OR(X{idx}>0.08,AND(ISNUMBER(T{idx}),T{idx}>7)),"추격금지(리스크/과열)",IF(COUNTA(Q{idx}:T{idx})<4,"1차통과(지표확인)",IF(VALUE(LEFT(U{idx},1))>=3,"최우선진입(S)",IF(VALUE(LEFT(U{idx},1))=2,"진입가능(A)","보류(지표미달)"))))))))')

        style_range(ws1, 1, idx, 27, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws1.cell(row=idx, column=3).alignment = ALIGN_L
        ws1.cell(row=idx, column=3).font = FONT_BOLD
        ws1.cell(row=idx, column=5).alignment = ALIGN_L
        ws1.cell(row=idx, column=26).alignment = ALIGN_L
        for nc in [6, 7, 8, 9, 10, 11, 12, 13, 22, 23, 24]:
            ws1.cell(row=idx, column=nc).alignment = ALIGN_R
        ws1.row_dimensions[idx].height = 24

    ws1.conditional_formatting.add("P5:P24", CellIsRule(operator="equal", formula=['"A군(타점대기)"'], fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(bold=True, color=GREEN_TXT)))
    ws1.conditional_formatting.add("P5:P24", CellIsRule(operator="equal", formula=['"B군(신규상장관찰)"'], fill=PatternFill("solid", fgColor=BLUE_BG), font=Font(bold=True, color=BLUE_TXT)))
    ws1.conditional_formatting.add("P5:P24", CellIsRule(operator="equal", formula=['"C군(CC추적)"'], fill=PatternFill("solid", fgColor=YELLOW_BG), font=Font(bold=True, color=YELLOW_TXT)))
    ws1.conditional_formatting.add("P5:P24", CellIsRule(operator="equal", formula=['"탈락"'], fill=PatternFill("solid", fgColor=GRAY_BG), font=Font(color=GRAY_TXT)))

    ws1.merge_cells("A26:AA26"); ws1["A26"] = "4. 추세추종 v3 전체 등급 · 패턴 주석표 (용어 및 대응 기준)"
    style_range(ws1, 1, 26, 27, 26, font=FONT_SEC, fill=FILL_SEC, border=BORDER_ALL, alignment=ALIGN_L)
    ws1.merge_cells("A27:C27"); ws1["A27"] = "등급/패턴 코드"
    ws1.merge_cells("D27:F27"); ws1["D27"] = "패턴 명칭"
    ws1.merge_cells("G27:P27"); ws1["G27"] = "핵심 구조 및 판별 기준"
    ws1.merge_cells("Q27:AA27"); ws1["Q27"] = "매수 트리거 · 대응 전략"
    style_range(ws1, 1, 27, 27, 27, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    legends = [
        ("A-IW", "인사이드 위크 (Inside Week)", "직전 강한 주봉 양봉 범위 내에 이번 주 고·저가가 수축하고 거래량이 감소하며 WCR 50% 이상으로 마감한 응축 패턴", "인사이드 위크 주봉 고점 상향 돌파(+0.1~0.5% 버퍼) 시 진입, 주봉 저점 이탈 시 손절(8% 한도)"),
        ("A-3WT", "3주 타이트 (3-Weeks Tight)", "3주 연속 주봉 종가 격차가 1.5% 이내(고변동 한국장 2.0~2.5%)로 좁게 밀집하며 50일선(10주선) 위에서 지지받는 패턴", "3주 수축 구간 최고점 거래량 동반 돌파 시 진입, 수축 구간 최저점 또는 50일선 이탈 시 손절"),
        ("A-재시험", "저항→지지 전환 (S/R Flip)", "대량 거래 돌파 후 거래량이 감소하며 기존 피봇 라인을 재시험하고 20일·50일선 이중 지지를 받는 패턴", "피봇 터치 후 반등 양봉 또는 직전 고점 돌파 시 진입, 피봇 하단 2~3% 또는 주봉 아래꼬리 저점 손절"),
        ("B-신규상장", "신규상장 관찰 (IPO 베이스)", "상장 2주 이내 극고변동성(ADR 20%+) 종목으로 주봉 이평선 이력이 부족해 추격 매수 위험이 큰 구간", "즉시 진입 금지. 첫 베이스(수축·지지 구간) 형성 및 변동폭 안정화 확인 전까지 별도 관찰"),
        ("C-CC1단계", "성격 변화 1단계 (Character Change)", "장기 하락·역배열 구간(52주 고점 대비 -30% 이하)에서 대량 거래(100억~500억+)와 수급으로 첫 반등이 출현한 단계", "즉시 매수 금지. C_CC추적 폴더에서 주봉 저점 높이기(Higher Low) 형성 여부 추적"),
        ("C-CC승격", "성격 변화 승격 (CC→A군)", "CC 1단계 이후 1) 대량 거래 반등, 2) 주봉 저점 높이기(HL), 3) 첫 20일·50일선 지지 3가지 증거가 모두 확인된 단계", "A_타점대기 승격 후 첫 지지 이평선 반등 또는 단기 피봇 돌파 시 진입, 직전 HL 저점 하단 손절"),
        ("피라미딩", "정피라미드 불타기 (Pyramiding)", "1차 진입가 대비 +5~10%(또는 +1R) 수익 쿠션 확보 상태에서 20일·50일선 눌림 또는 단기 수축 돌파가 재출현한 구간", "50%→30%→20% 또는 60%→40% 추가 매수 후 전체 평단 직상단으로 스탑 상향(Free Roll 전환)"),
        ("탈락-유동성 / 저가", "유동성·저가주 탈락 컷", "당일 통합(KRX+NXT) 거래대금 50억 원 미만 또는 주가 2,000원 미만(초저가주)에 해당하는 1차 즉시 탈락 대상", "매매 및 차트 재확인 즉시 제외"),
        ("탈락-윗꼬리(DCR)", "긴 윗꼬리 탈락 컷 (DCR < 40%)", "장중 급등 후 고점 매물 출회로 당일 종가가 일중 변동폭의 하위 40% 미만에서 마감한 분배형 캔들", "추격 매수 금지 및 즉시 제외"),
        ("탈락-역배열", "역배열·단발성 급등 탈락", "52주 고점 대비 -25% 초과 또는 정배열 미충족 상태이면서 C군 대량 거래 기준(100억 원 이상)도 미달한 단발성 급등주", "차트 재확인 금지 및 제외"),
    ]
    for idx, (c_l, n_l, d_l, s_l) in enumerate(legends, start=28):
        ws1.merge_cells(f"A{idx}:C{idx}"); ws1[f"A{idx}"] = c_l
        ws1.merge_cells(f"D{idx}:F{idx}"); ws1[f"D{idx}"] = n_l
        ws1.merge_cells(f"G{idx}:P{idx}"); ws1[f"G{idx}"] = d_l
        ws1.merge_cells(f"Q{idx}:AA{idx}"); ws1[f"Q{idx}"] = s_l
        style_range(ws1, 1, idx, 27, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws1[f"A{idx}"].alignment = ALIGN_C
        ws1[f"A{idx}"].font = FONT_BOLD
        ws1.row_dimensions[idx].height = 24

    for i, w in enumerate([11, 9, 17, 9, 18, 10, 8, 10, 10, 11, 13, 11, 9, 9, 8, 16, 10, 10, 8, 10, 8, 11, 11, 10, 18, 52, 15], start=1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    ws1.freeze_panes = "D5"
    ws1.auto_filter.ref = "A4:AA24"

    # --- Sheet 2: 매매일지_YYYYMM ---
    ws2 = wb.create_sheet(journal_name)
    ws2.merge_cells("A1:U1")
    ws2["A1"] = f"추세추종 v3 — 실전 매매일지 & 1% 사이징(25% 상한) · Open Heat 관리 ({journal_name} · {target_date} 기준)"
    style_range(ws2, 1, 1, 21, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws2.row_dimensions[1].height = 30

    ws2.merge_cells("A2:U2")
    ws2["A2"] = "원칙: 편입 종목은 청산 후에도 삭제하지 않고 월별 탭(매매일지_YYYYMM)으로 보존 관리합니다. 기준 계좌총액 10,000,000원 (Step 2 0.5R=50,000원 / 기본 1R=100,000원, 25% 비중 상한=2,500,000원)."
    style_range(ws2, 1, 2, 21, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)

    headers_s2 = [
        "No", "진입일", "청산일\n(보유시 공란)", "종목명", "등급/패턴",
        "진입당시\n계좌총액(원)", "허용 리스크\n(%)", "진입가\n(평단)", "초기 손절가\n(-7.5% 수식)", "초기 손절폭\n(수식)",
        "권장 매수수량\n(1R·25%상한)", "실제 매수\n수량(주)", "총 매수금액\n(수식)", "현재가 /\n청산가", "현재 트레일링\n스탑(갱신)",
        "보유 상태\n(실제/가상)", "평가·실현\n손익(원)", "수익률\n(수식)", "R배수\n(손익비)", "열린 리스크\nOpen Heat(원)",
        "1차 목표가\n(50일선+7ATR)"
    ]
    for ci, h in enumerate(headers_s2, start=1):
        ws2.cell(row=4, column=ci, value=h)
    style_range(ws2, 1, 4, 21, 4, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)
    ws2.row_dimensions[4].height = 32

    for r in range(5, 105):
        ws2.cell(row=r, column=9, value=krx_sl_formula(r)).number_format = "#,##0"
        ws2.cell(row=r, column=10, value=f'=IF(OR(H{r}="",I{r}=""),"",(H{r}-I{r})/H{r})').number_format = "0.0%"
        ws2.cell(row=r, column=11, value=f'=IF(OR(A{r}="",H{r}="",I{r}="",H{r}<=I{r}),"",MIN(INT((F{r}*G{r})/(H{r}-I{r})),INT((F{r}*0.25)/H{r})))').number_format = "#,##0"
        ws2.cell(row=r, column=13, value=f'=IF(OR(H{r}="",L{r}=""),"",H{r}*L{r})').number_format = "#,##0"
        ws2.cell(row=r, column=15, value=f'=IF(I{r}="","",I{r})').number_format = "#,##0"
        ws2.cell(row=r, column=17, value=f'=IF(OR(H{r}="",L{r}="",N{r}=""),"",(N{r}-H{r})*L{r})').number_format = "+#,##0;-#,##0;0"
        ws2.cell(row=r, column=18, value=f'=IF(OR(H{r}="",N{r}=""),"",(N{r}-H{r})/H{r})').number_format = "+0.0%;-0.0%;0.0%"
        ws2.cell(row=r, column=19, value=f'=IF(OR(H{r}="",I{r}="",N{r}="",H{r}<=I{r}),"",(N{r}-H{r})/(H{r}-I{r}))').number_format = '+0.00"R";-0.00"R";0.00"R"'
        ws2.cell(row=r, column=20, value=f'=IF(P{r}="보유중",MAX(0,(H{r}-O{r})*L{r}),IF(A{r}="","",0))').number_format = "#,##0"

    hold_cnt, hold_invested, total_heat, hold_r_list, closed_r_sum = 0, 0.0, 0.0, [], 0.0
    for idx, e in enumerate(journal_entries, start=5):
        ep = e["entry_p"]
        init_sl = krx_round(ep * 0.925) if ep > 0 else 0
        trail_sl = e["trail_sl"] if e.get("trail_sl_manual") else init_sl
        sl_pct = (ep - init_sl) / ep if ep > 0 else 0.0
        rec_qty = min(
            int((e["acct"] * e["risk_pct"]) / max(ep - init_sl, 1)),
            int((e["acct"] * MAX_POS_WEIGHT) / max(ep, 1)),
        ) if ep > init_sl else 0
        tot_amt = ep * e["qty"]
        pnl = (e["cur_p"] - ep) * e["qty"]
        ret_pct = (e["cur_p"] - ep) / ep if ep > 0 else 0.0
        r_mult = (e["cur_p"] - ep) / (ep - init_sl) if ep > init_sl else 0.0
        open_heat = max(0.0, (ep - trail_sl) * e["qty"]) if e["status"] == "보유중" else 0.0

        ws2.cell(row=idx, column=1, value=e["no"])
        ws2.cell(row=idx, column=2, value=e["entry_date"])
        if e["exit_date"]:
            ws2.cell(row=idx, column=3, value=e["exit_date"])
        ws2.cell(row=idx, column=4, value=e["name"])
        ws2.cell(row=idx, column=5, value=e["pattern"])
        ws2.cell(row=idx, column=6, value=e["acct"]).number_format = "#,##0"
        ws2.cell(row=idx, column=7, value=e["risk_pct"]).number_format = "0.0%"
        ws2.cell(row=idx, column=8, value=ep).number_format = "#,##0"
        ws2.cell(row=idx, column=12, value=e["qty"]).number_format = "#,##0"
        ws2.cell(row=idx, column=14, value=e["cur_p"]).number_format = "#,##0"
        if e.get("trail_sl_manual"):
            ws2.cell(row=idx, column=15, value=trail_sl).number_format = "#,##0"
        else:
            set_cached(cache_map, ws2.title, f"O{idx}", trail_sl)
        ws2.cell(row=idx, column=16, value=e["status"])
        ws2.cell(row=idx, column=21, value=e["target1"]).number_format = "#,##0"

        set_cached(cache_map, ws2.title, f"I{idx}", init_sl)
        set_cached(cache_map, ws2.title, f"J{idx}", sl_pct)
        set_cached(cache_map, ws2.title, f"K{idx}", rec_qty)
        set_cached(cache_map, ws2.title, f"M{idx}", tot_amt)
        set_cached(cache_map, ws2.title, f"Q{idx}", pnl)
        set_cached(cache_map, ws2.title, f"R{idx}", ret_pct)
        set_cached(cache_map, ws2.title, f"S{idx}", r_mult)
        set_cached(cache_map, ws2.title, f"T{idx}", open_heat)

        if e["status"] == "보유중":
            hold_cnt += 1
            hold_invested += tot_amt
            total_heat += open_heat
            hold_r_list.append(r_mult)
        elif e["status"] == "청산":
            closed_r_sum += r_mult

        style_range(ws2, 1, idx, 21, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws2.cell(row=idx, column=4).alignment = ALIGN_L
        ws2.cell(row=idx, column=4).font = FONT_BOLD
        for nc in [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 17, 18, 19, 20, 21]:
            ws2.cell(row=idx, column=nc).alignment = ALIGN_R
        ws2.row_dimensions[idx].height = 23

    dv_st = DataValidation(type="list", formula1='"보유중,청산,미보유,가상청산"', allow_blank=True)
    ws2.add_data_validation(dv_st)
    dv_st.add("P5:P104")
    ws2.conditional_formatting.add("P5:P104", CellIsRule(operator="equal", formula=['"보유중"'], fill=PatternFill("solid", fgColor=GREEN_BG), font=Font(bold=True, color=GREEN_TXT)))
    ws2.conditional_formatting.add("P5:P104", CellIsRule(operator="equal", formula=['"청산"'], fill=PatternFill("solid", fgColor=BLUE_BG), font=Font(bold=True, color=BLUE_TXT)))
    ws2.conditional_formatting.add("P5:P104", CellIsRule(operator="equal", formula=['"미보유"'], fill=PatternFill("solid", fgColor=YELLOW_BG), font=Font(bold=True, color=YELLOW_TXT)))
    ws2.conditional_formatting.add("P5:P104", CellIsRule(operator="equal", formula=['"가상청산"'], fill=PatternFill("solid", fgColor=RED_BG), font=Font(bold=True, color=RED_TXT)))

    for i, w in enumerate([6, 12, 12, 15, 11, 14, 10, 11, 12, 10, 12, 10, 13, 11, 12, 11, 13, 10, 10, 13, 13], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "E5"

    # --- Sheet 3: 3_피드백_대시보드 ---
    ws3 = wb.create_sheet("3_피드백_대시보드")
    ws3.merge_cells("A1:E1")
    ws3["A1"] = f"추세추종 v3 — 계좌 피드백 · 5단계 통합 포스처 · {target_date} {market_kr} TOP 20 대시보드"
    style_range(ws3, 1, 1, 5, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws3.row_dimensions[1].height = 30

    ws3.merge_cells("A2:E2")
    ws3["A2"] = f"시트 0(시장진단) · 시트 1({target_date} {market_kr} TOP 20) · {journal_name}이 실시간 연동됩니다. 매주 금요일 [B5 현재 총 계좌 평가액]만 업데이트하세요."
    style_range(ws3, 1, 2, 5, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)

    ws3.merge_cells("A4:E4")
    ws3["A4"] = f"1. 계좌 피드백 & 통합 포스처 자동 판정 ({target_date} 기준)"
    style_range(ws3, 1, 4, 5, 4, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)

    avg_hold_r = sum(hold_r_list) / len(hold_r_list) if hold_r_list else 0.0
    if closed_r_sum <= -2 or avg_hold_r <= -0.5:
        fb_light = "RED (방어: 신규매수 중단)"
    elif avg_hold_r >= 1 and closed_r_sum >= 0:
        fb_light = "GREEN (확장: 1.0R 정상)"
    else:
        fb_light = "YELLOW (중립: 0.5R 파일럿)"

    if exec_mode_str.startswith("RS추적") or fb_light.startswith("RED"):
        final_posture = "Step 1: Defensive (노출 0~10% · 매수중단)"
    elif exec_mode_str.startswith("공격모드") and fb_light.startswith("GREEN"):
        final_posture = "Step 3~4: Building~Pressing (노출 40~85% · 1.0R)"
    else:
        final_posture = "Step 2: Testing (노출 15~35% · 0.5R 파일럿)"

    fb_rows = [
        ("현재 총 계좌 평가액 (수동입력)", ACCOUNT_EQUITY, '#,##0"원"', "매주 금요일 또는 진입 전 갱신", True, None),
        ("현재 보유 종목 수 (실제 보유)", f'=COUNTIF(\'{journal_name}\'!P5:P104,"보유중")', '0"종목"', "집중 관리를 위해 5~7종목 이내 권장 (가상 추적 미보유 별도)", False, hold_cnt),
        ("현재 주식 투입 비중 (노출도)", f'=IF(B5=0,0,SUMIFS(\'{journal_name}\'!M5:M104,\'{journal_name}\'!P5:P104,"보유중")/B5)', "0.0%", "Step 2(Testing) 권장 노출도 15~35%", False, hold_invested / ACCOUNT_EQUITY),
        ("계좌 전체 열린 리스크 (Open Heat)", f'=IF(B5=0,0,SUM(\'{journal_name}\'!T5:T104)/B5)', "0.00%", "전 종목 동시 손절 시 타격률 (5% 이하 필수)", False, total_heat / ACCOUNT_EQUITY),
        ("보유 종목 평균 R배수", f'=IFERROR(AVERAGEIF(\'{journal_name}\'!P5:P104,"보유중",\'{journal_name}\'!S5:S104),0)', '+0.00"R";-0.00"R";0.00"R"', "기존 포지션 수익 쿠션 (+1R 이상 양호)", False, avg_hold_r),
        ("최근 3주(21일) 청산 누적 R배수", f'=SUMIF(\'{journal_name}\'!P5:P104,"청산",\'{journal_name}\'!S5:S104)', '+0.00"R";-0.00"R";0.00"R"', "최근 시장의 보상 여부 (-2R 이하 경계)", False, closed_r_sum),
        ("시장 환경 실행 모드 (시트 0 연동)", "='0_시장진단_포스처'!B10", "@", "랠리 품질 9대 점수 & 스트레스 테스트 결과", False, exec_mode_str),
        ("계좌 피드백 신호등 (자동 판정)", '=IF(OR(B10<=-2,B9<=-0.5),"RED (방어: 신규매수 중단)",IF(AND(B9>=1,B10>=0),"GREEN (확장: 1.0R 정상)","YELLOW (중립: 0.5R 파일럿)"))', "@", "내 계좌가 보상을 받고 있는가 (Feedback Loop)", False, fb_light),
        ("★ 최종 권장 포스처 (Step 1~5)", '=IF(OR(LEFT(B11,4)="RS추적",LEFT(B12,3)="RED"),"Step 1: Defensive (노출 0~10% · 매수중단)",IF(AND(LEFT(B11,4)="공격모드",LEFT(B12,5)="GREEN"),"Step 3~4: Building~Pressing (노출 40~85% · 1.0R)","Step 2: Testing (노출 15~35% · 0.5R 파일럿)"))', "@", "시트 0 시장환경과 계좌 피드백 교차 판정", False, final_posture),
    ]
    for idx, (lbl, val, nfmt, note, is_inp, cached) in enumerate(fb_rows, start=5):
        ws3[f"A{idx}"], ws3[f"B{idx}"] = lbl, val
        ws3[f"B{idx}"].number_format = nfmt
        if cached is not None:
            set_cached(cache_map, ws3.title, f"B{idx}", cached)
        ws3.merge_cells(f"C{idx}:E{idx}"); ws3[f"C{idx}"] = note
        style_range(ws3, 1, idx, 5, idx, font=FONT_BOLD if idx == 13 else FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws3[f"B{idx}"].alignment = ALIGN_C
        if is_inp:
            ws3[f"B{idx}"].fill = FILL_YELLOW
        elif idx in (12, 13):
            ws3[f"B{idx}"].fill = PatternFill("solid", fgColor=YELLOW_BG)
            ws3[f"B{idx}"].font = Font(name="Malgun Gothic", size=9.5, bold=True, color=YELLOW_TXT)
        ws3.row_dimensions[idx].height = 23

    ws3.merge_cells("A15:E15")
    ws3["A15"] = f"2. {target_date} {market_kr} 상승률 TOP 20 4분류 현황 (시트 1 자동 연동)"
    style_range(ws3, 1, 15, 5, 15, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["분류 등급", "종목 수", "구성 비중", "핵심 행동 지침", f"{target_date} 주요 종목"], start=1):
        ws3.cell(row=16, column=ci, value=h)
    style_range(ws3, 1, 16, 5, 16, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    def names_by_grp(grp_label):
        ns = [x["name"] for x in top20 if x["group"] == grp_label]
        return ", ".join(ns[:6]) + (f" 외 {len(ns)-6}종목" if len(ns) > 6 else "") if ns else "없음"

    denom = len(top20)
    cats = [
        ("A군(타점대기)", "A_타점대기 폴더 이동 · 4대 지표 및 4시트 개별 파일 확인", names_by_grp("A군(타점대기)")),
        ("B군(신규상장관찰)", "극고변동 신규상장주 · 첫 베이스 형성 전 진입 보류", names_by_grp("B군(신규상장관찰)")),
        ("C군(CC추적)", "C_CC추적 폴더 이동 · 주말 주봉 저점 높이기(HL) 확인", names_by_grp("C군(CC추적)")),
        ("탈락", "유동성/저가/긴윗꼬리 즉시 제외 · 차트 재확인 금지", names_by_grp("탈락")),
    ]
    for idx, (cat, guide, ex) in enumerate(cats, start=17):
        cnt_cat = sum(1 for x in top20 if x["group"] == cat)
        ws3.cell(row=idx, column=1, value=cat)
        ws3.cell(row=idx, column=2, value=f'=COUNTIF(\'{sheet1_name}\'!P5:P24,"{cat}")').number_format = '0"개"'
        ws3.cell(row=idx, column=3, value=f'=IF(COUNTA(\'{sheet1_name}\'!C5:C24)=0,0,B{idx}/COUNTA(\'{sheet1_name}\'!C5:C24))').number_format = "0.0%"
        set_cached(cache_map, ws3.title, f"B{idx}", cnt_cat)
        set_cached(cache_map, ws3.title, f"C{idx}", (cnt_cat / denom) if denom > 0 else 0.0)
        ws3.cell(row=idx, column=4, value=guide)
        ws3.cell(row=idx, column=5, value=ex)
        style_range(ws3, 1, idx, 5, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws3.cell(row=idx, column=1).font = FONT_BOLD
        ws3.cell(row=idx, column=2).alignment = ALIGN_C
        ws3.cell(row=idx, column=3).alignment = ALIGN_C
        ws3.row_dimensions[idx].height = 24

    a_enter = [x for x in top20 if x["group"] == "A군(타점대기)" and x["score"] >= 2 and x["atr_ext"] <= 7]
    a_enter_txt = ", ".join([f"{x['name']}({'S' if x['score'] >= 3 else 'A'})" for x in a_enter]) or "금일 진입후보 없음"
    ws3.cell(row=21, column=1, value="★ A군 조건부 진입후보")
    ws3.cell(row=21, column=2, value=f'=COUNTIF(\'{sheet1_name}\'!Y5:Y24,"최우선진입(S)")+COUNTIF(\'{sheet1_name}\'!Y5:Y24,"진입가능(A)")').number_format = '0"개"'
    ws3.cell(row=21, column=3, value=f'=IF(COUNTA(\'{sheet1_name}\'!C5:C24)=0,0,B21/COUNTA(\'{sheet1_name}\'!C5:C24))').number_format = "0.0%"
    ws3.cell(row=21, column=4, value="S(3~4점)·A(2점) 등급 중 7ATR/8% 이내 조건부 진입 대상")
    ws3.cell(row=21, column=5, value=a_enter_txt)
    set_cached(cache_map, ws3.title, "B21", len(a_enter))
    set_cached(cache_map, ws3.title, "C21", (len(a_enter) / denom) if denom > 0 else 0.0)
    style_range(ws3, 1, 21, 5, 21, font=FONT_BOLD, fill=PatternFill("solid", fgColor=GREEN_BG), border=BORDER_ALL, alignment=ALIGN_L)
    ws3.cell(row=21, column=2).alignment = ALIGN_C
    ws3.cell(row=21, column=3).alignment = ALIGN_C
    ws3.row_dimensions[21].height = 24

    ws3.merge_cells("A23:E23")
    ws3["A23"] = f"3. {target_date} {market_kr} TOP 20 업종/테마 군집(Theme Clustering) & 건강도 비교"
    style_range(ws3, 1, 23, 5, 23, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["핵심 업종/테마", "출현 종목 수", "A·B군 수", "C군 수", f"{target_date} 포함 종목 & 성격 요약"], start=1):
        ws3.cell(row=24, column=ci, value=h)
    style_range(ws3, 1, 24, 5, 24, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    for idx, (sec_name, st_list) in enumerate(top_secs[:5], start=25):
        sec_stocks = [x["name"] for x in st_list]
        tot_s = len(st_list)
        ab_s = sum(1 for x in st_list if x["group"] in ("A군(타점대기)", "B군(신규상장관찰)"))
        c_s = sum(1 for x in st_list if x["group"] == "C군(CC추적)")
        ws3.cell(row=idx, column=1, value=sec_name)
        ws3.cell(row=idx, column=2, value=f'=COUNTIF(\'{sheet1_name}\'!E5:E24,"{sec_name}")').number_format = '0"개"'
        ws3.cell(row=idx, column=3, value=f'=COUNTIFS(\'{sheet1_name}\'!E5:E24,"{sec_name}",\'{sheet1_name}\'!P5:P24,"A군(타점대기)")+COUNTIFS(\'{sheet1_name}\'!E5:E24,"{sec_name}",\'{sheet1_name}\'!P5:P24,"B군(신규상장관찰)")').number_format = '0"개"'
        ws3.cell(row=idx, column=4, value=f'=COUNTIFS(\'{sheet1_name}\'!E5:E24,"{sec_name}",\'{sheet1_name}\'!P5:P24,"C군(CC추적)")').number_format = '0"개"'
        ws3.cell(row=idx, column=5, value=", ".join(sec_stocks))
        set_cached(cache_map, ws3.title, f"B{idx}", tot_s)
        set_cached(cache_map, ws3.title, f"C{idx}", ab_s)
        set_cached(cache_map, ws3.title, f"D{idx}", c_s)
        style_range(ws3, 1, idx, 5, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws3.cell(row=idx, column=1).font = FONT_BOLD
        ws3.cell(row=idx, column=5).alignment = ALIGN_L
        ws3.row_dimensions[idx].height = 24

    ch1 = BarChart()
    ch1.type = "col"; ch1.style = 10; ch1.legend = None
    ch1.title = f"{target_date} {market_kr} TOP 20 4분류 분포"
    ch1.y_axis.title = "종목 수"
    ch1.add_data(Reference(ws3, min_col=2, min_row=16, max_row=20), titles_from_data=True)
    ch1.set_categories(Reference(ws3, min_col=1, min_row=17, max_row=20))
    ch1.width, ch1.height = 14, 8.5
    ws3.add_chart(ch1, "G4")

    if top_secs:
        ch2 = BarChart()
        ch2.type = "col"; ch2.style = 11; ch2.legend = None
        ch2.title = f"{target_date} {market_kr} TOP 20 상위 업종 군집"
        ch2.y_axis.title = "종목 수"
        max_r_sec = 24 + min(len(top_secs), 5)
        ch2.add_data(Reference(ws3, min_col=2, min_row=24, max_row=max_r_sec), titles_from_data=True)
        ch2.set_categories(Reference(ws3, min_col=1, min_row=25, max_row=max_r_sec))
        ch2.width, ch2.height = 14, 8.5
        ws3.add_chart(ch2, "G19")

    for i, w in enumerate([26, 26, 12, 34, 52], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = "A3"

    # --- Sheet 4: 4_실전_체크리스트 ---
    ws4 = wb.create_sheet("4_실전_체크리스트")
    ws4.merge_cells("A1:G1")
    ws4["A1"] = f"추세추종 v3 — 5대 실전 체크리스트 & 규율 점검표 (4_실전_체크리스트 · {target_date} · {market_kr})"
    style_range(ws4, 1, 1, 7, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws4.row_dimensions[1].height = 30

    ws4.merge_cells("A2:G2")
    ws4["A2"] = "사용법: 각 시점(매수 직전 / 매일 장마감 / 매주 금요일 / 주말 / 월말)에 [E열 점검 상태] 드롭다운을 '완료'로 변경하면 상단 완료율과 통과 판정이 자동 갱신됩니다."
    style_range(ws4, 1, 2, 7, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)

    ws4.merge_cells("A4:G4")
    ws4["A4"] = "1. 체크리스트별 실행 완료 현황 (자동 집계)"
    style_range(ws4, 1, 4, 7, 4, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["체크리스트 구분", "실행 주기", "대상 항목", "완료 항목", "완료율", "실행 판정", "핵심 목적"], start=1):
        ws4.cell(row=5, column=ci, value=h)
    style_range(ws4, 1, 5, 7, 5, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    b_cnt = sum(1 for x in top20 if x["group"] == "B군(신규상장관찰)")
    c_cnt = sum(1 for x in top20 if x["group"] == "C군(CC추적)")
    drop_cnt = sum(1 for x in top20 if x["group"] == "탈락")

    chk_items = [
        ("① 매수 직전 30초 최종 관문", "1-1", "5단계 포스처 및 피드백 신호등 확인 (시트 0 · 3)", "Step 1(RED/RS추적전용)면 진입 전면 중단, Step 2(YELLOW)면 0.5R 파일럿·수축/눌림만 허용", "미완료", "", ""),
        ("① 매수 직전 30초 최종 관문", "1-2", "초기 손절 폭 8% 이내 & 50일선 ATR 이격(7배 이하) 검증", "손절폭 8% 초과 또는 50일선 이격 7ATR 초과 과열 종목 추격 금지 (5ATR 이하 적정)", "미완료", "", ""),
        ("① 매수 직전 30초 최종 관문", "1-3", "4대 선별지표(ADR%·U/D·RSNH) & Open Heat 5% 이하 확인", "지표 점수 3점↑(S) 또는 2점↑(A), 25% 비중 상한 이내 수량 및 계좌 Open Heat 5%↓ 확인", "미완료", "", ""),
        ("① 매수 직전 30초 최종 관문", "1-4", "오버나잇 갭 이벤트 및 호재 반응 환경 확인", "1~2주 내 실적/유상증자/단기과열 예고 부재, 호재에 매도되는 환경이면 진입 보류", "미완료", "", ""),
        ("① 매수 직전 30초 최종 관문", "1-5", "초기 손절가 고정 기록 & 자동감시주문 세팅 (종목 애착 금지)", "확신은 종목이 아닌 손절선에 둔다: 체결 즉시 매매일지 [I열] 기록 및 손절 감시주문 등록", "미완료", "", ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-1", "주가 2,000원 미만 · 거래대금 50억 원 미만 제외", f"1분 탈락 컷: {target_date} {market_kr} 탈락 총 {drop_cnt}종목 필터링 완료", "완료", target_date, ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-2", "ETF·스팩·관리·경고종목 대체 & 신규상장 2주 내 B군 분리", f"제외 {len(excluded_log)}종목 순차 대체 완료 · 신규상장 B군 {b_cnt}종목 분리", "완료", target_date, ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-3", "긴 윗꼬리(DCR 40% 미만) 및 단발성 급등주 탈락", f"{target_date} {market_kr} DCR 40% 컷 자동 적용 완료", "완료", target_date, ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-4", "52주 신고가 대비 -25% 이내 & 정배열(50>150) 확인", f"2분 분류: {target_date} {market_kr} A군 {a_cnt}종목 확정", "완료", target_date, ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-5", "동일 업종 군집 & 섹터 건강도(50일/150일선 상회 비율) 체크", f"2분 분류: 상위 업종({top_sec_names}) 군집 점검 완료", "완료", target_date, ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-6", "C군 성격 변화(CC) 1단계 대량 거래·수급 확인", f"2분 분류: C군 {c_cnt}종목 추적 리스트 분류 완료", "완료", target_date, ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-7", "A군 후보 4대 선별지표(20일ADR·50일U/D·RSNH·ATR) 확정", f"{target_date} A군 {a_cnt}종목 50거래일 실측 산출 & 개별 4시트 파일 생성 완료", "완료", target_date, ""),
        ("② 매일 장마감 후 5분 TOP 20", "2-8", "HTS/MTS 2개 폴더(A_타점대기 / C_CC추적) 정리 및 알림", "A군 진입 후보 돌파/눌림 가격 알림 및 C군 관찰 폴더 정리", "미완료", "", ""),
        ("③ 매주 금요일 15분 주봉 점검", "3-1", "20일선/50일선 주봉 종가 이탈 & 스트레스 테스트 점검", "한국장 15:00~15:20 / 미국장 마감 15~30분 전 확정 캔들 및 갭하락 복원력 판정", "미완료", "", ""),
        ("③ 매주 금요일 15분 주봉 점검", "3-2", "이탈 강도별 2단계 청산 실행", "기준선 하회 2~3%↑ + 대량 거래 → 전량 청산 / 1~2% + 저거래량 → 50% 매도 후 저점 스탑", "미완료", "", ""),
        ("③ 매주 금요일 15분 주봉 점검", "3-3", "클라이맥스 탑(7~8ATR+) · 킬 캔들/기대치 파괴 대응", "과열 시 1/3~1/2 강세 분할 익절 / 부정적 기대치 파괴 시 즉시 현금 확보", "미완료", "", ""),
        ("③ 매주 금요일 15분 주봉 점검", "3-4", "수익 포지션 프리롤(Free Roll) 트레일링 스탑 상향", "+1R 이상 수익 종목은 매매일지 [O열]을 본절·직전 주봉 저점으로 올려 Open Heat 0원 전환", "미완료", "", ""),
        ("③ 매주 금요일 15분 주봉 점검", "3-5", "대시보드 총 계좌 평가액 갱신 & 다음 주 포스처(Step 1~5) 확정", "시트 3 [B5] 및 시트 0 스트레스 테스트 업데이트 후 다음 주 노출도 한도 확정", "미완료", "", ""),
        ("④ 매주 주말 30분 스크리닝·승격", "4-1", "랠리 품질 9대 체크리스트 채점 & 섹터 건강도 갱신 (시트 0)", "신고가>신저가, 오버나잇 갭 1%↓, 3:1 브레드스 스러스트, 섹터별 50일/150일선 비율 갱신", "미완료", "", ""),
        ("④ 매주 주말 30분 스크리닝·승격", "4-2", "주봉 3대 패턴 + 4대 선별지표(ADR%·RSNH·U/D·ATR) 스캔", "파인 스크리너 v2·영웅문으로 IW, 3WT, 20일/50일선 재시험 중 4대 지표 우수 종목 추출", "미완료", "", ""),
        ("④ 매주 주말 30분 스크리닝·승격", "4-3", "C_CC추적 폴더 승격 심사 (주봉 저점 높이기 확인)", "대량 거래 반등 후 주봉 저점 높이기(Higher Low) + 첫 20일·50일선 지지 확인 종목만 A군 승격", "미완료", "", ""),
        ("④ 매주 주말 30분 스크리닝·승격", "4-4", "A_타점대기 관심종목 가지치기 (최대 5~7종목 유지)", "2주 이상 타점이 안 나오거나 추세·수축 구조가 깨진 종목 과감히 삭제해 집중력 유지", "미완료", "", ""),
        ("④ 매주 주말 30분 스크리닝·승격", "4-5", "월요일 Focus List 3~5종목 압축 및 조건부 알림 등록", "건강(Green) 섹터 내 최우선 S등급 위주로 피봇가·지지선 조건부 알림 등록", "미완료", "", ""),
        ("⑤ 매월 말 20분 복기·규율 감사", "5-1", "진입 패턴별 승률 및 누적 R배수 성적표 점검", "IW, 3WT, 재시험, CC승격, 피라미딩 중 마이너스 R 패턴 원인 분석 및 보완", "미완료", "", ""),
        ("⑤ 매월 말 20분 복기·규율 감사", "5-2", "원칙 손절(Good Loss) vs 규율 위반 손절(Bad Loss) 집계", "추격 매수, 8%/7ATR 초과, RS추적전용 장세 과매매, 손절 미준수 손실 비중 분리 점검", "미완료", "", ""),
        ("⑤ 매월 말 20분 복기·규율 감사", "5-3", "대박 수익(+3R 이상) 직후 거래 자만심 감사", "큰 수익 직후 3건의 거래에서 허용 리스크(1R)를 초과해 비중을 키우지 않았는지 검증", "미완료", "", ""),
        ("⑤ 매월 말 20분 복기·규율 감사", "5-4", "2아웃(Two-Strikes) 휩소 종목 4~6주 격리 확인", "같은 종목에서 재진입 손절이 2회 연속 발생한 종목을 관심종목에서 완전 제외해 복수 매매 차단", "미완료", "", ""),
    ]

    chk_summary = [
        ("① 매수 직전 30초 최종 관문", "매수 실행 직전", 5, "포스처·4대지표·8%/7ATR 한도 및 Open Heat 5% 방어"),
        ("② 매일 장마감 후 5분 TOP 20", "평일 15:40 이후", 8, "상승 TOP 20 중 탈락 컷 & A/B/C 4분류 · S등급 분류"),
        ("③ 매주 금요일 15분 주봉 점검", "금요일 마감 15분전", 5, "스트레스 테스트·20일/50일선 종가 이탈 실행 및 스탑 상향"),
        ("④ 매주 주말 30분 스크리닝·승격", "토/일요일 주말", 5, "랠리 품질 9대 채점·섹터 건강도·주봉 패턴 & C군 승격"),
        ("⑤ 매월 말 20분 복기·규율 감사", "매월 마지막 주말", 4, "패턴별 R배수, 대박 후 자만심·약세장 과매매·2아웃 교정"),
    ]
    for idx, (grp, cyc, cnt, purp) in enumerate(chk_summary, start=6):
        done_c = sum(1 for x in chk_items if x[0] == grp and x[4] == "완료")
        pct_c = done_c / cnt
        ws4.cell(row=idx, column=1, value=grp)
        ws4.cell(row=idx, column=2, value=cyc)
        ws4.cell(row=idx, column=3, value=cnt).number_format = '0"개"'
        ws4.cell(row=idx, column=4, value=f'=COUNTIFS(A14:A40,A{idx},E14:E40,"완료")').number_format = '0"개"'
        ws4.cell(row=idx, column=5, value=f'=D{idx}/C{idx}').number_format = "0.0%"
        ws4.cell(row=idx, column=6, value=f'=IF(E{idx}=1,"완료(통과)","진행중")')
        ws4.cell(row=idx, column=7, value=purp)
        set_cached(cache_map, ws4.title, f"D{idx}", done_c)
        set_cached(cache_map, ws4.title, f"E{idx}", pct_c)
        set_cached(cache_map, ws4.title, f"F{idx}", "완료(통과)" if pct_c == 1 else "진행중")
        style_range(ws4, 1, idx, 7, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws4.cell(row=idx, column=1).alignment = ALIGN_L
        ws4.cell(row=idx, column=1).font = FONT_BOLD
        ws4.cell(row=idx, column=7).alignment = ALIGN_L
        ws4.row_dimensions[idx].height = 22

    ws4.merge_cells("A12:G12")
    ws4["A12"] = f"2. 상세 실행 체크리스트 (v3 27개 항목 · {target_date} {market_kr} TOP 20 기준)"
    style_range(ws4, 1, 12, 7, 12, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["체크리스트 구분", "번호", "체크 항목 (필수 확인)", "실행 기준 및 상세 가이드", "점검 상태 (드롭다운)", "최근 점검일", "메모 / 위반 기록"], start=1):
        ws4.cell(row=13, column=ci, value=h)
    style_range(ws4, 1, 13, 7, 13, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    for idx, row_c in enumerate(chk_items, start=14):
        for ci, val in enumerate(row_c, start=1):
            ws4.cell(row=idx, column=ci, value=val)
        style_range(ws4, 1, idx, 7, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws4.cell(row=idx, column=2).alignment = ALIGN_C
        ws4.cell(row=idx, column=5).alignment = ALIGN_C
        ws4.cell(row=idx, column=6).alignment = ALIGN_C
        if row_c[4] == "완료":
            ws4.cell(row=idx, column=5).fill = PatternFill("solid", fgColor=GREEN_BG)
            ws4.cell(row=idx, column=5).font = Font(name="Malgun Gothic", size=9.5, bold=True, color=GREEN_TXT)
        else:
            ws4.cell(row=idx, column=5).fill = FILL_YELLOW
        ws4.row_dimensions[idx].height = 24

    dv_chk = DataValidation(type="list", formula1='"완료,미완료"', allow_blank=True)
    ws4.add_data_validation(dv_chk)
    dv_chk.add("E14:E40")
    for i, w in enumerate([26, 8, 38, 52, 14, 12, 20], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w
    ws4.freeze_panes = "A14"

    run_qa_gate(wb, target_date)
    out_path = f"{target_date}_{market_kr}_추세추종_v3_완전판_스크리닝.xlsx"
    wb.save(out_path)
    inject_cached_values(out_path, cache_map)
    return out_path


# ==============================================================================
# 5. A군 개별 종목 고정 4시트 엑셀 생성 (기존 풀 양식 100% 복원 + 최신 16열·SMA20/50)
# ==============================================================================
def build_individual_a_workbook(st: dict, target_date: str) -> str:
    wb = openpyxl.Workbook()
    cache_map = {}

    df_full = st["df_daily"].copy().reset_index(drop=True)
    if "prev_close" not in df_full.columns:
        df_full["prev_close"] = df_full["close"].shift(1)
    if "tr" not in df_full.columns:
        tr1 = df_full["high"] - df_full["low"]
        tr2 = (df_full["high"] - df_full["prev_close"]).abs()
        tr3 = (df_full["low"] - df_full["prev_close"]).abs()
        df_full["tr"] = pd.concat([tr1, tr2, tr3], axis=1).max(axis=1)
    if "atr14" not in df_full.columns:
        df_full["atr14"] = df_full["tr"].rolling(14).mean()
    df50 = df_full.tail(50).copy().reset_index(drop=True)

    name, code, mkt = st["name"], st["code"], st["market"]

    ws1 = wb.active
    ws1.title = "1_종합_스크리닝_대시보드"
    ws2 = wb.create_sheet("2_타점시나리오_사이징")
    ws3 = wb.create_sheet("3_주봉_3주타이트")
    ws4 = wb.create_sheet("4_일별시세_원장")

    # --- Sheet 4: 4_일별시세_원장 ---
    ws4.merge_cells("A1:P1")
    ws4["A1"] = f"{name} ({code} · {mkt}) — 최근 50거래일 일별 시세 및 핵심 지표 원장 ({df50.iloc[0]['date']} ~ {target_date})"
    style_range(ws4, 1, 1, 16, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws4.row_dimensions[1].height = 28

    ws4.merge_cells("A2:P2")
    ws4["A2"] = "출처: 네이버 증권 최근 50거래일 실측 데이터 | 4주선→20일선(SMA20) · 10주선→50일선(SMA50) 대체 | 날짜 형식 yyyy-mm-dd"
    style_range(ws4, 1, 2, 16, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)
    ws4.row_dimensions[2].height = 20

    h4 = [
        "일자", "시가", "고가", "저가", "종가",
        "전일대비", "등락률(%)", "거래량", "거래대금(억원)",
        "20일선(SMA20)", "50일선(SMA50)", "50일선 이격(%)",
        "True Range", "ATR(14)", "일변동폭(%)", "상승/하락구분"
    ]
    for ci, h in enumerate(h4, start=1):
        ws4.cell(row=3, column=ci, value=h)
    style_range(ws4, 1, 3, 16, 3, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    last_data_row = 3 + len(df50)
    up_vol_sum, dn_vol_sum = 0.0, 0.0
    iso_week_rows = {}

    for i, rdata in df50.iterrows():
        r = 4 + i
        dt_str = str(rdata["date"])[:10]
        dt_obj = pd.to_datetime(dt_str)
        iso = dt_obj.isocalendar()
        yw = f"{iso.year}-W{iso.week:02d}"
        iso_week_rows.setdefault(yw, []).append(r)

        op, hi, lo, cl, vol = float(rdata["open"]), float(rdata["high"]), float(rdata["low"]), float(rdata["close"]), float(rdata["volume"])
        prev_c = float(rdata["prev_close"]) if pd.notna(rdata["prev_close"]) else op
        diff = cl - prev_c
        chg = (diff / prev_c) if prev_c > 0 else 0.0
        tv_eok = (cl * vol) / 1e8
        sma20_v = round(float(rdata["sma20"]), 1) if pd.notna(rdata["sma20"]) else cl
        sma50_v = round(float(rdata["sma50"]), 1) if pd.notna(rdata["sma50"]) else cl
        disp50 = (cl - sma50_v) / sma50_v if sma50_v > 0 else 0.0
        tr_v = round(float(rdata["tr"]), 1) if pd.notna(rdata["tr"]) else (hi - lo)
        atr14_v = round(float(rdata["atr14"]), 1) if pd.notna(rdata["atr14"]) else tr_v
        day_rng = ((hi - lo) / lo) if lo > 0 else 0.0

        if i == 0:
            ud_lbl = "기준"
        elif cl > float(df50.iloc[i - 1]["close"]):
            ud_lbl = "UP"
            up_vol_sum += vol
        elif cl < float(df50.iloc[i - 1]["close"]):
            ud_lbl = "DOWN"
            dn_vol_sum += vol
        else:
            ud_lbl = "FLAT"

        ws4.cell(row=r, column=1, value=dt_str).number_format = "@"
        ws4.cell(row=r, column=2, value=op).number_format = "#,##0"
        ws4.cell(row=r, column=3, value=hi).number_format = "#,##0"
        ws4.cell(row=r, column=4, value=lo).number_format = "#,##0"
        ws4.cell(row=r, column=5, value=cl).number_format = "#,##0"
        ws4.cell(row=r, column=6, value=(0 if i == 0 else f"=E{r}-E{r-1}")).number_format = "+#,##0;-#,##0;0"
        ws4.cell(row=r, column=7, value=(0.0 if i == 0 else f"=IF(E{r-1}=0,0,(E{r}-E{r-1})/E{r-1})")).number_format = "+0.0%;-0.0%;0.0%"
        ws4.cell(row=r, column=8, value=vol).number_format = "#,##0"
        ws4.cell(row=r, column=9, value=f"=(E{r}*H{r})/100000000").number_format = "#,##0.0"
        ws4.cell(row=r, column=10, value=sma20_v).number_format = "#,##0"
        ws4.cell(row=r, column=11, value=sma50_v).number_format = "#,##0"
        ws4.cell(row=r, column=12, value=f"=IF(K{r}=0,0,(E{r}-K{r})/K{r})").number_format = "+0.0%;-0.0%;0.0%"
        ws4.cell(row=r, column=13, value=tr_v).number_format = "#,##0"
        ws4.cell(row=r, column=14, value=atr14_v).number_format = "#,##0"
        ws4.cell(row=r, column=15, value=f"=IF(D{r}=0,0,(C{r}-D{r})/D{r})").number_format = "0.0%"
        ws4.cell(row=r, column=16, value=("기준" if i == 0 else f'=IF(E{r}>E{r-1},"UP",IF(E{r}<E{r-1},"DOWN","FLAT"))'))

        if i > 0:
            set_cached(cache_map, ws4.title, f"F{r}", diff)
            set_cached(cache_map, ws4.title, f"G{r}", chg)
            set_cached(cache_map, ws4.title, f"P{r}", ud_lbl)
        set_cached(cache_map, ws4.title, f"I{r}", round(tv_eok, 2))
        set_cached(cache_map, ws4.title, f"L{r}", disp50)
        set_cached(cache_map, ws4.title, f"O{r}", day_rng)

        is_latest = (r == last_data_row)
        fill_use = PatternFill("solid", fgColor=YELLOW_BG) if is_latest else (FILL_ZEBRA if r % 2 else FILL_WHITE)
        style_range(ws4, 1, r, 16, r, font=FONT_BOLD if is_latest else FONT_DATA, fill=fill_use, border=BORDER_ALL, alignment=ALIGN_R)
        ws4.cell(row=r, column=1).alignment = ALIGN_C
        ws4.cell(row=r, column=16).alignment = ALIGN_C

    sum_row = last_data_row + 1
    ud_ratio_calc = round(up_vol_sum / dn_vol_sum, 2) if dn_vol_sum > 0 else (9.99 if up_vol_sum > 0 else 0.0)
    ws4.cell(row=sum_row, column=1, value="50일 요약")
    ws4.cell(row=sum_row, column=2, value=f"=AVERAGE(B4:B{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=3, value=f"=MAX(C4:C{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=4, value=f"=MIN(D4:D{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=5, value=f"=AVERAGE(E4:E{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=6, value=f"=E{last_data_row}-E4").number_format = "+#,##0;-#,##0;0"
    ws4.cell(row=sum_row, column=7, value=f"=IF(E4=0,0,(E{last_data_row}-E4)/E4)").number_format = "+0.0%;-0.0%;0.0%"
    ws4.cell(row=sum_row, column=8, value=f"=AVERAGE(H4:H{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=9, value=f"=AVERAGE(I4:I{last_data_row})").number_format = "#,##0.0"
    ws4.cell(row=sum_row, column=10, value=f"=AVERAGE(J4:J{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=11, value=f"=AVERAGE(K4:K{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=12, value=f"=AVERAGE(L4:L{last_data_row})").number_format = "+0.0%;-0.0%;0.0%"
    ws4.cell(row=sum_row, column=13, value=f"=AVERAGE(M4:M{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=14, value=f"=AVERAGE(N4:N{last_data_row})").number_format = "#,##0"
    ws4.cell(row=sum_row, column=15, value="U/D 비율:")
    ws4.cell(row=sum_row, column=16, value=f'=IFERROR(SUMIF(P4:P{last_data_row},"UP",H4:H{last_data_row})/SUMIF(P4:P{last_data_row},"DOWN",H4:H{last_data_row}),9.99)').number_format = "0.00"

    set_cached(cache_map, ws4.title, f"B{sum_row}", float(df50["open"].mean()))
    set_cached(cache_map, ws4.title, f"C{sum_row}", float(df50["high"].max()))
    set_cached(cache_map, ws4.title, f"D{sum_row}", float(df50["low"].min()))
    set_cached(cache_map, ws4.title, f"E{sum_row}", float(df50["close"].mean()))
    set_cached(cache_map, ws4.title, f"F{sum_row}", float(df50.iloc[-1]["close"]) - float(df50.iloc[0]["close"]))
    set_cached(cache_map, ws4.title, f"G{sum_row}", (float(df50.iloc[-1]["close"]) - float(df50.iloc[0]["close"])) / max(float(df50.iloc[0]["close"]), 1.0))
    set_cached(cache_map, ws4.title, f"H{sum_row}", float(df50["volume"].mean()))
    set_cached(cache_map, ws4.title, f"I{sum_row}", float((df50["close"] * df50["volume"] / 1e8).mean()))
    set_cached(cache_map, ws4.title, f"J{sum_row}", float(df50["sma20"].fillna(df50["close"]).mean()))
    set_cached(cache_map, ws4.title, f"K{sum_row}", float(df50["sma50"].fillna(df50["close"]).mean()))
    set_cached(cache_map, ws4.title, f"L{sum_row}", float(((df50["close"] - df50["sma50"].fillna(df50["close"])) / df50["sma50"].fillna(df50["close"])).mean()))
    set_cached(cache_map, ws4.title, f"M{sum_row}", float(df50["tr"].fillna(0).mean()))
    set_cached(cache_map, ws4.title, f"N{sum_row}", float(df50["atr14"].fillna(df50["tr"]).mean()))
    set_cached(cache_map, ws4.title, f"P{sum_row}", ud_ratio_calc)

    style_range(ws4, 1, sum_row, 16, sum_row, font=FONT_BOLD, fill=FILL_SEC, border=BORDER_ALL, alignment=ALIGN_C)
    for i, w in enumerate([12, 10, 10, 10, 10, 10, 9, 13, 12, 12, 12, 12, 10, 10, 11, 12], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w
    ws4.freeze_panes = "B4"

    # --- Sheet 1: 1_종합_스크리닝_대시보드 ---
    ws1.merge_cells("A1:F1")
    ws1["A1"] = f"{name} ({code} · {mkt}) — 추세추종 v3 종합 스크리닝 대시보드 ({target_date} 마감)"
    style_range(ws1, 1, 1, 6, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws1.row_dimensions[1].height = 28

    ws1.merge_cells("A2:F2")
    ws1["A2"] = f"기준일: {target_date} | 출처: 네이버 증권({code}) · KRX 시장조치 검증 | 50거래일 실측 자동 채점 (20일선/50일선 기준)"
    style_range(ws1, 1, 2, 6, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)
    ws1.row_dimensions[2].height = 20

    ws1.merge_cells("A4:F4")
    ws1["A4"] = f"1. 기본 프로필 · {target_date} 마감 시세 & 5분 TOP 20 필터 판정"
    style_range(ws1, 1, 4, 6, 4, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)

    sma20_gap = ((st["close"] - st["sma20"]) / st["sma20"] * 100) if st["sma20"] > 0 else 0.0
    sma50_gap = ((st["close"] - st["sma50"]) / st["sma50"] * 100) if st["sma50"] > 0 else 0.0
    profile_rows = [
        ("종목명 / 코드 / 시장", f"{name} ({code}) · {mkt}", f"업종/섹터: {st['sector']} · {mkt} 상장 보통주"),
        (f"{target_date} 종가 (등락률)", f"{int(st['close']):,}원", f"전일 대비 {st['chg_pct']*100:+.2f}% (고가 {int(st['high']):,}원 / 저가 {int(st['low']):,}원)"),
        ("당일 거래대금 / DCR", f"{st['tv_eok']:,.1f}억 원 (통합)", f"당일 종가위치(DCR) {st['dcr']*100:.1f}% (50억·40% 1차 컷 통과 · 50일 평균 대비 거래량 {st['vol_ratio']:.1f}배)"),
        ("52주 최고가 대비 위치", f"{st['dd_from_52h']*100:.2f}%", f"52주 최고가 {int(st['high52']):,}원 · 52주 최저가 {int(st['low52']):,}원 → -25% 이내 통과"),
        ("20일선 / 50일선 정배열", f"20일선 {int(st['sma20']):,}원", f"현재가 20일선 대비 {sma20_gap:+.1f}% (50일선 {int(st['sma50']):,}원 > 150일선 {int(st['sma150']):,}원 스테이지 2 정배열)"),
        ("수급 강도 & 1차 목표가", f"1차목표 {int(st['target_7atr']):,}원", f"50일 U/D 거래량비 {ud_ratio_calc:.2f} (상승 {int(up_vol_sum):,}주 / 하락 {int(dn_vol_sum):,}주) · 클라이맥스 7ATR {int(st['target_7atr']):,}원"),
        ("★ 5분 필터 자동 분류", st["group"], f"52주 고점 대비 {st['dd_from_52h']*100:.1f}% + 통합 {st['tv_eok']:,.1f}억 + DCR {st['dcr']*100:.1f}% → {st['group']} ({st['pattern']}) 편입"),
    ]
    for idx, (lbl, val, detail) in enumerate(profile_rows, start=5):
        ws1[f"A{idx}"] = lbl
        ws1.merge_cells(f"B{idx}:C{idx}"); ws1[f"B{idx}"] = val
        ws1.merge_cells(f"D{idx}:F{idx}"); ws1[f"D{idx}"] = detail
        style_range(ws1, 1, idx, 6, idx, font=FONT_BOLD if idx == 11 else FONT_DATA, fill=PatternFill("solid", fgColor=GREEN_BG) if idx == 11 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws1[f"A{idx}"].font = FONT_BOLD
        if idx != 11:
            ws1[f"A{idx}"].fill = FILL_SEC
        ws1[f"B{idx}"].alignment = ALIGN_C
        ws1[f"B{idx}"].font = FONT_BOLD
        ws1.row_dimensions[idx].height = 23

    ws1.merge_cells("A13:F13")
    ws1["A13"] = "2. 추세추종 v3 — 4대 핵심 선별지표 자동 채점 (50거래일 실측)"
    style_range(ws1, 1, 13, 6, 13, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["선별지표 항목", "실측/입력 수치", "통과 기준", "점수", "판정 상태", "세부 해석"], start=1):
        ws1.cell(row=14, column=ci, value=h)
    style_range(ws1, 1, 14, 6, 14, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    s_adr = 1 if (0.035 <= st["adr20"] <= 0.08) else 0
    s_ud = 1 if ud_ratio_calc >= 1.2 else 0
    s_rs = 1 if st["rsnh"] == "Y" else 0
    s_atr = 1 if st["atr_ext"] <= 5.0 else 0
    tot_sc = s_adr + s_ud + s_rs + s_atr
    grade_lbl = "추격금지(과열)" if st["atr_ext"] > 7 else ("S등급(최우선 진입대기)" if tot_sc >= 3 else ("A등급(선별 진입)" if tot_sc == 2 else "보류(지표미달)"))

    ind_rows = [
        ("① ADR% (20일 탄력)", st["adr20"], "0.00%", "3.5% ~ 8.0%", '=IF(AND(B15>=0.035,B15<=0.08),1,0)', '=IF(D15=1,"적정(통과)","과변동(주의)")', f"20일 실측 {st['adr20']*100:.2f}% (10일 {st['adr10']*100:.2f}%) — 8% 손절 한도 대비 변동성 점검", None, s_adr, "적정(통과)" if s_adr else "과변동(주의)"),
        ("② 50일 U/D 거래량비 (실측)", f"='4_일별시세_원장'!P{sum_row}", "0.00", "1.20 이상", '=IF(B16>=1.2,1,0)', '=IF(D16=1,"강력매집(통과)","주의")', f"50거래일 실측 {ud_ratio_calc:.2f} (상승 {int(up_vol_sum):,}주 / 하락 {int(dn_vol_sum):,}주)", ud_ratio_calc, s_ud, "강력매집(통과)" if s_ud else "주의"),
        ("③ RSNH (26주 RS 신고가)", st["rsnh"], "@", "26주 신고가(Y)", '=IF(B17="Y",1,0)', '=IF(D17=1,"RSNH(통과)","미달")', f"{mkt} 지수 대비 26주 상대강도 신고가 여부 ({st['rsnh']})", None, s_rs, "RSNH(통과)" if s_rs else "미달"),
        ("④ 50일선 ATR 이격도", st["atr_ext"], '0.00" ATR"', "5.0배↓ (7배 차단)", '=IF(B18<=5,1,0)', '=IF(B18>7,"과열(차단)",IF(B18<=5,"적정(통과)","주의(5~7ATR)"))', f"50일 SMA({int(st['sma50']):,}원) & ATR14({int(st['atr14']):,}원) 기준 → {st['atr_ext']:.2f}ATR (1차 목표 7ATR {int(st['target_7atr']):,}원)", None, s_atr, "과열(차단)" if st["atr_ext"] > 7 else ("적정(통과)" if s_atr else "주의(5~7ATR)")),
    ]
    for idx, (nm, val, nfmt, std, f_sc, f_st, desc, c_val, c_sc, c_st) in enumerate(ind_rows, start=15):
        ws1.cell(row=idx, column=1, value=nm)
        ws1.cell(row=idx, column=2, value=val).number_format = nfmt
        ws1.cell(row=idx, column=3, value=std)
        ws1.cell(row=idx, column=4, value=f_sc).number_format = '0"점"'
        ws1.cell(row=idx, column=5, value=f_st)
        ws1.cell(row=idx, column=6, value=desc)
        if c_val is not None:
            set_cached(cache_map, ws1.title, f"B{idx}", c_val)
        set_cached(cache_map, ws1.title, f"D{idx}", c_sc)
        set_cached(cache_map, ws1.title, f"E{idx}", c_st)
        style_range(ws1, 1, idx, 6, idx, font=FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws1.cell(row=idx, column=1).alignment = ALIGN_L
        ws1.cell(row=idx, column=6).alignment = ALIGN_L
        ws1.row_dimensions[idx].height = 23

    ws1["A19"] = "★ 4대 지표 합산 / 최종 판정"
    ws1["B19"] = '=SUM(D15:D18)&" / 4점"'
    ws1["C19"] = "3점↑ S / 2점 A"
    ws1.merge_cells("D19:E19")
    ws1["D19"] = '=IF(B18>7,"추격금지(과열)",IF(SUM(D15:D18)>=3,"S등급(최우선 진입대기)",IF(SUM(D15:D18)=2,"A등급(선별 진입)","보류(지표미달)")))'
    ws1["F19"] = f"시트 2 시나리오 ②({int(st['entry_p']):,}원 돌파)·③({krx_round(st['close']*0.95):,}원 눌림) 조건부 공략"
    set_cached(cache_map, ws1.title, "B19", f"{tot_sc} / 4점")
    set_cached(cache_map, ws1.title, "D19", grade_lbl)
    style_range(ws1, 1, 19, 6, 19, font=FONT_BOLD, fill=PatternFill("solid", fgColor=GREEN_BG), border=BORDER_ALL, alignment=ALIGN_C)
    ws1["F19"].alignment = ALIGN_L

    ws1.merge_cells("A20:B20"); ws1["A20"] = "▶ 50일선(SMA50 · 10주선 대체 실측)"
    ws1["C20"] = st["sma50"]; ws1["C20"].number_format = '#,##0"원"'
    ws1.merge_cells("D20:F20"); ws1["D20"] = f"현재가 대비 50일 SMA 이격: {sma50_gap:+.1f}% (1차 분할익절 7ATR: {int(st['target_7atr']):,}원 / 8ATR: {int(st['target_8atr']):,}원)"
    style_range(ws1, 1, 20, 6, 20, font=FONT_BOLD, fill=FILL_SEC, border=BORDER_ALL, alignment=ALIGN_L)
    ws1["C20"].alignment = ALIGN_C; ws1["C20"].fill = FILL_YELLOW

    ws1.merge_cells("A22:F22")
    ws1["A22"] = "3. 한국장 시장조치 & 변동성·과열 리스크 점검"
    style_range(ws1, 1, 22, 6, 22, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["점검 항목", "상태/기준", "확인 시점", "리스크 등급", "판정", "대응 메모"], start=1):
        ws1.cell(row=23, column=ci, value=h)
    style_range(ws1, 1, 23, 6, 23, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    overheat_flag = st.get("short_overheat", False)
    risk_rows = [
        ("KRX 시장조치 (관리/경고/단기과열)", "단기과열 유의" if overheat_flag else "정상(미지정)", target_date, "상" if overheat_flag else "낮음", "주의" if overheat_flag else "통과", "익일 장 시작 전(08:00) KRX 투자경고·단기과열 지정 공시 최종 확인 필수"),
        ("일중 변동성 (ADR20)", f"ADR20 {st['adr20']*100:.1f}%", "최근 20거래일", "중~상" if st["adr20"] > 0.08 else "낮음", "주의" if st["adr20"] > 0.08 else "통과", "8% 초과 고변동 종목은 Step 2 0.5R(5만 원) 파일럿 제한 및 손절 엄수"),
        ("50일선 ATR 이격 (과열 7ATR)", f"{st['atr_ext']:.2f} ATR", target_date, "상" if st["atr_ext"] > 7 else ("중" if st["atr_ext"] > 5 else "낮음"), "차단" if st["atr_ext"] > 7 else ("주의" if st["atr_ext"] > 5 else "통과"), "5ATR 이하 적정, 5~7ATR 경계(수축/눌림 대기), 7ATR 초과 추격 금지"),
        ("★ 리스크 종합 판정", f"업종: {st['sector']}", "진입 전 최종확인", "주의" if (overheat_flag or st["adr20"] > 0.08 or st["atr_ext"] > 5) else "양호", "추격금지" if st["atr_ext"] > 7 else "조건부 통과", "추격 매수 금지 · 시트 2 조건부 돌파/눌림 타점 충족 시에만 0.5R 진입"),
    ]
    for idx, r_vals in enumerate(risk_rows, start=24):
        for ci, v in enumerate(r_vals, start=1):
            ws1.cell(row=idx, column=ci, value=v)
        style_range(ws1, 1, idx, 6, idx, font=FONT_BOLD if idx == 27 else FONT_DATA, fill=PatternFill("solid", fgColor=YELLOW_BG) if idx == 27 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws1.cell(row=idx, column=1).alignment = ALIGN_L
        ws1.cell(row=idx, column=6).alignment = ALIGN_L
        ws1.row_dimensions[idx].height = 23

    lc = LineChart()
    lc.title = f"{name} 50거래일 종가 vs 20일선(SMA20)"
    lc.y_axis.title = "주가(원)"
    lc.add_data(Reference(ws4, min_col=5, min_row=3, max_row=last_data_row), titles_from_data=True)
    lc.add_data(Reference(ws4, min_col=10, min_row=3, max_row=last_data_row), titles_from_data=True)
    lc.set_categories(Reference(ws4, min_col=1, min_row=4, max_row=last_data_row))
    lc.width, lc.height = 21, 8
    ws1.add_chart(lc, "A29")

    vc = BarChart()
    vc.title = f"{name} 50거래일 일별 거래량"
    vc.legend = None
    vc.add_data(Reference(ws4, min_col=8, min_row=3, max_row=last_data_row), titles_from_data=True)
    vc.set_categories(Reference(ws4, min_col=1, min_row=4, max_row=last_data_row))
    vc.width, vc.height = 21, 8
    ws1.add_chart(vc, "A45")
    for i, w in enumerate([25, 16, 15, 14, 18, 46], start=1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    # --- Sheet 2: 2_타점시나리오_사이징 ---
    ws2.merge_cells("A1:M1")
    ws2["A1"] = f"{name} ({code}) 조건부 진입 타점 · 1% / 0.5R 사이징 · 피라미딩 & 30초 최종 관문 ({target_date})"
    style_range(ws2, 1, 1, 13, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws2.row_dimensions[1].height = 28

    ws2.merge_cells("A2:M2")
    ws2["A2"] = "사용법: 노란색 입력 셀(B5~B8)에 본인 총 투자금과 포스처 리스크를 입력하면 모든 타점 시나리오의 권장 수량(25% 비중 상한 포함), 투입 금액, +1R/+2R/+3R 목표가가 자동 갱신됩니다."
    style_range(ws2, 1, 2, 13, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)
    ws2.row_dimensions[2].height = 20

    ws2.merge_cells("A4:F4"); ws2["A4"] = "1. 계좌 & 리스크 파라미터 설정 (노란색 셀 수정 가능)"
    style_range(ws2, 1, 4, 6, 4, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws2.merge_cells("H4:M4"); ws2["H4"] = f"참고: 현재 포스처(Step 2) 및 {name} (ADR {st['adr20']*100:.1f}%) 사이징 가이드"
    style_range(ws2, 8, 4, 13, 4, font=FONT_SEC, fill=PatternFill("solid", fgColor=BLUE_BG), alignment=ALIGN_L)

    p_left = [
        ("총 계좌 평가액 (KRW)", ACCOUNT_EQUITY, '#,##0"원"', "본인 주식 계좌 총 평가액 입력", True, None),
        ("적용 허용 리스크 (%)", DEFAULT_RISK_PCT, "0.00%", "Step 2(테스트) 0.50% (=50,000원) / Step 3~5 정상 1.00% (=100,000원)", True, None),
        ("1회 허용 손실금 (자동)", "=B5*B6", '#,##0"원"', "손절선 도달 시 계좌에서 잃는 최대 손실액", False, ACCOUNT_EQUITY * DEFAULT_RISK_PCT),
        ("단일 종목 최대 비중 상한", MAX_POS_WEIGHT, "0.0%", "추세추종 v3 규칙: 25% 비중 상한 자동 적용", True, None),
    ]
    p_right = [
        ("현재 권장 리스크", "0.50% (파일럿 0.5R)", f"Step 2(테스트) 0.5R(50,000원) 파일럿 적합 · {st['sector']} 업종"),
        ("즉시 추격 금지", f"{target_date} 종가 {int(st['close']):,}원", f"50일선 이격 {st['atr_ext']:.2f}ATR · 1차 목표(7ATR) {int(st['target_7atr']):,}원 / 8ATR {int(st['target_8atr']):,}원"),
        ("20일/50일선 지지", f"20일 {int(st['sma20']):,} / 50일 {int(st['sma50']):,}", "당일 저가 손절 8% 초과 시 추격 금지 → 돌파/눌림 시나리오 ②·③ 대기"),
        ("핵심 리스크 변수", "KRX 시장조치 & ADR", f"ADR20 {st['adr20']*100:.1f}% · 진입 전 투자경고/단기과열 공시 최종 확인"),
    ]
    for i in range(4):
        r = 5 + i
        lbl, val, nfmt, desc, is_inp, c_v = p_left[i]
        ws2[f"A{r}"] = lbl
        ws2[f"B{r}"] = val; ws2[f"B{r}"].number_format = nfmt
        if c_v is not None:
            set_cached(cache_map, ws2.title, f"B{r}", c_v)
        ws2.merge_cells(f"C{r}:F{r}"); ws2[f"C{r}"] = desc
        style_range(ws2, 1, r, 6, r, font=FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws2[f"A{r}"].font = FONT_BOLD; ws2[f"B{r}"].alignment = ALIGN_R; ws2[f"B{r}"].font = FONT_BOLD
        if is_inp:
            ws2[f"B{r}"].fill = FILL_YELLOW

        rk, rv, rd = p_right[i]
        ws2[f"H{r}"] = rk
        ws2.merge_cells(f"I{r}:J{r}"); ws2[f"I{r}"] = rv
        ws2.merge_cells(f"K{r}:M{r}"); ws2[f"K{r}"] = rd
        style_range(ws2, 8, r, 13, r, font=FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws2[f"H{r}"].font = FONT_BOLD; ws2[f"H{r}"].fill = FILL_SEC
        ws2[f"I{r}"].alignment = ALIGN_C; ws2[f"I{r}"].font = FONT_BOLD
        ws2.row_dimensions[r].height = 23

    ws2.merge_cells("A10:M10")
    ws2["A10"] = f"2. {name} ({code}) 조건부 진입 타점 시나리오 & 자동 사이징 비교표"
    style_range(ws2, 1, 10, 13, 10, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)

    h2 = [
        "시나리오 구분", "진입가(원)", "초기 손절가\n(원)", "손절폭(%)\n(8% 한도)", "8% 판정\n(자동)",
        "권장 수량\n(주·25%상한)", "예상 투입금\n(원)", "계좌 비중\n(%)", "1R 손실금\n(원)",
        "+1R 본절가\n(원)", "+2R 목표가\n(원)", "+3R 목표가\n(원)", "적정 조건 및 전술 메모"
    ]
    for ci, h in enumerate(h2, start=1):
        ws2.cell(row=11, column=ci, value=h)
    style_range(ws2, 1, 11, 13, 11, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)
    ws2.row_dimensions[11].height = 28

    pullback_ent = krx_round(st["close"] * 0.95)
    pullback_sl = krx_round(pullback_ent * 0.925)
    close_sl = krx_round(st["close"] * 0.925)
    scenarios = [
        ("① 당일 종가 추격 + 당일 저가 손절", st["close"], st["low"], f"당일 저가({int(st['low']):,}원) 손절 시 8% 한도 초과 여부 확인 — 추격 금지"),
        (f"★ ② 당일 고점 돌파 ({st['pattern']})", st["entry_p"], st["stop_p"], f"당일 고가({int(st['high']):,}원) 수축 후 돌파 시 · {int(st['stop_p']):,}원 손절 (-7.5% 내)"),
        ("★ ③ 직전 고점·단기 눌림 재시험 (S/R Flip)", pullback_ent, pullback_sl, f"장중/익일 -5% 눌림 지지 확인 시 · {int(pullback_sl):,}원 손절 (-7.5%)"),
        ("④ 당일 종가 가상매매 기준 (-7.5% 손절)", st["close"], close_sl, f"당일 종가({int(st['close']):,}원) 진입 + -7.5% 근사 호가({int(close_sl):,}원) 손절 · 1차 목표(7ATR) {int(st['target_7atr']):,}원"),
    ]
    sc_cache = []
    for idx, (sc_nm, ep, sp, m_txt) in enumerate(scenarios, start=12):
        sl_p = (ep - sp) / ep if ep > 0 else 0.0
        judge = "추격금지(8%초과)" if sl_p > 0.08 else "진입가능"
        q_rec = min(int((ACCOUNT_EQUITY * DEFAULT_RISK_PCT) / max(ep - sp, 1)), int((ACCOUNT_EQUITY * MAX_POS_WEIGHT) / max(ep, 1))) if (judge == "진입가능" and ep > sp) else 0
        amt = ep * q_rec
        loss_1r = (ep - sp) * q_rec
        r1, r2, r3 = ep + (ep - sp), ep + 2 * (ep - sp), ep + 3 * (ep - sp)
        sc_cache.append((ep, sp, sl_p, judge, q_rec, amt, r1))

        ws2.cell(row=idx, column=1, value=sc_nm)
        ws2.cell(row=idx, column=2, value=ep).number_format = "#,##0"
        ws2.cell(row=idx, column=3, value=sp).number_format = "#,##0"
        ws2.cell(row=idx, column=4, value=f"=(B{idx}-C{idx})/B{idx}").number_format = "0.0%"
        ws2.cell(row=idx, column=5, value=f'=IF(D{idx}>0.08,"추격금지(8%초과)","진입가능")')
        ws2.cell(row=idx, column=6, value=f'=IF(E{idx}="진입가능",MIN(INT($B$7/(B{idx}-C{idx})),INT(($B$5*$B$8)/B{idx})),0)').number_format = "#,##0"
        ws2.cell(row=idx, column=7, value=f"=B{idx}*F{idx}").number_format = "#,##0"
        ws2.cell(row=idx, column=8, value=f"=G{idx}/$B$5").number_format = "0.0%"
        ws2.cell(row=idx, column=9, value=f"=(B{idx}-C{idx})*F{idx}").number_format = "#,##0"
        ws2.cell(row=idx, column=10, value=f"=B{idx}+(B{idx}-C{idx})").number_format = "#,##0"
        ws2.cell(row=idx, column=11, value=f"=B{idx}+2*(B{idx}-C{idx})").number_format = "#,##0"
        ws2.cell(row=idx, column=12, value=f"=B{idx}+3*(B{idx}-C{idx})").number_format = "#,##0"
        ws2.cell(row=idx, column=13, value=m_txt)

        set_cached(cache_map, ws2.title, f"D{idx}", sl_p)
        set_cached(cache_map, ws2.title, f"E{idx}", judge)
        set_cached(cache_map, ws2.title, f"F{idx}", q_rec)
        set_cached(cache_map, ws2.title, f"G{idx}", amt)
        set_cached(cache_map, ws2.title, f"H{idx}", amt / ACCOUNT_EQUITY)
        set_cached(cache_map, ws2.title, f"I{idx}", loss_1r)
        set_cached(cache_map, ws2.title, f"J{idx}", r1)
        set_cached(cache_map, ws2.title, f"K{idx}", r2)
        set_cached(cache_map, ws2.title, f"L{idx}", r3)

        style_range(ws2, 1, idx, 13, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_R)
        ws2.cell(row=idx, column=1).alignment = ALIGN_L; ws2.cell(row=idx, column=1).font = FONT_BOLD
        ws2.cell(row=idx, column=5).alignment = ALIGN_C
        ws2.cell(row=idx, column=13).alignment = ALIGN_L
        ws2.row_dimensions[idx].height = 24

    ep2, sp2, _, _, q2, amt2, r1_2 = sc_cache[1]
    add_ep = krx_up_one_tick(r1_2)
    add_qty = min(int((ACCOUNT_EQUITY * DEFAULT_RISK_PCT) / max(add_ep - ep2, 1)), int((ACCOUNT_EQUITY * MAX_POS_WEIGHT) / max(add_ep, 1))) if add_ep > ep2 else 0
    ws2.merge_cells("A17:M17")
    ws2["A17"] = "3. 정피라미드 분할 진입 & 프리롤(Free Roll) 전환 계획 (시나리오 ② 돌파 기준 예시)"
    style_range(ws2, 1, 17, 13, 17, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws2["A18"] = "단계"; ws2.merge_cells("B18:C18"); ws2["B18"] = "트리거 조건"
    ws2["D18"] = "진입 예정가"; ws2["E18"] = "손절/스탑선"; ws2["F18"] = "투입 비중"
    ws2["G18"] = "매수 수량(주)"; ws2["H18"] = "투입 금액(원)"
    ws2.merge_cells("I18:M18"); ws2["I18"] = "합산 열린리스크(Open Heat) 관리"
    style_range(ws2, 1, 18, 13, 18, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    pyr_rows = [
        ("1차 파일럿 (0.5R)", f"{int(ep2):,}원 고점 돌파 (수축 확인 후)", ep2, sp2, "100% (0.5R)", q2, amt2, f"초기 리스크 0.5%(5만 원). +1R({int(r1_2):,}원) 도달 시 스탑을 {int(ep2):,}원(본절)으로 상향 → Open Heat 0원"),
        ("2차 불타기 (0.5R)", f"{int(r1_2):,}원(+1R) 이상 안착 후 첫 단기 눌림 돌파", add_ep, ep2, "추가 0.5R", add_qty, add_ep * add_qty, f"1차 물량 본절 확보 상태에서 2차 추가({int(add_ep):,}원) → 통합 스탑 상향으로 Free Roll 유지"),
        ("분할 익절 / 청산", f"50일선 이격 7ATR({int(st['target_7atr']):,}원)~8ATR({int(st['target_8atr']):,}원) 도달 또는 클라이맥스 탑", f"{int(st['target_7atr']):,}원(1차)", "20일선(SMA20)", "1/3~1/2 익절", "-", "-", "잔여 물량은 초강세 1군 주도주 규칙(20일선/50일선 종가 이탈 시 2단계 청산)으로 끝까지 추세 보유"),
    ]
    for idx, (st_nm, trig, p_in, p_st, wgt, qt, am, mgmt) in enumerate(pyr_rows, start=19):
        ws2[f"A{idx}"] = st_nm
        ws2.merge_cells(f"B{idx}:C{idx}"); ws2[f"B{idx}"] = trig
        ws2[f"D{idx}"] = p_in
        ws2[f"E{idx}"] = p_st
        ws2[f"F{idx}"] = wgt
        ws2[f"G{idx}"] = qt
        ws2[f"H{idx}"] = am
        if isinstance(p_in, (int, float)): ws2[f"D{idx}"].number_format = "#,##0"
        if isinstance(p_st, (int, float)): ws2[f"E{idx}"].number_format = "#,##0"
        if isinstance(qt, (int, float)): ws2[f"G{idx}"].number_format = "#,##0"
        if isinstance(am, (int, float)): ws2[f"H{idx}"].number_format = "#,##0"
        ws2.merge_cells(f"I{idx}:M{idx}"); ws2[f"I{idx}"] = mgmt
        style_range(ws2, 1, idx, 13, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws2[f"A{idx}"].font = FONT_BOLD; ws2[f"B{idx}"].alignment = ALIGN_L; ws2[f"I{idx}"].alignment = ALIGN_L
        ws2.row_dimensions[idx].height = 24

    ws2.merge_cells("A23:M23")
    ws2["A23"] = f"4. {name} 매수 직전 30초 최종 관문 체크리스트 (드롭다운: 통과 / 보류 / 위반)"
    style_range(ws2, 1, 23, 13, 23, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    sl1_pct = sc_cache[0][2]
    gates = [
        ("G-1", "포스처(Step 2) & 리스크(0.5R) 확인", "통과", "현재 시장 Step 2(테스트) → 0.5R(50,000원) 소량 파일럿 비중 엄수"),
        ("G-2", "8% 손절 한도 & 7ATR 이격 한도 검증", "위반" if (sl1_pct > 0.08 or st["atr_ext"] > 7) else "통과", f"{target_date} 종가+저가 손절 -{sl1_pct*100:.1f}% / 50일선 이격 {st['atr_ext']:.2f}ATR → 시나리오 ②·③ 대기"),
        ("G-3", f"4대 선별지표 ({tot_sc}/4점 · U/D {ud_ratio_calc:.2f} · RSNH={st['rsnh']})", "통과" if tot_sc >= 2 else "보류", f"4대 지표 {tot_sc}/4점 ({grade_lbl}) · ADR20 {st['adr20']*100:.1f}% 변동성 고려 0.5R 준수"),
        ("G-4", "KRX 시장조치(투자경고·단기과열 예고) 확인", "보류", "진입 직전 오전 8시 KRX 시장조치 공시(매매정지·단일가) 미지정 여부 확인 필수"),
        ("G-5", "Open Heat 5% 이내 & 초기 손절가 고정", "보류", "신규 진입 후 계좌 전체 Open Heat 5% 이내 확인 + 체결 즉시 자동 손절주문 등록"),
    ]
    for idx, (gid, gnm, gst, gdesc) in enumerate(gates, start=24):
        ws2[f"A{idx}"] = gid
        ws2.merge_cells(f"B{idx}:D{idx}"); ws2[f"B{idx}"] = gnm
        ws2[f"E{idx}"] = gst
        ws2.merge_cells(f"F{idx}:M{idx}"); ws2[f"F{idx}"] = gdesc
        style_range(ws2, 1, idx, 13, idx, font=FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws2[f"A{idx}"].alignment = ALIGN_C; ws2[f"A{idx}"].font = FONT_BOLD
        ws2[f"E{idx}"].alignment = ALIGN_C; ws2[f"E{idx}"].font = FONT_BOLD
        ws2[f"E{idx}"].fill = PatternFill("solid", fgColor=GREEN_BG if gst == "통과" else (RED_BG if gst == "위반" else YELLOW_BG))
        ws2.row_dimensions[idx].height = 22

    dv_gate = DataValidation(type="list", formula1='"통과,보류,위반"', allow_blank=True)
    ws2.add_data_validation(dv_gate)
    dv_gate.add("E24:E28")
    for i, w in enumerate([28, 12, 12, 11, 15, 13, 13, 10, 12, 12, 12, 12, 36], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # --- Sheet 3: 3_주봉_3주타이트 ---
    ws3.merge_cells("A1:L1")
    ws3["A1"] = f"{name} ({code}) 주봉 구조 · 20일/50일선 추세 · 3주 타이트 분석 ({target_date} 기준)"
    style_range(ws3, 1, 1, 12, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws3.row_dimensions[1].height = 28

    ws3.merge_cells("A2:L2")
    ws3["A2"] = "모든 주봉 시·고·저·종·거래량·WCR·변동폭·4주선은 [4_일별시세_원장] 시트의 해당 주차 행 범위에서 수식으로 자동 집계됩니다."
    style_range(ws3, 1, 2, 12, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)
    ws3.row_dimensions[2].height = 20

    h3 = [
        "주차 (기간)", "일봉행범위", "주봉 시가", "주봉 고가", "주봉 저가", "주봉 종가",
        "주간 등락률", "주봉 거래량(주)", "주봉 WCR\n(종가위치)", "주봉 변동폭\n((H-L)/H)",
        "4주 이평선\n(SMA4)", "추세추종 주봉 구조 해석"
    ]
    for ci, h in enumerate(h3, start=1):
        ws3.cell(row=3, column=ci, value=h)
    style_range(ws3, 1, 3, 12, 3, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)
    ws3.row_dimensions[3].height = 28

    recent_weeks = sorted(iso_week_rows.items())[-6:]
    w_closes, w_vols = [], []
    for i, (yw, r_list) in enumerate(recent_weeks):
        r = 4 + i
        r_start, r_end = min(r_list), max(r_list)
        sub_df = df50.iloc[(r_start - 4):(r_end - 3)]
        sd_mmdd = str(sub_df.iloc[0]["date"])[5:10].replace("-", "/")
        ed_mmdd = str(sub_df.iloc[-1]["date"])[5:10].replace("-", "/")
        w_open = float(sub_df.iloc[0]["open"])
        w_high = float(sub_df["high"].max())
        w_low = float(sub_df["low"].min())
        w_close = float(sub_df.iloc[-1]["close"])
        w_vol = float(sub_df["volume"].sum())
        w_wcr = 1.0 if w_high == w_low else (w_close - w_low) / (w_high - w_low)
        w_rng = (w_high - w_low) / w_high if w_high > 0 else 0.0
        w_closes.append(w_close)
        w_vols.append(w_vol)
        w_sma4 = sum(w_closes[-4:]) / len(w_closes[-4:])
        w_chg = 0.0 if i == 0 else ((w_close - w_closes[i - 1]) / w_closes[i - 1] if w_closes[i - 1] > 0 else 0.0)

        if i == len(recent_weeks) - 1:
            w_desc = f"최근 주간 {w_chg*100:+.1f}% (WCR {w_wcr*100:.1f}%, 변동폭 {w_rng*100:.1f}%) · {st['pattern']} 패턴 진행"
        elif w_chg >= 0.15 and w_wcr >= 0.65:
            w_desc = f"강한 장대양봉 돌파 ({w_chg*100:+.1f}%, WCR {w_wcr*100:.1f}%) · 추세 확장 구간"
        elif abs(w_chg) <= 0.05 and i > 0 and w_vol < w_vols[i - 1]:
            w_desc = f"거래량 감소 수축 소화 ({w_chg*100:+.1f}%, 거래량 전주 대비 감소)"
        elif w_chg < 0:
            w_desc = f"매물 소화 및 눌림 조정 ({w_chg*100:+.1f}%, WCR {w_wcr*100:.1f}%)"
        else:
            w_desc = f"상승 추세 유지 ({w_chg*100:+.1f}%, WCR {w_wcr*100:.1f}%)"

        ws3.cell(row=r, column=1, value=f"{yw} ({sd_mmdd}~{ed_mmdd})").number_format = "@"
        ws3.cell(row=r, column=2, value=f"4시트 {r_start}~{r_end}행")
        ws3.cell(row=r, column=3, value=f"='4_일별시세_원장'!B{r_start}").number_format = "#,##0"
        ws3.cell(row=r, column=4, value=f"=MAX('4_일별시세_원장'!C{r_start}:C{r_end})").number_format = "#,##0"
        ws3.cell(row=r, column=5, value=f"=MIN('4_일별시세_원장'!D{r_start}:D{r_end})").number_format = "#,##0"
        ws3.cell(row=r, column=6, value=f"='4_일별시세_원장'!E{r_end}").number_format = "#,##0"
        ws3.cell(row=r, column=7, value=(0.0 if i == 0 else f"=IF(F{r-1}=0,0,(F{r}-F{r-1})/F{r-1})")).number_format = "+0.0%;-0.0%;0.0%"
        ws3.cell(row=r, column=8, value=f"=SUM('4_일별시세_원장'!H{r_start}:H{r_end})").number_format = "#,##0"
        ws3.cell(row=r, column=9, value=f"=IF(D{r}=E{r},1,(F{r}-E{r})/(D{r}-E{r}))").number_format = "0.0%"
        ws3.cell(row=r, column=10, value=f"=IF(D{r}=0,0,(D{r}-E{r})/D{r})").number_format = "0.0%"
        ws3.cell(row=r, column=11, value=(f"=AVERAGE(F{r-3}:F{r})" if i >= 3 else f"=AVERAGE(F4:F{r})")).number_format = "#,##0"
        ws3.cell(row=r, column=12, value=w_desc)

        set_cached(cache_map, ws3.title, f"C{r}", w_open)
        set_cached(cache_map, ws3.title, f"D{r}", w_high)
        set_cached(cache_map, ws3.title, f"E{r}", w_low)
        set_cached(cache_map, ws3.title, f"F{r}", w_close)
        if i > 0:
            set_cached(cache_map, ws3.title, f"G{r}", w_chg)
        set_cached(cache_map, ws3.title, f"H{r}", w_vol)
        set_cached(cache_map, ws3.title, f"I{r}", w_wcr)
        set_cached(cache_map, ws3.title, f"J{r}", w_rng)
        set_cached(cache_map, ws3.title, f"K{r}", w_sma4)

        style_range(ws3, 1, r, 12, r, font=FONT_DATA, fill=FILL_ZEBRA if r % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_R)
        ws3.cell(row=r, column=1).alignment = ALIGN_C
        ws3.cell(row=r, column=2).alignment = ALIGN_C
        ws3.cell(row=r, column=12).alignment = ALIGN_L
        ws3.row_dimensions[r].height = 22

    w_last_row = 3 + len(recent_weeks)
    tight_r = w_last_row + 1
    if len(w_closes) >= 3:
        c3 = w_closes[-3:]
        gap3 = (max(c3) - min(c3)) / min(c3) if min(c3) > 0 else 1.0
        tight_str = "3WT 충족(<=2.5%) — 수축 고점 돌파 감시" if gap3 <= 0.025 else f"비충족({gap3*100:.1f}%) — 추가 수축 또는 눌림(20일/50일선) 대기"
        ws3.cell(row=tight_r, column=1, value="최근 3주 종가 격차 (3WT)")
        ws3.cell(row=tight_r, column=2, value=f"=IF(MIN(F{w_last_row-2}:F{w_last_row})=0,0,(MAX(F{w_last_row-2}:F{w_last_row})-MIN(F{w_last_row-2}:F{w_last_row}))/MIN(F{w_last_row-2}:F{w_last_row}))").number_format = "0.0%"
        ws3.merge_cells(f"C{tight_r}:L{tight_r}")
        ws3.cell(row=tight_r, column=3, value=f'=IF(B{tight_r}<=0.025,"3WT 충족(<=2.5%) — 수축 고점 돌파 감시","비충족 — 추가 수축 또는 눌림(20일/50일선) 대기")')
        set_cached(cache_map, ws3.title, f"B{tight_r}", gap3)
        set_cached(cache_map, ws3.title, f"C{tight_r}", tight_str)
        style_range(ws3, 1, tight_r, 12, tight_r, font=FONT_BOLD, fill=FILL_SEC, border=BORDER_ALL, alignment=ALIGN_C)

    diag_hdr_r = tight_r + 2
    ws3.merge_cells(f"A{diag_hdr_r}:L{diag_hdr_r}")
    ws3[f"A{diag_hdr_r}"] = f"주봉 4대 패턴 & 트레일링 스탑 핵심 진단 ({target_date} 기준)"
    style_range(ws3, 1, diag_hdr_r, 12, diag_hdr_r, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)

    max_wvol = max(w_vols) if w_vols else 0
    diag_rows = [
        ("주봉 패턴 판정", f"{st['pattern']} · 52주 고점 대비 {st['dd_from_52h']*100:.1f}%", f"당일 종가 {int(st['close']):,}원 (DCR {st['dcr']*100:.1f}%). {int(st['entry_p']):,}원 돌파 또는 {int(pullback_ent):,}원 눌림 재시험 공략."),
        ("20일/50일선 트레일링 스탑", f"20일선 {int(st['sma20']):,}원 · 50일선 {int(st['sma50']):,}원", f"20일·50일·150일선({int(st['sma150']):,}원) 정배열(스테이지 2). 초강세 주도주 규칙상 20일선(단기)/50일선(중기) 이탈 전까지 보유."),
        ("주봉 거래량 건조 확인", f"최근 6주 최대 거래량 {int(max_wvol):,}주", f"50일 U/D 거래량비 {ud_ratio_calc:.2f} · 돌파 시 거래량 확장과 조정 시 거래량 수축 여부를 주봉 단위로 지속 점검."),
        ("주봉 RS 라인 (vs 지수)", f"RSNH = {st['rsnh']} ({mkt} 대비)", f"{mkt} 지수 대비 26주 상대강도 신고가 {'돌파 확인(선도주)' if st['rsnh'] == 'Y' else '미도달(추가 상대강도 확인 필요)'}."),
        ("클라이맥스 / 1차 목표 전략", f"현재 {st['atr_ext']:.2f}ATR · 1차목표 {int(st['target_7atr']):,}원", f"50일선+7ATR({int(st['target_7atr']):,}원)~8ATR({int(st['target_8atr']):,}원) 구간 도달 시 1/3~1/2 강세 분할 익절, 잔량 추세 보유."),
    ]
    for offset, (dk, dv, dm) in enumerate(diag_rows, start=1):
        rr = diag_hdr_r + offset
        ws3.merge_cells(f"A{rr}:B{rr}"); ws3[f"A{rr}"] = dk
        ws3.merge_cells(f"C{rr}:E{rr}"); ws3[f"C{rr}"] = dv
        ws3.merge_cells(f"F{rr}:L{rr}"); ws3[f"F{rr}"] = dm
        style_range(ws3, 1, rr, 12, rr, font=FONT_DATA, fill=FILL_ZEBRA if offset % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws3[f"A{rr}"].font = FONT_BOLD; ws3[f"A{rr}"].fill = FILL_SEC
        ws3[f"C{rr}"].font = FONT_BOLD
        ws3.row_dimensions[rr].height = 24

    chart_start_r = diag_hdr_r + len(diag_rows) + 2
    w_lc = LineChart()
    w_lc.title = f"{name} 최근 6주 주봉 종가 vs 4주선"
    w_lc.add_data(Reference(ws3, min_col=6, min_row=3, max_row=w_last_row), titles_from_data=True)
    w_lc.add_data(Reference(ws3, min_col=11, min_row=3, max_row=w_last_row), titles_from_data=True)
    w_lc.set_categories(Reference(ws3, min_col=1, min_row=4, max_row=w_last_row))
    w_lc.width, w_lc.height = 21, 8
    ws3.add_chart(w_lc, f"A{chart_start_r}")

    w_vc = BarChart()
    w_vc.title = f"{name} 최근 6주 주봉 거래량"
    w_vc.legend = None
    w_vc.add_data(Reference(ws3, min_col=8, min_row=3, max_row=w_last_row), titles_from_data=True)
    w_vc.set_categories(Reference(ws3, min_col=1, min_row=4, max_row=w_last_row))
    w_vc.width, w_vc.height = 21, 8
    ws3.add_chart(w_vc, f"A{chart_start_r + 16}")

    for i, w in enumerate([22, 15, 11, 11, 11, 11, 11, 14, 11, 12, 12, 44], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    run_qa_gate(wb, target_date, stock_name=name)
    safe_name = re.sub(r'[\\/:*?"<>|]', "_", name)
    out_path = f"{target_date}_{safe_name}_스크리닝분석.xlsx"
    wb.save(out_path)
    inject_cached_values(out_path, cache_map)
    return out_path


# ==============================================================================
# 6. Pre-Flight QA 게이트 (금지어 · 차트 날짜/종목명 검증)
# ==============================================================================
def extract_chart_title(ch) -> str:
    t = getattr(ch, "title", None)
    if t is None:
        return ""
    if isinstance(t, str):
        return t
    try:
        return t.tx.rich.p[0].r[0].t
    except Exception:
        return ""


def run_qa_gate(wb: openpyxl.Workbook, target_date: str, stock_name: str | None = None):
    forbidden_terms = ["닉슈미트", "닉 슈미트"]
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    for ft in forbidden_terms:
                        assert ft not in val, f"[QA FAIL] 금지어 '{ft}' 발견 ({sheet.title}): {val}"
        for ch in sheet._charts:
            title_txt = extract_chart_title(ch)
            if sheet.title == "3_피드백_대시보드":
                assert target_date in title_txt, f"[QA FAIL] 차트 제목에 당일 날짜({target_date}) 누락: {title_txt}"
            if stock_name:
                assert stock_name in title_txt, f"[QA FAIL] 차트 제목에 종목명({stock_name}) 누락: {title_txt}"


# ==============================================================================
# 7. 메인 실행 함수
# ==============================================================================
def main():
    print("=== 추세추종 v3 일일 자동 스크리닝 시작 ===")
    target_date, kospi_df, kosdaq_df = check_market_open_and_get_date()
    print(f"[기준 개장일 확정] {target_date}")

    load_industry_maps()

    print("[1/4] 코스피 상승률 TOP 20 수집 및 필터링 중...")
    kospi_top20, kospi_excl = collect_market_top20("KOSPI", kospi_df, target_date)
    print(f" -> 코스피 확정 {len(kospi_top20)}종목 (제외 {len(kospi_excl)}종목)")

    print("[2/4] 코스닥 상승률 TOP 20 수집 및 필터링 중...")
    kosdaq_top20, kosdaq_excl = collect_market_top20("KOSDAQ", kosdaq_df, target_date)
    print(f" -> 코스닥 확정 {len(kosdaq_top20)}종목 (제외 {len(kosdaq_excl)}종목)")

    prev_entries = load_latest_journal_via_gas(target_date)
    all_a_stocks = [s for s in (kospi_top20 + kosdaq_top20) if s["group"] == "A군(타점대기)"]
    updated_entries = update_journal_entries(prev_entries, all_a_stocks, target_date)

    print("[3/4] 엑셀 파일 생성 · XML 캐시 주입 · QA 검증 중...")
    generated_files = [
        build_main_workbook("코스피", target_date, kospi_top20, kospi_excl, updated_entries, kospi_df, kosdaq_df),
        build_main_workbook("코스닥", target_date, kosdaq_top20, kosdaq_excl, updated_entries, kospi_df, kosdaq_df),
    ]
    for st in all_a_stocks:
        generated_files.append(build_individual_a_workbook(st, target_date))

    print(f"[4/4] Google Drive ({target_date} 폴더) 업로드 중 (Apps Script 웹 앱)...")
    for fp in generated_files:
        link = upload_xlsx_via_gas(target_date, fp)
        print(f" -> 업로드 완료: {fp} | {link}")

    print(f"=== 완료! 총 {len(generated_files)}개 파일 생성 및 업로드 성공 (A군 {len(all_a_stocks)}종목) ===")


if __name__ == "__main__":
    main()
