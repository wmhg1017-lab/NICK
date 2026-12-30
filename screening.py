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
# 1. 네이버 증권 데이터 수집 (정규장 개장 확인 · 지수 · 상승률 상위 · 260일 일봉)
# ==============================================================================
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


def fetch_stock_basic_info(code: str) -> dict:
    info = {
        "excluded": False,
        "exclude_reason": "",
        "sector": "기타",
        "trading_value_eok": 0.0,
        "high52": 0.0,
    }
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

            alert_type = str(data.get("marketWarningType", "") or data.get("investmentAlertType", "")).upper()
            if any(k in alert_type for k in ("WARNING", "RISK", "CAUTION_VENTILATION", "MANAGEMENT")):
                info["excluded"] = True
                info["exclude_reason"] = f"시장조치({alert_type})"
                return info

            tv_raw = data.get("accumulatedTradingValue")
            if tv_raw:
                tv_num = parse_number(tv_raw)
                info["trading_value_eok"] = (tv_num / 1e8) if tv_num > 10_000_000 else (tv_num / 100.0)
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

            sector_name = d2.get("industryName") or d2.get("sectorName")
            if sector_name:
                info["sector"] = str(sector_name)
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
    else:
        entry_p, stop_p, sl_pct, rec_qty, target_7atr = None, None, None, 0, None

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
        "open": open_p, "close": close_p, "chg_pct": chg_pct, "high": high_p, "low": low_p,
        "high52": high52, "tv_eok": round(tv_eok, 1), "dd_from_52h": dd_from_52h, "dcr": dcr,
        "aligned": is_aligned, "ipo_2w": is_ipo_2w, "group": group, "pattern": pattern,
        "adr20": round(adr20, 4), "ud_vol": ud_vol, "rsnh": rsnh, "atr_ext": atr_ext,
        "score": score, "sma20": round(sma20, 0), "sma50": round(sma50, 0),
        "sma150": round(sma150, 0), "atr14": round(atr14, 0),
        "entry_p": entry_p, "stop_p": stop_p, "sl_pct": sl_pct, "rec_qty": rec_qty, "target_7atr": target_7atr,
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
# 4. 5시트 메인 엑셀 생성 (코스피 / 코스닥 각각 1개)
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

    # --- Sheet 0: 0_시장진단_포스처 ---
    ws0 = wb.active
    ws0.title = "0_시장진단_포스처"
    ws0.merge_cells("A1:K1")
    ws0["A1"] = f"추세추종 v3 — {target_date} {market_kr} 시장 환경 진단 · 랠리 품질 9대 점검 · 5단계 포스처 (0_시장진단_포스처)"
    style_range(ws0, 1, 1, 11, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws0.row_dimensions[1].height = 30

    ws0.merge_cells("A2:K2")
    ws0["A2"] = f"마감 시황({target_date}): 코스피 {k_last['close']:,.2f} ({k_chg:+.2f}%) · 코스닥 {q_last['close']:,.2f} ({q_chg:+.2f}%) | 개별 종목 차트 확인 전 반드시 시장 포스처(Step 1~5)를 먼저 확정하세요."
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
    rally_items = [
        (1, "신규 돌파의 후속 강세 유지", "충족(Met)" if a_cnt >= 2 else "형성중(Forming)", f"{target_date} {market_kr} A군(52주 신고가 근접 정배열) {a_cnt}종목 출현"),
        (2, "FTD 이후 52주 신고가 > 신저가 지속", "형성중(Forming)", f"코스피 {k_last['close']:,.2f}({k_chg:+.2f}%) · 코스닥 {q_last['close']:,.2f}({q_chg:+.2f}%) 마감"),
        (3, "유동성 복귀에 따른 일간 변동폭 축소", "미충족(Not Met)", "개별 주도주 일중 변동성(ADR) 점검 필요"),
        (4, "고성장 그룹의 시장 주도", "충족(Met)" if a_cnt >= 1 else "형성중(Forming)", f"당일 {market_kr} 주도 업종 확산 여부 점검"),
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
    ws0["G4"] = f"4. 당일 {market_kr} 상위 업종 건강도 참고 ({target_date})"
    style_range(ws0, 7, 4, 11, 4, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for i, h in enumerate(["섹터 / 테마명", "출현수", "A군수", "C군수", "당일 섹터 상태"], start=7):
        ws0.cell(row=5, column=i, value=h)
    style_range(ws0, 7, 5, 11, 5, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    sec_counts = {}
    for st in top20:
        s = st["sector"]
        sec_counts.setdefault(s, [0, 0, 0])
        sec_counts[s][0] += 1
        if st["group"] == "A군(타점대기)":
            sec_counts[s][1] += 1
        elif st["group"] == "C군(CC추적)":
            sec_counts[s][2] += 1
    top_secs = sorted(sec_counts.items(), key=lambda x: (-x[1][0], -x[1][1]))[:7]
    for idx, (sec_name, (tot, a_c, c_c)) in enumerate(top_secs, start=6):
        ws0.cell(row=idx, column=7, value=sec_name)
        ws0.cell(row=idx, column=8, value=tot)
        ws0.cell(row=idx, column=9, value=a_c)
        ws0.cell(row=idx, column=10, value=c_c)
        ws0.cell(row=idx, column=11, value=f'=IF(I{idx}>=1,"건강(Green: A군출현)",IF(J{idx}>=2,"보통(Yellow: CC군집)","관찰(중립)"))')
        sec_label = "건강(Green: A군출현)" if a_c >= 1 else ("보통(Yellow: CC군집)" if c_c >= 2 else "관찰(중립)")
        set_cached(cache_map, ws0.title, f"K{idx}", sec_label)
        style_range(ws0, 7, idx, 11, idx, font=FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_C)
        ws0.cell(row=idx, column=7).alignment = ALIGN_L

    ws0.merge_cells("A12:K12")
    ws0["A12"] = f"2. 랠리 품질 9대 체크리스트 (Rally Quality Checklist — {target_date} 기준)"
    style_range(ws0, 1, 12, 11, 12, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws0["A13"], ws0["B13"], ws0["C13"] = "No", "랠리 품질 검증 항목", "현재 판정 (드롭다운)"
    ws0.merge_cells("D13:K13")
    ws0["D13"] = f"판단 기준 및 {target_date} 시장 관찰 메모"
    style_range(ws0, 1, 13, 11, 13, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    if top_secs:
        rally_items[3] = (4, "고성장 그룹의 시장 주도", rally_items[3][2], f"당일 상위 업종: {', '.join([x[0] for x in top_secs[:3]])}")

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
    for i, w in enumerate([28, 22, 18, 16, 16, 4, 24, 10, 10, 10, 22], start=1):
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
        "수급 · 섹터 · 타점 전략 메모", "등급/패턴"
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

    ws1.merge_cells("A26:AA26"); ws1["A26"] = "4. 추세추종 v3 전체 등급 · 패턴 주석표"
    style_range(ws1, 1, 26, 27, 26, font=FONT_SEC, fill=FILL_SEC, border=BORDER_ALL, alignment=ALIGN_L)
    ws1.merge_cells("A27:C27"); ws1["A27"] = "등급/패턴 코드"
    ws1.merge_cells("D27:F27"); ws1["D27"] = "패턴 명칭"
    ws1.merge_cells("G27:P27"); ws1["G27"] = "핵심 구조 및 판별 기준"
    ws1.merge_cells("Q27:AA27"); ws1["Q27"] = "매수 트리거 · 대응 전략"
    style_range(ws1, 1, 27, 27, 27, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    legends = [
        ("A-IW", "인사이드 위크 (Inside Week)", "직전 강한 주봉 양봉 범위 내 수축 + 거래량 감소 + WCR 50%↑", "고점 상향 돌파 시 진입, 저점 이탈 시 손절(8% 한도)"),
        ("A-3WT", "3주 타이트 (3-Weeks Tight)", "3주 연속 주봉 종가 격차 2.5% 이내 밀집 + 50일선(10주선) 위 지지", "3주 수축 최고점 거래량 동반 돌파 시 진입"),
        ("A-재시험", "저항→지지 전환 (S/R Flip)", "돌파 후 거래량 감소하며 기존 피봇 및 20일/50일선 재시험", "피봇 지지 반등 양봉 또는 직전 고점 돌파 시 진입"),
        ("B-신규상장", "신규상장 관찰 (IPO 베이스)", "상장 2주 이내 극고변동성 종목", "즉시 진입 금지, 첫 베이스 형성 관찰"),
        ("C-CC1단계", "성격 변화 1단계", "고점 대비 -25% 초과 역배열 + 거래대금 100억↑ 대량 반등", "즉시 매수 금지, 주봉 저점 높이기(HL) 추적"),
        ("C-CC승격", "성격 변화 승격 관심", "50일선>150일선 전환 + 대량 거래 반등 (고점 -25% 접근 대기)", "A군 승격 및 첫 지지선 반등 시 진입"),
        ("탈락-유동성/저가", "1차 즉시 탈락 컷", "주가 2,000원 미만 또는 거래대금 50억 미만", "매매 및 차트 재확인 제외"),
        ("탈락-윗꼬리(DCR)", "긴 윗꼬리 탈락 컷", "당일 종가위치(DCR) 40% 미만 분배형 캔들", "추격 매수 금지 및 제외"),
        ("탈락-역배열", "역배열·단발성 급등", "정배열 미충족 및 거래대금 100억 미만 단발성 급등", "제외"),
    ]
    for idx, (c_l, n_l, d_l, s_l) in enumerate(legends, start=28):
        ws1.merge_cells(f"A{idx}:C{idx}"); ws1[f"A{idx}"] = c_l
        ws1.merge_cells(f"D{idx}:F{idx}"); ws1[f"D{idx}"] = n_l
        ws1.merge_cells(f"G{idx}:P{idx}"); ws1[f"G{idx}"] = d_l
        ws1.merge_cells(f"Q{idx}:AA{idx}"); ws1[f"Q{idx}"] = s_l
        style_range(ws1, 1, idx, 27, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws1[f"A{idx}"].alignment = ALIGN_C
        ws1[f"A{idx}"].font = FONT_BOLD
        ws1.row_dimensions[idx].height = 22

    for i, w in enumerate([11, 9, 17, 9, 16, 10, 8, 10, 10, 11, 13, 11, 9, 9, 8, 16, 10, 10, 8, 10, 8, 11, 11, 10, 18, 52, 15], start=1):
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
    ws2["A2"] = "원칙: 편입 종목은 청산 후에도 삭제하지 않고 누적 보존합니다. 기준 계좌총액 10,000,000원 (Step 2 0.5R=50,000원 / 기본 1R=100,000원, 25% 비중 상한=2,500,000원)."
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
    for i, w in enumerate([6, 12, 12, 15, 11, 14, 10, 11, 12, 10, 12, 10, 13, 11, 12, 11, 13, 10, 10, 13, 13], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "E5"

    # --- Sheet 3: 3_피드백_대시보드 ---
    ws3 = wb.create_sheet("3_피드백_대시보드")
    ws3.merge_cells("A1:E1")
    ws3["A1"] = f"추세추종 v3 — 계좌 피드백 · 5단계 포스처 · {target_date} {market_kr} TOP 20 대시보드"
    style_range(ws3, 1, 1, 5, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws3.row_dimensions[1].height = 30

    ws3.merge_cells("A2:E2")
    ws3["A2"] = f"시트 0(시장진단) · 시트 1({target_date} {market_kr} TOP 20) · {journal_name} 실시간 연동"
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
        ("현재 보유 종목 수 (실제 보유)", f'=COUNTIF(\'{journal_name}\'!P5:P104,"보유중")', '0"종목"', "실제 보유중 종목 수 (가상 추적 미보유 별도)", False, hold_cnt),
        ("현재 주식 투입 비중 (노출도)", f'=IF(B5=0,0,SUMIFS(\'{journal_name}\'!M5:M104,\'{journal_name}\'!P5:P104,"보유중")/B5)', "0.0%", "Step 2(Testing) 권장 노출도 15~35%", False, hold_invested / ACCOUNT_EQUITY),
        ("계좌 전체 열린 리스크 (Open Heat)", f'=IF(B5=0,0,SUM(\'{journal_name}\'!T5:T104)/B5)', "0.00%", "전 종목 동시 손절 시 타격률 (5% 이하 필수)", False, total_heat / ACCOUNT_EQUITY),
        ("보유 종목 평균 R배수", f'=IFERROR(AVERAGEIF(\'{journal_name}\'!P5:P104,"보유중",\'{journal_name}\'!S5:S104),0)', '+0.00"R";-0.00"R";0.00"R"', "기존 포지션 수익 쿠션 (+1R 이상 양호)", False, avg_hold_r),
        ("최근 3주 청산 누적 R배수", f'=SUMIF(\'{journal_name}\'!P5:P104,"청산",\'{journal_name}\'!S5:S104)', '+0.00"R";-0.00"R";0.00"R"', "최근 시장의 보상 여부 (-2R 이하 경계)", False, closed_r_sum),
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
    ws3["A15"] = f"2. {target_date} {market_kr} 상승률 TOP 20 4분류 현황 (자동 연동)"
    style_range(ws3, 1, 15, 5, 15, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["분류 등급", "종목 수", "구성 비중", "핵심 행동 지침", f"{target_date} 주요 종목"], start=1):
        ws3.cell(row=16, column=ci, value=h)
    style_range(ws3, 1, 16, 5, 16, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    def names_by_grp(grp_label):
        ns = [x["name"] for x in top20 if x["group"] == grp_label]
        return ", ".join(ns[:6]) + (f" 외 {len(ns)-6}종목" if len(ns) > 6 else "") if ns else "없음"

    denom = len(top20)
    cats = [
        ("A군(타점대기)", "A_타점대기 폴더 · 4대 지표 및 4시트 개별 파일 확인", names_by_grp("A군(타점대기)")),
        ("B군(신규상장관찰)", "극고변동 신규상장주 · 첫 베이스 형성 전 진입 보류", names_by_grp("B군(신규상장관찰)")),
        ("C군(CC추적)", "C_CC추적 폴더 · 주말 주봉 저점 높이기(HL) 확인", names_by_grp("C군(CC추적)")),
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

    ws3.merge_cells("A23:E23")
    ws3["A23"] = f"3. {target_date} {market_kr} TOP 20 상위 업종/테마 군집"
    style_range(ws3, 1, 23, 5, 23, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["업종/테마", "출현 종목 수", "A·B군 수", "C군 수", f"{target_date} 포함 종목"], start=1):
        ws3.cell(row=24, column=ci, value=h)
    style_range(ws3, 1, 24, 5, 24, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    for idx, (sec_name, (tot_s, a_s, c_s)) in enumerate(top_secs[:5], start=25):
        sec_stocks = [x["name"] for x in top20 if x["sector"] == sec_name]
        ab_s = sum(1 for x in top20 if x["sector"] == sec_name and x["group"] in ("A군(타점대기)", "B군(신규상장관찰)"))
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
    ws4["A1"] = f"추세추종 v3 — 5대 실전 체크리스트 & 규율 점검표 ({target_date} · {market_kr})"
    style_range(ws4, 1, 1, 7, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws4.row_dimensions[1].height = 30
    ws4.merge_cells("A2:G2")
    ws4["A2"] = "각 시점별 [E열 점검 상태] 드롭다운을 '완료'로 변경해 규율을 점검하세요."
    style_range(ws4, 1, 2, 7, 2, font=FONT_SUB, fill=FILL_SEC, alignment=ALIGN_L)

    for ci, h in enumerate(["체크리스트 구분", "번호", "체크 항목", "실행 기준", "점검 상태", "최근 점검일", "비고"], start=1):
        ws4.cell(row=4, column=ci, value=h)
    style_range(ws4, 1, 4, 7, 4, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    daily_checks = [
        ("① 매수 직전 30초 관문", "1-1", "5단계 포스처 및 피드백 신호등 확인", "Step 1 중단, Step 2 0.5R 파일럿만 허용", "미완료", "", ""),
        ("① 매수 직전 30초 관문", "1-2", "초기 손절 폭 8% 이내 & 50일선 7ATR 이격 검증", "초과 시 추격 매수 금지", "미완료", "", ""),
        ("② 매일 장마감 5분 TOP 20", "2-1", "1차 탈락 컷(2,000원/50억/DCR 40%) 적용", f"{target_date} {market_kr} 자동 필터링 완료", "완료", target_date, ""),
        ("② 매일 장마감 5분 TOP 20", "2-2", "제외 대상(우선주/관리/경고/ETF/스팩) 대체", f"{len(excluded_log)}종목 제외 및 순차 대체 완료", "완료", target_date, ""),
        ("② 매일 장마감 5분 TOP 20", "2-3", "A군 4대 선별지표(ADR/U/D/RSNH/ATR) 산출", f"당일 A군 {a_cnt}종목 산출 완료", "완료", target_date, ""),
        ("③ 금요일 15분 주봉 점검", "3-1", "20일선/50일선 주봉 종가 이탈 및 스탑 상향", "금요일 마감 전 2단계 청산 실행", "미완료", "", ""),
        ("④ 주말 30분 스크리닝", "4-1", "랠리 품질 9대 채점 & C군 승격 심사", "주봉 HL 확인 종목만 A군 승격", "미완료", "", ""),
        ("⑤ 월말 20분 복기", "5-1", "패턴별 R배수 & 2아웃 종목 격리 감사", "규율 위반 손절 원인 교정", "미완료", "", ""),
    ]
    for idx, row_c in enumerate(daily_checks, start=5):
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
        ws4.row_dimensions[idx].height = 23

    dv_chk = DataValidation(type="list", formula1='"완료,미완료"', allow_blank=True)
    ws4.add_data_validation(dv_chk)
    dv_chk.add("E5:E12")
    for i, w in enumerate([24, 8, 36, 44, 12, 13, 20], start=1):
        ws4.column_dimensions[get_column_letter(i)].width = w

    run_qa_gate(wb, target_date)
    out_path = f"{target_date}_{market_kr}_추세추종_v3_완전판_스크리닝.xlsx"
    wb.save(out_path)
    inject_cached_values(out_path, cache_map)
    return out_path


# ==============================================================================
# 5. A군 개별 종목 고정 4시트 엑셀 생성 (SMA20/SMA50 · 16열 원장 · XML 캐시 주입)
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

    # --- Sheet 4: 4_일별시세_원장 (16열 · 기관/외인 수급 제외 · 공란 0개) ---
    ws4.merge_cells("A1:P1")
    ws4["A1"] = f"{name} ({code} · {mkt}) — 최근 50거래일 일별 시세 및 핵심 지표 원장 ({target_date})"
    style_range(ws4, 1, 1, 16, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws4.row_dimensions[1].height = 28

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

    # --- Sheet 1: 1_종합_스크리닝_대시보드 ---
    ws1.merge_cells("A1:F1")
    ws1["A1"] = f"{name} ({code} · {mkt}) — 추세추종 v3 종합 스크리닝 대시보드 ({target_date})"
    style_range(ws1, 1, 1, 6, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws1.row_dimensions[1].height = 28

    profile_rows = [
        ("종목명 / 코드 / 시장", f"{name} ({code}) · {mkt}", "업종/섹터", st["sector"]),
        ("당일 종가 (등락률)", f"{int(st['close']):,}원 ({st['chg_pct']*100:+.2f}%)", "고가 / 저가", f"{int(st['high']):,}원 / {int(st['low']):,}원"),
        ("거래대금 / DCR", f"{st['tv_eok']:,.1f}억 원", "당일 DCR", f"{st['dcr']*100:.1f}%"),
        ("52주 최고가 / 괴리율", f"{int(st['high52']):,}원 ({st['dd_from_52h']*100:.1f}%)", "20일선 / 50일선", f"{int(st['sma20']):,}원 / {int(st['sma50']):,}원"),
        ("자동 분류 / 패턴", f"{st['group']} / {st['pattern']}", "1차 목표가(50일+7ATR)", f"{int(st['target_7atr']):,}원"),
    ]
    for idx, (k1, v1, k2, v2) in enumerate(profile_rows, start=3):
        ws1[f"A{idx}"], ws1[f"B{idx}"] = k1, v1
        ws1.merge_cells(f"B{idx}:C{idx}")
        ws1[f"D{idx}"], ws1[f"E{idx}"] = k2, v2
        ws1.merge_cells(f"E{idx}:F{idx}")
        style_range(ws1, 1, idx, 6, idx, font=FONT_DATA, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_L)
        ws1[f"A{idx}"].font = FONT_BOLD; ws1[f"A{idx}"].fill = FILL_SEC
        ws1[f"D{idx}"].font = FONT_BOLD; ws1[f"D{idx}"].fill = FILL_SEC
        ws1.row_dimensions[idx].height = 22

    ws1.merge_cells("A9:F9"); ws1["A9"] = "4대 핵심 선별지표 자동 채점 (50거래일 실측)"
    style_range(ws1, 1, 9, 6, 9, font=FONT_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    for ci, h in enumerate(["선별지표 항목", "실측 수치", "통과 기준", "점수", "판정 상태", "세부 해석"], start=1):
        ws1.cell(row=10, column=ci, value=h)
    style_range(ws1, 1, 10, 6, 10, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    s_adr = 1 if (0.035 <= st["adr20"] <= 0.08) else 0
    s_ud = 1 if ud_ratio_calc >= 1.2 else 0
    s_rs = 1 if st["rsnh"] == "Y" else 0
    s_atr = 1 if st["atr_ext"] <= 5.0 else 0
    tot_sc = s_adr + s_ud + s_rs + s_atr
    grade_lbl = "추격금지" if st["atr_ext"] > 7 else ("S등급" if tot_sc >= 3 else ("A등급" if tot_sc == 2 else "보류"))

    ind_rows = [
        ("① ADR% (20일 탄력)", st["adr20"], "0.0%", "3.5% ~ 8.0%", '=IF(AND(B11>=0.035,B11<=0.08),1,0)', '=IF(D11=1,"적정(통과)","변동성주의")', "8% 손절 준수 가능성 검증", None, s_adr, "적정(통과)" if s_adr else "변동성주의"),
        ("② 50일 U/D 거래량비", f"='4_일별시세_원장'!P{sum_row}", "0.00", "1.20 이상", '=IF(B12>=1.2,1,0)', '=IF(D12=1,"매집(통과)","주의")', "50거래일 상승일 vs 하락일 거래량 비율", ud_ratio_calc, s_ud, "매집(통과)" if s_ud else "주의"),
        ("③ RSNH (26주 RS 신고가)", st["rsnh"], "@", "Y (26주 신고가)", '=IF(B13="Y",1,0)', '=IF(D13=1,"RSNH(통과)","미달")', "지수 대비 상대강도 26주 신고가 여부", None, s_rs, "RSNH(통과)" if s_rs else "미달"),
        ("④ 50일선 ATR 이격도", st["atr_ext"], '0.00" ATR"', "5.0배↓ (7배 차단)", '=IF(B14<=5,1,0)', '=IF(B14>7,"과열(차단)",IF(B14<=5,"적정(통과)","주의(5~7ATR)"))', f"50일선({int(st['sma50']):,}원) & ATR14({int(st['atr14']):,}원) 기준", None, s_atr, "과열(차단)" if st["atr_ext"] > 7 else ("적정(통과)" if s_atr else "주의(5~7ATR)")),
    ]
    for idx, (nm, val, nfmt, std, f_sc, f_st, desc, c_val, c_sc, c_st) in enumerate(ind_rows, start=11):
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
        ws1.row_dimensions[idx].height = 22

    ws1["A15"] = "★ 4대 지표 합산 / 최종 등급"
    ws1["B15"] = '=SUM(D11:D14)&" / 4점"'
    ws1["C15"] = "3점↑ S / 2점 A"
    ws1["D15"] = '=IF(B14>7,"추격금지",IF(SUM(D11:D14)>=3,"S등급",IF(SUM(D11:D14)=2,"A등급","보류")))'
    ws1.merge_cells("E15:F15")
    ws1["E15"] = "시트 2 조건부 타점 및 0.5R/1.0R 사이징 확인"
    set_cached(cache_map, ws1.title, "B15", f"{tot_sc} / 4점")
    set_cached(cache_map, ws1.title, "D15", grade_lbl)
    style_range(ws1, 1, 15, 6, 15, font=FONT_BOLD, fill=PatternFill("solid", fgColor=GREEN_BG), border=BORDER_ALL, alignment=ALIGN_C)

    lc = LineChart()
    lc.title = f"{name} 50거래일 종가 vs 20일선(SMA20)"
    lc.y_axis.title = "주가(원)"
    lc.add_data(Reference(ws4, min_col=5, min_row=3, max_row=last_data_row), titles_from_data=True)
    lc.add_data(Reference(ws4, min_col=10, min_row=3, max_row=last_data_row), titles_from_data=True)
    lc.set_categories(Reference(ws4, min_col=1, min_row=4, max_row=last_data_row))
    lc.width, lc.height = 21, 8
    ws1.add_chart(lc, "A17")

    vc = BarChart()
    vc.title = f"{name} 50거래일 일별 거래량"
    vc.legend = None
    vc.add_data(Reference(ws4, min_col=8, min_row=3, max_row=last_data_row), titles_from_data=True)
    vc.set_categories(Reference(ws4, min_col=1, min_row=4, max_row=last_data_row))
    vc.width, vc.height = 21, 8
    ws1.add_chart(vc, "A33")
    for i, w in enumerate([24, 15, 16, 12, 16, 36], start=1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    # --- Sheet 2: 2_타점시나리오_사이징 ---
    ws2.merge_cells("A1:K1")
    ws2["A1"] = f"{name} ({code}) 조건부 진입 타점 · 1% / 0.5R 리스크 사이징 ({target_date})"
    style_range(ws2, 1, 1, 11, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws2.row_dimensions[1].height = 28

    ws2["A3"], ws2["B3"] = "총 계좌 평가액(원)", ACCOUNT_EQUITY; ws2["B3"].number_format = "#,##0"
    ws2["A4"], ws2["B4"] = "허용 리스크(%)", DEFAULT_RISK_PCT; ws2["B4"].number_format = "0.00%"
    ws2["A5"], ws2["B5"] = "1회 허용 손실금(원)", "=B3*B4"; ws2["B5"].number_format = "#,##0"
    set_cached(cache_map, ws2.title, "B5", ACCOUNT_EQUITY * DEFAULT_RISK_PCT)
    ws2["A6"], ws2["B6"] = "단일 종목 비중 상한", MAX_POS_WEIGHT; ws2["B6"].number_format = "0.0%"
    style_range(ws2, 1, 3, 2, 6, font=FONT_BOLD, fill=FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_R)
    ws2["B3"].fill = FILL_YELLOW; ws2["B4"].fill = FILL_YELLOW

    h2 = ["시나리오", "진입가(원)", "손절가(원)", "손절폭(%)", "8% 판정", "권장수량(주)", "투입금액(원)", "계좌비중(%)", "+1R 목표가", "+2R 목표가", "전술 메모"]
    for ci, h in enumerate(h2, start=1):
        ws2.cell(row=8, column=ci, value=h)
    style_range(ws2, 1, 8, 11, 8, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    pullback_ent = krx_round(st["close"] * 0.95)
    scenarios = [
        ("① 당일 종가 추격 + 저가 손절", st["close"], st["low"], "당일 저가 손절 8% 초과 시 추격 금지"),
        ("② 당일 고점 돌파 (수축 후)", st["entry_p"], st["stop_p"], f"고점({int(st['high']):,}) 돌파 진입 · -7.5% 손절"),
        ("③ -5% 눌림 재시험 (S/R Flip)", pullback_ent, krx_round(pullback_ent * 0.925), "20일선/피봇 눌림 지지 확인 시 진입"),
        ("④ 종가 가상매매 기준 (-7.5%)", st["close"], krx_round(st["close"] * 0.925), f"매매일지 자동편입 기준 · 1차목표 {int(st['target_7atr']):,}"),
    ]
    for idx, (sc_nm, ep, sp, m_txt) in enumerate(scenarios, start=9):
        sl_p = (ep - sp) / ep if ep > 0 else 0.0
        judge = "추격금지(8%초과)" if sl_p > 0.08 else "진입가능"
        q_rec = min(int((ACCOUNT_EQUITY * DEFAULT_RISK_PCT) / max(ep - sp, 1)), int((ACCOUNT_EQUITY * MAX_POS_WEIGHT) / max(ep, 1))) if (judge == "진입가능" and ep > sp) else 0
        amt = ep * q_rec
        ws2.cell(row=idx, column=1, value=sc_nm)
        ws2.cell(row=idx, column=2, value=ep).number_format = "#,##0"
        ws2.cell(row=idx, column=3, value=sp).number_format = "#,##0"
        ws2.cell(row=idx, column=4, value=f"=(B{idx}-C{idx})/B{idx}").number_format = "0.0%"
        ws2.cell(row=idx, column=5, value=f'=IF(D{idx}>0.08,"추격금지(8%초과)","진입가능")')
        ws2.cell(row=idx, column=6, value=f'=IF(E{idx}="진입가능",MIN(INT($B$5/(B{idx}-C{idx})),INT(($B$3*$B$6)/B{idx})),0)').number_format = "#,##0"
        ws2.cell(row=idx, column=7, value=f"=B{idx}*F{idx}").number_format = "#,##0"
        ws2.cell(row=idx, column=8, value=f"=G{idx}/$B$3").number_format = "0.0%"
        ws2.cell(row=idx, column=9, value=f"=B{idx}+(B{idx}-C{idx})").number_format = "#,##0"
        ws2.cell(row=idx, column=10, value=f"=B{idx}+2*(B{idx}-C{idx})").number_format = "#,##0"
        ws2.cell(row=idx, column=11, value=m_txt)

        set_cached(cache_map, ws2.title, f"D{idx}", sl_p)
        set_cached(cache_map, ws2.title, f"E{idx}", judge)
        set_cached(cache_map, ws2.title, f"F{idx}", q_rec)
        set_cached(cache_map, ws2.title, f"G{idx}", amt)
        set_cached(cache_map, ws2.title, f"H{idx}", amt / ACCOUNT_EQUITY)
        set_cached(cache_map, ws2.title, f"I{idx}", ep + (ep - sp))
        set_cached(cache_map, ws2.title, f"J{idx}", ep + 2 * (ep - sp))

        style_range(ws2, 1, idx, 11, idx, font=FONT_DATA, fill=FILL_ZEBRA if idx % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_R)
        ws2.cell(row=idx, column=1).alignment = ALIGN_L
        ws2.cell(row=idx, column=5).alignment = ALIGN_C
        ws2.cell(row=idx, column=11).alignment = ALIGN_L
    for i, w in enumerate([26, 12, 12, 10, 15, 12, 14, 11, 12, 12, 34], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # --- Sheet 3: 3_주봉_3주타이트 (4_일별시세_원장 정확한 주차 행 범위 수식 참조) ---
    ws3.merge_cells("A1:J1")
    ws3["A1"] = f"{name} ({code}) 주봉 구조 · 20일/50일선 추세 · 3주 타이트 분석 ({target_date})"
    style_range(ws3, 1, 1, 10, 1, font=FONT_TITLE, fill=FILL_TITLE, alignment=ALIGN_L)
    ws3.row_dimensions[1].height = 28

    h3 = ["주차(종료일)", "일봉행범위", "시가", "고가", "저가", "종가", "거래량", "주봉 WCR", "4주선(참고)", "주간 등락률"]
    for ci, h in enumerate(h3, start=1):
        ws3.cell(row=3, column=ci, value=h)
    style_range(ws3, 1, 3, 10, 3, font=FONT_HDR, fill=FILL_HDR, border=BORDER_ALL, alignment=ALIGN_C)

    recent_weeks = sorted(iso_week_rows.items())[-6:]
    w_closes = []
    for i, (yw, r_list) in enumerate(recent_weeks):
        r = 4 + i
        r_start, r_end = min(r_list), max(r_list)
        sub_df = df50.iloc[(r_start - 4):(r_end - 3)]
        w_open = float(sub_df.iloc[0]["open"])
        w_high = float(sub_df["high"].max())
        w_low = float(sub_df["low"].min())
        w_close = float(sub_df.iloc[-1]["close"])
        w_vol = float(sub_df["volume"].sum())
        w_wcr = 1.0 if w_high == w_low else (w_close - w_low) / (w_high - w_low)
        w_closes.append(w_close)
        w_sma4 = sum(w_closes[-4:]) / len(w_closes[-4:])
        w_chg = 0.0 if i == 0 else ((w_close - w_closes[i - 1]) / w_closes[i - 1] if w_closes[i - 1] > 0 else 0.0)

        ws3.cell(row=r, column=1, value=str(sub_df.iloc[-1]["date"])[:10]).number_format = "@"
        ws3.cell(row=r, column=2, value=f"4시트 {r_start}~{r_end}행")
        ws3.cell(row=r, column=3, value=f"='4_일별시세_원장'!B{r_start}").number_format = "#,##0"
        ws3.cell(row=r, column=4, value=f"=MAX('4_일별시세_원장'!C{r_start}:C{r_end})").number_format = "#,##0"
        ws3.cell(row=r, column=5, value=f"=MIN('4_일별시세_원장'!D{r_start}:D{r_end})").number_format = "#,##0"
        ws3.cell(row=r, column=6, value=f"='4_일별시세_원장'!E{r_end}").number_format = "#,##0"
        ws3.cell(row=r, column=7, value=f"=SUM('4_일별시세_원장'!H{r_start}:H{r_end})").number_format = "#,##0"
        ws3.cell(row=r, column=8, value=f"=IF(D{r}=E{r},1,(F{r}-E{r})/(D{r}-E{r}))").number_format = "0.0%"
        ws3.cell(row=r, column=9, value=(f"=AVERAGE(F{r-3}:F{r})" if i >= 3 else f"=AVERAGE(F4:F{r})")).number_format = "#,##0"
        ws3.cell(row=r, column=10, value=(0.0 if i == 0 else f"=IF(F{r-1}=0,0,(F{r}-F{r-1})/F{r-1})")).number_format = "+0.0%;-0.0%;0.0%"

        set_cached(cache_map, ws3.title, f"C{r}", w_open)
        set_cached(cache_map, ws3.title, f"D{r}", w_high)
        set_cached(cache_map, ws3.title, f"E{r}", w_low)
        set_cached(cache_map, ws3.title, f"F{r}", w_close)
        set_cached(cache_map, ws3.title, f"G{r}", w_vol)
        set_cached(cache_map, ws3.title, f"H{r}", w_wcr)
        set_cached(cache_map, ws3.title, f"I{r}", w_sma4)
        if i > 0:
            set_cached(cache_map, ws3.title, f"J{r}", w_chg)

        style_range(ws3, 1, r, 10, r, font=FONT_DATA, fill=FILL_ZEBRA if r % 2 else FILL_WHITE, border=BORDER_ALL, alignment=ALIGN_R)
        ws3.cell(row=r, column=1).alignment = ALIGN_C
        ws3.cell(row=r, column=2).alignment = ALIGN_C

    w_last_row = 3 + len(recent_weeks)
    tight_r = w_last_row + 2
    if len(w_closes) >= 3:
        c3 = w_closes[-3:]
        gap3 = (max(c3) - min(c3)) / min(c3) if min(c3) > 0 else 1.0
        tight_str = "3WT 충족(<=2.5%) — 수축 고점 돌파 감시" if gap3 <= 0.025 else f"비충족({gap3*100:.1f}%) — 추가 수축 또는 눌림(20일/50일선) 대기"
        ws3.cell(row=tight_r, column=1, value="최근 3주 종가 격차")
        ws3.cell(row=tight_r, column=2, value=f"=IF(MIN(F{w_last_row-2}:F{w_last_row})=0,0,(MAX(F{w_last_row-2}:F{w_last_row})-MIN(F{w_last_row-2}:F{w_last_row}))/MIN(F{w_last_row-2}:F{w_last_row}))").number_format = "0.0%"
        ws3.merge_cells(f"C{tight_r}:J{tight_r}")
        ws3.cell(row=tight_r, column=3, value=f'=IF(B{tight_r}<=0.025,"3WT 충족(<=2.5%) — 수축 고점 돌파 감시","비충족 — 추가 수축 또는 눌림(20일/50일선) 대기")')
        set_cached(cache_map, ws3.title, f"B{tight_r}", gap3)
        set_cached(cache_map, ws3.title, f"C{tight_r}", tight_str)
        style_range(ws3, 1, tight_r, 10, tight_r, font=FONT_BOLD, fill=FILL_SEC, border=BORDER_ALL, alignment=ALIGN_C)

    w_lc = LineChart()
    w_lc.title = f"{name} 최근 6주 주봉 종가 vs 4주선"
    w_lc.add_data(Reference(ws3, min_col=6, min_row=3, max_row=w_last_row), titles_from_data=True)
    w_lc.add_data(Reference(ws3, min_col=9, min_row=3, max_row=w_last_row), titles_from_data=True)
    w_lc.set_categories(Reference(ws3, min_col=1, min_row=4, max_row=w_last_row))
    w_lc.width, w_lc.height = 21, 8
    ws3.add_chart(w_lc, "A13")

    w_vc = BarChart()
    w_vc.title = f"{name} 최근 6주 주봉 거래량"
    w_vc.legend = None
    w_vc.add_data(Reference(ws3, min_col=7, min_row=3, max_row=w_last_row), titles_from_data=True)
    w_vc.set_categories(Reference(ws3, min_col=1, min_row=4, max_row=w_last_row))
    w_vc.width, w_vc.height = 21, 8
    ws3.add_chart(w_vc, "A29")
    for i, w in enumerate([16, 15, 11, 11, 11, 11, 14, 11, 12, 12], start=1):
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
