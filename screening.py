import json
import os
import re
import sys
import time
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone

import openpyxl
import pandas as pd
import requests
from bs4 import BeautifulSoup
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload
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


# ==============================================================================
# 1. 네이버 증권 데이터 수집 (정규장 개장 확인 · 지수 · 상승률 상위 · 260일 일봉)
# ==============================================================================
def fetch_daily_ohlcv(symbol: str, count: int = 260) -> pd.DataFrame:
    """네이버 fchart XML에서 수정주가 일봉(시가/고가/저가/종가/거래량) 조회"""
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
    """당일 KRX 개장 여부 확인 및 코스피·코스닥 지수 일봉 반환"""
    today_kst = datetime.now(KST).strftime("%Y-%m-%d")
    kospi_df = fetch_daily_ohlcv("KOSPI", count=260)
    kosdaq_df = fetch_daily_ohlcv("KOSDAQ", count=260)
    if kospi_df.empty or kosdaq_df.empty:
        raise RuntimeError("코스피/코스닥 지수 데이터를 조회할 수 없습니다.")

    latest_date = str(kospi_df.iloc[-1]["date"])
    event_name = os.environ.get("GITHUB_EVENT_NAME", "")

    if latest_date != today_kst:
        # 평일 예약(schedule) 실행 시 휴장일이면 즉시 종료
        if event_name == "schedule":
            print(f"오늘은 대한민국 주식시장 휴장일입니다. (오늘: {today_kst}, 최근 개장일: {latest_date})")
            sys.exit(0)
        # 수동 버튼(workflow_dispatch) 테스트 실행 시에는 최근 개장일 기준으로 동작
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
    """네이버 모바일 API로 시장조치(관리/환기/투자경고/위험/정지) 및 거래대금·업종 교차 검증"""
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
    """코스피/코스닥 상승률 상위 후보 목록 수집 (모바일 API 우선, PC HTML 폴백)"""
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
    tmp["yw"] = tmp["dt"].dt.strftime("%Y-%W")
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
    df["sma20"] = df["close"].rolling(20).mean()
    df["sma50"] = df["close"].rolling(50).mean()
    df["sma150"] = df["close"].rolling(150).mean()

    sma20 = float(df["sma20"].iloc[-1]) if pd.notna(df["sma20"].iloc[-1]) else 0.0
    sma50 = float(df["sma50"].iloc[-1]) if pd.notna(df["sma50"].iloc[-1]) else 0.0
    sma150 = float(df["sma150"].iloc[-1]) if pd.notna(df["sma150"].iloc[-1]) else 0.0
    sma150_prev = float(df["sma150"].iloc[-6]) if len(df) >= 156 and pd.notna(df["sma150"].iloc[-6]) else sma150

    is_ipo_2w = "Y" if len(df) <= 10 else "N"
    is_aligned = "Y" if (len(df) >= 150 and close_p > sma50 > sma150 and sma150 >= sma150_prev * 0.995) else "N"

    # 4대 핵심 선별지표 실측
    df["day_range_pct"] = (df["high"] / df["low"].replace(0, pd.NA)) - 1.0
    adr20 = float(df["day_range_pct"].tail(20).mean()) if len(df) >= 20 else float(df["day_range_pct"].mean())

    df["prev_close"] = df["close"].shift(1)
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

    tr1 = df["high"] - df["low"]
    tr2 = (df["high"] - df["prev_close"]).abs()
    tr3 = (df["low"] - df["prev_close"]).abs()
    df["tr"] = pd.concat([tr1, tr2, tr3], axis=1).max(axis=1)
    df["atr14"] = df["tr"].rolling(14).mean()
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
            if (max(c3) - min(c3)) / min(c3) <= 0.025:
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
        "entry_p": entry_p, "stop_p": stop_p, "rec_qty": rec_qty, "target_7atr": target_7atr,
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
# 3. Google Drive 연동 (이전 매매일지 이월 · 날짜 폴더 생성 · 업로드)
# ==============================================================================
def get_drive_service():
    creds_json = os.environ.get("GOOGLE_CREDENTIALS_JSON", "").strip()
    if not creds_json:
        raise ValueError("환경변수 GOOGLE_CREDENTIALS_JSON 이 설정되지 않았습니다.")
    info = json.loads(creds_json)
    creds = service_account.Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/drive"]
    )
    return build("drive", "v3", credentials=creds)


def get_or_create_date_folder(service, parent_id: str, date_str: str) -> str:
    q = (
        f"'{parent_id}' in parents and name = '{date_str}' "
        f"and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    )
    res = service.files().list(q=q, fields="files(id, name)").execute()
    files = res.get("files", [])
    if files:
        return files[0]["id"]
    meta = {
        "name": date_str,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_id],
    }
    folder = service.files().create(body=meta, fields="id").execute()
    return folder["id"]


def upload_or_update_xlsx(service, folder_id: str, local_path: str) -> str:
    fname = os.path.basename(local_path)
    q = f"'{folder_id}' in parents and name = '{fname}' and trashed = false"
    res = service.files().list(q=q, fields="files(id, webViewLink)").execute()
    existing = res.get("files", [])
    media = MediaFileUpload(
        local_path,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )
    if existing:
        f = service.files().update(fileId=existing[0]["id"], media_body=media, fields="id, webViewLink").execute()
    else:
        meta = {"name": fname, "parents": [folder_id]}
        f = service.files().create(body=meta, media_body=media, fields="id, webViewLink").execute()
    return f.get("webViewLink", "")


def load_latest_journal_from_drive(service, root_folder_id: str, target_date: str) -> list[dict]:
    ym = target_date.replace("-", "")[:6]
    sheet_name = f"매매일지_{ym}"
    try:
        q_folders = (
            f"'{root_folder_id}' in parents and mimeType = 'application/vnd.google-apps.folder' "
            f"and name < '{target_date}' and trashed = false"
        )
        folders = service.files().list(
            q=q_folders, orderBy="name desc", pageSize=5, fields="files(id, name)"
        ).execute().get("files", [])

        for fld in folders:
            q_files = (
                f"'{fld['id']}' in parents and name contains '완전판_스크리닝' "
                f"and name contains '.xlsx' and trashed = false"
            )
            files = service.files().list(
                q=q_files, orderBy="modifiedTime desc", pageSize=3, fields="files(id, name)"
            ).execute().get("files", [])
            if not files:
                continue

            req = service.files().get_media(fileId=files[0]["id"])
            tmp_path = "_prev_journal.xlsx"
            with open(tmp_path, "wb") as fh:
                downloader = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = downloader.next_chunk()

            wb_prev = openpyxl.load_workbook(tmp_path, data_only=True)
            if sheet_name not in wb_prev.sheetnames:
                continue

            ws = wb_prev[sheet_name]
            entries = []
            for r in range(5, 105):
                no = ws.cell(row=r, column=1).value
                name = ws.cell(row=r, column=4).value
                if not no or not name:
                    continue
                entries.append({
                    "no": int(no),
                    "entry_date": str(ws.cell(row=r, column=2).value or ""),
                    "exit_date": str(ws.cell(row=r, column=3).value or ""),
                    "name": str(name).strip(),
                    "pattern": str(ws.cell(row=r, column=5).value or "A-IW"),
                    "acct": parse_number(ws.cell(row=r, column=6).value) or ACCOUNT_EQUITY,
                    "risk_pct": parse_number(ws.cell(row=r, column=7).value) or DEFAULT_RISK_PCT,
                    "entry_p": parse_number(ws.cell(row=r, column=8).value),
                    "init_sl": parse_number(ws.cell(row=r, column=9).value),
                    "qty": int(parse_number(ws.cell(row=r, column=12).value)),
                    "cur_p": parse_number(ws.cell(row=r, column=14).value),
                    "trail_sl": parse_number(ws.cell(row=r, column=15).value),
                    "status": str(ws.cell(row=r, column=16).value or "미보유").strip(),
                    "target1": parse_number(ws.cell(row=r, column=21).value),
                })
            print(f"[매매일지 로드] {fld['name']} / {files[0]['name']} ({len(entries)}건)")
            return entries
    except Exception as e:
        print(f"[매매일지 로드 참고] 직전 일지 없음 또는 스킵: {e}")
    return []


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
                    applied_sl = e["trail_sl"] if e["trail_sl"] > 0 else (e["init_sl"] if e["init_sl"] > 0 else krx_round(e["entry_p"] * 0.925))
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
            "cur_p": entry_p, "trail_sl": init_sl, "status": "미보유",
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

    s1_rows = [
        ("첫 스트레스 테스트 (갭하락일)", "통과(음전->양전)", "초기 반등 후 첫 갭하락일 매수 유입 여부 (실패 시 부정적 기대치 파괴 → 현금 확보)", True),
        ("실적/호재 반응 (Catalyst)", "혼조(선별적)", "좋은 뉴스/실적에 매도가 쏟아지면 '호재에매도(경고)' 선택 → RS 추적 전용", True),
        ("3:1 브레드스 스러스트 (+4%/-4%)", "미발생", "약세장 돌파 전환 트리거: 하루 +4%↑ vs -4%↓ 비율 3:1 이상 출현 여부", True),
        ("랠리 품질 9대 점수 (자동)", '=COUNTIF(C14:C22,"충족(Met)")&"충족 / "&COUNTIF(C14:C22,"형성중(Forming)")&"형성중"', "하단 9대 체크리스트 실시간 집계 (6개 이상 충족 시 본격 추세 확증)", False),
        ("★ 시장 환경 실행 모드 (자동)", '=IF(OR(B6="실패(기대치파괴)",B7="호재에매도(경고)"),"RS추적전용(Step 1: 매수중단)",IF(COUNTIF(C14:C22,"충족(Met)")>=6,"공격모드(Step 3~5: 1.0R 정상)","테스트모드(Step 2: 0.5R 파일럿)"))', "예측 배제: 시장이 보상을 증명할 때만 노출도 확대 (Step 2 권장 15~35%)", False),
    ]
    for idx, (item, val, memo, is_inp) in enumerate(s1_rows, start=6):
        ws0[f"A{idx}"], ws0[f"B{idx}"] = item, val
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
        s =
