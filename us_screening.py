import io
import json
import math
import os
import re
import subprocess
import sys
import zipfile
from datetime import datetime
from xml.etree import ElementTree as ET
from zoneinfo import ZoneInfo

import numpy as np
import openpyxl
import pandas as pd
import requests
import yfinance as yf
from bs4 import BeautifulSoup
from google.auth.transport.requests import Request
from google.oauth2 import credentials as oauth_creds
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ET_TZ = ZoneInfo("America/New_York")
MIN_CHANGE_PCT = 3.0
MIN_PRICE_USD = 10.0
MIN_DOLLAR_VOL_M = 20.0  # $20M
MAX_WEIGHT_PCT = 0.25

OUTPUT_DIR = "output_us"
os.makedirs(OUTPUT_DIR, exist_ok=True)

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    )
}

# 스타일 정의
FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_PASS = PatternFill("solid", fgColor="E2EFDA")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")
FILL_FAIL = PatternFill("solid", fgColor="FCE4D6")
FONT_HEADER = Font(name="Malgun Gothic", size=10, bold=True, color="FFFFFF")
FONT_BOLD = Font(name="Malgun Gothic", size=10, bold=True)
FONT_REG = Font(name="Malgun Gothic", size=10)
THIN_SIDE = Side(style="thin", color="D9D9D9")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


# ---------------------------------------------------------
# 1. 시간대 체크 & S&P 500 +3% 상승 종목 수집 (Finviz + 폴백)
# ---------------------------------------------------------
def should_run_now() -> bool:
    if os.getenv("FORCE_RUN", "false").lower() == "true":
        return True
    now_et = datetime.now(ET_TZ)
    # 16:15 ~ 17:15 ET 구간에서만 실행 (서머타임/겨울철 이중 cron 중복 방지)
    return now_et.weekday() < 5 and (now_et.hour == 16 and now_et.minute >= 15 or now_et.hour == 17 and now_et.minute <= 15)


def fetch_sp500_meta_from_wiki() -> dict:
    """Wikipedia에서 S&P 500 구성종목(티커 -> 종목명, 섹터) 조회"""
    url = "https://en.wikipedia.org/wiki/List_of_S%26P_500_companies"
    resp = requests.get(url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    tables = pd.read_html(io.StringIO(resp.text))
    df = tables[0]
    meta = {}
    for _, row in df.iterrows():
        t = str(row["Symbol"]).strip()
        meta[t] = {
            "name": str(row["Security"]).strip(),
            "sector": str(row["GICS Sector"]).strip(),
            "yf_ticker": t.replace(".", "-"),
        }
    return meta


def fetch_finviz_sp500_up3() -> list[dict]:
    """Finviz S&P 500 Map 기준 +3% 이상 상승 종목 수집 (페이지네이션 포함)"""
    results = []
    seen = set()
    start = 1
    while True:
        url = f"https://finviz.com/screener.ashx?v=111&f=idx_sp500,ta_change_u3&o=-change&r={start}"
        resp = requests.get(url, headers=HEADERS, timeout=20)
        if resp.status_code != 200:
            raise RuntimeError(f"Finviz HTTP {resp.status_code}")
        soup = BeautifulSoup(resp.text, "lxml")
        table = soup.find("table", class_=re.compile(r"screener_table"))
        if not table:
            break
        rows = table.find_all("tr")[1:]
        added = 0
        for tr in rows:
            tds = [td.get_text(strip=True) for td in tr.find_all("td")]
            if len(tds) < 10:
                continue
            ticker = tds[1]
            if not ticker or ticker in seen:
                continue
            seen.add(ticker)
            pct_str = tds[9].replace("%", "").replace("+", "").strip()
            try:
                pct = float(pct_str)
            except ValueError:
                continue
            if pct >= MIN_CHANGE_PCT:
                results.append(
                    {
                        "ticker": ticker,
                        "name": tds[2],
                        "sector": tds[3],
                        "finviz_pct": pct,
                    }
                )
                added += 1
        if added < 20:
            break
        start += 20
    return results


def fetch_up3_tickers_with_fallback(sp500_meta: dict) -> tuple[list[dict], str]:
    try:
        rows = fetch_finviz_sp500_up3()
        if rows:
            for r in rows:
                r["yf_ticker"] = r["ticker"].replace(".", "-")
            return rows, "Finviz S&P500 Screener (Map +3% 기준)"
    except Exception as e:
        print(f"[WARN] Finviz 수집 실패, yfinance 전종목 폴백 실행: {e}")

    # 폴백: S&P 500 전 종목 최근 5거래일 일괄 다운로드 후 당일 +3% 이상 필터
    yf_tickers = [v["yf_ticker"] for v in sp500_meta.values()]
    rev_map = {v["yf_ticker"]: k for k, v in sp500_meta.items()}
    data = yf.download(yf_tickers, period="5d", group_by="ticker", auto_adjust=False, threads=True, progress=False)
    rows = []
    for yt in yf_tickers:
        try:
            sub = data[yt].dropna(subset=["Close"])
            if len(sub) < 2:
                continue
            prev_c = float(sub["Close"].iloc[-2])
            curr_c = float(sub["Close"].iloc[-1])
            pct = (curr_c - prev_c) / prev_c * 100.0
            if pct >= MIN_CHANGE_PCT:
                orig = rev_map[yt]
                rows.append(
                    {
                        "ticker": orig,
                        "name": sp500_meta[orig]["name"],
                        "sector": sp500_meta[orig]["sector"],
                        "yf_ticker": yt,
                        "finviz_pct": round(pct, 2),
                    }
                )
        except Exception:
            continue
    rows.sort(key=lambda x: x["finviz_pct"], reverse=True)
    return rows, "S&P500 전종목 yfinance 폴백 (+3% 기준)"


# ---------------------------------------------------------
# 2. 추세추종 v3 기술지표 계산 (20일선 SMA20 / 50일선 SMA50)
# ---------------------------------------------------------
def compute_indicators(df: pd.DataFrame, bench_df: pd.DataFrame) -> dict | None:
    df = df.dropna(subset=["Open", "High", "Low", "Close", "Volume"]).copy()
    if len(df) < 60:
        return None

    df["PrevClose"] = df["Close"].shift(1)
    df["ChgPct"] = df["Close"].pct_change()
    df["SMA20"] = df["Close"].rolling(20).mean()
    df["SMA50"] = df["Close"].rolling(50).mean()
    df["SMA150"] = df["Close"].rolling(150).mean()

    tr1 = df["High"] - df["Low"]
    tr2 = (df["High"] - df["PrevClose"]).abs()
    tr3 = (df["Low"] - df["PrevClose"]).abs()
    df["TR"] = pd.concat([tr1, tr2, tr3], axis=1).max(axis=1)
    df["ATR14"] = df["TR"].rolling(14).mean()
    df["ADR20"] = ((df["High"] - df["Low"]) / df["Low"]).rolling(20).mean()
    df["VolMA50"] = df["Volume"].rolling(50).mean()
    df["DCR"] = np.where(df["High"] > df["Low"], (df["Close"] - df["Low"]) / (df["High"] - df["Low"]), 0.5)

    # 벤치마크(^GSPC) 대비 RS 라인 및 26주(130거래일) RSNH
    aligned = pd.DataFrame({"stock": df["Close"]}).join(
        bench_df[["Close"]].rename(columns={"Close": "bench"}), how="inner"
    )
    aligned["RS"] = aligned["stock"] / aligned["bench"]
    rs_130 = aligned["RS"].tail(130)
    rsnh = "Y" if len(rs_130) >= 20 and rs_130.iloc[-1] >= rs_130.max() * 0.999 else "N"

    last = df.iloc[-1]
    close = float(last["Close"])
    high = float(last["High"])
    low = float(last["Low"])
    vol = float(last["Volume"])
    chg_pct = float(last["ChgPct"]) * 100.0 if pd.notna(last["ChgPct"]) else 0.0
    dollar_vol_m = (close * vol) / 1e6
    high_52w = float(df["High"].tail(252).max())
    low_52w = float(df["Low"].tail(252).min())
    from_52w_high = (close - high_52w) / high_52w
    dcr = float(last["DCR"])

    sma20 = float(last["SMA20"]) if pd.notna(last["SMA20"]) else close
    sma50 = float(last["SMA50"]) if pd.notna(last["SMA50"]) else close
    sma150 = float(last["SMA150"]) if pd.notna(last["SMA150"]) else float(df["Close"].mean())
    atr14 = float(last["ATR14"]) if pd.notna(last["ATR14"]) and last["ATR14"] > 0 else max(high - low, 0.01)
    adr20 = float(last["ADR20"]) if pd.notna(last["ADR20"]) else 0.0
    vol_ma50 = float(last["VolMA50"]) if pd.notna(last["VolMA50"]) and last["VolMA50"] > 0 else vol

    # 50일 U/D 거래량비
    tail50 = df.tail(50)
    up_vol = float(tail50.loc[tail50["Close"] >= tail50["PrevClose"], "Volume"].sum())
    dn_vol = float(tail50.loc[tail50["Close"] < tail50["PrevClose"], "Volume"].sum())
    ud_ratio = round(up_vol / dn_vol, 2) if dn_vol > 0 else 9.99

    atr_ext = (close - sma50) / atr14
    stage2 = close > sma50 and sma50 > sma150 and len(df) >= 150
    is_new_ipo = len(df) < 20

    # 4분류 (A / B / C / 탈락)
    if close < MIN_PRICE_USD or dollar_vol_m < MIN_DOLLAR_VOL_M or dcr < 0.40:
        group = "탈락"
        reason = "1차 컷 미달(가격/거래대금/DCR)"
    elif is_new_ipo:
        group = "B군(신규상장관찰)"
        reason = "거래이력 부족"
    elif from_52w_high >= -0.25 and stage2:
        group = "A군(타점대기)"
        reason = "52주 신고가 근접 정배열"
    elif vol >= vol_ma50 * 1.5 and dollar_vol_m >= 50.0:
        group = "C군(CC추적)"
        reason = "대량 거래 반등(주봉 HL 대기)"
    else:
        group = "탈락"
        reason = "정배열/신고가 기준 미달"

    # 4대 지표 채점
    s_adr = 1 if 0.035 <= adr20 <= 0.080 else 0
    s_ud = 1 if ud_ratio >= 1.20 else 0
    s_rsnh = 1 if rsnh == "Y" else 0
    s_atr = 1 if atr_ext <= 5.0 else 0
    score = s_adr + s_ud + s_rsnh + s_atr

    # 조건부 타점 (당일 고점 돌파 +0.1% 버퍼 / 손절 -7.5%)
    entry_px = round(high * 1.001, 2)
    stop_px = round(entry_px * 0.925, 2)
    stop_pct = (entry_px - stop_px) / entry_px

    if group != "A군(타점대기)":
        final_grade = "관찰(매수보류)" if "군" in group else "탈락제외"
    elif atr_ext > 7.0 or stop_pct > 0.08:
        final_grade = "추격금지(리스크/과열)"
    elif score >= 3:
        final_grade = "최우선진입(S)"
    elif score == 2:
        final_grade = "진입가능(A)"
    else:
        final_grade = "보류(지표미달)"

    return {
        "trade_date": df.index[-1].strftime("%Y-%m-%d"),
        "close": round(close, 2),
        "open": round(float(last["Open"]), 2),
        "high": round(high, 2),
        "low": round(low, 2),
        "chg_pct": round(chg_pct / 100.0, 4),
        "volume": int(vol),
        "dollar_vol_m": round(dollar_vol_m, 1),
        "high_52w": round(high_52w, 2),
        "low_52w": round(low_52w, 2),
        "from_52w_high": round(from_52w_high, 4),
        "dcr": round(dcr, 4),
        "sma20": round(sma20, 2),
        "sma50": round(sma50, 2),
        "sma150": round(sma150, 2),
        "atr14": round(atr14, 2),
        "adr20": round(adr20, 4),
        "ud_ratio": ud_ratio,
        "up_vol": int(up_vol),
        "dn_vol": int(dn_vol),
        "rsnh": rsnh,
        "atr_ext": round(atr_ext, 2),
        "stage2": "Y" if stage2 else "N",
        "is_new_ipo": "Y" if is_new_ipo else "N",
        "group": group,
        "score": score,
        "s_adr": s_adr,
        "s_ud": s_ud,
        "s_rsnh": s_rsnh,
        "s_atr": s_atr,
        "entry_px": entry_px,
        "stop_px": stop_px,
        "stop_pct": round(stop_pct, 4),
        "final_grade": final_grade,
        "reason": reason,
        "vol_ratio": round(vol / vol_ma50, 2),
        "df": df.tail(130).copy(),  # 약 6개월 일봉 원장
    }


# ---------------------------------------------------------
# 3. 엑셀 재계산(XML <v> 캐시 100% 주입) 및 6단계 자동 검증 게이트
# ---------------------------------------------------------
def recalculate_with_libreoffice(xlsx_path: str) -> str:
    out_dir = os.path.dirname(os.path.abspath(xlsx_path))
    tmp_dir = os.path.join(out_dir, "_recalc")
    os.makedirs(tmp_dir, exist_ok=True)
    cmd = [
        "libreoffice",
        "--headless",
        "--convert-to",
        "xlsx",
        "--outdir",
        tmp_dir,
        xlsx_path,
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    recalc_path = os.path.join(tmp_dir, os.path.basename(xlsx_path))
    os.replace(recalc_path, xlsx_path)
    return xlsx_path


def audit_individual_workbook(xlsx_path: str) -> None:
    """개별 종목 고정 4시트 6단계 자동 검토 게이트"""
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)

    # Gate 1: 시트명 & 4번 탭 A~P 16열 고정
    expected_sheets = [
        "1_종합_스크리닝_대시보드",
        "2_타점시나리오_사이징",
        "3_주봉_3주타이트",
        "4_일별시세_원장",
    ]
    assert wb_f.sheetnames == expected_sheets, f"[Gate 1 FAIL] 시트명 불일치: {wb_f.sheetnames}"
    ws4 = wb_f["4_일별시세_원장"]
    assert ws4.max_column == 16, f"[Gate 1 FAIL] 4번 시트 열 수 오류: {ws4.max_column} (기대: 16)"

    # Gate 2: 데이터 영역 공란 0개 확인
    for sname in expected_sheets:
        ws = wb_f[sname]
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                assert cell.value is not None and str(cell.value) != "", f"[Gate 2 FAIL] 공란 발견: {sname}!{cell.coordinate}"

    # Gate 3: XML <v> 캐시값 100% 주입 확인
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                for c in root.findall(".//m:c", ns):
                    f_el = c.find("m:f", ns)
                    if f_el is not None:
                        v_el = c.find("m:v", ns)
                        assert v_el is not None and v_el.text not in (None, ""), f"[Gate 3 FAIL] 캐시 누락: {name} {c.attrib.get('r')}"

    # Gate 4: data_only=True 오류값 0개 & 3번 주봉 탭 숫자 확인
    err_tokens = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!"}
    for sname in expected_sheets:
        ws_v = wb_v[sname]
        for row in ws_v.iter_rows(min_row=1, max_row=ws_v.max_row, min_col=1, max_col=ws_v.max_column):
            for cell in row:
                assert cell.value is not None, f"[Gate 4 FAIL] data_only None: {sname}!{cell.coordinate}"
                assert str(cell.value) not in err_tokens, f"[Gate 4 FAIL] 수식 오류: {sname}!{cell.coordinate}={cell.value}"
    ws3_v = wb_v["3_주봉_3주타이트"]
    for r in range(3, ws3_v.max_row + 1):
        for c in range(2, 11):
            val = ws3_v.cell(r, c).value
            assert isinstance(val, (int, float)), f"[Gate 4 FAIL] 주봉 숫자 누락: R{r}C{c}={val}"

    # Gate 5: 금지어·구 이평선·수급 텍스트 0건
    banned_global = ["닉슈미트", "닉 슈미트", "Nick Schmidt", "4주선", "10주선"]
    banned_ws4 = ["개인", "기관", "외국인", "기타법인"]
    for sname in expected_sheets:
        ws = wb_f[sname]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                s = str(val)
                for b in banned_global:
                    assert b not in s, f"[Gate 5 FAIL] 금지어 발견({b}): {sname}"
                if sname == "4_일별시세_원장":
                    for b4 in banned_ws4:
                        assert b4 not in s, f"[Gate 5 FAIL] 수급 잔존 텍스트({b4}): {sname}"

    # Gate 6: 차트 4종 탑재 및 참조 확인
    total_charts = sum(len(wb_f[s]._charts) for s in expected_sheets)
    assert total_charts == 4, f"[Gate 6 FAIL] 차트 수 오류: {total_charts} (기대: 4)"
    print(f"[PASS] 6단계 자동 검토 게이트 통과: {os.path.basename(xlsx_path)}")


# ---------------------------------------------------------
# 4. 종합 스크리닝 엑셀 생성
# ---------------------------------------------------------
def style_table(ws, max_row, max_col, header_row=2):
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.border = BORDER_ALL
            if r == 1:
                cell.font = Font(name="Malgun Gothic", size=12, bold=True, color="FFFFFF")
                cell.fill = FILL_HEADER
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif r == header_row:
                cell.font = FONT_HEADER
                cell.fill = FILL_HEADER
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.font = FONT_REG
                cell.alignment = Alignment(vertical="center")
    for c in range(1, max_col + 1):
        col_letter = get_column_letter(c)
        max_len = max((len(str(ws.cell(r, c).value or "")) for r in range(header_row, max_row + 1)), default=10)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 11), 32)


def build_summary_excel(trade_date: str, source_label: str, bench_info: dict, items: list[dict], account_usd: float, risk_pct: float) -> str:
    wb = openpyxl.Workbook()

    # Sheet 0: 시장진단 및 포스처
    ws0 = wb.active
    ws0.title = "0_시장진단_포스처"
    ws0.append([f"추세추종 v3 — {trade_date} 미국장(S&P 500) 시장 환경 진단 및 섹터 건강도", "-", "-", "-", "-"])
    ws0.merge_cells("A1:E1")
    ws0.append(["구분", "지표/섹터명", "수치/상태", "판정 기준", "메모"])
    ws0.append(["S&P 500 지수", "^GSPC 종가", bench_info["close"], f"전일 대비 {bench_info['chg_pct']*100:+.2f}%", source_label])
    ws0.append(["이동평균 정배열", "SMA20 / SMA50 / SMA150", f"{bench_info['sma20']} / {bench_info['sma50']} / {bench_info['sma150']}", "종가 > SMA50 > SMA150", bench_info["trend_status"]])
    ws0.append(["+3% 상승 종목 수", "S&P 500 +3%↑", len(items), f"A군 {sum(1 for x in items if x['group']=='A군(타점대기)')}종목", f"계좌 ${account_usd:,.0f} / 리스크 {risk_pct*100:.2f}%"])

    # 섹터별 집계
    sector_map = {}
    for x in items:
        sec = x["sector"]
        sector_map.setdefault(sec, []).append(x)
    for sec, lst in sorted(sector_map.items(), key=lambda kv: len(kv[1]), reverse=True):
        a_cnt = sum(1 for i in lst if i["group"] == "A군(타점대기)")
        above50 = sum(1 for i in lst if i["close"] > i["sma50"]) / len(lst)
        status = "건강(Green)" if a_cnt >= 2 or above50 >= 0.7 else ("보통(Yellow)" if above50 >= 0.5 else "주의(Red)")
        ws0.append(["섹터 군집", f"{sec} ({len(lst)}종목)", f"50일선 상회 {above50*100:.0f}%", f"A군 {a_cnt}종목", status])
    style_table(ws0, ws0.max_row, 5, header_row=2)

    # Sheet 1: 일일 스크리닝
    ws1 = wb.create_sheet(f"1_일일스크리닝_{trade_date.replace('-', '')[4:]}")
    headers = [
        "기준일", "티커", "종목명", "섹터", "종가($)", "등락률", "고가($)", "저가($)", "52주 고가($)",
        "거래대금($M)", "52주 고점대비", "당일 DCR", "정배열(50>150)", "자동 분류",
        "ADR%(20일)", "U/D Vol(50일)", "RSNH(26주)", "50일선 ATR이격", "지표점수",
        "예상 진입가($)", "예상 손절가($)", "예상 손절폭", "권장 수량(주)", "최종 진입 판정", "메모"
    ]
    ws1.append([f"추세추종 v3 — {trade_date} S&P 500 +3% 이상 상승 종목 스크리닝 ({source_label})"] + ["-"] * (len(headers) - 1))
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws1.append(headers)

    for idx, x in enumerate(items, start=3):
        qty_risk = math.floor((account_usd * risk_pct) / max(x["entry_px"] - x["stop_px"], 0.01))
        qty_cap = math.floor((account_usd * MAX_WEIGHT_PCT) / max(x["entry_px"], 0.01))
        rec_qty = min(qty_risk, qty_cap) if x["final_grade"] in ("최우선진입(S)", "진입가능(A)") else 0
        row = [
            x["trade_date"], x["ticker"], x["name"], x["sector"], x["close"], x["chg_pct"],
            x["high"], x["low"], x["high_52w"], x["dollar_vol_m"],
            f"=(E{idx}-I{idx})/I{idx}",
            f"=IF(G{idx}>H{idx},(E{idx}-H{idx})/(G{idx}-H{idx}),0.5)",
            x["stage2"], x["group"], x["adr20"], x["ud_ratio"], x["rsnh"], x["atr_ext"],
            f"=IF(AND(O{idx}>=0.035,O{idx}<=0.08),1,0)+IF(P{idx}>=1.2,1,0)+IF(Q{idx}=\"Y\",1,0)+IF(R{idx}<=5,1,0)",
            x["entry_px"], x["stop_px"], f"=(T{idx}-U{idx})/T{idx}", rec_qty, x["final_grade"],
            f"{x['reason']} | 거래량 50일평균 대비 {x['vol_ratio']}배"
        ]
        ws1.append(row)
        ws1.cell(idx, 6).number_format = "+0.00%;-0.00%;0.00%"
        ws1.cell(idx, 11).number_format = "0.0%"
        ws1.cell(idx, 12).number_format = "0.0%"
        ws1.cell(idx, 15).number_format = "0.0%"
        ws1.cell(idx, 22).number_format = "0.0%"

    style_table(ws1, ws1.max_row, len(headers), header_row=2)
    path = os.path.join(OUTPUT_DIR, f"{trade_date}_SP500_추세추종_v3_스크리닝.xlsx")
    wb.save(path)
    return recalculate_with_libreoffice(path)


# ---------------------------------------------------------
# 5. A군 S/A등급 개별 종목 고정 4시트 엑셀 생성
# ---------------------------------------------------------
def build_individual_excel(item: dict, account_usd: float, risk_pct: float) -> str:
    wb = openpyxl.Workbook()
    df = item["df"].copy()
    t = item["ticker"]
    td = item["trade_date"]

    # 시트 4: 4_일별시세_원장 (A~P 16열 고정, 수급 열 제외)
    ws4 = wb.create_sheet("4_일별시세_원장")
    cols_16 = [
        "일자", "시가($)", "고가($)", "저가($)", "종가($)", "등락률", "거래량",
        "거래대금($M)", "20일선(SMA20)", "50일선(SMA50)", "150일선(SMA150)",
        "ATR14($)", "ADR20", "DCR", "50일선 ATR이격", "50일 평균거래량비"
    ]
    ws4.append([f"{t} ({item['name']}) 일별 시세 및 기술지표 원장 (A~P 16열 고정)"] + ["-"] * 15)
    ws4.merge_cells("A1:P1")
    ws4.append(cols_16)

    for dt_idx, row in df.iterrows():
        c = float(row["Close"])
        v = float(row["Volume"])
        s20 = float(row["SMA20"]) if pd.notna(row["SMA20"]) else c
        s50 = float(row["SMA50"]) if pd.notna(row["SMA50"]) else c
        s150 = float(row["SMA150"]) if pd.notna(row["SMA150"]) else c
        atr = float(row["ATR14"]) if pd.notna(row["ATR14"]) and row["ATR14"] > 0 else max(float(row["High"] - row["Low"]), 0.01)
        adr = float(row["ADR20"]) if pd.notna(row["ADR20"]) else 0.0
        vma = float(row["VolMA50"]) if pd.notna(row["VolMA50"]) and row["VolMA50"] > 0 else max(v, 1.0)
        chg = float(row["ChgPct"]) if pd.notna(row["ChgPct"]) else 0.0
        ws4.append([
            dt_idx.strftime("%Y-%m-%d"), round(float(row["Open"]), 2), round(float(row["High"]), 2),
            round(float(row["Low"]), 2), round(c, 2), round(chg, 4), int(v),
            round(c * v / 1e6, 2), round(s20, 2), round(s50, 2), round(s150, 2),
            round(atr, 2), round(adr, 4), round(float(row["DCR"]), 4),
            round((c - s50) / atr, 2), round(v / vma, 2)
        ])
    style_table(ws4, ws4.max_row, 16, header_row=2)

    # 시트 3: 3_주봉_3주타이트 (전 행 숫자 기입, 공란 0개)
    ws3 = wb.create_sheet("3_주봉_3주타이트")
    wk = df.resample("W-FRI").agg({
        "Open": "first", "High": "max", "Low": "min", "Close": "last",
        "Volume": "sum", "SMA20": "last", "SMA50": "last"
    }).dropna().tail(16)
    ws3.append([f"{t} 주봉 구조 · 20일선(SMA20)/50일선(SMA50) 추세 · 3주 타이트 분석 ({td})"] + ["-"] * 10)
    ws3.merge_cells("A1:K1")
    ws3.append([
        "주봉마감일", "주봉시가($)", "주봉고가($)", "주봉저가($)", "주봉종가($)",
        "주간등락률", "주봉거래량", "WCR", "20일선(SMA20)", "50일선(SMA50)", "패턴판정"
    ])
    prev_wc = None
    prev_wh, prev_wl = None, None
    closes_hist = []
    for w_dt, w_row in wk.iterrows():
        wo, wh, wl, wc = float(w_row["Open"]), float(w_row["High"]), float(w_row["Low"]), float(w_row["Close"])
        wchg = (wc - prev_wc) / prev_wc if prev_wc else 0.0
        wcr = (wc - wl) / (wh - wl) if wh > wl else 0.5
        closes_hist.append(wc)
        pat = "일반추세"
        if prev_wh is not None and wh <= prev_wh and wl >= prev_wl:
            pat = "인사이드위크(IW)"
        elif len(closes_hist) >= 3:
            c3 = closes_hist[-3:]
            if (max(c3) - min(c3)) / min(c3) <= 0.015:
                pat = "3주타이트(3WT)"
        ws3.append([
            w_dt.strftime("%Y-%m-%d"), round(wo, 2), round(wh, 2), round(wl, 2), round(wc, 2),
            round(wchg, 4), int(w_row["Volume"]), round(wcr, 4),
            round(float(w_row["SMA20"]), 2), round(float(w_row["SMA50"]), 2), pat
        ])
        prev_wc, prev_wh, prev_wl = wc, wh, wl
    style_table(ws3, ws3.max_row, 11, header_row=2)

    # 시트 1: 1_종합_스크리닝_대시보드
    ws1 = wb.active
    ws1.title = "1_종합_스크리닝_대시보드"
    ws1.append([f"{t} ({item['name']}) — 추세추종 v3 종합 스크리닝 대시보드 ({td})"] + ["-"] * 5)
    ws1.merge_cells("A1:F1")
    ws1.append(["구분", "항목", "실측 수치", "통과 기준", "점수/상태", "세부 해석"])
    ws1.append(["기본정보", "종가 / 등락률", item["close"], f"{item['chg_pct']*100:+.2f}%", item["group"], f"섹터: {item['sector']} | 거래대금 ${item['dollar_vol_m']}M"])
    ws1.append(["추세구조", "20일선(SMA20) / 50일선(SMA50)", item["sma20"], f"SMA50 ${item['sma50']} / SMA150 ${item['sma150']}", item["stage2"], f"52주 고점대비 {item['from_52w_high']*100:.1f}% | DCR {item['dcr']*100:.1f}%"])
    ws1.append(["4대 지표 ①", "ADR% (20일)", item["adr20"], "3.5% ~ 8.0%", "=IF(AND(C5>=0.035,C5<=0.08),1,0)", "탄력성 및 8% 손절 적합성"])
    ws1.append(["4대 지표 ②", "50일 U/D 거래량비", item["ud_ratio"], "1.20 이상", "=IF(C6>=1.2,1,0)", f"상승 {item['up_vol']:,} / 하락 {item['dn_vol']:,}"])
    ws1.append(["4대 지표 ③", "RSNH (26주 RS 신고가)", item["rsnh"], "Y (신고가)", "=IF(C7=\"Y\",1,0)", "S&P 500(^GSPC) 대비 26주 상대강도"])
    ws1.append(["4대 지표 ④", "50일선(SMA50) ATR 이격도", item["atr_ext"], "5.0배 이하(7배 차단)", "=IF(C8<=5,1,0)", f"ATR14 ${item['atr14']} | 1차목표(7ATR) ${round(item['sma50']+7*item['atr14'], 2)}"])
    ws1.append(["종합 판정", "4대 지표 합계 / 등급", "=SUM(E5:E8)", "3점↑ S / 2점 A", item["final_grade"], "시트 2 조건부 타점 및 8% 손절 준수"])
    style_table(ws1, ws1.max_row, 6, header_row=2)

    # 시트 2: 2_타점시나리오_사이징
    ws2 = wb.create_sheet("2_타점시나리오_사이징")
    ws2.append([f"{t} 조건부 진입 타점 · 1%/0.5R 리스크 사이징 · 25% 비중 상한 ({td})"] + ["-"] * 9)
    ws2.merge_cells("A1:J1")
    ws2.append(["파라미터", "설정값", "단위", "설명", "시나리오 참고", "값", "단위2", "트레일링 기준", "기준가($)", "비고"])
    ws2.append(["총 계좌 평가액", account_usd, "USD", "투자금 입력", "허용 손실금(1R)", "=B3*B4", "USD", "20일선(SMA20)", item["sma20"], "초강세 주도주 스탑"])
    ws2.append(["적용 리스크 비율", risk_pct, "비율", "Step2 0.5% / Step3~5 1.0%", "최대 비중 상한", MAX_WEIGHT_PCT, "비율", "50일선(SMA50)", item["sma50"], "일반 중기 주도주 스탑"])
    ws2.append(["시나리오 구분", "진입가($)", "초기손절가($)", "손절폭", "8% 판정", "권장수량(주)", "투입금($)", "계좌비중", "+1R 본절가($)", "+2R 목표가($)"])

    scenarios = [
        ("① 당일 종가 추격 + 저가 손절", item["close"], item["low"]),
        ("② 당일 고점 돌파 (IW/돌파)", item["entry_px"], item["stop_px"]),
        ("③ 단기 -4% 눌림 재시험 (S/R Flip)", round(item["close"] * 0.96, 2), round(item["close"] * 0.96 * 0.925, 2)),
    ]
    for s_idx, (label, ep, sp) in enumerate(scenarios, start=6):
        ws2.append([
            label, ep, sp,
            f"=(B{s_idx}-C{s_idx})/B{s_idx}",
            f"=IF(D{s_idx}>0.08,\"추격금지(8%초과)\",\"진입가능\")",
            f"=IF(D{s_idx}>0.08,0,MIN(INT($F$3/MAX(B{s_idx}-C{s_idx},0.01)),INT(($B$3*$F$4)/B{s_idx})))",
            f"=B{s_idx}*F{s_idx}",
            f"=G{s_idx}/$B$3",
            f"=B{s_idx}+(B{s_idx}-C{s_idx})",
            f"=B{s_idx}+2*(B{s_idx}-C{s_idx})",
        ])
    style_table(ws2, ws2.max_row, 10, header_row=5)

    # 시트 순서 고정: [1, 2, 3, 4]
    wb._sheets = [ws1, ws2, ws3, ws4]

    # 차트 4종 탑재 (Gate 6)
    ch1 = BarChart()
    ch1.title = f"{t} 4대 핵심 선별지표 점수"
    ch1.add_data(Reference(ws1, min_col=5, min_row=4, max_row=8), titles_from_data=True)
    ch1.set_categories(Reference(ws1, min_col=2, min_row=5, max_row=8))
    ws1.add_chart(ch1, "A11")

    ch2 = BarChart()
    ch2.title = f"{t} 시나리오별 투입금($)"
    ch2.add_data(Reference(ws2, min_col=7, min_row=5, max_row=8), titles_from_data=True)
    ch2.set_categories(Reference(ws2, min_col=1, min_row=6, max_row=8))
    ws2.add_chart(ch2, "A10")

    ch3 = LineChart()
    ch3.title = f"{t} 주봉 종가 및 20일선(SMA20)/50일선(SMA50)"
    ch3.add_data(Reference(ws3, min_col=5, min_row=2, max_row=ws3.max_row), titles_from_data=True)
    ch3.add_data(Reference(ws3, min_col=9, max_col=10, min_row=2, max_row=ws3.max_row), titles_from_data=True)
    ch3.set_categories(Reference(ws3, min_col=1, min_row=3, max_row=ws3.max_row))
    ws3.add_chart(ch3, "M2")

    ch4 = LineChart()
    ch4.title = f"{t} 일별 종가 · 20일선(SMA20) · 50일선(SMA50)"
    ch4.add_data(Reference(ws4, min_col=5, min_row=2, max_row=ws4.max_row), titles_from_data=True)
    ch4.add_data(Reference(ws4, min_col=9, max_col=10, min_row=2, max_row=ws4.max_row), titles_from_data=True)
    ch4.set_categories(Reference(ws4, min_col=1, min_row=3, max_row=ws4.max_row))
    ws4.add_chart(ch4, "R2")

    path = os.path.join(OUTPUT_DIR, f"{td}_{t}_스크리닝분석.xlsx")
    wb.save(path)
    recalculate_with_libreoffice(path)
    audit_individual_workbook(path)
    return path


# ---------------------------------------------------------
# 6. 구글 드라이브 인증 및 날짜 폴더 자동 업로드
# ---------------------------------------------------------
def get_drive_service():
    scopes = ["https://www.googleapis.com/auth/drive"]
    oauth_raw = os.getenv("GOOGLE_OAUTH_TOKEN_JSON", "").strip()
    if oauth_raw:
        info = json.loads(oauth_raw)
        creds = oauth_creds.Credentials.from_authorized_user_info(info, scopes)
        if creds.expired and creds.refresh_token:
            creds.refresh(Request())
        return build("drive", "v3", credentials=creds)

    sa_raw = os.getenv("GOOGLE_CREDENTIALS_JSON", "").strip()
    if not sa_raw:
        raise RuntimeError("GOOGLE_OAUTH_TOKEN_JSON 또는 GOOGLE_CREDENTIALS_JSON 시크릿이 필요합니다.")
    creds = service_account.Credentials.from_service_account_info(json.loads(sa_raw), scopes=scopes)
    return build("drive", "v3", credentials=creds)


def get_or_create_date_folder(service, root_folder_id: str, date_str: str) -> str:
    q = (
        f"name = '{date_str}' and '{root_folder_id}' in parents "
        f"and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    )
    res = service.files().list(q=q, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
    files = res.get("files", [])
    if files:
        return files[0]["id"]
    meta = {
        "name": date_str,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [root_folder_id],
    }
    created = service.files().create(body=meta, fields="id", supportsAllDrives=True).execute()
    return created["id"]


def upload_or_update_file(service, folder_id: str, file_path: str):
    fname = os.path.basename(file_path)
    q = f"name = '{fname}' and '{folder_id}' in parents and trashed = false"
    res = service.files().list(q=q, fields="files(id)", supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
    media = MediaFileUpload(
        file_path,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )
    existing = res.get("files", [])
    if existing:
        service.files().update(fileId=existing[0]["id"], media_body=media, supportsAllDrives=True).execute()
        print(f"[UPDATED] {fname}")
    else:
        meta = {"name": fname, "parents": [folder_id]}
        service.files().create(body=meta, media_body=media, fields="id", supportsAllDrives=True).execute()
        print(f"[UPLOADED] {fname}")


# ---------------------------------------------------------
# 7. 메인 실행
# ---------------------------------------------------------
def main():
    if not should_run_now():
        print("[SKIP] 뉴욕 정규장 마감 직후(16:15~17:15 ET) 구간이 아니므로 종료합니다.")
        return

    account_usd = float(os.getenv("ACCOUNT_USD", "10000"))
    risk_pct = float(os.getenv("RISK_PCT", "0.005"))
    root_folder_id = os.getenv("GOOGLE_DRIVE_FOLDER_ID", "").strip()
    if not root_folder_id:
        raise RuntimeError("GOOGLE_DRIVE_FOLDER_ID 시크릿이 설정되어 있지 않습니다.")

    # 벤치마크(^GSPC) 다운로드 및 미국장 휴장일 체크
    bench_df = yf.download("^GSPC", period="1y", auto_adjust=False, progress=False)
    if isinstance(bench_df.columns, pd.MultiIndex):
        bench_df.columns = bench_df.columns.get_level_values(0)
    bench_df = bench_df.dropna(subset=["Close"])
    latest_date = bench_df.index[-1].strftime("%Y-%m-%d")
    today_et = datetime.now(ET_TZ).strftime("%Y-%m-%d")

    if os.getenv("FORCE_RUN", "false").lower() != "true" and latest_date != today_et:
        print(f"[SKIP] 미국장 휴장일({today_et}, 최근 거래일: {latest_date})이므로 종료합니다.")
        return

    b_close = round(float(bench_df["Close"].iloc[-1]), 2)
    b_prev = float(bench_df["Close"].iloc[-2])
    b_s20 = round(float(bench_df["Close"].rolling(20).mean().iloc[-1]), 2)
    b_s50 = round(float(bench_df["Close"].rolling(50).mean().iloc[-1]), 2)
    b_s150 = round(float(bench_df["Close"].rolling(150).mean().iloc[-1]), 2)
    bench_info = {
        "close": b_close,
        "chg_pct": (b_close - b_prev) / b_prev,
        "sma20": b_s20,
        "sma50": b_s50,
        "sma150": b_s150,
        "trend_status": "정배열(강세)" if b_close > b_s50 > b_s150 else "조정/혼조(주의)",
    }

    sp500_meta = fetch_sp500_meta_from_wiki()
    candidates, source_label = fetch_up3_tickers_with_fallback(sp500_meta)
    print(f"[INFO] {latest_date} S&P500 +3%↑ 선별 종목 수: {len(candidates)} ({source_label})")

    analyzed = []
    for c in candidates:
        try:
            df = yf.download(c["yf_ticker"], period="1y", auto_adjust=False, progress=False)
            if isinstance(df.columns, pd.MultiIndex):
                df.columns = df.columns.get_level_values(0)
            res = compute_indicators(df, bench_df)
            if not res:
                continue
            res["ticker"] = c["ticker"]
            res["name"] = c["name"]
            res["sector"] = c["sector"]
            analyzed.append(res)
        except Exception as e:
            print(f"[WARN] {c['ticker']} 분석 실패: {e}")

    analyzed.sort(key=lambda x: (x["group"] != "A군(타점대기)", -x["score"], -x["chg_pct"]))

    files_to_upload = [
        build_summary_excel(latest_date, source_label, bench_info, analyzed, account_usd, risk_pct)
    ]

    # A군 중 S/A등급 종목은 고정 4시트 개별 스크리닝 엑셀 자동 생성 및 6단계 검증
    for item in analyzed:
        if item["group"] == "A군(타점대기)" and item["final_grade"] in ("최우선진입(S)", "진입가능(A)"):
            files_to_upload.append(build_individual_excel(item, account_usd, risk_pct))

    service = get_drive_service()
    date_folder_id = get_or_create_date_folder(service, root_folder_id, f"{latest_date}_US")
    for fpath in files_to_upload:
        upload_or_update_file(service, date_folder_id, fpath)

    print(f"[DONE] 총 {len(files_to_upload)}개 파일 업로드 완료 ({latest_date}_US)")


if __name__ == "__main__":
    main()
