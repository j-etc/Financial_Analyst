"""
FinScope — DART 재무분석 로컬 앱
==================================
실행 방법:
  python FinScope.py

필요한 것: Python 3.8 이상 (https://python.org)
나머지 패키지는 자동 설치됩니다.
"""

import sys, os, subprocess

# ── 패키지 자동 설치 ──────────────────────────────────────
def install(pkg):
    subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "-q"])

for pkg, imp in [("flask","flask"),("requests","requests"),("openpyxl","openpyxl")]:
    try:
        __import__(imp)
    except ImportError:
        print(f"  📦 {pkg} 설치 중...", flush=True)
        install(pkg)

# ── 이제 임포트 ───────────────────────────────────────────
import io, json, time, pickle, zipfile, threading, webbrowser
import xml.etree.ElementTree as ET
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from flask import Flask, request, jsonify, send_file, Response

# ═══════════════════════════════════════════════════════════
# 설정
# ═══════════════════════════════════════════════════════════
PORT       = int(os.environ.get("PORT", 5050))
IS_HOSTED  = bool(os.environ.get("PORT"))  # Render/Railway 등 배포 환경은 PORT 환경변수를 자동 주입함
BASE_URL   = "https://opendart.fss.or.kr/api"
CACHE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "corp_cache.pkl")
BASE_YEAR  = 2025
DISP_YEARS = [str(BASE_YEAR - 4 + i) for i in range(5)]
ALL_YEARS  = [str(BASE_YEAR - 5)] + DISP_YEARS

ANNUAL_REPORT_MAP = {
    str(BASE_YEAR):     {"thstrm": str(BASE_YEAR),   "frmtrm": str(BASE_YEAR-1), "bfefrmtrm": str(BASE_YEAR-2)},
    str(BASE_YEAR - 3): {"thstrm": str(BASE_YEAR-3), "frmtrm": str(BASE_YEAR-4), "bfefrmtrm": str(BASE_YEAR-5)},
}
# 결과:
#   2025년 보고서 → thstrm=2025, frmtrm=2024, bfefrmtrm=2023
#   2022년 보고서 → thstrm=2022, frmtrm=2021, bfefrmtrm=2020
# DISP_YEARS = 2021~2025, ALL_YEARS = 2020~2025 (2020은 성장률 기준연도)
QUARTER_CODES = {"Q1": "11013", "Q2": "11012", "Q3": "11014"}

BS_ID = {"ifrs-full_CurrentAssets":"유동자산","ifrs-full_CurrentLiabilities":"유동부채",
         "ifrs-full_Assets":"자산총계","ifrs-full_Liabilities":"부채총계","ifrs-full_Equity":"자본총계"}
IS_ID = {"ifrs-full_Revenue":"매출액","dart_ifrs-full_Revenue":"매출액",
         "dart_OperatingIncomeLoss":"영업이익","ifrs-full_OperatingIncomeLoss":"영업이익",
         "ifrs-full_ProfitLoss":"당기순이익","ifrs-full_FinanceCosts":"금융원가"}
CF_ID = {"ifrs-full_CashFlowsFromUsedInOperatingActivities":"영업활동현금흐름",
         "ifrs-full_CashFlowsFromUsedInInvestingActivities":"투자활동현금흐름",
         "ifrs-full_CashFlowsFromUsedInFinancingActivities":"재무활동현금흐름"}
BS_NM = {"유동자산":"유동자산","유동부채":"유동부채","자산총계":"자산총계","부채총계":"부채총계","자본총계":"자본총계"}
IS_NM = {"매출":"매출액","수익(매출액)":"매출액","영업수익":"매출액","매출액":"매출액",
         "영업이익":"영업이익","영업이익(손실)":"영업이익",
         "당기순이익":"당기순이익","당기순이익(손실)":"당기순이익",
         "금융원가":"금융원가","금융비용":"금융원가"}
CF_NM = {"영업활동현금흐름":"영업활동현금흐름","투자활동현금흐름":"투자활동현금흐름","재무활동현금흐름":"재무활동현금흐름"}
ALL_KEYS = ["유동자산","유동부채","자산총계","부채총계","자본총계",
            "매출액","영업이익","당기순이익","금융원가",
            "영업활동현금흐름","투자활동현금흐름","재무활동현금흐름"]
_EMPTY = {k: None for k in ALL_KEYS}

# ═══════════════════════════════════════════════════════════
# 기업 목록
# ═══════════════════════════════════════════════════════════
_corp_list = None  # list[dict]: [{"corp_code","corp_name","stock_code_str"}, ...]

def get_corp_list(api_key):
    global _corp_list
    if _corp_list is not None:
        return _corp_list
    if os.path.exists(CACHE_FILE):
        try:
            data = pickle.load(open(CACHE_FILE, "rb"))
            if isinstance(data, list) and data and "stock_code_str" in data[0] and "corp_code" in data[0]:
                for row in data:
                    row["corp_code"] = str(row["corp_code"]).strip().zfill(8)
                _corp_list = data
                print(f"  [캐시 로드] {len(_corp_list):,}개 기업", flush=True)
                return _corp_list
            else:
                print("  [캐시 무효(예전 형식)] 재다운로드", flush=True)
                os.remove(CACHE_FILE)
        except Exception as e:
            print(f"  [캐시 오류] {e} → 재다운로드", flush=True)
            try: os.remove(CACHE_FILE)
            except: pass
    print("  [DART] 기업 목록 다운로드 중...", flush=True)
    res = requests.get(f"{BASE_URL}/corpCode.xml", params={"crtfc_key": api_key}, timeout=30)
    print(f"  [DART] 응답: HTTP {res.status_code}, {len(res.content):,} bytes", flush=True)
    if res.status_code != 200:
        raise Exception(f"DART 서버 오류 (HTTP {res.status_code})")
    if len(res.content) < 100:
        raise Exception(f"DART 응답 너무 짧음({len(res.content)}b) - API 키 확인 필요")
    if res.content[:2] != b'PK':
        preview = res.content[:300].decode('utf-8', errors='replace')
        raise Exception(f"API 키 오류 또는 DART 서버 문제.\nDART 응답: {preview}")
    with zipfile.ZipFile(io.BytesIO(res.content)) as z:
        xml_bytes = z.read("CORPCODE.xml")

    # 메모리 절약: XML 전체를 DOM/DataFrame으로 한 번에 올리지 않고
    # 항목을 하나씩 훑으며 상장사(6자리 종목코드 보유)만 남기고 즉시 해제
    rows = []
    for _, elem in ET.iterparse(io.BytesIO(xml_bytes), events=("end",)):
        if elem.tag == "list":
            stock_code = (elem.findtext("stock_code") or "").strip()
            if len(stock_code) == 6 and stock_code.isdigit() and stock_code != "000000":
                rows.append({
                    "corp_code":      (elem.findtext("corp_code") or "").strip().zfill(8),
                    "corp_name":      (elem.findtext("corp_name") or "").strip(),
                    "stock_code_str": stock_code,
                })
            elem.clear()  # 처리 끝난 요소는 바로 메모리에서 해제
    del xml_bytes

    _corp_list = rows
    pickle.dump(_corp_list, open(CACHE_FILE, "wb"))
    return _corp_list

# ═══════════════════════════════════════════════════════════
# DART API
# ═══════════════════════════════════════════════════════════
def dart_fetch(api_key, corp_code, bsns_year, reprt_code="11011", fs_div="OFS"):
    res = requests.get(f"{BASE_URL}/fnlttSinglAcntAll.json", params={
        "crtfc_key": api_key, "corp_code": corp_code,
        "bsns_year": bsns_year, "reprt_code": reprt_code, "fs_div": fs_div,
    }, timeout=20)
    res.raise_for_status()
    data = res.json()
    return data["list"] if data.get("status") == "000" else None

# ═══════════════════════════════════════════════════════════
# 파싱
# ═══════════════════════════════════════════════════════════
def parse_val(v):
    if v is None: return None
    try:
        n = float(str(v).replace(",","").strip())
        return None if n != n else n
    except: return None

def resolve(aid, anm, id_map, nm_map):
    a = anm.strip()
    if a in nm_map: return nm_map[a]
    if aid and aid != "-표준계정코드 미사용-" and aid in id_map: return id_map[aid]
    return None

def extract_annual(stmts, col_year_map):
    result = {yr: dict(_EMPTY) for yr in col_year_map.values()}
    pretax = {yr: None for yr in col_year_map.values()}
    tax    = {yr: None for yr in col_year_map.values()}
    for item in stmts:
        sj  = item.get("sj_div","")
        aid = item.get("account_id","").strip()
        anm = item.get("account_nm","").strip()
        key = None
        if sj == "BS":           key = resolve(aid, anm, BS_ID, BS_NM)
        elif sj in ("IS","CIS"):
            key = resolve(aid, anm, IS_ID, IS_NM)
            for col, yr in col_year_map.items():
                if anm in ("법인세비용차감전순이익(손실)","법인세차감전순이익"):
                    if pretax[yr] is None: pretax[yr] = parse_val(item.get(f"{col}_amount"))
                elif anm in ("법인세비용(수익)","법인세비용"):
                    if tax[yr] is None: tax[yr] = parse_val(item.get(f"{col}_amount"))
        elif sj == "CF":         key = resolve(aid, anm, CF_ID, CF_NM)
        if not key: continue
        for col, yr in col_year_map.items():
            if result[yr][key] is None:
                result[yr][key] = parse_val(item.get(f"{col}_amount"))
    for yr in col_year_map.values():
        if result[yr]["당기순이익"] is None and pretax[yr] is not None and tax[yr] is not None:
            result[yr]["당기순이익"] = pretax[yr] - tax[yr]
    return result

def extract_single(stmts):
    result = dict(_EMPTY); pretax = tax = None
    for item in stmts:
        sj  = item.get("sj_div","")
        aid = item.get("account_id","").strip()
        anm = item.get("account_nm","").strip()
        amt = parse_val(item.get("thstrm_amount"))
        if sj == "BS":           key = resolve(aid, anm, BS_ID, BS_NM)
        elif sj in ("IS","CIS"):
            key = resolve(aid, anm, IS_ID, IS_NM)
            if anm in ("법인세비용차감전순이익(손실)","법인세차감전순이익"): pretax = pretax or amt
            elif anm in ("법인세비용(수익)","법인세비용"):                    tax   = tax   or amt
        elif sj == "CF":         key = resolve(aid, anm, CF_ID, CF_NM)
        else:                    key = None
        if key and result[key] is None: result[key] = amt
    if result["당기순이익"] is None and pretax and tax:
        result["당기순이익"] = pretax - tax
    return result

def _pct(a,b):   return round(a/b*100,2) if (a is not None and b) else None
def _ratio(a,b): return round(a/b,2)     if (a is not None and b) else None
def _growth(c,p):return round((c-p)/abs(p)*100,2) if (c is not None and p) else None

def calc_ratios(d):
    return {"영업이익률(%)":_pct(d["영업이익"],d["매출액"]),
            "순이익률(%)":_pct(d["당기순이익"],d["매출액"]),
            "ROE(%)":_pct(d["당기순이익"],d["자본총계"]),
            "ROA(%)":_pct(d["당기순이익"],d["자산총계"]),
            "유동비율(%)":_pct(d["유동자산"],d["유동부채"]),
            "부채비율(%)":_pct(d["부채총계"],d["자본총계"]),
            "이자보상배율":_ratio(d["영업이익"],d["금융원가"])}

def collect_annual(api_key, corp_code, fs_div):
    raw = {}
    for report_yr, col_map in ANNUAL_REPORT_MAP.items():
        stmts = dart_fetch(api_key, corp_code, report_yr, "11011", fs_div)
        if stmts: raw.update(extract_annual(stmts, col_map))
        time.sleep(0.3)
    for yr in ALL_YEARS: raw.setdefault(yr, dict(_EMPTY))
    return raw

def collect_quarterly(api_key, corp_code, annual_raw, fs_div):
    qdata = {}
    for yr in DISP_YEARS:
        for q, code in QUARTER_CODES.items():
            stmts = dart_fetch(api_key, corp_code, yr, code, fs_div)
            qdata[f"{yr}{q}"] = extract_single(stmts) if stmts else dict(_EMPTY)
            time.sleep(0.3)
        qdata[f"{yr}Q4"] = dict(annual_raw.get(yr, _EMPTY))
    return qdata

# ═══════════════════════════════════════════════════════════
# 엑셀
# ═══════════════════════════════════════════════════════════
def build_excel(corp_name, ofs_raw, ofs_rat, cfs_raw, cfs_rat, has_cfs, ofs_qdata=None, cfs_qdata=None):
    THIN   = Side(style="thin", color="BFBFBF")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    NAVY="1F4E79"; LGREEN="E2EFDA"; LBLUE="D9E1F2"; LORANGE="FCE4D6"; LYELLOW="FFF2CC"; WHITE="FFFFFF"

    def S(cell, font=None, fill=None, align=None, fmt=None):
        if font:  cell.font  = font
        if fill:  cell.fill  = PatternFill("solid", start_color=fill)
        if align: cell.alignment = align
        if fmt:   cell.number_format = fmt
        cell.border = BORDER

    def H(cell, bg=NAVY, fg=WHITE):
        S(cell, Font(name="Arial",bold=True,color=fg,size=10), bg, Alignment(horizontal="center",vertical="center"))
    def V(cell, fmt="#,##0", color="0000FF", bg=None):
        S(cell, Font(name="Arial",color=color,size=10), bg, Alignment(horizontal="right",vertical="center"), fmt)
    def L(cell, bg=None):
        S(cell, Font(name="Arial",bold=True,size=10), bg, Alignment(horizontal="left",vertical="center"))
    def SEC(ws, row, text, ncols, bg="DCE6F1"):
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=ncols)
        c = ws.cell(row=row,column=1,value=text)
        S(c, Font(name="Arial",bold=True,color=NAVY,size=10), bg, Alignment(horizontal="left",vertical="center"))
    def TITLE(ws, text, ncols, row=1):
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=ncols)
        c = ws.cell(row=row,column=1,value=text)
        S(c, Font(name="Arial",bold=True,color=WHITE,size=12), NAVY, Alignment(horizontal="center",vertical="center"))
        ws.row_dimensions[row].height = 26

    wb  = Workbook()
    COL = len(DISP_YEARS) + 1

    CAT_BG = {"수익성":LGREEN,"유동성":LBLUE,"안정성":LORANGE,"현금흐름":LYELLOW}

    def make_summary(ws, raw, rat, label):
        TITLE(ws, f"{corp_name} | 재무분석 요약 [{label}] (백만원·%)", COL+1)
        H(ws.cell(row=2,column=1,value="분류"))
        H(ws.cell(row=2,column=2,value="지표"))
        for j,yr in enumerate(DISP_YEARS,3): H(ws.cell(row=2,column=j,value=f"{yr}년"))
        def g(y): return _growth(raw.get(y,_EMPTY)["매출액"], raw.get(str(int(y)-1),_EMPTY)["매출액"])
        rows=[
            ("수익성","매출액 (백만원)",[raw.get(y,_EMPTY)["매출액"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("수익성","매출 성장률 (%)",[g(y) for y in DISP_YEARS],'0.00"%"',"000000"),
            ("수익성","영업이익 (백만원)",[raw.get(y,_EMPTY)["영업이익"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("수익성","당기순이익 (백만원)",[raw.get(y,_EMPTY)["당기순이익"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("수익성","영업이익률 (%)",[rat[y]["영업이익률(%)"] for y in DISP_YEARS],'0.00"%"',"000000"),
            ("수익성","순이익률 (%)",[rat[y]["순이익률(%)"] for y in DISP_YEARS],'0.00"%"',"000000"),
            ("수익성","ROE (%)",[rat[y]["ROE(%)"] for y in DISP_YEARS],'0.00"%"',"000000"),
            ("수익성","ROA (%)",[rat[y]["ROA(%)"] for y in DISP_YEARS],'0.00"%"',"000000"),
            ("유동성","유동자산 (백만원)",[raw.get(y,_EMPTY)["유동자산"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("유동성","유동부채 (백만원)",[raw.get(y,_EMPTY)["유동부채"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("유동성","유동비율 (%)",[rat[y]["유동비율(%)"] for y in DISP_YEARS],'0.00"%"',"000000"),
            ("안정성","자산총계 (백만원)",[raw.get(y,_EMPTY)["자산총계"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("안정성","부채총계 (백만원)",[raw.get(y,_EMPTY)["부채총계"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("안정성","자본총계 (백만원)",[raw.get(y,_EMPTY)["자본총계"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("안정성","부채비율 (%)",[rat[y]["부채비율(%)"] for y in DISP_YEARS],'0.00"%"',"000000"),
            ("안정성","이자보상배율",[rat[y]["이자보상배율"] for y in DISP_YEARS],"0.00","000000"),
            ("현금흐름","영업CF (백만원)",[raw.get(y,_EMPTY)["영업활동현금흐름"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("현금흐름","투자CF (백만원)",[raw.get(y,_EMPTY)["투자활동현금흐름"] for y in DISP_YEARS],"#,##0","0000FF"),
            ("현금흐름","재무CF (백만원)",[raw.get(y,_EMPTY)["재무활동현금흐름"] for y in DISP_YEARS],"#,##0","0000FF"),
        ]
        prev_cat = None
        for ri,(cat,lbl,vals,fmt,col) in enumerate(rows, 3):
            bg = CAT_BG[cat]
            c1 = ws.cell(row=ri,column=1,value=cat if cat!=prev_cat else "")
            S(c1, Font(name="Arial",bold=True,size=10), bg, Alignment(horizontal="center",vertical="center"))
            L(ws.cell(row=ri,column=2,value=lbl), bg=bg)
            for j,v in enumerate(vals,3):
                if "(백만원)" in lbl and v is not None: v = round(v/1000000)
                vc = ws.cell(row=ri,column=j,value=v)
                c = ("FF0000" if (v is not None and v<0) else "000000") if col=="000000" else col
                V(vc, fmt=fmt, color=c, bg=bg)
            prev_cat = cat
            ws.row_dimensions[ri].height = 18
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 22
        for j in range(3, COL+2): ws.column_dimensions[get_column_letter(j)].width = 18

    ws1 = wb.active; ws1.title = "요약(별도)"
    make_summary(ws1, ofs_raw, ofs_rat, "별도")
    if has_cfs and cfs_raw:
        ws2 = wb.create_sheet("요약(연결)")
        make_summary(ws2, cfs_raw, cfs_rat, "연결")

    def make_raw(ws, raw, label):
        TITLE(ws, f"{corp_name} | 재무제표 원본 [{label}] (단위: 원)", COL)
        H(ws.cell(row=2,column=1,value="계정과목"))
        for j,yr in enumerate(DISP_YEARS,2): H(ws.cell(row=2,column=j,value=f"{yr}년"))
        r = 3
        for sec, keys in [("재무상태표",["유동자산","유동부채","자산총계","부채총계","자본총계"]),
                           ("손익계산서",["매출액","영업이익","당기순이익","금융원가"]),
                           ("현금흐름표",["영업활동현금흐름","투자활동현금흐름","재무활동현금흐름"])]:
            SEC(ws,r,f"▶ {sec}",COL); r+=1
            for k in keys:
                L(ws.cell(row=r,column=1,value=k))
                for j,yr in enumerate(DISP_YEARS,2): V(ws.cell(row=r,column=j,value=raw.get(yr,_EMPTY).get(k)))
                ws.row_dimensions[r].height = 18; r+=1
        ws.column_dimensions["A"].width = 22
        for j in range(2,COL+1): ws.column_dimensions[get_column_letter(j)].width = 20

    ws3 = wb.create_sheet("원본(별도)")
    make_raw(ws3, ofs_raw, "별도")
    if has_cfs and cfs_raw:
        ws4 = wb.create_sheet("원본(연결)")
        make_raw(ws4, cfs_raw, "연결")

    if ofs_qdata:
        def make_q(ws, qdata, label):
            quarters = ["Q1","Q2","Q3","Q4"]
            all_qk   = [f"{yr}{q}" for yr in DISP_YEARS for q in quarters]
            QCOL     = len(all_qk)+1
            TITLE(ws, f"{corp_name} | 분기 [{label}] (백만원)", QCOL)
            H(ws.cell(row=2,column=1,value="계정과목"))
            for j,qk in enumerate(all_qk,2): H(ws.cell(row=2,column=j,value=qk[-6:]))
            r=3
            for sec,keys in [("재무상태표",["유동자산","유동부채","자산총계","부채총계","자본총계"]),
                              ("손익계산서",["매출액","영업이익","당기순이익"]),
                              ("현금흐름표",["영업활동현금흐름","투자활동현금흐름","재무활동현금흐름"])]:
                SEC(ws,r,f"▶ {sec}",QCOL); r+=1
                for k in keys:
                    L(ws.cell(row=r,column=1,value=k))
                    for j,qk in enumerate(all_qk,2):
                        v = qdata.get(qk,_EMPTY).get(k)
                        if v is not None: v = round(v/1000000)
                        V(ws.cell(row=r,column=j,value=v), fmt="#,##0")
                    ws.row_dimensions[r].height=16; r+=1
            ws.column_dimensions["A"].width=22
            for j in range(2,QCOL+1): ws.column_dimensions[get_column_letter(j)].width=13
        wq1 = wb.create_sheet("분기(별도)")
        make_q(wq1, ofs_qdata, "별도")
        if cfs_qdata and has_cfs:
            wq2 = wb.create_sheet("분기(연결)")
            make_q(wq2, cfs_qdata, "연결")

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf

# ═══════════════════════════════════════════════════════════
# HTML (인라인 — 외부 파일 불필요)
# ═══════════════════════════════════════════════════════════
HTML = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>FinScope | DART 재무분석</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@300;400;500;700;900&family=DM+Mono:wght@400;500&family=Bebas+Neue&display=swap" rel="stylesheet">
<style>
:root{--bg:#090e1a;--sf:#0f1521;--sf2:#151d2e;--sf3:#1c2640;--bd:#1e2d47;--bd2:#263554;
  --ac:#3b82f6;--ac2:#60a5fa;--ac3:#93c5fd;--gr:#22c55e;--rd:#ef4444;--yw:#f59e0b;
  --tx:#e2e8f0;--tx2:#94a3b8;--tx3:#4a5e7a;--mn:'DM Mono',monospace;}
*{margin:0;padding:0;box-sizing:border-box;}
body{background:var(--bg);color:var(--tx);font-family:'Noto Sans KR',sans-serif;min-height:100vh;overflow-x:hidden;}
body::before{content:'';position:fixed;inset:0;
  background-image:linear-gradient(rgba(59,130,246,.03) 1px,transparent 1px),linear-gradient(90deg,rgba(59,130,246,.03) 1px,transparent 1px);
  background-size:56px 56px;pointer-events:none;z-index:0;}
.z{position:relative;z-index:1;}
.wrap{max-width:1100px;margin:0 auto;padding:0 22px;}
header{position:sticky;top:0;z-index:100;background:rgba(9,14,26,.9);backdrop-filter:blur(14px);border-bottom:1px solid var(--bd);}
.hi{display:flex;align-items:center;justify-content:space-between;height:56px;}
.logo{font-family:'Bebas Neue',sans-serif;font-size:24px;letter-spacing:4px;color:var(--ac2);text-shadow:0 0 28px rgba(96,165,250,.3);}
.logo small{display:block;font-family:var(--mn);font-size:9px;letter-spacing:2px;color:var(--tx3);margin-top:-5px;}
.chip{font-family:var(--mn);font-size:10px;padding:3px 11px;border-radius:999px;background:rgba(59,130,246,.1);color:var(--ac2);border:1px solid rgba(59,130,246,.2);}
.bsm{font-size:11px;padding:6px 13px;border-radius:7px;border:1px solid var(--bd2);background:var(--sf2);color:var(--tx2);cursor:pointer;font-family:inherit;transition:all .15s;}
.bsm:hover{background:var(--bd2);color:var(--tx);}
.hero{padding:58px 0 42px;text-align:center;}
.htag{font-family:var(--mn);font-size:10px;letter-spacing:3px;color:var(--ac);text-transform:uppercase;margin-bottom:16px;display:flex;align-items:center;justify-content:center;gap:10px;}
.htag::before,.htag::after{content:'';width:24px;height:1px;background:rgba(59,130,246,.4);}
.hero h1{font-size:clamp(28px,5vw,50px);font-weight:900;line-height:1.1;letter-spacing:-1.5px;
  background:linear-gradient(135deg,#fff 20%,var(--ac3));-webkit-background-clip:text;-webkit-text-fill-color:transparent;margin-bottom:12px;}
.hero p{color:var(--tx2);font-size:13px;line-height:1.8;max-width:400px;margin:0 auto 30px;}
.abanner{background:rgba(245,158,11,.07);border:1px solid rgba(245,158,11,.2);border-radius:12px;padding:14px 18px;margin-bottom:18px;font-size:13px;color:#fbbf24;}
.abanner a{color:#fbbf24;}
.abanner.hid{display:none;}
.arow{display:flex;gap:8px;margin-top:10px;}
.akf{flex:1;background:rgba(245,158,11,.07);border:1px solid rgba(245,158,11,.25);border-radius:8px;padding:10px 13px;font-size:13px;font-family:var(--mn);color:var(--tx);outline:none;}
.akf:focus{border-color:#f59e0b;}
.sc{background:var(--sf);border:1px solid var(--bd2);border-radius:16px;padding:26px 28px;max-width:680px;margin:0 auto;box-shadow:0 0 60px rgba(59,130,246,.05);}
.ir{display:flex;gap:8px;margin-bottom:10px;}
.si{flex:1;background:var(--sf2);border:1px solid var(--bd2);border-radius:9px;padding:12px 16px;font-size:14px;font-family:inherit;color:var(--tx);outline:none;transition:border .2s,box-shadow .2s;}
.si::placeholder{color:var(--tx3);}
.si:focus{border-color:var(--ac);box-shadow:0 0 0 3px rgba(59,130,246,.12);}
.bsp{padding:12px 20px;background:var(--ac);color:#fff;border:none;border-radius:9px;font-size:14px;font-weight:600;font-family:inherit;cursor:pointer;transition:all .18s;white-space:nowrap;box-shadow:0 4px 14px rgba(59,130,246,.28);}
.bsp:hover{background:var(--ac2);transform:translateY(-1px);}
.sh{font-family:var(--mn);font-size:11px;color:var(--tx3);}
.rl{margin-top:12px;border:1px solid var(--bd2);border-radius:9px;overflow:hidden;display:none;}
.rl.show{display:block;}
.ri{display:flex;align-items:center;justify-content:space-between;padding:11px 15px;cursor:pointer;border-bottom:1px solid var(--bd);transition:background .12s;}
.ri:last-child{border-bottom:none;}
.ri:hover{background:var(--sf2);}
.ri.sel{background:rgba(59,130,246,.07);border-left:2px solid var(--ac);}
.rn{font-size:13px;font-weight:600;}
.rc2{font-family:var(--mn);font-size:11px;color:var(--ac2);background:rgba(59,130,246,.1);padding:2px 9px;border-radius:4px;}
.opts{margin-top:18px;}
.opts.show{display:block;}
.ol{font-family:var(--mn);font-size:10px;letter-spacing:2px;color:var(--tx3);text-transform:uppercase;margin-bottom:9px;}
.rrow{display:flex;gap:8px;}
.rcd{flex:1;padding:12px 14px;background:var(--sf2);border:1px solid var(--bd2);border-radius:9px;cursor:pointer;transition:all .15s;position:relative;}
.rcd input{position:absolute;opacity:0;}
.rcd.on{border-color:var(--ac);background:rgba(59,130,246,.07);}
.rct{font-size:13px;font-weight:600;margin-bottom:2px;}
.rcd.on .rct{color:var(--ac2);}
.rcd2{font-size:11px;color:var(--tx3);}
.dv{display:flex;align-items:center;gap:10px;margin:18px 0;color:var(--tx3);font-size:10px;font-family:var(--mn);}
.dv::before,.dv::after{content:'';flex:1;height:1px;background:var(--bd2);}
.bgo{width:100%;margin-top:14px;padding:14px;background:linear-gradient(135deg,#1d4ed8,var(--ac));
  color:#fff;font-size:14px;font-weight:700;font-family:inherit;border:none;border-radius:9px;cursor:pointer;
  box-shadow:0 4px 20px rgba(59,130,246,.25);transition:all .2s;}
.bgo.show{display:block;}
.bgo:hover{transform:translateY(-2px);box-shadow:0 8px 28px rgba(59,130,246,.38);}
#prog{max-width:680px;margin:26px auto;}
#prog.show{display:block;}
.pc{background:var(--sf);border:1px solid var(--bd2);border-radius:14px;padding:24px;}
.pt2{display:flex;align-items:center;gap:11px;margin-bottom:16px;}
.sp{width:18px;height:18px;border:2px solid var(--bd2);border-top-color:var(--ac);border-radius:50%;animation:spin .6s linear infinite;flex-shrink:0;}
@keyframes spin{to{transform:rotate(360deg);}}
.ptl{font-weight:700;font-size:14px;}
.pbb{background:var(--bd);border-radius:999px;height:3px;margin-bottom:13px;overflow:hidden;}
.pb{height:100%;background:linear-gradient(90deg,var(--ac),var(--ac2));border-radius:999px;transition:width .35s ease;width:0%;}
.sts{display:flex;flex-direction:column;gap:6px;}
.st{display:flex;align-items:center;gap:8px;font-size:12px;color:var(--tx3);}
.st.act{color:var(--tx);}
.st.done{color:var(--gr);}
.dt{width:5px;height:5px;border-radius:50%;background:var(--bd2);flex-shrink:0;}
.st.act .dt{background:var(--ac);box-shadow:0 0 5px var(--ac);animation:bk 1s infinite;}
.st.done .dt{background:var(--gr);}
@keyframes bk{0%,100%{opacity:1;}50%{opacity:.3;}}
#res{padding:36px 0 56px;}
#res.show{display:block;animation:fu .4s ease;}
@keyframes fu{from{opacity:0;transform:translateY(14px);}to{opacity:1;transform:translateY(0);}}
.rh{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:24px;flex-wrap:wrap;gap:12px;}
.rname{font-size:24px;font-weight:900;letter-spacing:-0.5px;}
.rmeta{display:flex;flex-wrap:wrap;gap:5px;margin-top:7px;}
.tg{font-family:var(--mn);font-size:10px;padding:3px 10px;border-radius:4px;background:var(--sf2);color:var(--tx2);border:1px solid var(--bd2);}
.tg.hl{background:rgba(59,130,246,.1);color:var(--ac2);border-color:rgba(59,130,246,.2);}
.tg.gr{background:rgba(34,197,94,.1);color:#4ade80;border-color:rgba(34,197,94,.2);}
.bdl{background:var(--gr);color:#000;font-weight:700;padding:10px 17px;border-radius:9px;border:none;cursor:pointer;font-size:13px;font-family:inherit;transition:all .18s;box-shadow:0 4px 14px rgba(34,197,94,.22);}
.bdl:hover{transform:translateY(-1px);box-shadow:0 6px 22px rgba(34,197,94,.38);}
.bdl:disabled{opacity:.5;cursor:default;transform:none;}
.bnews{background:var(--sf2);color:var(--ac2);font-weight:700;padding:10px 17px;border-radius:9px;border:1px solid var(--bd2);cursor:pointer;font-size:13px;font-family:inherit;transition:all .18s;}
.bnews:hover{background:rgba(59,130,246,.15);border-color:var(--ac);transform:translateY(-1px);}
.nmitem{padding:11px 16px;font-size:13px;cursor:pointer;color:var(--tx2);transition:background .12s;white-space:nowrap;}
.nmitem:hover{background:var(--sf3);color:var(--tx);}
.bstock{background:rgba(34,197,94,.1);color:#4ade80;font-weight:700;padding:10px 17px;border-radius:9px;border:1px solid rgba(34,197,94,.25);cursor:pointer;font-size:13px;font-family:inherit;transition:all .18s;}
.bstock:hover{background:rgba(34,197,94,.2);border-color:#4ade80;transform:translateY(-1px);}
.tabs{display:flex;gap:3px;margin-bottom:20px;background:var(--sf);border-radius:9px;padding:3px;border:1px solid var(--bd2);width:fit-content;flex-wrap:wrap;}
.tab{padding:7px 16px;border-radius:6px;font-size:12px;font-weight:600;cursor:pointer;transition:all .15s;color:var(--tx3);border:none;background:none;font-family:inherit;}
.tab.on{background:var(--ac);color:#fff;box-shadow:0 2px 8px rgba(59,130,246,.3);}
.tp{display:none;}
.tp.show{display:block;}
.kg{display:grid;grid-template-columns:repeat(auto-fill,minmax(175px,1fr));gap:9px;margin-bottom:18px;}
.kc{background:var(--sf);border:1px solid var(--bd2);border-radius:11px;padding:15px 17px;}
.kl{font-size:10px;color:var(--tx3);font-family:var(--mn);letter-spacing:1px;text-transform:uppercase;margin-bottom:6px;}
.kv{font-size:21px;font-weight:700;font-family:var(--mn);}
.kv.p{color:var(--gr);}
.kv.n{color:var(--rd);}
.kv.u{color:var(--ac2);}
.ks{font-size:10px;color:var(--tx3);margin-top:3px;}
.sl{font-size:10px;font-family:var(--mn);color:var(--tx3);letter-spacing:2px;text-transform:uppercase;margin-bottom:9px;display:flex;align-items:center;gap:7px;}
.sl::after{content:'';flex:1;height:1px;background:var(--bd2);}
.tw{overflow-x:auto;border-radius:11px;border:1px solid var(--bd2);margin-bottom:18px;}
table{width:100%;border-collapse:collapse;font-size:12px;}
thead{background:var(--sf2);}
th{padding:10px 13px;text-align:right;font-family:var(--mn);font-size:10px;letter-spacing:1px;color:var(--tx3);font-weight:500;white-space:nowrap;border-bottom:1px solid var(--bd2);}
th:first-child{text-align:left;}
td{padding:9px 13px;text-align:right;border-bottom:1px solid var(--bd);font-family:var(--mn);font-size:11px;white-space:nowrap;}
td:first-child{text-align:left;font-family:'Noto Sans KR',sans-serif;font-size:12px;color:var(--tx2);font-weight:500;}
tr:last-child td{border-bottom:none;}
tr:hover td{background:rgba(255,255,255,.015);}
.vp{color:var(--gr);}
.vn{color:var(--rd);}
.vb{color:var(--ac3);}
.vy{color:var(--yw);}
td.vs{background:var(--sf2);font-family:'Noto Sans KR',sans-serif;font-size:10px;color:var(--ac2);font-weight:700;letter-spacing:1px;padding:7px 13px;}
.alt{background:rgba(245,158,11,.06);border:1px solid rgba(245,158,11,.18);border-radius:9px;padding:10px 14px;font-size:12px;color:#fbbf24;margin-bottom:16px;}
footer{border-top:1px solid var(--bd);padding:18px 0;text-align:center;color:var(--tx3);font-size:11px;font-family:var(--mn);}
@media(max-width:600px){.rrow{flex-direction:column;}.kg{grid-template-columns:repeat(2,1fr);}.rh{flex-direction:column;}}
</style>
</head>
<body>
<header><div class="wrap z hi">
  <div class="logo">FinScope<small>DART 재무분석 엔진</small></div>
  <div style="display:flex;gap:8px;align-items:center">
    <button class="bsm" onclick="resetKey()">🔑 API 키 변경</button>
    <div class="chip">로컬 서버 구동 중</div>
  </div>
</div></header>

<div class="wrap z">
<div class="hero">
  <div class="htag">KOSPI · KOSDAQ · 전체 상장사</div>
  <h1>기업 재무분석,<br>숫자로 말하다</h1>
  <p>DART 공시 데이터 기반 · 5개년 연간 재무제표<br>수익성 · 안정성 · 투자지표 자동 산출</p>
</div>

<div class="abanner" id="ab">
  <div>
    <strong>🔑 DART API 키를 입력하세요</strong>
    <div style="font-size:12px;margin-top:3px;">
      <a href="https://opendart.fss.or.kr/uat/uia/egovLoginUsr.do" target="_blank">Dart API 발급(약 3분 소요): https://opendart.fss.or.kr/uat/uia/egovLoginUsr.do</a>
    </div>
    <div class="arow">
      <input class="akf" id="akf" type="password" placeholder="API 키 붙여넣기...">
      <button class="bsp" style="white-space:nowrap" onclick="saveKey()">저장</button>
    </div>
  </div>
</div>

<div class="sc">
  <div class="ir">
    <input class="si" id="q" placeholder="기업명 또는 종목코드 (예: 삼성전자, 005930)"
           onkeydown="if(event.key==='Enter')doSearch()">
    <button class="bsp" onclick="doSearch()">검색</button>
  </div>
  <div class="sh">▸ 회사명 일부 또는 6자리 종목코드</div>
  <div class="rl" id="rl"></div>
  <div class="opts" id="opts" style="display:none">
    <div class="dv">분석 옵션</div>
    <div class="ol">재무제표 범위</div>
    <div class="rrow">
      <label class="rcd on" id="rd1" onclick="setRd(1)">
        <input type="radio" name="rd" checked>
        <div class="rct">⚡ 연간만</div>
        <div class="rcd2">빠른 조회 · 약 10초</div>
      </label>
      <label class="rcd" id="rd2" onclick="setRd(2)">
        <input type="radio" name="rd">
        <div class="rct">📊 연간 + 분기</div>
        <div class="rcd2">상세 분석 · 약 60초</div>
      </label>
    </div>
    <button class="bgo" id="bgo" style="display:none" onclick="go()">분석 시작 →</button>
  </div>
</div>

<div id="prog" style="display:none"><div class="pc">
  <div class="pt2"><div class="sp"></div><div class="ptl" id="ptl">수집 중...</div></div>
  <div class="pbb"><div class="pb" id="pb"></div></div>
  <div class="sts" id="sts"></div>
</div></div>
</div>

<div class="wrap z" id="res" style="display:none">
  <div class="rh">
    <div><div class="rname" id="rname"></div><div class="rmeta" id="rmeta"></div></div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
      <div style="position:relative;display:inline-block;" id="newsMenuWrap">
        <button class="bnews" onclick="toggleNewsMenu()">📰 뉴스 검색 ▾</button>
        <div id="newsMenu" style="display:none;position:absolute;right:0;top:110%;background:var(--sf2);border:1px solid var(--bd2);border-radius:10px;overflow:hidden;min-width:180px;z-index:50;box-shadow:0 8px 24px rgba(0,0,0,.4);">
          <div class="nmitem" onclick="openNews('naver')">🟢 네이버 뉴스 (최신순)</div>
          <div class="nmitem" onclick="openNews('google')">🔵 구글 뉴스</div>
          <div class="nmitem" onclick="openNews('bigkinds')">📊 빅카인즈</div>
        </div>
      </div>
      <button class="bstock" id="bstock" onclick="openStock()">📈 네이버 증권</button>
      <button class="bdl" id="bdl" onclick="dlExcel()">📥 엑셀 다운로드</button>
    </div>
  </div>
  <div id="ralt"></div>
  <div class="tabs" id="tbar"></div>
  <div id="tpanes"></div>
</div>

<footer><div class="wrap">FinScope · DART Open API · 투자 참고용</div></footer>

<script>
// ── 전역 상태 ──────────────────────────────────────────────
var SEL = null;   // 선택된 기업 {corp_name, corp_code, stock_code}
var QT  = false;  // 분기 여부
var LAST = null;  // 마지막 분석 결과
var DY  = ['2021','2022','2023','2024','2025'];

// ── API 키: 항상 입력창에서 직접 읽기 (localStorage는 편의용) ──
function getKey() {
  // 입력창에 값이 있으면 우선 사용
  var field = document.getElementById('akf');
  if (field && field.value.trim()) return field.value.trim();
  // 없으면 localStorage
  return localStorage.getItem('finscope_key') || '';
}

function saveKey() {
  var v = document.getElementById('akf').value.trim();
  if (!v) { alert('API 키를 입력하세요.'); return; }
  if (v.length < 20 || !/^[a-zA-Z0-9]+$/.test(v)) {
    alert('API 키 형식이 올바르지 않습니다.\nDART API 키는 40자리 영숫자입니다.\n예: 3117cd0d12a46747c12ad1a0c7583581b184ec63');
    return;
  }
  localStorage.setItem('finscope_key', v);
  document.getElementById('ab').style.display = 'none';
  alert('API 키 저장 완료!\n이제 기업을 검색하세요.');
}

function resetKey() {
  localStorage.removeItem('finscope_key');
  document.getElementById('akf').value = '';
  document.getElementById('ab').style.display = 'block';
}

// 페이지 로드 시 저장된 키 복원 (유효한 API키는 32자 이상 영숫자)
(function(){
  var saved = localStorage.getItem('finscope_key');
  if (saved && /^[a-zA-Z0-9]{20,}$/.test(saved.trim())) {
    document.getElementById('akf').value = saved.trim();
    document.getElementById('ab').style.display = 'none';
  } else if (saved) {
    // 잘못된 값이 저장된 경우 자동 삭제
    localStorage.removeItem('finscope_key');
    console.log('[FinScope] 잘못된 API 키 자동 삭제:', saved.substring(0,30));
  }
})();

// ── 검색 ───────────────────────────────────────────────────
function doSearch() {
  var key = getKey();
  var q   = document.getElementById('q').value.trim();

  if (!key) {
    alert('먼저 API 키를 입력하고 저장하세요.\n(황색 배너가 보이지 않으면 우측 상단 🔑 버튼 클릭)');
    document.getElementById('ab').style.display = 'block';
    return;
  }
  if (!q) { alert('기업명 또는 종목코드를 입력하세요.'); return; }

  var rl = document.getElementById('rl');
  rl.style.display = 'block';
  rl.innerHTML = '<div style="padding:13px;text-align:center;color:var(--tx3);font-size:12px">🔍 검색 중...</div>';

  fetch('/api/corps?api_key=' + encodeURIComponent(key) + '&q=' + encodeURIComponent(q))
    .then(function(r){ return r.text(); })
    .then(function(text){
      var d;
      try { d = JSON.parse(text); }
      catch(e) {
        throw new Error('서버 응답 오류(서버가 JSON 대신 오류 페이지를 반환했습니다). 관리자에게 문의하거나 잠시 후 다시 시도하세요.');
      }
      if (d.error) throw new Error(d.error);
      renderList(d);
    })
    .catch(function(e){
      rl.innerHTML = '<div style="padding:13px;color:var(--rd);font-size:12px">⚠ ' + e.message + '</div>';
    });
}

function renderList(corps) {
  var rl = document.getElementById('rl');
  rl.style.display = 'block';
  if (!corps.length) {
    rl.innerHTML = '<div style="padding:13px;color:var(--tx3);font-size:12px;text-align:center">검색 결과 없음</div>';
    return;
  }
  // 데이터 저장
  window._corps = corps;
  rl.innerHTML = corps.map(function(c,i){
    return '<div class="ri" onclick="pick(' + i + ')">' +
           '<div class="rn">' + c.corp_name + '</div>' +
           '<div class="rc2">' + c.stock_code + '</div></div>';
  }).join('');
}

function pick(i) {
  SEL = window._corps[i];
  var items = document.querySelectorAll('.ri');
  for (var j=0; j<items.length; j++) {
    items[j].classList.toggle('sel', j===i);
  }
  document.getElementById('opts').style.display = 'block';
  document.getElementById('bgo').textContent = '「' + SEL.corp_name + '」 분석 시작 →';
  document.getElementById('bgo').style.display = 'block';
  console.log('[FinScope] 선택:', SEL);
}

function setRd(n) {
  document.getElementById('rd1').classList.toggle('on', n===1);
  document.getElementById('rd2').classList.toggle('on', n===2);
  QT = (n===2);
}

// ── 프로그레스 ─────────────────────────────────────────────
var SL = ['기업 목록 캐시 확인','연결재무제표 감지','연간 재무 수집 (별도)','연간 재무 수집 (연결)','분기 데이터 수집','지표 계산 및 렌더링'];

function initProg() {
  document.getElementById('sts').innerHTML = SL.map(function(s,i){
    return '<div class="st" id="s'+i+'"><div class="dt"></div><span>'+s+'</span></div>';
  }).join('');
  document.getElementById('pb').style.width = '3%';
}

function setS(i, st) {
  var e = document.getElementById('s'+i);
  if (!e) return;
  e.className = 'st ' + st;
  if (st==='done') e.querySelector('span').textContent = '✓ ' + SL[i];
  if (st==='act')  document.getElementById('ptl').textContent = SL[i] + '...';
  var done = document.querySelectorAll('.st.done').length;
  document.getElementById('pb').style.width = Math.max(3, Math.round(done/SL.length*100)) + '%';
}

// ── 분석 시작 ──────────────────────────────────────────────
function go() {
  var key = getKey();
  if (!SEL) { alert('기업을 먼저 검색하고 선택하세요.'); return; }
  if (!key) { alert('API 키를 입력하세요.'); document.getElementById('ab').style.display='block'; return; }

  console.log('[FinScope] 분석 시작 corp_code=' + SEL.corp_code + ' key=' + key.substring(0,6) + '...');

  document.getElementById('prog').style.display = 'block';
  document.getElementById('res').style.display  = 'none';
  window.scrollTo({top:0, behavior:'smooth'});
  initProg();
  setS(0,'done');
  document.getElementById('bdl').disabled = true;
  document.getElementById('ptl').textContent = 'DART 데이터 수집 중... (10~20초 소요)';
  setS(1,'act'); setS(2,'act');

  var url = '/api/analyze?api_key=' + encodeURIComponent(key) +
            '&corp_code=' + encodeURIComponent(SEL.corp_code) +
            '&quarterly=' + QT;

  fetch(url)
    .then(function(r){ return r.text(); })
    .then(function(text){
      console.log('[FinScope] 응답 길이:', text.length, '앞 200자:', text.substring(0,200));
      var d;
      try { d = JSON.parse(text); }
      catch(e) { throw new Error('JSON 파싱 오류: ' + text.substring(0,100)); }
      if (d.error) throw new Error('서버 오류: ' + d.error);

      console.log('[FinScope] has_cfs=' + d.has_cfs);
      console.log('[FinScope] ofs_raw[2024]=', d.ofs_raw && d.ofs_raw['2025']);
      console.log('[FinScope] ofs_rat[2025]=', d.ofs_rat && d.ofs_rat['2025']);

      setS(2,'done'); setS(3,'done');
      if (QT) setS(4,'done');
      setS(5,'act');

      LAST = d;
      LAST.corp_name  = SEL.corp_name;
      LAST.stock_code = SEL.stock_code;
      LAST.corp_code  = SEL.corp_code;

      render(LAST);
      setS(5,'done');
      document.getElementById('pb').style.width = '100%';
      document.getElementById('bdl').disabled = false;

      setTimeout(function(){
        document.getElementById('prog').style.display = 'none';
        document.getElementById('res').style.display  = 'block';
        document.getElementById('res').scrollIntoView({behavior:'smooth'});
      }, 500);
    })
    .catch(function(e){
      document.getElementById('ptl').textContent = '⚠ ' + e.message;
      console.error('[FinScope] 오류:', e);
    });
}

// ── 숫자 포맷 ──────────────────────────────────────────────
function fv(v, t) {
  if (v == null || v === undefined) return '<span style="color:var(--tx3)">—</span>';
  var n = Number(v);
  if (isNaN(n)) return '<span style="color:var(--tx3)">—</span>';
  if (t==='백만') {
    var e = Math.round(n/1000000);
    return '<span class="' + (e>=0?'vb':'vn') + '">' + e.toLocaleString('ko') + '</span>';
  }
  if (t==='%') return '<span class="' + (n>0?'vp':n<0?'vn':'vy') + '">' + n.toFixed(2) + '%</span>';
  if (t==='g') {
    var cl = n>0?'vp':n<0?'vn':'';
    return '<span class="'+cl+'">' + (n>0?'↑':'↓') + Math.abs(n).toFixed(1) + '%</span>';
  }
  if (t==='x') return '<span class="' + (n>=1?'vp':n<0?'vn':'vy') + '">' + n.toFixed(2) + 'x</span>';
  return '<span class="vb">' + n.toLocaleString('ko') + '</span>';
}

function gr(c, p) {
  if (c==null || !p) return null;
  return +((c-p)/Math.abs(p)*100).toFixed(2);
}

// ── 렌더링 ─────────────────────────────────────────────────
function render(d) {
  var corp_name = d.corp_name, stock_code = d.stock_code;
  var has_cfs = d.has_cfs;
  var ofs_raw = d.ofs_raw || {}, cfs_raw = d.cfs_raw || {};
  var ofs_rat = d.ofs_rat || {}, cfs_rat = d.cfs_rat || {};

  document.getElementById('rname').textContent = corp_name;
  document.getElementById('rmeta').innerHTML =
    '<span class="tg">' + stock_code + '</span>' +
    '<span class="tg hl">별도</span>' +
    (has_cfs ? '<span class="tg hl">연결</span>' : '') +
    '<span class="tg gr">' + (d.disp_years ? d.disp_years[0]+'~'+d.disp_years[4] : '2021~2025') + '</span>';

  var latest = ofs_raw['2025'] || {};
  var miss = Object.values(latest).filter(function(v){ return v==null; }).length;
  document.getElementById('ralt').innerHTML = miss > 0
    ? '<div class="alt">⚠ 2024년 ' + miss + '개 항목 미조회</div>' : '';

  var tabs = ['📊 종합요약 (별도)', '📋 원본 (별도)'];
  if (has_cfs) { tabs.push('🔗 종합요약 (연결)'); tabs.push('📋 원본 (연결)'); }

  document.getElementById('tbar').innerHTML = tabs.map(function(t,i){
    return '<button class="tab' + (i===0?' on':'') + '" onclick="swTab('+i+')">' + t + '</button>';
  }).join('');
  document.getElementById('tpanes').innerHTML = tabs.map(function(_,i){
    return '<div class="tp' + (i===0?' show':'') + '" id="tp'+i+'"></div>';
  }).join('');

  bldSum(document.getElementById('tp0'), ofs_raw, ofs_rat, '별도');
  bldRaw(document.getElementById('tp1'), ofs_raw, '별도');
  if (has_cfs) {
    bldSum(document.getElementById('tp2'), cfs_raw, cfs_rat, '연결');
    bldRaw(document.getElementById('tp3'), cfs_raw, '연결');
  }
}

function swTab(i) {
  document.querySelectorAll('.tab').forEach(function(t,j){ t.classList.toggle('on', i===j); });
  document.querySelectorAll('.tp').forEach(function(p,j){ p.classList.toggle('show', i===j); });
}

function bldSum(el, raw, rat, lbl) {
  var d = raw['2025'] || {}, r = rat['2025'] || {};

  function kvi(v, t) {
    if (v==null) return {dv:'—', cls:'u'};
    var n = Number(v);
    if (isNaN(n)) return {dv:'—', cls:'u'};
    if (t==='백만') { var e=Math.round(n/1000000); return {dv:e.toLocaleString('ko'), cls:e>=0?'p':'n'}; }
    if (t==='%')  return {dv:n.toFixed(2)+'%', cls:n>0?'p':'n'};
    if (t==='%i') return {dv:n.toFixed(2)+'%', cls:n<100?'p':'n'};
    if (t==='x')  return {dv:n.toFixed(2)+'x', cls:n>=1?'p':'n'};
    return {dv:n.toLocaleString('ko',{maximumFractionDigits:1}), cls:'u'};
  }
  function subHtml(c, p) {
    var g = gr(c, p);
    if (g==null) return '전년比 —';
    var cl = g>0 ? 'color:var(--gr)' : 'color:var(--rd)';
    return '전년比 <span style="'+cl+'">'+(g>0?'▲':'▼')+Math.abs(g).toFixed(1)+'%</span>';
  }

  var kpis = [
    {l:'매출액 (백만원)',    v:d['매출액'],       t:'백만',  s:subHtml(d['매출액'], raw['2024']&&raw['2024']['매출액'])},
    {l:'영업이익 (백만원)',  v:d['영업이익'],     t:'백만',  s:'영업이익률 '+(r['영업이익률(%)']==null?'—':Number(r['영업이익률(%)']).toFixed(1)+'%')},
    {l:'당기순이익 (백만원)',v:d['당기순이익'],   t:'백만',  s:'순이익률 '+(r['순이익률(%)']==null?'—':Number(r['순이익률(%)']).toFixed(1)+'%')},
    {l:'ROE',              v:r['ROE(%)'],        t:'%',   s:'자기자본이익률'},
    {l:'ROA',              v:r['ROA(%)'],        t:'%',   s:'총자산이익률'},
    {l:'유동비율',         v:r['유동비율(%)'],   t:'%',   s:'100% 이상 권장'},
    {l:'부채비율',         v:r['부채비율(%)'],   t:'%i',  s:'낮을수록 안정적'},
    {l:'이자보상배율',     v:r['이자보상배율'],  t:'x',   s:'1.0x 이상 양호'},
  ];

  var h = '<div class="sl">'+lbl+' · 2025년 핵심 지표</div><div class="kg">';
  kpis.forEach(function(k){
    var iv = kvi(k.v, k.t);
    h += '<div class="kc"><div class="kl">'+k.l+'</div>' +
         '<div class="kv '+iv.cls+'">'+iv.dv+'</div>' +
         '<div class="ks">'+k.s+'</div></div>';
  });
  h += '</div>';

  h += '<div class="sl" style="margin-top:24px">'+lbl+' · 5개년 수익성</div>' +
       '<div class="tw"><table><thead><tr><th>지표</th>' +
       DY.map(function(y){ return '<th>'+y+'</th>'; }).join('') +
       '</tr></thead><tbody>';

  var rows = [
    ['매출액 (백만원)',     function(y){ return fv(raw[y]&&raw[y]['매출액'], '백만'); }],
    ['매출 성장률',       function(y){ return fv(gr(raw[y]&&raw[y]['매출액'], raw[String(Number(y)-1)]&&raw[String(Number(y)-1)]['매출액']), 'g'); }],
    ['영업이익 (백만원)',   function(y){ return fv(raw[y]&&raw[y]['영업이익'], '백만'); }],
    ['영업이익률',        function(y){ return fv(rat[y]&&rat[y]['영업이익률(%)'], '%'); }],
    ['당기순이익 (백만원)', function(y){ return fv(raw[y]&&raw[y]['당기순이익'], '백만'); }],
    ['순이익률',          function(y){ return fv(rat[y]&&rat[y]['순이익률(%)'], '%'); }],
    ['ROE',               function(y){ return fv(rat[y]&&rat[y]['ROE(%)'], '%'); }],
    ['ROA',               function(y){ return fv(rat[y]&&rat[y]['ROA(%)'], '%'); }],
  ];
  rows.forEach(function(row){
    h += '<tr><td>'+row[0]+'</td>' + DY.map(function(y){ return '<td>'+row[1](y)+'</td>'; }).join('') + '</tr>';
  });
  h += '</tbody></table></div>';

  h += '<div class="sl" style="margin-top:4px">'+lbl+' · 안정성 · 현금흐름</div>' +
       '<div class="tw"><table><thead><tr><th>지표</th>' +
       DY.map(function(y){ return '<th>'+y+'</th>'; }).join('') +
       '</tr></thead><tbody>';

  var rows2 = [
    ['유동자산 (백만원)',  function(y){ return fv(raw[y]&&raw[y]['유동자산'], '백만'); }],
    ['유동부채 (백만원)',  function(y){ return fv(raw[y]&&raw[y]['유동부채'], '백만'); }],
    ['유동비율',         function(y){ return fv(rat[y]&&rat[y]['유동비율(%)'], '%'); }],
    ['부채비율',         function(y){ return fv(rat[y]&&rat[y]['부채비율(%)'], '%'); }],
    ['이자보상배율',     function(y){ return fv(rat[y]&&rat[y]['이자보상배율'], 'x'); }],
    ['영업CF (백만원)',    function(y){ return fv(raw[y]&&raw[y]['영업활동현금흐름'], '백만'); }],
    ['투자CF (백만원)',    function(y){ return fv(raw[y]&&raw[y]['투자활동현금흐름'], '백만'); }],
    ['재무CF (백만원)',    function(y){ return fv(raw[y]&&raw[y]['재무활동현금흐름'], '백만'); }],
  ];
  rows2.forEach(function(row){
    h += '<tr><td>'+row[0]+'</td>' + DY.map(function(y){ return '<td>'+row[1](y)+'</td>'; }).join('') + '</tr>';
  });
  h += '</tbody></table></div>';
  el.innerHTML = h;
}

function bldRaw(el, raw, lbl) {
  var h = '<div class="sl">'+lbl+' · 재무제표 원본 (단위: 원)</div>' +
          '<div class="tw"><table><thead><tr><th>계정과목</th>' +
          DY.map(function(y){ return '<th>'+y+'</th>'; }).join('') +
          '</tr></thead><tbody>';
  var secs = [
    ['재무상태표', ['유동자산','유동부채','자산총계','부채총계','자본총계']],
    ['손익계산서', ['매출액','영업이익','당기순이익','금융원가']],
    ['현금흐름표', ['영업활동현금흐름','투자활동현금흐름','재무활동현금흐름']],
  ];
  secs.forEach(function(sec){
    h += '<tr><td class="vs" colspan="'+(DY.length+1)+'">▶ '+sec[0]+'</td></tr>';
    sec[1].forEach(function(k){
      h += '<tr><td>'+k+'</td>' + DY.map(function(y){ return '<td>'+fv(raw[y]&&raw[y][k],null)+'</td>'; }).join('') + '</tr>';
    });
  });
  h += '</tbody></table></div>';
  el.innerHTML = h;
}

// ── 네이버 증권 바로가기 ──────────────────────────────────
function openStock() {
  if (!LAST) return;
  var url = 'https://m.stock.naver.com/domestic/stock/' + LAST.stock_code + '/total';
  window.open(url, '_blank');
}

// ── 뉴스 메뉴 토글 ────────────────────────────────────────
function toggleNewsMenu() {
  var m = document.getElementById('newsMenu');
  m.style.display = m.style.display === 'none' ? 'block' : 'none';
}
// 외부 클릭 시 메뉴 닫기
document.addEventListener('click', function(e) {
  var wrap = document.getElementById('newsMenuWrap');
  if (wrap && !wrap.contains(e.target)) {
    var m = document.getElementById('newsMenu');
    if (m) m.style.display = 'none';
  }
});

// ── 뉴스 검색 바로가기 ────────────────────────────────────
function openNews(site) {
  if (!LAST) return;
  var name = LAST.corp_name;
  var url;
  if (site === 'naver') {
    // 네이버 뉴스 검색 - 최신순, 1개월
    url = 'https://search.naver.com/search.naver?where=news&query='
        + encodeURIComponent(name)
        + '&sm=tab_opt&sort=1&photo=0&field=0&pd=4&ds=&de=&docid=&related=0&mynews=0&office_type=0&office_section_code=0&news_office_checked=&nso=so:dd,p:1m,a:all&start=1';
  } else if (site === 'google') {
    // 구글 뉴스 검색
    url = 'https://news.google.com/search?q='
        + encodeURIComponent(name)
        + '&hl=ko&gl=KR&ceid=KR:ko';
  } else {
    // 빅카인즈 - 검색어를 입력창에 자동 입력하는 방식 (새창 열기 + 안내)
    url = 'https://www.bigkinds.or.kr/v2/news/index.do';
    var win = window.open(url, '_blank');
    // 빅카인즈는 SPA라 URL로 검색어 전달 불가 → 클립보드에 복사 후 안내
    if (navigator.clipboard) {
      navigator.clipboard.writeText(name).then(function() {
        setTimeout(function(){
          alert('빅카인즈가 열렸습니다.\n검색창에 Ctrl+V 로 붙여넣기 하세요.\n(클립보드에 "' + name + '" 복사됨)');
        }, 800);
      });
    }
    return;
  }
  window.open(url, '_blank');
}

// ── 엑셀 다운로드 ──────────────────────────────────────────
function dlExcel() {
  var key = getKey();
  if (!LAST || !key) return;
  var btn = document.getElementById('bdl');
  btn.textContent = '⏳ 생성 중...';
  btn.disabled = true;
  var url = '/api/excel?api_key=' + encodeURIComponent(key) +
            '&corp_code=' + encodeURIComponent(LAST.corp_code) +
            '&corp_name=' + encodeURIComponent(LAST.corp_name) +
            '&quarterly=' + QT;
  var a = document.createElement('a');
  a.href = url; a.download = '';
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(function(){ btn.textContent='📥 엑셀 다운로드'; btn.disabled=false; }, 6000);
}
</script>
</body>
</html>"""

# ═══════════════════════════════════════════════════════════
# JSON 직렬화 헬퍼 (NaN/Inf → None 변환)
# ═══════════════════════════════════════════════════════════
import math

def safe_json(obj):
    """재귀적으로 NaN/Inf를 None으로 변환"""
    if isinstance(obj, float):
        if math.isnan(obj) or math.isinf(obj):
            return None
        return obj
    if isinstance(obj, dict):
        return {k: safe_json(v) for k, v in obj.items()}
    if isinstance(obj, list):
        return [safe_json(v) for v in obj]
    return obj

# ═══════════════════════════════════════════════════════════
# Flask 앱
# ═══════════════════════════════════════════════════════════
app = Flask(__name__)
app.config["JSON_AS_ASCII"] = False   # 한글 깨짐 방지

# ── 전역 예외 처리: 어떤 에러든 HTML이 아니라 JSON으로 응답 ──
@app.errorhandler(Exception)
def handle_any_exception(e):
    import traceback; traceback.print_exc()
    code = getattr(e, "code", 500)
    if not isinstance(code, int):
        code = 500
    msg = getattr(e, "description", None) or str(e) or "알 수 없는 서버 오류"
    return app.response_class(
        json.dumps({"error": msg}, ensure_ascii=False),
        mimetype="application/json"
    ), code

@app.route("/")
def index():
    return Response(HTML, mimetype="text/html; charset=utf-8")

@app.route("/api/corps")
def api_corps():
    api_key = request.args.get("api_key","")
    q       = request.args.get("q","").strip()
    if not api_key: return jsonify({"error":"API 키 없음"}), 400
    try:
        corp_list = get_corp_list(api_key)
        if q.isdigit() and len(q)==6:
            qz = q.zfill(6)
            res = [c for c in corp_list if c["stock_code_str"] == qz]
        else:
            res = [c for c in corp_list if q in c["corp_name"]][:10]
        # corp_code를 반드시 문자열 8자리로 강제 변환
        records = []
        for row in res:
            records.append({
                "corp_name":  str(row["corp_name"]).strip(),
                "corp_code":  str(row["corp_code"]).strip().zfill(8),
                "stock_code": str(row["stock_code_str"]).strip().zfill(6),
            })
        print(f"[검색] q={q!r} -> {len(records)}건", flush=True)
        if records: print(f"  첫번째: {records[0]}", flush=True)
        return app.response_class(
            json.dumps(records, ensure_ascii=False),
            mimetype="application/json"
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500

# ── 디버그: 실제 DART 응답 원본 확인용 ─────────────────────
@app.route("/api/debug")
def api_debug():
    """브라우저에서 /api/debug?api_key=...&corp_code=... 로 접속하면
       실제 DART 응답 첫 5개 항목을 JSON으로 반환"""
    api_key   = request.args.get("api_key","")
    corp_code = request.args.get("corp_code","")
    year      = request.args.get("year", str(BASE_YEAR))
    fs_div    = request.args.get("fs_div","OFS")
    if not api_key or not corp_code:
        return jsonify({"error":"api_key와 corp_code 파라미터 필요"}), 400
    try:
        stmts = dart_fetch(api_key, corp_code, year, "11011", fs_div)
        if not stmts:
            return jsonify({"error": f"DART 응답 없음 (status != 000). year={year}, fs_div={fs_div}"})

        # sj_div 종류별 첫 항목 수집
        seen = {}
        for item in stmts:
            sj = item.get("sj_div","")
            if sj not in seen:
                seen[sj] = item
        
        # 전체 매출액/영업이익 항목 찾기
        target_items = []
        for item in stmts:
            anm = item.get("account_nm","")
            if any(kw in anm for kw in ["매출","영업이익","당기순이익","자산총계","자본총계","영업활동"]):
                target_items.append({
                    "sj_div": item.get("sj_div"),
                    "account_id": item.get("account_id"),
                    "account_nm": item.get("account_nm"),
                    "thstrm_amount": item.get("thstrm_amount"),
                    "frmtrm_amount": item.get("frmtrm_amount"),
                })
                if len(target_items) >= 20:
                    break

        return app.response_class(
            json.dumps({
                "total_items": len(stmts),
                "sj_div_samples": {k: {
                    "sj_div": v.get("sj_div"),
                    "account_id": v.get("account_id"),
                    "account_nm": v.get("account_nm"),
                    "thstrm_amount": v.get("thstrm_amount"),
                } for k,v in seen.items()},
                "key_items": target_items,
            }, ensure_ascii=False, indent=2),
            mimetype="application/json"
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e), "traceback": traceback.format_exc()}), 500

@app.route("/api/analyze")
def api_analyze():
    api_key   = request.args.get("api_key","")
    corp_code = request.args.get("corp_code","")
    quarterly = request.args.get("quarterly","false")=="true"
    if not api_key or not corp_code:
        return jsonify({"error":"파라미터 부족"}), 400
    try:
        print(f"\n[분석 시작] corp_code={corp_code}", flush=True)

        # 연결재무제표 확인
        cfs_test = dart_fetch(api_key, corp_code, str(BASE_YEAR), "11011", "CFS")
        has_cfs  = bool(cfs_test)
        print(f"  연결재무제표: {'있음' if has_cfs else '없음'}", flush=True)

        # 별도 연간
        ofs_raw = collect_annual(api_key, corp_code, "OFS")
        # 파싱 결과 콘솔 출력 (디버그)
        for yr in DISP_YEARS:
            d = ofs_raw.get(yr, {})
            print(f"  [별도 {yr}] 매출={d.get('매출액')}, 영업이익={d.get('영업이익')}, 자산={d.get('자산총계')}", flush=True)

        # 연결 연간
        cfs_raw = collect_annual(api_key, corp_code, "CFS") if has_cfs else None

        # 지표 계산 - ALL_YEARS 기준
        ofs_rat = {yr: calc_ratios(ofs_raw[yr]) for yr in ALL_YEARS}
        cfs_rat = {yr: calc_ratios(cfs_raw[yr]) for yr in ALL_YEARS} if has_cfs else {}

        result = {
            "has_cfs": has_cfs,
            "disp_years": DISP_YEARS,
            "ofs_raw": {yr: ofs_raw[yr] for yr in ALL_YEARS},
            "cfs_raw": {yr: cfs_raw[yr] for yr in ALL_YEARS} if has_cfs else None,
            "ofs_rat": {yr: ofs_rat[yr] for yr in ALL_YEARS},
            "cfs_rat": {yr: cfs_rat[yr] for yr in ALL_YEARS} if has_cfs else None,
        }

        if quarterly:
            print("  [분기 수집 중...]", flush=True)
            result["ofs_qdata"] = collect_quarterly(api_key, corp_code, ofs_raw, "OFS")
            if has_cfs:
                result["cfs_qdata"] = collect_quarterly(api_key, corp_code, cfs_raw, "CFS")

        print("[분석 완료]", flush=True)
        # safe_json으로 NaN/Inf 제거 후 직렬화
        return app.response_class(
            json.dumps(safe_json(result), ensure_ascii=False),
            mimetype="application/json"
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return app.response_class(
            json.dumps({"error": str(e)}, ensure_ascii=False),
            mimetype="application/json"
        ), 500

@app.route("/api/excel")
def api_excel():
    api_key   = request.args.get("api_key","")
    corp_code = request.args.get("corp_code","")
    corp_name = request.args.get("corp_name","기업")
    quarterly = request.args.get("quarterly","false")=="true"
    if not api_key or not corp_code:
        return jsonify({"error":"파라미터 부족"}), 400
    try:
        has_cfs   = bool(dart_fetch(api_key, corp_code, str(BASE_YEAR), "11011", "CFS"))
        ofs_raw   = collect_annual(api_key, corp_code, "OFS")
        cfs_raw   = collect_annual(api_key, corp_code, "CFS") if has_cfs else None
        ofs_rat   = {yr: calc_ratios(ofs_raw[yr]) for yr in ALL_YEARS}
        cfs_rat   = {yr: calc_ratios(cfs_raw[yr]) for yr in ALL_YEARS} if has_cfs else {}
        ofs_qdata = cfs_qdata = None
        if quarterly:
            ofs_qdata = collect_quarterly(api_key, corp_code, ofs_raw, "OFS")
            if has_cfs:
                cfs_qdata = collect_quarterly(api_key, corp_code, cfs_raw, "CFS")
        buf = build_excel(corp_name, ofs_raw, ofs_rat, cfs_raw, cfs_rat,
                          has_cfs, ofs_qdata, cfs_qdata)
        return send_file(buf, as_attachment=True,
                         download_name=f"{corp_name}_{DISP_YEARS[0]}_{DISP_YEARS[-1]}_재무분석.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500

# ═══════════════════════════════════════════════════════════
# 실행
# ═══════════════════════════════════════════════════════════
if __name__ == "__main__":
    print("\n" + "="*46)
    print("  FinScope  DART 재무분석 앱")
    print("="*46)
    if IS_HOSTED:
        # 배포 환경 (Render 등): 외부 접속 허용, 브라우저 자동 실행 생략
        print(f"  🌐  0.0.0.0:{PORT} (배포 환경에서 실행 중)")
        print("="*46 + "\n")
        app.run(host="0.0.0.0", port=PORT, debug=False)
    else:
        # 로컬 실행: 기존과 동일하게 자동으로 브라우저 오픈
        print(f"  🌐  http://localhost:{PORT}")
        print("  종료: 이 창에서 Ctrl+C")
        print("="*46 + "\n")
        threading.Thread(
            target=lambda: (time.sleep(1.2), webbrowser.open(f"http://localhost:{PORT}")),
            daemon=True
        ).start()
        app.run(host="127.0.0.1", port=PORT, debug=False)
