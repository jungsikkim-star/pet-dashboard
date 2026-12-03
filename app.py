"""플랫폼사업부 통합 현황 대시보드

데일리 업데이트 엑셀(dailyupdate) 한 파일만 올리면
  1) 매출 · 쿠팡 PO : 상품군별 목표 달성 카드, 상품군/채널별 월 매출표, 납품 예정
  2) 재고 · 결품 : 쿠팡 VF 재고, 소진 예상일, 납품 데드라인, SKU 상세
  3) 데이터 설정 · 점검 : 상품군 목표, 재고 계산 설정, 데이터 이상 확인
을 보여 줍니다.

읽는 시트: RAW_매입, RAW_출고(벤플), SKU별 재고 현황(쿠팡), 요약(목표매출 행), 상품군목표(선택)
"""

import io
import re
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="플랫폼사업부 통합 현황", page_icon="📊", layout="wide")

# ─────────────────────────────────────────────
# 설정
# ─────────────────────────────────────────────
BUY_SHEET = "RAW_매입"
OUT_SHEET = "RAW_출고(벤플)"
STOCK_SHEET = "SKU별 재고 현황(쿠팡)"
SUMMARY_SHEET = "요약"
GROUP_TARGET_SHEET = "상품군목표"  # 선택: 월 | 상품군 | 목표(원)
STOCK_IN_SHEET = "재고입고관리"  # 통합: 분류 | 품목 | 구분(현재고/입고예정) | 날짜 | 수량 | 단위 | 비고
RAW_SHEET = STOCK_IN_SHEET  # 화면 문구용 (예전 '모래원재료' 시트도 계속 읽음)
RAW_SHEET_NAMES = ["모래원재료", "원재료"]  # 이 이름 중 먼저 찾은 시트를 읽음
RAW_MATS = ["볼", "파쇄"]
TOFU_SHEET_NAMES = ["두부모래재고", "두부재고"]  # 선택: 품목 | 구분(현재고/입고예정) | 날짜 | 수량(박스) | 비고
TOFU_FLAVORS = ["오리지널", "라벤더", "녹차", "복숭아", "베이비", "숯"]


def flavor_of(name):
    for f in TOFU_FLAVORS:
        if f in str(name):
            return f
    return None

TYPE_ORDER = ["볼", "파쇄", "두부", "마이티펫", "장작", "필름", "리빙용품", "기저귀", "필터", "트리"]
# 쿠팡 납품 리드타임(일) 기본값: 쿠팡 PO를 받고 VF에 입고되기까지. 사이드바에서 바꿀 수 있음
DEFAULT_LEAD = {t: 5 for t in TYPE_ORDER}
TODAY = datetime.now(ZoneInfo("Asia/Seoul")).date()


def norm(s) -> str:
    return re.sub(r"\s+", "", str(s)).lower()


def type_key(t) -> int:
    return TYPE_ORDER.index(t) if t in TYPE_ORDER else len(TYPE_ORDER)


def sort_types(types):
    return sorted([t for t in types if pd.notna(t)], key=type_key)


def won_m(x) -> str:
    """원 → 백만원 문자열"""
    if x is None or pd.isna(x):
        return "-"
    return f"{x / 1e6:,.1f}백만"


def pct(x) -> str:
    if x is None or pd.isna(x) or np.isinf(x):
        return "-"
    return f"{x * 100:+.1f}%"


# ─────────────────────────────────────────────
# 엑셀 읽기
# ─────────────────────────────────────────────
def parse_stock(xls: pd.ExcelFile):
    """SKU별 재고 현황(쿠팡) 시트 → (DataFrame, 현재고 기준일)"""
    if STOCK_SHEET not in xls.sheet_names:
        return None, None
    raw = pd.read_excel(xls, STOCK_SHEET, header=None)

    h = None
    for i in range(min(20, len(raw))):
        vals = [str(v).strip().lower() for v in raw.iloc[i].tolist()]
        if "sku id" in vals:
            h = i
            break
    if h is None:
        return None, None

    hdr = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[h].tolist()]
    low = [x.lower() for x in hdr]
    start = low.index("sku id")
    end = low.index("sku id", start + 1) if "sku id" in low[start + 1:] else len(hdr)

    def find(pred):
        for j in range(start, end):
            if pred(hdr[j]):
                return j
        return None

    c_name = find(lambda x: x == "품명")
    c_type = find(lambda x: x == "유형")
    c_cur = find(lambda x: x.startswith("현재고"))
    c_in = find(lambda x: x == "입고예정")
    c_a = find(lambda x: x.replace(" ", "") == "매입재고(a)" and x == "매입재고(a)")
    c_b = find(lambda x: x.startswith("일평균"))
    c_days = find(lambda x: x.startswith("출고 가능") or x.startswith("출고가능"))
    if None in (c_name, c_type, c_cur):
        return None, None

    # 기준일: '현재고(11/17)' 의 날짜, 연도는 시트 안의 날짜 셀에서
    year = TODAY.year
    for i in range(h):
        for v in raw.iloc[i].tolist():
            if isinstance(v, (datetime, pd.Timestamp)):
                year = v.year
    m = re.search(r"(\d{1,2})\s*/\s*(\d{1,2})", hdr[c_cur])
    stock_date = pd.Timestamp(year, int(m.group(1)), int(m.group(2))) if m else pd.Timestamp(TODAY)

    body = raw.iloc[h + 1:]
    df = pd.DataFrame({
        "sku id": pd.to_numeric(body.iloc[:, start], errors="coerce"),
        "품명": body.iloc[:, c_name].astype("string").str.strip(),
        "유형": body.iloc[:, c_type].astype("string").str.strip(),
        "현재고": pd.to_numeric(body.iloc[:, c_cur], errors="coerce"),
        "입고예정": pd.to_numeric(body.iloc[:, c_in], errors="coerce") if c_in is not None else 0,
        "매입재고(a)": pd.to_numeric(body.iloc[:, c_a], errors="coerce") if c_a is not None else np.nan,
        "일평균(b)": pd.to_numeric(body.iloc[:, c_b], errors="coerce") if c_b is not None else np.nan,
        "출고가능일수": pd.to_numeric(body.iloc[:, c_days], errors="coerce") if c_days is not None else np.nan,
    })
    df = df[df["sku id"].notna()].copy()
    df["sku id"] = df["sku id"].astype("int64")
    df[["현재고", "입고예정"]] = df[["현재고", "입고예정"]].fillna(0)
    return df.reset_index(drop=True), stock_date


def parse_weekly_out(xls: pd.ExcelFile):
    """SKU별 재고 현황(쿠팡) 시트 오른쪽 '○월 주차별 출고 현황' 블록 → (제목, DataFrame)"""
    if STOCK_SHEET not in xls.sheet_names:
        return None, None
    raw = pd.read_excel(xls, STOCK_SHEET, header=None)
    for i in range(min(20, len(raw))):
        low = [str(v).strip().lower() for v in raw.iloc[i].tolist()]
        idx = [j for j, v in enumerate(low) if v == "sku id"]
        if len(idx) >= 2:
            j0 = idx[1]
            hdr = [str(v).strip() for v in raw.iloc[i, j0:].tolist()]
            cols = {h: j0 + k for k, h in enumerate(hdr) if h and h != "nan"}
            title = None
            for k in range(i):
                for v in raw.iloc[k, j0:j0 + 4].tolist():
                    if isinstance(v, str) and "출고" in v:
                        title = v.strip()
            wk = [h for h in hdr if re.match(r"^\d+주차", h)]
            body = raw.iloc[i + 1:]
            df = pd.DataFrame({"품명": body.iloc[:, cols.get("품명")], "유형": body.iloc[:, cols.get("유형")]})
            if "합계" in cols:
                df["합계"] = pd.to_numeric(body.iloc[:, cols["합계"]], errors="coerce")
            for w in wk:
                df[w] = pd.to_numeric(body.iloc[:, cols[w]], errors="coerce")
            df = df[df["품명"].notna()].reset_index(drop=True)
            return title, df
    return None, None


def parse_note(xls: pd.ExcelFile):
    """요약 시트의 '- 특이사항: …' 문구"""
    if SUMMARY_SHEET not in xls.sheet_names:
        return None
    raw = pd.read_excel(xls, SUMMARY_SHEET, header=None, nrows=30)
    for v in raw.values.ravel():
        if isinstance(v, str) and "특이사항" in v:
            return v.split(":", 1)[1].strip() if ":" in v else v.strip()
    return None


def parse_schedule(xls: pd.ExcelFile):
    """입고스케줄 시트 → (업데이트 문구, DataFrame). 병합된 구분·품명·현재고는 아래로 채움"""
    name = next((n for n in xls.sheet_names if n.replace(" ", "") == "입고스케줄"), None)
    if name is None:
        return None, None
    raw = pd.read_excel(xls, name, header=None)
    upd = None
    for v in raw.iloc[:3].values.ravel():
        if isinstance(v, str) and "업데이트" in v:
            upd = v.strip("() ")
    for i in range(min(10, len(raw))):
        row = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[i].tolist()]
        if "구분" in row and "품명" in row:
            sub = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[i + 1].tolist()] if i + 1 < len(raw) else []
            names = []
            for j, h in enumerate(row):
                hh = sub[j] if j < len(sub) and sub[j] else h
                names.append(hh)
            start = i + 2 if any(sub) else i + 1
            body = raw.iloc[start:].copy()
            body.columns = [n if n else f"_{j}" for j, n in enumerate(names)]
            keep = [c for c in ["구분", "품명", "현재고", "발주일", "발주수량", "입항일", "입고일", "상태/비고", "예상 합계"]
                    if c in body.columns]
            df = body[keep].copy()
            df = df.dropna(how="all")
            new_item = df["품명"].notna()
            df["구분"] = df["구분"].ffill()
            grp = new_item.cumsum()
            for c in ("품명", "현재고", "예상 합계"):
                if c in df.columns:
                    df[c] = df.groupby(grp)[c].transform(lambda x: x.ffill())
            df["_첫줄"] = new_item.values
            for c in df.columns:
                if df[c].dtype == object:
                    df[c] = df[c].map(lambda v: v.replace("\n", " / ") if isinstance(v, str) else v)
            return upd, df.reset_index(drop=True)
    return upd, None


def parse_actual_stock_block(xls: pd.ExcelFile):
    """sku별 실재고량 시트의 가장 최근 월 블록 → DataFrame(품명, 유형, 날짜 열들)"""
    name = next((n for n in xls.sheet_names if n.replace(" ", "").startswith("sku별실재고량")), None)
    if name is None:
        return None
    raw = pd.read_excel(xls, name, header=None)
    heads = [i for i in range(len(raw)) if str(raw.iat[i, 1]).strip().lower() == "sku id"]
    if not heads:
        return None
    h = heads[-1]
    cols = {}
    for j in range(4, raw.shape[1]):
        v = raw.iat[h, j]
        if pd.isna(v):
            continue
        t = (str(int(v)) if isinstance(v, (int, float, np.integer, np.floating)) else str(v).strip()).zfill(4)
        if re.fullmatch(r"\d{4}", t) and 1 <= int(t[:2]) <= 12:
            cols[j] = f"{int(t[:2])}/{int(t[2:])}"
    rows = []
    for i in range(h + 1, len(raw)):
        nm = raw.iat[i, 2]
        if pd.isna(nm) or str(raw.iat[i, 1]).strip().lower() == "sku id":
            break
        r = {"구분": "원재료" if str(raw.iat[i, 1]).strip() == "원재료" else "", "품명": str(nm).strip(),
             "유형": raw.iat[i, 3]}
        for j, lab in cols.items():
            r[lab] = pd.to_numeric(raw.iat[i, j], errors="coerce")
        rows.append(r)
    return pd.DataFrame(rows)


def parse_summary(xls: pd.ExcelFile, fallback_year: int):
    """요약 시트의 '목표매출', '전년(YYYY)' 행 → {(연, 월): 금액}"""
    target, prior = {}, {}
    if SUMMARY_SHEET not in xls.sheet_names:
        return target, prior
    raw = pd.read_excel(xls, SUMMARY_SHEET, header=None)

    def month_cols(i):
        cols = {}
        for j, v in enumerate(raw.iloc[i].tolist()):
            mm = re.match(r"^\s*(\d{1,2})\s*월", str(v))
            if mm:
                cols[j] = int(mm.group(1))
        return cols

    for i in range(len(raw)):
        row = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[i].tolist()]
        if "목표매출" not in row:
            continue
        # 바로 위쪽에서 월 머리글 행 찾기
        cols = {}
        for k in range(i - 1, max(-1, i - 4), -1):
            cols = month_cols(k)
            if len(cols) >= 6:
                break
        if not cols:
            continue
        # 전년 행 / 연도
        year = fallback_year
        prior_row = None
        for k in range(i + 1, min(len(raw), i + 6)):
            rr = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[k].tolist()]
            for cell in rr:
                py = re.match(r"^전년\s*\((\d{4})\)", cell)
                if py:
                    year = int(py.group(1)) + 1
                    prior_row = k
        for j, mth in cols.items():
            v = pd.to_numeric(raw.iat[i, j], errors="coerce")
            if pd.notna(v):
                target[(year, mth)] = float(v)
            if prior_row is not None:
                pv = pd.to_numeric(raw.iat[prior_row, j], errors="coerce")
                if pd.notna(pv):
                    prior[(year - 1, mth)] = float(pv)
        break
    return target, prior


def to_month(v):
    """셀 값 → 'YYYY-MM' (날짜 셀, '2026-11', '2026.11', '2026년 11월' 모두 허용)"""
    if isinstance(v, (datetime, pd.Timestamp)):
        return str(pd.Period(v, "M"))
    m = re.match(r"^\s*(\d{4})\s*[-./년]\s*(\d{1,2})", str(v))
    return f"{int(m.group(1))}-{int(m.group(2)):02d}" if m else None


def parse_group_target(raw: pd.DataFrame) -> dict:
    """상품군목표 시트 → {('YYYY-MM', 행 이름): 목표금액}"""
    res = {}
    top = min(10, len(raw))
    # 세로형: 머리글에 월 / 상품군 / 목표
    for i in range(top):
        row = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[i].tolist()]
        if {"월", "상품군", "목표"} <= set(row):
            cm, cg, cv = row.index("월"), row.index("상품군"), row.index("목표")
            for k in range(i + 1, len(raw)):
                per, lab = to_month(raw.iat[k, cm]), raw.iat[k, cg]
                v = pd.to_numeric(raw.iat[k, cv], errors="coerce")
                if per and pd.notna(lab) and pd.notna(v):
                    key = (per, str(lab).strip())
                    res[key] = res.get(key, 0) + float(v)
            return res
    # 가로형: 머리글 행에 월이 가로로, 왼쪽 칸들이 상품군 이름
    for i in range(top):
        cols = {j: to_month(v) for j, v in enumerate(raw.iloc[i].tolist()) if pd.notna(v) and to_month(v)}
        if not cols:
            continue
        first = min(cols)
        for k in range(i + 1, len(raw)):
            parts = [str(raw.iat[k, j]).strip() for j in range(first) if pd.notna(raw.iat[k, j])]
            lab = " ".join(p for p in parts if p)
            if not lab:
                continue
            for j, per in cols.items():
                v = pd.to_numeric(raw.iat[k, j], errors="coerce")
                if pd.notna(v):
                    res[(per, lab)] = res.get((per, lab), 0) + float(v)
        break
    return res


def parse_raw_sheet(xls: pd.ExcelFile):
    """원재료 시트 → DataFrame(원재료, 구분, 날짜, 수량(톤), 비고). 없으면 None"""
    name = next((n for n in RAW_SHEET_NAMES if n in xls.sheet_names), None)
    if name is None:
        return None
    raw = pd.read_excel(xls, name, header=None)
    for i in range(min(10, len(raw))):
        row = [str(v).strip() if pd.notna(v) else "" for v in raw.iloc[i].tolist()]
        if "원재료" in row and "구분" in row:
            def col(*names):
                for n in names:
                    for j, h in enumerate(row):
                        if h.replace(" ", "").startswith(n):
                            return j
                return None
            cm, cg, cd, cq = col("원재료"), col("구분"), col("날짜", "입고예정일", "일자"), col("수량", "톤")
            cb, co = col("비고"), col("발주일")
            if None in (cm, cg, cq):
                return None
            body = raw.iloc[i + 1:]
            df = pd.DataFrame({
                "원재료": body.iloc[:, cm].astype("string").str.strip(),
                "구분": body.iloc[:, cg].astype("string").str.strip(),
                "날짜": pd.to_datetime(body.iloc[:, cd], errors="coerce") if cd is not None else pd.NaT,
                "수량(톤)": pd.to_numeric(body.iloc[:, cq], errors="coerce"),
                "비고": body.iloc[:, cb].astype("string") if cb is not None else "",
            })
            if co is not None:  # 입고일이 비어 있고 발주일만 있으면 비고에 남겨 둠
                od = pd.to_datetime(body.iloc[:, co], errors="coerce")
                df["발주일"] = od.values
            df["원재료"] = df["원재료"].str.replace("벤토나이트", "").str.replace("_", "").str.replace("모래", "").str.strip()
            df.loc[df["원재료"].str.contains("볼", na=False), "원재료"] = "볼"
            df.loc[df["원재료"].str.contains("파쇄", na=False), "원재료"] = "파쇄"
            df["구분"] = df["구분"].map(norm_kind)
            return df[df["원재료"].isin(RAW_MATS) & df["수량(톤)"].notna()].reset_index(drop=True)
    return None


def norm_kind(v):
    """구분 칸 → 현재고 / 발주완료 / 입고예정 / 입고완료"""
    t = str(v).replace(" ", "") if pd.notna(v) else ""
    if "현재" in t:
        return "현재고"
    if "완료" in t and "입고" in t:
        return "입고완료"
    if "발주" in t:
        return "발주완료"
    if "입고" in t or "예정" in t:
        return "입고예정"
    return t


ORDER_SHEET = "발주입고관리"   # 분류 | 품목 | 발주일 | 수량 | 단위 | 입고예정일 | 입고일 | 상태 | 비고
CURSTOCK_SHEET = "현재고관리"  # 분류 | 품목 | 기준일 | 수량 | 단위 | 비고


def _norm_cols(df):
    df.columns = [str(c).strip().replace(" ", "") for c in df.columns]
    return df


def parse_order_sheets(xls: pd.ExcelFile):
    """새 양식(발주입고관리 + 현재고관리) → (원재료, 두부, 마이티펫, 시트이름). 없으면 None"""
    if ORDER_SHEET not in xls.sheet_names:
        return None
    od = _norm_cols(pd.read_excel(xls, ORDER_SHEET))
    need = {"분류", "품목", "발주일", "수량"}
    if not need <= set(od.columns):
        return None
    for c in ("입고예정일", "입고일"):
        if c not in od.columns:
            od[c] = pd.NaT
    if "비고" not in od.columns:
        od["비고"] = ""
    od = od[od["품목"].notna() & od["분류"].notna()].copy()
    for c in ("분류", "품목"):
        od[c] = od[c].astype(str).str.strip()
    od["발주일"] = pd.to_datetime(od["발주일"], errors="coerce")
    od["입고예정일"] = pd.to_datetime(od["입고예정일"], errors="coerce")
    od["입고일"] = pd.to_datetime(od["입고일"], errors="coerce")
    od["수량"] = pd.to_numeric(od["수량"], errors="coerce")
    od["비고"] = od["비고"].fillna("").astype(str)
    od = od[od["수량"].notna()]
    open_od = od[od["입고일"].isna()]  # 입고일이 빈 발주만 '입고예정'

    cs = pd.DataFrame(columns=["분류", "품목", "기준일", "수량", "비고"])
    if CURSTOCK_SHEET in xls.sheet_names:
        cs = _norm_cols(pd.read_excel(xls, CURSTOCK_SHEET))
        if {"분류", "품목", "기준일", "수량"} <= set(cs.columns):
            cs = cs[cs["품목"].notna()].copy()
            cs["분류"] = cs["분류"].astype(str).str.strip()
            cs["품목"] = cs["품목"].astype(str).str.strip()
            cs["기준일"] = pd.to_datetime(cs["기준일"], errors="coerce")
            cs["수량"] = pd.to_numeric(cs["수량"], errors="coerce")
            cs["비고"] = cs["비고"].fillna("").astype(str) if "비고" in cs.columns else ""
            cs = cs[cs["수량"].notna()]

    def mat_of(x):
        return "볼" if "볼" in x else ("파쇄" if "파쇄" in x else None)

    def build(kind, key_fn, key_col, qty_col):
        a = cs[cs["분류"].str.contains(kind, na=False)]
        b = open_od[open_od["분류"].str.contains(kind, na=False)]
        rows = [{key_col: key_fn(r["품목"]), "품목": r["품목"], "구분": "현재고", "발주일": pd.NaT,
                 "날짜": r["기준일"], qty_col: r["수량"], "비고": r["비고"]} for _, r in a.iterrows()]
        rows += [{key_col: key_fn(r["품목"]), "품목": r["품목"], "구분": "입고예정", "발주일": r["발주일"],
                  "날짜": r["입고예정일"], qty_col: r["수량"], "비고": r["비고"]} for _, r in b.iterrows()]
        df = pd.DataFrame(rows, columns=[key_col, "품목", "구분", "발주일", "날짜", qty_col, "비고"])
        return df[df[key_col].notna()].reset_index(drop=True)

    rm = build("원재료", mat_of, "원재료", "수량(톤)")
    tf = build("두부", flavor_of, "맛", "수량(박스)")
    tf = tf[~tf["품목"].str.contains("마이티펫", na=False)].reset_index(drop=True)
    mp_o = od[od["분류"].str.contains("마이티펫", na=False)]
    mp = pd.DataFrame({
        "분류": mp_o["분류"], "품목": mp_o["품목"],
        "구분": np.where(mp_o["입고일"].isna(), "입고예정", "입고완료"),
        "날짜": mp_o["입고예정일"].fillna(mp_o["발주일"] + pd.Timedelta(days=40)),
        "수량": mp_o["수량"], "비고": mp_o["비고"],
    }).reset_index(drop=True)
    return rm, tf, mp, ORDER_SHEET


def parse_stock_in_sheet(xls: pd.ExcelFile):
    """통합 양식(분류|품목|구분|날짜|수량|단위|비고) 시트를 찾아 읽음 → (원재료, 두부, 마이티펫, 시트이름).
    시트 이름이 '재고입고관리'가 아니어도(예: 모래원재료) 머리글이 이 양식이면 읽음"""
    names = [STOCK_IN_SHEET, "모래원재료"] + [n for n in xls.sheet_names
                                         if any(k in n for k in ("재고입고", "원재료", "입고관리"))]
    seen = []
    for n in names:
        if n in xls.sheet_names and n not in seen:
            seen.append(n)
            rm, tf, mp = _parse_stock_in(xls, n)
            if rm is not None or tf is not None:
                return rm, tf, mp, n
    return None, None, None, None


def _parse_stock_in(xls: pd.ExcelFile, sheet_name: str):
    raw = pd.read_excel(xls, sheet_name, header=None)
    for i in range(min(10, len(raw))):
        row = [str(v).strip().replace(" ", "") if pd.notna(v) else "" for v in raw.iloc[i].tolist()]
        if "분류" in row and "구분" in row:
            def col(*names):
                for n in names:
                    for j, h in enumerate(row):
                        if h.startswith(n):
                            return j
                return None
            ck, cn, cg, cd, cq, cb = col("분류"), col("품목", "품명"), col("구분"), col("날짜"), col("수량"), col("비고")
            if None in (ck, cn, cg, cq):
                break
            body = raw.iloc[i + 1:]
            df = pd.DataFrame({
                "분류": body.iloc[:, ck].astype("string").str.strip(),
                "품목": body.iloc[:, cn].astype("string").str.strip(),
                "구분": body.iloc[:, cg].astype("string").str.strip(),
                "날짜": pd.to_datetime(body.iloc[:, cd], errors="coerce") if cd is not None else pd.NaT,
                "수량": pd.to_numeric(body.iloc[:, cq], errors="coerce"),
                "비고": body.iloc[:, cb].astype("string").fillna("") if cb is not None else "",
            })
            df = df[df["분류"].notna() & df["수량"].notna()]
            df["구분"] = df["구분"].map(norm_kind)

            rm = df[df["분류"].str.contains("원재료", na=False)].copy()
            rm["원재료"] = np.where(rm["품목"].str.contains("볼", na=False), "볼",
                                 np.where(rm["품목"].str.contains("파쇄", na=False), "파쇄", None))
            rm = rm[rm["원재료"].notna()].rename(columns={"수량": "수량(톤)"})
            tf = df[df["분류"].str.contains("두부", na=False) & ~df["분류"].str.contains("마이티펫", na=False)].copy()
            tf = tf[tf["품목"].map(flavor_of).notna()].rename(columns={"수량": "수량(박스)"})
            tf["맛"] = tf["품목"].map(flavor_of)
            mp = df[df["분류"].str.contains("마이티펫", na=False)].copy()
            def order_rows(d):
                # '발주완료' 줄: 날짜 = 발주일 → 입고예정(예정일은 발주일 + 리드타임으로 계산)
                d = d.copy()
                d["발주일"] = pd.NaT
                m = d["구분"] == "발주완료"
                d.loc[m, "발주일"] = d.loc[m, "날짜"]
                d.loc[m, "날짜"] = pd.NaT
                d.loc[m, "구분"] = "입고예정"
                return d
            rm, tf = order_rows(rm), order_rows(tf)
            mp = mp.copy()
            m = mp["구분"] == "발주완료"
            mp.loc[m, "날짜"] = mp.loc[m, "날짜"] + pd.Timedelta(days=40)
            mp.loc[m, "구분"] = "입고예정"
            return (rm[["원재료", "구분", "발주일", "날짜", "수량(톤)", "비고"]].reset_index(drop=True),
                    tf[["맛", "품목", "구분", "발주일", "날짜", "수량(박스)", "비고"]].reset_index(drop=True),
                    mp.reset_index(drop=True))
    return None, None, None


def parse_tofu_sheet(xls: pd.ExcelFile):
    """두부모래재고 시트 → DataFrame(맛, 구분, 날짜, 수량(박스), 비고). 없으면 None"""
    name = next((n for n in TOFU_SHEET_NAMES if n in xls.sheet_names), None)
    if name is None:
        return None
    raw = pd.read_excel(xls, name, header=None)
    for i in range(min(10, len(raw))):
        row = [str(v).strip().replace(" ", "") if pd.notna(v) else "" for v in raw.iloc[i].tolist()]
        if "구분" in row and any(h.startswith(("품목", "품명")) for h in row):
            def col(*names):
                for n in names:
                    for j, h in enumerate(row):
                        if h.startswith(n):
                            return j
                return None
            cn, cg, cd, cq, cb = col("품목", "품명"), col("구분"), col("날짜", "입고"), col("수량"), col("비고")
            if None in (cn, cg, cq):
                return None
            body = raw.iloc[i + 1:]
            df = pd.DataFrame({
                "맛": body.iloc[:, cn].map(flavor_of),
                "품목": body.iloc[:, cn].astype("string").str.strip(),
                "구분": body.iloc[:, cg].astype("string").str.strip(),
                "날짜": pd.to_datetime(body.iloc[:, cd], errors="coerce") if cd is not None else pd.NaT,
                "수량(박스)": pd.to_numeric(body.iloc[:, cq], errors="coerce"),
                "비고": body.iloc[:, cb].astype("string") if cb is not None else "",
            })
            df["구분"] = df["구분"].map(norm_kind)
            return df[df["맛"].notna() & df["수량(박스)"].notna()].reset_index(drop=True)
    return None


def parse_summary_tofu_stock(xls: pd.ExcelFile) -> dict:
    """요약 시트 입고예정표의 두부모래 현재고 (두부모래재고 시트가 없을 때 임시로 씀)"""
    res = {}
    if SUMMARY_SHEET not in xls.sheet_names:
        return res
    raw = pd.read_excel(xls, SUMMARY_SHEET, header=None)
    for i in range(len(raw)):
        vals = raw.iloc[i].tolist()
        for j, v in enumerate(vals):
            sv = str(v)
            if "두부" in sv and "마이티펫" not in sv and flavor_of(sv) and flavor_of(sv) not in res:
                n = pd.to_numeric(vals[j + 1] if j + 1 < len(vals) else None, errors="coerce")
                if pd.notna(n):
                    res[flavor_of(sv)] = float(n)
    return res


ACTUAL_STOCK_SHEET = "sku별 실재고량_25년~"


def parse_erp_raw_stock(xls: pd.ExcelFile) -> dict:
    """sku별 실재고량 시트의 '원재료' 행(ERP 일자별 재고, 톤) → {'볼': Series(날짜→톤), '파쇄': ...}"""
    name = next((n for n in xls.sheet_names if n.replace(" ", "").startswith("sku별실재고량")), None)
    if name is None:
        return {}
    raw = pd.read_excel(xls, name, header=None)
    blocks = []  # [ {열: (월, 일)}, {원재료: 행} ]
    for i in range(len(raw)):
        b, c = raw.iat[i, 1] if raw.shape[1] > 1 else None, raw.iat[i, 2] if raw.shape[1] > 2 else None
        if str(b).strip().lower() == "sku id":
            cols = {}
            for j in range(4, raw.shape[1]):
                v = raw.iat[i, j]
                if pd.isna(v):
                    continue
                t = str(int(v)) if isinstance(v, (int, float, np.integer, np.floating)) else str(v).strip()
                t = t.zfill(4)
                if re.fullmatch(r"\d{4}", t) and 1 <= int(t[:2]) <= 12:
                    cols[j] = (int(t[:2]), int(t[2:]))
            blocks.append([cols, {}])
        elif str(b).strip() == "원재료" and blocks:
            mat = "볼" if "볼" in str(c) else ("파쇄" if "파쇄" in str(c) else None)
            if mat:
                blocks[-1][1][mat] = i
    # 연도: 마지막 블록을 오늘 기준으로 잡고 거꾸로 올라가며 월이 커지면 한 해 전
    year, prev_m, res = TODAY.year, None, {}
    for cols, items in reversed(blocks):
        if not cols:
            continue
        m = next(iter(cols.values()))[0]
        if prev_m is None and m > TODAY.month:
            year -= 1
        elif prev_m is not None and m > prev_m:
            year -= 1
        prev_m = m
        for mat, i in items.items():
            for j, (mm, dd) in cols.items():
                v = pd.to_numeric(raw.iat[i, j], errors="coerce")
                if pd.notna(v):
                    try:
                        res.setdefault(mat, {})[pd.Timestamp(year, mm, dd)] = float(v)
                    except ValueError:
                        pass
    return {k: pd.Series(v).sort_index() for k, v in res.items()}


def parse_summary_raw_stock(xls: pd.ExcelFile) -> dict:
    """요약 시트 입고예정표의 '벤토나이트_볼/파쇄' 현재고 (원재료 시트가 없을 때 임시로 씀)"""
    res = {}
    if SUMMARY_SHEET not in xls.sheet_names:
        return res
    raw = pd.read_excel(xls, SUMMARY_SHEET, header=None)
    for i in range(len(raw)):
        vals = raw.iloc[i].tolist()
        for j, v in enumerate(vals):
            name = str(v).replace(" ", "")
            for mat in RAW_MATS:
                if name in (f"벤토나이트_{mat}", f"벤토나이트{mat}") and mat not in res:
                    for w in vals[j + 1:]:
                        n = pd.to_numeric(w, errors="coerce")
                        if pd.notna(n):
                            res[mat] = float(n)
                            break
    return res


@st.cache_data(show_spinner="엑셀 읽는 중...")
def load_workbook(data: bytes):
    xls = pd.ExcelFile(io.BytesIO(data))
    missing = [s for s in (BUY_SHEET, OUT_SHEET) if s not in xls.sheet_names]
    if missing:
        raise ValueError(f"필수 시트가 없습니다: {', '.join(missing)}")

    # 매입(=쿠팡·네이버·이마트 수주) ── 매출 기준
    buy = pd.read_excel(xls, BUY_SHEET)
    buy.columns = [str(c).strip() for c in buy.columns]
    for c in ["품목", "공급채널", "구분", "유형", "입고처", "주차", "비고"]:
        if c in buy.columns:
            buy[c] = buy[c].astype("string").str.strip()
    buy["날짜"] = pd.to_datetime(buy["날짜"], errors="coerce")
    buy["발주일"] = pd.to_datetime(buy["발주일"], errors="coerce") if "발주일" in buy.columns else pd.NaT
    for c in ["수량(BOX)", "수량(톤)", "금액(원)"]:
        buy[c] = pd.to_numeric(buy[c], errors="coerce") if c in buy.columns else np.nan
    buy = buy[buy["날짜"].notna() & buy["품목"].notna()].copy()
    buy["금액(원)"] = buy["금액(원)"].fillna(0)

    # 출고(벤플)
    out = pd.read_excel(xls, OUT_SHEET)
    out.columns = [str(c).strip() for c in out.columns]
    out["날짜"] = pd.to_datetime(out["날짜"], errors="coerce")
    out["sku id"] = pd.to_numeric(out["sku id"], errors="coerce")
    out["출고량"] = pd.to_numeric(out["출고량"], errors="coerce").fillna(0)
    out["품명"] = out["품명"].astype("string").str.strip()
    out["유형"] = out["유형"].astype("string").str.strip()
    out = out[out["날짜"].notna() & out["sku id"].notna()].copy()
    out["sku id"] = out["sku id"].astype("int64")

    stock, stock_date = parse_stock(xls)
    fallback_year = int(buy["날짜"].max().year)
    target, prior = parse_summary(xls, fallback_year)

    # 품명 → SKU 매핑 (RAW_매입에는 SKU가 없어 이름+유형으로 연결)
    sku_map = {}
    sources = [out[["sku id", "품명", "유형"]]]
    if stock is not None:
        sources.insert(0, stock[["sku id", "품명", "유형"]])
    for src in sources:
        for sku, name, typ in src.dropna().itertuples(index=False):
            sku_map.setdefault((norm(name), str(typ)), int(sku))
    buy["sku id"] = [sku_map.get((norm(n), str(t))) for n, t in zip(buy["품목"], buy["유형"])]

    # SKU 대표 이름: 재고현황 시트 이름 > 출고 최신 이름
    names = out.sort_values("날짜").groupby("sku id").agg(품명=("품명", "last"), 유형=("유형", "last"))
    if stock is not None:
        names = stock.set_index("sku id")[["품명", "유형"]].combine_first(names)

    # 선택 시트: 상품군목표 — 가로형(상품군 × 월) 또는 세로형(월 | 상품군 | 목표)
    grp_target = {}
    if GROUP_TARGET_SHEET in xls.sheet_names:
        grp_target = parse_group_target(pd.read_excel(xls, GROUP_TARGET_SHEET, header=None))

    new_fmt = parse_order_sheets(xls)
    if new_fmt is not None:
        raw_mat, tofu, mightypet, stock_in_name = new_fmt
    else:
        raw_mat, tofu, mightypet, stock_in_name = parse_stock_in_sheet(xls)
    if raw_mat is None:
        raw_mat = parse_raw_sheet(xls)
    raw_fallback = parse_summary_raw_stock(xls) if raw_mat is None else {}
    raw_erp = parse_erp_raw_stock(xls)
    wk_title, wk_out = parse_weekly_out(xls)
    sched_upd, sched = parse_schedule(xls)
    report = {"note": parse_note(xls), "wk_title": wk_title, "wk_out": wk_out,
              "sched_upd": sched_upd, "sched": sched, "actual": parse_actual_stock_block(xls)}

    if tofu is None:
        tofu = parse_tofu_sheet(xls)
    tofu_fallback = parse_summary_tofu_stock(xls) if tofu is None else {}

    return (buy, out, stock, stock_date, target, prior, names, grp_target, raw_mat, raw_fallback,
            tofu, tofu_fallback, mightypet, raw_erp, stock_in_name, report)


# ─────────────────────────────────────────────
# 상품군 / 표시 형식
# ─────────────────────────────────────────────
GROUPS = [
    ("벤토 모래(볼·파쇄)", ["볼", "파쇄"]),
    ("두부모래(쿠팡)", ["두부"]),
    ("마이티펫(네이버)", ["마이티펫"]),
    ("장작", ["장작"]),
    ("모니터보호필름", ["필름"]),
    ("강아지 기저귀", ["기저귀"]),
    ("주방용품", ["리빙용품"]),
    ("차량용 공기필터", ["필터"]),
    ("기타", ["트리"]),
]
TYPE2GRP = {t: g for g, ts in GROUPS for t in ts}
GRP_ORDER = [g for g, _ in GROUPS]
BRANDS = ("코멧", "탐사", "홈플래닛", "마이티펫")
BRAND_GROUPS = ("강아지 기저귀", "주방용품")  # 브랜드별로 펼칠 상품군
TYPE_SPLIT_GROUPS = ("벤토 모래(볼·파쇄)",)  # 유형별로 펼칠 상품군


def label_to_group(label):
    """상품군목표 시트의 행 이름 → 대시보드 상품군 (합계 행·모르는 이름은 None)"""
    s = norm(label)
    if "합계" in s or "total" in s:
        return None
    for g in GRP_ORDER:
        if s == norm(g):
            return g
    if "마이티펫" in s:
        return "마이티펫(네이버)"
    if "두부" in s:
        return "두부모래(쿠팡)"
    if any(k in s for k in ("벤토", "볼", "파쇄", "제조")):
        return "벤토 모래(볼·파쇄)"
    if "장작" in s:
        return "장작"
    if "필름" in s:
        return "모니터보호필름"
    if "기저귀" in s:
        return "강아지 기저귀"
    if any(k in s for k in ("주방", "리빙", "냄비")):
        return "주방용품"
    if "필터" in s:
        return "차량용 공기필터"
    return None


def fmt_krw(x) -> str:
    if x is None or pd.isna(x) or abs(x) < 0.5:
        return "-"
    if abs(x) >= 1e8:
        return f"{x / 1e8:.2f}억"
    return f"{x / 1e4:,.0f}만"


CSS = """
<style>
.cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(215px,1fr));gap:12px;margin:6px 0 4px}
.card{border:1px solid rgba(127,127,127,.25);border-left:5px solid var(--c);border-radius:10px;
      padding:12px 14px 10px;background:rgba(127,127,127,.03)}
.card .hd{display:flex;justify-content:space-between;align-items:center;font-weight:700;font-size:15px}
.badge{font-size:11.5px;font-weight:600;padding:2px 8px;border-radius:10px;color:var(--c);background:var(--bg)}
.card .big{font-size:23px;font-weight:800;margin-top:4px}
.card .big small{font-size:12.5px;font-weight:500;opacity:.65;margin-left:4px}
.bar{position:relative;display:flex;height:8px;background:rgba(127,127,127,.15);border-radius:4px;margin:9px 0 8px}
.bar .s1{background:#2f5d8a}.bar .s2{background:#3aa59a}.bar .s3{background:#9cc9e3}
.bar .s1:first-child{border-radius:4px 0 0 4px}
.bar .mk{position:absolute;top:-4px;width:2px;height:16px;background:currentColor}
.card .sub{font-size:12px;opacity:.78;line-height:1.65}
.legend{font-size:12px;opacity:.75;margin:4px 0 14px}
.legend i{display:inline-block;width:10px;height:10px;border-radius:2px;margin:0 4px 0 10px;vertical-align:-1px}
.htw{overflow-x:auto;border:1px solid rgba(127,127,127,.25);border-radius:10px}
table.ht{border-collapse:collapse;width:100%;font-size:13px;white-space:nowrap}
table.ht th{font-weight:600;padding:9px 8px;text-align:right;border-bottom:1px solid rgba(127,127,127,.25)}
table.ht th small{display:block;font-weight:400;opacity:.6;font-size:11px}
table.ht th:first-child,table.ht td:first-child{text-align:left;padding-left:14px;min-width:140px}
table.ht td{padding:9px 8px;text-align:right;border-bottom:1px solid rgba(127,127,127,.12)}
table.ht td:first-child{font-weight:600}
table.ht .cur{border-left:2px solid #2f5d8a;border-right:2px solid #2f5d8a}
table.ht .ex{border-left:1px solid rgba(127,127,127,.25)}
table.ht tr.subr td:first-child{font-weight:400;padding-left:30px;opacity:.85}
table.ht tr.subr td{font-size:12px}
table.ht tr.tot td{font-weight:800;border-top:2px solid rgba(127,127,127,.45)}
.sec{font-size:19px;font-weight:700;margin:26px 0 2px}
.cap{font-size:12.5px;opacity:.7;margin-bottom:8px}
</style>
"""

# ─────────────────────────────────────────────
# 사이드바 · 데이터 읽기
# ─────────────────────────────────────────────
st.markdown(CSS, unsafe_allow_html=True)
st.sidebar.title("📊 플랫폼사업부")
up = st.sidebar.file_uploader("데일리 업데이트 엑셀 (.xlsx)", type=["xlsx"])

if up is None:
    st.title("플랫폼사업부 통합 현황")
    st.info("왼쪽에서 데일리 업데이트 엑셀(dailyupdate_*.xlsx)을 올려 주세요.")
    st.caption(f"읽는 시트: {BUY_SHEET}, {OUT_SHEET}, {STOCK_SHEET}, {SUMMARY_SHEET}(목표매출 행), "
               f"{GROUP_TARGET_SHEET}(선택)")
    st.stop()

try:
    (buy, out, stock, stock_date, target, prior, sku_names, grp_target_xl,
     raw_mat_xl, raw_fallback, tofu_xl, tofu_fallback, mightypet_xl, raw_erp, stock_in_name,
     report_xl) = load_workbook(up.getvalue())
except Exception as e:  # noqa: BLE001
    st.error(f"엑셀을 읽지 못했습니다: {e}")
    st.stop()
if stock_in_name:
    RAW_SHEET = stock_in_name  # 화면 문구에 실제로 읽은 시트 이름을 씀

buy = buy.copy()
buy["상품군"] = buy["유형"].map(TYPE2GRP).fillna("기타")
first_word = buy["품목"].astype(str).str.split().str[0]
buy["브랜드"] = np.where(first_word.isin(BRANDS), first_word, "기타")
buy["ym"] = buy["날짜"].dt.to_period("M")

base_date = st.sidebar.date_input("기준일", value=TODAY)
base_ts = pd.Timestamp(base_date)
cur_p = pd.Period(base_ts, "M")
month_end = cur_p.end_time.normalize()

# ── 마이티펫(글로브 직송): 재고입고관리 시트의 입고예정 = 그대로 네이버 매출 예정
MP_GROUP = "마이티펫(네이버)"
buy["직송예정"] = False
mp_hist = buy[buy["유형"] == "마이티펫"].sort_values("날짜")
mp_price = (float(mp_hist["금액(원)"].iloc[-1] / mp_hist["수량(BOX)"].iloc[-1])
            if len(mp_hist) and mp_hist["수량(BOX)"].iloc[-1] else np.nan)
mp_plan = pd.DataFrame()
if mightypet_xl is not None and len(mightypet_xl) and pd.notna(mp_price):
    mp_plan = mightypet_xl[(mightypet_xl["구분"] == "입고예정") & mightypet_xl["날짜"].notna()].copy()
    mp_plan = mp_plan[~mp_plan["비고"].astype(str).str.contains("완료", na=False)]
    # 이미 RAW_매입에 들어온 직송(±7일)은 빼고, 기준일보다 1주 넘게 지난 예정도 뺌
    keep = []
    for d in mp_plan["날짜"]:
        dup = ((mp_hist["날짜"] - d).abs() <= pd.Timedelta(days=7)).any()
        keep.append((not dup) and d > base_ts - pd.Timedelta(days=7))
    mp_plan = mp_plan[keep]
    if len(mp_plan):
        extra = pd.DataFrame({
            "날짜": mp_plan["날짜"].dt.normalize(), "품목": "마이티펫 직송 예정", "공급채널": "네이버", "구분": "상품",
            "유형": "마이티펫", "수량(BOX)": mp_plan["수량"].values, "금액(원)": mp_plan["수량"].values * mp_price,
            "입고처": "글로브 직송", "발주일": pd.NaT, "sku id": None, "상품군": MP_GROUP, "브랜드": "기타",
            "직송예정": True,
        })
        extra["ym"] = extra["날짜"].dt.to_period("M")
        buy = pd.concat([buy, extra], ignore_index=True)

st.sidebar.caption(f"📄 {up.name}")
st.sidebar.markdown("---")
st.sidebar.caption(
    f"매출 데이터: {buy['날짜'].min():%Y-%m-%d} ~ {buy['날짜'].max():%Y-%m-%d}\n\n"
    f"출고 데이터: ~ {out['날짜'].max():%Y-%m-%d}\n\n"
    + (f"쿠팡 현재고 기준: {stock_date:%Y-%m-%d}" if stock_date is not None else "재고 현황 시트 없음")
)

tab_report, tab_sales, tab_inv, tab_order, tab_set = st.tabs(
    ["📨 일일 보고", "💰 매출 · 쿠팡 PO", "📦 재고 · 결품", "🏭 발주 시뮬레이터", "⚙️ 데이터 설정 · 점검"])
tab_raw, tab_tofu = tab_order.tabs(["원재료 (벤토나이트 볼·파쇄)", "두부모래"])

# ─────────────────────────────────────────────
# 3. 데이터 설정 (다른 탭이 이 값을 쓰므로 먼저 그림)
# ─────────────────────────────────────────────
active_groups = [g for g in GRP_ORDER
                 if buy[(buy["상품군"] == g) & (buy["ym"] > cur_p - 12) & (buy["ym"] <= cur_p)]["금액(원)"].sum() > 0]

with tab_set:
    st.subheader(f"{cur_p.month}월 상품군별 목표")
    st.caption(
        f"엑셀 '{GROUP_TARGET_SHEET}' 시트에서 자동으로 읽습니다 (상품군 × 월 표). "
        "여기서 고친 값은 새로고침하면 사라지니, 계속 쓸 목표는 엑셀에 넣어 주세요."
    )
    xl_month, unmatched = {}, []
    for (per, lab), v in grp_target_xl.items():
        if per != str(cur_p):
            continue
        g = label_to_group(lab)
        if g:
            xl_month[g] = xl_month.get(g, 0) + v
        elif not any(k in norm(lab) for k in ("합계", "total")):
            unmatched.append(lab)
    if unmatched:
        st.warning("상품군을 알아보지 못한 목표 행: " + ", ".join(unmatched))
    tgt_groups = active_groups + [g for g in xl_month if g not in active_groups]
    tgt_df = pd.DataFrame({
        "상품군": tgt_groups,
        "목표(만원)": [xl_month.get(g, np.nan) / 1e4 for g in tgt_groups],
    })
    edited = st.data_editor(
        tgt_df, hide_index=True, use_container_width=False, key=f"grp_tgt_{cur_p}",
        disabled=["상품군"],
        column_config={"목표(만원)": st.column_config.NumberColumn(min_value=0, step=100, format="%.0f")},
    )
    grp_target = {g: float(v) * 1e4 for g, v in zip(edited["상품군"], edited["목표(만원)"]) if pd.notna(v) and v > 0}
    summary_tgt = target.get((cur_p.year, cur_p.month))
    grp_sum = sum(grp_target.values())
    # 공식 목표 = 상품군 목표 합계. 상품군 목표가 하나도 없을 때만 요약 시트 목표매출을 씀
    total_tgt = grp_sum if grp_sum else summary_tgt
    st.caption(f"'전체' 목표 = 상품군 목표 합계 {fmt_krw(grp_sum)}" if grp_sum else
               f"상품군 목표가 없어 '전체'는 요약 시트 목표매출({fmt_krw(summary_tgt)})을 씁니다.")

    st.markdown("---")
    st.subheader("재고 계산 설정")
    sc1, sc2 = st.columns([1, 2])
    window = sc1.selectbox("일평균 출고 기준 기간 (현재고 기준일까지)", [7, 14, 30, 90], index=0,
                           format_func=lambda d: f"최근 {d}일")
    types_in_stock = sort_types(stock["유형"].unique()) if stock is not None else []
    lead = {}
    with sc2.expander("유형별 쿠팡 납품 리드타임(일)", expanded=False):
        st.caption("쿠팡 PO를 받고 VF에 입고되기까지 걸리는 기간입니다. 실제에 맞게 고쳐 주세요.")
        lc = st.columns(4)
        for i, t in enumerate(types_in_stock):
            lead[t] = lc[i % 4].number_input(t, min_value=0, max_value=180, value=DEFAULT_LEAD.get(t, 5),
                                             step=1, key=f"lead_{t}")

    st.markdown("---")
    st.subheader("원재료(벤토나이트) 발주 설정")
    r1, r2, r3, r4 = st.columns(4)
    raw_lead = r1.number_input("발주 → 공장 입고 (일)", min_value=0, max_value=180, value=40, step=1, key="raw_lead")
    raw_safety = r2.number_input("안전재고 (며칠분)", min_value=0, max_value=90, value=14, step=1, key="raw_safety")
    raw_yield = r3.number_input("수율 (제품 톤 ÷ 원재료 톤)", min_value=0.5, max_value=1.2, value=1.0, step=0.01,
                                key="raw_yield")
    raw_window = r4.selectbox("하루 사용량 기준 기간", [30, 60, 90], index=2, format_func=lambda d: f"최근 {d}일",
                              key="raw_window")
    u1, u2, _, _ = st.columns(4)
    raw_unit = {
        "볼": u1.selectbox("볼 발주 단위(톤)", [220, 330], index=1, key="unit_볼"),
        "파쇄": u2.selectbox("파쇄 발주 단위(톤)", [220, 330], index=0, key="unit_파쇄"),
    }

    if raw_mat_xl is not None:
        st.caption(f"원재료 현재고·입고예정은 엑셀 '{RAW_SHEET}' 시트에서 읽었습니다. 아래에서 고친 값은 새로고침하면 사라집니다.")
        raw_init = raw_mat_xl.reindex(columns=["원재료", "구분", "발주일", "날짜", "수량(톤)", "비고"]).copy()
    else:
        st.warning(
            f"엑셀에 '{RAW_SHEET}' 시트가 없어 요약 시트 입고예정표의 현재고만 임시로 넣었습니다. "
            "입고 예정분은 아래 표에 직접 추가하거나, 엑셀에 시트를 만들어 주세요 "
            "(열: 분류 | 품목 | 구분 | 날짜 | 수량 | 단위 | 비고)."
        )
        raw_init = pd.DataFrame([
            {"원재료": m, "구분": "현재고", "날짜": base_ts, "수량(톤)": v, "비고": "요약 시트에서 읽음 · 확인 필요"}
            for m, v in raw_fallback.items()
        ], columns=["원재료", "구분", "날짜", "수량(톤)", "비고"])
    raw_init = raw_init.reindex(columns=["원재료", "구분", "발주일", "날짜", "수량(톤)", "비고"])
    raw_init["날짜"] = pd.to_datetime(raw_init["날짜"], errors="coerce").dt.date
    raw_init["발주일"] = pd.to_datetime(raw_init["발주일"], errors="coerce").dt.date
    raw_init["비고"] = raw_init["비고"].fillna("").astype(str)
    raw_rows = st.data_editor(
        raw_init, num_rows="dynamic", hide_index=True, use_container_width=True, key="raw_editor",
        column_config={
            "원재료": st.column_config.SelectboxColumn(options=RAW_MATS, required=True),
            "구분": st.column_config.SelectboxColumn(options=["현재고", "입고예정"], required=True),
            "발주일": st.column_config.DateColumn("발주일", format="YYYY-MM-DD"),
            "날짜": st.column_config.DateColumn("날짜 (현재고 기준일 / 입고예정일)", format="YYYY-MM-DD"),
            "수량(톤)": st.column_config.NumberColumn(min_value=0, format="%.1f"),
            "비고": st.column_config.TextColumn("비고"),
        },
    )


with tab_set:
    st.markdown("---")
    st.subheader("두부모래 발주 설정")
    t1, t2, t3, t4 = st.columns(4)
    tofu_lead = t1.number_input("발주 → 물류 입고 (일)", min_value=0, max_value=180, value=40, step=1, key="tofu_lead")
    tofu_safety = t2.number_input("안전재고 (며칠분)", min_value=0, max_value=90, value=14, step=1, key="tofu_safety")
    tofu_unit = t3.number_input("발주 단위 (박스)", min_value=1, max_value=20000, value=1320, step=60, key="tofu_unit")
    tofu_window = t4.selectbox("일평균 출고 기준 기간", [7, 14, 30, 60, 90], index=2, format_func=lambda d: f"최근 {d}일",
                               key="tofu_window")
    tofu_incl_vf = st.checkbox("쿠팡 VF 현재고도 우리 재고에 더해서 보기", value=True, key="tofu_vf",
                               help="켜면 '평택 재고 + 쿠팡 VF 재고'가 소비자 출고로 줄어드는 것으로 계산합니다.")
    if tofu_xl is not None:
        st.caption(f"두부모래 평택 재고·입고예정은 엑셀 '{RAW_SHEET}' 시트에서 읽었습니다. 아래에서 고친 값은 새로고침하면 사라집니다.")
        tofu_init = tofu_xl.reindex(columns=["품목", "구분", "발주일", "날짜", "수량(박스)", "비고"]).copy()
    else:
        st.warning(f"엑셀에 '{RAW_SHEET}' 시트가 없어 요약 시트의 현재고만 임시로 넣었습니다 (입고예정 없음). "
                   "시트를 만들어 주세요 (열: 분류 | 품목 | 구분 | 날짜 | 수량 | 단위 | 비고).")
        tofu_init = pd.DataFrame([
            {"품목": f"7L 두부_{k}", "구분": "현재고", "날짜": base_ts, "수량(박스)": v, "비고": "요약 시트에서 읽음 · 확인 필요"}
            for k, v in tofu_fallback.items()
        ], columns=["품목", "구분", "날짜", "수량(박스)", "비고"])
    tofu_init = tofu_init.reindex(columns=["품목", "구분", "발주일", "날짜", "수량(박스)", "비고"])
    tofu_init["날짜"] = pd.to_datetime(tofu_init["날짜"], errors="coerce").dt.date
    tofu_init["발주일"] = pd.to_datetime(tofu_init["발주일"], errors="coerce").dt.date
    tofu_init["비고"] = tofu_init["비고"].fillna("").astype(str)
    tofu_rows = st.data_editor(
        tofu_init, num_rows="dynamic", hide_index=True, use_container_width=True, key="tofu_editor",
        column_config={
            "구분": st.column_config.SelectboxColumn(options=["현재고", "입고예정"], required=True),
            "발주일": st.column_config.DateColumn("발주일", format="YYYY-MM-DD"),
            "날짜": st.column_config.DateColumn("날짜 (현재고 기준일 / 입고예정일)", format="YYYY-MM-DD"),
            "수량(박스)": st.column_config.NumberColumn(min_value=0, format="%d"),
            "비고": st.column_config.TextColumn("비고"),
        },
    )

AVG_INFO = {}


def compute_inv():
    if stock is None:
        return None, None
    last_out = out["날짜"].max()
    # 일평균 출고: 현재고 기준일까지 최근 window일. 출고 데이터가 기준일보다 짧으면 있는 날짜만으로 나눔
    anchor = stock_date if stock_date is not None else last_out
    w_start = anchor - pd.Timedelta(days=window - 1)
    w_end = min(anchor, last_out)
    covered = max((w_end - w_start).days + 1, 1)
    win = out[(out["날짜"] >= w_start) & (out["날짜"] <= w_end)]
    avg = win.groupby("sku id")["출고량"].sum() / covered
    AVG_INFO.update(start=w_start, end=w_end, days=covered, anchor=anchor)

    inv = stock.copy()
    inv["일평균출고"] = inv["sku id"].map(avg).fillna(0)
    inv["가용재고"] = inv["현재고"] + inv["입고예정"]
    with np.errstate(divide="ignore", invalid="ignore"):
        inv["현재고_일수"] = np.where(inv["일평균출고"] > 0, inv["현재고"] / inv["일평균출고"], np.inf)
        inv["가용_일수"] = np.where(inv["일평균출고"] > 0, inv["가용재고"] / inv["일평균출고"], np.inf)
    inv["리드타임"] = inv["유형"].map(lambda t: lead.get(t, DEFAULT_LEAD.get(t, 5)))

    def calc(r):
        if r["일평균출고"] <= 0:
            return pd.Series({"소진예상일": pd.NaT, "데드라인": pd.NaT, "남은일": np.nan, "상태": "⚪ 출고없음"})
        run_out = stock_date + pd.Timedelta(days=float(r["가용_일수"]))
        dl = run_out - pd.Timedelta(days=int(r["리드타임"]))
        left = (dl.normalize() - base_ts).days
        if r["가용_일수"] < r["리드타임"] or left < 0:
            s = "🔴 결품 위험"
        elif left <= 7:
            s = "🟠 1주 내 PO 예상"
        elif left <= 14:
            s = "🟡 2주 내 PO 예상"
        elif r["가용_일수"] > 90:
            s = "🔵 과재고"
        else:
            s = "🟢 정상"
        return pd.Series({"소진예상일": run_out.normalize(), "데드라인": dl.normalize(), "남은일": left, "상태": s})

    inv = pd.concat([inv, inv.apply(calc, axis=1)], axis=1)
    inv["_t"] = inv["유형"].map(type_key)
    inv = inv.sort_values(["_t", "남은일"], na_position="last").drop(columns="_t").reset_index(drop=True)
    return inv, last_out

INV, LAST_OUT = compute_inv()


# ─────────────────────────────────────────────
# 1. 매출 · 쿠팡 PO
# ─────────────────────────────────────────────
def month_stats(df: pd.DataFrame):
    """당월 실적(기준일까지 납품) / 확정(기준일 이후 납품 PO) / 예측(최근 4주 일평균 × PO 없는 남은 날)"""
    cur = df[df["ym"] == cur_p]
    act = cur.loc[cur["날짜"] <= base_ts, "금액(원)"].sum()
    conf = cur.loc[cur["날짜"] > base_ts, "금액(원)"].sum()
    recent = df[(df["날짜"] > base_ts - pd.Timedelta(days=28)) & (df["날짜"] <= base_ts)]["금액(원)"].sum() / 28
    last_conf = max(base_ts, cur["날짜"].max()) if len(cur) else base_ts
    remaining = max(0, (month_end - last_conf.normalize()).days)
    fc = recent * remaining if month_end >= base_ts else 0
    if len(df) and (df["상품군"] == MP_GROUP).all():
        fc = 0.0  # 직송은 한 달에 한 번 몰아서 들어오므로 일평균 예측을 쓰지 않음 (재고입고관리 예정분만 반영)
    return float(act), float(conf), float(fc)


def month_value(df: pd.DataFrame, p):
    return float(df.loc[df["ym"] == p, "금액(원)"].sum())


def card_html(name, df, tgt):
    act, conf, fc = month_stats(df)
    done, exp = act + conf, act + conf + fc
    prev, ly = month_value(df, cur_p - 1), month_value(df, cur_p - 12)
    if tgt:
        if done >= tgt:
            c, bg, badge = "#1f9d55", "rgba(31,157,85,.13)", "달성"
        elif exp >= tgt:
            c, bg, badge = "#2a9d8f", "rgba(42,157,143,.13)", "달성 예상"
        elif exp >= tgt * 0.9:
            c, bg, badge = "#d4a017", "rgba(212,160,23,.15)", "근접"
        else:
            c, bg, badge = "#e05a47", "rgba(224,90,71,.13)", "미달 예상"
        rate = f"{done / tgt * 100:.0f}%"
        gap = exp - tgt
        line1 = f"목표 <b>{fmt_krw(tgt)}</b> · 예상 {fmt_krw(exp)}"
        line2 = f"예상 {exp / tgt * 100:.0f}% · {fmt_krw(abs(gap))} {'초과' if gap >= 0 else '부족'}"
        scale = max(tgt, exp) * 1.06
    else:
        c, bg, badge = "#8a94a6", "rgba(138,148,166,.15)", "목표 없음"
        rate = ""
        line1 = f"예상 <b>{fmt_krw(exp)}</b>"
        yoy = f" ({(exp / ly - 1) * 100:+.0f}%)" if ly else ""
        line2 = f"전월 {fmt_krw(prev)} · 전년 {fmt_krw(ly)}{yoy}"
        scale = max(exp, prev, 1) * 1.06
    w = lambda v: f"{max(v, 0) / scale * 100:.2f}%"  # noqa: E731
    mk = f'<div class="mk" style="left:{tgt / scale * 100:.2f}%"></div>' if tgt else ""
    return (
        f'<div class="card" style="--c:{c};--bg:{bg}">'
        f'<div class="hd"><span>{name}</span><span class="badge">{badge}</span></div>'
        f'<div class="big">{fmt_krw(done) if done else "0원"}<small>{rate}</small></div>'
        f'<div class="bar"><div class="s1" style="width:{w(act)}"></div><div class="s2" style="width:{w(conf)}"></div>'
        f'<div class="s3" style="width:{w(fc)}"></div>{mk}</div>'
        f'<div class="sub">{line1}<br>{line2}</div></div>'
    )


def heat_table(rows, months, extra_share=False):
    """rows: [(라벨, df, 'normal'|'sub'|'tot')] → 행마다 색 농도를 따로 매기는 월 매출표 HTML"""
    head = "<tr><th>구분</th>"
    for p in months:
        yr = f"{p.year % 100}년" if (p.month == 1 or p == months[0]) else ""
        if p == cur_p:
            head += f'<th class="cur">{p.month}월<small>(예상)</small></th>'
        else:
            head += f"<th>{p.month}월<small>{yr}</small></th>"
    head += '<th class="ex">전년비</th>'
    if extra_share:
        head += "<th>당월 비중</th>"
    head += f"<th>{cur_p.year % 100}년 누적<small>1~{cur_p.month}월</small></th></tr>"

    total_cur = None
    if extra_share:
        total_cur = sum(sum(month_stats(df)) for _, df, kind in rows if kind == "normal")

    body = ""
    for label, df, kind in rows:
        act, conf, fc = month_stats(df)
        vals = [month_value(df, p) if p != cur_p else act + conf + fc for p in months]
        vmax = max(vals) if vals and max(vals) > 0 else 1
        ly = month_value(df, cur_p - 12)
        cur_v = act + conf + fc
        yoy = f"{(cur_v / ly - 1) * 100:+.0f}%" if ly > 0 else "-"
        ytd = sum(month_value(df, pd.Period(year=cur_p.year, month=mm, freq="M")) for mm in range(1, cur_p.month)) + act + conf
        cls = {"sub": ' class="subr"', "tot": ' class="tot"'}.get(kind, "")
        body += f"<tr{cls}><td>{label}</td>"
        for p, v in zip(months, vals):
            a = 0.06 + 0.6 * (v / vmax) if v > 0 else 0
            style = f"background:rgba(47,93,138,{a:.2f});" + ("color:#fff;" if a > 0.42 else "")
            ccls = ' class="cur"' if p == cur_p else ""
            body += f'<td{ccls} style="{style}">{fmt_krw(v)}</td>'
        body += f'<td class="ex">{yoy}</td>'
        if extra_share:
            share = f"{cur_v / total_cur * 100:.1f}%" if total_cur else "-"
            body += f"<td>{share if kind != 'tot' else '100%'}</td>"
        body += f"<td><b>{fmt_krw(ytd)}</b></td></tr>"
    return f'<div class="htw"><table class="ht">{head}{body}</table></div>'


with tab_sales:
    months = [cur_p - i for i in range(11, -1, -1)]

    # ── 상품군별 목표 달성 카드
    st.markdown(f'<div class="sec">🎯 {cur_p.month}월 상품군별 목표 달성</div>'
                f'<div class="cap">큰 숫자 = 달성액(실적+확정)과 목표 대비 % · 검은 선 = 목표 · 기준일 {base_date:%m/%d}</div>',
                unsafe_allow_html=True)
    cards = card_html("전체", buy, total_tgt)
    card_groups = [g for g in GRP_ORDER if g in active_groups or g in grp_target]
    for g in card_groups:
        cards += card_html(g, buy[buy["상품군"] == g], grp_target.get(g))
    st.markdown(f'<div class="cards">{cards}</div>'
                '<div class="legend"><i style="background:#2f5d8a"></i>실적(기준일까지 납품)'
                '<i style="background:#3aa59a"></i>확정(기준일 이후 납품 PO)'
                '<i style="background:#9cc9e3"></i>예측(최근 4주 일평균 × PO 없는 남은 날)</div>',
                unsafe_allow_html=True)

    # ── 요약 줄: 최근 수주 / 납품 예정 / 결품 위험
    e1, e2, e3 = st.columns(3)
    recent = buy[buy["발주일"].notna() & (buy["발주일"] <= base_ts)]
    if not recent.empty:
        last_po = recent["발주일"].max()
        today_po = recent[recent["발주일"] == last_po]
        with e1.expander(f"🧾 최근 수주 {last_po:%m/%d} · {fmt_krw(today_po['금액(원)'].sum())}"):
            g = (today_po.groupby("상품군").agg(금액=("금액(원)", "sum"), 수량=("수량(BOX)", "sum"),
                                              납기=("날짜", "max")).reset_index())
            g = g.sort_values("상품군", key=lambda s: s.map(GRP_ORDER.index))
            g["금액"] = g["금액"].map(fmt_krw)
            g["수량"] = g["수량"].fillna(0).map(lambda v: f"{v:,.0f}")
            g["납기"] = g["납기"].dt.strftime("~%m/%d")
            st.dataframe(g, hide_index=True, use_container_width=True)

    fut = buy[buy["날짜"] > base_ts]
    with e2.expander(f"🚚 납품 예정 · {len(fut)}건 · {fmt_krw(fut['금액(원)'].sum())}"):
        if fut.empty:
            st.caption("기준일 이후 납품 예정 PO가 없습니다.")
        else:
            pv = fut.pivot_table(index=fut["날짜"].dt.strftime("%m/%d"), columns="상품군",
                                 values="금액(원)", aggfunc="sum", fill_value=0)
            pv = pv[[c for c in GRP_ORDER if c in pv.columns]]
            pv["합계"] = pv.sum(axis=1)
            st.dataframe(pv.map(fmt_krw), use_container_width=True)

    if INV is not None:
        risk = INV[INV["상태"].isin(["🔴 결품 위험", "🟠 1주 내 PO 예상"])]
        n_red = int((INV["상태"] == "🔴 결품 위험").sum())
        n_or = int((INV["상태"] == "🟠 1주 내 PO 예상").sum())
        with e3.expander(f"📦 쿠팡 재고 · 🔴 {n_red} 🟠 {n_or}"):
            st.dataframe(risk[["상태", "품명", "현재고", "입고예정", "소진예상일"]].assign(
                현재고=lambda d: d["현재고"].round(0), 입고예정=lambda d: d["입고예정"].round(0)),
                hide_index=True, use_container_width=True,
                column_config={"소진예상일": st.column_config.DateColumn(format="MM/DD")})
            st.caption("자세한 내용은 '재고 · 결품' 탭에서 확인하세요.")

    # ── 상품군별 월 매출표
    st.markdown('<div class="sec">📅 상품군별 월 매출 (최근 12개월)</div>'
                '<div class="cap">색이 진할수록 그 행 안에서 매출이 큰 달 · 이번 달은 실적+확정+예측 · '
                '누적은 올해 1월부터 (이번 달은 실적+확정만)</div>', unsafe_allow_html=True)
    split = st.toggle("세부 펼치기 (벤토 모래 → 볼·파쇄 / 기저귀·주방용품 → 브랜드)", value=False)
    rows = []
    for g in active_groups:
        gdf = buy[buy["상품군"] == g]
        rows.append((g, gdf, "normal"))
        if split and g in TYPE_SPLIT_GROUPS:
            for t in sort_types(gdf["유형"].unique()):
                rows.append((f"└ {t}", gdf[gdf["유형"] == t], "sub"))
        if split and g in BRAND_GROUPS:
            for b in [b for b in BRANDS if b in gdf["브랜드"].unique()]:
                rows.append((f"└ {b}", gdf[gdf["브랜드"] == b], "sub"))
    rows.append(("합계", buy, "tot"))
    st.markdown(heat_table(rows, months), unsafe_allow_html=True)

    # ── 채널별 월 매출표 (행마다 색을 따로 매겨 규모 차이가 커도 추이가 보이게)
    st.markdown('<div class="sec">🛒 채널별 월 매출</div>'
                '<div class="cap">채널마다 규모 차이가 커서, 색은 채널(행)별로 따로 매깁니다 · 당월 비중 = 이번 달 예상 기준</div>',
                unsafe_allow_html=True)
    ch_tot = buy[buy["ym"] > cur_p - 12].groupby("공급채널")["금액(원)"].sum().sort_values(ascending=False)
    ch_rows = [(ch, buy[buy["공급채널"] == ch], "normal") for ch in ch_tot.index if ch_tot[ch] > 0]
    ch_rows.append(("합계", buy, "tot"))
    st.markdown(heat_table(ch_rows, months, extra_share=True), unsafe_allow_html=True)


# ─────────────────────────────────────────────
# 2. 재고 · 결품
# ─────────────────────────────────────────────
with tab_inv:
    if stock is None:
        st.warning(f"'{STOCK_SHEET}' 시트를 찾지 못해 재고 계산을 할 수 없습니다.")
    else:
        inv, last_out = INV, LAST_OUT


        st.subheader("쿠팡 VF 재고 · 결품 위험")
        st.caption(
            f"현재고 기준 {stock_date:%m/%d} (벤플 수불)  ·  일평균 출고 = {AVG_INFO['start']:%m/%d}~{AVG_INFO['end']:%m/%d} "
            f"{AVG_INFO['days']}일 평균"
            + (f" (출고 데이터가 {last_out:%m/%d}까지라 {window}일 중 {AVG_INFO['days']}일만 반영)"
               if AVG_INFO['days'] < window else "") + "  ·  "
            "소진예상일 = 현재고 기준일 + (현재고+입고예정) ÷ 일평균  ·  납품 데드라인 = 소진예상일 − 납품 리드타임"
        )

        cnt = inv["상태"].value_counts()
        kk = st.columns(5)
        for i, s in enumerate(["🔴 결품 위험", "🟠 1주 내 PO 예상", "🟡 2주 내 PO 예상", "🟢 정상", "🔵 과재고"]):
            kk[i].metric(s, f"{int(cnt.get(s, 0))}개 SKU")

        f1, f2 = st.columns([3, 2])
        sel_types = f1.multiselect("유형", types_in_stock, default=types_in_stock)
        sel_status = f2.multiselect("상태", sorted(inv["상태"].unique()), default=sorted(inv["상태"].unique()))
        view = inv[inv["유형"].isin(sel_types) & inv["상태"].isin(sel_status)].reset_index(drop=True)

        cols = ["상태", "유형", "품명", "sku id", "현재고", "입고예정", "일평균출고", "현재고_일수", "가용_일수",
                "소진예상일", "리드타임", "데드라인", "남은일"]
        disp = view[cols].copy()
        disp["현재고_일수"] = disp["현재고_일수"].replace(np.inf, np.nan)
        disp["가용_일수"] = disp["가용_일수"].replace(np.inf, np.nan)
        disp[["현재고", "입고예정"]] = disp[["현재고", "입고예정"]].round(0)
        st.caption("👇 행을 클릭하면 아래에 SKU 상세가 나옵니다.")
        ev = st.dataframe(
            disp, hide_index=True, use_container_width=True, height=min(38 * (len(disp) + 1), 640),
            on_select="rerun", selection_mode="single-row", key="inv_table",
            column_config={
                "sku id": st.column_config.NumberColumn("SKU", format="%d"),
                "현재고": st.column_config.NumberColumn(format="localized"),
                "입고예정": st.column_config.NumberColumn(format="localized"),
                "일평균출고": st.column_config.NumberColumn(format="%.1f"),
                "현재고_일수": st.column_config.NumberColumn("현재고만(일)", format="%.0f"),
                "가용_일수": st.column_config.NumberColumn("입고포함(일)", format="%.0f"),
                "소진예상일": st.column_config.DateColumn(format="MM/DD"),
                "리드타임": st.column_config.NumberColumn("납품 리드타임", format="%d"),
                "데드라인": st.column_config.DateColumn("납품 데드라인", format="MM/DD"),
                "남은일": st.column_config.NumberColumn("남은 일수", format="%d"),
            })

        # ── SKU 상세
        st.markdown("---")
        sel_rows = getattr(getattr(ev, "selection", None), "rows", []) or []
        options = view["sku id"].tolist()
        if not options:
            st.info("조건에 맞는 SKU가 없습니다.")
        else:
            default_idx = sel_rows[0] if sel_rows and sel_rows[0] < len(options) else 0
            sku = st.selectbox(
                "SKU 상세", options, index=default_idx,
                format_func=lambda s: f"[{sku_names.loc[s, '유형'] if s in sku_names.index else ''}] "
                                      f"{sku_names.loc[s, '품명'] if s in sku_names.index else s} ({s})")
            r = view[view["sku id"] == sku].iloc[0]

            d1, d2, d3, d4 = st.columns(4)
            d1.metric("현재고", f"{r['현재고']:,.0f}")
            d2.metric("입고예정", f"{r['입고예정']:,.0f}")
            d3.metric(f"일평균 출고 ({AVG_INFO['start']:%m/%d}~{AVG_INFO['end']:%m/%d})", f"{r['일평균출고']:,.1f}")
            d4.metric("상태", r["상태"], f"데드라인 {r['데드라인']:%m/%d}" if pd.notna(r["데드라인"]) else None,
                      delta_color="off")

            g1, g2 = st.columns(2)
            with g1:
                so = out[out["sku id"] == sku].groupby("날짜")["출고량"].sum()
                if not so.empty:
                    idx = pd.date_range(last_out - pd.Timedelta(days=119), last_out)
                    so = so.reindex(idx, fill_value=0)
                    fig = go.Figure()
                    fig.add_scatter(x=so.index, y=so.values, name="일 출고", mode="lines", line=dict(width=1))
                    fig.add_scatter(x=so.index, y=so.rolling(7, min_periods=1).mean(), name="7일 평균",
                                    mode="lines", line=dict(width=3))
                    fig.update_layout(title="일별 출고 (최근 120일)", height=340,
                                      legend=dict(orientation="h", y=-0.2), margin=dict(t=50, b=10))
                    st.plotly_chart(fig, use_container_width=True)
                else:
                    st.info("출고 기록이 없습니다.")

            with g2:
                # 재고 예상 곡선: 현재고에서 일평균만큼 줄고, RAW_매입의 기준일 이후 납품 예정분이 더해짐
                po = buy[(buy["sku id"] == sku)]
                fut = po[po["날짜"] > stock_date].groupby("날짜")["수량(BOX)"].sum()
                days = pd.date_range(stock_date, stock_date + pd.Timedelta(days=60))
                level, lv = [], float(r["현재고"])
                for d in days:
                    if d != stock_date:
                        lv -= r["일평균출고"]
                    lv += float(fut.get(d, 0))
                    level.append(lv)
                fig = go.Figure()
                fig.add_scatter(x=days, y=level, name="예상 재고", mode="lines", fill="tozeroy")
                if len(fut):
                    fig.add_bar(x=fut.index, y=fut.values, name="납품 예정(PO)", opacity=0.6)
                fig.add_hline(y=0, line_dash="dot")
                if pd.notna(r["데드라인"]):
                    fig.add_vline(x=r["데드라인"], line_dash="dash", line_color="red")
                fig.update_layout(title="쿠팡 재고 예상 (60일)", height=340,
                                  legend=dict(orientation="h", y=-0.2), margin=dict(t=50, b=10))
                st.plotly_chart(fig, use_container_width=True)
                if len(fut) and abs(fut.sum() - r["입고예정"]) > 0.5:
                    st.caption(f"※ RAW_매입의 납품 예정 합계({fut.sum():,.0f})와 재고 시트의 입고예정"
                               f"({r['입고예정']:,.0f})이 다릅니다. 곡선은 RAW_매입 기준입니다.")

            hist = po.assign(**{"금액(원)": po["금액(원)"].round(0)}).sort_values("날짜", ascending=False)[["날짜", "발주일", "품목", "수량(BOX)", "금액(원)", "입고처"]].head(30)
            with st.expander(f"쿠팡 PO 이력 (최근 {len(hist)}건)"):
                st.dataframe(hist, hide_index=True, use_container_width=True,
                             column_config={"날짜": st.column_config.DateColumn("납품일", format="YYYY-MM-DD"),
                                            "발주일": st.column_config.DateColumn(format="YYYY-MM-DD"),
                                            "수량(BOX)": st.column_config.NumberColumn(format="localized"),
                                            "금액(원)": st.column_config.NumberColumn(format="localized")})


# ─────────────────────────────────────────────
# 원재료 발주
# ─────────────────────────────────────────────
RAW_HORIZON = 150


def split_inbound(inb: pd.DataFrame, start, lead, qty_col):
    """입고예정 정리.
    - 새 양식(발주일 있음): 입고일이 빈 발주는 예정일이 지나도 '입고 대기'로 계산(오늘 들어온다고 봄)하고 지연으로 표시.
      예정일이 비면 발주일 + 리드타임.
    - 예전 양식(발주일 없음): 현재고 날짜 이전 입고예정은 이미 현재고에 포함됐다고 보고 뺌.
    → (arrivals, included, delayed, undated)"""
    inb = inb.copy()
    od = pd.to_datetime(inb["발주일"], errors="coerce") if "발주일" in inb.columns else pd.Series(pd.NaT, index=inb.index)
    # 입고예정은 '입고완료'로 바꾸기 전까지 계속 입고 대기로 봄 (날짜가 지나도 자동으로 빼지 않음)
    explicit = pd.Series(True, index=inb.index)
    inb["날짜"] = pd.to_datetime(inb["날짜"], errors="coerce").fillna(od + pd.Timedelta(days=int(lead)))
    undated = inb[inb["날짜"].isna()]
    keep = inb["날짜"].notna()
    inb, explicit = inb[keep], explicit[keep]
    dn = inb["날짜"].dt.normalize()
    included = inb[(~explicit) & (dn <= start)]
    delayed = inb[explicit & (dn < base_ts)]
    use = inb[explicit | (dn > start)]
    arrivals = {}
    for d, q in zip(use["날짜"], use[qty_col]):
        d = max(d.normalize(), base_ts, start)
        arrivals[d] = arrivals.get(d, 0) + float(q)
    return arrivals, included, delayed, undated


def raw_plan(mat: str, rows: pd.DataFrame):
    rows = rows.copy()
    rows["날짜"] = pd.to_datetime(rows["날짜"], errors="coerce")
    rows = rows[(rows["원재료"] == mat) & rows["수량(톤)"].notna()]
    st_rows = rows[rows["구분"] == "현재고"]
    # 현재고: ERP(실재고량 시트) 최신값과 재고입고관리 현재고 중 날짜가 더 최근인 것 (같은 날이면 직접 입력값)
    erp = raw_erp.get(mat)
    erp = erp[erp.index <= base_ts] if erp is not None else None
    cand = []
    if erp is not None and len(erp):
        cand.append((erp.index[-1].normalize(), 0, float(erp.iloc[-1]), "ERP (실재고량 시트)"))
    if len(st_rows):
        srow = st_rows.sort_values("날짜", na_position="first").iloc[-1]
        d = srow["날짜"].normalize() if pd.notna(srow["날짜"]) else base_ts
        cand.append((d, 1, float(srow["수량(톤)"]), "시트 직접 입력"))
    if not cand:
        return None
    start, _, stock0, stock_src = max(cand)

    inb = rows[rows["구분"] == "입고예정"]
    inb = inb[~inb["비고"].astype(str).str.contains("완료", na=False)]
    arrivals, included, delayed, undated = split_inbound(inb, start, raw_lead, "수량(톤)")

    # 하루 사용량: ERP 일자별 재고가 있으면 '재고 감소량'(입고일 제외), 없으면 제품 납품 톤 ÷ 수율
    usage_src = "제품 납품 톤"
    daily = None
    if erp is not None and len(erp) >= 2:
        e_end = erp.index[-1]
        ew = erp[erp.index > e_end - pd.Timedelta(days=raw_window)]
        if len(ew) >= min(raw_window, 30) * 0.8:
            dec = (-ew.diff()).clip(lower=0).sum()
            daily = float(dec) / max((ew.index[-1] - ew.index[0]).days, 1)
            usage_src = f"ERP 재고 감소량 ({ew.index[0]:%m/%d}~{ew.index[-1]:%m/%d})"
    if daily is None:
        prod = buy[(buy["구분"] == "제품") & (buy["유형"] == mat) & (buy["날짜"] <= base_ts)
                   & (buy["날짜"] > base_ts - pd.Timedelta(days=raw_window))]
        daily = float(prod["수량(톤)"].sum()) / raw_window / raw_yield
    safety = daily * raw_safety
    days = pd.date_range(start, periods=RAW_HORIZON + 1)

    def sim(arr):
        # 재고는 0 밑으로 내려가지 않음 (모자란 만큼은 생산을 못 한 것으로 봄)
        lv, res = stock0, []
        for i, d in enumerate(days):
            if i > 0:
                lv = max(lv - daily, 0.0)
            lv += arr.get(d, 0)
            res.append(lv)
        return np.array(res)

    base_traj = sim(arrivals)
    neg = np.where(base_traj <= 0)[0] if daily > 0 else []
    runout = days[neg[0]] if len(neg) else None

    # 오늘 발주해도 리드타임 안에는 못 받으므로, 그 기간의 부족은 '발주로 못 막는 부족'으로 따로 셈
    earliest = base_ts + pd.Timedelta(days=int(raw_lead))
    in_lead = days < earliest
    gap_in_lead = int(((base_traj <= 0) & in_lead).sum()) if daily > 0 else 0
    low_in_lead = bool(((base_traj < safety) & in_lead).any())

    arr2, planned, last_arrive = dict(arrivals), [], earliest - pd.Timedelta(days=1)
    if daily > 0:
        for _ in range(8):
            traj = sim(arr2)
            cand = [i for i in np.where(traj < safety)[0] if days[i] > last_arrive]
            if not cand:
                break
            need = days[cand[0]]
            order = max(need - pd.Timedelta(days=int(raw_lead)), base_ts)
            arrive = order + pd.Timedelta(days=int(raw_lead))
            arr2[arrive] = arr2.get(arrive, 0) + raw_unit[mat]
            planned.append({"발주일": order, "입고예정일": arrive, "수량(톤)": raw_unit[mat],
                            "재고가 안전재고 아래로": need})
            last_arrive = arrive
            if arrive > days[-1]:
                break
    return {"start": start, "stock0": stock0, "stock_src": stock_src, "usage_src": usage_src,
            "erp_negative": stock_src.startswith("ERP") and stock0 < 0,
            "arrivals": arrivals, "undated": undated, "daily": daily,
            "included": included, "delayed": delayed,
            "safety": safety, "days": days, "base": base_traj, "plan_traj": sim(arr2), "runout": runout,
            "planned": planned, "gap_in_lead": gap_in_lead, "low_in_lead": low_in_lead, "earliest": earliest}


with tab_raw:
    st.subheader("원재료(벤토나이트) 발주 필요 시기")
    st.caption("입고되면 그 줄의 구분을 '입고완료'로 바꾸고 현재고 수량·날짜를 고치세요. 발주하면 구분 '발주완료', 날짜는 발주일로 한 줄 추가하면 됩니다 (입고일 = 발주일 + 리드타임).")
    st.caption(
        f"현재고 = ERP 일자별 재고(실재고량 시트)와 재고입고관리 현재고 중 최신  ·  "
        f"하루 사용량 = ERP 재고 감소량 최근 {raw_window}일 평균 (ERP 값이 없으면 제품 납품 톤 ÷ 수율 {raw_yield:g})  ·  "
        f"발주 → 공장 입고 {raw_lead}일  ·  안전재고 {raw_safety}일분  ·  "
        "발주 필요일 = 재고가 안전재고 아래로 내려가는 날 − 리드타임.  "
        "평택 완제품 재고 변화는 반영하지 않습니다 (설정은 '데이터 설정' 탭)."
    )
    if raw_mat_xl is None and not raw_erp:
        st.error(
            f"⚠️ 올린 엑셀에 '{RAW_SHEET}' 시트가 없어, 숨겨진 요약 시트의 현재고만 임시로 쓰고 있습니다 "
            f"(입고 예정분 없음 → 결과가 틀립니다). '{RAW_SHEET}' 시트가 있는 최신 엑셀을 저장한 뒤 다시 올려 주세요."
        )
    else:
        st.success(f"'{RAW_SHEET}' 시트에서 원재료 현재고·입고예정을 읽었습니다.")
    for mat in RAW_MATS:
        P = raw_plan(mat, raw_rows)
        st.markdown(f"#### 벤토나이트 {mat}")
        if P is None:
            st.info(f"{mat} 원재료 현재고가 없습니다. '데이터 설정' 탭 표나 엑셀 '{RAW_SHEET}' 시트에 넣어 주세요.")
            continue
        planned = P["planned"]
        nxt = planned[0] if planned else None
        if P["daily"] <= 0:
            status = "⚪ 최근 사용량 없음"
        elif P["gap_in_lead"]:
            status = (f"🔴 약 {P['gap_in_lead']}일 재고 공백 예상"
                      + (f" · 다음 발주 {nxt['발주일']:%m/%d}까지 {nxt['수량(톤)']}톤" if nxt else ""))
        elif nxt is None:
            status = f"🟢 {RAW_HORIZON}일 안에 추가 발주 불필요"
        elif (nxt["발주일"] - base_ts).days <= 0:
            status = f"🟠 오늘 발주 필요 ({nxt['수량(톤)']}톤 → {nxt['입고예정일']:%m/%d} 입고)"
        elif (nxt["발주일"] - base_ts).days <= 7:
            status = f"🟠 {nxt['발주일']:%m/%d}까지 발주 ({(nxt['발주일'] - base_ts).days}일 남음)"
        else:
            status = f"🟢 {nxt['발주일']:%m/%d}까지 발주 ({(nxt['발주일'] - base_ts).days}일 남음)"
        st.markdown(f"**{status}**")
        if P["gap_in_lead"]:
            st.error(f"🔴 앞으로 {raw_lead}일({P['earliest']:%m/%d}) 안에 약 {P['gap_in_lead']}일 재고 공백이 예상됩니다. "
                     "지금 발주해도 그 전에는 못 받으니, 이미 발주한 물량의 입고를 앞당기거나 생산 계획을 조정해야 합니다.")
        elif P["low_in_lead"]:
            st.caption(f"⚠️ {P['earliest']:%m/%d} 전에 재고가 안전재고 아래로 잠깐 내려갑니다 (재고 공백은 없음).")

        m1, m2, m3, m4, m5 = st.columns(5)
        cover = P["stock0"] / P["daily"] if P["daily"] > 0 else np.inf
        m1.metric(f"현재고 ({P['start']:%m/%d})", f"{P['stock0']:,.0f}톤",
                  f"{cover:,.1f}일분" if np.isfinite(cover) else None, delta_color="off")
        m2.metric("입고 예정 (확정)", f"{sum(P['arrivals'].values()):,.0f}톤",
                  f"{len(P['arrivals'])}건", delta_color="off")
        m3.metric("하루 사용량", f"{P['daily']:,.1f}톤", f"월 {P['daily'] * 30:,.0f}톤", delta_color="off")
        m4.metric("소진 예상일 (추가 발주 없을 때)", f"{P['runout']:%m/%d}" if P["runout"] is not None else "-",
                  f"{(P['runout'] - base_ts).days}일 뒤" if P["runout"] is not None else f"{RAW_HORIZON}일 이상",
                  delta_color="off")
        m5.metric("다음 발주 필요일", f"{nxt['발주일']:%m/%d}" if nxt else "-",
                  f"{nxt['수량(톤)']}톤" if nxt else None, delta_color="off")

        st.caption(f"현재고 출처: {P['stock_src']}  ·  하루 사용량 출처: {P['usage_src']}")
        if P["erp_negative"]:
            st.warning(f"ERP 재고가 {P['stock0']:,.1f}톤(마이너스)입니다. 입고 등록이 빠졌을 가능성이 큽니다. "
                       "ERP에 입고를 등록하거나, 재고입고관리에 같은 날짜로 실제 현재고를 넣으면 그 값을 씁니다.")
        if len(P["undated"]):
            st.warning(f"입고일이 비어 있는 입고예정 {len(P['undated'])}건({P['undated']['수량(톤)'].sum():,.0f}톤)은 "
                       "계산에서 뺐습니다. 날짜를 넣어 주세요.")
        if len(P["included"]):
            st.caption("✔️ 현재고 날짜 이전 입고분은 현재고에 이미 들어 있다고 보고 뺐습니다: "
                       + ", ".join(f"{d:%m/%d} {q:,.0f}톤" for d, q in zip(P["included"]["날짜"], P["included"]["수량(톤)"])))
        if len(P["delayed"]):
            st.warning("⚠ 입고 지연: " + ", ".join(f"{d:%m/%d} 예정 {q:,.0f}톤" for d, q in
                                                  zip(P["delayed"]["날짜"], P["delayed"]["수량(톤)"]))
                       + " — 아직 입고완료가 아니라 오늘 들어온다고 보고 계산합니다. 들어왔으면 구분을 '입고완료'로, 늦어지면 날짜를 고쳐 주세요.")
        if P["start"] < base_ts - pd.Timedelta(days=3):
            st.caption(f"⚠️ 현재고 기준일({P['start']:%m/%d})이 기준일보다 오래됐습니다. 최신 재고로 바꿔 주세요.")

        g1, g2 = st.columns([3, 2])
        with g1:
            fig = go.Figure()
            fig.add_scatter(x=P["days"], y=P["base"], name="확정 입고만", mode="lines", line=dict(width=2))
            if planned:
                fig.add_scatter(x=P["days"], y=P["plan_traj"], name="권장 발주 포함", mode="lines",
                                line=dict(width=2, dash="dash"))
            if P["arrivals"]:
                fig.add_bar(x=list(P["arrivals"].keys()), y=list(P["arrivals"].values()), name="입고 예정",
                            opacity=0.55)
            if planned:
                fig.add_bar(x=[p["입고예정일"] for p in planned], y=[p["수량(톤)"] for p in planned],
                            name="권장 발주 입고", opacity=0.35)
            fig.add_hline(y=P["safety"], line_dash="dot", annotation_text=f"안전재고 {P['safety']:,.0f}톤")
            fig.add_hline(y=0, line_color="red", line_width=1)
            fig.update_layout(title=f"벤토나이트 {mat} 원재료 재고 예상 ({RAW_HORIZON}일, 톤)", height=360,
                              legend=dict(orientation="h", y=-0.18), margin=dict(t=50, b=10))
            st.plotly_chart(fig, use_container_width=True)
        with g2:
            st.markdown("**권장 발주 일정**")
            if planned:
                pdf = pd.DataFrame(planned)
                st.dataframe(
                    pdf[["발주일", "입고예정일", "수량(톤)", "재고가 안전재고 아래로"]], hide_index=True,
                    use_container_width=True,
                    column_config={"발주일": st.column_config.DateColumn(format="MM/DD"),
                                   "입고예정일": st.column_config.DateColumn(format="MM/DD"),
                                   "재고가 안전재고 아래로": st.column_config.DateColumn("안전재고 미달일", format="MM/DD")})
            else:
                st.caption("앞으로 추가 발주가 필요하지 않습니다.")
            if P["daily"] > 0:
                st.caption(f"발주 단위별 버티는 기간: 220톤 ≈ {220 / P['daily']:,.0f}일, "
                           f"330톤 ≈ {330 / P['daily']:,.0f}일")
        st.markdown("---")


# ─────────────────────────────────────────────
# 두부모래 발주 시뮬레이터
# ─────────────────────────────────────────────
def plan_stock(stock0, start, arrivals, daily, lead, safety_days, unit, horizon=150):
    """재고 예상 + 권장 발주 일정. 재고는 0 밑으로 안 내려감(모자란 날 = 공백)"""
    days = pd.date_range(start, periods=horizon + 1)
    safety = daily * safety_days

    def sim(arr):
        lv, res = stock0, []
        for i, d in enumerate(days):
            if i > 0:
                lv = max(lv - daily, 0.0)
            lv += arr.get(d, 0)
            res.append(lv)
        return np.array(res)

    base_traj = sim(arrivals)
    neg = np.where(base_traj <= 0)[0] if daily > 0 else []
    runout = days[neg[0]] if len(neg) else None
    earliest = base_ts + pd.Timedelta(days=int(lead))
    in_lead = days < earliest
    gap_in_lead = int(((base_traj <= 0) & in_lead).sum()) if daily > 0 else 0

    arr2, planned, last_arrive = dict(arrivals), [], earliest - pd.Timedelta(days=1)
    if daily > 0:
        for _ in range(8):
            traj = sim(arr2)
            cand = [i for i in np.where(traj < safety)[0] if days[i] > last_arrive]
            if not cand:
                break
            need = days[cand[0]]
            order = max(need - pd.Timedelta(days=int(lead)), base_ts)
            arrive = order + pd.Timedelta(days=int(lead))
            arr2[arrive] = arr2.get(arrive, 0) + unit
            planned.append({"발주일": order, "입고예정일": arrive, "수량": unit, "안전재고 미달일": need})
            last_arrive = arrive
            if arrive > days[-1]:
                break
    return {"days": days, "base": base_traj, "plan_traj": sim(arr2), "runout": runout, "planned": planned,
            "safety": safety, "gap_in_lead": gap_in_lead, "earliest": earliest, "daily": daily}


def plan_status(P):
    nxt = P["planned"][0] if P["planned"] else None
    if P["daily"] <= 0:
        return "⚪ 출고 없음"
    if P["gap_in_lead"]:
        return f"🔴 {P['gap_in_lead']}일 결품 예상"
    if nxt is None:
        return "🟢 발주 불필요"
    left = (nxt["발주일"] - base_ts).days
    if left <= 0:
        return "🟠 오늘 발주"
    if left <= 7:
        return f"🟠 {left}일 내 발주"
    return f"🟢 {left}일 남음"


with tab_tofu:
    st.subheader("두부모래 발주 시뮬레이터")
    st.caption("입고되면 그 줄의 구분을 '입고완료'로 바꾸고 현재고 수량·날짜를 고치세요. 발주하면 구분 '발주완료', 날짜는 발주일로 한 줄 추가하면 됩니다 (입고일 = 발주일 + 리드타임).")
    if tofu_xl is None:
        st.error(f"⚠️ 엑셀에 '{RAW_SHEET}' 시트가 없어 요약 시트 현재고만 쓰고 있습니다 (입고예정 없음 → 결과가 틀립니다).")
    tofu_skus = []
    if stock is not None:
        tofu_skus = [(int(r["sku id"]), r["품명"]) for _, r in stock[stock["유형"] == "두부"].iterrows()]
    if not tofu_skus:
        tofu_skus = [(int(k), v) for k, v in out[out["유형"] == "두부"].groupby("sku id")["품명"].last().items()]

    end = min(stock_date if stock_date is not None else out["날짜"].max(), out["날짜"].max())
    t_start = end - pd.Timedelta(days=tofu_window - 1)
    st.caption(
        f"재고 = 평택 재고{' + 쿠팡 VF 현재고' if tofu_incl_vf else ''} + 입고예정  ·  "
        f"하루 출고 = 쿠팡 소비자 출고 {t_start:%m/%d}~{end:%m/%d} 평균  ·  발주 → 물류 입고 {tofu_lead}일  ·  "
        f"안전재고 {tofu_safety}일분  ·  발주 단위 {tofu_unit:,}박스 (설정은 '데이터 설정' 탭)"
    )

    trows = tofu_rows.copy()
    trows["맛"] = trows["품목"].map(flavor_of)
    trows["날짜"] = pd.to_datetime(trows["날짜"], errors="coerce")
    plans, summary = {}, []
    for sku, name in tofu_skus:
        fl = flavor_of(name)
        rows = trows[(trows["맛"] == fl) & trows["수량(박스)"].notna()]
        cur = rows[rows["구분"] == "현재고"].sort_values("날짜", na_position="first")
        wh = float(cur["수량(박스)"].iloc[-1]) if len(cur) else 0.0
        start = cur["날짜"].iloc[-1].normalize() if len(cur) and pd.notna(cur["날짜"].iloc[-1]) else base_ts
        vf = 0.0
        if tofu_incl_vf and stock is not None:
            hit = stock.loc[stock["sku id"] == sku, "현재고"]
            vf = float(hit.iloc[0]) if len(hit) else 0.0
        inb = rows[(rows["구분"] == "입고예정") & ~rows["비고"].astype(str).str.contains("완료", na=False)]
        arrivals, included, delayed, undated_df = split_inbound(inb, start, tofu_lead, "수량(박스)")
        undated = int(len(undated_df))
        so = out[(out["sku id"] == sku) & (out["날짜"] >= t_start) & (out["날짜"] <= end)]["출고량"].sum()
        daily = float(so) / tofu_window
        P = plan_stock(wh + vf, start, arrivals, daily, tofu_lead, tofu_safety, int(tofu_unit))
        P.update(sku=sku, name=name, flavor=fl, wh=wh, vf=vf, arrivals=arrivals, start=start, undated=undated,
                 included=included, delayed=delayed)
        plans[sku] = P
        nxt = P["planned"][0] if P["planned"] else None
        total = wh + vf
        summary.append({
            "상태": plan_status(P), "품목": name, "평택 재고": wh, "쿠팡 VF": vf if tofu_incl_vf else np.nan,
            "입고예정": sum(arrivals.values()), "하루 출고": daily,
            "재고 일수": (total / daily) if daily > 0 else np.nan,
            "입고 포함 일수": ((total + sum(arrivals.values())) / daily) if daily > 0 else np.nan,
            "소진 예상일": P["runout"], "다음 발주일": nxt["발주일"] if nxt else pd.NaT,
            "권장 수량": nxt["수량"] if nxt else np.nan,
            "지연 입고": f"⚠ {len(delayed)}건" if len(delayed) else "", "sku": sku,
        })

    sdf = pd.DataFrame(summary).sort_values("다음 발주일", na_position="last").reset_index(drop=True)
    n_red = int(sdf["상태"].str.startswith("🔴").sum())
    n_or = int(sdf["상태"].str.startswith("🟠").sum())
    k1, k2, k3 = st.columns(3)
    k1.metric("🔴 결품 예상", f"{n_red}개 품목")
    k2.metric("🟠 1주 내 발주", f"{n_or}개 품목")
    k3.metric("합계 권장 발주 (다음 1회)", f"{sdf['권장 수량'].sum():,.0f}박스")

    st.caption("👇 행을 클릭하면 아래에 품목별 재고 예상이 나옵니다.")
    ev = st.dataframe(
        sdf.drop(columns="sku"), hide_index=True, use_container_width=True, on_select="rerun",
        selection_mode="single-row", key="tofu_table",
        column_config={
            "평택 재고": st.column_config.NumberColumn(format="localized"),
            "쿠팡 VF": st.column_config.NumberColumn(format="localized"),
            "입고예정": st.column_config.NumberColumn(format="localized"),
            "하루 출고": st.column_config.NumberColumn(format="%.1f"),
            "재고 일수": st.column_config.NumberColumn(format="%.0f"),
            "입고 포함 일수": st.column_config.NumberColumn(format="%.0f"),
            "소진 예상일": st.column_config.DateColumn(format="MM/DD"),
            "다음 발주일": st.column_config.DateColumn(format="MM/DD"),
            "권장 수량": st.column_config.NumberColumn(format="localized"),
        })

    sel = getattr(getattr(ev, "selection", None), "rows", []) or []
    if len(sdf):
        idx0 = sel[0] if sel and sel[0] < len(sdf) else 0
        sku = st.selectbox("품목 상세", sdf["sku"].tolist(), index=idx0,
                           format_func=lambda s: plans[s]["name"], key="tofu_pick")
        P = plans[sku]
        st.markdown(f"#### {P['name']}  ·  {plan_status(P)}")
        if P["gap_in_lead"]:
            st.error(f"앞으로 {tofu_lead}일({P['earliest']:%m/%d}) 안에 약 {P['gap_in_lead']}일 결품이 예상됩니다. "
                     "지금 발주해도 그 전에는 못 받으니, 입고를 앞당기거나 쿠팡 PO 대응을 조정해야 합니다.")
        if P["undated"]:
            st.warning(f"입고일이 비어 있는 입고예정 {P['undated']}건은 계산에서 뺐습니다.")
        if len(P["included"]):
            st.caption("✔️ 현재고 날짜 이전 입고분은 현재고에 이미 들어 있다고 보고 뺐습니다: "
                       + ", ".join(f"{d:%m/%d} {q:,.0f}박스" for d, q in zip(P["included"]["날짜"], P["included"]["수량(박스)"])))
        if len(P["delayed"]):
            st.warning("⚠ 입고 지연: " + ", ".join(f"{d:%m/%d} 예정 {q:,.0f}박스" for d, q in
                                                  zip(P["delayed"]["날짜"], P["delayed"]["수량(박스)"]))
                       + " — 아직 입고완료가 아니라 오늘 들어온다고 보고 계산합니다. 들어왔으면 구분을 '입고완료'로, 늦어지면 날짜를 고쳐 주세요.")
        if P["wh"] < 0:
            st.warning(f"평택 현재고가 {P['wh']:,.0f}박스(마이너스)입니다. 입고 반영이 빠졌는지 확인해 주세요.")
        nxt = P["planned"][0] if P["planned"] else None
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric(f"평택 재고 ({P['start']:%m/%d})", f"{P['wh']:,.0f}")
        m2.metric("쿠팡 VF 현재고", f"{P['vf']:,.0f}" if tofu_incl_vf else "제외")
        m3.metric("입고 예정", f"{sum(P['arrivals'].values()):,.0f}", f"{len(P['arrivals'])}건", delta_color="off")
        m4.metric("하루 출고", f"{P['daily']:,.1f}", f"월 {P['daily'] * 30:,.0f}", delta_color="off")
        m5.metric("다음 발주일", f"{nxt['발주일']:%m/%d}" if nxt else "-",
                  f"{nxt['수량']:,}박스 → {nxt['입고예정일']:%m/%d} 입고" if nxt else None, delta_color="off")
        g1, g2 = st.columns([3, 2])
        with g1:
            fig = go.Figure()
            fig.add_scatter(x=P["days"], y=P["base"], name="확정 입고만", mode="lines", line=dict(width=2))
            if P["planned"]:
                fig.add_scatter(x=P["days"], y=P["plan_traj"], name="권장 발주 포함", mode="lines",
                                line=dict(width=2, dash="dash"))
            if P["arrivals"]:
                fig.add_bar(x=list(P["arrivals"].keys()), y=list(P["arrivals"].values()), name="입고 예정", opacity=0.55)
            if P["planned"]:
                fig.add_bar(x=[p["입고예정일"] for p in P["planned"]], y=[p["수량"] for p in P["planned"]],
                            name="권장 발주 입고", opacity=0.35)
            fig.add_hline(y=P["safety"], line_dash="dot", annotation_text=f"안전재고 {P['safety']:,.0f}")
            fig.add_hline(y=0, line_color="red", line_width=1)
            fig.update_layout(title="재고 예상 (150일, 박스)", height=360,
                              legend=dict(orientation="h", y=-0.18), margin=dict(t=50, b=10))
            st.plotly_chart(fig, use_container_width=True)
        with g2:
            st.markdown("**권장 발주 일정**")
            if P["planned"]:
                st.dataframe(pd.DataFrame(P["planned"]), hide_index=True, use_container_width=True,
                             column_config={"발주일": st.column_config.DateColumn(format="MM/DD"),
                                            "입고예정일": st.column_config.DateColumn(format="MM/DD"),
                                            "안전재고 미달일": st.column_config.DateColumn(format="MM/DD"),
                                            "수량": st.column_config.NumberColumn("수량(박스)", format="localized")})
            else:
                st.caption("150일 안에 추가 발주가 필요하지 않습니다.")
            if P["daily"] > 0:
                st.caption(f"발주 1회({tofu_unit:,}박스)로 버티는 기간 ≈ {tofu_unit / P['daily']:,.0f}일")

    st.markdown("---")
    st.markdown("#### 마이티펫 두부모래 (네이버 · 글로브 직송)")
    st.caption("공장에서 네이버로 바로 가서 재고가 없으므로, 직송 이력과 다음 예정만 봅니다. "
               "재고입고관리 시트의 마이티펫 입고예정은 매출 탭에 '확정' 매출로 반영됩니다.")
    hist_dates = mp_hist.groupby("날짜")["수량(BOX)"].sum()
    cycle = hist_dates.index.to_series().diff().dt.days.dropna()
    nxt_mp = mp_plan.sort_values("날짜").iloc[0] if len(mp_plan) else None
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("지난 직송", f"{hist_dates.index[-1]:%m/%d}" if len(hist_dates) else "-",
              f"{hist_dates.iloc[-1]:,.0f}박스" if len(hist_dates) else None, delta_color="off")
    c2.metric("평균 주기", f"{cycle.mean():.0f}일" if len(cycle) else "-",
              f"최근 {len(hist_dates)}회 기준" if len(cycle) else None, delta_color="off")
    if nxt_mp is not None:
        c3.metric("다음 직송 예정", f"{nxt_mp['날짜']:%m/%d}", f"{nxt_mp['수량']:,.0f}박스", delta_color="off")
        c4.metric("예상 매출", fmt_krw(nxt_mp["수량"] * mp_price), f"박스당 {mp_price:,.0f}원 (지난 단가)",
                  delta_color="off")
    else:
        guess = hist_dates.index[-1] + pd.Timedelta(days=round(cycle.mean())) if len(cycle) else None
        while guess is not None and guess < base_ts and cycle.mean() > 0:
            guess += pd.Timedelta(days=round(cycle.mean()))
        c3.metric("다음 직송 예정", "시트에 없음", f"주기로 보면 {guess:%m/%d} 무렵" if guess is not None else None,
                  delta_color="off")
        c4.metric("예상 매출", "-")
    rows_mp = [{"날짜": d, "수량(박스)": q, "구분": "직송 완료", "금액(원)": mp_hist[mp_hist["날짜"] == d]["금액(원)"].sum()}
               for d, q in hist_dates.items()]
    rows_mp += [{"날짜": r["날짜"], "수량(박스)": r["수량"], "구분": "직송 예정", "금액(원)": r["수량"] * mp_price}
                for _, r in mp_plan.iterrows()]
    if rows_mp:
        st.dataframe(pd.DataFrame(rows_mp).sort_values("날짜", ascending=False), hide_index=True,
                     use_container_width=True,
                     column_config={"날짜": st.column_config.DateColumn(format="YYYY-MM-DD"),
                                    "수량(박스)": st.column_config.NumberColumn(format="localized"),
                                    "금액(원)": st.column_config.NumberColumn(format="localized")})


# ─────────────────────────────────────────────
# 3. 데이터 점검 (설정 탭 아래)
# ─────────────────────────────────────────────
with tab_set:
    st.markdown("---")
    st.subheader("데이터 점검")
    st.caption("숫자가 이상할 때 먼저 확인할 것들입니다. 대시보드는 엑셀 내용을 그대로 계산합니다.")

    a, b, c = st.columns(3)
    stale = (base_ts - out["날짜"].max()).days
    a.metric("출고 데이터 마지막 날짜", f"{out['날짜'].max():%m/%d}", f"기준일보다 {stale}일 전" if stale > 0 else "최신",
             delta_color="inverse" if stale > 3 else "off")
    b.metric("목표매출 행", f"{len(target)}개월 읽음" if target else "못 읽음")
    c.metric("재고 현황 시트", f"{len(stock)}개 SKU" if stock is not None else "없음")

    dup = buy[buy.drop(columns=["ym"], errors="ignore").duplicated(keep=False)]
    with st.expander(f"RAW_매입 완전 중복 행: {len(dup)}행 (매출에 그대로 포함됨)"):
        st.caption("같은 날 같은 수량의 PO가 실제로 여러 건이면 정상입니다. 입력 실수면 엑셀에서 지워 주세요.")
        st.dataframe(dup[["날짜", "품목", "유형", "수량(BOX)", "금액(원)", "입고처", "발주일"]], hide_index=True,
                     use_container_width=True)

    no_amt = buy[(buy["금액(원)"] == 0)]
    with st.expander(f"금액이 비었거나 0인 행: {len(no_amt)}행"):
        st.dataframe(no_amt[["날짜", "품목", "유형", "수량(BOX)", "입고처", "비고"]], hide_index=True,
                     use_container_width=True)

    unm = (buy[buy["sku id"].isna() & (buy["공급채널"] == "쿠팡")]
           .groupby(["유형", "품목"]).agg(건수=("날짜", "size"), 마지막=("날짜", "max")).reset_index())
    with st.expander(f"SKU와 연결 안 된 쿠팡 품목: {len(unm)}개"):
        st.caption("RAW_매입 품목명이 출고/재고 시트 품명과 달라 SKU를 못 찾은 경우입니다. "
                   "출고 기록이 없는 신규 품목이면 정상입니다.")
        st.dataframe(unm, hide_index=True, use_container_width=True)


# ─────────────────────────────────────────────
# 0. 일일 보고 (메일 보고 1~5번 구성 그대로)
# ─────────────────────────────────────────────
REP_ITEMS = []  # PDF용: 화면에 그린 순서대로 (종류, 내용…) 기록


def rep(kind, *args):
    REP_ITEMS.append((kind,) + args)


def html_table(header, rows, row_cls=None, first_left=True):
    """header: [str], rows: [[str]] → 보고서 스타일 표 HTML (PDF용으로도 기록)"""
    rep("table", list(header), [list(map(str, r)) for r in rows], list(row_cls) if row_cls else None)
    h = "".join(f"<th>{c}</th>" for c in header)
    body = ""
    for i, r in enumerate(rows):
        cls = f' class="{row_cls[i]}"' if row_cls and row_cls[i] else ""
        body += f"<tr{cls}>" + "".join(f"<td>{c}</td>" for c in r) + "</tr>"
    return f'<div class="htw repw"><table class="ht rep">{"<tr>" + h + "</tr>"}{body}</table></div>'


def won(x):
    return "-" if x is None or pd.isna(x) or abs(x) < 0.5 else f"{x:,.0f}"


def mil(x, d=0):
    return "-" if x is None or pd.isna(x) or abs(x) < 0.5 else f"{x / 1e6:,.{d}f}"


def pct0(x, color=False):
    if x is None or pd.isna(x) or np.isinf(x):
        return "-"
    t = f"{x * 100:.0f}%"
    return f'<span style="color:#2f6fd6;font-weight:700">{t}</span>' if color and x >= 1 else t


REP_CSS = """
<style>
.repw{display:inline-block;max-width:100%;vertical-align:top}
table.rep{width:auto}
table.rep td,table.rep th{padding:6px 12px}
table.rep td:first-child{font-weight:600}
table.rep th{background:#1f3b63;color:#fff;text-align:center}
table.rep tr.sum td{font-weight:800;background:rgba(127,127,127,.10)}
table.rep tr.hl td{background:rgba(255,214,102,.18);font-weight:700}
table.rep tr.subr2 td{border-top:none;opacity:.92}
.note{border-left:4px solid #e0a100;background:rgba(224,161,0,.08);padding:8px 12px;border-radius:6px;margin:6px 0 12px;
      font-size:14px}
</style>
"""

rb = buy[~buy["직송예정"]].copy()  # 보고는 실제 RAW 숫자만
rb["보고구분"] = np.select(
    [rb["구분"] == "제품", rb["유형"].isin(["두부", "마이티펫"]), rb["유형"] == "기저귀"],
    ["제품(벤토)", "상품(두부)", "상품(기저귀)"], default="상품(기타)")


def po_label(r):
    if r["유형"] == "두부":
        return "두부_쿠팡"
    if r["유형"] == "마이티펫":
        return "두부_네이버(마이티펫)"
    if r["유형"] == "기저귀":
        return f"{r['브랜드'] if r['브랜드'] != '기타' else ''} 반려견 기저귀".strip()
    return r["유형"]


WEEK_ROWS = [("제품(모래)", lambda d: d["구분"] == "제품"),
             ("상품(두부)", lambda d: d["유형"].isin(["두부", "마이티펫"])),
             ("상품(기저귀)", lambda d: d["유형"] == "기저귀"),
             ("상품(리빙용품)", lambda d: d["유형"] == "리빙용품"),
             ("상품(필름)", lambda d: d["유형"] == "필름"),
             ("상품(장작)", lambda d: d["유형"] == "장작"),
             ("상품(기타)", lambda d: d["유형"].isin(["필터", "트리"]))]

with tab_report:
    st.markdown(CSS + REP_CSS, unsafe_allow_html=True)
    y, m = cur_p.year, cur_p.month

    asof = st.toggle(
        f"보고일 기준으로 보기 — {base_date:%m/%d} 보고 = {(base_ts - pd.Timedelta(days=1)):%m/%d}까지 들어온 수주만", value=True,
        key="rep_asof",
        help="켜면 발주일이 기준일 이전인 수주만 씁니다. 아침 메일 보고와 같은 숫자가 나옵니다. "
             "끄면 엑셀에 들어 있는 모든 수주(기준일 이후 발주분 포함)를 씁니다.")
    if asof:
        rb = rb[~(rb["발주일"] >= base_ts)]  # 발주일이 비어 있는 예전 데이터는 그대로 둠

    # ── 1. 금일 실적 요약
    st.markdown('<div class="sec">1. 금일 실적 요약</div>', unsafe_allow_html=True)
    pdf_slot = st.container()
    rep("h", "1. 금일 실적 요약")
    po = rb[rb["발주일"].notna() & (rb["발주일"] <= base_ts)]  # asof면 이미 기준일 전날까지로 걸러져 있음
    po_dates = sorted(po["발주일"].dt.normalize().unique(), reverse=True)[:10]
    last_po = None
    if po_dates:
        last_po = st.selectbox(
            "금일 수주 기준 발주일", po_dates, index=0, key="rep_po_date",
            format_func=lambda d: f"{pd.Timestamp(d):%m/%d (%a)}".replace("Mon", "월").replace("Tue", "화")
            .replace("Wed", "수").replace("Thu", "목").replace("Fri", "금").replace("Sat", "토").replace("Sun", "일"),
            help="기본값은 기준일까지 가장 최근 발주일입니다. 아침 보고처럼 전날 수주를 보려면 하루 전 날짜를 고르세요.")
        last_po = pd.Timestamp(last_po)
    today_po = po[po["발주일"].dt.normalize() == last_po] if last_po is not None else po.iloc[0:0]
    month_rows = rb[rb["ym"] == cur_p]
    rep_tgt = target.get((y, m))
    k1, k2, k3, k4 = st.columns(4)
    k1.metric(f"금일 총 수주액 ({last_po:%m/%d} 발주)" if last_po is not None else "금일 총 수주액",
              f"{today_po['금액(원)'].sum():,.0f}원")
    k2.metric(f"{m}월 누적 매출", f"{month_rows['금액(원)'].sum() / 1e6:,.0f}백만원",
              f"기준일까지 납품 {month_rows.loc[month_rows['날짜'] <= base_ts, '금액(원)'].sum() / 1e6:,.0f}백만",
              delta_color="off", help="RAW_매입에서 날짜(납품일)가 이번 달인 수주 합계 (납품 예정분 포함)")
    k3.metric(f"{m}월 목표 (요약 시트)", f"{rep_tgt / 1e6:,.0f}백만원" if rep_tgt else "-",
              f"달성률 {month_rows['금액(원)'].sum() / rep_tgt * 100:.0f}%" if rep_tgt else None, delta_color="off")
    gsum = sum(grp_target.values()) if grp_target else 0
    k4.metric(f"{m}월 목표 (상품군 합계)", f"{gsum / 1e6:,.0f}백만원" if gsum else "-",
              f"달성률 {month_rows['금액(원)'].sum() / gsum * 100:.0f}%" if gsum else None, delta_color="off")
    rep("text", f"- 금일 총 수주액 ({last_po:%m/%d} 발주): {today_po['금액(원)'].sum():,.0f}원" if last_po is not None
        else "- 금일 총 수주액: -")
    rep("text", f"- {m}월 누적 매출: {month_rows['금액(원)'].sum() / 1e6:,.0f}백만원 "
                f"(기준일까지 납품 {month_rows.loc[month_rows['날짜'] <= base_ts, '금액(원)'].sum() / 1e6:,.0f}백만원)")
    if rep_tgt:
        rep("text", f"- {m}월 목표(요약 시트) {rep_tgt / 1e6:,.0f}백만원 · 달성률 "
                    f"{month_rows['금액(원)'].sum() / rep_tgt * 100:.0f}%"
                    + (f" / 상품군 목표 {gsum / 1e6:,.0f}백만원 · 달성률 {month_rows['금액(원)'].sum() / gsum * 100:.0f}%"
                       if gsum else ""))
    note = report_xl.get("note")
    if note:
        rep("text", f"- 특이사항: {note}")
    if note:
        st.markdown(f'<div class="note"><b>특이사항</b> · {note}</div>', unsafe_allow_html=True)

    c1, c2 = st.columns([2, 3])
    with c1:
        st.markdown("**금일 수주 내역** (단위: 원)")
        rep("sub", "금일 수주 내역 (단위: 원)")
        if len(today_po):
            tp = today_po.assign(라벨=today_po.apply(po_label, axis=1))
            g = (tp.groupby(["구분", "라벨"]).agg(금액=("금액(원)", "sum"), 납기=("날짜", "max")).reset_index())
            g["_o"] = g["구분"].map({"제품": 0, "상품": 1}).fillna(2)
            g = g.sort_values(["_o", "금액"], ascending=[True, False])
            rows, prev = [], None
            for _, r in g.iterrows():
                rows.append([r["구분"] if r["구분"] != prev else "", r["라벨"], won(r["금액"]), f"~{r['납기']:%m/%d}"])
                prev = r["구분"]
            rows.append(["합계", "", f"<b>{won(g['금액'].sum())}</b>", ""])
            st.markdown(html_table(["구분", "유형", "금일 실적", "납기"], rows, [""] * (len(rows) - 1) + ["sum"]),
                        unsafe_allow_html=True)
        else:
            st.caption("기준일까지 수주가 없습니다.")
    with c2:
        months_opt = [cur_p - i for i in range(0, 4)]
        wp = st.selectbox("주차별 매출 현황 (단위: 백만원)", months_opt, index=0,
                          format_func=lambda p: f"{p.year}년 {p.month}월", key="rep_week_month")
        wd = rb[rb["ym"] == wp]
        rep("sub", f"{wp.month}월 주차별 매출 현황 (단위: 백만원)")
        weeks = sorted(wd["주차"].dropna().unique(), key=lambda w: int(re.sub(r"\D", "", str(w)) or 0))
        hdr = ["구분"] + [str(w) for w in weeks] + ["합계"]
        tot = [wd.loc[wd["주차"] == w, "금액(원)"].sum() for w in weeks]
        rows = [[f"{wp.month}월 전체 매출"] + [mil(v, 1) for v in tot] + [mil(sum(tot), 1)]]
        cls = ["hl"]
        for lab, fn in WEEK_ROWS:
            sub = wd[fn(wd)]
            vals = [sub.loc[sub["주차"] == w, "금액(원)"].sum() for w in weeks]
            if sum(vals) == 0 and lab == "상품(기타)":
                continue
            rows.append([lab] + [mil(v, 1) for v in vals] + [mil(sum(vals), 1)])
            cls.append("")
        wow = ["-"] + [pct0(tot[i] / tot[i - 1] - 1) if tot[i - 1] else "-" for i in range(1, len(tot))]
        prev_full = rb.loc[rb["ym"] == wp - 1, "금액(원)"].sum()
        rows.append(["변동폭(WoW)"] + wow + [f"전월 대비 {pct0(sum(tot) / prev_full - 1)}" if prev_full else "-"])
        prod_share = [wd.loc[(wd["주차"] == w) & (wd["구분"] == "제품"), "금액(원)"].sum() / t if t else np.nan
                      for w, t in zip(weeks, tot)]
        rows.append(["제품 비중"] + [pct0(v) for v in prod_share]
                    + [pct0(wd.loc[wd["구분"] == "제품", "금액(원)"].sum() / sum(tot)) if sum(tot) else "-"])
        cls += ["", ""]
        st.markdown(html_table(hdr, rows, cls), unsafe_allow_html=True)
        if wp == cur_p:
            st.caption("이번 달은 납품 예정 수주까지 포함한 숫자입니다.")

    # ── 2. 매출 목표 및 달성 현황
    rep("h", "2. 매출 목표 및 달성 현황 (단위: 백만원)")
    st.markdown('<div class="sec">2. 매출 목표 및 달성 현황</div><div class="cap">단위: 백만원 · 목표는 요약 시트 목표매출 행, '
                '실적은 RAW_매입 합계</div>', unsafe_allow_html=True)
    act_m = {mm: rb.loc[rb["ym"] == pd.Period(year=y, month=mm, freq="M"), "금액(원)"].sum() for mm in range(1, m + 1)}
    tgt_m = {mm: target.get((y, mm)) for mm in range(1, 13)}

    def prior_val(mm):
        v = prior.get((y - 1, mm))
        if v:
            return v
        rv = rb.loc[rb["ym"] == pd.Period(year=y - 1, month=mm, freq="M"), "금액(원)"].sum()
        return rv or None

    grp_m = {}
    for (per, lab), v in grp_target_xl.items():
        if per.startswith(str(y)) and label_to_group(lab):
            mm = int(per[5:7])
            grp_m[mm] = grp_m.get(mm, 0) + v
    mlist = list(range(1, m + 1))
    hdr = ["구분", "누계"] + [f"{mm}월" + ("(집계)" if mm == m else "") for mm in mlist]
    t_cum = sum(tgt_m[mm] or 0 for mm in mlist)
    a_cum = sum(act_m.values())
    p_cum = sum(prior_val(mm) or 0 for mm in mlist)
    rows = [["목표매출"] + [mil(t_cum)] + [mil(tgt_m[mm]) for mm in mlist],
            ["매출실적"] + [f"<b>{mil(a_cum)}</b>"] + [f"<b>{mil(act_m[mm])}</b>" for mm in mlist],
            ["달성률"] + [pct0(a_cum / t_cum, True) if t_cum else "-"]
            + [pct0(act_m[mm] / tgt_m[mm], True) if tgt_m[mm] else "-" for mm in mlist],
            [f"전년({y - 1})"] + [mil(p_cum)] + [mil(prior_val(mm)) for mm in mlist],
            ["성장률(YoY)"] + [pct0(a_cum / p_cum - 1) if p_cum else "-"]
            + [pct0(act_m[mm] / prior_val(mm) - 1) if prior_val(mm) and mm != m else "-" for mm in mlist]]
    cls = ["", "hl", "", "", ""]
    st.markdown(html_table(hdr, rows, cls), unsafe_allow_html=True)

    # ── 3. 품목별 매출 추이 및 비중
    rep("h", "3. 품목별 매출 추이 및 품목 비중 (단위: 백만원)")
    st.markdown('<div class="sec">3. 품목별 매출 추이</div><div class="cap">단위: 백만원 · '
                'C/N = 두부 쿠팡/네이버(마이티펫)</div>', unsafe_allow_html=True)
    trend = rb[rb["ym"] <= cur_p]
    pv = trend.pivot_table(index="ym", columns="보고구분", values="금액(원)", aggfunc="sum", fill_value=0) / 1e6
    cats = [("제품(벤토)", "#5b9bd5"), ("상품(두부)", "#ed7d31"), ("상품(기타)", "#a5a5a5"), ("상품(기저귀)", "#70ad47")]
    xs = [f"{p.year % 100}'{p.month:02d}" + ("(집계중)" if p == cur_p else "") for p in pv.index]
    fig = go.Figure()
    for c, col in cats:
        if c in pv.columns:
            vals = pv[c].values
            fig.add_bar(x=xs, y=vals, name=c, marker_color=col,
                        text=[f"{v:,.0f}" if v >= 1 else "" for v in vals], textposition="inside",
                        insidetextanchor="middle")
    total = pv.sum(axis=1).values
    fig.add_scatter(x=xs, y=total, name="총합계", mode="lines+markers+text", line=dict(color="#ffc000", width=3),
                    marker=dict(symbol="square", size=9), text=[f"<b>{v:,.0f}</b>" for v in total],
                    textposition="top center")
    tofu_c = trend[trend["유형"] == "두부"].groupby("ym")["금액(원)"].sum() / 1e6
    tofu_n = trend[trend["유형"] == "마이티펫"].groupby("ym")["금액(원)"].sum() / 1e6
    for x, p in zip(xs, pv.index):
        if tofu_n.get(p, 0) >= 1:
            fig.add_annotation(x=x, y=float(pv.loc[p, [c for c, _ in cats[:2] if c in pv.columns]].sum()),
                               text=f"C {tofu_c.get(p, 0):,.0f}<br>N {tofu_n.get(p, 0):,.0f}", showarrow=False,
                               xshift=30, font=dict(size=10, color="#ed7d31"), align="left")
    fig.update_layout(barmode="stack", height=430, margin=dict(t=30, b=10), uniformtext_minsize=9,
                      uniformtext_mode="hide", legend=dict(orientation="h", y=-0.12),
                      yaxis=dict(showgrid=False, showticklabels=False))
    st.plotly_chart(fig, use_container_width=True)
    rep("chart", {"x": xs, "series": [(c, col, (pv[c].values if c in pv.columns else np.zeros(len(xs))))
                                      for c, col in cats], "total": total,
                  "cn": {x: (tofu_c.get(p, 0), tofu_n.get(p, 0)) for x, p in zip(xs, pv.index) if tofu_n.get(p, 0) >= 1}})

    yr = rb[(rb["ym"].dt.year == y) & (rb["ym"] <= cur_p)]
    hdr = ["구분", f"{y % 100}년 누적", "%"]
    for mm in mlist:
        hdr += [f"{mm}월" + ("(집계)" if mm == m else ""), "%"]
    rows = []
    for lab, fn in [("제품", lambda d: d["구분"] == "제품"), ("상품", lambda d: d["구분"] != "제품")]:
        r = [lab]
        cum = yr.loc[fn(yr), "금액(원)"].sum()
        r += [mil(cum), pct0(cum / yr["금액(원)"].sum()) if yr["금액(원)"].sum() else "-"]
        for mm in mlist:
            d = yr[yr["ym"] == pd.Period(year=y, month=mm, freq="M")]
            v = d.loc[fn(d), "금액(원)"].sum()
            r += [mil(v), pct0(v / d["금액(원)"].sum()) if d["금액(원)"].sum() else "-"]
        rows.append(r)
    r = ["총 매출액", mil(yr["금액(원)"].sum()), "-"]
    for mm in mlist:
        r += [mil(yr.loc[yr["ym"] == pd.Period(year=y, month=mm, freq="M"), "금액(원)"].sum()), "-"]
    rows.append(r)
    st.markdown(html_table(hdr, rows, ["", "", "sum"]), unsafe_allow_html=True)

    # ── 4. 품목 유형별 수주 내역 (상세)
    st.markdown(f'<div class="sec">4. 품목 유형별 수주 내역 (상세) · {m}월</div>', unsafe_allow_html=True)
    rep("h", f"4. 품목 유형별 수주 내역 (상세) · {m}월")
    cm = rb[rb["ym"] == cur_p]
    wks = sorted(cm["주차"].dropna().unique(), key=lambda w: int(re.sub(r"\D", "", str(w)) or 0))

    def wk_table(df):
        rows = [[w, won(df.loc[df["주차"] == w, "수량(BOX)"].sum()), won(df.loc[df["주차"] == w, "금액(원)"].sum())]
                for w in wks if df.loc[df["주차"] == w, "금액(원)"].sum() > 0]
        rows.append(["총 합계", won(df["수량(BOX)"].sum()), won(df["금액(원)"].sum())])
        return html_table(["주차", "수량(BOX)", "금액(원)"], rows, [""] * (len(rows) - 1) + ["sum"])

    blocks = [("1) 모래 수주 내역 (벤토나이트+두부)", cm[(cm["구분"] == "제품") | cm["유형"].isin(["두부", "마이티펫"])]),
              ("3) 모니터 보호필름", cm[cm["유형"] == "필름"]),
              ("4) 리빙용품", cm[cm["유형"] == "리빙용품"]),
              ("5) 장작", cm[cm["유형"] == "장작"])]
    dia = cm[cm["유형"] == "기저귀"]
    cA, cB, cC = st.columns(3)
    with cA:
        st.markdown(f"**{blocks[0][0]}**")
        rep("sub", blocks[0][0])
        st.markdown(wk_table(blocks[0][1]), unsafe_allow_html=True)
        st.markdown("**2) 반려견 기저귀**")
        rep("sub", "2) 반려견 기저귀")
        rows, cls = [], []
        for w in wks:
            for i, b in enumerate([b for b in ("탐사", "코멧", "마이티펫", "기타") if b in dia["브랜드"].unique()]):
                d = dia[(dia["주차"] == w) & (dia["브랜드"] == b)]
                if d["금액(원)"].sum() > 0:
                    rows.append([w, b, won(d["수량(BOX)"].sum()), won(d["금액(원)"].sum())])
                    cls.append("")
        rows.append(["총 합계", "", won(dia["수량(BOX)"].sum()), won(dia["금액(원)"].sum())])
        cls.append("sum")
        st.markdown(html_table(["주차", "구분", "수량(BOX)", "금액(원)"], rows, cls), unsafe_allow_html=True)
    with cB:
        for t, d in blocks[1:3]:
            st.markdown(f"**{t}**")
            rep("sub", t)
            st.markdown(wk_table(d), unsafe_allow_html=True)
    with cC:
        st.markdown(f"**{blocks[3][0]}**")
        rep("sub", blocks[3][0])
        st.markdown(wk_table(blocks[3][1]), unsafe_allow_html=True)
        others = cm[cm["유형"].isin(["필터", "트리"])]
        if others["금액(원)"].sum() > 0:
            st.markdown("**기타 (필터·트리)**")
            rep("sub", "기타 (필터·트리)")
            st.markdown(wk_table(others), unsafe_allow_html=True)

    # ── 5. 출고 및 재고 관련 현황
    st.markdown('<div class="sec">5. 출고 및 재고 관련 현황</div>', unsafe_allow_html=True)
    rep("h", "5. 출고 및 재고 관련 현황")

    def red_neg(v):
        return "color:#e05a47;font-weight:600" if isinstance(v, (int, float, np.number)) and pd.notna(v) and v < 0 else ""

    t1, t2 = st.columns(2)
    with t1:
        wo = report_xl.get("wk_out")
        st.markdown(f"**1) {report_xl.get('wk_title') or f'{m}월 출고 data'}**")
        if wo is not None and len(wo):
            num = [c for c in wo.columns if c not in ("품명", "유형")]
            wo2 = wo.copy()
            wo2 = wo2.loc[:, ["품명", "유형"] + [c for c in num if c == "합계" or wo2[c].fillna(0).sum() > 0]]
            rep("df", f"1) {report_xl.get('wk_title') or f'{m}월 출고 data'}", wo2, {"hl_col": "합계"})
            st.dataframe(wo2.style.format({c: "{:,.0f}" for c in wo2.columns if c not in ("품명", "유형")}, na_rep="-")
                         .map(lambda v: "background-color:rgba(255,214,102,.25);font-weight:700", subset=["합계"]
                              if "합계" in wo2.columns else None),
                         hide_index=True, use_container_width=True, height=min(36 * (len(wo2) + 1), 720))
        else:
            st.caption("SKU별 재고 현황(쿠팡) 시트에서 주차별 출고 블록을 찾지 못했습니다.")
    with t2:
        st.markdown("**2) 쿠팡 SKU별 잔여 매입재고 및 출고 가능일**")
        if stock is not None:
            cs = stock[["품명", "유형", "매입재고(a)", "일평균(b)", "출고가능일수"]].copy()
            if cs["매입재고(a)"].isna().all():
                cs["매입재고(a)"] = stock["현재고"] + stock["입고예정"]

            def days_color(v):
                if pd.isna(v):
                    return ""
                return "color:#e05a47;font-weight:700" if v <= 10 else ("color:#d4a017;font-weight:600" if v <= 14 else "")
            rep("df", "2) 쿠팡 SKU별 잔여 매입재고 및 출고 가능일", cs, {"days_col": "출고가능일수"})
            st.dataframe(cs.style.format({"매입재고(a)": "{:,.0f}", "일평균(b)": "{:,.0f}", "출고가능일수": "{:,.0f}"},
                                         na_rep="-").map(days_color, subset=["출고가능일수"]),
                         hide_index=True, use_container_width=True, height=min(36 * (len(cs) + 1), 720))
            st.caption("출고 가능일수 10일 이하 빨강, 14일 이하 노랑")

    st.markdown(f"**3) 실 잉여 보유 재고** · {base_ts:%m/%d}부터 10일 · 빨간 숫자 = 부족(마이너스)")
    act = report_xl.get("actual")
    if act is not None and len(act):
        datecols = [c for c in act.columns if c not in ("구분", "품명", "유형")]
        # 기준일 포함 10일치만 (예: 12/2 ~ 12/11)
        win_end = base_ts + pd.Timedelta(days=9)

        def col_date(c):
            mo, dd = map(int, c.split("/"))
            yy = base_ts.year + (1 if mo < base_ts.month - 6 else 0) - (1 if mo > base_ts.month + 6 else 0)
            try:
                return pd.Timestamp(yy, mo, dd)
            except ValueError:
                return None
        filled = [c for c in datecols if col_date(c) is not None and base_ts <= col_date(c) <= win_end]
        show = act[["품명", "유형"] + filled].copy()
        if filled and show[filled].notna().any(axis=1).any():
            show = show[show[filled].notna().any(axis=1)]
        rep("df", f"3) 실 잉여 보유 재고 · {base_ts:%m/%d}~{win_end:%m/%d} (빨강 = 부족)", show, {"neg_red": True})
        st.dataframe(show.style.format({c: "{:,.0f}" for c in filled}, na_rep="").map(red_neg, subset=filled),
                     hide_index=True, use_container_width=True, height=min(36 * (len(show) + 1), 760))
    else:
        st.caption("sku별 실재고량 시트를 찾지 못했습니다.")

    st.markdown("**4) 원료 및 상품 재고 현황 (입고 스케줄)**"
                + (f" · {report_xl['sched_upd']}" if report_xl.get("sched_upd") else ""))
    sc = report_xl.get("sched")
    if sc is not None and len(sc):
        show = sc.drop(columns="_첫줄").astype(object).copy()
        for c in ("구분", "품명", "현재고", "예상 합계"):
            if c in show.columns:
                show.loc[~sc["_첫줄"].values, c] = ""
        show.loc[show["구분"].duplicated() & (show["구분"] != ""), "구분"] = ""
        for c in show.columns:
            show[c] = show[c].map(lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v))
                                  else (f"{v:,.0f}" if isinstance(v, (int, float, np.number)) else
                                        (v.strftime("%m/%d") if hasattr(v, "strftime") else str(v))))
        rows = show.values.tolist()
        cls = ["" if f else "subr2" for f in sc["_첫줄"].values]
        rep("sub", "4) 원료 및 상품 재고 현황 (입고 스케줄)" + (f" · {report_xl['sched_upd']}" if report_xl.get("sched_upd") else ""))
        st.markdown(html_table(list(show.columns), rows, cls), unsafe_allow_html=True)
    else:
        st.caption("입고스케줄 시트를 찾지 못했습니다.")


# ─────────────────────────────────────────────
# 일일 보고 → PDF
# ─────────────────────────────────────────────
FONT_CANDIDATES = [  # (일반, 굵게) — Streamlit Cloud는 packages.txt 의 fonts-nanum 으로 설치됨
    ("/usr/share/fonts/truetype/nanum/NanumGothic.ttf", "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf"),
    ("/usr/share/fonts/truetype/nanum/NanumBarunGothic.ttf", "/usr/share/fonts/truetype/nanum/NanumBarunGothicBold.ttf"),
    ("C:/Windows/Fonts/malgun.ttf", "C:/Windows/Fonts/malgunbd.ttf"),
]


def _pdf_fonts():
    import os
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    for reg, bold in FONT_CANDIDATES:
        if os.path.exists(reg):
            try:
                pdfmetrics.registerFont(TTFont("KR", reg))
                pdfmetrics.registerFont(TTFont("KRB", bold if os.path.exists(bold) else reg))
                return "KR", "KRB", reg
            except Exception:  # noqa: BLE001
                continue
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    pdfmetrics.registerFont(UnicodeCIDFont("HYGothic-Medium"))
    return "HYGothic-Medium", "HYGothic-Medium", None


def _chart_png(c, font_path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    fam = None
    for pth in ([font_path] if font_path else []) + ["/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"]:
        try:
            font_manager.fontManager.addfont(pth)
            fam = font_manager.FontProperties(fname=pth).get_name()
            break
        except Exception:  # noqa: BLE001
            continue
    if fam:
        plt.rcParams["font.family"] = fam
    plt.rcParams["axes.unicode_minus"] = False
    xs = c["x"]
    fig, ax = plt.subplots(figsize=(13, 4.6), dpi=150)
    bottom = np.zeros(len(xs))
    for name, col, vals in c["series"]:
        vals = np.asarray(vals, dtype=float)
        ax.bar(xs, vals, bottom=bottom, color=col, label=name, width=0.6)
        for i, v in enumerate(vals):
            if v >= 12:
                ax.text(i, bottom[i] + v / 2, f"{v:,.0f}", ha="center", va="center", fontsize=7, color="white")
        bottom += vals
    ax.plot(xs, c["total"], color="#ffc000", marker="s", linewidth=2.2, label="총합계")
    for i, v in enumerate(c["total"]):
        ax.text(i, v + max(c["total"]) * 0.03, f"{v:,.0f}", ha="center", fontsize=8, fontweight="bold")
    for i, x in enumerate(xs):
        if x in c["cn"]:
            cv, nv = c["cn"][x]
            ax.text(i + 0.33, bottom[i] * 0.55, f"C {cv:,.0f}\nN {nv:,.0f}", fontsize=6.5, color="#ed7d31")
    ax.set_yticks([])
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.tick_params(axis="x", labelsize=7.5)
    ax.set_ylim(0, max(c["total"]) * 1.15 if len(c["total"]) else 1)
    ax.legend(ncol=5, loc="upper center", bbox_to_anchor=(0.5, -0.1), frameon=False, fontsize=8)
    fig.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="png")
    plt.close(fig)
    return buf.getvalue()


def build_report_pdf(items, title):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (Image, KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table,
                                    TableStyle)
    f, fb, fpath = _pdf_fonts()
    NAVY = colors.HexColor("#1f3b63")
    H = ParagraphStyle("h", fontName=fb, fontSize=12.5, textColor=NAVY, spaceBefore=10, spaceAfter=5, leading=16)
    SUB = ParagraphStyle("s", fontName=fb, fontSize=9, spaceBefore=6, spaceAfter=3, leading=12)
    TX = ParagraphStyle("t", fontName=f, fontSize=9, leading=13)
    TITLE = ParagraphStyle("T", fontName=fb, fontSize=16, leading=20, spaceAfter=6)

    def cell(v, size, bold=False, align=0, color=None):
        t = str(v)
        blue = "#2f6fd6" in t
        b = bold or "<b>" in t
        t = re.sub(r"<[^>]+>", "", t).replace("&", "&amp;").replace("<", "&lt;")
        stl = ParagraphStyle("c", fontName=fb if b else f, fontSize=size, leading=size + 2.5, alignment=align,
                             textColor=colors.HexColor("#2f6fd6") if blue else (color or colors.black))
        return Paragraph(t, stl)

    W = landscape(A4)[0] - 24 * mm

    def make_table(header, rows, cls=None, size=7.5, first_w=None, neg_red=False, days_col=None, hl_col=None):
        n = len(header)
        num_like = lambda s: bool(re.fullmatch(r"[-+]?[\d,.]+%?|-|", re.sub(r"<[^>]+>", "", str(s)).strip()))  # noqa: E731
        data = [[cell(h, size, True, 1, colors.white) for h in header]]
        for i, r in enumerate(rows):
            line = []
            for j, v in enumerate(r):
                col = None
                sv = re.sub(r"<[^>]+>", "", str(v)).replace(",", "").strip()
                if neg_red and j >= 2:
                    try:
                        col = colors.HexColor("#d9534f") if float(sv) < 0 else None
                    except ValueError:
                        pass
                if days_col is not None and j == days_col:
                    try:
                        dv = float(sv)
                        col = colors.HexColor("#d9534f") if dv <= 10 else (colors.HexColor("#c58a00") if dv <= 14 else None)
                    except ValueError:
                        pass
                line.append(cell(v, size, (cls and cls[i] in ("sum", "hl")) or (hl_col is not None and j == hl_col),
                                 0 if j == 0 or not num_like(v) else 2, col))
            data.append(line)
        # 열 너비 = 내용 길이에 맞춤 (긴 글은 최대 70mm에서 줄바꿈), 전체가 페이지보다 넓으면 비율로 줄임
        from reportlab.pdfbase.pdfmetrics import stringWidth

        def plain(v):
            return re.sub(r"<[^>]+>", "", str(v))
        widths = []
        for j in range(n):
            texts = [plain(header[j])] + [plain(r[j]) for r in rows if j < len(r)]
            wmax = max(stringWidth(t, fb, size) for t in texts) if texts else 10
            widths.append(min(max(wmax + 8, 12 * mm if j else 18 * mm), 70 * mm))
        if sum(widths) > W:
            k = W / sum(widths)
            widths = [w_ * k for w_ in widths]
        tb = Table(data, colWidths=widths, repeatRows=1, hAlign="LEFT")
        st_ = [("BACKGROUND", (0, 0), (-1, 0), NAVY), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
               ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#c8cfd8")),
               ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
               ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3)]
        for i, c in enumerate(cls or []):
            if c == "hl":
                st_.append(("BACKGROUND", (0, i + 1), (-1, i + 1), colors.HexColor("#fff4d6")))
            elif c == "sum":
                st_.append(("BACKGROUND", (0, i + 1), (-1, i + 1), colors.HexColor("#eef0f3")))
        if hl_col is not None:
            st_.append(("BACKGROUND", (hl_col, 1), (hl_col, -1), colors.HexColor("#fff4d6")))
        tb.setStyle(TableStyle(st_))
        return tb

    story = [Paragraph(title, TITLE)]
    H.keepWithNext = 1
    SUB.keepWithNext = 1
    SUB_SPLIT = ParagraphStyle("s2", parent=SUB, keepWithNext=0)
    row, pending_sub = [], None  # 작은 표는 가로로 나란히 배치

    def flush_row():
        if not row:
            return
        if len(row) == 1:
            story.extend(row[0][0])
        else:
            outer = Table([[blk for blk, _ in row]], colWidths=[w_ + 6 * mm for _, w_ in row], hAlign="LEFT")
            outer.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                       ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0),
                                       ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
            story.append(outer)
        story.append(Spacer(1, 5))
        row.clear()

    for it in items:
        kind = it[0]
        if kind == "h":
            flush_row()
            story.append(Paragraph(it[1], H))
        elif kind == "sub":
            pending_sub = Paragraph(it[1], SUB)
        elif kind == "text":
            flush_row()
            story.append(Paragraph(it[1].replace("&", "&amp;").replace("<", "&lt;"), TX))
        elif kind == "table":
            header, rows, cls = it[1], it[2], it[3]
            size = 7.5 if len(header) <= 14 else 6.3
            tb = make_table(header, rows, cls, size=size)
            tw = sum(tb._colWidths)
            blk = [x for x in (pending_sub, tb) if x is not None]
            pending_sub = None
            if len(rows) < 30 and tw < W * 0.6:
                if row and sum(w_ + 6 * mm for _, w_ in row) + tw > W:
                    flush_row()
                row.append((blk, tw))
            else:
                flush_row()
                story.extend(blk)
                story.append(Spacer(1, 5))
        elif kind == "df":
            flush_row()
            ttl, df, opt = it[1], it[2], it[3]
            d = df.copy()
            header = list(d.columns)
            rows = []
            for _, r in d.iterrows():
                rows.append(["" if (isinstance(v, float) and pd.isna(v)) or v is None else
                             (f"{v:,.0f}" if isinstance(v, (int, float, np.number)) else str(v)) for v in r.values])
            days_col = header.index(opt["days_col"]) if opt.get("days_col") in header else None
            hl_col = header.index(opt["hl_col"]) if opt.get("hl_col") in header else None
            size = 7 if len(header) <= 14 else 6
            tb = make_table(header, rows, None, size=size, neg_red=opt.get("neg_red", False),
                            days_col=days_col, hl_col=hl_col)
            story.append(Paragraph(ttl, SUB_SPLIT))  # 긴 표는 쪽을 넘겨 이어지게 (빈 쪽 방지)
            story.append(tb)
            story.append(Spacer(1, 6))
        elif kind == "chart":
            flush_row()
            png = _chart_png(it[1], fpath)
            story.append(Image(io.BytesIO(png), width=W, height=W * 4.6 / 13))
    flush_row()
    buf = io.BytesIO()

    def footer(canv, doc):
        canv.saveState()
        canv.setFont(f, 7)
        canv.setFillColor(colors.grey)
        canv.drawRightString(landscape(A4)[0] - 12 * mm, 7 * mm, f"{title}  ·  {doc.page}쪽")
        canv.restoreState()

    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=12 * mm, rightMargin=12 * mm,
                            topMargin=11 * mm, bottomMargin=12 * mm, title=title)
    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return buf.getvalue()


with pdf_slot:
    sig = (getattr(up, "name", ""), str(base_date), str(st.session_state.get("rep_po_date")),
           str(st.session_state.get("rep_asof")),
           str(st.session_state.get("rep_week_month")))
    b1, b2, _ = st.columns([1, 1, 4])
    if b1.button("📄 PDF 만들기", key="mk_pdf", help="지금 화면의 일일 보고(1~5번)를 PDF로 만듭니다."):
        try:
            with st.spinner("PDF 만드는 중..."):
                st.session_state["rep_pdf"] = (sig, build_report_pdf(
                    REP_ITEMS, f"플랫폼사업부 일일 보고 · {base_date:%Y-%m-%d}"))
        except Exception as e:  # noqa: BLE001
            st.error(f"PDF를 만들지 못했습니다: {e}")
    saved = st.session_state.get("rep_pdf")
    if saved and saved[0] == sig:
        b2.download_button("⬇️ PDF 다운로드", data=saved[1], file_name=f"일일보고_{base_date:%Y%m%d}.pdf",
                           mime="application/pdf", key="dl_pdf")
    elif saved:
        b2.caption("설정이 바뀌었어요. PDF를 다시 만들어 주세요.")
