# app.py
# Material ERP Dashboard - material-centered + PO/material/date drilldown
# 실행: streamlit run app.py

from __future__ import annotations

import io
import re
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st


# =========================================================
# 0. Page Config / CSS
# =========================================================

st.set_page_config(page_title="Material ERP Dashboard", page_icon="📦", layout="wide")

st.markdown(
    """
    <style>
    .block-container { padding-top: 3.5rem !important; padding-bottom: 2rem !important; }
    header[data-testid="stHeader"] {height: 0px;}
    .big-title { font-size: 2rem; font-weight: 800; margin-bottom: 0.35rem; }
    .sub-text { color:#6b7280; font-size:0.95rem; margin-bottom: 1rem; }
    div[data-testid="stMetricValue"] {font-size: 1.55rem;}
    </style>
    """,
    unsafe_allow_html=True,
)


# =========================================================
# 1. Utilities
# =========================================================

def clean(x: Any) -> str:
    if x is None:
        return ""
    try:
        if pd.isna(x):
            return ""
    except Exception:
        pass
    return str(x).replace("\n", " ").replace("\r", " ").strip()


def norm(x: Any) -> str:
    s = clean(x).lower()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"[^0-9a-z가-힣#./+\- ]", "", s)
    return s.strip()


def to_num(x: Any, default: float = 0.0) -> float:
    if x is None:
        return default
    try:
        if pd.isna(x):
            return default
    except Exception:
        pass
    if isinstance(x, (int, float, np.number)):
        return float(x)
    s = str(x).strip().replace(",", "").replace("$", "").replace("%", "")
    if s == "" or s.lower() in ["nan", "none"]:
        return default
    try:
        return float(s)
    except Exception:
        return default


def parse_date(x: Any) -> Optional[pd.Timestamp]:
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        return None
    return pd.Timestamp(dt).normalize()


def fmt_qty(x: Any) -> str:
    n = to_num(x, 0)
    if abs(n - round(n)) < 1e-9:
        return f"{n:,.0f}"
    return f"{n:,.2f}"


def fmt_money(x: Any) -> str:
    return f"${to_num(x, 0):,.0f}"


def find_sheet(sheet_names: List[str], candidates: List[str]) -> Optional[str]:
    for c in candidates:
        for s in sheet_names:
            if c in s:
                return s
    return None


def item_key(x: Any) -> str:
    s = norm(x)
    s = re.sub(r"\([^)]*\)", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def status_rank(s: str) -> int:
    return {"부족": 0, "입고대기": 1, "일부입고": 2, "확보됨": 3, "확인필요": 4}.get(s, 9)


def status_label(s: str) -> str:
    return {
        "부족": "🔴 부족",
        "입고대기": "🟣 입고대기",
        "일부입고": "🟠 일부입고",
        "확보됨": "🟢 확보됨",
        "확인필요": "⚪ 확인필요",
    }.get(s, "⚪ 확인필요")


COLOR_MAP = {
    "부족": "#ef4444",
    "입고대기": "#8b5cf6",
    "일부입고": "#f59e0b",
    "확보됨": "#10b981",
    "확인필요": "#9ca3af",
}


# =========================================================
# 2. Load Excel
# =========================================================

@st.cache_data(show_spinner=False)
def load_excel(file_bytes: bytes) -> Tuple[List[str], Dict[str, pd.DataFrame]]:
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    sheets: Dict[str, pd.DataFrame] = {}
    for s in xls.sheet_names:
        try:
            sheets[s] = pd.read_excel(io.BytesIO(file_bytes), sheet_name=s, header=None)
        except Exception:
            sheets[s] = pd.DataFrame()
    return xls.sheet_names, sheets


# =========================================================
# 3. Parsers
# =========================================================

def parse_purchase(raw: pd.DataFrame, tolerance_qty: float = 1.0) -> pd.DataFrame:
    """
    구매데이터 중심 자재 상태.

    핵심 열:
    Y(24) TTL CONS, Z(25) LOSS, AA(26) stock, AC(28) F.O.C,
    AD(29) PO1, AE(30) PO2, AF(31) TT ORDER PO,
    AH(33) BALANCE CONS, AI(34) BALANCE LOSS,
    AP(41) TT RECEIVED, AQ(42) Q'TY SHIPPED, AR(43) ETD, AS(44) ETA

    자재팀 기준:
    - 부족량 = max(Loss 포함 필요량 - (현재 재고 + F.O.C + 발주수량), 0)
    - 미발주와 수량보정필요는 둘 다 '부족'으로 합침
    - 입고 여부는 확보된 자재가 도착했는지 확인하는 보조 상태
    - 출고는 참고값이며 전체 부족 판단에서 단순 차감하지 않음
    """
    cols = [
        "source_row", "supplier", "item", "item_key", "spec", "color", "unit", "unit_price",
        "moq", "leadtime", "ttl_cons", "loss_required", "stock_qty", "foc_qty",
        "po1_qty", "po2_qty", "order_total_qty", "balance_cons_original", "balance_loss_original",
        "balance_cons_calc", "balance_loss_calc", "balance_loss_diff", "received_qty", "shipped_qty",
        "etd", "eta", "remark", "secured_qty", "need_after_stock_qty", "shortage_qty",
        "arrival_gap_qty", "open_order_qty", "coverage_rate", "status", "action", "basis",
        "estimated_shortage_amount", "estimated_total_value", "status_rank"
    ]
    if raw is None or raw.empty or raw.shape[1] < 35:
        return pd.DataFrame(columns=cols)

    rows = []
    for i in range(12, len(raw)):
        r = raw.iloc[i]
        item = clean(r.iloc[5] if len(r) > 5 else "")
        if not item or norm(item) in ["item", "nan"]:
            continue

        supplier = clean(r.iloc[3] if len(r) > 3 else "")
        unit = clean(r.iloc[9] if len(r) > 9 else "")
        unit_price = to_num(r.iloc[10] if len(r) > 10 else 0)
        ttl_cons = to_num(r.iloc[24] if len(r) > 24 else 0)
        loss_required = to_num(r.iloc[25] if len(r) > 25 else 0)
        required = loss_required if loss_required > 0 else ttl_cons
        if required <= 0:
            continue

        stock = to_num(r.iloc[26] if len(r) > 26 else 0)
        foc = to_num(r.iloc[28] if len(r) > 28 else 0)
        po1 = to_num(r.iloc[29] if len(r) > 29 else 0)
        po2 = to_num(r.iloc[30] if len(r) > 30 else 0)
        tt_order = to_num(r.iloc[31] if len(r) > 31 else 0)
        order = tt_order if tt_order > 0 else po1 + po2
        bal_cons_orig = to_num(r.iloc[33] if len(r) > 33 else np.nan, np.nan)
        bal_loss_orig = to_num(r.iloc[34] if len(r) > 34 else np.nan, np.nan)
        received = to_num(r.iloc[41] if len(r) > 41 else 0)
        shipped = to_num(r.iloc[42] if len(r) > 42 else 0)

        secured = stock + foc + order
        bal_cons_calc = secured - ttl_cons
        bal_loss_calc = secured - required
        if pd.isna(bal_loss_orig):
            bal_loss_orig = bal_loss_calc
        if pd.isna(bal_cons_orig):
            bal_cons_orig = bal_cons_calc
        bal_loss_diff = bal_loss_calc - bal_loss_orig
        shortage = max(-bal_loss_orig, 0)
        if shortage <= tolerance_qty:
            shortage = 0.0
        need_after_stock = max(required - stock - foc, 0)
        arrival_gap = max(need_after_stock - received, 0)
        open_order = max(order - received, 0)
        coverage = secured / required if required > 0 else 0

        if shortage > 0:
            status = "부족"
            action = f"{supplier or '공급업체 확인'}에 {item} {fmt_qty(shortage)}{unit} 추가 발주 필요"
            basis = "Loss 포함 필요량 > 현재 재고 + F.O.C + 발주수량"
        else:
            if stock + foc >= required - tolerance_qty or stock + foc + received >= required - tolerance_qty:
                status = "확보됨"
                action = "현재 재고/F.O.C/입고량으로 필요량 커버 가능"
                basis = "현재 재고+F.O.C 또는 입고량 기준 확보"
            elif received > tolerance_qty:
                status = "일부입고"
                action = f"{supplier or '공급업체 확인'}에 {item} 잔여 입고 {fmt_qty(max(arrival_gap, 0))}{unit} 확인 필요"
                basis = "발주는 충분하나 일부 입고 상태"
            elif order > tolerance_qty:
                status = "입고대기"
                action = f"{supplier or '공급업체 확인'}에 {item} 발주 {fmt_qty(order)}{unit} 입고/ETA 확인 필요"
                basis = "발주수량은 필요량을 커버하나 입고 미확인"
            else:
                status = "확인필요"
                action = f"{supplier or '공급업체 확인'}에 {item} 구매/입고 상태 확인 필요"
                basis = "필요량은 있으나 재고/발주/입고 정보 확인 필요"

        rows.append({
            "source_row": i + 1,
            "supplier": supplier,
            "item": item,
            "item_key": item_key(item),
            "spec": clean(r.iloc[6] if len(r) > 6 else ""),
            "color": clean(r.iloc[7] if len(r) > 7 else ""),
            "unit": unit,
            "unit_price": unit_price,
            "moq": to_num(r.iloc[13] if len(r) > 13 else 0),
            "leadtime": clean(r.iloc[15] if len(r) > 15 else ""),
            "ttl_cons": ttl_cons,
            "loss_required": required,
            "stock_qty": stock,
            "foc_qty": foc,
            "po1_qty": po1,
            "po2_qty": po2,
            "order_total_qty": order,
            "balance_cons_original": bal_cons_orig,
            "balance_loss_original": bal_loss_orig,
            "balance_cons_calc": bal_cons_calc,
            "balance_loss_calc": bal_loss_calc,
            "balance_loss_diff": bal_loss_diff,
            "received_qty": received,
            "shipped_qty": shipped,
            "etd": parse_date(r.iloc[43] if len(r) > 43 else None),
            "eta": parse_date(r.iloc[44] if len(r) > 44 else None),
            "remark": clean(r.iloc[45] if len(r) > 45 else ""),
            "secured_qty": secured,
            "need_after_stock_qty": need_after_stock,
            "shortage_qty": shortage,
            "arrival_gap_qty": arrival_gap,
            "open_order_qty": open_order,
            "coverage_rate": coverage,
            "status": status,
            "action": action,
            "basis": basis,
            "estimated_shortage_amount": shortage * unit_price,
            "estimated_total_value": required * unit_price,
            "status_rank": status_rank(status),
        })

    out = pd.DataFrame(rows, columns=cols)
    if not out.empty:
        out = out.sort_values(["status_rank", "shortage_qty", "arrival_gap_qty"], ascending=[True, False, False])
    return out


def parse_consumption(raw: pd.DataFrame) -> pd.DataFrame:
    """구매데이터/자재품목리스트의 style별 usage를 PO 상세용으로 long format 변환."""
    cols = [
        "source_row", "style", "style_color", "style_item_code", "supplier", "item", "item_key",
        "spec", "material_color", "unit", "usage_per_unit"
    ]
    if raw is None or raw.empty or raw.shape[0] < 13 or raw.shape[1] < 24:
        return pd.DataFrame(columns=cols)

    style_cols = []
    for c in range(16, min(raw.shape[1], 24)):
        style = clean(raw.iat[1, c] if raw.shape[0] > 1 else "")
        item_code = clean(raw.iat[2, c] if raw.shape[0] > 2 else "")
        color = clean(raw.iat[3, c] if raw.shape[0] > 3 else "")
        if style:
            style_cols.append((c, style, item_code, color))

    rows = []
    for i in range(12, len(raw)):
        r = raw.iloc[i]
        item = clean(r.iloc[5] if len(r) > 5 else "")
        if not item:
            continue
        for c, style, item_code, color in style_cols:
            usage = to_num(r.iloc[c] if len(r) > c else 0)
            if usage <= 0:
                continue
            rows.append({
                "source_row": i + 1,
                "style": style,
                "style_color": color,
                "style_item_code": item_code,
                "supplier": clean(r.iloc[3] if len(r) > 3 else ""),
                "item": item,
                "item_key": item_key(item),
                "spec": clean(r.iloc[6] if len(r) > 6 else ""),
                "material_color": clean(r.iloc[7] if len(r) > 7 else ""),
                "unit": clean(r.iloc[9] if len(r) > 9 else ""),
                "usage_per_unit": usage,
            })
    return pd.DataFrame(rows, columns=cols)


def parse_production(raw: pd.DataFrame) -> pd.DataFrame:
    cols = [
        "prod_key", "source_row", "buyer", "prod_year", "prod_month", "ship_month", "pr_no", "buyer_po",
        "item_code", "style", "color", "prod_qty", "sewing_from", "sewing_to", "ship_date",
        "completed_qty", "balance", "completed_pct", "material_status", "remark", "schedule_label"
    ]
    if raw is None or raw.empty or raw.shape[1] < 12:
        return pd.DataFrame(columns=cols)

    rows = []
    for i in range(0, len(raw)):
        r = raw.iloc[i]
        buyer = clean(r.iloc[1] if len(r) > 1 else "")
        buyer_po = clean(r.iloc[6] if len(r) > 6 else "")
        style = clean(r.iloc[8] if len(r) > 8 else "")
        color = clean(r.iloc[9] if len(r) > 9 else "")
        qty = to_num(r.iloc[10] if len(r) > 10 else 0)
        if not buyer or not style or qty <= 0:
            continue
        if norm(buyer) in ["buyer", "ppm"] or norm(style) == "style":
            continue
        if "total" in norm(style) or "city" in norm(style):
            continue
        prod_key = f"{buyer_po}|{style}|{color}|{qty}|row{i+1}"
        rows.append({
            "prod_key": prod_key,
            "source_row": i + 1,
            "buyer": buyer,
            "prod_year": clean(r.iloc[2] if len(r) > 2 else ""),
            "prod_month": clean(r.iloc[3] if len(r) > 3 else ""),
            "ship_month": clean(r.iloc[4] if len(r) > 4 else ""),
            "pr_no": clean(r.iloc[5] if len(r) > 5 else ""),
            "buyer_po": buyer_po,
            "item_code": clean(r.iloc[7] if len(r) > 7 else ""),
            "style": style,
            "color": color,
            "prod_qty": qty,
            "sewing_from": parse_date(r.iloc[18] if len(r) > 18 else None),
            "sewing_to": parse_date(r.iloc[19] if len(r) > 19 else None),
            "ship_date": parse_date(r.iloc[20] if len(r) > 20 else None),
            "completed_qty": to_num(r.iloc[21] if len(r) > 21 else 0),
            "balance": to_num(r.iloc[22] if len(r) > 22 else 0),
            "completed_pct": to_num(r.iloc[23] if len(r) > 23 else 0),
            "material_status": clean(r.iloc[24] if len(r) > 24 else ""),
            "remark": clean(r.iloc[25] if len(r) > 25 else ""),
            "schedule_label": f"{buyer_po} | {style} / {color}",
        })
    return pd.DataFrame(rows, columns=cols)


def parse_flow(raw: pd.DataFrame, kind: str) -> pd.DataFrame:
    cols = ["kind", "source_row", "buyer", "po", "supplier", "item", "item_key", "color", "unit", "qty", "date"]
    if raw is None or raw.empty:
        return pd.DataFrame(columns=cols)
    rows = []
    for i in range(5, len(raw)):
        r = raw.iloc[i]
        if kind == "입고":
            buyer = clean(r.iloc[1] if len(r) > 1 else "")
            po = clean(r.iloc[2] if len(r) > 2 else "")
            supplier = clean(r.iloc[4] if len(r) > 4 else "")
            item = clean(r.iloc[6] if len(r) > 6 else "")
            color = clean(r.iloc[8] if len(r) > 8 else "")
            unit = clean(r.iloc[10] if len(r) > 10 else "")
            qty = to_num(r.iloc[12] if len(r) > 12 else 0)
            dt = parse_date(r.iloc[16] if len(r) > 16 else None)
        else:
            buyer = clean(r.iloc[0] if len(r) > 0 else "")
            po = clean(r.iloc[1] if len(r) > 1 else "")
            supplier = clean(r.iloc[3] if len(r) > 3 else "")
            item = clean(r.iloc[5] if len(r) > 5 else "")
            color = clean(r.iloc[7] if len(r) > 7 else "")
            unit = clean(r.iloc[9] if len(r) > 9 else "")
            qty = to_num(r.iloc[11] if len(r) > 11 else 0)
            dt = parse_date(r.iloc[15] if len(r) > 15 else None)
        if not item or qty <= 0:
            continue
        rows.append({
            "kind": kind, "source_row": i + 1, "buyer": buyer, "po": po,
            "supplier": supplier, "item": item, "item_key": item_key(item),
            "color": color, "unit": unit, "qty": qty, "date": dt,
        })
    return pd.DataFrame(rows, columns=cols)


def build_po_materials(selected_prod: pd.Series, consumption: pd.DataFrame, purchase: pd.DataFrame) -> pd.DataFrame:
    if selected_prod is None or consumption.empty:
        return pd.DataFrame()
    style = norm(selected_prod.get("style", ""))
    color = norm(selected_prod.get("color", ""))
    qty = to_num(selected_prod.get("prod_qty", 0))
    matched = consumption[(consumption["style"].apply(norm) == style) & (consumption["style_color"].apply(norm) == color)].copy()
    if matched.empty:
        matched = consumption[consumption["style"].apply(norm) == style].copy()
    if matched.empty:
        return pd.DataFrame()
    matched["po_required_qty"] = matched["usage_per_unit"] * qty
    # 같은 자재명이 색상별로 여러 행 존재할 수 있으므로,
    # 구매데이터와 자재 소요량 정보가 같은 원본 행에서 파생된다는 점을 활용해 source_row 기준으로 우선 매칭한다.
    status_cols = [
        "source_row", "status", "supplier", "loss_required", "stock_qty", "foc_qty", "order_total_qty",
        "secured_qty", "shortage_qty", "received_qty", "arrival_gap_qty", "open_order_qty", "eta", "action", "basis"
    ]
    available_cols = [c for c in status_cols if c in purchase.columns]
    merged = matched.merge(purchase[available_cols], on="source_row", how="left", suffixes=("", "_global"))
    merged["global_status"] = merged["status"].fillna("확인필요")
    merged["global_secured_qty"] = merged["secured_qty"].fillna(0)
    merged["global_shortage_qty"] = merged["shortage_qty"].fillna(0)
    merged["status_label"] = merged["global_status"].apply(status_label)
    return merged


def build_events(purchase: pd.DataFrame, production: pd.DataFrame, inbound: pd.DataFrame, outbound: pd.DataFrame) -> pd.DataFrame:
    events = []
    if not production.empty:
        for _, r in production.iterrows():
            d = r.get("sewing_from")
            if pd.notna(d):
                events.append({"date": d, "event_type": "생산시작", "item": "", "supplier": "", "qty": 1, "unit": "건", "detail": r.get("schedule_label", "")})
    if not purchase.empty:
        for _, r in purchase.iterrows():
            if pd.notna(r.get("eta")):
                events.append({"date": r.get("eta"), "event_type": "ETA", "item": r.get("item", ""), "supplier": r.get("supplier", ""), "qty": r.get("open_order_qty", 0), "unit": r.get("unit", ""), "detail": r.get("action", "")})
    for df, et in [(inbound, "입고"), (outbound, "출고")]:
        if not df.empty:
            for _, r in df.dropna(subset=["date"]).iterrows():
                events.append({"date": r.get("date"), "event_type": et, "item": r.get("item", ""), "supplier": r.get("supplier", ""), "qty": r.get("qty", 0), "unit": r.get("unit", ""), "detail": r.get("po", "")})
    out = pd.DataFrame(events)
    if out.empty:
        return pd.DataFrame(columns=["date", "event_type", "item", "supplier", "qty", "unit", "detail"])
    out["date"] = pd.to_datetime(out["date"], errors="coerce")
    return out.dropna(subset=["date"])


# =========================================================
# 4. UI
# =========================================================

def show_intro():
    st.markdown('<div class="big-title">📦 Material ERP Dashboard</div>', unsafe_allow_html=True)
    st.info("왼쪽 사이드바에서 엑셀 파일을 업로드하면 분석이 시작됩니다.")
    st.markdown("""
    ### 기준
    - 메인 판단은 자재 기준입니다: `Loss 포함 필요량` vs `현재 재고 + F.O.C + 발주수량`.
    - 미발주/수량보정필요는 자재팀 관점에서 모두 **부족**으로 합산합니다.
    - PO별 화면은 선택한 주문에 필요한 자재의 확보 상태를 확인하는 용도입니다.
    - 날짜별 화면은 전체 이벤트 건수와 날짜/자재별 상세를 함께 보여줍니다.
    """)


def show_dashboard(purchase: pd.DataFrame, production: pd.DataFrame):
    st.markdown('<div class="big-title">📦 Material ERP Dashboard</div>', unsafe_allow_html=True)
    st.caption("자재 부족량 중심으로 전체 현황을 먼저 확인합니다.")
    if purchase.empty:
        st.warning("구매데이터를 읽지 못했습니다.")
        return
    shortage = purchase[purchase["status"] == "부족"]
    waiting = purchase[purchase["status"] == "입고대기"]
    partial = purchase[purchase["status"] == "일부입고"]
    secured = purchase[purchase["status"] == "확보됨"]
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("🔴 부족 자재", f"{len(shortage):,}")
    c2.metric("부족 수량 합계", f"{shortage['shortage_qty'].sum():,.1f}")
    c3.metric("🟣 입고대기", f"{len(waiting):,}")
    c4.metric("🟢 확보됨", f"{len(secured):,}")

    left, right = st.columns([0.9, 1.1])
    with left:
        st.subheader("자재 확보 상태")
        cnt = purchase["status"].value_counts().reset_index()
        cnt.columns = ["status", "count"]
        fig = px.pie(cnt, names="status", values="count", hole=0.45, color="status", color_discrete_map=COLOR_MAP)
        fig.update_traces(textposition="inside", textinfo="label+percent")
        fig.update_layout(height=340, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="")
        st.plotly_chart(fig, use_container_width=True)
    with right:
        st.subheader("부족 자재 TOP")
        if shortage.empty:
            st.success("부족 자재가 없습니다.")
        else:
            top = shortage.sort_values("shortage_qty", ascending=False).head(12)
            fig = px.bar(top, x="shortage_qty", y="item", orientation="h", text="shortage_qty", hover_data=["supplier", "unit", "loss_required", "secured_qty"])
            fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
            fig.update_layout(height=340, margin=dict(l=10, r=10, t=20, b=10), yaxis={"categoryorder": "total ascending"})
            st.plotly_chart(fig, use_container_width=True)

    col1, col2 = st.columns([1, 1])
    with col1:
        st.subheader("공급업체별 조치 필요")
        contact = purchase[purchase["status"].isin(["부족", "입고대기", "일부입고"])].copy()
        contact["supplier"] = contact["supplier"].replace("", "공급업체 확인")
        if contact.empty:
            st.success("공급업체 확인 항목이 없습니다.")
        else:
            sup = contact.groupby("supplier", as_index=False).agg(
                부족=("status", lambda x: int((x == "부족").sum())),
                입고대기=("status", lambda x: int((x == "입고대기").sum())),
                일부입고=("status", lambda x: int((x == "일부입고").sum())),
                부족수량=("shortage_qty", "sum"),
            )
            sup["총건수"] = sup["부족"] + sup["입고대기"] + sup["일부입고"]
            sup = sup.sort_values(["총건수", "부족수량"], ascending=[False, False]).head(12)
            melted = sup.melt(id_vars="supplier", value_vars=["부족", "입고대기", "일부입고"], var_name="구분", value_name="건수")
            fig = px.bar(melted, x="supplier", y="건수", color="구분", text="건수", color_discrete_map={"부족":"#ef4444", "입고대기":"#8b5cf6", "일부입고":"#f59e0b"})
            fig.update_layout(height=350, margin=dict(l=10, r=10, t=20, b=10), xaxis_tickangle=-30, legend_title_text="")
            st.plotly_chart(fig, use_container_width=True)
    with col2:
        st.subheader("생산 일정 요약")
        if production.empty:
            st.info("생산계획 데이터 없음")
        else:
            d = production.copy()
            d["month"] = pd.to_datetime(d["sewing_from"], errors="coerce").dt.to_period("M").astype(str)
            m = d.groupby("month", as_index=False).agg(생산건수=("buyer_po", "count"), 생산수량=("prod_qty", "sum"))
            fig = px.bar(m, x="month", y="생산건수", text="생산건수")
            fig.update_layout(height=350, margin=dict(l=10, r=10, t=20, b=10))
            st.plotly_chart(fig, use_container_width=True)


def show_material_view(purchase: pd.DataFrame):
    st.header("자재별 보기")
    if purchase.empty:
        st.warning("조회 가능한 구매데이터가 없습니다.")
        return
    statuses = ["부족", "입고대기", "일부입고", "확보됨", "확인필요"]
    suppliers = sorted(purchase["supplier"].replace("", "공급업체 확인").dropna().unique().tolist())
    f1, f2, f3 = st.columns([1, 1, 1.8])
    with f1:
        status_filter = st.multiselect("상태", statuses, default=["부족", "입고대기", "일부입고"])
    with f2:
        supplier_filter = st.multiselect("Supplier", suppliers)
    with f3:
        keyword = st.text_input("자재명 / Supplier / Color 검색")
    data = purchase.copy()
    if status_filter:
        data = data[data["status"].isin(status_filter)]
    if supplier_filter:
        data = data[data["supplier"].replace("", "공급업체 확인").isin(supplier_filter)]
    if keyword:
        k = norm(keyword)
        data = data[data["item"].apply(norm).str.contains(k, na=False) | data["supplier"].apply(norm).str.contains(k, na=False) | data["color"].apply(norm).str.contains(k, na=False)]
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("자재", f"{len(data):,}")
    c2.metric("부족량", f"{data['shortage_qty'].sum():,.1f}")
    c3.metric("입고대기량", f"{data['open_order_qty'].sum():,.1f}")
    c4.metric("부족 추정금액", fmt_money(data["estimated_shortage_amount"].sum()))
    view = data.copy()
    view["상태"] = view["status"].apply(status_label)
    view["ETA"] = pd.to_datetime(view["eta"], errors="coerce").dt.strftime("%Y-%m-%d").fillna("-")
    st.dataframe(view[["상태", "supplier", "item", "spec", "color", "unit", "loss_required", "stock_qty", "foc_qty", "order_total_qty", "secured_qty", "balance_loss_original", "shortage_qty", "received_qty", "open_order_qty", "arrival_gap_qty", "ETA", "action", "basis"]].rename(columns={
        "supplier":"Supplier", "item":"자재명", "spec":"Spec", "color":"Color", "unit":"단위", "loss_required":"Loss 포함 필요량", "stock_qty":"현재 재고", "foc_qty":"F.O.C", "order_total_qty":"발주 수량", "secured_qty":"확보량", "balance_loss_original":"BALANCE LOSS", "shortage_qty":"부족량", "received_qty":"입고 수량", "open_order_qty":"미입고 발주잔량", "arrival_gap_qty":"잔여 입고 확인량", "action":"요청 액션", "basis":"판단 기준"
    }), use_container_width=True, hide_index=True)
    st.download_button("현재 필터 결과 CSV 다운로드", data=data.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"), file_name="material_view_filtered.csv", mime="text/csv")


def show_po_view(production: pd.DataFrame, consumption: pd.DataFrame, purchase: pd.DataFrame):
    st.header("PO별 보기")
    st.caption("주문을 선택하면 해당 주문에 필요한 자재와 전체 확보 상태를 함께 보여줍니다. 자재 소요량 정보가 없는 스타일은 별도로 표시됩니다.")
    if production.empty:
        st.warning("생산계획 데이터가 없습니다.")
        return
    prod = production.copy()
    prod["label"] = prod["schedule_label"] + " | " + prod["prod_qty"].apply(lambda x: f"{x:,.0f}PCS")
    selected = st.selectbox("주문 선택", prod["label"].tolist())
    row = prod.loc[prod["label"] == selected].iloc[0]
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Buyer", row["buyer"])
    c2.metric("생산수량", f"{row['prod_qty']:,.0f} PCS")
    c3.metric("MATERIAL", row["material_status"] if row["material_status"] else "-")
    c4.metric("Ship", pd.to_datetime(row["ship_date"]).strftime("%Y-%m-%d") if pd.notna(row["ship_date"]) else "-")
    detail = build_po_materials(row, consumption, purchase)
    if detail.empty:
        st.warning("이 주문은 현재 자재 소요량 정보가 없어 자재별 확보 여부를 계산할 수 없습니다.")
        return
    d1, d2, d3 = st.columns(3)
    d1.metric("필요 자재", f"{len(detail):,}")
    d2.metric("부족 자재", f"{(detail['global_status'] == '부족').sum():,}")
    d3.metric("입고대기/일부입고", f"{detail['global_status'].isin(['입고대기','일부입고']).sum():,}")
    left, right = st.columns([0.8, 1.2])
    with left:
        cnt = detail["global_status"].value_counts().reset_index()
        cnt.columns = ["status", "count"]
        fig = px.pie(cnt, names="status", values="count", hole=0.45, color="status", color_discrete_map=COLOR_MAP)
        fig.update_layout(height=320, margin=dict(l=10, r=10, t=20, b=10), legend_title_text="")
        st.plotly_chart(fig, use_container_width=True)
    with right:
        short = detail[detail["global_status"] == "부족"].copy()
        if short.empty:
            st.success("이 주문에 연결된 자재 중 전체 기준 부족 자재가 없습니다.")
        else:
            fig = px.bar(short.sort_values("global_shortage_qty", ascending=False).head(12), x="global_shortage_qty", y="item", orientation="h", text="global_shortage_qty")
            fig.update_traces(texttemplate="%{text:.1f}", textposition="outside")
            fig.update_layout(height=320, margin=dict(l=10, r=10, t=20, b=10), yaxis={"categoryorder":"total ascending"})
            st.plotly_chart(fig, use_container_width=True)
    detail["상태"] = detail["global_status"].apply(status_label)
    st.dataframe(detail[["상태", "supplier", "item", "material_color", "unit", "usage_per_unit", "po_required_qty", "global_secured_qty", "global_shortage_qty", "received_qty", "open_order_qty", "eta", "action"]].rename(columns={
        "supplier":"Supplier", "item":"자재명", "material_color":"Color", "unit":"단위", "usage_per_unit":"1개당 소요량", "po_required_qty":"해당 PO 필요량", "global_secured_qty":"전체 확보량", "global_shortage_qty":"전체 부족량", "received_qty":"입고 수량", "open_order_qty":"미입고 발주잔량", "eta":"ETA", "action":"요청 액션"
    }), use_container_width=True, hide_index=True)


def show_date_view(events: pd.DataFrame, purchase: pd.DataFrame):
    st.header("날짜별 보기")
    st.caption("기준일을 입력하면 해당 날짜 기준 이벤트와 자재 흐름을 조회합니다.")

    if events.empty:
        st.info("날짜 이벤트 데이터가 없습니다.")
        return

    events = events.copy()
    events["date"] = pd.to_datetime(events["date"], errors="coerce")
    events = events.dropna(subset=["date"])

    if events.empty:
        st.info("유효한 날짜 이벤트 데이터가 없습니다.")
        return

    min_date = events["date"].min().date()
    max_date = events["date"].max().date()

    기준일 = st.date_input(
        "기준일 선택",
        value=min_date,
        min_value=min_date,
        max_value=max_date,
        help="선택한 날짜를 기준으로 이전/당일/이후 이벤트를 나누어 조회합니다.",
    )
    기준일_ts = pd.Timestamp(기준일)

    before_events = events[events["date"] <= 기준일_ts].copy()
    day_events = events[events["date"] == 기준일_ts].copy()
    after_events = events[events["date"] > 기준일_ts].copy()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("기준일까지 이벤트", f"{len(before_events):,}건")
    c2.metric("기준일 당일 이벤트", f"{len(day_events):,}건")
    c3.metric("기준일 이후 이벤트", f"{len(after_events):,}건")
    c4.metric("전체 이벤트", f"{len(events):,}건")

    event_types = sorted(events["event_type"].dropna().unique().tolist())
    selected_types = st.multiselect("이벤트 유형 필터", event_types, default=event_types)
    filtered_events = events[events["event_type"].isin(selected_types)].copy() if selected_types else events.iloc[0:0].copy()

    tab1, tab2, tab3 = st.tabs(["기준일 요약", "전체 시계열", "자재별 날짜 흐름"])

    with tab1:
        st.subheader(f"{기준일} 기준 이벤트 요약")

        day_filtered = day_events[day_events["event_type"].isin(selected_types)].copy() if selected_types else day_events.iloc[0:0].copy()
        after_filtered = after_events[after_events["event_type"].isin(selected_types)].copy() if selected_types else after_events.iloc[0:0].copy()

        if day_filtered.empty:
            st.info("선택한 기준일의 이벤트가 없습니다.")
        else:
            summary = day_filtered.groupby("event_type", as_index=False).agg(
                건수=("detail", "count"),
                수량=("qty", "sum"),
            )
            st.dataframe(summary, use_container_width=True, hide_index=True)
            st.dataframe(
                day_filtered.sort_values(["event_type", "item"]),
                use_container_width=True,
                hide_index=True,
            )

        st.subheader("기준일 이후 예정 이벤트")
        if after_filtered.empty:
            st.success("기준일 이후 예정 이벤트가 없습니다.")
        else:
            future_summary = after_filtered.groupby(["date", "event_type"], as_index=False).agg(
                건수=("detail", "count"),
                수량=("qty", "sum"),
            )
            future_summary["date"] = future_summary["date"].dt.strftime("%Y-%m-%d")
            st.dataframe(
                future_summary.sort_values("date"),
                use_container_width=True,
                hide_index=True,
            )

    with tab2:
        if filtered_events.empty:
            st.info("선택한 이벤트 유형에 해당하는 데이터가 없습니다.")
        else:
            daily = filtered_events.groupby(["date", "event_type"], as_index=False).agg(
                건수=("detail", "count"),
            )
            fig = px.bar(
                daily,
                x="date",
                y="건수",
                color="event_type",
                barmode="group",
                text="건수",
            )
            fig.add_vline(
                x=기준일_ts,
                line_dash="dash",
                annotation_text="기준일",
                annotation_position="top",
            )
            fig.update_layout(
                height=420,
                margin=dict(l=10, r=10, t=20, b=10),
                legend_title_text="",
            )
            st.plotly_chart(fig, use_container_width=True)

            table_events = filtered_events.copy()
            table_events["date"] = table_events["date"].dt.strftime("%Y-%m-%d")
            st.dataframe(
                table_events.sort_values(["date", "event_type", "item"]),
                use_container_width=True,
                hide_index=True,
            )

    with tab3:
        item_source = filtered_events if not filtered_events.empty else events
        items = sorted([x for x in item_source["item"].dropna().unique().tolist() if x])

        if not items:
            st.info("자재 기준 날짜 이벤트가 없습니다.")
            return

        selected_item = st.selectbox("자재 선택", items)
        ev = filtered_events[filtered_events["item"].eq(selected_item)].copy()

        if ev.empty:
            st.info("선택 자재의 날짜 이벤트가 없습니다.")
        else:
            fig = px.scatter(
                ev,
                x="date",
                y="event_type",
                size="qty",
                color="event_type",
                hover_data=["supplier", "qty", "unit", "detail"],
            )
            fig.add_vline(
                x=기준일_ts,
                line_dash="dash",
                annotation_text="기준일",
                annotation_position="top",
            )
            fig.update_layout(
                height=380,
                margin=dict(l=10, r=10, t=20, b=10),
                legend_title_text="",
            )
            st.plotly_chart(fig, use_container_width=True)

            ev_table = ev.sort_values("date").copy()
            ev_table["date"] = ev_table["date"].dt.strftime("%Y-%m-%d")
            st.dataframe(ev_table, use_container_width=True, hide_index=True)


def show_supplier_view(purchase: pd.DataFrame):
    st.header("공급업체별 보기")
    if purchase.empty:
        st.warning("구매데이터가 없습니다.")
        return
    data = purchase.copy()
    data["supplier"] = data["supplier"].replace("", "공급업체 확인")
    sup = data.groupby("supplier", as_index=False).agg(
        자재수=("item", "count"), 부족=("status", lambda x: int((x == "부족").sum())), 입고대기=("status", lambda x: int((x == "입고대기").sum())), 일부입고=("status", lambda x: int((x == "일부입고").sum())), 확보됨=("status", lambda x: int((x == "확보됨").sum())), 부족수량=("shortage_qty", "sum"), 부족금액=("estimated_shortage_amount", "sum"), 잔여입고확인량=("arrival_gap_qty", "sum")
    )
    sup["조치필요"] = sup["부족"] + sup["입고대기"] + sup["일부입고"]
    sup = sup.sort_values(["조치필요", "부족금액"], ascending=[False, False])
    left, right = st.columns([1, 1])
    with left:
        fig = px.bar(sup.head(12), x="supplier", y="조치필요", text="조치필요")
        fig.update_layout(height=360, margin=dict(l=10, r=10, t=20, b=10), xaxis_tickangle=-30)
        st.plotly_chart(fig, use_container_width=True)
    with right:
        fig = px.bar(sup.head(12), x="supplier", y="부족금액", text="부족금액")
        fig.update_traces(texttemplate="$%{text:,.0f}", textposition="outside")
        fig.update_layout(height=360, margin=dict(l=10, r=10, t=20, b=10), xaxis_tickangle=-30)
        st.plotly_chart(fig, use_container_width=True)
    st.dataframe(sup, use_container_width=True, hide_index=True)


def show_action_list(purchase: pd.DataFrame):
    st.header("액션 리스트")
    data = purchase[purchase["status"].isin(["부족", "입고대기", "일부입고", "확인필요"])].copy()
    data["상태"] = data["status"].apply(status_label)
    st.dataframe(data[["상태", "supplier", "item", "color", "unit", "loss_required", "stock_qty", "foc_qty", "order_total_qty", "secured_qty", "balance_loss_original", "shortage_qty", "received_qty", "open_order_qty", "arrival_gap_qty", "eta", "action", "basis"]].rename(columns={
        "supplier":"Supplier", "item":"자재명", "color":"Color", "unit":"단위", "loss_required":"Loss 포함 필요량", "stock_qty":"현재 재고", "foc_qty":"F.O.C", "order_total_qty":"발주 수량", "secured_qty":"확보량", "balance_loss_original":"BALANCE LOSS", "shortage_qty":"부족량", "received_qty":"입고 수량", "open_order_qty":"미입고 발주잔량", "arrival_gap_qty":"잔여 입고 확인량", "eta":"ETA", "action":"요청 액션", "basis":"판단 기준"
    }), use_container_width=True, hide_index=True)
    st.download_button("액션 리스트 CSV 다운로드", data=data.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"), file_name="material_action_list.csv", mime="text/csv")


def show_quality(purchase: pd.DataFrame, production: pd.DataFrame, consumption: pd.DataFrame, inbound: pd.DataFrame, outbound: pd.DataFrame):
    st.header("데이터 점검")
    q = pd.DataFrame([
        {"데이터":"구매데이터", "행 수":len(purchase), "상태":"OK" if len(purchase) else "확인 필요"},
        {"데이터":"생산계획", "행 수":len(production), "상태":"OK" if len(production) else "확인 필요"},
        {"데이터":"자재 소요량 정보", "행 수":len(consumption), "상태":"OK" if len(consumption) else "확인 필요"},
        {"데이터":"자재입고내역", "행 수":len(inbound), "상태":"OK" if len(inbound) else "선택"},
        {"데이터":"자재출고내역", "행 수":len(outbound), "상태":"OK" if len(outbound) else "선택"},
    ])
    st.dataframe(q, use_container_width=True, hide_index=True)
    if not purchase.empty:
        max_abs = purchase["balance_loss_diff"].abs().max()
        bad = purchase[purchase["balance_loss_diff"].abs() > 1e-6]
        st.metric("BALANCE LOSS 원본-앱 계산 최대 차이", f"{max_abs:,.6f}")
        if bad.empty:
            st.success("구매데이터의 BALANCE LOSS 수식과 앱 계산값이 일치합니다.")
        else:
            st.warning(f"원본 수식과 앱 계산값 차이 발생 행: {len(bad)}개")
            st.dataframe(bad[["source_row", "item", "balance_loss_original", "balance_loss_calc", "balance_loss_diff"]], use_container_width=True, hide_index=True)
    with st.expander("파싱된 구매데이터"):
        st.dataframe(purchase.head(300), use_container_width=True)
    with st.expander("파싱된 생산계획"):
        st.dataframe(production.head(300), use_container_width=True)
    with st.expander("파싱된 자재 소요량 정보"):
        st.dataframe(consumption.head(300), use_container_width=True)
    with st.expander("파싱된 입고내역"):
        st.dataframe(inbound.head(300), use_container_width=True)
    with st.expander("파싱된 출고내역"):
        st.dataframe(outbound.head(300), use_container_width=True)


# =========================================================
# 5. Main
# =========================================================

def main():
    st.sidebar.title("설정")
    uploaded = st.sidebar.file_uploader("엑셀 업로드", type=["xlsx", "xlsm"])
    tolerance_qty = st.sidebar.number_input("미세 부족 허용 수량", min_value=0.0, max_value=100.0, value=1.0, step=1.0)
    if uploaded is None:
        show_intro()
        return
    try:
        sheet_names, sheets = load_excel(uploaded.getvalue())
        sh_purchase = find_sheet(sheet_names, ["구매데이터"])
        sh_prod = find_sheet(sheet_names, ["생산계획"])
        sh_in = find_sheet(sheet_names, ["자재입고"])
        sh_out = find_sheet(sheet_names, ["자재출고"])
        raw_purchase = sheets.get(sh_purchase, pd.DataFrame())
        purchase = parse_purchase(raw_purchase, tolerance_qty=float(tolerance_qty))
        consumption = parse_consumption(raw_purchase)
        production = parse_production(sheets.get(sh_prod, pd.DataFrame()))
        inbound = parse_flow(sheets.get(sh_in, pd.DataFrame()), "입고")
        outbound = parse_flow(sheets.get(sh_out, pd.DataFrame()), "출고")
        events = build_events(purchase, production, inbound, outbound)
    except Exception as e:
        st.error("엑셀 분석 중 오류가 발생했습니다.")
        st.exception(e)
        return

    tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs(["전체 대시보드", "자재별", "PO별", "날짜별", "공급업체별", "액션 리스트", "데이터 점검"])
    with tab1:
        show_dashboard(purchase, production)
    with tab2:
        show_material_view(purchase)
    with tab3:
        show_po_view(production, consumption, purchase)
    with tab4:
        show_date_view(events, purchase)
    with tab5:
        show_supplier_view(purchase)
    with tab6:
        show_action_list(purchase)
    with tab7:
        show_quality(purchase, production, consumption, inbound, outbound)


if __name__ == "__main__":
    main()
