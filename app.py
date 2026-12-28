import hashlib
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st
from sqlalchemy import create_engine

# Nới trần giới hạn số ô render của Pandas Styler để tránh lỗi StreamlitAPIException khi bảng lớn
pd.set_option("styler.render.max_elements", 5_000_000)

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    HAS_MPL = True
except ImportError:
    HAS_MPL = False

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

# 1. Cấu hình trang
st.set_page_config(page_title="Báo Cáo Bán Hàng ABL 2026 (Update_App_v2)", page_icon="📊", layout="wide")

# Giao diện xanh Agourmet + khung dữ liệu số (nền trắng có số / nền xám nhạt nếu rỗng)
st.markdown(
    """
    <style>
        :root {
            --ag-forest: #1F3A36;
            --ag-forest-2: #2B504A;
            --ag-green: #15803D;
            --ag-gold: #C8A96A;
            --ag-bg: #F6F8F7;
            --ag-border: #D5DFDC;
        }
        .stApp {
            background-color: var(--ag-bg);
        }
        [data-testid="stSidebar"] {
            background: linear-gradient(180deg, #1F3A36 0%, #172B28 100%);
        }
        [data-testid="stSidebar"] * {
            color: #F3F6F5 !important;
        }
        [data-testid="stSidebar"] input,
        [data-testid="stSidebar"] [data-baseweb="select"] > div {
            background-color: #FFFFFF !important;
            color: #15803D !important;
            -webkit-text-fill-color: #15803D !important;
        }
        [data-testid="stSidebar"] [data-baseweb="select"] span {
            color: #1F3A36 !important;
            -webkit-text-fill-color: #1F3A36 !important;
        }
        /* Ép ô chọn ngày luôn nền trắng + chữ xanh lá (kể cả khi focus/bấm vào) */
        [data-testid="stSidebar"] [data-testid="stDateInput"] > div,
        [data-testid="stSidebar"] [data-testid="stDateInput"] [data-baseweb="input"],
        [data-testid="stSidebar"] [data-testid="stDateInput"] [data-baseweb="base-input"] {
            background-color: #FFFFFF !important;
            border-color: #15803D !important;
            color: #15803D !important;
        }
        [data-testid="stSidebar"] [data-testid="stDateInput"] input,
        [data-testid="stSidebar"] [data-testid="stDateInput"] input:focus,
        [data-testid="stSidebar"] [data-testid="stDateInput"] input:active,
        [data-testid="stSidebar"] [data-baseweb="datepicker"] input {
            background-color: #FFFFFF !important;
            color: #15803D !important;
            -webkit-text-fill-color: #15803D !important;
            caret-color: #15803D !important;
            opacity: 1 !important;
        }
        [data-testid="stSidebar"] [data-testid="stDateInput"] input::selection {
            background-color: #15803D !important;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }
        [data-testid="stSidebar"] [data-testid="stDateInput"] svg {
            color: #15803D !important;
            fill: #15803D !important;
        }
        /* Đổi highlight đỏ mặc định của lịch BaseWeb sang xanh Agourmet */
        [data-baseweb="calendar"],
        [data-baseweb="popover"] [role="dialog"] {
            background-color: #FFFFFF !important;
        }
        [data-baseweb="calendar"] *,
        [data-baseweb="popover"] [role="dialog"] * {
            color: #1F3A36 !important;
            -webkit-text-fill-color: #1F3A36 !important;
        }
        [data-baseweb="calendar"] [aria-selected="true"],
        [data-baseweb="calendar"] [data-highlighted="true"] {
            background-color: #15803D !important;
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }
        [data-testid="stSidebar"] [data-baseweb="tag"] {
            background-color: #15803D !important;
            color: #FFFFFF !important;
        }
        [data-testid="stSidebar"] [data-baseweb="tag"] * {
            color: #FFFFFF !important;
            -webkit-text-fill-color: #FFFFFF !important;
        }
        .ag-title-box {
            background: linear-gradient(90deg, #1F3A36 0%, #2B504A 100%);
            color: #FFFFFF;
            padding: 16px 22px;
            border-radius: 10px;
            border-left: 6px solid #C8A96A;
            margin-bottom: 14px;
        }
        .ag-title-box h1 {
            margin: 0;
            font-size: 1.65rem;
            color: #FFFFFF;
        }
        .ag-channel-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            background-color: #E8F0ED;
            border: 1px solid #C2D4CE;
            border-left: 5px solid #1F3A36;
            border-radius: 8px;
            padding: 8px 14px;
            margin: 8px 0 10px 0;
            font-weight: 700;
            color: #1F3A36;
            font-size: 1.1rem;
        }
        .ag-kpi-card {
            border-radius: 8px;
            padding: 12px 14px;
            border: 1px solid #D1DBD7;
            min-height: 92px;
        }
        .ag-kpi-has-data {
            background-color: #FFFFFF;
            box-shadow: 0 1px 2px rgba(31, 58, 54, 0.06);
        }
        .ag-kpi-empty {
            background-color: #F3F4F6;
            border-style: dashed;
        }
        .ag-kpi-label {
            font-size: 0.82rem;
            color: #4B5563;
            margin-bottom: 4px;
            font-weight: 600;
        }
        .ag-kpi-value {
            font-size: 1.35rem;
            font-weight: 700;
            color: #1F3A36;
            line-height: 1.25;
        }
        .ag-kpi-delta {
            font-size: 0.78rem;
            color: #15803D;
            margin-top: 4px;
            font-weight: 600;
        }
        .stButton > button {
            border-radius: 8px;
            border: 1px solid #1F3A36;
            font-weight: 600;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    '<div class="ag-title-box"><h1>📊 Dashboard Phân Tích Bán Hàng & Cơ Cấu Nhóm Hàng - ABL (Agourmet)</h1></div>',
    unsafe_allow_html=True,
)

# 2. Khóa mật khẩu đăng nhập nội bộ
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    pwd = st.text_input("🔐 Nhập mật khẩu truy cập báo cáo nội bộ:", type="password")
    if pwd == st.secrets["APP_PASSWORD"]:
        st.session_state.authenticated = True
        st.rerun()
    elif pwd:
        st.error("❌ Sai mật khẩu truy cập!")
    st.stop()

# Bảng màu mở rộng 24 màu phân biệt rõ nét (ưu tiên tông xanh Agourmet & hài hòa)
MASTER_PALETTE = [
    "#1F3A36", "#2E7D32", "#C8A96A", "#0F766E", "#4D7C0F",
    "#2563EB", "#D97706", "#0D9488", "#4F46E5", "#B45309",
    "#15803D", "#0369A1", "#65A30D", "#7C3AED", "#C2410C",
    "#047857", "#1D4ED8", "#A16207", "#0E7490", "#9333EA",
    "#16A34A", "#0284C7", "#CA8A04", "#374151"
]

NCC_PALETTE = [
    "#1F3A36", "#0F766E", "#C8A96A", "#15803D", "#3B82F6",
    "#B45309", "#0D9488", "#4D7C0F", "#1D4ED8", "#D97706",
    "#047857", "#0369A1", "#65A30D", "#0E7490", "#A16207",
    "#16A34A", "#2563EB", "#CA8A04", "#0284C7", "#3F6212",
    "#115E59", "#1E40AF", "#92400E", "#374151"
]


def render_kpi_card(col, label: str, value: str, delta: str = "", has_data: bool = True):
    cls = "ag-kpi-has-data" if has_data else "ag-kpi-empty"
    delta_html = f'<div class="ag-kpi-delta">{delta}</div>' if delta else ""
    col.markdown(
        f"""
        <div class="ag-kpi-card {cls}">
            <div class="ag-kpi-label">{label}</div>
            <div class="ag-kpi-value">{value}</div>
            {delta_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def normalize_channel_label(val: str) -> str:
    """Chuẩn hóa cột Kênh bán từ Supabase: Shopee -> E-Com, Cửa hàng -> Cửa hàng."""
    raw = str(val or "").strip()
    low = raw.lower().replace("_", " ").replace("-", " ")
    if "shopee" in low or "ecom" in low or "e com" in low or "eshop" in low:
        return "E-Com"
    if "cua hang" in low or "cửa hàng" in low or "pos" in low or "store" in low:
        return "Cửa hàng"
    return raw if raw else "(Chưa phân kênh)"


def build_fixed_color_map(df_full):
    """Tạo từ điển màu cố định cho Nhóm 2, Nhóm 1, Nhà cung cấp và SKU từ dữ liệu gốc"""
    color_map = {}

    if "Nhóm2" in df_full.columns:
        all_n2 = sorted(df_full["Nhóm2"].dropna().unique().tolist())
        for idx, n2 in enumerate(all_n2):
            color_map[n2] = MASTER_PALETTE[idx % len(MASTER_PALETTE)]

    if "Nhóm1" in df_full.columns:
        all_n1 = sorted(df_full["Nhóm1"].dropna().unique().tolist())
        for idx, n1 in enumerate(all_n1):
            c = MASTER_PALETTE[(idx + 5) % len(MASTER_PALETTE)]
            color_map[n1] = c

    if "Nhóm2" in df_full.columns and "Nhóm1" in df_full.columns:
        pairs = df_full[["Nhóm1", "Nhóm2"]].dropna().drop_duplicates()
        for _, row in pairs.iterrows():
            u_name = f"{row['Nhóm1']} ({str(row['Nhóm2'])[:1]})"
            color_map[u_name] = color_map.get(row["Nhóm1"], "#1F3A36")

    if "Nhà cung cấp" in df_full.columns:
        for ncc in df_full["Nhà cung cấp"].dropna().unique():
            h = int(hashlib.md5(str(ncc).encode("utf-8")).hexdigest(), 16)
            color_map[ncc] = MASTER_PALETTE[h % len(MASTER_PALETTE)]

    if "SKU_Label" in df_full.columns:
        for sku in df_full["SKU_Label"].dropna().unique():
            h = int(hashlib.md5(str(sku).encode("utf-8")).hexdigest(), 16)
            color_map[sku] = MASTER_PALETTE[h % len(MASTER_PALETTE)]

    return color_map


def build_ncc_color_map(df_full):
    """Bảng màu riêng cho nhánh Nhà cung cấp (khác tông nhưng đồng nhất dạng biểu đồ)."""
    color_map = {}
    if "Nhóm2" in df_full.columns:
        for idx, n2 in enumerate(sorted(df_full["Nhóm2"].dropna().unique().tolist())):
            color_map[n2] = NCC_PALETTE[idx % len(NCC_PALETTE)]
    if "Nhà cung cấp" in df_full.columns:
        for ncc in df_full["Nhà cung cấp"].dropna().unique():
            h = int(hashlib.md5(f"ncc::{ncc}".encode("utf-8")).hexdigest(), 16)
            color_map[ncc] = NCC_PALETTE[h % len(NCC_PALETTE)]
    if "SKU_Label" in df_full.columns:
        for sku in df_full["SKU_Label"].dropna().unique():
            h = int(hashlib.md5(f"ncc_sku::{sku}".encode("utf-8")).hexdigest(), 16)
            color_map[sku] = NCC_PALETTE[h % len(NCC_PALETTE)]
    return color_map


def render_top10_tables_by_n2(df_hierarchy, child_col, child_label, sort_col, metric_label, key_prefix=""):
    """Hiển thị 4 bảng Top 10 mục con (Nhóm 1 / Nhà cung cấp) cao nhất của 4 nhóm chính trong Nhóm 2."""
    n2_groups = sorted(df_hierarchy["Nhóm2"].dropna().unique().tolist())
    if not n2_groups:
        return
    st.markdown("---")
    st.markdown(f"#### 🏆 Top 10 {child_label} Cao Nhất Theo {metric_label} Của Từng Ngành Hàng Chính (Nhóm 2)")

    for row_start in range(0, len(n2_groups), 2):
        cols = st.columns(2)
        for idx_in_row, n2_name in enumerate(n2_groups[row_start:row_start + 2]):
            with cols[idx_in_row]:
                sub_n2 = (
                    df_hierarchy[df_hierarchy["Nhóm2"] == n2_name]
                    .sort_values(sort_col, ascending=False)
                    .head(10)
                    .copy()
                )
                n2_total_val = df_hierarchy[df_hierarchy["Nhóm2"] == n2_name][sort_col].sum()
                sub_n2.insert(0, "Hạng", range(1, len(sub_n2) + 1))
                sub_n2["Tỷ trọng N2 (%)"] = (sub_n2[sort_col] / n2_total_val * 100) if n2_total_val > 0 else 0

                show_cols = ["Hạng", child_col, "So_SKU", "So_luong", "Doanh_thu", "Loi_nhuan", "Tỷ trọng N2 (%)", "Biên LN (%)"]
                st.markdown(f"**📌 {n2_name}** (Top {len(sub_n2)} {child_label} theo *{metric_label}*)")
                st.dataframe(
                    sub_n2[show_cols],
                    column_config={
                        "So_luong": st.column_config.NumberColumn(format="%.2f"),
                        "Doanh_thu": st.column_config.NumberColumn(format="%,.0f"),
                        "Loi_nhuan": st.column_config.NumberColumn(format="%,.0f"),
                        "Tỷ trọng N2 (%)": st.column_config.NumberColumn(format="%.1f%%"),
                        "Biên LN (%)": st.column_config.NumberColumn(format="%.1f%%"),
                    },
                    use_container_width=True,
                    hide_index=True,
                    height=315,
                    key=f"top10_{key_prefix}_{n2_name}"
                )


def build_complete_daily_series(df_source, master_days_df, group_col, selected_items, value_col):
    if master_days_df.empty or not selected_items:
        return pd.DataFrame(columns=["Ngày_dt", "Ngày hiển thị", group_col, value_col])
    sub = df_source[df_source[group_col].isin(selected_items)]
    grouped = sub.groupby(["Ngày_dt", "Ngày hiển thị", group_col], as_index=False)[value_col].sum()
    grid = master_days_df.assign(key=1).merge(
        pd.DataFrame({group_col: selected_items, "key": 1}), on="key"
    ).drop("key", axis=1)
    complete = (
        grid.merge(grouped, on=["Ngày_dt", "Ngày hiển thị", group_col], how="left")
        .fillna({value_col: 0})
        .sort_values(["Ngày_dt", group_col])
    )
    return complete


def build_line_chart_with_sum(df_line, x_col, y_col, group_col, ordered_items, master_ordered_days, title, legend_title, color_map=None, line_width=2.5, marker_size=7):
    val_fmt = ",.2f" if y_col == "Số lượng" else ",.0f"
    fig = go.Figure()

    df_sum_daily = (
        df_line.groupby(["Ngày_dt", x_col], as_index=False)[y_col]
        .sum()
        .sort_values("Ngày_dt")
    )
    grand_total = df_sum_daily[y_col].sum()

    fig.add_trace(go.Scatter(
        x=df_sum_daily[x_col],
        y=df_sum_daily[y_col],
        mode="lines+markers",
        name=f"∑ TỔNG ({grand_total:{val_fmt}})",
        line=dict(color="#111827", width=2.2, dash="dot"),
        marker=dict(size=6, symbol="diamond", color="#111827"),
        hovertemplate=f"<b>∑ TỔNG NGÀY: %{{y:{val_fmt}}}</b><extra></extra>"
    ))

    for idx, item in enumerate(ordered_items):
        sub = df_line[df_line[group_col] == item].sort_values("Ngày_dt")
        if sub.empty:
            continue
        item_total = sub[y_col].sum()
        color = color_map.get(item, MASTER_PALETTE[idx % len(MASTER_PALETTE)]) if color_map else MASTER_PALETTE[idx % len(MASTER_PALETTE)]
        short_name = item if len(str(item)) <= 32 else str(item)[:30] + "…"
        fig.add_trace(go.Scatter(
            x=sub[x_col],
            y=sub[y_col],
            mode="lines+markers",
            name=f"{short_name} [{item_total:{val_fmt}}]",
            line=dict(color=color, width=line_width),
            marker=dict(size=marker_size, color=color),
            hovertemplate=f"{short_name}: <b>%{{y:{val_fmt}}}</b><extra></extra>"
        ))

    fig.update_layout(
        title=title,
        height=430,
        xaxis_title="Ngày bán",
        yaxis_title=y_col,
        legend_title=f"{legend_title} [Tổng kỳ]",
        hovermode="x unified",
        margin=dict(t=55, l=45, r=20, b=45)
    )
    fig.update_xaxes(type="category", categoryorder="array", categoryarray=master_ordered_days)
    return fig


def build_n2_rev_profit_weekly_chart(df_n2, n2_name):
    """Biểu đồ combo theo tuần: Cột Doanh thu + Cột Lợi nhuận & Đường % tăng trưởng DT (WoW)."""
    if df_n2.empty:
        return go.Figure()

    src = df_n2.copy()
    src["Week_Start"] = src["Ngày_dt"].dt.to_period("W-MON").apply(lambda p: p.start_time)
    weeks_sorted = sorted(src["Week_Start"].dropna().unique().tolist())
    if not weeks_sorted:
        return go.Figure()

    week_label_map = {
        wk: f"Tuần {i + 1}<br>({wk.strftime('%d/%m')})"
        for i, wk in enumerate(weeks_sorted)
    }
    ordered_week_labels = [week_label_map[wk] for wk in weeks_sorted]

    wk_agg = (
        src.groupby("Week_Start", as_index=False)
        .agg(
            Doanh_thu=("Doanh thu", "sum"),
            Loi_nhuan=("Lợi nhuận", "sum")
        )
        .sort_values("Week_Start")
    )
    wk_agg["Week_Label"] = wk_agg["Week_Start"].map(week_label_map)
    prev_rev = wk_agg["Doanh_thu"].shift(1)
    wk_agg["Growth_Pct"] = (
        (wk_agg["Doanh_thu"] - prev_rev) / prev_rev.abs() * 100
    ).where(prev_rev.notna() & (prev_rev != 0), None)

    fig = make_subplots(specs=[[{"secondary_y": True}]])

    fig.add_trace(
        go.Bar(
            x=wk_agg["Week_Label"],
            y=wk_agg["Doanh_thu"],
            name="Doanh thu (VNĐ)",
            marker_color="#1F3A36",
            hovertemplate="Doanh thu: <b>%{y:,.0f} đ</b><extra></extra>"
        ),
        secondary_y=False
    )

    fig.add_trace(
        go.Bar(
            x=wk_agg["Week_Label"],
            y=wk_agg["Loi_nhuan"],
            name="Lợi nhuận (VNĐ)",
            marker_color="#C8A96A",
            hovertemplate="Lợi nhuận: <b>%{y:,.0f} đ</b><extra></extra>"
        ),
        secondary_y=False
    )

    fig.add_trace(
        go.Scatter(
            x=wk_agg["Week_Label"],
            y=wk_agg["Growth_Pct"],
            name="Tăng trưởng DT WoW (%)",
            mode="lines+markers+text",
            line=dict(color="#15803D", width=2.8),
            marker=dict(size=7, color="#15803D"),
            text=[f"{v:+.1f}%" if pd.notna(v) else "" for v in wk_agg["Growth_Pct"]],
            textposition="top center",
            textfont=dict(size=10, color="#14532D"),
            hovertemplate="Tăng trưởng WoW: <b>%{y:+.1f}%</b><extra></extra>"
        ),
        secondary_y=True
    )

    total_rev_n2 = wk_agg["Doanh_thu"].sum()
    total_prof_n2 = wk_agg["Loi_nhuan"].sum()
    margin_n2 = (total_prof_n2 / total_rev_n2 * 100) if total_rev_n2 > 0 else 0

    fig.update_layout(
        title=f"{n2_name}  |  DT: {total_rev_n2:,.0f} đ  •  LN: {total_prof_n2:,.0f} đ ({margin_n2:.1f}%)",
        barmode="group",
        height=400,
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="top", y=-0.22, xanchor="center", x=0.5),
        margin=dict(t=55, l=45, r=45, b=85),
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
    )
    fig.update_xaxes(type="category", categoryorder="array", categoryarray=ordered_week_labels)
    fig.update_yaxes(title_text="VNĐ", secondary_y=False, gridcolor="#E5E7EB")
    fig.update_yaxes(title_text="Tăng trưởng (%)", secondary_y=True, showgrid=False)
    return fig


def build_n2_rev_profit_daily_line_chart(df_n2, master_days_df, n2_name):
    """Đồ thị đường theo ngày riêng cho 1 nhóm: Doanh thu & Lợi nhuận."""
    if df_n2.empty or master_days_df.empty:
        return go.Figure()

    daily_agg = df_n2.groupby(["Ngày_dt", "Ngày hiển thị"], as_index=False).agg(
        Doanh_thu=("Doanh thu", "sum"),
        Loi_nhuan=("Lợi nhuận", "sum")
    )
    merged = (
        master_days_df.merge(daily_agg, on=["Ngày_dt", "Ngày hiển thị"], how="left")
        .fillna({"Doanh_thu": 0, "Loi_nhuan": 0})
        .sort_values("Ngày_dt")
    )

    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=merged["Ngày hiển thị"],
        y=merged["Doanh_thu"],
        mode="lines+markers",
        name=f"Doanh thu [{merged['Doanh_thu'].sum():,.0f}]",
        line=dict(color="#1F3A36", width=2.4),
        marker=dict(size=5),
        hovertemplate="Doanh thu: <b>%{y:,.0f} đ</b><extra></extra>"
    ))
    fig.add_trace(go.Scatter(
        x=merged["Ngày hiển thị"],
        y=merged["Loi_nhuan"],
        mode="lines+markers",
        name=f"Lợi nhuận [{merged['Loi_nhuan'].sum():,.0f}]",
        line=dict(color="#C8A96A", width=2.4),
        marker=dict(size=5),
        hovertemplate="Lợi nhuận: <b>%{y:,.0f} đ</b><extra></extra>"
    ))
    fig.update_layout(
        title=f"{n2_name} — Đường Doanh thu & Lợi nhuận theo ngày",
        height=390,
        xaxis_title="Ngày bán",
        yaxis_title="VNĐ",
        hovermode="x unified",
        legend=dict(orientation="h", yanchor="top", y=-0.22, xanchor="center", x=0.5),
        margin=dict(t=55, l=45, r=20, b=85),
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
    )
    fig.update_xaxes(type="category", categoryorder="array", categoryarray=merged["Ngày hiển thị"].tolist())
    return fig


def render_sku_combo_lookup(df_src: pd.DataFrame, key_prefix: str):
    """Tìm kiếm SKU (1–3 mục, mặc định rỗng) và hiển thị đúng 1 biểu đồ combo Doanh thu, Lợi nhuận & % WoW."""
    st.markdown("---")
    st.markdown("#### 🎯 Tra cứu nhanh SKU (chọn 1–3 SKU — Doanh thu, Lợi nhuận & Tăng trưởng WoW)")

    sku_rank = (
        df_src.groupby("SKU_Label")["Doanh thu"]
        .sum()
        .sort_values(ascending=False)
        .index.tolist()
    )
    if not sku_rank:
        return

    c_kw, c_pick = st.columns([1, 2])
    with c_kw:
        kw = st.text_input(
            "Tìm từ khóa SKU (mã hoặc tên):",
            value="",
            placeholder="Nhập mã hoặc tên SKU...",
            key=f"sku_kw_{key_prefix}"
        ).strip()

    options = [s for s in sku_rank if kw.lower() in s.lower()] if kw else sku_rank
    if not options:
        options = sku_rank

    with c_pick:
        picked_skus = st.multiselect(
            "Chọn 1–3 SKU:",
            options=options,
            default=[],
            max_selections=3,
            key=f"sku_pick_{key_prefix}"
        )

    if not picked_skus:
        st.caption("Chưa chọn SKU — nhập từ khóa và chọn 1–3 SKU để xem biểu đồ Doanh thu, Lợi nhuận & Tăng trưởng WoW.")
        return

    df_sku_sub = df_src[df_src["SKU_Label"].isin(picked_skus)].copy()
    sku_title = " | ".join(s[:35] + "…" if len(s) > 35 else s for s in picked_skus)
    fig_sku_combo = build_n2_rev_profit_weekly_chart(df_sku_sub, f"SKU: {sku_title}")
    st.plotly_chart(fig_sku_combo, use_container_width=True, key=f"sku_combo_{key_prefix}")


# 3. Tải dữ liệu trực tiếp từ Supabase SQL
@st.cache_data(ttl=300, show_spinner="🔄 Đang tải dữ liệu từ máy chủ...")
def load_sql_data():
    engine = create_engine(st.secrets["DATABASE_URL"])
    df_sql = pd.read_sql("SELECT * FROM ban_hang_abl", engine)
    df_sql["Ngày_dt"] = pd.to_datetime(df_sql["Ngày_dt"], errors="coerce")

    brand_col_found = next((c for c in df_sql.columns if c.strip().lower() == "brand"), None)
    if brand_col_found is not None:
        if brand_col_found != "Brand":
            df_sql["Brand"] = df_sql[brand_col_found]
        df_sql["Brand"] = df_sql["Brand"].fillna("").astype(str).str.strip()

    ncc_col_found = next(
        (c for c in df_sql.columns if c.strip().lower().replace("_", " ") in ["nhà cung cấp", "nha cung cap", "ncc", "supplier"]),
        None
    )
    if ncc_col_found is None:
        df_sql["Nhà cung cấp"] = "(Chưa phân Nhà cung cấp)"
    else:
        if ncc_col_found != "Nhà cung cấp":
            df_sql["Nhà cung cấp"] = df_sql[ncc_col_found]
        df_sql["Nhà cung cấp"] = df_sql["Nhà cung cấp"].fillna("(Chưa phân Nhà cung cấp)").astype(str).str.strip()
        df_sql.loc[df_sql["Nhà cung cấp"].isin(["", "nan", "None", "0", "NULL", "null"]), "Nhà cung cấp"] = "(Chưa phân Nhà cung cấp)"

    channel_col_found = next(
        (c for c in df_sql.columns if c.strip().lower().replace("_", " ") in ["kênh bán", "kenh ban", "channel", "kênh"]),
        None
    )
    if channel_col_found is None:
        df_sql["Kênh bán"] = "(Chưa phân kênh)"
    else:
        if channel_col_found != "Kênh bán":
            df_sql["Kênh bán"] = df_sql[channel_col_found]
        df_sql["Kênh bán"] = df_sql["Kênh bán"].fillna("").astype(str).str.strip()
    df_sql["Kenh_ban_hien_thi"] = df_sql["Kênh bán"].apply(normalize_channel_label)

    num_cols = ["Số lượng", "Đơn giá trước thuế", "Doanh thu", "Thuế GTGT", "Giá xuất kho", "Lợi nhuận"]
    for col in num_cols:
        if col in df_sql.columns:
            df_sql[col] = pd.to_numeric(df_sql[col], errors="coerce").fillna(0.0)

    str_cols = [
        "Nhóm2", "Nhóm1", "Brand", "Nhà cung cấp", "Kênh bán", "Kenh_ban_hien_thi",
        "Mã hàng hóa", "Tên hàng hóa", "Đơn vị tính", "Mã đơn hàng eShop",
        "Số hóa đơn", "Nguồn file", "Ngày hiển thị"
    ]
    for col in str_cols:
        if col in df_sql.columns:
            df_sql[col] = df_sql[col].fillna("").astype(str)

    if "SKU_Label" not in df_sql.columns:
        df_sql["SKU_Label"] = df_sql["Mã hàng hóa"] + " - " + df_sql["Tên hàng hóa"]
    else:
        df_sql["SKU_Label"] = df_sql["SKU_Label"].fillna("").astype(str)

    return df_sql


df_all_sql = load_sql_data()

if df_all_sql.empty:
    st.error("Bảng dữ liệu ban_hang_abl trên Supabase đang trống.")
    st.stop()

GLOBAL_COLOR_MAP = build_fixed_color_map(df_all_sql)
NCC_COLOR_MAP = build_ncc_color_map(df_all_sql)

# --- THANH BỘ LỌC BÊN TRÁI (SIDEBAR) ---
st.sidebar.header("📂 Dữ liệu đầu vào")
if st.sidebar.button("🔄 Làm mới dữ liệu từ SQL"):
    st.cache_data.clear()
    st.rerun()

all_sources = sorted(df_all_sql["Nguồn file"].dropna().unique().tolist())
selected_files = st.sidebar.multiselect(
    "Chọn các ngày / file báo cáo:",
    options=all_sources,
    default=all_sources
)

if not selected_files:
    st.warning("⚠️ Vui lòng chọn ít nhất 1 file báo cáo ở thanh bên trái.")
    st.stop()

df_raw_input = df_all_sql[df_all_sql["Nguồn file"].isin(selected_files)].copy()

st.sidebar.markdown("---")
st.sidebar.header("🔍 Bộ lọc phân tích")

files_sig = hashlib.md5("|".join(sorted(selected_files)).encode()).hexdigest()[:10]
valid_dates = df_raw_input["Ngày_dt"].dropna()
df = df_raw_input.copy()

if not valid_dates.empty:
    min_date, max_date = valid_dates.min().date(), valid_dates.max().date()
    if min_date < max_date:
        date_range = st.sidebar.date_input(
            "Chọn khoảng ngày:",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
            key=f"date_range_{files_sig}"
        )
        if isinstance(date_range, tuple) and len(date_range) == 2:
            df = df[(df["Ngày_dt"].dt.date >= date_range[0]) & (df["Ngày_dt"].dt.date <= date_range[1])]
    else:
        st.sidebar.info(f"📅 Dữ liệu 1 ngày: **{min_date.strftime('%d/%m/%Y')}**")

MASTER_DAYS_DF = (
    df[["Ngày_dt", "Ngày hiển thị"]]
    .dropna(subset=["Ngày_dt"])
    .drop_duplicates()
    .sort_values("Ngày_dt")
    .reset_index(drop=True)
)
MASTER_ORDERED_DAYS = MASTER_DAYS_DF["Ngày hiển thị"].tolist()

if MASTER_ORDERED_DAYS:
    st.sidebar.caption(f"🕒 Mốc thời gian đồng bộ: **{MASTER_ORDERED_DAYS[0]}** → **{MASTER_ORDERED_DAYS[-1]}** ({len(MASTER_ORDERED_DAYS)} ngày)")

all_nhom2 = sorted(df["Nhóm2"].unique().tolist())
selected_nhom2 = st.sidebar.multiselect("🗂️ Nhóm 2 (Ngành hàng cha):", options=all_nhom2, default=all_nhom2)
df_after_n2 = df[df["Nhóm2"].isin(selected_nhom2)]

available_nhom1 = sorted(df_after_n2["Nhóm1"].unique().tolist())
selected_nhom1 = st.sidebar.multiselect("📁 Nhóm 1 (Nhóm hàng con):", options=available_nhom1, default=available_nhom1)
df_after_n1 = df_after_n2[df_after_n2["Nhóm1"].isin(selected_nhom1)]

available_nccs = sorted(df_after_n1["Nhà cung cấp"].unique().tolist())
selected_nccs = st.sidebar.multiselect("🏭 Nhà cung cấp:", options=available_nccs, default=available_nccs)

units = sorted(df_after_n1["Đơn vị tính"].unique().tolist())
selected_units = st.sidebar.multiselect("Đơn vị tính:", options=units, default=units)
keyword = st.sidebar.text_input("Tìm tên hàng / mã hàng / mã đơn / NCC:", "")
top_n = st.sidebar.slider("Số lượng Top hiển thị:", min_value=5, max_value=30, value=10, step=5)

df_filtered = df_after_n1[
    df_after_n1["Nhà cung cấp"].isin(selected_nccs) &
    df_after_n1["Đơn vị tính"].isin(selected_units)
].copy()

if keyword.strip():
    kw = keyword.strip()
    df_filtered = df_filtered[
        df_filtered["Tên hàng hóa"].str.contains(kw, case=False, na=False) |
        df_filtered["Mã hàng hóa"].str.contains(kw, case=False, na=False) |
        df_filtered["Mã đơn hàng eShop"].str.contains(kw, case=False, na=False) |
        df_filtered["Nhà cung cấp"].str.contains(kw, case=False, na=False)
    ]

if df_filtered.empty:
    st.warning("Không có giao dịch nào khớp với bộ lọc hiện tại.")
    st.stop()

# --- PHẦN 1: 5 THẺ CHỈ SỐ KPI TỔNG ---
total_rev = df_filtered["Doanh thu"].sum()
total_profit = df_filtered["Lợi nhuận"].sum()
margin_pct = (total_profit / total_rev * 100) if total_rev > 0 else 0
total_orders = df_filtered["Mã đơn hàng eShop"].nunique()
aov = total_rev / total_orders if total_orders > 0 else 0
total_qty = df_filtered["Số lượng"].sum()
has_total = not df_filtered.empty

k1, k2, k3, k4, k5 = st.columns(5)
render_kpi_card(k1, "📈 Doanh thu (trước thuế)", f"{total_rev:,.0f} đ", has_data=has_total)
render_kpi_card(k2, "📈 Lợi nhuận gộp", f"{total_profit:,.0f} đ", f"Biên LN: {margin_pct:.1f}%", has_data=has_total)
render_kpi_card(k3, "🧾 Tổng số đơn hàng", f"{total_orders:,} đơn", has_data=has_total)
render_kpi_card(k4, "🛒 Trung bình / Đơn (AOV)", f"{aov:,.0f} đ", has_data=has_total)
render_kpi_card(k5, "📦 Tổng SL bán ra", f"{total_qty:,.2f}", has_data=has_total)

st.markdown("---")


def render_channel_kpis(df_channel: pd.DataFrame, channel_title: str):
    """Hiển thị 5 thẻ KPI có khung (nền trắng nếu có số, nền xám nhạt nếu rỗng)."""
    has_data = not df_channel.empty
    c_rev = df_channel["Doanh thu"].sum() if has_data else 0.0
    c_profit = df_channel["Lợi nhuận"].sum() if has_data else 0.0
    c_margin = (c_profit / c_rev * 100) if c_rev > 0 else 0.0
    c_orders = df_channel["Mã đơn hàng eShop"].nunique() if has_data else 0
    c_aov = (c_rev / c_orders) if c_orders > 0 else 0.0
    c_qty = df_channel["Số lượng"].sum() if has_data else 0.0

    ck1, ck2, ck3, ck4, ck5 = st.columns(5)
    render_kpi_card(ck1, f"📈 DT {channel_title}", f"{c_rev:,.0f} đ", has_data=has_data)
    render_kpi_card(ck2, f"📈 LN {channel_title}", f"{c_profit:,.0f} đ", f"Biên LN: {c_margin:.1f}%" if has_data else "", has_data=has_data)
    render_kpi_card(ck3, "🧾 Đơn hàng", f"{c_orders:,} đơn", has_data=has_data)
    render_kpi_card(ck4, "🛒 AOV", f"{c_aov:,.0f} đ", has_data=has_data)
    render_kpi_card(ck5, "📦 SL bán ra", f"{c_qty:,.2f}", has_data=has_data)


def render_channel_dashboard(df_channel: pd.DataFrame, channel_key: str, channel_title: str):
    """Render phần chọn chế độ & tab phân tích chi tiết của 1 kênh bán."""
    if df_channel.empty:
        st.info(f"Không có dữ liệu giao dịch cho kênh **{channel_title}** theo bộ lọc hiện tại.")
        return

    df_daily_raw = df_channel.groupby(["Ngày_dt", "Ngày hiển thị"], as_index=False).agg(
        Doanh_thu=("Doanh thu", "sum"),
        Loi_nhuan=("Lợi nhuận", "sum"),
        Gia_von=("Giá xuất kho", "sum"),
        So_don=("Mã đơn hàng eShop", "nunique"),
        So_luong=("Số lượng", "sum"),
        So_dong=("Mã hàng hóa", "count")
    )
    df_daily = (
        MASTER_DAYS_DF.merge(df_daily_raw, on=["Ngày_dt", "Ngày hiển thị"], how="left")
        .fillna({"Doanh_thu": 0, "Loi_nhuan": 0, "Gia_von": 0, "So_don": 0, "So_luong": 0, "So_dong": 0})
        .sort_values("Ngày_dt")
    )
    df_daily["So_don"] = df_daily["So_don"].astype(int)
    df_daily["So_dong"] = df_daily["So_dong"].astype(int)

    df_prod = df_channel.groupby(["Nhóm2", "Nhóm1", "Nhà cung cấp", "Mã hàng hóa", "Tên hàng hóa", "Đơn vị tính"], as_index=False).agg(
        So_luong=("Số lượng", "sum"),
        Doanh_thu=("Doanh thu", "sum"),
        Gia_von=("Giá xuất kho", "sum"),
        Loi_nhuan=("Lợi nhuận", "sum"),
        So_don=("Mã đơn hàng eShop", "nunique")
    )

    df_loss = df_channel[df_channel["Lợi nhuận"] < 0].sort_values("Lợi nhuận")
    df_zero_cost = df_channel[(df_channel["Giá xuất kho"] == 0) & (df_channel["Doanh thu"] > 0)]

    view_mode = st.radio(
        "🧭 Chế độ phân tích cấu trúc danh mục:",
        [
            "🗂️ Phân tích theo Nhóm Hàng (N2 → N1 → SKU)",
            "🏭 Phân tích theo Nhà cung cấp (N2 → Nhà cung cấp → SKU)"
        ],
        horizontal=True,
        key=f"dashboard_view_mode_{channel_key}"
    )

    st.markdown("---")

    if view_mode == "🗂️ Phân tích theo Nhóm Hàng (N2 → N1 → SKU)":
        tab_grp, tab_n1_sku, tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "🗂️ Phân tích nhóm hàng (N2 → N1)",
            "📦 Phân tích nhóm hàng (N1 → SKU)",
            "📅 Xu hướng theo Ngày",
            "📈 Biến động từng SKU",
            "🏆 Top Sản Phẩm",
            "⚠️ Cảnh báo Lỗ & Giá vốn",
            "📋 Sổ Chi Tiết"
        ])

        with tab_grp:
            st.subheader(f"🗂️ Cơ Cấu & Xu Hướng Bán Hàng ({channel_title}): Nhóm 2 (Cha) → Nhóm 1 (Con)")

            c_grp1, c_grp2 = st.columns([1.2, 1.5])
            with c_grp1:
                grp_metric_lbl = st.radio("Chọn chỉ số phân tích nhóm hàng:", ["Doanh thu", "Lợi nhuận", "Số lượng"], horizontal=True, key=f"grp_metric_{channel_key}")
            with c_grp2:
                hide_old_unassigned = st.checkbox("Ẩn dữ liệu '(Chưa phân Nhóm)' từ các file cũ để xem rõ Nhóm 2 → Nhóm 1", value=True, key=f"hide_old_n2_{channel_key}")

            grp_col_map = {"Doanh thu": "Doanh_thu", "Lợi nhuận": "Loi_nhuan", "Số lượng": "So_luong"}
            grp_col = grp_col_map[grp_metric_lbl]

            df_grp_src = df_channel.copy()
            if hide_old_unassigned:
                df_grp_src = df_grp_src[
                    (~df_grp_src["Nhóm2"].str.contains("Chưa phân", na=False)) &
                    (~df_grp_src["Nhóm1"].str.contains("Chưa phân", na=False))
                ]

            if df_grp_src.empty:
                st.warning("⚠️ Các file đang chọn chưa có dữ liệu Nhóm 1 / Nhóm 2.")
            else:
                grp_rev_total = df_grp_src["Doanh thu"].sum()

                df_nhom2_sum = df_grp_src.groupby("Nhóm2", as_index=False).agg(
                    So_SKU=("Mã hàng hóa", "nunique"), So_luong=("Số lượng", "sum"),
                    Doanh_thu=("Doanh thu", "sum"), Gia_von=("Giá xuất kho", "sum"), Loi_nhuan=("Lợi nhuận", "sum")
                ).sort_values(grp_col, ascending=False)
                df_nhom2_sum["Tỷ trọng DT (%)"] = (df_nhom2_sum["Doanh_thu"] / grp_rev_total * 100) if grp_rev_total > 0 else 0
                df_nhom2_sum["Biên LN (%)"] = (df_nhom2_sum["Loi_nhuan"] / df_nhom2_sum["Doanh_thu"] * 100).where(df_nhom2_sum["Doanh_thu"] > 0, 0)

                df_hierarchy = df_grp_src.groupby(["Nhóm2", "Nhóm1"], as_index=False).agg(
                    So_SKU=("Mã hàng hóa", "nunique"), So_luong=("Số lượng", "sum"),
                    Doanh_thu=("Doanh thu", "sum"), Gia_von=("Giá xuất kho", "sum"), Loi_nhuan=("Lợi nhuận", "sum")
                ).sort_values(["Nhóm2", grp_col], ascending=[True, False])
                df_hierarchy["Tỷ trọng DT (%)"] = (df_hierarchy["Doanh_thu"] / grp_rev_total * 100) if grp_rev_total > 0 else 0
                df_hierarchy["Biên LN (%)"] = (df_hierarchy["Loi_nhuan"] / df_hierarchy["Doanh_thu"] * 100).where(df_hierarchy["Doanh_thu"] > 0, 0)

                g_col1, g_col2 = st.columns([1.1, 1.2])
                with g_col1:
                    df_sun = df_hierarchy[df_hierarchy[grp_col] > 0].copy()
                    if not df_sun.empty:
                        fig_sun = px.sunburst(
                            df_sun, path=["Nhóm2", "Nhóm1"], values=grp_col, color="Nhóm2",
                            color_discrete_map=GLOBAL_COLOR_MAP,
                            title=f"Cơ Cấu Tỷ Trọng {grp_metric_lbl}: Nhóm 2 (Vòng trong) → Nhóm 1 (Vòng ngoài)"
                        )
                        fig_sun.update_traces(textinfo="label+percent parent")
                        fig_sun.update_layout(height=470, margin=dict(t=50, l=10, r=10, b=10))
                        st.plotly_chart(fig_sun, use_container_width=True, key=f"sun_{channel_key}")
                    else:
                        st.info("Không có giá trị dương để vẽ biểu đồ tỷ trọng.")

                with g_col2:
                    df_n1_rank = df_hierarchy.sort_values(grp_col, ascending=True).tail(15)
                    fig_n1 = px.bar(
                        df_n1_rank, x=grp_col, y="Nhóm1", color="Nhóm2", color_discrete_map=GLOBAL_COLOR_MAP,
                        orientation="h", text=grp_col, title=f"Top 15 Nhóm 1 (Con) Cao Nhất Theo {grp_metric_lbl}",
                        hover_data=["Nhóm2", "So_SKU", "So_luong", "Doanh_thu", "Loi_nhuan"]
                    )
                    txt_fmt = "%{text:,.2f}" if grp_col == "So_luong" else "%{text:,.0f}"
                    fig_n1.update_traces(texttemplate=txt_fmt, textposition="outside")
                    fig_n1.update_layout(height=470, yaxis_title="Nhóm 1 (Con)", xaxis_title=grp_metric_lbl, legend_title="Nhóm 2 (Cha)")
                    st.plotly_chart(fig_n1, use_container_width=True, key=f"n1_bar_{channel_key}")

                st.markdown("---")
                st.markdown("#### 📊 Doanh thu, Lợi nhuận & Tăng trưởng Riêng Từng Ngành Hàng Chính (Nhóm 2)")

                trend_style_n2 = st.radio(
                    "Kiểu biểu đồ xu hướng 4 nhóm A / B / C / D:",
                    ["Combo Cột Tuần (Doanh thu & Lợi nhuận + Đường % Tăng trưởng)", "Đồ thị đường theo ngày (Doanh thu & Lợi nhuận)"],
                    horizontal=True,
                    key=f"trend_style_n2_{channel_key}"
                )

                target_n2_groups = [
                    "A: Thực phẩm khô & Gia vị",
                    "B: Đồ uống, Sữa & Bánh kẹo",
                    "C: Thực phẩm tươi sống & Đồ mát",
                    "D: Gia dụng & Hóa phẩm",
                ]
                existing_n2 = sorted(df_grp_src["Nhóm2"].dropna().unique().tolist())
                ordered_n2_show = [g for g in target_n2_groups if g in existing_n2] + [
                    g for g in existing_n2 if g not in target_n2_groups
                ]

                for row_start in range(0, len(ordered_n2_show), 2):
                    grid_cols = st.columns(2)
                    for col_idx, n2_name in enumerate(ordered_n2_show[row_start:row_start + 2]):
                        with grid_cols[col_idx]:
                            df_single_n2 = df_grp_src[df_grp_src["Nhóm2"] == n2_name].copy()
                            if trend_style_n2.startswith("Combo"):
                                fig_n2_card = build_n2_rev_profit_weekly_chart(df_single_n2, n2_name)
                            else:
                                fig_n2_card = build_n2_rev_profit_daily_line_chart(df_single_n2, MASTER_DAYS_DF, n2_name)
                            st.plotly_chart(fig_n2_card, use_container_width=True, key=f"n2_card_{channel_key}_{n2_name}")

                st.markdown("---")
                b_col1, b_col2 = st.columns([1, 1.3])
                with b_col1:
                    st.markdown("#### 📌 Tổng hợp theo Nhóm 2 (Ngành hàng cha)")
                    st.dataframe(df_nhom2_sum, use_container_width=True, hide_index=True, height=320, key=f"n2_sum_{channel_key}")
                with b_col2:
                    st.markdown("#### 📋 Chi tiết phân cấp Nhóm 2 → Nhóm 1 (Nhóm con)")
                    st.dataframe(df_hierarchy, use_container_width=True, hide_index=True, height=320, key=f"n2_hier_{channel_key}")

                render_top10_tables_by_n2(df_hierarchy, "Nhóm1", "Nhóm 1", grp_col, grp_metric_lbl, key_prefix=channel_key)

        with tab_n1_sku:
            st.subheader("📦 Cơ Cấu & Xu Hướng Bán Hàng: Nhóm 1 (Cha) → SKU (Chi tiết)")

            c_n1s_1, c_n1s_2, c_n1s_3 = st.columns([1.1, 1.3, 1.5])
            with c_n1s_1:
                n1s_metric_lbl = st.radio("Chọn chỉ số phân tích N1 → SKU:", ["Doanh thu", "Lợi nhuận", "Số lượng"], horizontal=True, key=f"n1s_metric_{channel_key}")
            with c_n1s_2:
                hide_old_n1s = st.checkbox("Ẩn dữ liệu '(Chưa phân Nhóm)' từ file cũ", value=True, key=f"hide_old_n1s_{channel_key}")
            with c_n1s_3:
                max_sku_per_n1 = st.slider("Số SKU tối đa mỗi Nhóm 1 trên vòng tròn:", 5, 30, 12, 1, key=f"max_sku_n1_{channel_key}")

            n1s_col_map = {"Doanh thu": "Doanh_thu", "Lợi nhuận": "Loi_nhuan", "Số lượng": "So_luong"}
            n1s_col = n1s_col_map[n1s_metric_lbl]

            df_n1s_src = df_channel.copy()
            if hide_old_n1s:
                df_n1s_src = df_n1s_src[~df_n1s_src["Nhóm1"].str.contains("Chưa phân", na=False)]

            if df_n1s_src.empty:
                st.warning("⚠️ Các file đang chọn chưa có dữ liệu Nhóm 1.")
            else:
                n1s_rev_total = df_n1s_src["Doanh thu"].sum()
                df_n1_sku_hier = df_n1s_src.groupby(["Nhóm1", "Mã hàng hóa", "Tên hàng hóa", "SKU_Label", "Đơn vị tính"], as_index=False).agg(
                    So_don=("Mã đơn hàng eShop", "nunique"), So_luong=("Số lượng", "sum"),
                    Doanh_thu=("Doanh thu", "sum"), Gia_von=("Giá xuất kho", "sum"), Loi_nhuan=("Lợi nhuận", "sum")
                ).sort_values(["Nhóm1", n1s_col], ascending=[True, False])
                df_n1_sku_hier["Tỷ trọng DT (%)"] = (df_n1_sku_hier["Doanh_thu"] / n1s_rev_total * 100) if n1s_rev_total > 0 else 0
                df_n1_sku_hier["Biên LN (%)"] = (df_n1_sku_hier["Loi_nhuan"] / df_n1_sku_hier["Doanh_thu"] * 100).where(df_n1_sku_hier["Doanh_thu"] > 0, 0)

                ns_col1, ns_col2 = st.columns([1.1, 1.2])
                with ns_col1:
                    df_sun_n1s = df_n1_sku_hier[df_n1_sku_hier[n1s_col] > 0].groupby("Nhóm1", group_keys=False).head(max_sku_per_n1).copy()
                    df_sun_n1s["SKU_Short"] = df_sun_n1s["Tên hàng hóa"].apply(lambda x: x[:26] + "..." if len(x) > 26 else x)
                    if not df_sun_n1s.empty:
                        fig_sun_n1s = px.sunburst(df_sun_n1s, path=["Nhóm1", "SKU_Short"], values=n1s_col, color="Nhóm1", color_discrete_map=GLOBAL_COLOR_MAP, title=f"Cơ Cấu Tỷ Trọng {n1s_metric_lbl}: Nhóm 1 → SKU")
                        fig_sun_n1s.update_traces(textinfo="label+percent parent")
                        fig_sun_n1s.update_layout(height=470, margin=dict(t=50, l=10, r=10, b=10))
                        st.plotly_chart(fig_sun_n1s, use_container_width=True, key=f"sun_n1s_{channel_key}")
                with ns_col2:
                    df_sku_rank_n1 = df_n1_sku_hier.sort_values(n1s_col, ascending=True).tail(15)
                    fig_sku_n1_bar = px.bar(df_sku_rank_n1, x=n1s_col, y="Tên hàng hóa", color="Nhóm1", color_discrete_map=GLOBAL_COLOR_MAP, orientation="h", text=n1s_col, title=f"Top 15 SKU Cao Nhất Theo {n1s_metric_lbl}")
                    fig_sku_n1_bar.update_traces(texttemplate="%{text:,.0f}" if n1s_col != "So_luong" else "%{text:,.2f}", textposition="outside")
                    fig_sku_n1_bar.update_layout(height=470)
                    st.plotly_chart(fig_sku_n1_bar, use_container_width=True, key=f"sku_n1_bar_{channel_key}")

                render_sku_combo_lookup(df_n1s_src, key_prefix=f"n1_sku_{channel_key}")

        with tab1:
            st.subheader("📅 Diễn biến Doanh thu & Lợi nhuận theo ngày")
            fig_day = go.Figure()
            fig_day.add_trace(go.Bar(x=df_daily["Ngày hiển thị"], y=df_daily["Doanh_thu"], name="Doanh thu", marker_color="#1F3A36"))
            fig_day.add_trace(go.Scatter(x=df_daily["Ngày hiển thị"], y=df_daily["Loi_nhuan"], name="Lợi nhuận gộp", mode="lines+markers", line=dict(color="#C8A96A", width=3)))
            fig_day.update_layout(height=430, hovermode="x unified")
            fig_day.update_xaxes(type="category", categoryorder="array", categoryarray=MASTER_ORDERED_DAYS)
            st.plotly_chart(fig_day, use_container_width=True, key=f"tab1_day_{channel_key}")

        with tab2:
            st.subheader("📈 Biến Động Doanh Số / Lợi Nhuận / Số Lượng Của Từng Mặt Hàng (SKU)")
            sku_by_rev = df_channel.groupby("SKU_Label")["Doanh thu"].sum().sort_values(ascending=False).index.tolist()
            selected_skus = st.multiselect("Chọn các mặt hàng muốn so sánh:", options=sku_by_rev, default=sku_by_rev[:5], key=f"tab2_skus_{channel_key}")
            metric_choice = st.radio("Chỉ số hiển thị:", ["Doanh thu", "Lợi nhuận", "Số lượng"], horizontal=True, key=f"tab2_metric_{channel_key}")
            if selected_skus:
                df_sku_line = build_complete_daily_series(df_channel, MASTER_DAYS_DF, "SKU_Label", selected_skus, metric_choice)
                st.plotly_chart(build_line_chart_with_sum(df_sku_line, "Ngày hiển thị", metric_choice, "SKU_Label", selected_skus, MASTER_ORDERED_DAYS, f"So sánh biến động {metric_choice}", "SKU", GLOBAL_COLOR_MAP), use_container_width=True, key=f"tab2_chart_{channel_key}")

        with tab3:
            col_a, col_b = st.columns(2)
            with col_a:
                st.plotly_chart(px.bar(df_prod.sort_values("Doanh_thu", ascending=True).tail(top_n), x="Doanh_thu", y="Tên hàng hóa", color="Nhóm2", color_discrete_map=GLOBAL_COLOR_MAP, orientation="h", title=f"Top {top_n} Doanh Thu Cao Nhất"), use_container_width=True, key=f"tab3_rev_{channel_key}")
            with col_b:
                st.plotly_chart(px.bar(df_prod.sort_values("Loi_nhuan", ascending=True).tail(top_n), x="Loi_nhuan", y="Tên hàng hóa", color="Nhóm2", color_discrete_map=GLOBAL_COLOR_MAP, orientation="h", title=f"Top {top_n} Lợi Nhuận Gộp Cao Nhất"), use_container_width=True, key=f"tab3_prof_{channel_key}")

        with tab4:
            st.write(f"🔴 Giao dịch bán lỗ: {len(df_loss)} dòng | 🟡 Giá xuất kho = 0: {len(df_zero_cost)} dòng")
            st.dataframe(df_loss, use_container_width=True, hide_index=True, key=f"tab4_loss_{channel_key}")

        with tab5:
            display_cols = [
                "Ngày hiển thị", "Kênh bán", "Nhóm2", "Nhóm1", "Nhà cung cấp", "Mã đơn hàng eShop", "Số hóa đơn",
                "Mã hàng hóa", "Tên hàng hóa", "Đơn vị tính", "Số lượng",
                "Đơn giá trước thuế", "Doanh thu", "Thuế GTGT", "Giá xuất kho", "Lợi nhuận", "Nguồn file"
            ]
            cols_exist = [c for c in display_cols if c in df_channel.columns]
            st.dataframe(df_channel[cols_exist], use_container_width=True, hide_index=True, height=420, key=f"tab5_tbl_{channel_key}")

    else:
        tab_grp_ncc, tab_ncc_sku, tab1, tab2, tab3, tab4, tab5 = st.tabs([
            "🏭 Phân tích NCC (N2 → Nhà cung cấp)",
            "📦 Phân tích NCC (Nhà cung cấp → SKU)",
            "📅 Xu hướng theo Ngày",
            "📈 Biến động từng SKU",
            "🏆 Top Sản Phẩm",
            "⚠️ Cảnh báo Lỗ & Giá vốn",
            "📋 Sổ Chi Tiết"
        ])

        with tab_grp_ncc:
            st.subheader(f"🏭 Cơ Cấu & Xu Hướng Bán Hàng ({channel_title}): Nhóm 2 (Cha) → Nhà cung cấp (Con)")

            c_ncc1, c_ncc2 = st.columns([1.2, 1.5])
            with c_ncc1:
                ncc_metric_lbl = st.radio("Chọn chỉ số phân tích Nhà cung cấp:", ["Doanh thu", "Lợi nhuận", "Số lượng"], horizontal=True, key=f"ncc_metric_{channel_key}")
            with c_ncc2:
                hide_old_ncc = st.checkbox("Ẩn dữ liệu '(Chưa phân Nhóm)' / '(Chưa phân Nhà cung cấp)'", value=True, key=f"hide_old_ncc_{channel_key}")

            ncc_col_map = {"Doanh thu": "Doanh_thu", "Lợi nhuận": "Loi_nhuan", "Số lượng": "So_luong"}
            ncc_col = ncc_col_map[ncc_metric_lbl]

            df_ncc_src = df_channel.copy()
            if hide_old_ncc:
                df_ncc_src = df_ncc_src[
                    (~df_ncc_src["Nhóm2"].str.contains("Chưa phân", na=False)) &
                    (~df_ncc_src["Nhà cung cấp"].str.contains("Chưa phân", na=False))
                ]

            if df_ncc_src.empty:
                st.warning("⚠️ Các file đang chọn chưa có dữ liệu Nhóm 2 / Nhà cung cấp.")
            else:
                ncc_rev_total = df_ncc_src["Doanh thu"].sum()

                df_ncc_n2_sum = df_ncc_src.groupby("Nhóm2", as_index=False).agg(
                    So_SKU=("Mã hàng hóa", "nunique"), So_luong=("Số lượng", "sum"),
                    Doanh_thu=("Doanh thu", "sum"), Gia_von=("Giá xuất kho", "sum"), Loi_nhuan=("Lợi nhuận", "sum")
                ).sort_values(ncc_col, ascending=False)
                df_ncc_n2_sum["Tỷ trọng DT (%)"] = (df_ncc_n2_sum["Doanh_thu"] / ncc_rev_total * 100) if ncc_rev_total > 0 else 0
                df_ncc_n2_sum["Biên LN (%)"] = (df_ncc_n2_sum["Loi_nhuan"] / df_ncc_n2_sum["Doanh_thu"] * 100).where(df_ncc_n2_sum["Doanh_thu"] > 0, 0)

                df_ncc_hierarchy = df_ncc_src.groupby(["Nhóm2", "Nhà cung cấp"], as_index=False).agg(
                    So_SKU=("Mã hàng hóa", "nunique"), So_luong=("Số lượng", "sum"),
                    Doanh_thu=("Doanh thu", "sum"), Gia_von=("Giá xuất kho", "sum"), Loi_nhuan=("Lợi nhuận", "sum")
                ).sort_values(["Nhóm2", ncc_col], ascending=[True, False])
                df_ncc_hierarchy["Tỷ trọng DT (%)"] = (df_ncc_hierarchy["Doanh_thu"] / ncc_rev_total * 100) if ncc_rev_total > 0 else 0
                df_ncc_hierarchy["Biên LN (%)"] = (df_ncc_hierarchy["Loi_nhuan"] / df_ncc_hierarchy["Doanh_thu"] * 100).where(df_ncc_hierarchy["Doanh_thu"] > 0, 0)

                nc_col1, nc_col2 = st.columns([1.1, 1.2])
                with nc_col1:
                    df_sun_ncc = df_ncc_hierarchy[df_ncc_hierarchy[ncc_col] > 0].copy()
                    if not df_sun_ncc.empty:
                        fig_sun_ncc = px.sunburst(
                            df_sun_ncc, path=["Nhóm2", "Nhà cung cấp"], values=ncc_col, color="Nhóm2",
                            color_discrete_map=NCC_COLOR_MAP,
                            title=f"Cơ Cấu Tỷ Trọng {ncc_metric_lbl}: Nhóm 2 (Vòng trong) → Nhà cung cấp (Vòng ngoài)"
                        )
                        fig_sun_ncc.update_traces(textinfo="label+percent parent")
                        fig_sun_ncc.update_layout(height=470, margin=dict(t=50, l=10, r=10, b=10))
                        st.plotly_chart(fig_sun_ncc, use_container_width=True, key=f"sun_ncc_{channel_key}")
                    else:
                        st.info("Không có giá trị dương để vẽ biểu đồ tỷ trọng.")

                with nc_col2:
                    df_ncc_rank = df_ncc_hierarchy.sort_values(ncc_col, ascending=True).tail(15)
                    fig_ncc_bar = px.bar(
                        df_ncc_rank, x=ncc_col, y="Nhà cung cấp", color="Nhóm2", color_discrete_map=NCC_COLOR_MAP,
                        orientation="h", text=ncc_col, title=f"Top 15 Nhà cung cấp (Con) Cao Nhất Theo {ncc_metric_lbl}",
                        hover_data=["Nhóm2", "So_SKU", "So_luong", "Doanh_thu", "Loi_nhuan"]
                    )
                    txt_fmt = "%{text:,.2f}" if ncc_col == "So_luong" else "%{text:,.0f}"
                    fig_ncc_bar.update_traces(texttemplate=txt_fmt, textposition="outside")
                    fig_ncc_bar.update_layout(height=470, yaxis_title="Nhà cung cấp (Con)", xaxis_title=ncc_metric_lbl, legend_title="Nhóm 2 (Cha)")
                    st.plotly_chart(fig_ncc_bar, use_container_width=True, key=f"ncc_bar_{channel_key}")

                st.markdown("---")
                st.markdown("#### 📊 Doanh thu, Lợi nhuận & Tăng trưởng Riêng Từng Ngành Hàng Chính (Nhóm 2)")

                trend_style_ncc_n2 = st.radio(
                    "Kiểu biểu đồ xu hướng 4 nhóm A / B / C / D:",
                    ["Combo Cột Tuần (Doanh thu & Lợi nhuận + Đường % Tăng trưởng)", "Đồ thị đường theo ngày (Doanh thu & Lợi nhuận)"],
                    horizontal=True,
                    key=f"trend_style_ncc_n2_{channel_key}"
                )

                target_n2_groups = [
                    "A: Thực phẩm khô & Gia vị",
                    "B: Đồ uống, Sữa & Bánh kẹo",
                    "C: Thực phẩm tươi sống & Đồ mát",
                    "D: Gia dụng & Hóa phẩm",
                ]
                existing_n2 = sorted(df_ncc_src["Nhóm2"].dropna().unique().tolist())
                ordered_n2_show = [g for g in target_n2_groups if g in existing_n2] + [
                    g for g in existing_n2 if g not in target_n2_groups
                ]

                for row_start in range(0, len(ordered_n2_show), 2):
                    grid_cols = st.columns(2)
                    for col_idx, n2_name in enumerate(ordered_n2_show[row_start:row_start + 2]):
                        with grid_cols[col_idx]:
                            df_single_n2 = df_ncc_src[df_ncc_src["Nhóm2"] == n2_name].copy()
                            if trend_style_ncc_n2.startswith("Combo"):
                                fig_n2_card = build_n2_rev_profit_weekly_chart(df_single_n2, n2_name)
                            else:
                                fig_n2_card = build_n2_rev_profit_daily_line_chart(df_single_n2, MASTER_DAYS_DF, n2_name)
                            st.plotly_chart(fig_n2_card, use_container_width=True, key=f"ncc_n2_card_{channel_key}_{n2_name}")

                st.markdown("---")
                nb_ncc1, nb_ncc2 = st.columns([1, 1.3])
                with nb_ncc1:
                    st.markdown("#### 📌 Tổng hợp theo Nhóm 2 (Ngành hàng cha)")
                    st.dataframe(df_ncc_n2_sum, use_container_width=True, hide_index=True, height=320, key=f"ncc_n2_sum_{channel_key}")
                with nb_ncc2:
                    st.markdown("#### 📋 Chi tiết phân cấp Nhóm 2 → Nhà cung cấp")
                    st.dataframe(df_ncc_hierarchy, use_container_width=True, hide_index=True, height=320, key=f"ncc_hier_{channel_key}")

                render_top10_tables_by_n2(df_ncc_hierarchy, "Nhà cung cấp", "Nhà cung cấp", ncc_col, ncc_metric_lbl, key_prefix=f"ncc_{channel_key}")

        with tab_ncc_sku:
            st.subheader(f"📦 Cơ Cấu & Xu Hướng Bán Hàng ({channel_title}): Nhà cung cấp (Cha) → SKU (Chi tiết)")

            c_ns1, c_ns2, c_ns3 = st.columns([1.1, 1.3, 1.5])
            with c_ns1:
                nccs_metric_lbl = st.radio("Chọn chỉ số phân tích NCC → SKU:", ["Doanh thu", "Lợi nhuận", "Số lượng"], horizontal=True, key=f"nccs_metric_{channel_key}")
            with c_ns2:
                hide_old_nccs = st.checkbox("Ẩn dữ liệu '(Chưa phân Nhà cung cấp)'", value=True, key=f"hide_old_nccs_{channel_key}")
            with c_ns3:
                max_sku_per_ncc = st.slider("Số SKU tối đa mỗi NCC trên vòng tròn:", 5, 30, 12, 1, key=f"max_sku_ncc_{channel_key}")

            nccs_col_map = {"Doanh thu": "Doanh_thu", "Lợi nhuận": "Loi_nhuan", "Số lượng": "So_luong"}
            nccs_col = nccs_col_map[nccs_metric_lbl]

            df_nccs_src = df_channel.copy()
            if hide_old_nccs:
                df_nccs_src = df_nccs_src[~df_nccs_src["Nhà cung cấp"].str.contains("Chưa phân", na=False)]

            if df_nccs_src.empty:
                st.warning("⚠️ Các file đang chọn chưa có dữ liệu Nhà cung cấp.")
            else:
                nccs_rev_total = df_nccs_src["Doanh thu"].sum()
                df_ncc_sku_hier = df_nccs_src.groupby(["Nhà cung cấp", "Mã hàng hóa", "Tên hàng hóa", "SKU_Label", "Đơn vị tính"], as_index=False).agg(
                    So_don=("Mã đơn hàng eShop", "nunique"), So_luong=("Số lượng", "sum"),
                    Doanh_thu=("Doanh thu", "sum"), Gia_von=("Giá xuất kho", "sum"), Loi_nhuan=("Lợi nhuận", "sum")
                ).sort_values(["Nhà cung cấp", nccs_col], ascending=[True, False])
                df_ncc_sku_hier["Tỷ trọng DT (%)"] = (df_ncc_sku_hier["Doanh_thu"] / nccs_rev_total * 100) if nccs_rev_total > 0 else 0
                df_ncc_sku_hier["Biên LN (%)"] = (df_ncc_sku_hier["Loi_nhuan"] / df_ncc_sku_hier["Doanh_thu"] * 100).where(df_ncc_sku_hier["Doanh_thu"] > 0, 0)

                nsc_col1, nsc_col2 = st.columns([1.1, 1.2])
                with nsc_col1:
                    df_sun_nccs = df_ncc_sku_hier[df_ncc_sku_hier[nccs_col] > 0].groupby("Nhà cung cấp", group_keys=False).head(max_sku_per_ncc).copy()
                    df_sun_nccs["SKU_Short"] = df_sun_nccs["Tên hàng hóa"].apply(lambda x: x[:26] + "..." if len(x) > 26 else x)
                    if not df_sun_nccs.empty:
                        fig_sun_nccs = px.sunburst(df_sun_nccs, path=["Nhà cung cấp", "SKU_Short"], values=nccs_col, color="Nhà cung cấp", color_discrete_map=NCC_COLOR_MAP, title=f"Cơ Cấu Tỷ Trọng {nccs_metric_lbl}: Nhà cung cấp → SKU")
                        fig_sun_nccs.update_traces(textinfo="label+percent parent")
                        fig_sun_nccs.update_layout(height=470, margin=dict(t=50, l=10, r=10, b=10))
                        st.plotly_chart(fig_sun_nccs, use_container_width=True, key=f"sun_nccs_{channel_key}")
                with nsc_col2:
                    df_sku_rank_ncc = df_ncc_sku_hier.sort_values(nccs_col, ascending=True).tail(15)
                    fig_sku_ncc_bar = px.bar(df_sku_rank_ncc, x=nccs_col, y="Tên hàng hóa", color="Nhà cung cấp", color_discrete_map=NCC_COLOR_MAP, orientation="h", text=nccs_col, title=f"Top 15 SKU Cao Nhất Theo {nccs_metric_lbl}")
                    fig_sku_ncc_bar.update_traces(texttemplate="%{text:,.0f}" if nccs_col != "So_luong" else "%{text:,.2f}", textposition="outside")
                    fig_sku_ncc_bar.update_layout(height=470)
                    st.plotly_chart(fig_sku_ncc_bar, use_container_width=True, key=f"sku_ncc_bar_{channel_key}")

                render_sku_combo_lookup(df_nccs_src, key_prefix=f"ncc_sku_{channel_key}")

        with tab1:
            st.subheader("📅 Diễn biến Doanh thu & Lợi nhuận theo ngày")
            fig_day = go.Figure()
            fig_day.add_trace(go.Bar(x=df_daily["Ngày hiển thị"], y=df_daily["Doanh_thu"], name="Doanh thu", marker_color="#1F3A36"))
            fig_day.add_trace(go.Scatter(x=df_daily["Ngày hiển thị"], y=df_daily["Loi_nhuan"], name="Lợi nhuận gộp", mode="lines+markers", line=dict(color="#C8A96A", width=3)))
            fig_day.update_layout(height=430, hovermode="x unified")
            fig_day.update_xaxes(type="category", categoryorder="array", categoryarray=MASTER_ORDERED_DAYS)
            st.plotly_chart(fig_day, use_container_width=True, key=f"ncc_tab1_{channel_key}")

        with tab2:
            st.subheader("📈 Biến Động Doanh Số / Lợi Nhuận / Số Lượng Của Từng Mặt Hàng (SKU)")
            sku_by_rev = df_channel.groupby("SKU_Label")["Doanh thu"].sum().sort_values(ascending=False).index.tolist()
            selected_skus = st.multiselect("Chọn các mặt hàng muốn so sánh:", options=sku_by_rev, default=sku_by_rev[:5], key=f"ncc_tab2_skus_{channel_key}")
            metric_choice = st.radio("Chỉ số hiển thị:", ["Doanh thu", "Lợi nhuận", "Số lượng"], horizontal=True, key=f"ncc_tab2_metric_{channel_key}")
            if selected_skus:
                df_sku_line = build_complete_daily_series(df_channel, MASTER_DAYS_DF, "SKU_Label", selected_skus, metric_choice)
                st.plotly_chart(build_line_chart_with_sum(df_sku_line, "Ngày hiển thị", metric_choice, "SKU_Label", selected_skus, MASTER_ORDERED_DAYS, f"So sánh biến động {metric_choice}", "SKU", NCC_COLOR_MAP), use_container_width=True, key=f"ncc_tab2_chart_{channel_key}")

        with tab3:
            col_a, col_b = st.columns(2)
            with col_a:
                st.plotly_chart(px.bar(df_prod.sort_values("Doanh_thu", ascending=True).tail(top_n), x="Doanh_thu", y="Tên hàng hóa", color="Nhà cung cấp", color_discrete_map=NCC_COLOR_MAP, orientation="h", title=f"Top {top_n} Doanh Thu Cao Nhất"), use_container_width=True, key=f"ncc_tab3_rev_{channel_key}")
            with col_b:
                st.plotly_chart(px.bar(df_prod.sort_values("Loi_nhuan", ascending=True).tail(top_n), x="Loi_nhuan", y="Tên hàng hóa", color="Nhà cung cấp", color_discrete_map=NCC_COLOR_MAP, orientation="h", title=f"Top {top_n} Lợi Nhuận Gộp Cao Nhất"), use_container_width=True, key=f"ncc_tab3_prof_{channel_key}")

        with tab4:
            st.write(f"🔴 Giao dịch bán lỗ: {len(df_loss)} dòng | 🟡 Giá xuất kho = 0: {len(df_zero_cost)} dòng")
            st.dataframe(df_loss, use_container_width=True, hide_index=True, key=f"ncc_tab4_loss_{channel_key}")

        with tab5:
            display_cols = [
                "Ngày hiển thị", "Kênh bán", "Nhóm2", "Nhóm1", "Nhà cung cấp", "Mã đơn hàng eShop", "Số hóa đơn",
                "Mã hàng hóa", "Tên hàng hóa", "Đơn vị tính", "Số lượng",
                "Đơn giá trước thuế", "Doanh thu", "Thuế GTGT", "Giá xuất kho", "Lợi nhuận", "Nguồn file"
            ]
            cols_exist = [c for c in display_cols if c in df_channel.columns]
            st.dataframe(df_channel[cols_exist], use_container_width=True, hide_index=True, height=420, key=f"ncc_tab5_tbl_{channel_key}")


# --- PHẦN 2: VÙNG TỔNG QUAN 2 KÊNH (TRÊN) — MODULE BIỂU ĐỒ KÊNH ĐANG CHỌN (DƯỚI CÙNG) ---
if "open_channel_module" not in st.session_state:
    st.session_state.open_channel_module = "store"

df_store = df_filtered[df_filtered["Kenh_ban_hien_thi"] == "Cửa hàng"].copy()
df_ecom = df_filtered[df_filtered["Kenh_ban_hien_thi"] == "E-Com"].copy()

# 1) Khối KPI Cửa hàng
store_status = "<span>Đang xem</span>" if st.session_state.open_channel_module == "store" else "<span>Chờ chọn</span>"
st.markdown(
    f'<div class="ag-channel-header"><span>🏪 Kênh Cửa hàng</span>{store_status}</div>',
    unsafe_allow_html=True,
)
render_channel_kpis(df_store, "Cửa hàng")
c_btn_s, _ = st.columns([1.8, 4.2])
with c_btn_s:
    label_store = "✅ Đang hiển thị" if st.session_state.open_channel_module == "store" else "📊 Xem biểu đồ "
    if st.button(label_store, key="btn_open_store", use_container_width=True):
        st.session_state.open_channel_module = "store"
        st.rerun()

# 2) Khối KPI E-Com nằm ngay dưới Cửa hàng (không bị đẩy xuống khi mở biểu đồ Cửa hàng)
ecom_status = "<span>Đang xem</span>" if st.session_state.open_channel_module == "ecom" else "<span>Chờ chọn</span>"
st.markdown(
    f'<div class="ag-channel-header"><span>🛒 Kênh E-Com</span>{ecom_status}</div>',
    unsafe_allow_html=True,
)
render_channel_kpis(df_ecom, "E-Com")
c_btn_e, _ = st.columns([1.8, 4.2])
with c_btn_e:
    label_ecom = "✅ Đang hiển thị" if st.session_state.open_channel_module == "ecom" else "📊 Xem biểu đồ"
    if st.button(label_ecom, key="btn_open_ecom", use_container_width=True):
        st.session_state.open_channel_module = "ecom"
        st.rerun()

# 3) Vùng module & biểu đồ của kênh đang chọn luôn nằm ở dưới cùng
st.markdown("---")
if st.session_state.open_channel_module == "ecom":
    st.markdown('<div class="ag-channel-header"><span>📊 Biểu Đồ Chi Tiết — Kênh E-Com</span></div>', unsafe_allow_html=True)
    render_channel_dashboard(df_ecom, channel_key="ecom", channel_title="E-Com")
else:
    st.markdown('<div class="ag-channel-header"><span>📊 Biểu Đồ Chi Tiết — Kênh Cửa hàng</span></div>', unsafe_allow_html=True)
    render_channel_dashboard(df_store, channel_key="store", channel_title="Cửa hàng")
