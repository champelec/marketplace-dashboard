"""
Дашборд эффективности рекламы маркетплейсов
Ozon | Яндекс Маркет | Wildberries
"""
import tempfile
import os
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from datetime import date, timedelta

import parsers
import store

# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Дашборд рекламы маркетплейсов",
    page_icon="📊",
    layout="wide",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
.metric-card {
    background: #f8f9fa;
    border-radius: 10px;
    padding: 16px 20px;
    border-left: 4px solid #4e79a7;
    margin-bottom: 8px;
}
.alert-red   { border-left-color: #e15759 !important; background: #fff5f5; }
.alert-yellow{ border-left-color: #f28e2b !important; background: #fffbf0; }
.alert-green { border-left-color: #59a14f !important; background: #f0fff4; }
.upload-status { font-size: 0.85em; padding: 4px 8px; border-radius: 4px; }
</style>
""", unsafe_allow_html=True)


# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.title("📊 Реклама МП")
    st.divider()

    # ── File upload ───────────────────────────────────────────────────────────
    st.subheader("📁 Загрузка данных")
    uploaded_files = st.file_uploader(
        "Загрузите файлы отчётов",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        help="Поддерживаются: Ozon Аналитика продвижения, ЯМ Буст/CPM/Полки",
    )

    if uploaded_files:
        if st.button("▶ Загрузить в базу", type="primary", use_container_width=True):
            upload_log = []
            for f in uploaded_files:
                with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
                    tmp.write(f.read())
                    tmp_path = tmp.name
                try:
                    rows, warnings, detected = parsers.detect_and_parse(tmp_path, f.name)
                    if rows:
                        added, updated = store.upsert(rows)
                        status = "✅"
                        msg = f"{detected}: {added} новых, {updated} обновлено"
                    else:
                        status = "❌" if not warnings else "⚠️"
                        msg = f"{detected}: " + "; ".join(warnings[:2])
                    upload_log.append((status, f.name, msg, warnings))
                except Exception as e:
                    upload_log.append(("❌", f.name, str(e), []))
                finally:
                    os.unlink(tmp_path)

            for status, fname, msg, warns in upload_log:
                st.markdown(f"**{status} {fname}**  \n`{msg}`")
                if warns and status == "⚠️":
                    with st.expander("Подробности"):
                        for w in warns:
                            st.write(f"• {w}")
            st.rerun()

    st.divider()

    # ── Plan settings ─────────────────────────────────────────────────────────
    st.subheader("🎯 Плановые показатели")
    plan_month = st.selectbox("Месяц плана", options=["Апрель 2026", "Май 2026", "Июнь 2026"])
    plan_spend = st.number_input("Плановый расход, ₽/мес", min_value=0, value=2_000_000, step=50_000, format="%d")
    plan_orders = st.number_input("Плановые заказы, шт/мес", min_value=0, value=500, step=10)
    plan_drr = st.number_input("Плановый ДРР, %", min_value=0.0, value=25.0, step=0.5)

    if st.button("🗑 Очистить базу данных", use_container_width=True):
        if st.session_state.get("confirm_clear"):
            store.clear()
            st.session_state.confirm_clear = False
            st.success("База очищена")
            st.rerun()
        else:
            st.session_state.confirm_clear = True
            st.warning("Нажмите ещё раз для подтверждения")


# ── Load data ─────────────────────────────────────────────────────────────────
df_all = store.load()

if df_all.empty:
    st.info("📭 Нет данных. Загрузите отчёты в боковой панели слева.")
    st.stop()

df_all["date"] = pd.to_datetime(df_all["date"])

# ── Filters ───────────────────────────────────────────────────────────────────
st.markdown("## 📊 Дашборд эффективности рекламы")

col_f1, col_f2, col_f3, col_f4 = st.columns(4)

date_min = df_all["date"].min().date()
date_max = df_all["date"].max().date()

with col_f1:
    date_range = st.date_input(
        "📅 Период",
        value=(date_min, date_max),
        min_value=date_min,
        max_value=date_max,
    )
    if isinstance(date_range, (list, tuple)) and len(date_range) == 2:
        d_from, d_to = date_range
    else:
        d_from = d_to = date_range[0] if date_range else date_min

with col_f2:
    mp_opts = sorted(df_all["marketplace"].dropna().unique())
    sel_mp = st.multiselect("🛒 Маркетплейс", mp_opts, default=mp_opts)

with col_f3:
    pl_opts = sorted(df_all["product_line"].dropna().unique())
    sel_pl = st.multiselect("📦 Продуктовая линейка", pl_opts, default=pl_opts)

with col_f4:
    fmt_opts = sorted(df_all["format"].dropna().unique())
    sel_fmt = st.multiselect("📣 Формат рекламы", fmt_opts, default=fmt_opts)

# Apply filters
df = df_all.copy()
df = df[df["date"].dt.date.between(d_from, d_to)]
if sel_mp:
    df = df[df["marketplace"].isin(sel_mp)]
if sel_pl:
    df = df[df["product_line"].isin(sel_pl)]
if sel_fmt:
    df = df[df["format"].isin(sel_fmt)]

if df.empty:
    st.warning("По выбранным фильтрам данных нет.")
    st.stop()


# ── Helpers ───────────────────────────────────────────────────────────────────
def fmt_rub(v):
    if v is None or pd.isna(v):
        return "—"
    return f"{v:,.0f} ₽".replace(",", " ")


def fmt_pct(v):
    if v is None or pd.isna(v):
        return "—"
    return f"{v:.1f}%"


def calc_agg(df):
    spend = df["spend"].sum()
    revenue = df["revenue"].sum()
    orders = df["orders"].sum()
    clicks = df["clicks"].sum()
    impressions = df["impressions"].sum()
    drr = spend / revenue * 100 if revenue else None
    cpo = spend / orders if orders else None
    cpc = spend / clicks if clicks else None
    cpm = spend / impressions * 1000 if impressions else None
    return spend, revenue, orders, clicks, impressions, drr, cpo, cpc, cpm


# ── Calculate plan progress ───────────────────────────────────────────────────
days_in_period = (d_to - d_from).days + 1
days_in_month = 30
plan_spend_period = plan_spend / days_in_month * days_in_period
plan_orders_period = plan_orders / days_in_month * days_in_period

spend, revenue, orders, clicks, impressions, drr, cpo, cpc, cpm = calc_agg(df)

pct_spend = spend / plan_spend_period * 100 if plan_spend_period else None
pct_orders = orders / plan_orders_period * 100 if plan_orders_period else None
drr_delta = (drr - plan_drr) if (drr and plan_drr) else None

# ── KPI tiles ────────────────────────────────────────────────────────────────
st.markdown("### 📈 Ключевые метрики")

kpi1, kpi2, kpi3, kpi4, kpi5, kpi6 = st.columns(6)

kpi1.metric("💸 Расход", fmt_rub(spend),
            delta=f"{pct_spend:.0f}% от плана" if pct_spend else None,
            delta_color="normal")
kpi2.metric("💰 Выручка", fmt_rub(revenue))
kpi3.metric("🛍 Заказы", f"{orders:,}".replace(",", " "),
            delta=f"{pct_orders:.0f}% от плана" if pct_orders else None,
            delta_color="normal")
kpi4.metric("📊 ДРР", fmt_pct(drr),
            delta=f"{drr_delta:+.1f}% к плану" if drr_delta else None,
            delta_color="inverse")
kpi5.metric("🖱 CPC", fmt_rub(cpc))
kpi6.metric("👁 CPM", fmt_rub(cpm) if cpm else "—")


# ── Alerts ────────────────────────────────────────────────────────────────────
alerts = []
if drr and plan_drr and drr > plan_drr * 1.1:
    alerts.append(("🔴", f"ДРР {drr:.1f}% превышает план {plan_drr}% более чем на 10%"))
if pct_spend and pct_spend < 80:
    alerts.append(("🟡", f"Расход отстаёт от плана: {pct_spend:.0f}% выполнения"))
if pct_spend and pct_spend > 110:
    alerts.append(("🔴", f"Перерасход: {pct_spend:.0f}% от плана"))

if alerts:
    st.markdown("### ⚠️ Отклонения")
    for icon, msg in alerts:
        css = "alert-red" if icon == "🔴" else "alert-yellow"
        st.markdown(f'<div class="metric-card {css}">{icon} {msg}</div>', unsafe_allow_html=True)


# ── Charts ────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown("### 📉 Динамика по дням")

daily = (
    df.groupby("date")
    .agg(spend=("spend", "sum"), revenue=("revenue", "sum"), orders=("orders", "sum"))
    .reset_index()
)
daily["drr"] = daily.apply(
    lambda r: r["spend"] / r["revenue"] * 100 if r["revenue"] else None, axis=1
)

tab_spend, tab_orders, tab_drr = st.tabs(["Расход", "Заказы", "ДРР"])

with tab_spend:
    fig = px.bar(daily, x="date", y="spend", labels={"spend": "Расход, ₽", "date": ""},
                 color_discrete_sequence=["#4e79a7"])
    # Plan line
    fig.add_hline(y=plan_spend_period / days_in_period if days_in_period else 0,
                  line_dash="dash", line_color="gray",
                  annotation_text="  план/день")
    fig.update_layout(height=320, margin=dict(t=20, b=20))
    st.plotly_chart(fig, use_container_width=True)

with tab_orders:
    fig = px.bar(daily, x="date", y="orders", labels={"orders": "Заказы, шт", "date": ""},
                 color_discrete_sequence=["#59a14f"])
    fig.update_layout(height=320, margin=dict(t=20, b=20))
    st.plotly_chart(fig, use_container_width=True)

with tab_drr:
    fig = px.line(daily, x="date", y="drr", labels={"drr": "ДРР, %", "date": ""},
                  markers=True, color_discrete_sequence=["#e15759"])
    fig.add_hline(y=plan_drr, line_dash="dash", line_color="gray",
                  annotation_text=f"  план {plan_drr}%")
    fig.update_layout(height=320, margin=dict(t=20, b=20))
    st.plotly_chart(fig, use_container_width=True)


# ── Breakdown charts ─────────────────────────────────────────────────────────
st.markdown("---")
st.markdown("### 🔍 Разбивки")

ch1, ch2 = st.columns(2)

with ch1:
    by_mp = df.groupby("marketplace").agg(spend=("spend", "sum")).reset_index()
    fig = px.pie(by_mp, values="spend", names="marketplace", title="Расход по маркетплейсам",
                 color_discrete_sequence=px.colors.qualitative.Set2)
    fig.update_layout(height=300, margin=dict(t=40, b=10))
    st.plotly_chart(fig, use_container_width=True)

with ch2:
    by_pl = df.groupby("product_line").agg(spend=("spend", "sum")).reset_index()
    fig = px.bar(by_pl, x="product_line", y="spend", title="Расход по продуктовым линейкам",
                 labels={"spend": "Расход, ₽", "product_line": ""},
                 color="product_line", color_discrete_sequence=px.colors.qualitative.Set2)
    fig.update_layout(height=300, margin=dict(t=40, b=10), showlegend=False)
    st.plotly_chart(fig, use_container_width=True)

ch3, ch4 = st.columns(2)

with ch3:
    by_fmt = df.groupby("format").agg(spend=("spend", "sum")).reset_index().sort_values("spend", ascending=True)
    fig = px.bar(by_fmt, x="spend", y="format", orientation="h", title="Расход по форматам",
                 labels={"spend": "Расход, ₽", "format": ""},
                 color_discrete_sequence=["#4e79a7"])
    fig.update_layout(height=320, margin=dict(t=40, b=10))
    st.plotly_chart(fig, use_container_width=True)

with ch4:
    by_pl_orders = (
        df.groupby("product_line")
        .agg(orders=("orders", "sum"), revenue=("revenue", "sum"), spend=("spend", "sum"))
        .reset_index()
    )
    by_pl_orders["drr"] = by_pl_orders.apply(
        lambda r: r["spend"] / r["revenue"] * 100 if r["revenue"] else None, axis=1
    )
    fig = px.bar(
        by_pl_orders, x="product_line", y=["orders", "revenue"],
        barmode="group", title="Заказы и выручка по линейкам",
        labels={"value": "", "product_line": "", "variable": ""},
        color_discrete_sequence=["#59a14f", "#4e79a7"],
    )
    fig.update_layout(height=320, margin=dict(t=40, b=10))
    st.plotly_chart(fig, use_container_width=True)


# ── Table: by SKU ────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown("### 📋 Детальная таблица по SKU")

by_sku = (
    df.groupby(["marketplace", "product_line", "sku", "product_name"])
    .agg(
        impressions=("impressions", "sum"),
        clicks=("clicks", "sum"),
        orders=("orders", "sum"),
        revenue=("revenue", "sum"),
        spend=("spend", "sum"),
    )
    .reset_index()
)
by_sku["ДРР, %"] = by_sku.apply(
    lambda r: round(r["spend"] / r["revenue"] * 100, 1) if r["revenue"] else None, axis=1
)
by_sku["CPO, ₽"] = by_sku.apply(
    lambda r: round(r["spend"] / r["orders"], 0) if r["orders"] else None, axis=1
)
by_sku["CPC, ₽"] = by_sku.apply(
    lambda r: round(r["spend"] / r["clicks"], 2) if r["clicks"] else None, axis=1
)
by_sku = by_sku.rename(columns={
    "marketplace": "Площадка", "product_line": "Линейка", "sku": "SKU",
    "product_name": "Товар", "impressions": "Показы",
    "clicks": "Клики", "orders": "Заказы",
    "revenue": "Выручка, ₽", "spend": "Расход, ₽",
})
by_sku = by_sku.sort_values("Расход, ₽", ascending=False)

# Highlight rows where ДРР > plan
def highlight_drr(row):
    if pd.notna(row.get("ДРР, %")) and row["ДРР, %"] > plan_drr:
        return ["background-color: #fff0f0"] * len(row)
    return [""] * len(row)

st.dataframe(
    by_sku.style.apply(highlight_drr, axis=1).format({
        "Расход, ₽": "{:,.0f}",
        "Выручка, ₽": "{:,.0f}",
        "Показы": "{:,.0f}",
        "Клики": "{:,.0f}",
    }),
    use_container_width=True,
    height=420,
)


# ── Table: by campaign ───────────────────────────────────────────────────────
with st.expander("📣 По кампаниям"):
    by_camp = (
        df.groupby(["marketplace", "format", "campaign_id", "campaign_name"])
        .agg(
            impressions=("impressions", "sum"),
            clicks=("clicks", "sum"),
            orders=("orders", "sum"),
            revenue=("revenue", "sum"),
            spend=("spend", "sum"),
        )
        .reset_index()
    )
    by_camp["ДРР, %"] = by_camp.apply(
        lambda r: round(r["spend"] / r["revenue"] * 100, 1) if r["revenue"] else None, axis=1
    )
    by_camp = by_camp.rename(columns={
        "marketplace": "Площадка", "format": "Формат",
        "campaign_id": "ID кампании", "campaign_name": "Кампания",
        "impressions": "Показы", "clicks": "Клики", "orders": "Заказы",
        "revenue": "Выручка, ₽", "spend": "Расход, ₽",
    }).sort_values("Расход, ₽", ascending=False)
    st.dataframe(by_camp, use_container_width=True, height=350)


# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("---")
total_rows = len(df_all)
st.caption(
    f"📦 В базе данных: {total_rows} строк | "
    f"Период фильтра: {d_from} – {d_to} | "
    f"Строк в выборке: {len(df)}"
)
