import re
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st


st.set_page_config(page_title="羽毛球馆经营分析看板", page_icon="🏸", layout="wide")

DEFAULT_FILE = Path("超级鹰金融城店支付订单列表汇总（2026年5月）.xlsx")
WEEKDAY_ORDER = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]

ALIASES = {
    "order_id": ["订单编号", "订单号", "order_id", "id"],
    "date": ["消费时间", "日期", "date", "下单日期", "支付时间", "订单时间"],
    "pay_time": ["支付时间", "pay_time", "付款时间"],
    "revenue": ["实付金额", "订单金额", "revenue", "金额", "支付金额", "应付金额"],
    "refund": ["退款金额", "refund", "退款"],
    "details": ["订单明细", "明细", "详情", "商品明细"],
    "court": ["场地", "court", "location", "场地名称"],
    "time_slot": ["时间段", "time_slot", "时段"],
    "channel": ["支付类型", "渠道", "channel", "来源"],
    "membership_type": ["会员类型", "membership_type", "用户类型"],
    "status": ["支付状态", "订单状态", "status"],
    "business_type": ["业务类型", "类型", "项目/分类"],
    "customer": ["顾客信息", "客户信息", "会员信息", "customer"],
    "store": ["所属门店", "门店", "store"],
}


def find_col(df: pd.DataFrame, key: str) -> str | None:
    exact = {str(c).strip().lower(): c for c in df.columns}
    for alias in ALIASES[key]:
        if alias.lower() in exact:
            return exact[alias.lower()]
    for col in df.columns:
        text = str(col).strip().lower()
        if any(alias.lower() in text for alias in ALIASES[key]):
            return col
    return None


@st.cache_data(show_spinner=False)
def read_excel(file) -> pd.DataFrame:
    workbook = pd.ExcelFile(file)
    frames = []
    for sheet in workbook.sheet_names:
        frame = pd.read_excel(workbook, sheet_name=sheet).dropna(how="all")
        if not frame.empty:
            frame["source_sheet"] = sheet
            frames.append(frame)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def to_number(series: pd.Series, default=0) -> pd.Series:
    cleaned = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.extract(r"(-?\d+(?:\.\d+)?)", expand=False)
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(default)


def normalize_channel(value: object) -> str:
    text = "" if pd.isna(value) else str(value)
    if any(word in text for word in ["趣运动", "小程序", "线上"]):
        return "小程序"
    if any(word in text for word in ["电话", "来电"]):
        return "电话"
    if any(word in text for word in ["美团", "抖音", "团购"]):
        return "团购"
    if any(word in text for word in ["扫码", "现金", "富掌柜", "微信", "支付宝", "对公"]):
        return "线下"
    if "储值" in text:
        return "会员储值"
    if "免费" in text:
        return "活动免费"
    return text or "未知"


def normalize_member(payment_type: object, customer: object, explicit: object = None) -> str:
    if explicit is not None and not pd.isna(explicit) and str(explicit).strip():
        return str(explicit)
    text = f"{'' if pd.isna(payment_type) else payment_type}{'' if pd.isna(customer) else customer}"
    return "会员" if any(word in str(text) for word in ["会员", "储值", "余额", "卡"]) else "散客"


def parse_detail_line(line: str) -> dict:
    line = str(line)
    parts = [p.strip() for p in re.split(r"[，,]", line) if p.strip()]
    date_match = re.search(r"(20\d{2}[-/]\d{1,2}[-/]\d{1,2})", line)
    slot_match = re.search(r"(\d{1,2}:\d{2})\s*[-~—]\s*(\d{1,2}:\d{2})", line)
    qty_match = re.search(r"[×xX*]\s*(\d+(?:\.\d+)?)", line)
    price_match = re.search(r"(-?\d+(?:\.\d+)?)\s*元", line)
    court = next(
        (p for p in parts if "场" in p and not re.search(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", p)),
        None,
    )

    start, end = (slot_match.group(1), slot_match.group(2)) if slot_match else (None, None)
    duration = np.nan
    if start and end:
        start_hour_value = int(start.split(":")[0]) + int(start.split(":")[1]) / 60
        end_hour_value = int(end.split(":")[0]) + int(end.split(":")[1]) / 60
        duration = end_hour_value - start_hour_value
        if duration <= 0:
            duration += 24

    return {
        "item": parts[0] if parts else "",
        "court": court,
        "date": date_match.group(1).replace("/", "-") if date_match else None,
        "time_slot": f"{start}-{end}" if start and end else None,
        "start_hour": int(start.split(":")[0]) if start else np.nan,
        "duration_hours": duration,
        "quantity": float(qty_match.group(1)) if qty_match else 1.0,
        "line_revenue_raw": float(price_match.group(1)) if price_match else np.nan,
    }


@st.cache_data(show_spinner=False)
def normalize_orders(raw_df: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    df = raw_df.copy()
    cols = {key: find_col(df, key) for key in ALIASES}
    if cols["revenue"] is None:
        raise ValueError("未识别到金额字段，请确认 Excel 中有“实付金额 / 订单金额 / revenue”等列。")

    df["_order_id"] = (
        df[cols["order_id"]].astype(str)
        if cols["order_id"]
        else pd.Series([f"row-{i}" for i in range(len(df))], index=df.index)
    )
    df["_order_revenue"] = to_number(df[cols["revenue"]])
    df["_refund"] = to_number(df[cols["refund"]]) if cols["refund"] else 0
    df["_net_revenue"] = (df["_order_revenue"] - df["_refund"]).clip(lower=0)
    df["_status"] = df[cols["status"]].astype(str) if cols["status"] else "未知"
    df.loc[df["_status"].str.contains("全额退款", na=False), "_net_revenue"] = 0
    df["_order_date"] = pd.to_datetime(df[cols["date"]], errors="coerce") if cols["date"] else pd.NaT
    if cols["pay_time"]:
        df["_order_date"] = df["_order_date"].fillna(pd.to_datetime(df[cols["pay_time"]], errors="coerce"))

    rows = []
    for _, row in df.iterrows():
        if cols["details"] and not pd.isna(row.get(cols["details"])):
            lines = [x.strip() for x in str(row[cols["details"]]).splitlines() if x.strip()]
        else:
            lines = [""]
        parsed = [parse_detail_line(line) for line in lines] or [parse_detail_line("")]
        prices = np.array([p["line_revenue_raw"] for p in parsed], dtype=float)
        price_sum = np.nansum(prices)
        net_revenue = float(row["_net_revenue"])

        for index, detail in enumerate(parsed):
            if np.isfinite(detail["line_revenue_raw"]) and price_sum > 0:
                revenue = net_revenue * detail["line_revenue_raw"] / price_sum
            else:
                revenue = net_revenue / len(parsed)

            detail_date = pd.to_datetime(detail["date"], errors="coerce") if detail["date"] else pd.NaT
            channel_raw = row.get(cols["channel"], "未知") if cols["channel"] else "未知"
            rows.append(
                {
                    "order_id": row["_order_id"],
                    "date": detail_date if pd.notna(detail_date) else row["_order_date"],
                    "revenue": revenue,
                    "court": detail["court"] or (row.get(cols["court"]) if cols["court"] else None),
                    "time_slot": detail["time_slot"] or (row.get(cols["time_slot"]) if cols["time_slot"] else None),
                    "start_hour": detail["start_hour"],
                    "duration_hours": detail["duration_hours"],
                    "quantity": detail["quantity"],
                    "line_no": index + 1,
                    "item": detail["item"],
                    "business_type": row.get(cols["business_type"], "未知") if cols["business_type"] else "未知",
                    "channel_raw": channel_raw,
                    "channel": normalize_channel(channel_raw),
                    "membership_type": normalize_member(
                        channel_raw,
                        row.get(cols["customer"]) if cols["customer"] else None,
                        row.get(cols["membership_type"]) if cols["membership_type"] else None,
                    ),
                    "status": row["_status"],
                }
            )

    out = pd.DataFrame(rows)
    out["date"] = pd.to_datetime(out["date"], errors="coerce")
    out = out.dropna(subset=["date"])
    out["day"] = out["date"].dt.date
    out["month"] = out["date"].dt.to_period("M").dt.to_timestamp()
    out["weekday_no"] = out["date"].dt.weekday
    out["weekday"] = out["weekday_no"].map(dict(enumerate(WEEKDAY_ORDER)))
    out["hour_label"] = out["start_hour"].apply(lambda x: f"{int(x):02d}:00" if pd.notna(x) else "未知")
    out["is_court_booking"] = out["court"].notna() & out["time_slot"].notna()
    out["occupied_hours"] = np.where(out["is_court_booking"], out["duration_hours"].fillna(1), 0)
    return out, cols


def currency(value: float) -> str:
    return f"¥{value:,.0f}"


def build_ai_summary(df: pd.DataFrame) -> list[str]:
    court_df = df[df["is_court_booking"]].copy()
    if court_df.empty:
        return ["当前筛选范围内没有可解析的场地预订明细，建议检查“订单明细”格式。"]

    slot = court_df.groupby("hour_label", as_index=False).agg(
        revenue=("revenue", "sum"),
        occupied_hours=("occupied_hours", "sum"),
        orders=("order_id", "nunique"),
    )
    best_slot = slot.sort_values(["revenue", "occupied_hours"], ascending=False).head(1)
    worst_slot = slot[slot["occupied_hours"] > 0].sort_values(["revenue", "occupied_hours"]).head(1)

    court = court_df.groupby("court", as_index=False).agg(
        revenue=("revenue", "sum"),
        occupied_hours=("occupied_hours", "sum"),
        orders=("order_id", "nunique"),
    )
    low_courts = court.sort_values(["occupied_hours", "revenue"]).head(3)

    channel = df.groupby("channel", as_index=False).agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"))
    channel["avg_order"] = channel["revenue"] / channel["orders"].replace(0, np.nan)
    min_orders = max(3, channel["orders"].median() * 0.2)
    inefficient = channel[channel["orders"] >= min_orders].sort_values("avg_order").head(1)

    lines = []
    if not best_slot.empty:
        row = best_slot.iloc[0]
        lines.append(f"生意最好时段：{row['hour_label']}，收入 {currency(row['revenue'])}，占用 {row['occupied_hours']:.0f} 小时。")
    if not worst_slot.empty:
        row = worst_slot.iloc[0]
        lines.append(f"生意最弱时段：{row['hour_label']}，收入 {currency(row['revenue'])}，占用 {row['occupied_hours']:.0f} 小时。")
    if not low_courts.empty:
        text = "、".join(f"{r.court}({r.occupied_hours:.0f}小时)" for r in low_courts.itertuples(index=False))
        lines.append(f"利用不足场地：{text}。")
    if not inefficient.empty:
        row = inefficient.iloc[0]
        lines.append(f"渠道效率偏低：{row['channel']}，客单价约 {currency(row['avg_order'])}。")

    lines.extend(
        [
            "提升建议1：把高峰时段做分层定价或套餐锁客，优先提升高需求时段的单小时收入。",
            "提升建议2：对低利用率场地推出工作日白天、午间和临近开场特价，并在小程序入口做显著曝光。",
            "提升建议3：将低客单价渠道拆成新客引流和复购转化两类，团购负责拉新，成交后引导储值卡或会员次卡。",
        ]
    )
    return lines


st.markdown(
    """
    <style>
    .main .block-container {padding-top: 1.4rem;}
    div[data-testid="stMetric"] {
        background: #ffffff;
        border: 1px solid #e5e7eb;
        border-radius: 8px;
        padding: 14px 16px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("羽毛球馆经营分析 Web 看板")
st.caption("支持本地默认 Excel 和在线上传 Excel；适合部署到 Streamlit Cloud 后分享给老板查看。")

with st.sidebar:
    st.header("数据")
    uploaded = st.file_uploader("上传 Excel 文件", type=["xlsx", "xls"])
    st.caption("未上传时，应用会读取项目目录中的默认 Excel 文件。")

try:
    source = uploaded if uploaded is not None else DEFAULT_FILE
    if source is DEFAULT_FILE and not DEFAULT_FILE.exists():
        st.error("未找到默认 Excel 文件，请上传一份订单 Excel。")
        st.stop()
    with st.spinner("正在读取并解析订单明细..."):
        raw = read_excel(source)
        data, detected_cols = normalize_orders(raw)
        data = data[(data["date"] >= "2026-05-01") & (data["date"] < "2026-06-01")].copy()
except Exception as exc:
    st.error(f"数据读取失败：{exc}")
    st.stop()

if data.empty:
    st.warning("没有读取到可分析的数据。")
    st.stop()

with st.sidebar:
    st.header("筛选")
    min_day = data["date"].min().date()
    max_day = data["date"].max().date()
    date_range = st.date_input("日期范围", value=(min_day, max_day), min_value=min_day, max_value=max_day)
    start_day, end_day = date_range if len(date_range) == 2 else (min_day, max_day)

    business_options = sorted([str(x) for x in data["business_type"].dropna().unique()])
    selected_business = st.multiselect("业务类型", business_options, default=business_options)
    channels = sorted([str(x) for x in data["channel"].dropna().unique()])
    selected_channels = st.multiselect("渠道", channels, default=channels)
    only_court = st.checkbox("仅看可解析场地预订", value=False)

filtered = data[
    (data["date"].dt.date >= start_day)
    & (data["date"].dt.date <= end_day)
    & (data["business_type"].astype(str).isin(selected_business))
    & (data["channel"].astype(str).isin(selected_channels))
].copy()
if only_court:
    filtered = filtered[filtered["is_court_booking"]]

if filtered.empty:
    st.warning("当前筛选条件下没有数据。")
    st.stop()

total_revenue = filtered["revenue"].sum()
total_orders = filtered["order_id"].nunique()
avg_order = total_revenue / total_orders if total_orders else 0
court_rows = filtered[filtered["is_court_booking"]]

tabs = st.tabs(["总览页", "时间分析", "场地分析", "渠道分析", "用户结构", "经营分析AI结论", "数据明细"])

with tabs[0]:
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("总收入", currency(total_revenue), help="按净收入统计：实付金额 - 退款金额，全额退款计为 0。")
    c2.metric("总订单数", f"{total_orders:,}")
    c3.metric("客单价", currency(avg_order))
    c4.metric("可解析场地小时", f"{court_rows['occupied_hours'].sum():,.0f} 小时")

    daily = filtered.groupby("day", as_index=False).agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"))
    monthly = filtered.groupby("month", as_index=False).agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"))
    mode = st.segmented_control("趋势粒度", ["按天", "按月"], default="按天")
    trend = daily if mode == "按天" else monthly
    x_col = "day" if mode == "按天" else "month"
    fig = px.line(trend, x=x_col, y="revenue", markers=True, title="收入趋势")
    fig.update_layout(yaxis_title="收入", xaxis_title="", hovermode="x unified")
    st.plotly_chart(fig, width="stretch")

    col_a, col_b = st.columns(2)
    with col_a:
        fig = px.bar(monthly, x="month", y="revenue", text_auto=".2s", title="月度收入")
        fig.update_layout(xaxis_title="", yaxis_title="收入")
        st.plotly_chart(fig, width="stretch")
    with col_b:
        biz = filtered.groupby("business_type", as_index=False).agg(revenue=("revenue", "sum"))
        st.plotly_chart(px.pie(biz, names="business_type", values="revenue", hole=0.45, title="业务收入结构"), width="stretch")

with tabs[1]:
    monthly = filtered.groupby("month", as_index=False).agg(revenue=("revenue", "sum"))
    fig = px.line(monthly, x="month", y="revenue", markers=True, title="每月收入趋势")
    fig.update_layout(xaxis_title="", yaxis_title="收入", hovermode="x unified")
    st.plotly_chart(fig, width="stretch")

    col_a, col_b = st.columns([1, 1.4])
    with col_a:
        weekday = (
            filtered.groupby(["weekday", "weekday_no"], as_index=False)
            .agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"))
            .sort_values("weekday_no")
        )
        fig = px.bar(weekday, x="weekday", y="orders", color="revenue", text_auto=True, title="每周几最忙")
        fig.update_layout(xaxis_title="", yaxis_title="订单数")
        st.plotly_chart(fig, width="stretch")
    with col_b:
        if court_rows.empty:
            st.info("当前筛选范围没有可解析的场地时段，无法生成利用率热力图。")
        else:
            heat = court_rows.pivot_table(
                index="weekday",
                columns="hour_label",
                values="occupied_hours",
                aggfunc="sum",
                fill_value=0,
            ).reindex(WEEKDAY_ORDER)
            heat = heat.reindex(sorted(heat.columns), axis=1)
            fig = px.imshow(
                heat,
                aspect="auto",
                color_continuous_scale="YlGnBu",
                title="时间段利用率热力图（占用小时）",
                labels=dict(x="时间段", y="星期", color="占用小时"),
            )
            st.plotly_chart(fig, width="stretch")

with tabs[2]:
    if court_rows.empty:
        st.info("当前筛选范围没有可解析的场地数据。")
    else:
        court = (
            court_rows.groupby("court", as_index=False)
            .agg(revenue=("revenue", "sum"), occupied_hours=("occupied_hours", "sum"), orders=("order_id", "nunique"))
            .sort_values("revenue", ascending=False)
        )
        court["revenue_per_hour"] = court["revenue"] / court["occupied_hours"].replace(0, np.nan)
        low = court.sort_values(["occupied_hours", "revenue"]).head(1).iloc[0]
        c1, c2, c3 = st.columns(3)
        c1.metric("场地数", f"{court['court'].nunique():,}")
        c2.metric("利用率最低场地", str(low["court"]))
        c3.metric("最低场地占用", f"{low['occupied_hours']:.0f} 小时")

        col_a, col_b = st.columns(2)
        with col_a:
            fig = px.bar(court, x="court", y="revenue", text_auto=".2s", title="各场地收入排行")
            fig.update_layout(xaxis_title="", yaxis_title="收入")
            st.plotly_chart(fig, width="stretch")
        with col_b:
            by_usage = court.sort_values("occupied_hours", ascending=False)
            fig = px.bar(by_usage, x="court", y="occupied_hours", color="revenue_per_hour", text_auto=".2s", title="场地利用率分析")
            fig.update_layout(xaxis_title="", yaxis_title="占用小时")
            st.plotly_chart(fig, width="stretch")
        st.dataframe(court, width="stretch", hide_index=True)

with tabs[3]:
    channel = (
        filtered.groupby("channel", as_index=False)
        .agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"))
        .sort_values("revenue", ascending=False)
    )
    channel["avg_order"] = channel["revenue"] / channel["orders"].replace(0, np.nan)
    col_a, col_b = st.columns(2)
    with col_a:
        st.plotly_chart(px.pie(channel, names="channel", values="orders", hole=0.45, title="渠道订单占比"), width="stretch")
    with col_b:
        fig = px.bar(channel, x="channel", y="revenue", text_auto=".2s", title="各渠道收入贡献")
        fig.update_layout(xaxis_title="", yaxis_title="收入")
        st.plotly_chart(fig, width="stretch")
    st.dataframe(channel, width="stretch", hide_index=True)

with tabs[4]:
    member = (
        filtered.groupby("membership_type", as_index=False)
        .agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"))
        .sort_values("revenue", ascending=False)
    )
    member["avg_order"] = member["revenue"] / member["orders"].replace(0, np.nan)
    col_a, col_b = st.columns(2)
    with col_a:
        fig = px.bar(member, x="membership_type", y="revenue", color="membership_type", text_auto=".2s", title="会员 vs 散客收入对比")
        fig.update_layout(xaxis_title="", yaxis_title="收入", showlegend=False)
        st.plotly_chart(fig, width="stretch")
    with col_b:
        st.plotly_chart(px.pie(member, names="membership_type", values="revenue", hole=0.45, title="收入占比"), width="stretch")
    st.dataframe(member, width="stretch", hide_index=True)

with tabs[5]:
    st.subheader("经营分析AI结论")
    for line in build_ai_summary(filtered):
        st.write(f"- {line}")
    st.divider()
    st.caption("说明：这里的 AI 结论基于当前筛选范围的统计规则自动生成，不调用外部大模型，部署后可离线于 Streamlit Cloud 应用运行。")

with tabs[6]:
    st.subheader("字段识别结果")
    st.json({k: str(v) for k, v in detected_cols.items() if v is not None})
    st.subheader("解析后的明细数据")
    show_cols = [
        "date",
        "order_id",
        "business_type",
        "revenue",
        "court",
        "time_slot",
        "occupied_hours",
        "channel",
        "membership_type",
        "status",
        "item",
    ]
    st.dataframe(filtered[show_cols].sort_values("date", ascending=False), width="stretch", hide_index=True)
    st.download_button(
        "下载解析后的 CSV",
        data=filtered[show_cols].to_csv(index=False).encode("utf-8-sig"),
        file_name="badminton_dashboard_detail.csv",
        mime="text/csv",
    )
