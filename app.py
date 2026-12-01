from io import BytesIO
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="运营月度销售额看板",
    page_icon="📊",
    layout="wide",
)

st.title("📊 运营维度月度销售额看板")
st.caption("上传订单导出表（CSV / XLSX），按「运营」与「月份」汇总销售额并导出报表。")

EXPECTED_COLUMNS = [
    "Line Status",
    "PO Number",
    "Order Date",
    "Merchant SKU",
    "Vendor SKU",
    "OMS ID",
    "产品名称",
    "品牌",
    "产品SKU",
    "产品属性",
    "运营",
    "Description",
    "Unit Cost",
    "Unit Cost Currency",
    "Quantity",
    "Total Cost",
    "ShipTo Name",
    "Customer Order Number",
    "ShipTo Address1",
    "ShipTo Address2",
    "ShipTo City",
    "ShipTo State",
    "ShipTo Country",
    "ShipTo Postal Code",
    "ShipTo Day Phone",
    "产品定位",
]


def to_number(series: pd.Series) -> pd.Series:
    cleaned = (
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("$", "", regex=False)
        .str.strip()
    )
    return pd.to_numeric(cleaned, errors="coerce")


@st.cache_data(show_spinner="正在解析订单数据...")
def load_and_clean_data(file_bytes: bytes, file_name: str, calc_mode: str) -> pd.DataFrame:
    lower_name = file_name.lower()
    if lower_name.endswith(".csv"):
        try:
            df = pd.read_csv(BytesIO(file_bytes), dtype=str)
        except UnicodeDecodeError:
            df = pd.read_csv(BytesIO(file_bytes), dtype=str, encoding="gbk")
    elif lower_name.endswith((".xlsx", ".xls")):
        df = pd.read_excel(BytesIO(file_bytes), dtype=str)
    else:
        raise ValueError("仅支持上传 .csv、.xlsx 或 .xls 文件")

    df.columns = [str(c).strip() for c in df.columns]

    required = ["Order Date", "运营", "Quantity", "Unit Cost", "Total Cost"]
    missing = [col for col in required if col not in df.columns]
    if missing:
        raise ValueError(f"缺少必要列：{', '.join(missing)}")

    df["Order Date_dt"] = pd.to_datetime(df["Order Date"], errors="coerce")
    df = df.dropna(subset=["Order Date_dt"]).copy()
    df["Order_Month"] = df["Order Date_dt"].dt.to_period("M").astype(str)

    df["运营"] = df["运营"].fillna("未分配").astype(str).str.strip()
    df.loc[df["运营"] == "", "运营"] = "未分配"

    if "Line Status" in df.columns:
        df["Line Status"] = df["Line Status"].fillna("未知").astype(str).str.strip()
    else:
        df["Line Status"] = "全部"

    qty = to_number(df["Quantity"]).fillna(0)
    unit_cost = to_number(df["Unit Cost"]).fillna(0)
    total_cost = to_number(df["Total Cost"])

    df["Quantity_num"] = qty
    df["Unit Cost_num"] = unit_cost

    if calc_mode == "优先使用 Total Cost（缺失时用 Unit Cost × Quantity）":
        df["Sales_Amount"] = total_cost.fillna(qty * unit_cost)
    else:
        df["Sales_Amount"] = qty * unit_cost

    if "Unit Cost Currency" in df.columns:
        currencies = (
            df["Unit Cost Currency"]
            .dropna()
            .astype(str)
            .str.strip()
        )
        currencies = currencies[currencies != ""]
        currency_label = currencies.mode().iloc[0] if not currencies.empty else ""
    else:
        currency_label = ""

    df["Currency_Label"] = currency_label
    return df


def build_excel_bytes(pivot_df: pd.DataFrame, detail_df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pivot_export = pivot_df.reset_index()
        pivot_export.to_excel(writer, sheet_name="运营月度销售额", index=False)

        keep_cols = [c for c in EXPECTED_COLUMNS if c in detail_df.columns] + [
            "Order_Month",
            "Sales_Amount",
        ]
        dedup_cols = list(dict.fromkeys(keep_cols))
        detail_df[dedup_cols].to_excel(writer, sheet_name="筛选明细", index=False)
    return output.getvalue()


uploaded_file = st.file_uploader(
    "上传订单文件（支持 TSV/CSV 导出的 .csv 或 .xlsx）",
    type=["csv", "xlsx", "xls"],
)

if uploaded_file is None:
    st.info("请先上传包含上述表头的订单文件。你也可以在左侧边栏调整金额计算口径。")
    with st.expander("查看期望表头字段（共 26 列）"):
        st.code("\t".join(EXPECTED_COLUMNS), language="text")
    st.stop()

with st.sidebar:
    st.header("筛选与计算设置")
    calc_mode = st.radio(
        "销售额计算口径",
        options=[
            "优先使用 Total Cost（缺失时用 Unit Cost × Quantity）",
            "按 Unit Cost × Quantity 重新计算",
        ],
        index=0,
    )

try:
    raw_df = load_and_clean_data(uploaded_file.getvalue(), uploaded_file.name, calc_mode)
except Exception as e:
    st.error(f"文件读取失败：{e}")
    st.stop()

if raw_df.empty:
    st.warning("文件中没有有效的 Order Date 日期记录，请检查数据。")
    st.stop()

with st.sidebar:
    all_months = sorted(raw_df["Order_Month"].unique().tolist())
    selected_months = st.multiselect(
        "选择月份（Order Date）",
        options=all_months,
        default=all_months,
    )

    all_statuses = sorted(raw_df["Line Status"].unique().tolist())
    selected_statuses = st.multiselect(
        "选择 Line Status",
        options=all_statuses,
        default=all_statuses,
    )

    all_ops = sorted(raw_df["运营"].unique().tolist())
    selected_ops = st.multiselect(
        "选择运营",
        options=all_ops,
        default=all_ops,
    )

filtered_df = raw_df[
    raw_df["Order_Month"].isin(selected_months)
    & raw_df["Line Status"].isin(selected_statuses)
    & raw_df["运营"].isin(selected_ops)
].copy()

if filtered_df.empty:
    st.warning("当前筛选条件下没有匹配的数据。")
    st.stop()

currency_prefix = f"{filtered_df['Currency_Label'].iloc[0]} " if filtered_df["Currency_Label"].iloc[0] else ""

# 构建透视表：行=运营，列=月份，值=销售额
pivot_df = pd.pivot_table(
    filtered_df,
    values="Sales_Amount",
    index="运营",
    columns="Order_Month",
    aggfunc="sum",
    fill_value=0.0,
)

# 按月份升序排列列
month_cols = sorted(pivot_df.columns.tolist())
pivot_df = pivot_df[month_cols]

# 增加合计与月均列
pivot_df["合计"] = pivot_df.sum(axis=1)
pivot_df["月均"] = pivot_df[month_cols].mean(axis=1)

# 按合计降序排列运营，并追加总计行
pivot_df = pivot_df.sort_values(by="合计", ascending=False)
total_row = pivot_df[month_cols + ["合计"]].sum(axis=0)
total_row["月均"] = total_row["合计"] / max(len(month_cols), 1)
pivot_df.loc["总计"] = total_row

# 顶部 KPI 卡片
total_sales = float(total_row["合计"])
total_qty = float(filtered_df["Quantity_num"].sum())
op_count = max(len(pivot_df) - 1, 0)
month_count = len(month_cols)

c1, c2, c3, c4 = st.columns(4)
c1.metric("筛选后总销售额", f"{currency_prefix}{total_sales:,.2f}")
c2.metric("涉及运营人数", f"{op_count}")
c3.metric("覆盖月份数", f"{month_count}")
c4.metric("筛选后总数量", f"{int(total_qty):,}" if total_qty.is_integer() else f"{total_qty:,.2f}")

st.divider()

tab1, tab2 = st.tabs(["📈 运营月度销售额透视表", "📄 筛选后订单明细"])

with tab1:
    st.subheader("各运营每月完成销售额")
    formatted_pivot = pivot_df.style.format(
        lambda x: f"{currency_prefix}{x:,.2f}" if isinstance(x, (int, float)) else x
    )
    st.dataframe(formatted_pivot, use_container_width=True)

    # 下载按钮区
    dl_col1, dl_col2 = st.columns(2)

    csv_data = pivot_df.reset_index().to_csv(index=False).encode("utf-8-sig")
    dl_col1.download_button(
        label="⬇️ 下载透视表 CSV",
        data=csv_data,
        file_name="运营月度销售额汇总.csv",
        mime="text/csv",
    )

    excel_data = build_excel_bytes(pivot_df, filtered_df)
    dl_col2.download_button(
        label="⬇️ 下载完整报表 Excel (.xlsx)",
        data=excel_data,
        file_name="运营月度销售额报表.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # 月度趋势图（按运营堆叠或分组展示，排除“总计”行）
    op_only_df = pivot_df.drop(index=["总计"], errors="ignore")[month_cols]
    if not op_only_df.empty and len(month_cols) > 0:
        st.subheader("各运营月度销售额对比")
        chart_df = op_only_df.T
        chart_df.index.name = "月份"
        st.bar_chart(chart_df, use_container_width=True)

with tab2:
    st.subheader(f"订单明细（共 {len(filtered_df):,} 行）")
    display_cols = [c for c in EXPECTED_COLUMNS if c in filtered_df.columns] + ["Order_Month", "Sales_Amount"]
    display_cols = list(dict.fromkeys(display_cols))
    st.dataframe(filtered_df[display_cols], use_container_width=True, height=450)
