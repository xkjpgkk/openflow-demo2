import sys
import pandas as pd
import numpy as np

"""
OpenFlow 通用 Demo（任意 CSV / Excel 自动体检 + 图表 + 文本解读）

✅ 本文件支持两种运行方式：

1）带界面版本（推荐）——需要安装 streamlit
    - 安装依赖：
        pip install streamlit pandas numpy openpyxl
    - 运行：
        streamlit run openflow_general_demo.py

2）命令行版本（无界面）——即使没有安装 streamlit 也能跑
    - 安装依赖：
        pip install pandas numpy openpyxl
    - 运行：
        python openflow_general_demo.py your_data.csv
        或
        python openflow_general_demo.py your_data.xlsx

   如果你忘记在命令行里加文件路径，现在不会再抛出 SystemExit 错误，
   而是自动使用内置示例数据跑一遍体检报告（同时相当于一个简单的自测用例）。

⚠️ 修复 & 增强内容：
   - 之前：只支持 CSV；未传参数时 cli_main() 会 sys.exit(1) → SystemExit: 1
   - 现在：
       * 新增 Excel（.xlsx/.xls）支持（命令行和界面版均可上传/读取）
       * 未提供文件路径时：打印用法说明 + 使用示例数据自动演示
       * 增加第二个自测用例，进一步校验日期列识别
       * 数值字段统计自动生成“业务化解读”（老板能看懂）
       * 新增「智能业务看板」：趋势 + Top 对比 + 增长/下降分析
"""

# 尝试导入 streamlit，如果没有安装则降级为命令行模式
try:
    import streamlit as st  # type: ignore
    STREAMLIT_AVAILABLE = True
except ModuleNotFoundError:
    st = None  # 占位，避免类型检查器报错
    STREAMLIT_AVAILABLE = False


# -------------------------
# 通用分析核心逻辑（界面版 & 命令行版共用）
# -------------------------

def analyze_dataframe(df: pd.DataFrame) -> dict:
    """对任意 DataFrame 做体检 + 类型识别 + 关键信息提取。"""
    result: dict = {}

    # 基础信息
    total_rows = len(df)
    total_cols = df.shape[1]

    info = pd.DataFrame({
        "列名": df.columns,
        "非空数量": df.notnull().sum().values,
        "缺失数量": df.isnull().sum().values,
        "缺失比例": (df.isnull().sum() / max(total_rows, 1)).round(3).values,
    })

    # 类型识别
    numeric_cols = list(df.select_dtypes(include=["int64", "float64"]).columns)
    object_cols = list(df.select_dtypes(include=["object"]).columns)

    date_cols = []
    for col in object_cols:
        try:
            parsed = pd.to_datetime(df[col], errors="coerce")
            valid_ratio = parsed.notnull().mean()
            if valid_ratio > 0.6:
                date_cols.append(col)
                df[col] = parsed
        except Exception:
            continue

    cat_cols = [c for c in object_cols if c not in date_cols]

    # 数值统计
    desc = None
    if numeric_cols:
        desc = df[numeric_cols].describe().T
        desc.rename(
            columns={
                "count": "非空数",
                "mean": "均值",
                "std": "标准差",
                "min": "最小值",
                "25%": "25分位",
                "50%": "中位数",
                "75%": "75分位",
                "max": "最大值",
            },
            inplace=True,
        )

    # 自动结论
    high_missing = info[info["缺失比例"] > 0.3]["列名"].tolist()
    key_points = []
    key_points.append(f"当前数据共 **{total_rows}** 行、**{total_cols}** 列。")

    if high_missing:
        key_points.append(
            "字段 **" + ", ".join(high_missing) + "** 缺失比例较高，后续在采集或分析时建议重点关注。"
        )

    if numeric_cols:
        key_points.append(
            f"检测到 **{len(numeric_cols)}** 个数值字段，可用于指标统计、模型训练或可视化分析。"
        )

    if date_cols:
        key_points.append(
            f"检测到 **{len(date_cols)}** 个日期相关字段，可按时间维度进行趋势分析。"
        )

    if cat_cols:
        key_points.append(
            f"检测到 **{len(cat_cols)}** 个文本/分类字段，可用于门店/地区/品类/客户等分组对比分析。"
        )

    result["total_rows"] = total_rows
    result["total_cols"] = total_cols
    result["info"] = info
    result["numeric_cols"] = numeric_cols
    result["date_cols"] = date_cols
    result["cat_cols"] = cat_cols
    result["desc"] = desc
    result["key_points"] = key_points

    return result


# -------------------------
# 简单自测用例（不依赖 streamlit）
# -------------------------

def _build_sample_dataframe() -> pd.DataFrame:
    """构造一份小型示例数据，用于命令行无参数时演示和自测。"""
    data = {
        "date": [
            "2025-11-01",
            "2025-11-01",
            "2025-11-02",
            "2025-11-02",
            "2025-11-03",
        ],
        "category": ["A店", "B店", "A店", "B店", "A店"],
        "value": [100, 150, 120, 180, 130],
    }
    return pd.DataFrame(data)


def _self_test_basic() -> None:
    """对 analyze_dataframe 做一个最基本的自测。"""
    df = _build_sample_dataframe()
    result = analyze_dataframe(df)

    assert result["total_rows"] == len(df), "total_rows 统计不正确"
    assert "value" in result["numeric_cols"], "未正确识别数值列 'value'"
    assert len(result["key_points"]) >= 1, "key_points 为空，预期至少有一条结论"


def _self_test_date_detection() -> None:
    """额外测试：日期列识别是否正常。"""
    df = _build_sample_dataframe()
    result = analyze_dataframe(df)
    assert "date" in result["date_cols"], "未正确识别日期列 'date'"


# -------------------------
# 数值字段统计 → 业务化解读（A）
# -------------------------

def business_insights_from_numeric(series: pd.Series, field_name: str):
    """将单个数值字段的统计指标，转换为企业能理解的业务语言列表。"""
    s = series.dropna()
    insights = []

    if s.empty:
        return insights

    mean = s.mean()
    median = s.median()
    std = s.std(ddof=1) if len(s) > 1 else 0.0
    p25 = s.quantile(0.25)
    p75 = s.quantile(0.75)
    min_v = s.min()
    max_v = s.max()

    # 1）典型水平（用中位数描述日常真实水平）
    insights.append(
        f"【典型水平】字段“{field_name}”的典型水平约为 {median:.2f}（中位数），代表日常多数情况下的真实表现。"
    )

    # 2）波动情况（用 标准差/均值 的比例判断）
    volatility = (std / mean) if mean not in (0, None) else 0.0
    if volatility < 0.2:
        insights.append("【波动性】该指标波动较小，业务表现相对稳定。")
    elif volatility < 0.5:
        insights.append("【波动性】该指标波动处于正常范围，存在一定起伏。")
    else:
        insights.append("【波动性】该指标波动较大，建议结合活动、节假日、库存等因素进一步排查原因。")

    # 3）主力区间（用 P25~P75 描述）
    insights.append(
        f"【正常区间】多数情况下，该指标落在 {p25:.2f} ~ {p75:.2f} 区间内，可视为业务的常规表现区间。"
    )

    # 4）高峰 / 低谷（极值）
    insights.append(
        f"【高峰】观测期内该指标的最高值为 {max_v:.2f}，建议结合具体日期/门店/品类分析高峰成因（如活动、节假日等）。"
    )
    insights.append(
        f"【低谷】观测期内该指标的最低值为 {min_v:.2f}，可能与淡季、缺货、门店休息或流量下降等因素有关。"
    )

    return insights


def build_all_numeric_insights(df: pd.DataFrame, result: dict) -> dict:
    """对所有数值字段生成业务化解读：{ 字段名: [解读1, 解读2, ...], ... }"""
    numeric_cols = result.get("numeric_cols", [])
    all_insights = {}

    for col in numeric_cols:
        if col not in df.columns:
            continue
        series = df[col]
        insights = business_insights_from_numeric(series, str(col))
        if insights:
            all_insights[str(col)] = insights

    return all_insights


# -------------------------
# 1）带界面的 Streamlit 版本（B）
# -------------------------

if STREAMLIT_AVAILABLE:
    st.set_page_config(page_title="OpenFlow 通用数据 Demo", layout="wide")
    st.title("OpenFlow 通用 Demo：随便一张表，自动体检 + 图表 + 结论")

    st.markdown(
        """
上传任意一张 CSV / Excel 表（业务明细、日志、订单、流水都可以），系统会自动完成：

1. 数据结构体检（行数、列数、缺失情况）
2. 自动识别数字列 / 文本列 / 日期列
3. 自动生成智能业务看板（趋势 + Top 对比 + 增长/下降分析）
4. 自动生成一段中文结论示例（含数值业务解读）
"""
    )

    uploaded_file = st.file_uploader("请上传 CSV 或 Excel 文件：", type=["csv", "xlsx", "xls"])

    if uploaded_file is not None:
        try:
            filename = uploaded_file.name.lower()
            if filename.endswith((".xlsx", ".xls")):
                df = pd.read_excel(uploaded_file)
            else:
                df = pd.read_csv(uploaded_file)
        except Exception as e:
            st.error(f"读取文件失败：{e}")
            st.stop()

        st.subheader("🔹 原始数据预览")
        st.dataframe(df.head(20))
        st.write(f"共有 **{len(df)}** 行，**{df.shape[1]}** 列。")

        # 调用通用分析逻辑
        result = analyze_dataframe(df)

        st.subheader("🩺 字段体检报告")
        st.dataframe(result["info"])

        st.subheader("🧬 自动识别字段类型")
        st.write(f"- 数值列：{result['numeric_cols'] if result['numeric_cols'] else '（无）'}")
        st.write(f"- 日期列：{result['date_cols'] if result['date_cols'] else '（无）'}")
        st.write(f"- 文本/分类列：{result['cat_cols'] if result['cat_cols'] else '（无）'}")

        # 数值统计 + 业务解读
        if result["numeric_cols"] and result["desc"] is not None:
            st.subheader("📊 数值字段统计（技术视角）")
            st.dataframe(result["desc"])

            numeric_insights = build_all_numeric_insights(df, result)
            if numeric_insights:
                st.subheader("📌 数值字段业务解读（非技术老板也能看懂）")
                for col, ins_list in numeric_insights.items():
                    st.markdown(f"**字段：{col}**")
                    st.markdown("\n".join([f"- {line}" for line in ins_list]))
            else:
                st.caption("暂未生成数值字段的业务解读。")

        # 自动图表（智能业务看板 Beta）
        st.subheader("📊 智能业务看板（自动版 Snowflake + Tableau）")

        date_cols = result["date_cols"]
        num_cols = result["numeric_cols"]
        cat_cols = result["cat_cols"]

        def _guess_col(candidates, keywords):
            """根据字段名中的关键词，自动猜测业务含义字段。"""
            for c in candidates:
                lc = str(c).lower()
                for kw in keywords:
                    if kw in lc:
                        return c
            return None

        date_col = date_cols[0] if date_cols else None
        # 业务数值字段猜测：销售额 / 订单数 / 来客数
        sales_col = _guess_col(num_cols, ["sales", "amount", "amt", "revenue", "income", "gmv", "成交", "销售", "收入"])
        orders_col = _guess_col(num_cols, ["order_count", "orders", "订单数", "单量"])
        visitors_col = _guess_col(num_cols, ["visitor", "visitors", "uv", "客流", "来客"])

        # 维度字段猜测：门店 / 产品 / 城市
        store_col = _guess_col(cat_cols, ["store", "shop", "门店", "店"])
        product_col = _guess_col(cat_cols, ["product", "sku", "item", "goods", "品类", "商品"])
        city_col = _guess_col(cat_cols, ["city", "城市", "区域", "地区"])

        # ① 核心趋势（折线图）
        st.markdown("### ① 核心趋势（折线图）")
        if date_col is not None:
            df_sorted = df.sort_values(date_col)

            # 销售趋势
            if sales_col is not None:
                st.markdown(f"**销售趋势：按 `{date_col}` 汇总 `{sales_col}`**")
                daily_sales = (
                    df_sorted.groupby(date_col, as_index=False)[sales_col]
                    .sum()
                    .sort_values(date_col)
                )
                st.line_chart(daily_sales.set_index(date_col)[sales_col])
            else:
                st.markdown("**销售趋势：未找到明显的销售金额字段（如 sales/amount/收入），此处暂不展示。**")

            # 订单趋势（按日期记录条数）
            st.markdown("**订单趋势：按日期统计订单/记录条数**")
            daily_orders = (
                df_sorted.groupby(date_col)
                .size()
                .reset_index(name="订单数")
                .sort_values(date_col)
            )
            st.line_chart(daily_orders.set_index(date_col)["订单数"])

            # 来客趋势（如果有）
            if visitors_col is not None:
                st.markdown(f"**来客趋势：按 `{date_col}` 汇总 `{visitors_col}`**")
                daily_visitors = (
                    df_sorted.groupby(date_col, as_index=False)[visitors_col]
                    .sum()
                    .sort_values(date_col)
                )
                st.line_chart(daily_visitors.set_index(date_col)[visitors_col])
        else:
            st.info("未检测到日期字段，无法绘制时间趋势。")

        # ② Top 对比（柱状图）
        st.markdown("### ② Top 对比（柱状图）")
        if sales_col is not None:
            def _top_bar(dim_col, title):
                if dim_col is None:
                    return
                top_n = (
                    df.groupby(dim_col, as_index=False)[sales_col]
                    .sum()
                    .sort_values(sales_col, ascending=False)
                    .head(10)
                )
                if top_n.empty:
                    return
                st.markdown(f"**{title}（按 `{sales_col}` 汇总，Top 10）**")
                st.bar_chart(top_n.set_index(dim_col)[sales_col])

            _top_bar(store_col, "门店 Top 10")
            _top_bar(product_col, "产品 Top 10")
            _top_bar(city_col, "城市 Top 10")
        else:
            st.info("未检测到明显的销售金额字段（如 sales/amount/收入），暂不展示 Top 对比。")

        # ③ 增长/下降分析
        st.markdown("### ③ 增长/下降分析（最近 7 天 / 最近 30 天）")
        if (date_col is not None) and (sales_col is not None):
            date_series = pd.to_datetime(df[date_col], errors="coerce")
            df_valid = df[date_series.notnull()].copy()
            if not df_valid.empty:
                df_valid[date_col] = pd.to_datetime(df_valid[date_col])
                max_date = df_valid[date_col].max().normalize()

                def _period_growth(df_in, days, label):
                    end = max_date
                    start = end - pd.Timedelta(days=days - 1)
                    prev_start = start - pd.Timedelta(days=days)
                    prev_end = start - pd.Timedelta(days=1)

                    cur = df_in[(df_in[date_col] >= start) & (df_in[date_col] <= end)][sales_col].sum()
                    prev = df_in[(df_in[date_col] >= prev_start) & (df_in[date_col] <= prev_end)][sales_col].sum()
                    if prev == 0 and cur == 0:
                        pct = 0.0
                    elif prev == 0:
                        pct = 1.0
                    else:
                        pct = (cur - prev) / prev
                    return label, cur, prev, pct

                rows = []
                for days, label in [
                    (7, "最近 7 天 vs 往前 7 天"),
                    (30, "最近 30 天 vs 往前 30 天"),
                ]:
                    try:
                        rows.append(_period_growth(df_valid, days, label))
                    except Exception:
                        continue

                if rows:
                    lines = []
                    for label, cur, prev, pct in rows:
                        direction = "📈 增长" if pct > 0 else ("📉 下降" if pct < 0 else "➡ 持平")
                        color = "red" if pct > 0 else ("green" if pct < 0 else "gray")
                        pct_text = f"{pct * 100:.1f}%"
                        line = (
                            f"<li>{label}：当前区间 {cur:.2f}，对比区间 {prev:.2f}，"
                            f"<span style='color:{color}'>{direction} {pct_text}</span></li>"
                        )
                        lines.append(line)
                    st.markdown("<ul>" + "".join(lines) + "</ul>", unsafe_allow_html=True)
                else:
                    st.info("数据量不足，无法计算增长/下降分析。")
            else:
                st.info("日期格式不规范，无法计算增长/下降分析。")
        else:
            st.info("缺少日期字段或销售字段，无法计算增长/下降分析。")

        # 一般性总结
        st.subheader("🧠 自动生成的中文解读示例")
        st.markdown("- " + "\n- ".join(result["key_points"]))
        st.caption("以上为 OpenFlow 通用 Demo 自动生成的示例解读文案，可根据不同行业定制更贴近业务的版本。")

    else:
        st.info("👆 请先上传一份 CSV 或 Excel 文件，即可查看通用 Demo 效果。")


# -------------------------
# 2）命令行版本（无 streamlit 时自动生效）（C）
# -------------------------

def _print_cli_report(df: pd.DataFrame, title: str = "") -> None:
    """在命令行中打印一份完整的体检报告。"""
    if title:
        print(f"\n===== {title} =====")

    result = analyze_dataframe(df)

    print("\n========== 字段体检报告 ==========")
    print(result["info"])

    print("\n========== 自动识别字段类型 ==========")
    print("数值列:", result["numeric_cols"])
    print("日期列:", result["date_cols"])
    print("文本/分类列:", result["cat_cols"])

    if result["desc"] is not None:
        print("\n========== 数值字段统计（技术视角） ==========")
        print(result["desc"])

        numeric_insights = build_all_numeric_insights(df, result)
        if numeric_insights:
            print("\n========== 数值字段业务解读 ==========")
            for col, ins_list in numeric_insights.items():
                print(f"字段：{col}")
                for line in ins_list:
                    print("- " + line)

    print("\n========== 自动结论（示例） ==========")
    for line in result["key_points"]:
        print("- " + line.replace("**", ""))


def cli_main() -> None:
    """命令行模式。"""
    if len(sys.argv) < 2:
        print(
            "用法: python openflow_general_demo.py your_data.csv 或 your_data.xlsx\n"
            "当前未检测到 streamlit，已自动进入命令行模式。\n"
            "未提供文件路径，将使用内置示例数据进行演示。\n"
        )

        df_sample = _build_sample_dataframe()
        print("使用内置示例数据运行体检报告……")
        _print_cli_report(df_sample, title="内置示例数据")

        try:
            _self_test_basic()
            _self_test_date_detection()
            print("\n[自测] analyze_dataframe 基本行为检查通过。")
        except AssertionError as e:
            print(f"\n[自测失败] {e}")
        return

    file_path = sys.argv[1]
    print(f"读取文件: {file_path}")

    try:
        lower = file_path.lower()
        if lower.endswith((".xlsx", ".xls")):
            df = pd.read_excel(file_path)
        else:
            df = pd.read_csv(file_path)
    except Exception as e:
        print(f"读取文件失败: {e}")
        return

    print("前 5 行数据预览：")
    print(df.head())

    _print_cli_report(df, title="用户提供的数据")


if __name__ == "__main__":
    """作为脚本或打包成 EXE 直接运行时，统一走命令行模式。"""
    cli_main()
