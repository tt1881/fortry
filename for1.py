import streamlit as st
import pandas as pd
import os
from datetime import datetime
import matplotlib.pyplot as plt
import numpy as np
from io import BytesIO, StringIO

# -------------------------- 全局配置 & 本地文件初始化 --------------------------
# 全局变量（存储内存数据）
df_raw = None  # 原始数据
df_cleaned = None  # 清洗后数据
current_user = "默认用户"  # 可扩展为登录系统，此处简化

# 本地文件路径（用于持久化：清洗日志、预算方案、查询模板）
DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "marketing_data")
os.makedirs(DATA_DIR, exist_ok=True)  # 确保目录存在

# 定义本地文件路径
CLEANING_LOG_PATH = os.path.join(DATA_DIR, "cleaning_log.csv")
BUDGET_SCHEMES_PATH = os.path.join(DATA_DIR, "budget_schemes.xlsx")
QUERY_TEMPLATES_PATH = os.path.join(DATA_DIR, "query_templates.csv")


# 初始化本地文件（若不存在则创建空文件+表头）
def init_local_files():
    # 1. 清洗日志文件
    if not os.path.exists(CLEANING_LOG_PATH):
        log_cols = ["activity", "activity_day", "original_data", "processed_data", "rule", "cleaning_time", "operator"]
        pd.DataFrame(columns=log_cols).to_csv(CLEANING_LOG_PATH, index=False, encoding="utf-8")

    # 2. 预算方案文件
    if not os.path.exists(BUDGET_SCHEMES_PATH):
        scheme_cols = ["scheme_name", "total_budget", "create_time", "creator", "params", "allocation_result",
                       "version"]
        with pd.ExcelWriter(BUDGET_SCHEMES_PATH, engine="openpyxl") as writer:
            pd.DataFrame(columns=scheme_cols).to_excel(writer, sheet_name="schemes", index=False)

    # 3. 查询模板文件
    if not os.path.exists(QUERY_TEMPLATES_PATH):
        template_cols = ["template_name", "filters", "create_time", "creator", "is_active"]
        pd.DataFrame(columns=template_cols).to_csv(QUERY_TEMPLATES_PATH, index=False, encoding="utf-8")


# 执行初始化
init_local_files()

# 配置中文字体
plt.rcParams['font.sans-serif'] = ['WenQuanYi Zen Hei', 'SimHei', 'Heiti TC']
plt.rcParams['axes.unicode_minus'] = False


# -------------------------- 工具函数（指标计算、数据导出） --------------------------
def calculate_marketing_metrics(df):
    """计算营销核心指标：ROI、CTR、CPC、CPA、CPM、CVR"""
    df_calc = df.copy()

    # 处理分母为0的情况（避免ZeroDivisionError）
    df_calc = df_calc.fillna(0)

    # 1. ROI（投资回报率）= 业绩 / 花费（花费≠0）
    df_calc['ROI'] = np.where(df_calc['花费'] != 0, df_calc['业绩'] / df_calc['花费'], 0)

    # 2. CTR（点击通过率）= 点击数 / 曝光数（曝光≠0）
    df_calc['CTR'] = np.where(df_calc['曝光'] != 0, df_calc['点击'] / df_calc['曝光'], 0)

    # 3. CPC（每次点击成本）= 花费 / 点击数（点击≠0）
    df_calc['CPC'] = np.where(df_calc['点击'] != 0, df_calc['花费'] / df_calc['点击'], 0)

    # 4. CPA（每次行动成本）= 花费 / 订单数（订单≠0）
    df_calc['CPA'] = np.where(df_calc['订单'] != 0, df_calc['花费'] / df_calc['订单'], 0)

    # 5. CPM（每千次展示成本）= (花费 / 曝光数) * 1000（曝光≠0）
    df_calc['CPM'] = np.where(df_calc['曝光'] != 0, (df_calc['花费'] / df_calc['曝光']) * 1000, 0)

    # 6. CVR（广告转化率）= 订单数 / 点击数（点击≠0）
    df_calc['CVR'] = np.where(df_calc['点击'] != 0, df_calc['订单'] / df_calc['点击'], 0)

    # 指标保留4位小数，提升可读性
    metric_cols = ['ROI', 'CTR', 'CPC', 'CPA', 'CPM', 'CVR']
    df_calc[metric_cols] = df_calc[metric_cols].round(4)

    return df_calc


def export_to_excel(df, sheet_name="数据", add_notes=True, notes=None):
    """导出DataFrame为Excel，支持添加备注信息"""
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        # 写入主数据
        df.to_excel(writer, sheet_name=sheet_name, index=False)

        # 若需添加备注
        if add_notes and notes:
            ws = writer.sheets[sheet_name]
            # 空行分隔
            ws.append([])
            # 写入备注
            for key, value in notes.items():
                ws.append([key, value])

    buffer.seek(0)
    return buffer


def read_local_excel(file_path, sheet_name="schemes"):
    """读取本地Excel文件，不存在则返回空DataFrame"""
    if os.path.exists(file_path):
        return pd.read_excel(file_path, sheet_name=sheet_name)
    return pd.DataFrame()


def append_to_local_csv(file_path, df_new):
    """追加数据到本地CSV文件（不覆盖原有数据）"""
    df_exist = pd.read_csv(file_path, encoding="utf-8")
    df_combined = pd.concat([df_exist, df_new], ignore_index=True)
    df_combined.to_csv(file_path, index=False, encoding="utf-8")


# -------------------------- 1. 数据采集与清洗功能 --------------------------
def data_collection_cleaning_tab():
    global df_raw, df_cleaned

    st.subheader("1.1 数据采集功能")
    # 1. 多格式文件上传（拖放+按钮，支持批量）
    st.write("支持 .xlsx/.xls/.csv 格式，可批量上传多个文件")
    uploaded_files = st.file_uploader(
        "上传数据文件",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        help="可拖放文件或点击选择，支持批量上传"
    )

    # 2. 智能格式校验 & 批量解析
    if uploaded_files:
        # 合并多文件数据
        all_dfs = []
        for file in uploaded_files:
            file_ext = os.path.splitext(file.name)[1].lower()
            file_name = file.name

            try:
                # 编码识别（仅CSV需要）
                if file_ext == '.csv':
                    try:
                        df_single = pd.read_csv(file, encoding='utf-8')
                    except UnicodeDecodeError:
                        df_single = pd.read_csv(file, encoding='gbk')
                        st.info(f"文件 {file_name} 采用 GBK 编码解析（解决中文乱码）")
                else:
                    df_single = pd.read_excel(file)

                # 标准字段映射（如“广告系列ID_h”→“广告系列ID”）
                field_mapping = {
                    "广告系列ID_h": "广告系列ID",
                    "广告组ID_h": "广告组ID",
                    "活动名称": "活动",  # 统一为用户要求的“活动”字段
                    "活动天数": "活动第几天"  # 统一为“活动第几天”
                }
                df_single = df_single.rename(columns=lambda x: field_mapping.get(x, x))

                # 记录文件名（用于后续分类）
                df_single['来源文件'] = file_name
                all_dfs.append(df_single)

            except Exception as e:
                st.error(f"处理文件 {file_name} 失败：{str(e)}")

        if all_dfs:
            df_raw = pd.concat(all_dfs, ignore_index=True)
            st.success(f"成功加载 {len(uploaded_files)} 个文件，共 {len(df_raw)} 条原始数据")

            # 展示原始数据预览
            st.subheader("原始数据预览")
            st.dataframe(df_raw.head(3), use_container_width=True)

            # 3. 字段完整性校验（必填字段：活动、花费、活动第几天）
            required_fields = ["活动", "花费", "活动第几天"]
            missing_fields = [f for f in required_fields if f not in df_raw.columns]

            if missing_fields:
                st.error(f"❌ 缺失必填字段：{', '.join(missing_fields)}")
                st.warning(f"请补充【{', '.join(missing_fields)}】字段后重新上传")
                return
            else:
                st.success("✅ 所有必填字段校验通过")

                # 4. 计算营销指标 & 生成预处理报告
                df_with_metrics = calculate_marketing_metrics(df_raw)
                st.subheader("1.1.3 数据预处理报告")

                # 报告核心内容
                report_data = {
                    "统计项": [
                        "总解析数据条数",
                        "涉及活动数量",
                        "涉及文件数量",
                        "缺失值字段数",
                        "严重异常数据条数（预处理前）"
                    ],
                    "数值": [
                        len(df_with_metrics),
                        df_with_metrics["活动"].nunique(),
                        len(uploaded_files),
                        sum(df_with_metrics.isnull().sum() > 0),
                        len(df_with_metrics[(df_with_metrics['花费'] <= 0) | (df_with_metrics['业绩'] <= 0) | (
                                df_with_metrics['点击'] > df_with_metrics['曝光'])])
                    ]
                }
                report_df = pd.DataFrame(report_data)

                # 展示报告摘要
                st.dataframe(report_df, use_container_width=True)

                # 展示新增指标预览
                st.write("📊 新增营销指标预览（前5条）")
                metric_cols = ["活动", "活动第几天", "花费", "业绩", "点击", "曝光", "订单", "ROI", "CTR", "CPC", "CPA",
                               "CPM", "CVR"]
                st.dataframe(df_with_metrics[metric_cols].head(5), use_container_width=True)

                # 下载预处理报告
                report_buffer = export_to_excel(
                    df_with_metrics,
                    sheet_name="预处理后数据",
                    notes={
                        "数据来源": ", ".join([f.name for f in uploaded_files]),
                        "导出时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "操作人": current_user,
                        "报告说明": "包含原始数据及计算的ROI、CTR、CPC、CPA、CPM、CVR指标"
                    }
                )
                st.download_button(
                    "下载预处理报告（Excel）",
                    data=report_buffer,
                    file_name=f"数据预处理报告_{datetime.now().strftime('%Y%m%d%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

                # 进入数据清洗流程
                st.subheader("1.2 数据清洗功能")
                st.write("🔍 严重异常数据拦截（花费≤0、业绩≤0、点击数＞曝光数）")

                # 1.2.1 严重异常识别
                severe_abnormal_mask = (
                        (df_with_metrics['花费'] <= 0) |
                        (df_with_metrics['业绩'] <= 0) |
                        (df_with_metrics['点击'] > df_with_metrics['曝光'])
                )
                df_severe_abnormal = df_with_metrics[severe_abnormal_mask].copy()
                df_normal_candidate = df_with_metrics[~severe_abnormal_mask].copy()

                # 展示异常数据
                if len(df_severe_abnormal) > 0:
                    st.warning(f"发现 {len(df_severe_abnormal)} 条严重异常数据：")
                    # 异常原因标注
                    df_severe_abnormal['异常原因'] = np.where(
                        df_severe_abnormal['花费'] <= 0, "花费≤0",
                        np.where(df_severe_abnormal['业绩'] <= 0, "业绩≤0", "点击数＞曝光数")
                    )
                    st.dataframe(
                        df_severe_abnormal[["活动", "活动第几天", "花费", "业绩", "点击", "曝光", "异常原因"]],
                        use_container_width=True
                    )

                    # 异常处理选择
                    handle_mode = st.radio(
                        "请选择异常数据处理方式",
                        ["自动修正（花费/业绩≤0设为0，点击>曝光设为曝光）", "删除异常数据", "保留异常数据（不处理）"]
                    )

                    # 执行处理
                    if handle_mode == "自动修正（花费/业绩≤0设为0，点击>曝光设为曝光）":
                        df_cleaned = df_with_metrics.copy()
                        # 修正规则
                        df_cleaned.loc[df_cleaned['花费'] <= 0, '花费'] = 0
                        df_cleaned.loc[df_cleaned['业绩'] <= 0, '业绩'] = 0
                        df_cleaned.loc[df_cleaned['点击'] > df_cleaned['曝光'], '点击'] = df_cleaned['曝光']
                        st.success("✅ 异常数据已自动修正")

                    elif handle_mode == "删除异常数据":
                        df_cleaned = df_normal_candidate.copy()
                        st.success(f"✅ 已删除 {len(df_severe_abnormal)} 条异常数据，剩余 {len(df_cleaned)} 条有效数据")

                    else:
                        df_cleaned = df_with_metrics.copy()
                        st.info("✅ 已保留异常数据，未进行处理")
                else:
                    st.success("✅ 未发现严重异常数据")
                    df_cleaned = df_with_metrics.copy()

                # 1.2.2 清洗过程追溯（日志记录+本地文件保存）
                if df_cleaned is not None:
                    operator = st.text_input("请输入操作人姓名", value=current_user)
                    if st.button("确认清洗并保存日志"):
                        cleaning_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                        # 1. 生成清洗日志数据
                        log_data = []
                        if len(df_severe_abnormal) > 0:
                            for _, row in df_severe_abnormal.iterrows():
                                activity = row['活动']
                                day = row['活动第几天']
                                # 原始数据摘要
                                original = f"活动={activity}, 天数={day}, 花费={row['花费']:.2f}, 业绩={row['业绩']:.2f}, 点击={row['点击']:.0f}, 曝光={row['曝光']:.0f}"
                                # 处理后数据摘要
                                processed = f"活动={activity}, 天数={day}, 花费={df_cleaned.loc[_, '花费']:.2f}, 业绩={df_cleaned.loc[_, '业绩']:.2f}, 点击={df_cleaned.loc[_, '点击']:.0f}, 曝光={df_cleaned.loc[_, '曝光']:.0f}"
                                # 处理规则
                                rule = "自动修正（花费/业绩≤0→0，点击>曝光→曝光）" if handle_mode.startswith(
                                    "自动") else "删除异常数据" if handle_mode.startswith("删除") else "保留异常数据"
                                log_data.append([activity, day, original, processed, rule, cleaning_time, operator])
                        else:
                            log_data.append(
                                ["全量数据", "所有天数", "无异常数据", "无处理", "无规则", cleaning_time, operator])

                        # 2. 追加日志到本地CSV
                        log_df = pd.DataFrame(
                            log_data,
                            columns=["activity", "activity_day", "original_data", "processed_data", "rule",
                                     "cleaning_time", "operator"]
                        )
                        append_to_local_csv(CLEANING_LOG_PATH, log_df)

                        st.success("✅ 清洗完成！清洗日志已保存至本地文件")

                        # 展示清洗日志查询
                        st.subheader("清洗日志查询")
                        with st.expander("查看清洗日志"):
                            # 读取本地日志文件
                            log_history = pd.read_csv(CLEANING_LOG_PATH, encoding="utf-8")
                            if len(log_history) == 0:
                                st.info("暂无清洗日志")
                                return

                            # 筛选条件
                            log_activity = st.selectbox("按活动筛选",
                                                        ["所有活动"] + log_history["activity"].unique().tolist())
                            log_date = st.date_input("按日期筛选", value=datetime.now())
                            log_date_str = log_date.strftime("%Y-%m-%d")

                            # 应用筛选
                            filtered_log = log_history[log_history["cleaning_time"].str.startswith(log_date_str)]
                            if log_activity != "所有活动":
                                filtered_log = filtered_log[filtered_log["activity"] == log_activity]

                            st.dataframe(filtered_log, use_container_width=True)


# -------------------------- 2. 预算分配与调整功能 --------------------------
def budget_allocation_adjustment_tab():
    global df_cleaned

    st.subheader("2.1 预算分配功能")
    # 1. 基础数据自动加载（近3个月数据，含所有指标）
    if df_cleaned is None:
        st.warning("请先在【数据采集与清洗】模块上传并清洗数据")
        return

    # 检查是否存在"活动第几天"列
    if "活动第几天" not in df_cleaned.columns:
        st.error("数据中缺少'活动第几天'列，无法进行预算分配")
        return

    # 模拟“近3个月”数据（按“活动第几天”筛选，用户可以选择任意天数范围）
    min_day = int(df_cleaned['活动第几天'].min())
    max_day = int(df_cleaned['活动第几天'].max())
    day_range = st.slider(
        "选择数据范围（活动第几天）",
        min_value=min_day,
        max_value=max_day,
        value=(min_day, min(min_day + 90, max_day))  # 默认近90天，但不超过最大天数
    )

    recent_data = df_cleaned[
        (df_cleaned['活动第几天'] >= day_range[0]) &
        (df_cleaned['活动第几天'] <= day_range[1])
        ].copy()

    if len(recent_data) == 0:
        st.warning("所选范围内无数据，将使用全部数据进行预算分配")
        recent_data = df_cleaned.copy()

    # 按“活动+渠道”聚合基础数据（若无渠道字段，仅按活动聚合）
    group_cols = ["活动"]
    if "渠道" in recent_data.columns:
        group_cols.append("渠道")

    # 聚合指标（求和或均值）
    agg_params = {
        "花费": "sum",
        "业绩": "sum",
        "点击": "sum",
        "曝光": "sum",
        "订单": "sum",
        "ROI": "mean",
        "CTR": "mean",
        "CPC": "mean",
        "CPA": "mean",
        "CPM": "mean",
        "CVR": "mean"
    }
    base_data = recent_data.groupby(group_cols, as_index=False).agg(agg_params).round(4)
    st.write(f"所选数据范围（活动第{day_range[0]}天至第{day_range[1]}天）基础数据（按活动/渠道聚合）")
    st.dataframe(base_data, use_container_width=True)

    # 2. 灵活参数配置
    st.subheader("参数配置")
    total_budget = st.number_input(
        "总预算（1000元 - 1000万元）",
        min_value=1000.0,
        max_value=10000000.0,
        value=100000.0,
        step=1000.0
    )

    # 上月预算模拟（可从历史方案读取，此处简化为总预算的90%）
    last_month_budget = total_budget * 0.9
    budget_change = ((total_budget - last_month_budget) / last_month_budget) * 100
    st.info(
        f"当前总预算较上月 {'增长' if budget_change > 0 else '下降'} {abs(budget_change):.2f}%（上月预算：{last_month_budget:.0f}元）")

    # 战略权重 & ROI阈值
    roi_threshold = st.number_input("ROI阈值（仅ROI≥此值的活动参与分配）", min_value=0.0, value=1.5, step=0.1)
    st.write("战略权重配置（默认1.0，新活动可提高权重）")
    strategies = {}
    for activity in base_data['活动'].unique():
        weight = st.number_input(f"活动【{activity}】的战略权重", min_value=0.1, value=1.0, step=0.1)
        strategies[activity] = weight

    # 3. 双驱动算法计算预算
    st.subheader("预算分配计算结果")
    # 步骤1：筛选符合ROI阈值的活动
    qualified_data = base_data[base_data['ROI'] >= roi_threshold].copy()
    if len(qualified_data) == 0:
        st.error(f"无活动满足ROI≥{roi_threshold}，请降低阈值")
        return

    # 步骤2：计算基础占比（活动总花费/所有活动总花费）
    total_cost_all = qualified_data['花费'].sum()
    qualified_data['基础占比'] = (qualified_data['花费'] / total_cost_all).round(4)

    # 步骤3：计算业绩权重（活动ROI/所有活动平均ROI）
    avg_roi = qualified_data['ROI'].mean()
    qualified_data['业绩权重'] = (qualified_data['ROI'] / avg_roi).round(4)

    # 步骤4：计算最终占比（基础占比×业绩权重×战略权重）
    qualified_data['战略权重'] = qualified_data['活动'].map(strategies)
    qualified_data['最终占比'] = (
            qualified_data['基础占比'] * qualified_data['业绩权重'] * qualified_data['战略权重']).round(4)

    # 步骤5：计算活动预算（总预算×最终占比）
    qualified_data['预算金额'] = (total_budget * qualified_data['最终占比']).round(2)

    # 4. 可视化结果预览
    # 表格展示（含所有指标）
    display_cols = group_cols + ["基础占比", "业绩权重", "战略权重", "最终占比", "预算金额", "ROI", "CTR", "CPC", "CPA",
                                 "CPM", "CVR"]
    budget_result = qualified_data[display_cols].copy()
    st.dataframe(budget_result, use_container_width=True)

    # 环形图展示预算占比
    st.write("各活动预算占比")
    plt.figure(figsize=(8, 6))
    # 若有渠道，按活动+渠道分组；否则仅按活动
    if "渠道" in budget_result.columns:
        budget_result['活动_渠道'] = budget_result['活动'] + "-" + budget_result['渠道']
        labels = budget_result['活动_渠道'].tolist()
    else:
        labels = budget_result['活动'].tolist()
    sizes = budget_result['预算金额'].tolist()

    plt.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90)
    plt.title(f"总预算 {total_budget:.0f} 元 - 各活动预算占比")
    st.pyplot(plt)

    # 排序与筛选
    sort_by = st.selectbox("按以下字段排序", ["预算金额（降序）", "ROI（降序）"])
    if sort_by == "预算金额（降序）":
        budget_result_sorted = budget_result.sort_values("预算金额", ascending=False)
    else:
        budget_result_sorted = budget_result.sort_values("ROI", ascending=False)
    st.dataframe(budget_result_sorted, use_container_width=True)

    # 5. 方案保存与记录（保存到本地Excel）
    st.subheader("保存预算方案")
    scheme_name = st.text_input("方案名称（如：2024年10月预算方案-渠道1）")
    creator = st.text_input("制定人", value=current_user)

    if st.button("保存方案"):
        if not scheme_name:
            st.error("请输入方案名称")
            return

        # 生成版本号（V1.0_制定人_日期）
        version = f"V1.0_{creator}_{datetime.now().strftime('%Y%m%d')}"
        # 参数配置字符串（便于后续读取）
        params = {
            "总预算": f"{total_budget:.2f}元",
            "ROI阈值": roi_threshold,
            "战略权重": strategies,
            "数据范围": f"活动第{day_range[0]}天至第{day_range[1]}天"
        }
        # 分配结果转为CSV字符串（便于存储）
        allocation_str = budget_result.to_csv(index=False, encoding="utf-8")

        # 读取现有方案，追加新方案
        schemes_exist = read_local_excel(BUDGET_SCHEMES_PATH)
        new_scheme = pd.DataFrame([{
            "scheme_name": scheme_name,
            "total_budget": total_budget,
            "create_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "creator": creator,
            "params": str(params),
            "allocation_result": allocation_str,
            "version": version
        }])
        schemes_combined = pd.concat([schemes_exist, new_scheme], ignore_index=True)

        # 写入本地Excel
        with pd.ExcelWriter(BUDGET_SCHEMES_PATH, engine="openpyxl", mode="w") as writer:
            schemes_combined.to_excel(writer, sheet_name="schemes", index=False)

        st.success(f"✅ 方案【{scheme_name}】已保存，版本：{version}")

    # 2.2 预算调整功能
    st.subheader("2.2 预算调整功能")
    # 1. 历史方案快速调取（从本地Excel读取）
    st.write("调取历史预算方案进行调整")
    schemes_exist = read_local_excel(BUDGET_SCHEMES_PATH)
    if len(schemes_exist) == 0:
        st.warning("暂无历史预算方案")
        return

    selected_scheme = st.selectbox("选择历史方案", schemes_exist['scheme_name'].tolist())
    # 加载选中方案详情
    scheme_detail = schemes_exist[schemes_exist['scheme_name'] == selected_scheme].iloc[0]

    # 解析分配结果（CSV字符串转DataFrame）
    allocation_df = pd.read_csv(StringIO(scheme_detail['allocation_result']))
    st.write(f"选中方案：{selected_scheme}（版本：{scheme_detail['version']}，制定人：{scheme_detail['creator']}）")
    st.dataframe(allocation_df, use_container_width=True)

    # 2. 多方式手动调整
    st.subheader("方案调整")
    adjustment_mode = st.radio("调整方式", ["单活动调整", "批量调整"])
    adjusted_df = allocation_df.copy()
    total_budget_original = scheme_detail['total_budget']

    if adjustment_mode == "单活动调整":
        # 选择活动（含渠道）
        target_col = "活动_渠道" if "活动_渠道" in adjusted_df.columns else "活动"
        target_activity = st.selectbox(f"选择调整的{target_col}", adjusted_df[target_col].tolist())
        mask = adjusted_df[target_col] == target_activity

        current_budget = adjusted_df[mask]['预算金额'].iloc[0]
        new_budget = st.number_input(
            f"调整【{target_activity}】的预算（当前：{current_budget:.2f}元）",
            min_value=1000.0,  # 最低阈值1000元
            max_value=total_budget_original * 0.8,  # 最多占总预算80%
            value=current_budget
        )

        # 联动调整其他活动预算
        if st.button("确认调整"):
            diff = new_budget - current_budget
            other_mask = ~mask
            other_count = other_mask.sum()

            if other_count == 0:
                st.error("仅一个活动，无法联动调整，请直接修改总预算")
                return

            # 其他活动平均承担差异
            adjusted_df.loc[mask, '预算金额'] = new_budget
            adjusted_df.loc[other_mask, '预算金额'] = adjusted_df.loc[other_mask, '预算金额'] - (diff / other_count)
            adjusted_df['预算金额'] = adjusted_df['预算金额'].round(2)
            st.success(f"✅ 已调整【{target_activity}】预算至 {new_budget:.2f} 元，其他活动预算已联动调整")

    elif adjustment_mode == "批量调整":
        batch_mode = st.selectbox("批量调整类型", ["所有活动统一比例调整", "按渠道调整（若有渠道）"])

        if batch_mode == "所有活动统一比例调整":
            percentage = st.number_input("调整比例（%，正数增加，负数减少）", min_value=-50.0, max_value=100.0, value=0.0)
            if st.button("确认批量调整"):
                adjusted_df['预算金额'] = adjusted_df['预算金额'] * (1 + percentage / 100)
                adjusted_df['预算金额'] = adjusted_df['预算金额'].round(2)
                st.success(f"✅ 所有活动预算已 {('增加' if percentage > 0 else '减少')} {abs(percentage):.1f}%")

        elif batch_mode == "按渠道调整（若有渠道）" and "渠道" in adjusted_df.columns:
            target_channel = st.selectbox("选择调整的渠道", adjusted_df['渠道'].unique())
            percentage = st.number_input(f"渠道【{target_channel}】调整比例（%）", min_value=-50.0, max_value=100.0,
                                         value=0.0)
            if st.button("确认渠道调整"):
                # 筛选渠道内活动
                channel_mask = adjusted_df['渠道'] == target_channel
                other_mask = ~channel_mask
                # 调整渠道内预算
                adjusted_df.loc[channel_mask, '预算金额'] = adjusted_df.loc[channel_mask, '预算金额'] * (
                        1 + percentage / 100)
                # 计算差异并联动调整其他渠道
                diff = adjusted_df.loc[channel_mask, '预算金额'].sum() - allocation_df.loc[
                    channel_mask, '预算金额'].sum()
                other_count = other_mask.sum()
                if other_count > 0:
                    adjusted_df.loc[other_mask, '预算金额'] = adjusted_df.loc[other_mask, '预算金额'] - (
                            diff / other_count)
                adjusted_df['预算金额'] = adjusted_df['预算金额'].round(2)
                st.success(
                    f"✅ 渠道【{target_channel}】预算已 {('增加' if percentage > 0 else '减少')} {abs(percentage):.1f}%，其他渠道已联动调整")

    # 3. 实时校验与预警
    st.subheader("调整校验")
    current_total = adjusted_df['预算金额'].sum()
    below_threshold = adjusted_df[adjusted_df['预算金额'] < 1000]

    if current_total > total_budget_original:
        st.error(
            f"❌ 当前总预算 {current_total:.2f} 元，超出原始总预算 {total_budget_original:.2f} 元（超支 {current_total - total_budget_original:.2f} 元）")
    elif current_total < total_budget_original * 0.5:
        st.warning(f"⚠️ 当前总预算 {current_total:.2f} 元，低于原始总预算的50%，请确认合理性")
    else:
        st.success(f"✅ 总预算校验通过：{current_total:.2f} 元（原始：{total_budget_original:.2f} 元）")

    if len(below_threshold) > 0:
        st.error(f"❌ 以下活动预算低于最低阈值（1000元）：")
        st.dataframe(below_threshold[[target_col, "预算金额"]], use_container_width=True)

    # 4. 版本管理与回滚（保存新版本到本地Excel）
    st.subheader("保存调整后方案")
    adjustor = st.text_input("调整人", value=current_user)
    if st.button("保存调整后方案"):
        # 生成新版本号（V1.1_调整人_日期）
        original_version = scheme_detail['version']
        version_num = original_version.split("_")[0].replace("V", "")
        new_version_num = f"V{float(version_num) + 0.1:.1f}"
        new_version = f"{new_version_num}_{adjustor}_{datetime.now().strftime('%Y%m%d')}"

        # 记录版本差异
        diff_note = f"调整前总预算：{total_budget_original:.2f} 元，调整后总预算：{current_total:.2f} 元"

        # 新方案数据
        new_scheme = pd.DataFrame([{
            "scheme_name": selected_scheme,  # 同原方案名，通过版本区分
            "total_budget": current_total,
            "create_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "creator": adjustor,
            "params": scheme_detail['params'] + f"（调整差异：{diff_note}）",
            "allocation_result": adjusted_df.to_csv(index=False, encoding="utf-8"),
            "version": new_version
        }])

        # 追加到现有方案
        schemes_combined = pd.concat([schemes_exist, new_scheme], ignore_index=True)
        with pd.ExcelWriter(BUDGET_SCHEMES_PATH, engine="openpyxl", mode="w") as writer:
            schemes_combined.to_excel(writer, sheet_name="schemes", index=False)

        # 展示版本历史
        st.success(f"✅ 调整后方案已保存，新版本：{new_version}")
        st.subheader("方案版本历史")
        version_history = schemes_combined[schemes_combined['scheme_name'] == selected_scheme][
            ["version", "creator", "create_time"]].sort_values("create_time", ascending=False)
        st.dataframe(version_history, use_container_width=True)

        # 回滚功能（选择版本回滚）
        if st.button("回滚到历史版本"):
            rollback_version = st.selectbox("选择回滚版本", version_history['version'].tolist())
            rollback_scheme = schemes_combined[(schemes_combined['scheme_name'] == selected_scheme) & (
                    schemes_combined['version'] == rollback_version)].iloc[0]
            rollback_allocation = pd.read_csv(StringIO(rollback_scheme['allocation_result']))
            st.write(f"已回滚到版本：{rollback_version}")
            st.dataframe(rollback_allocation, use_container_width=True)


# -------------------------- 3. 多维度数据查询功能 --------------------------
def multi_dimension_query_tab():
    global df_cleaned

    st.subheader("3. 多维度数据查询功能")
    if df_cleaned is None:
        st.warning("请先在【数据采集与清洗】模块上传并清洗数据")
        return

    # 检查是否存在"活动第几天"列
    if "活动第几天" not in df_cleaned.columns:
        st.error("数据中缺少'活动第几天'列，无法进行多维度查询")
        return

    # 3.1 层级化筛选配置
    st.subheader("3.1 层级化筛选")
    with st.container(border=True):
        # 一级筛选：活动、渠道
        st.write("**一级筛选：活动 + 渠道**")
        col1, col2 = st.columns(2)
        with col1:
            activities = st.multiselect("选择活动（可多选）", df_cleaned['活动'].unique(), default=[])
        with col2:
            channels = st.multiselect("选择渠道（可多选，无则不筛）",
                                      df_cleaned['渠道'].unique() if "渠道" in df_cleaned.columns else [], default=[])

        # 二级筛选：活动天数、广告系列ID
        st.write("**二级筛选：活动天数 + 广告系列ID**")
        col3, col4 = st.columns(2)
        with col3:
            min_day = int(df_cleaned['活动第几天'].min())
            max_day = int(df_cleaned['活动第几天'].max())
            # 修改为允许从任意天数开始选择
            day_range = st.slider(
                f"活动天数范围（{min_day}-{max_day}）",
                min_value=min_day,
                max_value=max_day,
                value=(min_day, max_day)  # 默认全范围
            )
        with col4:
            ad_series_id = st.text_input("广告系列ID（模糊查询，输入关键词）", value="")

        # 三级筛选：数据指标
        st.write("**三级筛选：数据指标**")
        all_cols = df_cleaned.columns.tolist()
        default_cols = ["活动", "活动第几天", "花费", "业绩", "点击", "曝光", "订单", "ROI"]
        selected_cols = st.multiselect("选择需展示的指标", all_cols, default=default_cols)

    # 3.2 高效查询响应（数据筛选+分页）
    st.subheader("3.2 查询结果")
    # 应用筛选条件
    filtered_df = df_cleaned.copy()

    # 一级筛选
    if activities:
        filtered_df = filtered_df[filtered_df['活动'].isin(activities)]
    if channels and "渠道" in filtered_df.columns:
        filtered_df = filtered_df[filtered_df['渠道'].isin(channels)]

    # 二级筛选
    filtered_df = filtered_df[(filtered_df['活动第几天'] >= day_range[0]) & (filtered_df['活动第几天'] <= day_range[1])]
    if ad_series_id and "广告系列ID" in filtered_df.columns:
        filtered_df = filtered_df[filtered_df['广告系列ID'].astype(str).str.contains(ad_series_id, na=False)]

    # 三级筛选（字段选择）
    if selected_cols:
        filtered_df = filtered_df[selected_cols]

    # 分页处理（>1000条自动分页）
    total_rows = len(filtered_df)
    st.write(f"查询结果共 {total_rows} 条数据")

    if total_rows == 0:
        st.info("暂无符合条件的数据")
        return

    # 分页逻辑
    page_size = 100
    total_pages = (total_rows + page_size - 1) // page_size
    page = st.number_input(f"分页（每页{page_size}条）", min_value=1, max_value=total_pages, value=1)
    start_idx = (page - 1) * page_size
    end_idx = min(start_idx + page_size, total_rows)
    display_df = filtered_df.iloc[start_idx:end_idx].copy()

    # 3.3 多样化结果展示（异常标注+排序）
    # 异常数据标注（橙色背景）
    def highlight_abnormal(value, col_name, exposure=None):
        """处理单个单元格的异常判断（只接收单个值）"""
        # 1. 处理空值（单个值判断）
        if pd.isna(value):  # 用pd.isna更稳妥，支持更多类型
            return 'background-color: #ffcc80'

        # 2. 仅对数值型数据判断异常
        if isinstance(value, (int, float)):
            # 花费≤0 异常
            if col_name == "花费" and value <= 0:
                return 'background-color: #ffcc80'
            # 业绩≤0 异常
            elif col_name == "业绩" and value <= 0:
                return 'background-color: #ffcc80'
            # 点击>曝光 异常（需曝光值存在）
            elif col_name == "点击" and exposure is not None and value > exposure:
                return 'background-color: #ffcc80'

        # 无异常
        return ''

    # 按行遍历每个元素，传递列名和曝光值
    def apply_row_style(row):
        return [
            highlight_abnormal(value, col, row.get('曝光', 0))
            for col, value in row.items()
        ]

    # 排序功能
    sort_col = st.selectbox("按字段排序", selected_cols)
    sort_order = st.radio("排序顺序", ["升序", "降序"], horizontal=True)
    display_df_sorted = display_df.sort_values(by=sort_col, ascending=(sort_order == "升序"))

    # 展示带异常标注的表格
    st.dataframe(
        display_df_sorted.style.apply(apply_row_style, axis=1),  # 必须是axis=1（按行）
        use_container_width=True
    )

    # 快速操作：导出+生成图表
    st.subheader("3.3 快速操作")
    col5, col6 = st.columns(2)

    # 一键导出Excel（含筛选条件备注）
    with col5:
        filter_note = f"活动：{activities if activities else '所有'}，渠道：{channels if channels else '所有'}，天数：{day_range[0]}-{day_range[1]}，广告系列ID：{ad_series_id if ad_series_id else '无'}"
        export_buffer = export_to_excel(
            filtered_df,
            sheet_name="查询结果",
            notes={
                "筛选条件": filter_note,
                "导出时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "操作人": current_user,
                "数据条数": total_rows
            }
        )
        st.download_button(
            "一键导出Excel",
            data=export_buffer,
            file_name=f"查询结果_{datetime.now().strftime('%Y%m%d%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    # 生成可视化图表（点击列标题生成趋势图）
    with col6:
        chart_col = st.selectbox("选择指标生成趋势图", selected_cols)
        if st.button("生成趋势图"):
            # 确保"活动第几天"列存在
            if "活动第几天" not in filtered_df.columns:
                # 如果不存在，从原始数据中添加该列
                if "活动第几天" in df_cleaned.columns:
                    # 创建一个临时DataFrame用于合并
                    temp_df = df_cleaned[["活动第几天"]].copy()
                    # 重置索引以确保正确合并
                    filtered_df = filtered_df.reset_index(drop=True)
                    temp_df = temp_df.iloc[filtered_df.index].reset_index(drop=True)
                    filtered_df = pd.concat([filtered_df, temp_df], axis=1)
                else:
                    st.error("数据中缺少'活动第几天'列，无法生成趋势图")
                    return

            plt.figure(figsize=(10, 4))
            # 按活动第几天分组展示趋势
            trend_df = filtered_df.groupby("活动第几天")[chart_col].sum()
            plt.plot(trend_df.index, trend_df.values, marker='o', linewidth=2)
            plt.xlabel("活动第几天")
            plt.ylabel(chart_col)
            plt.title(f"{chart_col} 趋势图（{day_range[0]}-{day_range[1]}天）")
            plt.grid(True, alpha=0.3)
            st.pyplot(plt)

    # 3.4 查询模板管理（保存/调用模板）
    st.subheader("3.4 查询模板管理")
    # 保存模板
    st.write("保存当前筛选条件为模板（最多保存10个）")
    template_name = st.text_input("模板名称（如：月度渠道1数据查询）")
    if st.button("保存模板"):
        if not template_name:
            st.error("请输入模板名称")
            return

        # 读取现有模板
        templates_exist = pd.read_csv(QUERY_TEMPLATES_PATH, encoding="utf-8")
        if len(templates_exist) >= 10:
            st.error("最多可保存10个模板，请删除旧模板后重试")
            return

        # 筛选条件字符串
        filters = {
            "activities": activities,
            "channels": channels,
            "day_range": day_range,
            "ad_series_id": ad_series_id,
            "selected_cols": selected_cols
        }

        # 新增模板
        new_template = pd.DataFrame([{
            "template_name": template_name,
            "filters": str(filters),
            "create_time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "creator": current_user,
            "is_active": 1
        }])
        templates_combined = pd.concat([templates_exist, new_template], ignore_index=True)
        templates_combined.to_csv(QUERY_TEMPLATES_PATH, index=False, encoding="utf-8")
        st.success(f"✅ 模板【{template_name}】已保存")

    # 调用模板
    st.write("调用已保存的查询模板")
    templates_exist = pd.read_csv(QUERY_TEMPLATES_PATH, encoding="utf-8")
    if len(templates_exist) == 0:
        st.info("暂无保存的查询模板")
        return

    selected_template = st.selectbox("选择查询模板", templates_exist['template_name'].tolist())
    if st.button("加载模板"):
        template_detail = templates_exist[templates_exist['template_name'] == selected_template].iloc[0]
        # 解析筛选条件
        filters = eval(template_detail['filters'])
        st.write(f"已加载模板【{selected_template}】，筛选条件：")
        st.write(f"- 活动：{filters['activities'] if filters['activities'] else '所有'}")
        st.write(f"- 渠道：{filters['channels'] if filters['channels'] else '所有'}")
        st.write(f"- 活动天数：{filters['day_range'][0]}-{filters['day_range'][1]}")
        st.write(f"- 广告系列ID：{filters['ad_series_id'] if filters['ad_series_id'] else '无'}")
        st.write(f"- 指标：{filters['selected_cols']}")

        # 自动应用筛选条件（刷新查询结果）
        st.success("模板筛选条件已应用，可查看下方更新后的查询结果")


# -------------------------- 4. 数据可视化功能 --------------------------
def data_visualization_tab():
    global df_cleaned

    st.subheader("4. 数据可视化功能")
    if df_cleaned is None:
        st.warning("请先在【数据采集与清洗】模块上传并清洗数据")
        return

    # 检查是否存在"活动第几天"列
    if "活动第几天" not in df_cleaned.columns:
        st.error("数据中缺少'活动第几天'列，无法进行数据可视化")
        return

    # 4.1 多类型图表支持
    st.subheader("4.1 选择图表类型")
    chart_type = st.selectbox("图表类型", ["折线图（趋势）", "环形图（占比）", "柱状图（对比）", "热力图（多维度）"])

    # 4.2 灵活图表配置
    st.subheader("4.2 图表配置")
    with st.container(border=True):
        # 时间范围（活动天数）- 修改为允许从任意天数开始选择
        min_day = int(df_cleaned['活动第几天'].min())
        max_day = int(df_cleaned['活动第几天'].max())
        time_range = st.slider(
            f"时间范围（活动第几天）",
            min_value=min_day,
            max_value=max_day,
            value=(min_day, max_day)  # 默认全范围
        )

        # 分组维度
        group_options = ["活动", "活动第几天"]
        if "渠道" in df_cleaned.columns:
            group_options.append("渠道")
        if "广告系列ID" in df_cleaned.columns:
            group_options.append("广告系列ID")
        group_dim = st.selectbox("分组维度", group_options)

        # 指标组合
        metric_options = ["花费", "业绩", "点击", "曝光", "订单", "ROI", "CTR", "CPC", "CPA", "CPM", "CVR"]
        available_metrics = [m for m in metric_options if m in df_cleaned.columns]
        metrics = st.multiselect("选择指标（折线图支持多指标双轴）", available_metrics, default=["花费", "业绩"])

    # 数据筛选（按时间范围）
    vis_df = df_cleaned[
        (df_cleaned['活动第几天'] >= time_range[0]) & (df_cleaned['活动第几天'] <= time_range[1])].copy()
    if len(vis_df) == 0:
        st.warning("所选时间范围内无数据")
        return

    # 生成图表
    plt.figure(figsize=(12, 6))
    chart_buffer = BytesIO()

    try:
        if chart_type == "折线图（趋势）":
            # 支持双指标双轴
            if len(metrics) == 2:
                fig, ax1 = plt.subplots(figsize=(12, 6))
                ax2 = ax1.twinx()

                # 指标1（左轴）
                data1 = vis_df.groupby(group_dim)[metrics[0]].sum()
                ax1.plot(data1.index, data1.values, color='#e74c3c', linewidth=2, marker='o', label=metrics[0])
                ax1.set_xlabel(group_dim, fontsize=12)
                ax1.set_ylabel(metrics[0], color='#e74c3c', fontsize=12)
                ax1.tick_params(axis='y', labelcolor='#e74c3c')

                # 指标2（右轴）
                data2 = vis_df.groupby(group_dim)[metrics[1]].sum()
                ax2.plot(data2.index, data2.values, color='#3498db', linewidth=2, marker='s', label=metrics[1])
                ax2.set_ylabel(metrics[1], color='#3498db', fontsize=12)
                ax2.tick_params(axis='y', labelcolor='#3498db')

                # 图例
                lines1, labels1 = ax1.get_legend_handles_labels()
                lines2, labels2 = ax2.get_legend_handles_labels()
                ax1.legend(lines1 + lines2, labels1 + labels2, loc='upper left', fontsize=10)

                plt.title(f"{metrics[0]} & {metrics[1]} 趋势图（按{group_dim}分组）", fontsize=14)
                fig.tight_layout()
                fig.savefig(chart_buffer, format='png', dpi=300, bbox_inches='tight')

            else:
                # 单指标折线图
                data = vis_df.groupby(group_dim)[metrics[0]].sum()
                plt.plot(data.index, data.values, color='#2ecc71', linewidth=2, marker='o')
                plt.xlabel(group_dim, fontsize=12)
                plt.ylabel(metrics[0], fontsize=12)
                plt.title(f"{metrics[0]} 趋势图（按{group_dim}分组）", fontsize=14)
                plt.grid(True, alpha=0.3)
                plt.tight_layout()
                plt.savefig(chart_buffer, format='png', dpi=300, bbox_inches='tight')

        elif chart_type == "环形图（占比）":
            # 单指标占比
            data = vis_df.groupby(group_dim)[metrics[0]].sum()
            # 过滤占比过小的分组（避免标签拥挤）
            data = data[data / data.sum() >= 0.01]  # 仅保留占比≥1%的分组

            # 环形图绘制
            wedges, texts, autotexts = plt.pie(
                data.values,
                labels=data.index,
                autopct='%1.1f%%',
                startangle=90,
                pctdistance=0.85,
                wedgeprops=dict(width=0.6, edgecolor='white')
            )
            # 中心空白圆
            centre_circle = plt.Circle((0, 0), 0.5, fc='white')
            fig = plt.gcf()
            fig.gca().add_artist(centre_circle)

            plt.title(f"{metrics[0]} 占比图（按{group_dim}分组）", fontsize=14)
            plt.tight_layout()
            plt.savefig(chart_buffer, format='png', dpi=300, bbox_inches='tight')

        elif chart_type == "柱状图（对比）":
            # 多指标对比（按分组维度）
            data = vis_df.groupby(group_dim)[metrics].sum()
            x = range(len(data.index))
            width = 0.8 / len(metrics)  # 柱子宽度

            # 多指标柱状图
            for i, metric in enumerate(metrics):
                plt.bar([pos + i * width for pos in x], data[metric], width=width, label=metric)

            plt.xlabel(group_dim, fontsize=12)
            plt.ylabel("数值", fontsize=12)
            plt.xticks([pos + width * (len(metrics) - 1) / 2 for pos in x], data.index, rotation=45)
            plt.legend(fontsize=10)
            plt.title(f"{', '.join(metrics)} 对比图（按{group_dim}分组）", fontsize=14)
            plt.tight_layout()
            plt.savefig(chart_buffer, format='png', dpi=300, bbox_inches='tight')

        elif chart_type == "热力图（多维度）":
            # 仅支持“活动×渠道×指标”热力图
            if "活动" in vis_df.columns and "渠道" in vis_df.columns:
                # 构建透视表
                pivot_data = vis_df.pivot_table(
                    index="活动",
                    columns="渠道",
                    values=metrics[0],
                    aggfunc="sum",
                    fill_value=0
                )

                # 热力图绘制
                im = plt.imshow(pivot_data.values, cmap='YlOrRd', aspect='auto')
                plt.colorbar(im, label=metrics[0])

                # 坐标轴标签
                plt.xticks(range(len(pivot_data.columns)), pivot_data.columns, rotation=45)
                plt.yticks(range(len(pivot_data.index)), pivot_data.index)

                # 数值标注（仅显示非零值）
                for i in range(len(pivot_data.index)):
                    for j in range(len(pivot_data.columns)):
                        val = pivot_data.iloc[i, j]
                        if val > 0:
                            plt.text(j, i, f"{val:.0f}", ha='center', va='center', fontsize=8, color='black')

                plt.xlabel("渠道", fontsize=12)
                plt.ylabel("活动", fontsize=12)
                plt.title(f"活动×渠道 {metrics[0]} 热力图", fontsize=14)
                plt.tight_layout()
                plt.savefig(chart_buffer, format='png', dpi=300, bbox_inches='tight')
            else:
                st.error("热力图需同时包含「活动」和「渠道」字段，请确保数据完整性")
                return

        # 展示图表
        chart_buffer.seek(0)
        st.image(chart_buffer, caption=f"{chart_type}（{time_range[0]}-{time_range[1]}天）", use_column_width=True)

        # 4.3 交互与异常标注
        st.subheader("4.3 图表交互与异常标注")
        # 异常数据识别（花费突增/ROI骤降）
        if chart_type == "折线图（趋势）" and group_dim == "活动第几天":
            st.write("异常数据标注（点击圆点查看详情）")
            # 计算异常阈值（±2倍标准差）
            metric = metrics[0]
            data_trend = vis_df.groupby("活动第几天")[metric].sum()
            mean_val = data_trend.mean()
            std_val = data_trend.std()
            upper_threshold = mean_val + 2 * std_val
            lower_threshold = mean_val - 2 * std_val

            # 识别异常点
            abnormal_points = data_trend[(data_trend > upper_threshold) | (data_trend < lower_threshold)]
            if len(abnormal_points) > 0:
                st.warning(f"发现 {len(abnormal_points)} 个异常点（{metric}超出±2倍标准差）：")
                for day, val in abnormal_points.items():
                    reason = f"{metric}突增（{val:.2f}）" if val > upper_threshold else f"{metric}骤降（{val:.2f}）"
                    st.write(f"- 活动第{day}天：{reason}（均值：{mean_val:.2f}，标准差：{std_val:.2f}）")

        # 4.4 图表导出（PNG/PDF）
        st.subheader("4.4 图表导出")
        export_format = st.selectbox("导出格式", ["PNG（300dpi高清）", "PDF"])
        chart_buffer.seek(0)

        if export_format == "PNG（300dpi高清）":
            st.download_button(
                "导出PNG",
                data=chart_buffer,
                file_name=f"{chart_type.replace('（', '-').replace('）', '')}_{metrics[0]}_{datetime.now().strftime('%Y%m%d%H%M')}.png",
                mime="image/png"
            )
        else:
            # PDF导出（含图表标题、数据来源）
            pdf_buffer = BytesIO()
            from matplotlib.backends.backend_pdf import PdfPages
            with PdfPages(pdf_buffer) as pdf:
                # 重新绘制图表到PDF
                if chart_type == "折线图（趋势）" and len(metrics) == 2:
                    pdf.savefig(fig)  # 复用之前的fig
                else:
                    # 单图表重新绘制
                    plt.figure(figsize=(12, 6))
                    if chart_type == "折线图（趋势）":
                        data = vis_df.groupby(group_dim)[metrics[0]].sum()
                        plt.plot(data.index, data.values, color='#2ecc71', linewidth=2, marker='o')
                        plt.xlabel(group_dim)
                        plt.ylabel(metrics[0])
                        plt.title(f"{metrics[0]} 趋势图")
                    elif chart_type == "环形图（占比）":
                        data = vis_df.groupby(group_dim)[metrics[0]].sum()
                        plt.pie(data.values, labels=data.index, autopct='%1.1f%%')
                        plt.title(f"{metrics[0]} 占比图")
                    elif chart_type == "柱状图（对比）":
                        data = vis_df.groupby(group_dim)[metrics].sum()
                        data.plot(kind='bar')
                        plt.title(f"{', '.join(metrics)} 对比图")
                    pdf.savefig()

                # 添加第二页：数据来源说明
                plt.figure(figsize=(12, 6))
                plt.axis('off')  # 隐藏坐标轴
                note_text = f"""
                图表标题：{chart_type} - {', '.join(metrics)}
                数据范围：活动第{time_range[0]}天至第{time_range[1]}天
                分组维度：{group_dim}
                数据来源：营销活动清洗后数据
                导出时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
                操作人：{current_user}
                """
                plt.text(0.1, 0.9, note_text, fontsize=12, verticalalignment='top', fontfamily='monospace')
                pdf.savefig()

            pdf_buffer.seek(0)
            st.download_button(
                "导出PDF（含数据说明）",
                data=pdf_buffer,
                file_name=f"{chart_type.replace('（', '-').replace('）', '')}_{metrics[0]}_{datetime.now().strftime('%Y%m%d%H%M')}.pdf",
                mime="application/pdf"
            )

    except Exception as e:
        st.error(f"图表生成失败：{str(e)}")


# -------------------------- 5. 数据导出与报表功能 --------------------------
def data_export_report_tab():
    global df_cleaned

    st.subheader("5. 数据导出与报表功能")
    if df_cleaned is None:
        st.warning("请先在【数据采集与清洗】模块上传并清洗数据")
        return

    # 检查是否存在"活动第几天"列
    if "活动第几天" not in df_cleaned.columns:
        st.error("数据中缺少'活动第几天'列，无法导出完整报表")
        return

    # 5.1 灵活导出配置
    st.subheader("5.1 数据导出配置")
    with st.container(border=True):
        # 格式选择
        export_format = st.selectbox("导出格式", ["Excel（表格数据）"])

        # 范围选择
        export_range = st.radio("导出范围", ["当前页数据（需先在【多维度查询】筛选）", "全部清洗后数据"], horizontal=True)

        # 字段选择
        all_fields = df_cleaned.columns.tolist()
        default_fields = ["活动", "活动第几天", "花费", "业绩", "点击", "曝光", "订单", "ROI", "CTR", "CPC", "CPA",
                          "CPM", "CVR"]
        export_fields = st.multiselect("选择导出字段", all_fields, default=default_fields)

    # 准备导出数据
    if export_range == "全部清洗后数据":
        export_df = df_cleaned[export_fields].copy()
    else:
        # 若选择“当前页数据”，需读取查询模块的筛选结果（此处简化为提示用户先查询）
        st.info("请先在【多维度数据查询】模块筛选数据，再返回此模块导出当前页数据")
        return

    if len(export_df) == 0:
        st.warning("无数据可导出")
        return

    # 执行导出
    if st.button("执行导出"):
        # 生成导出备注
        export_notes = {
            "数据类型": export_range,
            "导出字段数": len(export_fields),
            "数据条数": len(export_df),
            "导出时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "操作人": current_user,
            "数据来源": "营销活动清洗后数据"
        }

        # 导出Excel
        export_buffer = export_to_excel(export_df, sheet_name="导出数据", notes=export_notes)
        st.download_button(
            f"下载{export_format}文件",
            data=export_buffer,
            file_name=f"营销数据导出_{datetime.now().strftime('%Y%m%d%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.success(f"✅ 已准备 {len(export_df)} 条数据导出（字段：{', '.join(export_fields)}）")

    # 5.2 预设与自定义报表
    st.subheader("5.2 报表生成")
    report_type = st.selectbox("报表类型", ["预设模板报表", "自定义报表"])

    if report_type == "预设模板报表":
        # 预设模板选择
        template = st.selectbox("选择预设模板", ["月度预算执行报表", "渠道效果分析报表"])

        if template == "月度预算执行报表":
            # 读取预算方案数据
            budget_schemes = read_local_excel(BUDGET_SCHEMES_PATH)
            if len(budget_schemes) == 0:
                st.warning("暂无预算方案数据，无法生成月度预算执行报表")
                return

            # 选择预算方案
            selected_scheme = st.selectbox("选择预算方案", budget_schemes['scheme_name'].unique())
            scheme_data = budget_schemes[budget_schemes['scheme_name'] == selected_scheme].iloc[-1]  # 最新版本
            budget_allocation = pd.read_csv(StringIO(scheme_data['allocation_result']))

            # 计算实际执行数据（按活动聚合）
            actual_data = df_cleaned.groupby("活动").agg({
                "花费": "sum",
                "业绩": "sum",
                "ROI": "mean"
            }).round(2).reset_index()

            # 合并预算与实际数据
            report_df = pd.merge(
                budget_allocation[["活动", "预算金额"]].rename(columns={"预算金额": "预算分配金额"}),
                actual_data,
                on="活动",
                how="left"
            )
            # 计算预算剩余
            report_df["预算剩余"] = (report_df["预算分配金额"] - report_df["花费"]).round(2)
            # 补充缺失值
            report_df = report_df.fillna(0)

            st.write("月度预算执行报表（预览）")
            st.dataframe(report_df[["活动", "预算分配金额", "花费", "预算剩余", "业绩", "ROI"]],
                         use_container_width=True)

            # 导出报表
            report_buffer = export_to_excel(
                report_df,
                sheet_name="月度预算执行报表",
                notes={
                    "报表类型": "月度预算执行报表",
                    "预算方案": selected_scheme,
                    "报表周期": f"活动第{int(df_cleaned['活动第几天'].min())}-{int(df_cleaned['活动第几天'].max())}天",
                    "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "操作人": current_user
                }
            )
            st.download_button(
                "下载月度预算执行报表",
                data=report_buffer,
                file_name=f"月度预算执行报表_{selected_scheme}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        elif template == "渠道效果分析报表":
            if "渠道" not in df_cleaned.columns:
                st.warning("数据中无「渠道」字段，无法生成渠道效果分析报表")
                return

            # 按渠道聚合指标
            report_df = df_cleaned.groupby("渠道").agg({
                "花费": "sum",
                "业绩": "sum",
                "点击": "sum",
                "曝光": "sum",
                "订单": "sum",
                "ROI": "mean",
                "CTR": "mean",
                "CPC": "mean",
                "CPA": "mean",
                "CPM": "mean",
                "CVR": "mean"
            }).round(4).reset_index()

            st.write("渠道效果分析报表（预览）")
            st.dataframe(report_df, use_container_width=True)

            # 导出报表
            report_buffer = export_to_excel(
                report_df,
                sheet_name="渠道效果分析报表",
                notes={
                    "报表类型": "渠道效果分析报表",
                    "数据周期": f"活动第{int(df_cleaned['活动第几天'].min())}-{int(df_cleaned['活动第几天'].max())}天",
                    "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "操作人": current_user
                }
            )
            st.download_button(
                "下载渠道效果分析报表",
                data=report_buffer,
                file_name=f"渠道效果分析报表_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

    elif report_type == "自定义报表":
        try:  # 外层异常捕获，防止功能崩溃导致页面空白
            st.write("自定义报表配置")
            # 字段选择
            custom_fields = st.multiselect(
                "选择报表字段",
                df_cleaned.columns.tolist(),
                default=["活动", "活动第几天", "花费", "业绩", "ROI"]
            )

            # 排序配置（增加空值判断）
            if custom_fields:  # 确保有选择字段才进行后续操作
                sort_field = st.selectbox("选择排序字段", custom_fields)
                sort_order = st.radio("排序顺序", ["升序", "降序"], horizontal=True)
                # 表头备注
                header_note = st.text_input("表头备注（将显示在报表顶部）", value="营销活动自定义报表")

                # 生成自定义报表数据
                custom_df = df_cleaned[custom_fields].sort_values(
                    by=sort_field,
                    ascending=(sort_order == "升序")
                ).reset_index(drop=True)
                st.write("自定义报表（预览）")
                st.dataframe(custom_df, use_container_width=True)

                # 导出自定义报表
                if st.button("导出自定义报表"):
                    try:  # 导出过程异常捕获
                        report_buffer = BytesIO()
                        with pd.ExcelWriter(report_buffer, engine='openpyxl') as writer:
                            # 写入标题
                            note_df = pd.DataFrame([[header_note]])
                            note_df.to_excel(writer, sheet_name="自定义报表", index=False, header=False)

                            # 写入数据
                            custom_df.to_excel(writer, sheet_name="自定义报表", startrow=2, index=False)

                            # 添加备注
                            ws = writer.sheets["自定义报表"]
                            ws.append([])  # 空行分隔
                            notes = {
                                "报表标题": header_note,
                                "排序方式": f"{sort_field} {sort_order}",
                                "字段数量": len(custom_fields),
                                "数据条数": len(custom_df),
                                "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "操作人": current_user
                            }
                            for key, value in notes.items():
                                ws.append([key, value])

                        report_buffer.seek(0)
                        st.download_button(
                            "下载自定义报表",
                            data=report_buffer,
                            file_name=f"自定义报表_{datetime.now().strftime('%Y%m%d%H%M')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                        st.success(f"✅ 自定义报表已导出（含{len(custom_df)}条数据）")
                    except Exception as e:
                        st.error(f"导出失败：{str(e)}")  # 导出错误提示
            else:
                st.warning("请至少选择一个报表字段")  # 未选择字段时的提示
        except Exception as e:
            st.error(f"自定义报表功能出错：{str(e)}")  # 功能块错误提示


# -------------------------- 主程序入口 --------------------------
def main():
    # 页面配置
    st.set_page_config(
        page_title="营销数据分析工具",
        page_icon="📊",
        layout="wide"
    )

    # 页面标题
    st.title("📊 营销数据分析与预算管理系统")
    st.markdown("---")

    # 创建标签页
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "1. 数据采集与清洗",
        "2. 预算分配与调整",
        "3. 多维度数据查询",
        "4. 数据可视化",
        "5. 数据导出与报表"
    ])

    # 标签页内容
    with tab1:
        data_collection_cleaning_tab()
    with tab2:
        budget_allocation_adjustment_tab()
    with tab3:
        multi_dimension_query_tab()
    with tab4:
        data_visualization_tab()
    with tab5:
        data_export_report_tab()

    # 页脚信息
    st.markdown("---")
    st.caption(
        f"© {datetime.now().year} 营销数据分析系统 | 最后更新时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")


if __name__ == "__main__":
    main()
