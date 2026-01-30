# core_excel.py - 纯核心Excel数据处理模块（无任何GUI依赖，适配Streamlit）
import os
import warnings
import pandas as pd
from openpyxl import load_workbook
from datetime import datetime

# -------------------------- 基础配置（抑制无关警告） --------------------------
# 过滤openpyxl的格式警告（不影响功能，仅清理控制台）
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", category=DeprecationWarning, module="openpyxl")


# -------------------------- 通用日志输出（改造点1：替换Tkinter的log_message，支持回调） --------------------------
def general_log(message, log_callback=None):
    """
    通用日志输出函数（适配Streamlit）
    :param message: 日志内容
    :param log_callback: 日志回调函数（用于Streamlit网页实时输出）
    """
    timestamp = datetime.now().strftime("[%Y-%m-%d %H:%M:%S]")
    full_message = f"{timestamp} {message}"

    # 如果有回调函数（Streamlit传入），调用回调
    if log_callback is not None and callable(log_callback):
        log_callback(full_message)
    # 否则打印到控制台（本地测试用）
    else:
        print(full_message)


# -------------------------- 核心数据处理（改造点2：移除Tkinter的log_widget和messagebox，适配通用日志） --------------------------
def process_excel(template_path, data_path, save_path, log_callback=None):
    """
    核心逻辑：
    1. 提取数据文件B的舟山区数据（转换数值列类型，解决公式失效问题）
    2. 严格以模板A的格式为基准，仅填充数据（不改任何格式）
    3. 零外部依赖，仅用pandas+openpyxl
    4. 适配Streamlit：移除Tkinter弹窗，用返回值和日志反馈结果
    """
    try:
        # 1. 验证文件
        if not os.path.exists(template_path):
            raise FileNotFoundError(f"模板文件不存在：{template_path}")
        if not os.path.exists(data_path):
            raise FileNotFoundError(f"数据文件不存在：{data_path}")

        general_log("开始读取数据文件B（提取数据并转换数值类型）...", log_callback)

        # 2. 读取数据文件B（模糊匹配发货/滞留表，不再强制全部为字符串）
        xl = pd.ExcelFile(data_path)
        ship_sheet_name = [name for name in xl.sheet_names if "发货" in name][0]
        delay_sheet_name = [name for name in xl.sheet_names if "滞留" in name][0]

        general_log(f"识别到B表发货表：{ship_sheet_name}，滞留表：{delay_sheet_name}", log_callback)

        # 3. 处理发货表数据（关键：转换数值列类型）
        general_log("提取B表发货表舟山区数据并转换数值类型...", log_callback)
        # 移除dtype=str，让pandas自动推断类型，再显式转换数值列
        df_ship = pd.read_excel(data_path, sheet_name=ship_sheet_name)
        # Excel列索引：D(3), H(7), P(15), V(21), Y(24), AA(26), AR(43)
        ship_cols = {
            '城市群': df_ship.iloc[:, 3],
            '客户名称': df_ship.iloc[:, 7],
            '物品说明': df_ship.iloc[:, 15],
            '发货数量': df_ship.iloc[:, 21],
            '净重(吨)': df_ship.iloc[:, 24],
            '价目表价格': df_ship.iloc[:, 26],
            '税率': df_ship.iloc[:, 43]
        }
        df_ship_processed = pd.DataFrame(ship_cols)

        # ========== 关键保留：转换数值型列为数字类型 ==========
        numeric_cols = ['发货数量', '净重(吨)', '价目表价格', '税率']
        for col in numeric_cols:
            # 转换为数值类型，无法转换的设为NaN（Excel中显示为空，不影响公式）
            df_ship_processed[col] = pd.to_numeric(df_ship_processed[col], errors='coerce')

        df_ship_zhoushan = df_ship_processed[df_ship_processed['城市群'] == '舟山区'].copy()
        general_log(f"B表发货表提取到舟山区数据 {len(df_ship_zhoushan)} 行", log_callback)

        # 4. 处理滞留表数据（关键：转换数值列类型）
        general_log("提取B表滞留表舟山区数据并转换数值类型...", log_callback)
        df_delay = pd.read_excel(data_path, sheet_name=delay_sheet_name)
        # Excel列索引：D(3), F(5), S(18), AB(27), AE(30), AH(33), BD(55), AA(26)
        delay_cols = {
            '城市群': df_delay.iloc[:, 3],
            '客户名称': df_delay.iloc[:, 5],
            '物品说明': df_delay.iloc[:, 18],
            '发货数量': df_delay.iloc[:, 27],  # 订货数量对应发货数量
            '净重(吨)': df_delay.iloc[:, 30],
            '价目表价格': df_delay.iloc[:, 33],
            '税率': df_delay.iloc[:, 55],
            '发运库存组织': df_delay.iloc[:, 26]  # 用于剔除空值
        }
        df_delay_processed = pd.DataFrame(delay_cols)

        # ========== 关键保留：转换滞留表数值列类型 ==========
        for col in numeric_cols:
            df_delay_processed[col] = pd.to_numeric(df_delay_processed[col], errors='coerce')

        # 筛选舟山区 + 剔除发运库存组织为空的行
        df_delay_zhoushan = df_delay_processed[
            (df_delay_processed['城市群'] == '舟山区') &
            (df_delay_processed['发运库存组织'].notna()) &
            (df_delay_processed['发运库存组织'] != '')
            ].copy()
        df_delay_zhoushan = df_delay_zhoushan.drop('发运库存组织', axis=1)
        general_log(f"B表滞留表提取到舟山区数据 {len(df_delay_zhoushan)} 行", log_callback)

        # 5. 合并数据（数值类型已转换）
        general_log("合并B表发货/滞留数据（数值类型已处理）...", log_callback)
        df_combined = pd.concat([df_ship_zhoushan, df_delay_zhoushan], ignore_index=True)
        df_combined = df_combined.dropna(how='all')
        general_log(f"B表合并后总数据 {len(df_combined)} 行", log_callback)

        if len(df_combined) == 0:
            general_log("警告：B表合并后无有效数据！", log_callback)
            return False

        # 6. 加载模板A（保留所有原始格式，不修改公式/样式）
        general_log("加载模板A（保留所有原始格式）...", log_callback)
        wb = load_workbook(template_path, data_only=False, keep_links=False)
        ws = wb["宁波发货"]  # 目标工作表（严格沿用A的格式）

        # 7. 填充数据（关键：设置单元格数字格式，增强兼容性）
        general_log("填充B表数据到模板A（数值类型+数字格式）...", log_callback)
        start_row = 2  # 从第2行开始（避开表头）
        for idx, row in df_combined.iterrows():
            current_row = start_row + idx
            # 对应模板A的列：D(4), H(8), O(15), U(21), X(24), Z(26), AQ(43)

            # 文本列：直接赋值
            ws.cell(row=current_row, column=4).value = row['城市群']  # D列 城市群
            ws.cell(row=current_row, column=8).value = row['客户名称']  # H列 客户名称
            ws.cell(row=current_row, column=15).value = row['物品说明']  # O列 物品说明

            # ========== 关键保留：数值列赋值+设置数字格式 ==========
            # U列 发货数量（设置为数字格式）
            ws.cell(row=current_row, column=21).value = row['发货数量']
            ws.cell(row=current_row, column=21).number_format = '0.00'  # 数字格式（保留2位小数）

            # X列 净重(吨)（设置为数字格式）
            ws.cell(row=current_row, column=24).value = row['净重(吨)']
            ws.cell(row=current_row, column=24).number_format = '0.000'  # 数字格式（保留3位小数）

            # Z列 价目表价格（设置为数字格式）
            ws.cell(row=current_row, column=26).value = row['价目表价格']
            ws.cell(row=current_row, column=26).number_format = '0.00'  # 数字格式（保留2位小数）

            # AQ列 税率（设置为数字格式）
            ws.cell(row=current_row, column=43).value = row['税率']
            ws.cell(row=current_row, column=43).number_format = '0.00%'  # 百分比格式（保留2位小数）

        # 8. 保存结果（严格保留A的所有格式+数值类型正确）
        wb.save(save_path)
        wb.close()

        general_log(f"处理完成！数值列已转换为数字类型，公式可正常计算，保存至：{save_path}", log_callback)
        # 改造点3：移除Tkinter的messagebox，改为返回True表示成功
        return True

    except Exception as e:
        error_msg = f"处理失败：{str(e)}"
        general_log(error_msg, log_callback)
        # 改造点3：移除Tkinter的messagebox，改为返回False表示失败
        return False