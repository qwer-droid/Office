"""Excel 相关操作：数据清洗去重、销售统计报表生成。

依赖:
    pandas>=2.1.0（使用了 DataFrame.map，2.1 起才有；applymap 在 3.0 已移除）
    openpyxl>=3.1.0（写 xlsx 和设置单元格样式）

输出文件约定:
    不传 output_path 时，在源文件同目录生成 `<原名>_清洗后.xlsx` /
    `<原名>_统计报表.xlsx`；若目标已存在则自动加时间戳，不覆盖旧结果。
"""

import os
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from core.logger import get_logger

logger = get_logger()


def _make_output_path(input_path, suffix):
    """根据源文件路径生成输出路径，已存在则追加时间戳避免覆盖。

    Args:
        input_path: 源 Excel 路径
        suffix:     文件名后缀，如 "_清洗后"

    Returns:
        不冲突的输出路径。
    """
    folder = os.path.dirname(os.path.abspath(input_path))
    name, ext = os.path.splitext(os.path.basename(input_path))
    candidate = os.path.join(folder, f"{name}{suffix}{ext}")

    if not os.path.exists(candidate):
        return candidate

    # 已经跑过一次了，加时间戳，绝不覆盖上一次结果
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(folder, f"{name}{suffix}_{stamp}{ext}")


def clean_excel(
    input_path,
    output_path=None,
    drop_duplicates=True,
    duplicate_subset=None,
    drop_empty_rows=True,
    strip_space=True,
):
    """清洗 Excel 数据：删空行、去重、去掉文本首尾空格。

    Args:
        input_path:       源 Excel 路径
        output_path:      输出路径；None 则自动生成为 `<原名>_清洗后.xlsx`
        drop_duplicates:  是否删除重复行
        duplicate_subset: 按哪些列判重；None 表示整行完全一致才算重复
        drop_empty_rows:  是否删除整行为空的行
        strip_space:      是否去掉字符串单元格的首尾空格

    Returns:
        True 表示处理成功（含「文件里没数据」这种情况），False 表示失败。
    """
    if not os.path.isfile(input_path):
        logger.error(f"文件不存在：{input_path}")
        return False

    if not output_path:
        output_path = _make_output_path(input_path, "_清洗后")

    try:
        df = pd.read_excel(input_path)
    except Exception as exc:
        logger.error(f"读取失败，文件可能损坏或格式不支持：{exc}")
        return False

    if df.empty:
        logger.info("提示：文件内没有数据")
        return True

    result = {
        "原始行数": len(df),
        "删除空行数": 0,
        "删除重复行数": 0,
        "最终行数": 0,
    }

    if drop_empty_rows:
        before = len(df)
        df = df.dropna(how="all")
        result["删除空行数"] = before - len(df)

    if drop_duplicates:
        before = len(df)
        df = df.drop_duplicates(subset=duplicate_subset, keep="first")
        result["删除重复行数"] = before - len(df)

    if strip_space:
        # pandas 2.1 起 applymap 改名 map，3.0 已彻底移除 applymap
        df = df.map(lambda x: x.strip() if isinstance(x, str) else x)

    result["最终行数"] = len(df)

    try:
        df.to_excel(output_path, index=False)
    except Exception as exc:
        logger.error(f"保存失败：{exc}")
        return False

    logger.info("===== 清洗统计 =====")
    for key, value in result.items():
        logger.info(f"{key}：{value}")
    logger.info(f"结果文件：{output_path}")
    return True


def _style_sheet(ws):
    """给工作表套用报表样式：表头填充、全表边框、末行加粗、列宽自适应。

    Args:
        ws: openpyxl 的 Worksheet 对象（原地修改，无返回值）
    """
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="4472C4")
    center_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border

    max_row = ws.max_row
    for row in ws.iter_rows(min_row=2, max_row=max_row):
        for cell in row:
            cell.border = thin_border
            cell.alignment = center_align
            # 最后一行通常是「合计」，加粗突出
            if cell.row == max_row:
                cell.font = Font(bold=True)

    # 列宽自适应：取该列最长文本 + 4 个字符的余量
    for col in ws.columns:
        column_letter = col[0].column_letter
        max_length = 0
        for cell in col:
            if cell.value is not None:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column_letter].width = max_length + 4


def generate_sales_report(input_path, output_path=None,
                          region_col="地区", category_col="品类",
                          amount_col="销售额", qty_col="销量", order_col="订单号"):
    """生成销售统计报表：分地区汇总、分品类汇总、附原始数据三个 sheet。

    报表结构:
        分地区统计 —— 销售总额 / 总销量 / 订单数 + 合计行
        分品类统计 —— 销售总额 / 总销量 / 平均单价 + 合计行
        原始数据   —— 源表原样保留，方便核对

    Args:
        input_path:   源销售数据 Excel 路径
        output_path:  输出路径；None 则自动生成为 `<原名>_统计报表.xlsx`
        region_col:   地区列名
        category_col: 品类列名
        amount_col:   销售额列名
        qty_col:      销量列名
        order_col:    订单号列名

    Returns:
        True 表示成功，False 表示文件不存在 / 读取失败 / 缺列 / 保存失败。
    """
    if not os.path.isfile(input_path):
        logger.error(f"文件不存在：{input_path}")
        return False

    if not output_path:
        output_path = _make_output_path(input_path, "_统计报表")

    try:
        df = pd.read_excel(input_path)
    except Exception as exc:
        logger.error(f"读取数据失败：{exc}")
        return False

    # 缺列时给出明确提示，而不是抛一个 KeyError 让人猜
    required = [region_col, category_col, amount_col, qty_col, order_col]
    missing = [col for col in required if col not in df.columns]
    if missing:
        logger.error(f"缺少必需的列：{'、'.join(missing)}；当前列为：{'、'.join(map(str, df.columns))}")
        return False

    area_report = df.groupby(region_col).agg(
        销售总额=(amount_col, "sum"),
        总销量=(qty_col, "sum"),
        订单数=(order_col, "count"),
    ).reset_index()
    area_total = pd.DataFrame({
        region_col: ["合计"],
        "销售总额": [area_report["销售总额"].sum()],
        "总销量": [area_report["总销量"].sum()],
        "订单数": [area_report["订单数"].sum()],
    })
    area_report = pd.concat([area_report, area_total], ignore_index=True)

    category_report = df.groupby(category_col).agg(
        销售总额=(amount_col, "sum"),
        总销量=(qty_col, "sum"),
        平均单价=(amount_col, "mean"),
    ).reset_index()
    category_total = pd.DataFrame({
        category_col: ["合计"],
        "销售总额": [category_report["销售总额"].sum()],
        "总销量": [category_report["总销量"].sum()],
        "平均单价": [round(category_report["平均单价"].mean(), 2)],
    })
    category_report = pd.concat([category_report, category_total], ignore_index=True)

    try:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            area_report.to_excel(writer, sheet_name="分地区统计", index=False)
            category_report.to_excel(writer, sheet_name="分品类统计", index=False)
            df.to_excel(writer, sheet_name="原始数据", index=False)

        wb = load_workbook(output_path)
        for sheet_name in wb.sheetnames:
            _style_sheet(wb[sheet_name])
        wb.save(output_path)
    except Exception as exc:
        logger.error(f"报表生成失败：{exc}")
        return False

    logger.info(f"正式报表生成完成：{output_path}")
    return True
