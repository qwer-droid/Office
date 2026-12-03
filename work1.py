import os
import shutil
import pandas as pd
from utils.logger import get_logger

logger = get_logger()


# 批量修改文件名
def batch_rename(folder_path, prefix, suffix_filter=None):
    if not os.path.isdir(folder_path):
        logger.error(f"文件夹不存在，请检查路径：{folder_path}")
        return

    all_items = os.listdir(folder_path)
    count = 0
    fail_count = 0

    for filename in all_items:
        old_path = os.path.join(folder_path, filename)
        if os.path.isfile(old_path):
            if suffix_filter is not None:
                if not filename.lower().endswith(suffix_filter.lower()):
                    continue

        root, file_ext = os.path.splitext(filename)
        new_name = f"{prefix}{count + 1:03d}{file_ext}"
        new_path = os.path.join(folder_path, new_name)

        try:
            os.rename(old_path, new_path)
            logger.info(f"成功修改 {filename} → {new_name}")
            count += 1
        except Exception as e:
            logger.error(f"失败：{filename}，原因：{str(e)}")
            fail_count += 1

    logger.info(f"批量重命名完成，成功：{count} 个，失败：{fail_count} 个")


# 文件按类型归类
def classify_files(folder_path, custom_rules=None):
    default_rules = {
        "图片": [".jpg", ".jpeg", ".png", ".gif", ".bmp"],
        "文档": [".txt", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".pdf"],
        "视频": [".mp4", ".avi", ".mov", ".mkv"],
        "压缩包": [".zip", ".rar", ".7z", ".tar", ".gz"],
        "程序": [".exe", ".py", ".js", ".html"]
    }
    rules = custom_rules if custom_rules else default_rules

    if not os.path.isdir(folder_path):
        logger.error(f"文件夹不存在，请检查路径：{folder_path}")
        return

    count = {key: 0 for key in rules}
    count["其他"] = 0
    fail_count = 0
    all_items = os.listdir(folder_path)

    for filename in all_items:
        file_path = os.path.join(folder_path, filename)
        if os.path.isdir(file_path):
            continue

        root, ext = os.path.splitext(filename)
        ext = ext.lower()
        target_type = "其他"
        for type_name, ext_list in rules.items():
            if ext in ext_list:
                target_type = type_name
                break

        target_folder = os.path.join(folder_path, target_type)
        os.makedirs(target_folder, exist_ok=True)
        target_path = os.path.join(target_folder, filename)

        if os.path.exists(target_path):
            name_only, file_ext = os.path.splitext(filename)
            counter = 1
            while True:
                new_name = f"{name_only}_{counter}{file_ext}"
                target_path = os.path.join(target_folder, new_name)
                if not os.path.exists(target_path):
                    break
                counter += 1

        try:
            shutil.move(file_path, target_path)
            logger.info(f"成功：{filename} → {target_type}")
            count[target_type] += 1
        except Exception as e:
            logger.error(f"{filename} 失败，原因为：{str(e)}")
            fail_count += 1

    for type_name, num in count.items():
        if num > 0:
            logger.info(f"{type_name}：{num} 个")
    if fail_count > 0:
        logger.warning(f"失败：{fail_count} 个")


# Excel 数据去重清洗
def clean_excel(
    input_path,
    output_path=None,
    drop_duplicates=True,
    duplicate_subset=None,
    drop_empty_rows=True,
    strip_space=True
):
    if not os.path.isfile(input_path):
        logger.error(f"文件不存在：{input_path}")
        return False

    if not output_path:
        file_dir = os.path.dirname(input_path)
        file_name = os.path.basename(input_path)
        name, ext = os.path.splitext(file_name)
        output_path = os.path.join(file_dir, f"{name}_清洗后{ext}")

    try:
        df = pd.read_excel(input_path)
    except Exception as e:
        logger.error(f"读取失败，文件可能损坏或格式不支持：{str(e)}")
        return False

    if df.empty:
        logger.info("提示：文件内没有数据")
        return True

    original_rows = len(df)
    result = {
        "原始行数": original_rows,
        "删除空行数": 0,
        "删除重复行数": 0,
        "最终行数": original_rows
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
        df = df.applymap(lambda x: x.strip() if isinstance(x, str) else x)

    result["最终行数"] = len(df)

    try:
        df.to_excel(output_path, index=False)
        logger.info("===== 清洗统计 =====")
        for k, v in result.items():
            logger.info(f"{k}：{v}")
        logger.info(f"结果文件：{output_path}")
        return True
    except Exception as e:
        logger.error(f"保存失败：{str(e)}")
        return False


# 生成报表
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment


def _add_style(ws):
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="4472C4")
    center_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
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
            if cell.row == max_row:
                cell.font = Font(bold=True)

    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except Exception:
                pass
        adjusted_width = max_length + 4
        ws.column_dimensions[column].width = adjusted_width


def generate_sales_report(input_path, output_path=None):
    if not os.path.isfile(input_path):
        logger.error(f"文件不存在：{input_path}")
        return False

    if not output_path:
        name, ext = os.path.splitext(input_path)
        output_path = f"{name}_统计报表{ext}"

    try:
        df = pd.read_excel(input_path)
    except Exception as e:
        logger.error(f"读取数据失败：{str(e)}")
        return False

    area_report = df.groupby("地区").agg(
        销售总额=("销售额", "sum"),
        总销量=("销量", "sum"),
        订单数=("订单号", "count")
    ).reset_index()
    area_total = pd.DataFrame({
        "地区": ["合计"],
        "销售总额": [area_report["销售总额"].sum()],
        "总销量": [area_report["总销量"].sum()],
        "订单数": [area_report["订单数"].sum()]
    })
    area_report = pd.concat([area_report, area_total], ignore_index=True)

    category_report = df.groupby("品类").agg(
        销售总额=("销售额", "sum"),
        总销量=("销量", "sum"),
        平均单价=("销售额", "mean")
    ).reset_index()
    category_total = pd.DataFrame({
        "品类": ["合计"],
        "销售总额": [category_report["销售总额"].sum()],
        "总销量": [category_report["总销量"].sum()],
        "平均单价": round(category_report["平均单价"].mean(), 2)
    })
    category_report = pd.concat([category_report, category_total], ignore_index=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        area_report.to_excel(writer, sheet_name="分地区统计", index=False)
        category_report.to_excel(writer, sheet_name="分品类统计", index=False)
        df.to_excel(writer, sheet_name="原始数据", index=False)

    wb = load_workbook(output_path)
    for sheet_name in wb.sheetnames:
        _add_style(wb[sheet_name])
    wb.save(output_path)

    logger.info(f"正式报表生成完成：{output_path}")
    return True
