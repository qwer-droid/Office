"""办公自动化工具 —— 命令行入口。

运行方式::

    cd D:\\Python\\pythonProject
    python main.py

功能菜单:
    1. 文件批量重命名
    2. 文件自动分类
    3. Excel 清洗去重
    4. 生成销售统计报表
    0. 退出

所有操作都会写入 logs/YYYYMMDD.log；程序异常退出时会把完整堆栈
记进日志，方便事后追溯。
"""

from core.excel_ops import clean_excel, generate_sales_report
from core.file_ops import batch_rename, classify_files
from core.logger import get_logger

logger = get_logger()

MENU = """
===== 办公自动化工具 =====
1. 文件批量重命名
2. 文件自动分类
3. Excel 清洗去重
4. 生成销售统计报表
0. 退出程序
"""


def _ask(prompt):
    """读取用户输入并去掉首尾空白。

    Args:
        prompt: 提示语

    Returns:
        去掉首尾空白的字符串；用户直接回车时返回空串。
    """
    return input(prompt).strip()


def main():
    """主循环：打印菜单 → 读输入 → 分发到对应功能。"""
    logger.info("===== 办公自动化工具启动 =====")
    while True:
        print(MENU)
        choice = _ask("请输入功能序号：")

        if choice == "0":
            logger.info("程序退出")
            break

        if choice == "1":
            folder = _ask("输入文件夹路径：")
            prefix = _ask("输入新文件名前缀：")
            suffix = _ask("筛选后缀（直接回车不筛选）：")
            batch_rename(folder, prefix, suffix or None)

        elif choice == "2":
            folder = _ask("输入文件夹路径：")
            classify_files(folder)

        elif choice == "3":
            in_path = _ask("输入原始Excel路径：")
            clean_excel(in_path)

        elif choice == "4":
            in_path = _ask("输入销售数据Excel路径：")
            generate_sales_report(in_path)

        else:
            print("输入无效，请重新选择")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        # Ctrl+C 是正常的退出方式，不该打一屏堆栈吓人
        print("\n已取消")
        logger.info("用户手动中断（Ctrl+C）")
    except Exception:
        # 其他异常：完整堆栈进日志文件，控制台只给一句人话
        logger.exception("程序异常退出")
        print("程序发生错误，详情见 logs/ 目录下的日志文件")
