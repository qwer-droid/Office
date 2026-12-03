from utils.logger import get_logger
from work1 import batch_rename, classify_files, clean_excel, generate_sales_report

logger = get_logger()

def main():
    logger.info("===== 办公自动化工具启动 =====")
    while True:
        print("""
===== 功能菜单 =====
1. 文件批量重命名
2. 文件自动分类
3. Excel 清洗去重
4. 生成销售统计报表
0. 退出程序
        """)
        choice = input("请输入功能序号：").strip()
        if choice == "0":
            logger.info("程序退出")
            break
        elif choice == "1":
            folder = input("输入文件夹路径：").strip()
            prefix = input("输入新文件名前缀：").strip()
            suffix = input("筛选后缀（直接回车不筛选）：").strip()
            sf = suffix if suffix else None
            batch_rename(folder, prefix, sf)
        elif choice == "2":
            folder = input("输入文件夹路径：").strip()
            classify_files(folder)
        elif choice == "3":
            in_path = input("输入原始Excel路径：").strip()
            clean_excel(in_path)
        elif choice == "4":
            in_path = input("输入销售数据Excel路径：").strip()
            generate_sales_report(in_path)
        else:
            print("输入无效，请重新选择")

if __name__ == "__main__":
    main()
