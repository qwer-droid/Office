import logging
import os
import shutil
import sys
import tempfile

ROOT = r"D:\Python\pythonProject"
sys.path.insert(0, ROOT)
os.chdir(ROOT)
logging.disable(logging.CRITICAL)

from core.file_ops import batch_rename, classify_files
from core.excel_ops import clean_excel, generate_sales_report

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond), detail))
    print(("PASS" if cond else "FAIL") + " | " + name + (" | " + detail if detail else ""))


def sep(t):
    print("\n===== " + t + " =====")


# ---------- 1. batch_rename 重名保护 ----------
sep("1. batch_rename 重名不覆盖")
d = tempfile.mkdtemp()
with open(os.path.join(d, "photoA.jpg"), "w", encoding="utf-8") as f:
    f.write("CONTENT-A")
with open(os.path.join(d, "orig.jpg"), "w", encoding="utf-8") as f:
    f.write("CONTENT-B")
with open(os.path.join(d, "p001.jpg"), "w", encoding="utf-8") as f:
    f.write("EXISTING-P001")

ok, fail = batch_rename(d, "p", None)
files = sorted(os.listdir(d))
print("返回值:", ok, fail)
print("文件列表:", files)

contents = set()
for fn in files:
    with open(os.path.join(d, fn), encoding="utf-8") as f:
        contents.add(f.read())
print("内容集合:", contents)
check("3 份原始内容全部保留（无覆盖丢失）", contents == {"CONTENT-A", "CONTENT-B", "EXISTING-P001"})
check("撞名时自动避开为 p001_1.jpg", "p001_1.jpg" in files)
shutil.rmtree(d)

# ---------- 2. batch_rename 重复运行 ----------
sep("2. batch_rename 重复跑同前缀")
d = tempfile.mkdtemp()
for i in range(3):
    with open(os.path.join(d, "f%d.txt" % i), "w", encoding="utf-8") as f:
        f.write("v%d" % i)
batch_rename(d, "x", None)
first = sorted(os.listdir(d))
batch_rename(d, "x", None)
second = sorted(os.listdir(d))
print("第1次:", first)
print("第2次:", second)
check("同前缀重复运行结果不变（幂等）", first == second)
shutil.rmtree(d)

# ---------- 3. batch_rename 后缀筛选 ----------
sep("3. batch_rename 后缀筛选")
d = tempfile.mkdtemp()
for n in ("a.jpg", "b.txt", "c.jpg"):
    with open(os.path.join(d, n), "w", encoding="utf-8") as f:
        f.write(n)
batch_rename(d, "img", ".jpg")
after = sorted(os.listdir(d))
print("筛选 .jpg 后:", after)
check("只改 jpg，txt 保持原名", "b.txt" in after and any(x.startswith("img") for x in after))
shutil.rmtree(d)

# ---------- 4. classify_files 幂等 ----------
sep("4. classify_files 幂等 + 不搬目录")
d = tempfile.mkdtemp()
for n in ("a.jpg", "b.txt", "c.zip", "d.unknown"):
    with open(os.path.join(d, n), "w", encoding="utf-8") as f:
        f.write(n)
cnt = classify_files(d)
print("第1次统计:", cnt)
s1 = sorted(os.listdir(d))
classify_files(d)
s2 = sorted(os.listdir(d))
print("第1次目录:", s1)
print("第2次目录:", s2)
check("归类幂等（第二次结果不变）", s1 == s2)
check("未知后缀进了「其他」", "其他" in s1)
sub = sorted(os.listdir(os.path.join(d, "图片")))
check("jpg 进了「图片」目录", sub == ["a.jpg"], str(sub))
shutil.rmtree(d)

# ---------- 5. clean_excel 在 pandas 3.x ----------
sep("5. clean_excel (pandas %s)" % __import__("pandas").__version__)
d = tempfile.mkdtemp()
src = os.path.join(d, "raw.xlsx")
import pandas as pd

df = pd.DataFrame({
    "姓名": ["  张三 ", "李四", "李四", None],
    "部门": ["技术", "销售", "销售", None],
    "金额": [100, 200, 200, None],
})
df.to_excel(src, index=False)
ok = clean_excel(src)
print("返回值:", ok)
check("clean_excel 不再抛 applymap AttributeError", ok is True)
out = os.path.join(d, "raw_清洗后.xlsx")
check("输出文件已生成", os.path.exists(out), out)
if os.path.exists(out):
    cleaned = pd.read_excel(out)
    print("清洗后行数:", len(cleaned))
    print("姓名列:", list(cleaned["姓名"]))
    check("空行被删", len(cleaned) == 2)
    check("首尾空格被去掉", cleaned["姓名"].iloc[0] == "张三")

# 重复运行不覆盖
ok2 = clean_excel(src)
outs = [f for f in os.listdir(d) if "清洗后" in f]
print("二次运行后的输出文件:", sorted(outs))
check("二次运行不覆盖第一次结果", len(outs) == 2)
shutil.rmtree(d)

# ---------- 6. generate_sales_report ----------
sep("6. generate_sales_report")
d = tempfile.mkdtemp()
src = os.path.join(d, "sales.xlsx")
sales = pd.DataFrame({
    "地区": ["华东", "华东", "华南", "华南"],
    "品类": ["手机", "电脑", "手机", "电脑"],
    "销售额": [1000, 2000, 1500, 500],
    "销量": [2, 1, 3, 1],
    "订单号": ["A1", "A2", "A3", "A4"],
})
sales.to_excel(src, index=False)
ok = generate_sales_report(src)
check("报表生成成功", ok is True)
out = os.path.join(d, "sales_统计报表.xlsx")
check("报表文件存在", os.path.exists(out), out)
if os.path.exists(out):
    from openpyxl import load_workbook

    wb = load_workbook(out)
    print("sheet 列表:", wb.sheetnames)
    check("三个 sheet 都在", wb.sheetnames == ["分地区统计", "分品类统计", "原始数据"])
    ws = wb["分地区统计"]
    rows = list(ws.values)
    print("分地区统计内容:", rows)
    check("有合计行", rows[-1][0] == "合计")
    check("合计销售额 = 5000", rows[-1][1] == 5000)
    check("表头有样式填充", ws["A1"].fill.fgColor.rgb == "004472C4")

# 缺列场景
src2 = os.path.join(d, "bad.xlsx")
pd.DataFrame({"地区": ["x"], "销售额": [1]}).to_excel(src2, index=False)
check("缺列时返回 False 而不是崩溃", generate_sales_report(src2) is False)
shutil.rmtree(d)

# ---------- 汇总 ----------
print("\n" + "=" * 50)
passed = sum(1 for _, ok, _ in results if ok)
total = len(results)
print("总计: %d/%d 通过" % (passed, total))
if passed != total:
    print("失败项:")
    for n, ok, detail in results:
        if not ok:
            print("  -", n, detail)
sys.exit(0 if passed == total else 1)
