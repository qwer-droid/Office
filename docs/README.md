# 办公自动化工具

基于 Python 的命令行小工具，解决日常办公里的四件重复劳动：

| 功能 | 说明 |
|---|---|
| 文件批量重命名 | 把一堆杂乱文件名统一成 `前缀001.jpg`，支持按后缀筛选，**撞名自动避开不会覆盖** |
| 文件自动分类 | 按扩展名把文件移进「图片 / 文档 / 视频 / 音频 / 压缩包 / 程序 / 其他」子目录，**可重复运行不打架** |
| Excel 清洗去重 | 删空行、删重复行、去掉文本首尾空格，输出 `<原名>_清洗后.xlsx` |
| 销售统计报表 | 生成「分地区汇总 + 分品类汇总 + 原始数据」三个 sheet 的带样式报表 |

---

## 技术栈

- **Python 3.12**
- **pandas >= 2.1.0** —— 数据处理（用到 `DataFrame.map`，2.1 起才有）
- **openpyxl >= 3.1.0** —— 读写 xlsx、设置单元格样式
- **标准库** `logging` / `os` / `shutil` —— 日志、文件操作

---

## 快速开始

### 1. 准备环境

```powershell
cd D:\Python\pythonProject

python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. 运行

```powershell
python main.py
```

出现菜单后输入序号即可：

```
===== 办公自动化工具 =====
1. 文件批量重命名
2. 文件自动分类
3. Excel 清洗去重
4. 生成销售统计报表
0. 退出程序
```

按 `Ctrl+C` 可随时退出，不会打出堆栈。

---

## 项目结构

```
pythonProject/
├── core/                    # 核心功能实现
│   ├── __init__.py
│   ├── logger.py            # 统一日志配置（控制台 + logs/YYYYMMDD.log）
│   ├── file_ops.py          # 批量重命名、按类型归类
│   └── excel_ops.py         # Excel 清洗、销售报表
├── tests/
│   └── test_regression.py   # 回归测试（19 项断言）
├── docs/                    # 说明文档
│   └── README.md            # 就是本文件
├── logs/                    # 运行时日志（git 忽略）
├── main.py                  # 命令行入口
├── requirements.txt         # 依赖清单
├── .gitignore
└── .venv/                   # 虚拟环境（git 忽略）
```

---

## 功能说明

### 1. 文件批量重命名

```python
from core.file_ops import batch_rename

batch_rename(folder_path, prefix, suffix_filter=None)
```

- `folder_path` 要处理的目录（**不递归子目录**）
- `prefix` 新文件名前缀，如 `"img"`
- `suffix_filter` 只处理指定后缀，如 `".jpg"`；`None` 表示处理全部

**行为**：按文件名排序，依次改成 `前缀001.ext`、`前缀002.ext`……

**安全性**：
- 目标名已存在时自动加 `_1`、`_2` 后缀避开，**绝不覆盖已有文件**
- 内部采用「先改临时名、再改最终名」两阶段，避免 `A→B` 又 `B→C` 的连环覆盖
- 同一前缀重复运行是幂等的（结果不变）

**返回**：`(成功数, 失败数)`

### 2. 文件自动分类

```python
from core.file_ops import classify_files

classify_files(folder_path, custom_rules=None)
```

默认规则（可用 `custom_rules` 覆盖，格式 `{"图片": [".jpg"], ...}`）：

| 目录 | 扩展名 |
|---|---|
| 图片 | .jpg .jpeg .png .gif .bmp .webp .svg |
| 文档 | .txt .doc .docx .xls .xlsx .ppt .pptx .pdf .md .csv |
| 视频 | .mp4 .avi .mov .mkv .flv .wmv |
| 音频 | .mp3 .wav .flac .aac .m4a |
| 压缩包 | .zip .rar .7z .tar .gz .bz2 |
| 程序 | .exe .msi .py .js .html .bat .sh |
| 其他 | 未命中以上任何规则的 |

**行为**：重名文件自动加 `_1`、`_2` 后缀；已存在的分类目录会被跳过，因此可重复运行。

**返回**：统计 dict，如 `{"图片": 3, "文档": 1, "其他": 0}`

### 3. Excel 清洗去重

```python
from core.excel_ops import clean_excel

clean_excel(
    input_path,
    output_path=None,
    drop_duplicates=True,
    duplicate_subset=None,
    drop_empty_rows=True,
    strip_space=True,
)
```

| 参数 | 说明 |
|---|---|
| `output_path` | 默认生成 `<原名>_清洗后.xlsx`；已存在则追加时间戳，不覆盖旧结果 |
| `drop_duplicates` | 是否删重复行 |
| `duplicate_subset` | 按哪些列判重，`None` 表示整行一致才算重复 |
| `drop_empty_rows` | 是否删整行为空的行 |
| `strip_space` | 是否去掉字符串首尾空格 |

**返回**：`True` 成功 / `False` 失败（文件不存在、读不了、存不了）。日志里会打印清洗前后的行数对比。

### 4. 销售统计报表

```python
from core.excel_ops import generate_sales_report

generate_sales_report(
    input_path,
    output_path=None,
    region_col="地区", category_col="品类",
    amount_col="销售额", qty_col="销量", order_col="订单号",
)
```

**源表要求的列**：地区、品类、销售额、销量、订单号（列名可通过参数改）。

**输出三个 sheet**：

| Sheet | 内容 |
|---|---|
| 分地区统计 | 销售总额 / 总销量 / 订单数 + 合计行 |
| 分品类统计 | 销售总额 / 总销量 / 平均单价 + 合计行 |
| 原始数据 | 源表原样保留，方便核对 |

**样式**：表头蓝底白字加粗、全表细边框、居中、末行（合计）加粗、列宽自适应。

**缺列时**返回 `False` 并在日志里明确提示缺哪几列，不会抛 `KeyError`。

---

## 日志

日志同时输出到控制台和文件：

```
logs/20261214.log     ← 按天分文件
```

- 编码 UTF-8，中文不乱码
- 单文件上限 5MB，超出后轮转为 `.1` / `.2` / `.3`
- 程序异常退出时完整堆栈会写进日志（`logger.exception`）
- `Ctrl+C` 属于正常退出，只记一行「用户手动中断」，不打堆栈

---

## 运行测试

```powershell
python tests/test_regression.py
```

覆盖 19 项断言：

- 重名不覆盖（3 份原始内容全部保留）
- 同前缀重复运行幂等
- 后缀筛选生效
- 归类幂等、未知后缀进「其他」
- `clean_excel` 在 pandas 3.x 下不崩、空行删除、空格去除、二次运行不覆盖
- 报表三 sheet 齐全、合计行正确、表头样式生效、缺列返回 False

全绿输出 `19/19 通过`，退出码 0。

---

## 已知限制

- **不递归**：只处理传入目录下的单层文件，子目录不进去。
- **单进程单线程**：十万级文件的重命名会有明显等待，目前够用。
- **报表列名硬编码默认为中文**，源表用英文列名需通过参数传入。
- **Excel 只读第一个 sheet**（`pandas.read_excel` 默认行为）。
