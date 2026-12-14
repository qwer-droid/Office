"""文件系统操作：批量重命名、按类型归类。

两个函数都只处理「单层目录」下的普通文件，不递归进入子目录。

安全约定:
    - 目标文件名已存在时不会覆盖，而是自动加 _1 / _2 后缀避开。
    - 归类时会跳过目标分类目录自身，可以重复运行而不打乱已有结构。
"""

import os
import shutil

from core.logger import get_logger

logger = get_logger()

# 文件归类默认规则：目录名 -> 扩展名列表（扩展名统一小写匹配）
DEFAULT_RULES = {
    "图片": [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".svg"],
    "文档": [".txt", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".pdf", ".md", ".csv"],
    "视频": [".mp4", ".avi", ".mov", ".mkv", ".flv", ".wmv"],
    "音频": [".mp3", ".wav", ".flac", ".aac", ".m4a"],
    "压缩包": [".zip", ".rar", ".7z", ".tar", ".gz", ".bz2"],
    "程序": [".exe", ".msi", ".py", ".js", ".html", ".bat", ".sh"],
}


def _unique_path(folder_path, filename, taken=None):
    """在 folder_path 下给 filename 找一个不冲突的完整路径。

    如果 filename 已被占用（磁盘上存在，或已在本轮计划改名列表里），
    会依次尝试 name_1.ext、name_2.ext……

    Args:
        folder_path: 目标目录
        filename:    期望的文件名（不含目录）
        taken:       本轮已被占用的文件名集合（小写），防止批内撞名

    Returns:
        一个可安全使用的完整路径。
    """
    taken = taken if taken is not None else set()
    target_path = os.path.join(folder_path, filename)

    if not os.path.exists(target_path) and filename.lower() not in taken:
        return target_path

    name_only, file_ext = os.path.splitext(filename)
    counter = 1
    while True:
        candidate_name = f"{name_only}_{counter}{file_ext}"
        candidate = os.path.join(folder_path, candidate_name)
        if not os.path.exists(candidate) and candidate_name.lower() not in taken:
            return candidate
        counter += 1


def batch_rename(folder_path, prefix, suffix_filter=None):
    """把文件夹里的文件批量重命名为「前缀 + 三位序号 + 原扩展名」。

    例：photo.jpg → img001.jpg、doc.txt → img002.txt

    Args:
        folder_path:   要处理的目录（不递归子目录）
        prefix:        新文件名前缀，例如 "img"
        suffix_filter: 只处理指定后缀，例如 ".jpg"；传 None 表示处理全部文件

    Returns:
        (成功数, 失败数) 元组。目录不存在时返回 (0, 0)。
    """
    if not os.path.isdir(folder_path):
        logger.error(f"文件夹不存在，请检查路径：{folder_path}")
        return 0, 0

    # 先只挑出要处理的文件，避免边遍历边改名造成的混乱
    candidates = []
    for filename in sorted(os.listdir(folder_path)):
        old_path = os.path.join(folder_path, filename)
        if not os.path.isfile(old_path):
            continue
        if suffix_filter and not filename.lower().endswith(suffix_filter.lower()):
            continue
        candidates.append((filename, old_path))

    if not candidates:
        logger.info(f"没有匹配的文件，目录：{folder_path}")
        return 0, 0

    count = 0
    fail_count = 0
    # 本轮已经计划占用的文件名（小写），避免批内两个文件抢同一个目标名
    planned = set()
    pending = []
    logger.info(f"开始重命名，共 {len(candidates)} 个文件，前缀：{prefix}")

    for index, (filename, old_path) in enumerate(candidates, start=1):
        _, file_ext = os.path.splitext(filename)
        new_name = f"{prefix}{index:03d}{file_ext}"

        # 关键保护 1：目标名已被别的文件占用时必须换名，
        # 否则 os.rename 会静默覆盖，文件内容永久丢失。
        # planned 里只记「其他文件占用的名字」，自身的名字不算冲突。
        # 关键保护 2：单遍内改名（A→B, B→C）会互相踩，所以下面分两阶段。
        self_name = filename.lower()
        new_path = _unique_path(folder_path, new_name, planned - {self_name})
        real_new_name = os.path.basename(new_path)

        # 原文件本身就叫这个名字（重复运行同一前缀），直接跳过。
        # 注意：这里必须拿 new_name 做比较，不能用 _unique_path 的返回值——
        # 目标名已被自己占用时 _unique_path 会返回 x001_1.txt，
        # 那并不是「已经改好了」的状态。
        if new_name.lower() == self_name:
            planned.add(self_name)
            logger.info(f"跳过（已是目标名）：{filename}")
            count += 1
            continue

        planned.add(real_new_name.lower())
        pending.append((filename, old_path, new_path, real_new_name, new_name))

    # 第二阶段：先把所有要改的文件改成独一无二的临时名，再改成最终名。
    # 这样无论如何都不会出现「A 改 B 时把还没处理的 B 覆盖掉」。
    staged = []
    for seq, (filename, old_path, new_path, real_new_name, new_name) in enumerate(pending, start=1):
        _, file_ext = os.path.splitext(filename)
        temp_path = _unique_path(folder_path, f".__renaming_{seq:04d}{file_ext}")
        try:
            os.rename(old_path, temp_path)
            staged.append((filename, temp_path, new_path, real_new_name, new_name))
        except Exception as exc:
            logger.error(f"失败：{filename}，原因：{exc}")
            fail_count += 1

    for filename, temp_path, new_path, real_new_name, new_name in staged:
        try:
            os.rename(temp_path, new_path)
            if real_new_name != new_name:
                logger.warning(f"目标已存在，改名避开：{filename} → {real_new_name}")
            else:
                logger.info(f"成功修改 {filename} → {real_new_name}")
            count += 1
        except Exception as exc:
            logger.error(f"失败：{filename}，原因：{exc}")
            # 改名失败就把临时名还原成能看懂的样子，不让用户看到 .__renaming_*
            try:
                os.rename(temp_path, os.path.join(folder_path, filename))
            except Exception:
                pass
            fail_count += 1

    logger.info(f"批量重命名完成，成功：{count} 个，失败：{fail_count} 个")
    return count, fail_count


def classify_files(folder_path, custom_rules=None):
    """按扩展名把文件移进对应的分类子目录。

    未命中任何规则的扩展名统一进「其他」。目标同名文件不会覆盖，
    会自动加 _1 / _2 后缀。

    Args:
        folder_path:  要整理的目录（不递归）
        custom_rules: 自定义规则 dict，形如 {"图片": [".jpg"], ...}；
                      传 None 使用模块级 DEFAULT_RULES

    Returns:
        分类统计 dict，形如 {"图片": 3, "文档": 1, "其他": 0}。
        目录不存在时返回空 dict。
    """
    rules = custom_rules or DEFAULT_RULES

    if not os.path.isdir(folder_path):
        logger.error(f"文件夹不存在，请检查路径：{folder_path}")
        return {}

    # 分类目录名集合，用于跳过自己生成的目录
    category_dirs = set(rules.keys()) | {"其他"}

    count = {key: 0 for key in rules}
    count["其他"] = 0
    fail_count = 0

    for filename in sorted(os.listdir(folder_path)):
        file_path = os.path.join(folder_path, filename)
        if os.path.isdir(file_path):
            continue
        # 跳过上一个版本留下的分类目录（防止把 图片/xxx.jpg 又搬一次）
        if filename in category_dirs:
            continue

        _, ext = os.path.splitext(filename)
        ext = ext.lower()

        target_type = "其他"
        for type_name, ext_list in rules.items():
            if ext in ext_list:
                target_type = type_name
                break

        target_folder = os.path.join(folder_path, target_type)
        os.makedirs(target_folder, exist_ok=True)
        target_path = _unique_path(target_folder, filename)

        try:
            shutil.move(file_path, target_path)
            logger.info(f"成功：{filename} → {target_type}/{os.path.basename(target_path)}")
            count[target_type] += 1
        except Exception as exc:
            logger.error(f"{filename} 失败，原因为：{exc}")
            fail_count += 1

    logger.info("===== 归类统计 =====")
    for type_name, num in count.items():
        if num > 0:
            logger.info(f"{type_name}：{num} 个")
    if fail_count > 0:
        logger.warning(f"失败：{fail_count} 个")

    return count
