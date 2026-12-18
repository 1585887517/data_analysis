#!/usr/bin/env python3
"""遍历目录，自动解压压缩包（含 GBK 文件名），解压后删除原压缩包，最后只需报告是否还有未解压的文件存在。"""

import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent


def detect_project_root(script_dir: Path) -> Path:
    """向上查找含 pyproject.toml 的目录作为项目根目录。"""

    for candidate in [script_dir, *script_dir.parents]:
        if (candidate / "pyproject.toml").is_file():
            return candidate
    return script_dir.parent


PROJECT_ROOT = detect_project_root(SCRIPT_DIR)

# 统一配置模块：src/config/config.yaml（各脚本共用）
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import cfg  # noqa: E402

# 待解压目录（extract_archives.target；相对路径以项目根目录为基准，也可写绝对路径）
TARGET = str(PROJECT_ROOT / cfg("extract_archives", "target", "2026-11-23"))

# 支持解压的压缩包后缀（小写）
ARCHIVE_EXTS = {".zip", ".rar", ".7z", ".tar", ".gz", ".tgz", ".bz2", ".xz"}
# 解压时需要忽略的杂项（macOS 资源分叉）
SKIP_PREFIX = "__MACOSX/"


def fix_zip_name(name, flag_bits):
    """未设置 UTF-8 标志(0x800)的 zip 内文件名按 GBK 解码，否则原样返回。"""
    if flag_bits & 0x800:
        return name
    try:
        return name.encode("cp437").decode("gbk")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return name


def list_entries(path):
    """返回压缩包内的条目名列表（目录以 '/' 结尾）。"""
    if os.path.splitext(path)[1].lower() == ".zip":
        with zipfile.ZipFile(path) as zf:
            return [fix_zip_name(i.filename, i.flag_bits) for i in zf.infolist()]
    out = subprocess.run(["bsdtar", "-tf", path], capture_output=True, text=True)
    if out.returncode != 0:
        raise RuntimeError(out.stderr.strip())
    return [line for line in out.stdout.splitlines() if line.strip()]


def safe_join(dest, name):
    """把条目名拼到目标目录，防止路径穿越。"""
    target = os.path.normpath(os.path.join(dest, name))
    if target != dest and not target.startswith(dest + os.sep):
        raise ValueError("非法路径: %s" % name)
    return target


def extract_zip(path, dest):
    with zipfile.ZipFile(path) as zf:
        for info in zf.infolist():
            name = fix_zip_name(info.filename, info.flag_bits)
            if name.startswith(SKIP_PREFIX):
                continue
            out = safe_join(dest, name)
            if name.endswith("/"):
                os.makedirs(out, exist_ok=True)
                continue
            os.makedirs(os.path.dirname(out), exist_ok=True)
            with zf.open(info) as src, open(out, "wb") as dst:
                shutil.copyfileobj(src, dst)
            mode = info.external_attr >> 16
            # 只套用带可读位的权限，并保证属主可读写，避免解出只写文件
            if mode & 0o400:
                os.chmod(out, (mode & 0o777) | 0o600)


def extract_other(path, dest):
    """rar/7z/tar 等交给系统 bsdtar 处理。"""
    res = subprocess.run(["bsdtar", "-xf", path, "-C", dest],
                         capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(res.stderr.strip())


def plan_destination(path, entries):
    """包内只有一个顶层目录/文件时直接解到父目录，否则解到同名子目录。"""
    parent = os.path.dirname(path)
    stem = os.path.splitext(os.path.basename(path))[0]
    tops = {e.split("/", 1)[0] for e in entries if e}
    if len(tops) == 1:
        return parent, tops
    return os.path.join(parent, stem), tops


def already_extracted(dest, tops):
    """所有顶层条目都已存在于目标位置，则视为已解压过。"""
    return bool(tops) and all(os.path.exists(os.path.join(dest, t)) for t in tops)


def extract_archive(path):
    """解压单个压缩包，返回 'extracted' 或 'skipped'。"""
    entries = [e for e in list_entries(path) if not e.startswith(SKIP_PREFIX)]
    dest, tops = plan_destination(path, entries)
    if already_extracted(dest, tops):
        return "skipped"
    os.makedirs(dest, exist_ok=True)

    if os.path.splitext(path)[1].lower() == ".zip":
        extract_zip(path, dest)
    else:
        extract_other(path, dest)
    return "extracted"


def find_archives(root):
    found = []
    for cur, _dirs, files in os.walk(root):
        for f in files:
            if os.path.splitext(f)[1].lower() in ARCHIVE_EXTS:
                found.append(os.path.join(cur, f))
    return found


def main():
    if not os.path.isdir(TARGET):
        print("目录不存在: %s" % TARGET)
        return 1

    # 反复扫描：处理解压后新出现的嵌套压缩包，直到没有新的可解压文件为止
    while True:
        archives = find_archives(TARGET)
        if not archives:
            break
        progressed = False
        for path in archives:
            try:
                status = extract_archive(path)
                os.remove(path)  # 解压成功或确认已解压过，都删掉原包
                if status == "extracted":
                    progressed = True
            except Exception as exc:  # 解压失败则保留原包，继续处理其它
                print("解压失败: %s (%s)" % (path, exc))
        if not progressed:
            break

    remaining = find_archives(TARGET)
    if remaining:
        print("是否还有未解压的文件：是（%d 个）" % len(remaining))
        for p in remaining:
            print("  " + p)
    else:
        print("是否还有未解压的文件：否")
    return 0


if __name__ == "__main__":
    sys.exit(main())
