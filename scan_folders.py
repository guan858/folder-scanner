#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
扫描指定根目录下的所有子文件夹，导出为 CSV 表格（按层级分列）。

用法:
    python scan_folders.py [根目录] [-o 输出CSV文件]

示例:
    python scan_folders.py
    python scan_folders.py "D:\\"
    python scan_folders.py "D:\\projects" -o "D:\\projects\\folders.csv"
    python scan_folders.py "/Users/xxx/Documents"
"""

import argparse
import csv
import os
import sys


def scan_all_dirs(root):
    """
    扫描 root 下所有子文件夹（root 自身不计入表中）。
    返回: list[(parts_tuple, full_path)]
        parts_tuple 是该目录相对 root 的路径分量，例如 ('foo', 'bar')
    """
    abs_root = os.path.abspath(root)
    sep = os.sep
    rows = []

    def walk(current):
        try:
            entries = os.listdir(current)
        except (PermissionError, OSError, FileNotFoundError) as e:
            print(f"[跳过] {current}: {e}", file=sys.stderr)
            return
        subdirs = []
        for name in entries:
            full = os.path.join(current, name)
            try:
                if os.path.isdir(full):
                    subdirs.append(name)
            except OSError:
                # symlink 循环等情况，安全跳过
                continue
        # 按名称排序（不区分大小写，跨平台稳定）
        subdirs.sort(key=lambda s: s.lower())
        for d in subdirs:
            p = os.path.join(current, d)
            rel = os.path.relpath(p, abs_root)
            parts = tuple(rel.split(sep))
            rows.append((parts, p))
            walk(p)

    walk(abs_root)
    return rows


def build_headers(max_depth):
    """根据最大深度自动生成表头。"""
    headers = []
    for i in range(1, max_depth + 1):
        cn = {1: "一级目录", 2: "二级目录", 3: "三级目录"}.get(i, f"{i}级目录")
        headers.append(cn)
    headers.append("完整路径")
    return headers


def parse_args():
    p = argparse.ArgumentParser(
        description="扫描目录结构并导出为 CSV（按层级分列）。"
    )
    p.add_argument(
        "root",
        nargs="?",
        help="要扫描的根目录（省略则交互输入）",
    )
    p.add_argument(
        "-o", "--output",
        help="输出 CSV 文件路径（默认输出到根目录同级: folder_list_<根目录名>.csv）",
    )
    return p.parse_args()


def main():
    args = parse_args()

    # 1. 获取根目录路径（命令行优先，其次交互输入）
    if args.root:
        root = args.root.strip().strip('"').strip("'")
    else:
        try:
            root = input("请输入要扫描的根目录路径: ").strip().strip('"').strip("'")
        except EOFError:
            print("错误: 未提供根目录路径", file=sys.stderr)
            sys.exit(1)

    if not root:
        print("错误: 路径不能为空", file=sys.stderr)
        sys.exit(1)

    if not os.path.isdir(root):
        print(f"错误: 路径不存在或不是目录: {root}", file=sys.stderr)
        sys.exit(1)

    abs_root = os.path.abspath(root)
    print(f"开始扫描: {abs_root}", file=sys.stderr)

    # 2. 扫描
    rows = scan_all_dirs(abs_root)
    if not rows:
        print("未发现任何子目录（root 自身不计入）。", file=sys.stderr)

    # 3. 计算最大层级，生成表头
    max_depth = max((len(r[0]) for r in rows), default=1)
    headers = build_headers(max_depth)

    # 4. 默认输出位置
    if args.output:
        output = args.output
    else:
        parent = os.path.dirname(abs_root) or "."
        base = os.path.basename(abs_root) or "root"
        # 处理 Windows 盘符根，如 D:\ -> base 为空
        drive, _ = os.path.splitdrive(abs_root)
        if drive and not base:
            base = drive.replace(":", "").strip() or "root"
        output = os.path.join(parent, f"folder_list_{base}.csv")

    # 5. 写入 CSV（utf-8-sig，Excel 直接打开不乱码）
    with open(output, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for parts, full in rows:
            # 不足最大深度的行用空字符串补齐
            padded = list(parts) + [""] * (max_depth - len(parts))
            writer.writerow(padded + [full])

    print(f"完成! 输出文件: {output}", file=sys.stderr)
    print(f"  共 {len(rows)} 个目录，最深 {max_depth} 层", file=sys.stderr)


if __name__ == "__main__":
    main()