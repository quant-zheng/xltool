#!/usr/bin/env python3
"""xltool —— 表格批量处理工具

支持：
  merge    合并多个 Excel/CSV，自动对齐列名
  dedupe   按指定列去重
  convert  Excel 与 CSV 互转（可批量）
  report   输出数据概览（行数、列、缺失值、重复行）

用法示例：
  python xltool.py merge -i 一月.csv 二月.csv 三月.csv -o 汇总.xlsx
  python xltool.py dedupe -i 汇总.xlsx -k 订单号 -o 去重后.xlsx
  python xltool.py convert -i 表格.xlsx -o 表格.csv
  python xltool.py report -i 汇总.xlsx
"""
import argparse
import os
import sys
import unicodedata

import pandas as pd


def disp_width(text):
    """按终端显示宽度计算长度：中日韩字符占 2 格。"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(text))


def pad(text, width):
    """按显示宽度右侧补空格。"""
    text = str(text)
    return text + " " * max(0, width - disp_width(text))


def lpad(text, width):
    """按显示宽度左侧补空格（数字右对齐）。"""
    text = str(text)
    return " " * max(0, width - disp_width(text)) + text


def read_any(path):
    """按扩展名读取 csv / xlsx / xls。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "gbk", "utf-8"):
            try:
                return pd.read_csv(path, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise SystemExit(f"无法识别编码：{path}")
    if ext in (".xlsx", ".xlsm"):
        return pd.read_excel(path, engine="openpyxl")
    if ext == ".xls":
        return pd.read_excel(path)
    raise SystemExit(f"不支持的格式：{ext}")


def write_any(df, path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        df.to_csv(path, index=False, encoding="utf-8-sig")
    elif ext in (".xlsx", ".xlsm"):
        df.to_excel(path, index=False, engine="openpyxl")
    else:
        raise SystemExit(f"不支持的输出格式：{ext}")
    return path


def cmd_merge(args):
    frames = []
    for p in args.input:
        df = read_any(p)
        df["__来源文件"] = os.path.basename(p)
        frames.append(df)
        print(f"  读取 {os.path.basename(p):<24} {len(df):>6} 行 × {len(df.columns) - 1} 列")
    merged = pd.concat(frames, ignore_index=True, sort=False)
    # 去掉完全重复的行
    before = len(merged)
    merged = merged.drop_duplicates()
    removed = before - len(merged)
    out = write_any(merged, args.output)
    print(f"\n  合并完成：{before} 行 → 去重后 {len(merged)} 行（移除 {removed} 行重复）")
    print(f"  输出：{out}")


def cmd_dedupe(args):
    df = read_any(args.input)
    before = len(df)
    keys = [k.strip() for k in args.keys.split(",")] if args.keys else None
    if keys:
        missing = [k for k in keys if k not in df.columns]
        if missing:
            raise SystemExit(f"列不存在：{', '.join(missing)}\n可用列：{', '.join(df.columns)}")
        df = df.drop_duplicates(subset=keys, keep=args.keep)
        how = f"按列 {', '.join(keys)}"
    else:
        df = df.drop_duplicates(keep=args.keep)
        how = "按整行"
    out = write_any(df, args.output)
    print(f"  {how}去重：{before} 行 → {len(df)} 行（移除 {before - len(df)} 行）")
    print(f"  输出：{out}")


def cmd_convert(args):
    df = read_any(args.input)
    out = write_any(df, args.output)
    print(f"  转换完成：{args.input} → {out}（{len(df)} 行 × {len(df.columns)} 列）")


def cmd_report(args):
    df = read_any(args.input)
    print(f"\n  文件：{os.path.basename(args.input)}")
    print(f"  规模：{len(df)} 行 × {len(df.columns)} 列")
    print(f"  完整重复行：{df.duplicated().sum()}")
    print("\n  列信息：")
    print(f"    {pad('列名', 22)}{lpad('非空', 8)}{lpad('缺失', 8)}{lpad('类型', 12)}")
    for col in df.columns:
        nulls = int(df[col].isna().sum())
        dtype = str(df[col].dtype)
        print(f"    {pad(str(col)[:20], 22)}{lpad(len(df) - nulls, 8)}"
              f"{lpad(nulls, 8)}{lpad(dtype, 12)}")


def build_parser():
    p = argparse.ArgumentParser(
        prog="xltool",
        description="表格批量处理工具：合并 / 去重 / 格式转换 / 数据概览",
    )
    sub = p.add_subparsers(dest="command", required=True)

    m = sub.add_parser("merge", help="合并多个表格，自动对齐列名")
    m.add_argument("-i", "--input", nargs="+", required=True, help="输入文件（可多个）")
    m.add_argument("-o", "--output", required=True, help="输出文件 .xlsx 或 .csv")
    m.set_defaults(func=cmd_merge)

    d = sub.add_parser("dedupe", help="按列去重")
    d.add_argument("-i", "--input", required=True, help="输入文件")
    d.add_argument("-k", "--keys", help="用于判断重复的列名，逗号分隔；不填则整行比较")
    d.add_argument("--keep", choices=["first", "last"], default="first", help="保留第一条还是最后一条")
    d.add_argument("-o", "--output", required=True, help="输出文件")
    d.set_defaults(func=cmd_dedupe)

    c = sub.add_parser("convert", help="Excel 与 CSV 互转")
    c.add_argument("-i", "--input", required=True)
    c.add_argument("-o", "--output", required=True)
    c.set_defaults(func=cmd_convert)

    r = sub.add_parser("report", help="输出数据概览")
    r.add_argument("-i", "--input", required=True)
    r.set_defaults(func=cmd_report)
    return p


def main():
    parser = build_parser()
    args = parser.parse_args()
    try:
        args.func(args)
    except FileNotFoundError as e:
        raise SystemExit(f"文件不存在：{e.filename}")
    except Exception as e:
        raise SystemExit(f"处理失败：{type(e).__name__}: {e}")


if __name__ == "__main__":
    main()
