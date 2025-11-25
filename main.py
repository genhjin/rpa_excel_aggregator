#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
一个简单的 Excel 订单数据合并与统计工具
-------------------------------------

功能：
1. 扫描 data/input/ 目录下的所有 .xlsx 文件
2. 合并为一张总表，并统一关键字段名
3. 按日期、平台汇总订单数与销售额
4. 将结果写入 data/output/aggregated_report.xlsx
   - Sheet1: 原始合并数据 all_orders
   - Sheet2: 按日期+平台的汇总 summary_by_date_platform
   - Sheet3: 按平台的整体汇总 summary_by_platform

依赖：
- pandas
- openpyxl
"""

import os
import glob
import datetime as dt

import pandas as pd


# === 路径配置 ===
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR = os.path.join(BASE_DIR, "data", "input")
OUTPUT_DIR = os.path.join(BASE_DIR, "data", "output")

os.makedirs(INPUT_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)


def load_excel_files(input_dir: str) -> list[pd.DataFrame]:
    """
    读取指定目录下所有 .xlsx 文件，并返回 DataFrame 列表。
    每个 DataFrame 会额外添加 source_file 字段，标记来源文件名。
    """
    pattern = os.path.join(input_dir, "*.xlsx")
    file_list = glob.glob(pattern)

    if not file_list:
        print(f"[WARN] 在目录 {input_dir} 下没有找到任何 .xlsx 文件。")
        return []

    dfs = []
    for path in file_list:
        try:
            df = pd.read_excel(path)
            df["source_file"] = os.path.basename(path)
            dfs.append(df)
            print(f"[INFO] 已加载文件: {os.path.basename(path)}, 行数: {len(df)}")
        except Exception as e:
            print(f"[ERROR] 读取文件 {path} 失败: {e}")

    return dfs


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    统一字段名，方便后续统计。

    约定统一后的字段：
    - order_date: 订单日期
    - platform:   平台名称（淘宝/天猫/拼多多等）
    - order_id:   订单编号
    - amount:     订单金额

    你可以按自己真实文件的列名在这里做映射。
    """
    # 先把原列名全部小写，去掉空格，方便匹配
    rename_map = {col: col.strip().lower() for col in df.columns}
    df = df.rename(columns=rename_map)

    col_map = {}

    # 简单的列名猜测，你可以根据实际情况改得更严格
    for col in df.columns:
        if "日期" in col or "date" in col:
            col_map[col] = "order_date"
        elif "平台" in col or "channel" in col:
            col_map[col] = "platform"
        elif "订单号" in col or "订单id" in col or "order" in col:
            col_map[col] = "order_id"
        elif "金额" in col or "money" in col or "price" in col or "sum" in col:
            col_map[col] = "amount"

    df = df.rename(columns=col_map)

    # 确保必要字段存在
    required_cols = ["order_date", "platform", "order_id", "amount"]
    for c in required_cols:
        if c not in df.columns:
            print(f"[WARN] 当前数据缺少字段: {c}，后续统计时可能无法完整使用。")

    # 处理日期格式
    if "order_date" in df.columns:
        try:
            df["order_date"] = pd.to_datetime(df["order_date"])
        except Exception as e:
            print(f"[WARN] 转换日期字段 order_date 失败: {e}")

    # 处理金额为数值
    if "amount" in df.columns:
        df["amount"] = pd.to_numeric(df["amount"], errors="coerce").fillna(0)

    return df


def aggregate_data(df_all: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    对合并后的数据进行汇总统计。

    返回：
    - summary_by_date_platform: 按日期 + 平台的汇总
    - summary_by_platform:      按平台整体汇总
    """
    # 过滤掉没有日期或平台的数据
    if not {"order_date", "platform"}.issubset(df_all.columns):
        print("[WARN] 合并数据中缺少 order_date 或 platform 字段，无法进行完整汇总。")
        return pd.DataFrame(), pd.DataFrame()

    df_valid = df_all.dropna(subset=["order_date", "platform"])

    # 按日期 + 平台汇总
    summary_by_date_platform = (
        df_valid
        .groupby([df_valid["order_date"].dt.date, "platform"])
        .agg(
            order_count=("order_id", "nunique"),
            total_amount=("amount", "sum"),
        )
        .reset_index()
        .rename(columns={"order_date": "date"})
        .sort_values(["date", "platform"])
    )

    # 按平台整体汇总
    summary_by_platform = (
        df_valid
        .groupby("platform")
        .agg(
            order_count=("order_id", "nunique"),
            total_amount=("amount", "sum"),
        )
        .reset_index()
        .sort_values("total_amount", ascending=False)
    )

    return summary_by_date_platform, summary_by_platform


def save_to_excel(
    df_all: pd.DataFrame,
    summary_by_date_platform: pd.DataFrame,
    summary_by_platform: pd.DataFrame,
    output_dir: str,
) -> str:
    """
    将结果写入 Excel 文件，返回输出文件路径。
    """
    today_str = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(output_dir, f"aggregated_report_{today_str}.xlsx")

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_all.to_excel(writer, sheet_name="all_orders", index=False)
        summary_by_date_platform.to_excel(
            writer, sheet_name="summary_by_date_platform", index=False
        )
        summary_by_platform.to_excel(
            writer, sheet_name="summary_by_platform", index=False
        )

    print(f"[INFO] 报表已生成: {output_path}")
    return output_path


def main():
    print("=== RPA Excel Aggregator 启动 ===")
    print(f"输入目录: {INPUT_DIR}")
    print(f"输出目录: {OUTPUT_DIR}")

    dfs = load_excel_files(INPUT_DIR)
    if not dfs:
        print("[INFO] 没有数据可处理，程序结束。")
        return

    # 统一字段 & 合并
    dfs_normalized = [normalize_columns(df) for df in dfs]
    df_all = pd.concat(dfs_normalized, ignore_index=True)
    print(f"[INFO] 合并后的总行数: {len(df_all)}")

    # 汇总统计
    summary_by_date_platform, summary_by_platform = aggregate_data(df_all)

    # 保存结果
    save_to_excel(df_all, summary_by_date_platform, summary_by_platform, OUTPUT_DIR)

    print("=== 程序执行完成 ===")


if __name__ == "__main__":
    main()
