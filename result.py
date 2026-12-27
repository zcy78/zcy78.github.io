# -*- coding: utf-8 -*-
"""
上海餐饮数据清洗脚本（劳动教育课程 Python 数据清洗实践）
按课程任务 1～任务 6 逐步处理：
输入：上海餐饮数据.csv
输出：上海餐饮_清洗后.xlsx、上海餐饮_清洗后.csv，并打印各阶段行数。
"""
import os
import sys

import numpy as np
import pandas as pd


def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    # 支持命令行传入原始 CSV 路径；默认读取脚本同目录下的“上海餐饮数据.csv”
    src_path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(base_dir, "上海餐饮数据.csv")
    out_dir = sys.argv[2] if len(sys.argv) > 2 else base_dir
    os.makedirs(out_dir, exist_ok=True)

    # 任务 1：数据读取与初步探查（创建数据副本，记录原始总行数）
    df_raw = pd.read_csv(src_path, encoding="utf-8-sig")
    df = df_raw.copy()
    print(f"【任务1】原始数据行数: {len(df)}，字段数: {df.shape[1]}")
    print("原始字段:", list(df.columns))

    # 任务 2：无效字段与格式处理
    # 1) 删除全空列（本数据集中的“评级”列全部为空）
    df = df.dropna(axis=1, how="all")
    # 2) 删除常量城市列（所有行均为“上海市”，没有区分度）
    if "城市" in df.columns and df["城市"].nunique(dropna=False) == 1:
        df = df.drop(columns=["城市"])
    # 3) 对“行政区”字段去除前后空格（保留原缺失值，避免把 NaN 变成字符串 'nan'）
    df["行政区"] = df["行政区"].map(lambda x: x.strip() if isinstance(x, str) else x)
    print(f"【任务2】删除全空列/常量城市列并 strip 行政区后行数: {len(df)}，剩余字段数: {df.shape[1]}")

    # 任务 3：重复数据处理
    # 1) 先删除所有字段完全相同的重复行
    df = df.drop_duplicates()
    print(f"【任务3】删除全字段完全重复行后剩余行数: {len(df)}")
    # 2) 按信息完整程度（非空字段个数）从高到低排序，保证保留信息最全的记录
    df["_valid_cnt"] = df.notna().sum(axis=1)
    df = df.sort_values("_valid_cnt", ascending=False, kind="mergesort").drop(columns=["_valid_cnt"])
    # 3) 再按【类别、行政区、Lng、Lat】进行业务去重，keep="first" 保留信息最完整的一条
    before_biz = len(df)
    df = df.drop_duplicates(subset=["类别", "行政区", "Lng", "Lat"], keep="first")
    print(f"【任务3】业务去重前 {before_biz} 行，去重后 {len(df)} 行")

    # 任务 4：缺失值与伪缺失值处理
    # 1) 类别、行政区缺失的行直接删除整行
    df = df.dropna(subset=["类别", "行政区"])
    df = df[(df["类别"].astype(str).str.strip() != "") & (df["行政区"].astype(str).str.strip() != "")]
    print(f"【任务4】删除类别/行政区缺失行后行数: {len(df)}")
    # 2) 口味、环境、服务中的 0 属于伪缺失值，replace(0, np.nan) 后用各自中位数填充
    for col in ["口味", "环境", "服务"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
        median_val = df[col].median()
        df[col] = df[col].replace(0, np.nan).fillna(median_val).round(1)
        print(f"  {col} 中位数填充值: {median_val}")

    # 任务 5：异常值处理（过滤超出上海范围的错误经纬度）
    df["Lng"] = pd.to_numeric(df["Lng"], errors="coerce")
    df["Lat"] = pd.to_numeric(df["Lat"], errors="coerce")
    df = df[df["Lng"].between(120.85, 122.12) & df["Lat"].between(30.68, 31.88)]
    print(f"【任务5】经纬度范围过滤（Lng 120.85~122.12，Lat 30.68~31.88）后行数: {len(df)}")

    # 整理数值展示格式：点评数、人均消费为整数，经纬度保留原始精度
    df["点评数"] = df["点评数"].round().astype(int)
    df["人均消费"] = df["人均消费"].round().astype(int)
    df = df.reset_index(drop=True)

    # 任务 6：数据导出与统计
    xlsx_path = os.path.join(out_dir, "上海餐饮_清洗后.xlsx")
    csv_path = os.path.join(out_dir, "上海餐饮_清洗后.csv")
    df.to_excel(xlsx_path, index=False)
    # utf-8-sig 带 BOM，直接用 Excel 打开中文不乱码
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"【任务6】最终数据总行数: {len(df)}，字段: {list(df.columns)}")
    print("已导出:", xlsx_path)
    print("已导出:", csv_path)


if __name__ == "__main__":
    main()
