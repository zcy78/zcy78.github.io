---
title: Python 数据清洗实践记录
date: 2026-12-27 09:10:00
categories:
  - 数据实践
tags:
  - Python
  - 数据清洗
  - 劳动教育
cover: /images/cover-python.jpg
description: 本文记录使用 Python 对上海餐饮原始数据进行六个阶段清洗的完整流程，对比手工清洗与脚本自动化处理的差异，并展示清洗前后的前 50 行数据样例与清洗结果统计。
---

本文记录使用 Python 对上海餐饮原始数据进行六个阶段清洗的完整流程，对比手工清洗与脚本自动化处理的差异，并展示清洗前后的前 50 行数据样例与清洗结果统计。

<!-- more -->

<style>
.cleaning-post-note { background: #f4f7fa; border-left: 4px solid #2f7d8c; padding: 9px 13px; border-radius: 4px; margin: 8px 0 12px; font-size: 14px; color: #445; line-height: 1.55; }
.post-content > h2 { margin: 24px 0 10px !important; }
.post-content > p { margin: 0 0 12px !important; }

/* 任务 1–6 步骤表：只匹配 .table-wrap 直接子级，绝不碰代码块内的布局 table */
.post-content .table-wrap > table:not(.sample-table) { width: 100% !important; border-collapse: collapse !important; table-layout: fixed !important; font-size: 13.5px !important; line-height: 1.52 !important; margin: 8px 0 18px !important; background: #fff !important; }
.post-content .table-wrap > table:not(.sample-table) th,
.post-content .table-wrap > table:not(.sample-table) td { border: 1px solid #cfd8e3 !important; padding: 6px 9px !important; white-space: normal !important; overflow-wrap: break-word !important; word-break: normal !important; text-align: left !important; vertical-align: top !important; color: #243746 !important; font-weight: 400 !important; }
.post-content .table-wrap > table:not(.sample-table) thead th { background: #e8f1f4 !important; color: #163e47 !important; font-weight: 700 !important; text-align: center !important; vertical-align: middle !important; }
.post-content .table-wrap > table:not(.sample-table) th:nth-child(1),
.post-content .table-wrap > table:not(.sample-table) td:nth-child(1) { width: 72px !important; white-space: nowrap !important; text-align: center !important; font-weight: 600 !important; vertical-align: middle !important; }
.post-content .table-wrap > table:not(.sample-table) th:nth-child(3),
.post-content .table-wrap > table:not(.sample-table) td:nth-child(3) { width: 156px !important; }
.post-content .table-wrap > table:not(.sample-table) tbody tr:nth-child(even) td { background: #f6f9fb !important; }
.post-content .table-wrap > table:not(.sample-table) code { white-space: normal !important; background: #eef3f7 !important; color: #b52b4e !important; padding: 1px 4px !important; font-size: 12.5px !important; }

/* Python 代码块：覆盖 Butterfly light 主题默认的浅灰蓝字色 */
.post-content figure.highlight { background: #f6f8fa !important; --hl-bg: #f6f8fa; --hl-color: #24292f; --hltools-bg: #e9eff5; --hltools-color: #334155; --hlnumber-bg: #eef2f6; --hlnumber-color: #7b8a99; border: 1px solid #d5dee8 !important; border-radius: 6px !important; font-size: 13px !important; margin: 6px 0 18px !important; }
.post-content figure.highlight pre { color: #24292f !important; background: transparent !important; line-height: 1.46 !important; white-space: pre !important; font-size: 13px !important; }
.post-content figure.highlight td.gutter pre { color: #7b8a99 !important; }
.post-content figure.highlight .keyword { color: #cf222e !important; }
.post-content figure.highlight .string { color: #0a3069 !important; }
.post-content figure.highlight .comment { color: #57606a !important; font-style: normal !important; }
.post-content figure.highlight .title,
.post-content figure.highlight .title.function_ { color: #8250df !important; }
.post-content figure.highlight .built_in,
.post-content figure.highlight .number,
.post-content figure.highlight .literal { color: #0550ae !important; }

/* 前后 50 行数据样例表与对比表 */
table.sample-table { width: 100% !important; border-collapse: collapse !important; table-layout: auto !important; font-size: 12px !important; line-height: 1.22 !important; margin: 6px 0 16px !important; background: #fff; }
table.sample-table th, table.sample-table td { border: 1px solid #cfd8e3 !important; padding: 2px 4px !important; white-space: pre !important; text-align: center !important; vertical-align: middle !important; color: #243746 !important; font-weight: 400; }
table.sample-table th { background: #e8f1f4 !important; font-weight: 700 !important; color: #163e47 !important; }
table.sample-table tbody tr:nth-child(even) td { background: #f6f9fb !important; }
table.cmp-table { font-size: 14px !important; }
table.cmp-table th, table.cmp-table td { white-space: normal !important; text-align: left !important; padding: 6px 9px !important; line-height: 1.45 !important; }
</style>

## 一、实践背景与成果下载

本次实践处理的原始文件为上海餐饮数据（`上海餐饮数据.csv`），共有 **96,399 行、11 个字段**，包含类别、行政区、点评数、口味、环境、服务、人均消费、城市、Lng、Lat、评级。原始数据中既存在前后空格、整列全空、整列取值恒定的问题，也有完全重复、同一门店在不同位置重复登记、0 分伪缺失和坐标越界等情况。仅靠前 50 行预览很难发现全局规律，必须用脚本做系统清洗。

清洗完成后得到 **`上海餐饮_清洗后.xlsx` 与 `上海餐饮_清洗后.csv`**，共 **64,028 行、9 个字段**。已将清洗后的表格文件放到博客里，点击下面链接即可直接下载查看：

- [下载清洗后的 Excel 表格（上海餐饮_清洗后.xlsx）](/downloads/%E4%B8%8A%E6%B5%B7%E9%A4%90%E9%A5%AE_%E6%B8%85%E6%B4%97%E5%90%8E.xlsx)
- [下载清洗后的 CSV 文件（上海餐饮_清洗后.csv）](/downloads/%E4%B8%8A%E6%B5%B7%E9%A4%90%E9%A5%AE_%E6%B8%85%E6%B4%97%E5%90%8E.csv)

## 二、数据清洗主要步骤（任务 1–6）

| 阶段 | 处理内容 | 处理后行数 | 本阶段变化 |
| --- | --- | --- | --- |
| 任务1 | 读取 CSV 并创建数据副本 `df.copy()` | 96,399 | 11 列原始数据，保留原表不动 |
| 任务2 | `dropna(axis=1, how='all')` 删除全空的“评级”列；删除常量“城市”列（全为“上海市”）；“行政区”用 `strip()` 去首尾空格 | 96,399 | 列数由 11 减为 9，如“ 浦东新区”变为“浦东新区” |
| 任务3 | 先 `drop_duplicates()` 删除全字段完全重复行；再按非空字段数降序稳定排序后，按【类别、行政区、Lng、Lat】`keep='first'` 业务去重 | 96,399 → 77,685 → 64,154 | 先去掉 18,714 条完全重复行，再去掉 13,531 条信息不完整或重复的业务记录，优先保留信息更全的一条 |
| 任务4 | 删除“类别”或“行政区”缺失行（含空字符串）；口味、环境、服务中的 0 视为伪缺失值，`replace(0, np.nan)` 后用各自中位数填充 | 64,037 | 删除 117 条关键字段缺失记录；口味按 7.2、环境按 7.1、服务按 7.1 填充（三项各填充 12,819 个单元格，清洗后 0 值为 0 个） |
| 任务5 | 按上海合理经纬度范围过滤：Lng 120.85–122.12，Lat 30.68–31.88 | 64,028 | 删除 9 条超出上海范围的异常坐标记录；实际范围收敛为 Lng 120.8796–121.9679、Lat 30.7130–31.7701 |
| 任务6 | 统一整数与数值精度，重置索引，导出 xlsx（不含索引列）与带 BOM 的 CSV | 64,028 | 生成最终可交付的 9 列清洗表 |

核心脚本（`result.py`）关键逻辑如下，完整脚本也随成果压缩包一起提交：

```python
import numpy as np
import pandas as pd

# 任务1：读取原始数据并创建副本
df = pd.read_csv("上海餐饮数据.csv", encoding="utf-8-sig").copy()

# 任务2：删除全空列与常量城市列，行政区去除首尾空格
df = df.dropna(axis=1, how="all")
if "城市" in df.columns and df["城市"].nunique(dropna=False) == 1:
    df = df.drop(columns=["城市"])
df["行政区"] = df["行政区"].map(lambda x: x.strip() if isinstance(x, str) else x)

# 任务3：先删完全重复，再按信息完整度排序做业务去重
df = df.drop_duplicates()
df["_valid_cnt"] = df.notna().sum(axis=1)
df = df.sort_values("_valid_cnt", ascending=False, kind="mergesort").drop(columns=["_valid_cnt"])
df = df.drop_duplicates(subset=["类别", "行政区", "Lng", "Lat"], keep="first")

# 任务4：删关键字段缺失行，0 分伪缺失替换为中位数
df = df.dropna(subset=["类别", "行政区"])
for col in ["口味", "环境", "服务"]:
    df[col] = pd.to_numeric(df[col], errors="coerce")
    df[col] = df[col].replace(0, np.nan).fillna(df[col].median()).round(1)

# 任务5：经纬度范围过滤
df = df[df["Lng"].between(120.85, 122.12) & df["Lat"].between(30.68, 31.88)]

# 任务6：导出清洗结果
df.to_excel("上海餐饮_清洗后.xlsx", index=False)
df.to_csv("上海餐饮_清洗后.csv", index=False, encoding="utf-8-sig")
```

## 三、手工清洗与程序自动化清洗对比

面对十万行级别的真实数据，最能体会课程中“工具赋能劳动”的含义。如果用 Excel 手工逐行筛选、复制粘贴和查重，前几十行还能保持专注，处理到上万行后，疲劳会让判断标准发生漂移；一旦中途点错排序或漏选区域，整套数据顺序就会被打乱，而且很难向他人复述并复现每一步改动。

<table class="cmp-table sample-table">
<thead><tr><th>对比维度</th><th>手工清洗（Excel 逐行操作）</th><th>Python 脚本自动化清洗</th></tr></thead>
<tbody>
<tr><td>处理速度</td><td>96,399 行逐行核对需数天，难以全部看完</td><td>全表读写与六步处理在几秒内完成</td></tr>
<tr><td>规则一致性</td><td>前 50 行按一种标准、后 50 行可能凭感觉判断</td><td>每一条记录都执行完全相同的规则，标准统一</td></tr>
<tr><td>业务去重取舍</td><td>重复门店留哪条全凭肉眼判断，容易留下缺信息的行</td><td>先按非空字段数排序再 keep='first'，客观保留信息最全记录</td></tr>
<tr><td>可追溯与修改</td><td>改完难追踪哪一步动了哪些行，重做错漏多</td><td>代码就是操作日志，改规则后重跑一遍即可复现</td></tr>
<tr><td>人的价值所在</td><td>大量时间耗在重复筛选、拖拽和机械查找上</td><td>人负责发现脏数据规律、制定规则、检查边界和解释结果</td></tr>
</tbody>
</table>

## 四、清洗后的数据概览

- **空间分布**：门店数排名前五的行政区依次是浦东新区（9,244 家）、闵行区（6,792 家）、松江区（5,250 家）、宝山区（5,061 家）和嘉定区（4,916 家），浦东新区体量明显领先。
- **品类分布**：数量最多的前八个类别依次是快餐（10,744）、甜点（8,115）、美食（6,290）、浙菜（5,615）、啡厅（3,900）、川菜（3,868）、西餐（3,762）、火锅（3,505）。其中“啡厅”是源数据中保留的原样类别写法，没有擅自改名。
- **评分与人均消费**：清洗后口味、环境、服务均值分别为 **7.38、7.32、7.32** 分；人均消费中位数为 **15 元**、均值为 **38.77 元**（区间 0–6,309 元，均值受少量高客单价及 0 元占位记录影响而高于中位数）；点评数中位数为 **13**、最高 **38,643**。

## 五、个人思考：劳动与工具的关系

这次清洗让我理解到，自动化并不是“不要人来做劳动”，而是把劳动中的重复消耗剥离出来。脚本可以替人完成删列、去重、填充中位数和坐标过滤，但“哪一列是全空的”“为什么 0 分不是真实评分而是未打分”“经纬度允许浮动多少算合理”“重复门店保留信息更全的那条会不会丢掉有效信息”，这些规则本身都要靠人结合生活常识和数据背景去定义。作为软件技术专业的学生，编写清洗代码让我体会到写程序的真正价值：把模糊的现实问题拆解成清晰、可验证、可复现的规则，再用机器严格执行。未来面对更多复杂数据时，工具会不断升级，但严谨细致、对结果负责、愿意追问异常原因的劳动态度，始终是人最不可替代的部分。

## 六、清洗前数据样例（原始 CSV 前 50 行）

<div class="cleaning-post-note">说明：下表为原始文件前 50 行完整记录（含原始 11 列）。可直观看到第 2 列“行政区”存在前导空格（如“ 浦东新区”）、“城市”列恒为“上海市”、最后一列“评级”全部为空，同时存在相邻重复行（如两条相同的嘉定区“本菜”记录）与 0 分记录。表格采用等宽空格保留原始写法，末尾空单元格即为原始空值。</div>

<table class="sample-table before-table">
<thead><tr><th>﻿类别</th><th>行政区</th><th>点评数</th><th>口味</th><th>环境</th><th>服务</th><th>人均消费</th><th>城市</th><th>Lng</th><th>Lat</th><th>评级</th></tr></thead>
<tbody>
<tr><td>烧烤</td><td> 浦东新区</td><td>176</td><td>8</td><td>8.6</td><td>7.9</td><td>124</td><td>上海市</td><td>121.9678597</td><td>30.88447665</td><td></td></tr>
<tr><td>美食</td><td> 闵行区</td><td>2</td><td>6.1</td><td>6.5</td><td>6.3</td><td>0</td><td>上海市</td><td>121.9677809</td><td>30.88381825</td><td></td></tr>
<tr><td>粤菜</td><td> 浦东新区</td><td>141</td><td>6.7</td><td>7.2</td><td>6.6</td><td>141</td><td>上海市</td><td>121.933142</td><td>30.89322409</td><td></td></tr>
<tr><td>海鲜</td><td> 浦东新区</td><td>76</td><td>7.2</td><td>7.2</td><td>7.3</td><td>148</td><td>上海市</td><td>121.9260623</td><td>30.89986826</td><td></td></tr>
<tr><td>烧烤</td><td> 浦东新区</td><td>600</td><td>7.2</td><td>7.6</td><td>7</td><td>143</td><td>上海市</td><td>121.9258774</td><td>30.90109977</td><td></td></tr>
<tr><td>本菜</td><td> 嘉定区</td><td>69</td><td>8.2</td><td>8.9</td><td>8.4</td><td>66</td><td>上海市</td><td>121.925866</td><td>30.90638367</td><td></td></tr>
<tr><td>本菜</td><td> 嘉定区</td><td>69</td><td>8.2</td><td>8.9</td><td>8.4</td><td>66</td><td>上海市</td><td>121.925866</td><td>30.90638367</td><td></td></tr>
<tr><td>浙菜</td><td> 浦东新区</td><td>21</td><td>7</td><td>7</td><td>6.9</td><td>146</td><td>上海市</td><td>121.9235668</td><td>30.90046394</td><td></td></tr>
<tr><td>海鲜</td><td> 浦东新区</td><td>46</td><td>6.1</td><td>6.2</td><td>6</td><td>77</td><td>上海市</td><td>121.9226238</td><td>30.89948559</td><td></td></tr>
<tr><td>烧烤</td><td> 浦东新区</td><td>4</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>上海市</td><td>121.9225918</td><td>30.89900991</td><td></td></tr>
<tr><td>浙菜</td><td> 浦东新区</td><td>54</td><td>7.1</td><td>7.1</td><td>7</td><td>50</td><td>上海市</td><td>121.9225027</td><td>30.90187732</td><td></td></tr>
<tr><td>快餐</td><td> 浦东新区</td><td>50</td><td>6.8</td><td>7</td><td>6.9</td><td>31</td><td>上海市</td><td>121.9220313</td><td>30.89896156</td><td></td></tr>
<tr><td>西餐</td><td> 浦东新区</td><td>1321</td><td>8.5</td><td>8.3</td><td>7.8</td><td>70</td><td>上海市</td><td>121.9218625</td><td>30.89883681</td><td></td></tr>
<tr><td>西餐</td><td> 浦东新区</td><td>1321</td><td>8.5</td><td>8.3</td><td>7.8</td><td>70</td><td>上海市</td><td>121.9218625</td><td>30.89883681</td><td></td></tr>
<tr><td>西餐</td><td> 浦东新区</td><td>636</td><td>7.6</td><td>9.1</td><td>8</td><td>68</td><td>上海市</td><td>121.921295</td><td>30.89840868</td><td></td></tr>
<tr><td>西餐</td><td> 浦东新区</td><td>636</td><td>7.6</td><td>9.1</td><td>8</td><td>68</td><td>上海市</td><td>121.921295</td><td>30.89840868</td><td></td></tr>
<tr><td>西餐</td><td> 浦东新区</td><td>4</td><td>7.1</td><td>7.1</td><td>7.1</td><td>0</td><td>上海市</td><td>121.921241</td><td>30.89865659</td><td></td></tr>
<tr><td>粤菜</td><td> 浦东新区</td><td>1421</td><td>7.4</td><td>7.7</td><td>7.5</td><td>108</td><td>上海市</td><td>121.9211199</td><td>30.90117024</td><td></td></tr>
<tr><td>料理</td><td> 浦东新区</td><td>251</td><td>7.7</td><td>7.4</td><td>7.8</td><td>83</td><td>上海市</td><td>121.9209531</td><td>30.90110145</td><td></td></tr>
<tr><td>海鲜</td><td> 浦东新区</td><td>336</td><td>7.5</td><td>7.5</td><td>7.3</td><td>121</td><td>上海市</td><td>121.9207952</td><td>30.90122055</td><td></td></tr>
<tr><td>疆菜</td><td> 浦东新区</td><td>1</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>上海市</td><td>121.9206714</td><td>30.90034319</td><td></td></tr>
<tr><td>北菜</td><td> 浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9205592</td><td>30.90399516</td><td></td></tr>
<tr><td>北菜</td><td> 浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9205592</td><td>30.90399516</td><td></td></tr>
<tr><td>浙菜</td><td> 浦东新区</td><td>302</td><td>7.2</td><td>7</td><td>6.8</td><td>75</td><td>上海市</td><td>121.9204545</td><td>30.90105999</td><td></td></tr>
<tr><td>美食</td><td> 浦东新区</td><td>1</td><td>7.2</td><td>6.8</td><td>6.8</td><td>0</td><td>上海市</td><td>121.9204545</td><td>30.90086311</td><td></td></tr>
<tr><td>快餐</td><td> 浦东新区</td><td>10</td><td>7.5</td><td>7.5</td><td>7.6</td><td>0</td><td>上海市</td><td>121.9204375</td><td>30.90050434</td><td></td></tr>
<tr><td>浙菜</td><td> 浦东新区</td><td>243</td><td>7.9</td><td>7.5</td><td>7.3</td><td>64</td><td>上海市</td><td>121.9203087</td><td>30.89958501</td><td></td></tr>
<tr><td>啡厅</td><td> 浦东新区</td><td>121</td><td>6.6</td><td>6.9</td><td>6.6</td><td>55</td><td>上海市</td><td>121.9202718</td><td>30.89926423</td><td></td></tr>
<tr><td>快餐</td><td> 浦东新区</td><td>41</td><td>6.5</td><td>6.5</td><td>6.5</td><td>28</td><td>上海市</td><td>121.9202159</td><td>30.89828986</td><td></td></tr>
<tr><td>料理</td><td> 浦东新区</td><td>62</td><td>7.7</td><td>7.7</td><td>7.7</td><td>92</td><td>上海市</td><td>121.9202128</td><td>30.89952614</td><td></td></tr>
<tr><td>粤菜</td><td> 浦东新区</td><td>115</td><td>6.2</td><td>6.3</td><td>6.4</td><td>77</td><td>上海市</td><td>121.9202088</td><td>30.89910439</td><td></td></tr>
<tr><td>火锅</td><td> 浦东新区</td><td>259</td><td>6.8</td><td>6.9</td><td>6.8</td><td>92</td><td>上海市</td><td>121.9201878</td><td>30.89908143</td><td></td></tr>
<tr><td>湘菜</td><td> 浦东新区</td><td>606</td><td>7.2</td><td>7.3</td><td>7.2</td><td>64</td><td>上海市</td><td>121.920108</td><td>30.89787322</td><td></td></tr>
<tr><td>浙菜</td><td> 浦东新区</td><td>335</td><td>6.9</td><td>7.2</td><td>7.1</td><td>78</td><td>上海市</td><td>121.9197896</td><td>30.9052402</td><td></td></tr>
<tr><td>啡厅</td><td> 浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>上海市</td><td>121.9178506</td><td>30.88596736</td><td></td></tr>
<tr><td>本菜</td><td> 浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9176016</td><td>30.88743572</td><td></td></tr>
<tr><td>美食</td><td> 浦东新区</td><td>4</td><td>7.4</td><td>7.2</td><td>7.4</td><td>0</td><td>上海市</td><td>121.9170283</td><td>30.88354151</td><td></td></tr>
<tr><td>海鲜</td><td> 浦东新区</td><td>43</td><td>7.3</td><td>7.3</td><td>7.4</td><td>95</td><td>上海市</td><td>121.9166172</td><td>30.88732165</td><td></td></tr>
<tr><td>粤菜</td><td> 浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9166053</td><td>30.88634623</td><td></td></tr>
<tr><td>海鲜</td><td> 浦东新区</td><td>9</td><td>7.4</td><td>7.6</td><td>7.6</td><td>0</td><td>上海市</td><td>121.9165933</td><td>30.88731568</td><td></td></tr>
<tr><td>快餐</td><td> 浦东新区</td><td>6</td><td>7.7</td><td>7.4</td><td>7.7</td><td>0</td><td>上海市</td><td>121.9161286</td><td>30.88655751</td><td></td></tr>
<tr><td>疆菜</td><td> 浦东新区</td><td>4</td><td>6</td><td>6</td><td>6</td><td>0</td><td>上海市</td><td>121.9161286</td><td>30.88655751</td><td></td></tr>
<tr><td>美食</td><td> 浦东新区</td><td>19</td><td>7</td><td>6.9</td><td>7</td><td>52</td><td>上海市</td><td>121.9158999</td><td>30.88454487</td><td></td></tr>
<tr><td>川菜</td><td> 浦东新区</td><td>8</td><td>7.2</td><td>7.2</td><td>7.3</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr>
<tr><td>火锅</td><td> 浦东新区</td><td>483</td><td>8.4</td><td>8.3</td><td>8.4</td><td>94</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr>
<tr><td>火锅</td><td> 浦东新区</td><td>9</td><td>7.4</td><td>7.1</td><td>7.1</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr>
<tr><td>助餐</td><td> 浦东新区</td><td>60</td><td>7</td><td>7.7</td><td>7.6</td><td>282</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr>
<tr><td>烧烤</td><td> 浦东新区</td><td>0</td><td>0</td><td>0</td><td>0</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr>
<tr><td>美食</td><td> 浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr>
<tr><td>啡厅</td><td> 浦东新区</td><td>166</td><td>7</td><td>7.6</td><td>6.9</td><td>81</td><td>上海市</td><td>121.9158867</td><td>30.88721432</td><td></td></tr>
</tbody></table>

## 七、清洗后数据样例（清洗后表格前 50 行）

<div class="cleaning-post-note">说明：下表为清洗后文件前 50 行完整记录（9 列，共 50 条数据）。可以看到“行政区”前导空格已去除、“城市”和“评级”两列已删除、完全重复行已被剔除，原本“口味/环境/服务”为 0 的记录已分别填充为对应中位数（如 7.2、7.1、7.1）。</div>

<table class="sample-table after-table">
<thead><tr><th>﻿类别</th><th>行政区</th><th>点评数</th><th>口味</th><th>环境</th><th>服务</th><th>人均消费</th><th>Lng</th><th>Lat</th></tr></thead>
<tbody>
<tr><td>烧烤</td><td>浦东新区</td><td>176</td><td>8</td><td>8.6</td><td>7.9</td><td>124</td><td>121.9678597</td><td>30.88447665</td></tr>
<tr><td>美食</td><td>闵行区</td><td>2</td><td>6.1</td><td>6.5</td><td>6.3</td><td>0</td><td>121.9677809</td><td>30.88381825</td></tr>
<tr><td>粤菜</td><td>浦东新区</td><td>141</td><td>6.7</td><td>7.2</td><td>6.6</td><td>141</td><td>121.933142</td><td>30.89322409</td></tr>
<tr><td>海鲜</td><td>浦东新区</td><td>76</td><td>7.2</td><td>7.2</td><td>7.3</td><td>148</td><td>121.9260623</td><td>30.89986826</td></tr>
<tr><td>烧烤</td><td>浦东新区</td><td>600</td><td>7.2</td><td>7.6</td><td>7</td><td>143</td><td>121.9258774</td><td>30.90109977</td></tr>
<tr><td>本菜</td><td>嘉定区</td><td>69</td><td>8.2</td><td>8.9</td><td>8.4</td><td>66</td><td>121.925866</td><td>30.90638367</td></tr>
<tr><td>浙菜</td><td>浦东新区</td><td>21</td><td>7</td><td>7</td><td>6.9</td><td>146</td><td>121.9235668</td><td>30.90046394</td></tr>
<tr><td>海鲜</td><td>浦东新区</td><td>46</td><td>6.1</td><td>6.2</td><td>6</td><td>77</td><td>121.9226238</td><td>30.89948559</td></tr>
<tr><td>烧烤</td><td>浦东新区</td><td>4</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>121.9225918</td><td>30.89900991</td></tr>
<tr><td>浙菜</td><td>浦东新区</td><td>54</td><td>7.1</td><td>7.1</td><td>7</td><td>50</td><td>121.9225027</td><td>30.90187732</td></tr>
<tr><td>快餐</td><td>浦东新区</td><td>50</td><td>6.8</td><td>7</td><td>6.9</td><td>31</td><td>121.9220313</td><td>30.89896156</td></tr>
<tr><td>西餐</td><td>浦东新区</td><td>1321</td><td>8.5</td><td>8.3</td><td>7.8</td><td>70</td><td>121.9218625</td><td>30.89883681</td></tr>
<tr><td>西餐</td><td>浦东新区</td><td>636</td><td>7.6</td><td>9.1</td><td>8</td><td>68</td><td>121.921295</td><td>30.89840868</td></tr>
<tr><td>西餐</td><td>浦东新区</td><td>4</td><td>7.1</td><td>7.1</td><td>7.1</td><td>0</td><td>121.921241</td><td>30.89865659</td></tr>
<tr><td>粤菜</td><td>浦东新区</td><td>1421</td><td>7.4</td><td>7.7</td><td>7.5</td><td>108</td><td>121.9211199</td><td>30.90117024</td></tr>
<tr><td>料理</td><td>浦东新区</td><td>251</td><td>7.7</td><td>7.4</td><td>7.8</td><td>83</td><td>121.9209531</td><td>30.90110145</td></tr>
<tr><td>海鲜</td><td>浦东新区</td><td>336</td><td>7.5</td><td>7.5</td><td>7.3</td><td>121</td><td>121.9207952</td><td>30.90122055</td></tr>
<tr><td>疆菜</td><td>浦东新区</td><td>1</td><td>6.9</td><td>6.9</td><td>6.9</td><td>0</td><td>121.9206714</td><td>30.90034319</td></tr>
<tr><td>北菜</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9205592</td><td>30.90399516</td></tr>
<tr><td>浙菜</td><td>浦东新区</td><td>302</td><td>7.2</td><td>7</td><td>6.8</td><td>75</td><td>121.9204545</td><td>30.90105999</td></tr>
<tr><td>美食</td><td>浦东新区</td><td>1</td><td>7.2</td><td>6.8</td><td>6.8</td><td>0</td><td>121.9204545</td><td>30.90086311</td></tr>
<tr><td>快餐</td><td>浦东新区</td><td>10</td><td>7.5</td><td>7.5</td><td>7.6</td><td>0</td><td>121.9204375</td><td>30.90050434</td></tr>
<tr><td>浙菜</td><td>浦东新区</td><td>243</td><td>7.9</td><td>7.5</td><td>7.3</td><td>64</td><td>121.9203087</td><td>30.89958501</td></tr>
<tr><td>啡厅</td><td>浦东新区</td><td>121</td><td>6.6</td><td>6.9</td><td>6.6</td><td>55</td><td>121.9202718</td><td>30.89926423</td></tr>
<tr><td>快餐</td><td>浦东新区</td><td>41</td><td>6.5</td><td>6.5</td><td>6.5</td><td>28</td><td>121.9202159</td><td>30.89828986</td></tr>
<tr><td>料理</td><td>浦东新区</td><td>62</td><td>7.7</td><td>7.7</td><td>7.7</td><td>92</td><td>121.9202128</td><td>30.89952614</td></tr>
<tr><td>粤菜</td><td>浦东新区</td><td>115</td><td>6.2</td><td>6.3</td><td>6.4</td><td>77</td><td>121.9202088</td><td>30.89910439</td></tr>
<tr><td>火锅</td><td>浦东新区</td><td>259</td><td>6.8</td><td>6.9</td><td>6.8</td><td>92</td><td>121.9201878</td><td>30.89908143</td></tr>
<tr><td>湘菜</td><td>浦东新区</td><td>606</td><td>7.2</td><td>7.3</td><td>7.2</td><td>64</td><td>121.920108</td><td>30.89787322</td></tr>
<tr><td>浙菜</td><td>浦东新区</td><td>335</td><td>6.9</td><td>7.2</td><td>7.1</td><td>78</td><td>121.9197896</td><td>30.9052402</td></tr>
<tr><td>啡厅</td><td>浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>121.9178506</td><td>30.88596736</td></tr>
<tr><td>本菜</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9176016</td><td>30.88743572</td></tr>
<tr><td>美食</td><td>浦东新区</td><td>4</td><td>7.4</td><td>7.2</td><td>7.4</td><td>0</td><td>121.9170283</td><td>30.88354151</td></tr>
<tr><td>海鲜</td><td>浦东新区</td><td>43</td><td>7.3</td><td>7.3</td><td>7.4</td><td>95</td><td>121.9166172</td><td>30.88732165</td></tr>
<tr><td>粤菜</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9166053</td><td>30.88634623</td></tr>
<tr><td>海鲜</td><td>浦东新区</td><td>9</td><td>7.4</td><td>7.6</td><td>7.6</td><td>0</td><td>121.9165933</td><td>30.88731568</td></tr>
<tr><td>快餐</td><td>浦东新区</td><td>6</td><td>7.7</td><td>7.4</td><td>7.7</td><td>0</td><td>121.9161286</td><td>30.88655751</td></tr>
<tr><td>疆菜</td><td>浦东新区</td><td>4</td><td>6</td><td>6</td><td>6</td><td>0</td><td>121.9161286</td><td>30.88655751</td></tr>
<tr><td>美食</td><td>浦东新区</td><td>19</td><td>7</td><td>6.9</td><td>7</td><td>52</td><td>121.9158999</td><td>30.88454487</td></tr>
<tr><td>川菜</td><td>浦东新区</td><td>8</td><td>7.2</td><td>7.2</td><td>7.3</td><td>0</td><td>121.9158867</td><td>30.88721432</td></tr>
<tr><td>火锅</td><td>浦东新区</td><td>483</td><td>8.4</td><td>8.3</td><td>8.4</td><td>94</td><td>121.9158867</td><td>30.88721432</td></tr>
<tr><td>助餐</td><td>浦东新区</td><td>60</td><td>7</td><td>7.7</td><td>7.6</td><td>282</td><td>121.9158867</td><td>30.88721432</td></tr>
<tr><td>烧烤</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9158867</td><td>30.88721432</td></tr>
<tr><td>美食</td><td>浦东新区</td><td>13</td><td>7.5</td><td>7.5</td><td>7.5</td><td>0</td><td>121.9158867</td><td>30.88721432</td></tr>
<tr><td>啡厅</td><td>浦东新区</td><td>166</td><td>7</td><td>7.6</td><td>6.9</td><td>81</td><td>121.9158867</td><td>30.88721432</td></tr>
<tr><td>助餐</td><td>浦东新区</td><td>25</td><td>6.6</td><td>7.1</td><td>7.2</td><td>77</td><td>121.9157347</td><td>30.88749229</td></tr>
<tr><td>龙虾</td><td>浦东新区</td><td>0</td><td>7.2</td><td>7.1</td><td>7.1</td><td>0</td><td>121.9157347</td><td>30.88749229</td></tr>
<tr><td>北菜</td><td>浦东新区</td><td>3</td><td>7.2</td><td>7</td><td>7.2</td><td>0</td><td>121.9156478</td><td>30.88716355</td></tr>
<tr><td>料理</td><td>浦东新区</td><td>2</td><td>7</td><td>7</td><td>7</td><td>39</td><td>121.9156478</td><td>30.88716355</td></tr>
<tr><td>西餐</td><td>浦东新区</td><td>5</td><td>7.5</td><td>7.5</td><td>7.7</td><td>0</td><td>121.9156478</td><td>30.88716355</td></tr>
</tbody></table>
