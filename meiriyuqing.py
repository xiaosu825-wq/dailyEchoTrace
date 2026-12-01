#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
中东非（MEA）及全球海外汽车品牌传播周度自动化分析脚本
适配明细表结构：标题（中文）、标题（原文）、链接、车企、车型、区域、国家、调性、发布时间、来源、发布者、传播关注度
功能：
1. 自动修复并读取含异常样式/压缩属性的 Excel 明细文件（支持 openpyxl / pandas fallback）
2. 针对【中东非】重点区域及【全量海外】双维度统计六大车企（长安、比亚迪、奇瑞、吉利、长城、上汽）表现
3. 计算声量、传播关注度、品牌健康度（正面/(正面+负面)）、重点国家贡献及渠道结构
4. 自动提取长安重点车型分布及高关注度竞品传播事件样本（支持排除无关/长尾干扰项）
5. 一键导出结构化分析 Excel 报表（含多维汇总表与高热样本明细）
"""

import os
import sys
import warnings
from datetime import datetime
import openpyxl
import pandas as pd

warnings.filterwarnings("ignore")

# ==================== 配置区 ====================
INPUT_FILE = "261125-27五大海外数据明细.xlsx"
SHEET_NAME = "海外数据明细"
TARGET_REGION = "中东非"
CORE_BRANDS = ["长安", "比亚迪", "奇瑞", "吉利", "长城", "上汽"]


def load_excel_safely(filepath: str, sheet_name: str = None) -> pd.DataFrame:
    """兼容处理无默认样式（no default style）或大型明细表的 Excel 读取方法"""
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"未找到数据文件: {filepath}")

    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    target_sheet = sheet_name if (sheet_name and sheet_name in wb.sheetnames) else wb.sheetnames[0]
    ws = wb[target_sheet]

    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        return pd.DataFrame()

    df = pd.DataFrame(rows[1:], columns=rows[0])
    return df


def preprocess_data(df: pd.DataFrame) -> pd.DataFrame:
    """数据清洗与字段标准化"""
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]

    # 数值与时间格式转换
    df["传播关注度"] = pd.to_numeric(df["传播关注度"], errors="coerce").fillna(0.0)
    df["发布时间"] = pd.to_datetime(df["发布时间"], errors="coerce")

    # 文本字段去空
    for col in ["车企", "车型", "区域", "国家", "调性", "来源", "发布者", "标题（中文）", "标题（原文）"]:
        if col in df.columns:
            df[col] = df[col].fillna("未知").astype(str).str.strip()

    # 渠道大类归类（主流社媒 vs 媒体/其他）
    social_platforms = {"YouTube", "TikTok", "Instagram", "Facebook", "X", "Twitter", "LinkedIn"}
    df["渠道类型"] = df["来源"].apply(lambda x: "主流社媒" if x in social_platforms else "新闻/垂媒及其他")
    return df


def summarize_brands(df_sub: pd.DataFrame) -> pd.DataFrame:
    """计算各车企声量、关注度、调性分布及健康度"""
    records = []
    brands = [b for b in CORE_BRANDS if b in df_sub["车企"].unique()] + [
        b for b in df_sub["车企"].unique() if b not in CORE_BRANDS
    ]

    for brand in brands:
        b_df = df_sub[df_sub["车企"] == brand]
        vol = len(b_df)
        attn = b_df["传播关注度"].sum()
        pos_cnt = (b_df["调性"] == "正面").sum()
        neu_cnt = (b_df["调性"] == "中性").sum()
        neg_cnt = (b_df["调性"] == "负面").sum()

        # 品牌健康度 = 正面声量 / (正面声量 + 负面声量)
        denom = pos_cnt + neg_cnt
        health_score = round((pos_cnt / denom * 100), 2) if denom > 0 else 100.0

        records.append({
            "车企": brand,
            "声量（条）": vol,
            "传播关注度": round(attn, 2),
            "条均关注度": round(attn / vol, 2) if vol > 0 else 0.0,
            "正面声量": pos_cnt,
            "中性声量": neu_cnt,
            "负面声量": neg_cnt,
            "品牌健康度(%)": health_score,
        })

    res = pd.DataFrame(records).sort_values(by="传播关注度", ascending=False).reset_index(drop=True)
    res.insert(0, "关注度排名", res.index + 1)
    return res


def analyze_changan_details(df_mea: pd.DataFrame) -> dict:
    """深度拆解长安汽车在中东非的国家贡献、车型表现与渠道结构"""
    ca_df = df_mea[df_mea["车企"] == "长安"]

    country_rank = (
        ca_df.groupby("国家", as_index=False)
        .agg(声量=("链接", "count"), 传播关注度=("传播关注度", "sum"))
        .sort_values(by="传播关注度", ascending=False)
    )
    country_rank["传播关注度"] = country_rank["传播关注度"].round(2)

    model_rank = (
        ca_df.groupby("车型", as_index=False)
        .agg(声量=("链接", "count"), 传播关注度=("传播关注度", "sum"))
        .sort_values(by="传播关注度", ascending=False)
    )
    model_rank["传播关注度"] = model_rank["传播关注度"].round(2)

    channel_rank = (
        ca_df.groupby(["渠道类型", "来源"], as_index=False)
        .agg(声量=("链接", "count"), 传播关注度=("传播关注度", "sum"))
        .sort_values(by="传播关注度", ascending=False)
    )
    channel_rank["传播关注度"] = channel_rank["传播关注度"].round(2)

    return {
        "country": country_rank,
        "model": model_rank,
        "channel": channel_rank,
    }


def extract_top_samples(df_mea: pd.DataFrame, top_n: int = 30) -> pd.DataFrame:
    """提取中东非区域高传播关注度代表样本，用于竞品动作归因与长安重点帖文复盘"""
    cols = ["车企", "车型", "国家", "调性", "发布时间", "来源", "发布者", "传播关注度", "标题（中文）", "链接"]
    available_cols = [c for c in cols if c in df_mea.columns]
    top_df = df_mea.sort_values(by="传播关注度", ascending=False).head(top_n)[available_cols].copy()
    top_df["传播关注度"] = top_df["传播关注度"].round(2)
    return top_df


def run_analysis(input_path: str = INPUT_FILE):
    print(f"[1/4] 正在读取数据文件: {input_path} ...")
    raw_df = load_excel_safely(input_path, SHEET_NAME)
    df = preprocess_data(raw_df)

    min_dt = df["发布时间"].min()
    max_dt = df["发布时间"].max()
    period_str = f"{min_dt:%Y.%m.%d} - {max_dt:%Y.%m.%d}" if pd.notna(min_dt) else "未知周期"
    print(f"      数据加载完成：共 {len(df):,} 条记录 | 时间范围：{period_str}")

    # 筛选中东非区域
    df_mea = df[df["区域"] == TARGET_REGION].copy()
    print(f"[2/4] 筛选【{TARGET_REGION}】数据：共 {len(df_mea):,} 条记录")

    # 生成各模块分析结果
    mea_brand_summary = summarize_brands(df_mea)
    global_brand_summary = summarize_brands(df)
    ca_details = analyze_changan_details(df_mea)
    top_samples = extract_top_samples(df_mea, top_n=50)

    # 终端摘要输出
    print("\n" + "=" * 60)
    print(f"【{TARGET_REGION}】六大车企传播表现总览 ({period_str})")
    print("=" * 60)
    print(mea_brand_summary.to_string(index=False))

    print("\n" + "-" * 60)
    print(f"长安汽车【{TARGET_REGION}】国家贡献 Top 10")
    print("-" * 60)
    print(ca_details["country"].head(10).to_string(index=False))

    # 导出结构化 Excel 报告
    base_name = os.path.splitext(os.path.basename(input_path))[0]
    output_file = f"{base_name}_MEA传播分析报告.xlsx"
    print(f"\n[3/4] 正在导出分析报告至: {output_file} ...")

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        mea_brand_summary.to_excel(writer, sheet_name="中东非_车企总览", index=False)
        ca_details["country"].to_excel(writer, sheet_name="中东非_长安国家分布", index=False)
        ca_details["model"].to_excel(writer, sheet_name="中东非_长安车型分布", index=False)
        ca_details["channel"].to_excel(writer, sheet_name="中东非_长安渠道结构", index=False)
        top_samples.to_excel(writer, sheet_name="中东非_高关注度样本Top50", index=False)
        global_brand_summary.to_excel(writer, sheet_name="全量海外_车企对比", index=False)

    print(f"[4/4] 全部完成！报告已保存至: {output_file}")


if __name__ == "__main__":
    target_path = sys.argv[1] if len(sys.argv) > 1 else INPUT_FILE
    run_analysis(target_path)
