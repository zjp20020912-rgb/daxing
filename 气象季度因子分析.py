# -*- coding: utf-8 -*-
"""
大兴区气象季度因子分析（真实数据版）  —— 论文 Section 3.3 / 数据 S1
================================================================
输入：大兴站(54594) 2022-2025 逐日气温
输出：
  · 数据完整性检查（每年天数、缺测）
  · 分年 × 分季度 HDD/CDD 汇总
  · 度日季度权重（逐年 + 多年平均）  ← 直接替换平台里的经验权重
  · 与平台现有预设权重对比
  · 基温敏感性（HDD 15/16/18 × CDD 24/26/28）
全部导出到 Excel：气象季度因子结果.xlsx
================================================================
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
import numpy as np
import pandas as pd

SRC = r"D:\Desktop\大兴\气象因子分析22-25\大兴气象数据22-25.xlsx"
OUT = r"d:\Desktop\大兴\64\气象季度因子结果.xlsx"

# 平台当前用的经验预设权重（来自 64.py），用于对比
PLATFORM_PRESET = [0.28, 0.22, 0.24, 0.26]   # 第三产业/居民默认


def load_temps():
    df = pd.read_excel(SRC)
    # 找气温列
    tcol = next((c for c in df.columns if "平均气温" in str(c)), None)
    if tcol is None:
        tcol = next((c for c in df.columns if "温" in str(c)), df.columns[-3])
    # 构造日期
    if {"年", "月", "日"}.issubset(df.columns):
        df["Date"] = pd.to_datetime(df[["年", "月", "日"]]
                                    .rename(columns={"年": "year", "月": "month", "日": "day"}),
                                    errors="coerce")
    else:
        dcol = next((c for c in df.columns if "date" in str(c).lower() or "日期" in str(c)), df.columns[0])
        df["Date"] = pd.to_datetime(df[dcol], errors="coerce")
    df = df.dropna(subset=["Date"]).copy()
    df["T"] = pd.to_numeric(df[tcol], errors="coerce")
    df = df.dropna(subset=["T"])
    df["Year"] = df["Date"].dt.year
    df["Quarter"] = df["Date"].dt.quarter
    return df, tcol


def degree_days(df, base_hdd=18.0, base_cdd=26.0):
    d = df.copy()
    d["HDD"] = (base_hdd - d["T"]).clip(lower=0)
    d["CDD"] = (d["T"] - base_cdd).clip(lower=0)
    return d


def quarterly_table(d):
    q = (d.groupby(["Year", "Quarter"])
           .agg(天数=("T", "size"), 平均气温=("T", "mean"),
                HDD=("HDD", "sum"), CDD=("CDD", "sum")).reset_index())
    q["Idx"] = q["HDD"] + q["CDD"]
    return q


def weights_by_year(q):
    """每年 Idx 占比 = 度日季度权重。"""
    rows = []
    for y, sub in q.groupby("Year"):
        sub = sub.sort_values("Quarter")
        tot = sub["Idx"].sum()
        w = (sub["Idx"] / tot).values if tot > 0 else np.full(len(sub), np.nan)
        rows.append({"Year": y, **{f"Q{int(qq)}": round(float(ww), 4)
                                    for qq, ww in zip(sub["Quarter"], w)}})
    wdf = pd.DataFrame(rows).set_index("Year")
    wdf.loc["多年平均"] = wdf.mean(axis=0).round(4)
    return wdf


def main():
    print("=" * 60)
    print("大兴区气象季度因子分析（真实数据）")
    print("=" * 60)
    df, tcol = load_temps()
    print(f"气温列：{tcol}   总记录：{len(df)} 天   年份：{sorted(df['Year'].unique())}\n")

    # --- 数据完整性 ---
    print("【数据完整性】每年天数（闰年366/平年365为完整）")
    comp = df.groupby("Year").agg(天数=("T", "size"),
                                  起=("Date", "min"), 止=("Date", "max"))
    for y, r in comp.iterrows():
        full = 366 if (y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)) else 365
        flag = "✓完整" if r["天数"] >= full - 1 else f"⚠缺{full - r['天数']}天"
        print(f"  {y}: {int(r['天数'])} 天  ({r['起'].date()} ~ {r['止'].date()})  {flag}")
    print()

    # --- 主结果：基温 18/26 ---
    d = degree_days(df, 18, 26)
    q = quarterly_table(d)
    print("【分年×分季度 HDD/CDD】(基温 HDD=18℃, CDD=26℃)")
    print(q.to_string(index=False,
          formatters={"平均气温": "{:.1f}".format, "HDD": "{:.0f}".format,
                      "CDD": "{:.0f}".format, "Idx": "{:.0f}".format}))
    print()

    wdf = weights_by_year(q)
    print("【度日季度权重】(Idx=HDD+CDD 占比) —— 用于服务业/居民等气候敏感部门")
    print(wdf.to_string(formatters={c: "{:.2%}".format for c in wdf.columns}))
    print(f"\n  平台现有经验预设      : {[f'{w:.2%}' for w in PLATFORM_PRESET]}")
    real_avg = wdf.loc["多年平均"].values
    print(f"  真实多年平均(本文)    : {[f'{w:.2%}' for w in real_avg]}")
    diff = real_avg - np.array(PLATFORM_PRESET)
    print(f"  差异(真实-预设)       : {[f'{d:+.2%}' for d in diff]}")
    print(f"  → 最大偏差 {np.max(np.abs(diff)):.1%}，说明经验预设需用真实数据校正\n")

    # --- 基温敏感性 ---
    print("【基温敏感性】不同 HDD/CDD 基温下的多年平均季度权重")
    sens_rows = []
    for bh in [15, 16, 18]:
        for bc in [24, 26, 28]:
            dd = degree_days(df, bh, bc)
            qq = quarterly_table(dd)
            ww = weights_by_year(qq).loc["多年平均"].values
            sens_rows.append({"HDD基温": bh, "CDD基温": bc,
                              "Q1": ww[0], "Q2": ww[1], "Q3": ww[2], "Q4": ww[3]})
    sens = pd.DataFrame(sens_rows)
    print(sens.to_string(index=False,
          formatters={c: "{:.2%}".format for c in ["Q1", "Q2", "Q3", "Q4"]}))
    print()

    # --- 导出 ---
    with pd.ExcelWriter(OUT, engine="openpyxl") as w:
        comp.to_excel(w, sheet_name="数据完整性")
        q.to_excel(w, sheet_name="季度HDD_CDD", index=False)
        wdf.to_excel(w, sheet_name="度日季度权重")
        sens.to_excel(w, sheet_name="基温敏感性", index=False)
        pd.DataFrame({"季度": ["Q1", "Q2", "Q3", "Q4"],
                      "平台预设权重": PLATFORM_PRESET,
                      "真实多年平均权重": real_avg.round(4)}).to_excel(
            w, sheet_name="权重对比", index=False)
    print(f"✅ 全部结果已导出：{OUT}")
    print("   （含5个sheet：数据完整性/季度HDD_CDD/度日季度权重/基温敏感性/权重对比）")


if __name__ == "__main__":
    main()
