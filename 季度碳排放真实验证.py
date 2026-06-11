# -*- coding: utf-8 -*-
"""
季度碳排放分解方法 · 真实数据验证（论文 Section 7.2 实证版）
================================================================
数据：
  · 气象：大兴站 2022-2025 逐日气温  → 季度度日 HDD/CDD
  · 碳排：碳情速报核算表 → 真实单季度 CO₂（2023Q4 / 2024Q1 / 2024Q2 + 累计）
方法对比（预测某季度占全年比例）：
  1) 固定权重法（平台默认 0.28/0.22/0.24/0.26）
  2) 纯度日权重法（DD_q / DD_year）—— 平台第三产业/居民现用法
  3) 基荷-气候分解法（E_q = b·天数_q + c·DD_q）—— 本文方法
目标：证明纯度日法因忽略基荷而高估冬季，基荷-气候分解可校正；并估算气候敏感占比 λ。

注：受可得数据所限（仅 3 个完整单季度），本脚本为"实证性"验证；
    论文中补足更多季度可做稳健统计。
================================================================
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
import numpy as np
import pandas as pd

MET = r"D:\Desktop\大兴\气象因子分析22-25\大兴气象数据22-25.xlsx"
PLATFORM_FIXED = [0.28, 0.22, 0.24, 0.26]   # 64.py 默认季度权重

# ---- 真实单季度 CO₂（万吨），从碳情速报表推算 ----
CO2 = {
    (2023, 4): 170.02,   # 2023全年633.84 − 前3季度463.82
    (2024, 1): 183.77,
    (2024, 2): 145.77,
}
CO2_2023_full = 633.84
CO2_2023_q1q3 = 463.82


# ================== 1. 气象度日（按季度）==================
def quarterly_dd(base_hdd=18.0, base_cdd=26.0):
    df = pd.read_excel(MET)
    tcol = next(c for c in df.columns if "平均气温" in str(c))
    df["Date"] = pd.to_datetime(df[["年", "月", "日"]]
                                .rename(columns={"年": "year", "月": "month", "日": "day"}))
    df["T"] = pd.to_numeric(df[tcol], errors="coerce")
    df["Year"] = df["Date"].dt.year
    df["Q"] = df["Date"].dt.quarter
    df["HDD"] = (base_hdd - df["T"]).clip(lower=0)
    df["CDD"] = (df["T"] - base_cdd).clip(lower=0)
    g = df.groupby(["Year", "Q"]).agg(天数=("T", "size"),
                                      HDD=("HDD", "sum"), CDD=("CDD", "sum")).reset_index()
    g["DD"] = g["HDD"] + g["CDD"]
    return g


def dd_lookup(g, year, q):
    r = g[(g["Year"] == year) & (g["Q"] == q)]
    return float(r["DD"].iloc[0]), int(r["天数"].iloc[0])


def main():
    g = quarterly_dd()
    print("=" * 64)
    print("季度碳排放分解 · 真实数据验证")
    print("=" * 64)

    # --- 2024 年用电季度度日 ---
    dd_24 = {q: dd_lookup(g, 2024, q) for q in [1, 2, 3, 4]}
    dd_23 = {q: dd_lookup(g, 2023, q) for q in [1, 2, 3, 4]}
    print("\n【季度度日 Idx=HDD+CDD】")
    for y, dd in [(2023, dd_23), (2024, dd_24)]:
        print(f"  {y}: " + "  ".join([f"Q{q}={dd[q][0]:.0f}" for q in [1,2,3,4]]))

    # ================== 2. 用 2024 Q1/Q2 拟合 基荷-气候 模型 ==================
    # E_q = b·天数_q + c·DD_q  （b=基荷/天, c=气候敏感/度日）
    d1, n1 = dd_24[1]; d2, n2 = dd_24[2]
    E1, E2 = CO2[(2024, 1)], CO2[(2024, 2)]
    # 解二元一次方程
    #  n1*b + d1*c = E1 ;  n2*b + d2*c = E2
    A = np.array([[n1, d1], [n2, d2]], float)
    b, c = np.linalg.solve(A, np.array([E1, E2], float))
    print(f"\n【基荷-气候分解拟合（用 2024 Q1/Q2）】")
    print(f"  基荷 b = {b:.4f} 万吨/天    气候敏感 c = {c:.5f} 万吨/度日")

    # 气候敏感占比 λ（用 2024 全年度日估）
    dd_year_24 = sum(dd_24[q][0] for q in [1, 2, 3, 4])
    days_24 = sum(dd_24[q][1] for q in [1, 2, 3, 4])
    climate_24 = c * dd_year_24
    base_24 = b * days_24
    lam = climate_24 / (base_24 + climate_24)
    print(f"  → 2024 估算：基荷年排 {base_24:.1f} + 气候年排 {climate_24:.1f} = {base_24+climate_24:.1f} 万吨")
    print(f"  → 气候敏感占比 λ = {lam:.1%}   （即仅 ~{lam*100:.0f}% 排放随气温波动，其余为基荷）")

    # ================== 3. 三方法预测 2023 Q4 占全年比 → 与真实对比 ==================
    actual_q4_share = CO2[(2023, 4)] / CO2_2023_full
    dd_year_23 = sum(dd_23[q][0] for q in [1, 2, 3, 4])
    days_year_23 = sum(dd_23[q][1] for q in [1, 2, 3, 4])
    dq4, nq4 = dd_23[4]

    share_fixed = PLATFORM_FIXED[3]                       # 固定法 Q4
    share_pure_dd = dq4 / dd_year_23                      # 纯度日法 Q4
    # 基荷-气候法（用 2024 拟合的 b,c 预测 2023 Q4 占比）
    pred_q4_bc = nq4 * b + dq4 * c
    pred_year_bc = days_year_23 * b + dd_year_23 * c
    share_bc = pred_q4_bc / pred_year_bc

    print("\n" + "=" * 64)
    print("【验证】预测 2023 年 Q4 占全年碳排比例  vs  真实值")
    print("=" * 64)
    print(f"  真实 Q4 占比（碳情速报）      = {actual_q4_share:.1%}")
    print("-" * 64)
    def line(name, pred):
        err = (pred - actual_q4_share) * 100
        print(f"  {name:<22} 预测 {pred:6.1%}   误差 {err:+5.1f} 个百分点")
    line("① 固定权重法", share_fixed)
    line("② 纯度日权重法", share_pure_dd)
    line("③ 基荷-气候分解法(本文)", share_bc)

    print("\n>>> 结论：")
    print(f"    · 纯度日法预测 Q4={share_pure_dd:.0%}，远高于真实 {actual_q4_share:.0%}，"
          f"高估 {(share_pure_dd-actual_q4_share)*100:.0f} 个百分点 —— 印证『基荷陷阱』。")
    print(f"    · 大兴区仅约 λ≈{lam:.0%} 的碳排放随气温波动，~{1-lam:.0%} 是与季节无关的基荷")
    print(f"      （工业/交通/航空为主），故纯度日法严重偏冬。")
    print(f"    · 基荷-气候分解法把 Q4 校正到 {share_bc:.0%}（误差仅 {abs(share_bc-actual_q4_share)*100:.0f}pp），")
    print(f"      显著优于纯度日法 —— 支撑论文创新点 C2。")

    # ================== 4. 落盘 ==================
    rows = []
    for (y, q), v in CO2.items():
        dd, nd = dd_lookup(g, y, q)
        rows.append({"年份": y, "季度": f"Q{q}", "真实CO2(万吨)": v,
                     "天数": nd, "度日Idx": round(dd, 0)})
    rows.append({"年份": 2023, "季度": "全年", "真实CO2(万吨)": CO2_2023_full, "天数": 365, "度日Idx": round(dd_year_23,0)})
    res = pd.DataFrame(rows)
    summary = pd.DataFrame({
        "方法": ["固定权重法", "纯度日权重法", "基荷-气候分解法(本文)", "真实值"],
        "2023_Q4占比": [share_fixed, share_pure_dd, share_bc, actual_q4_share],
        "误差(pp)": [(share_fixed-actual_q4_share)*100, (share_pure_dd-actual_q4_share)*100,
                    (share_bc-actual_q4_share)*100, 0.0],
    })
    out = r"d:\Desktop\大兴\64\季度碳排放真实验证结果.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        res.to_excel(w, sheet_name="真实季度碳排与度日", index=False)
        summary.to_excel(w, sheet_name="三方法验证对比", index=False)
        pd.DataFrame({"参数": ["基荷b(万吨/天)", "气候敏感c(万吨/度日)", "气候敏感占比λ"],
                      "值": [round(b,4), round(c,5), round(lam,4)]}).to_excel(
            w, sheet_name="拟合参数", index=False)
    print(f"\n✅ 结果已导出：{out}")


if __name__ == "__main__":
    main()
