# -*- coding: utf-8 -*-
"""
季度碳排放/能耗分解方法验证实验  (论文 Section 7.2)
================================================================
对比三种把"年度总量"拆到"季度"的方法，证明气候驱动法的优越性：
  方法1  固定权重法 (Fixed)        —— 多年平均季度权重，逐年不变（基线/对照）
  方法2  度日权重法 (Degree-Day)   —— 每年用本年 HDD+CDD 占比做权重
  方法3  度日回归法 (Regression)   —— 季度能耗 ~ a·HDD + b·CDD + c，训练后预测

评价指标：RMSE、MAPE、R²（留出年外推）
结论逻辑：若部门能耗确为气候驱动，则方法2/3 在"冷暖年波动"上显著优于方法1，
          → 支撑论文创新点 C2「气候驱动的亚年度精细化」。

用法：
  · 直接运行 = 用合成数据演示（即跑即看，验证脚本逻辑）
  · 换真实数据：把 load_real_data() 里的两处文件路径填上即可
================================================================
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
import numpy as np
import pandas as pd

# ---- 度日基温（论文需做敏感性分析；此处用平台默认 18/26）----
BASE_HDD = 18.0
BASE_CDD = 26.0


# ====================================================================
# 1. 度日计算
# ====================================================================
def compute_degree_days(daily_df, temp_col="平均气温", date_col="Date"):
    """输入逐日气温表，输出 (Year,Quarter) 的 HDD、CDD 汇总。"""
    df = daily_df.copy()
    df[date_col] = pd.to_datetime(df[date_col])
    df["Year"] = df[date_col].dt.year
    df["Quarter"] = df[date_col].dt.quarter
    df["HDD"] = (BASE_HDD - df[temp_col]).clip(lower=0)
    df["CDD"] = (df[temp_col] - BASE_CDD).clip(lower=0)
    agg = df.groupby(["Year", "Quarter"]).agg(HDD=("HDD", "sum"),
                                              CDD=("CDD", "sum")).reset_index()
    agg["Idx"] = agg["HDD"] + agg["CDD"]
    return agg


# ====================================================================
# 2. 三种分解方法
# ====================================================================
def split_fixed(annual_total, weights):
    """方法1：固定权重。weights 为长度4、和为1的季度权重。"""
    w = np.array(weights, dtype=float)
    w = w / w.sum()
    return annual_total * w


def split_degree_day(annual_total, dd_year):
    """方法2：度日权重。dd_year 为该年4个季度的 (HDD+CDD) 数组。"""
    idx = np.array(dd_year, dtype=float)
    if idx.sum() <= 0:
        return np.full(4, annual_total / 4.0)
    return annual_total * idx / idx.sum()


def fit_regression(train_hdd, train_cdd, train_energy):
    """方法3：拟合 季度能耗 = a·HDD + b·CDD + c（最小二乘）。返回 (a,b,c,R²)。"""
    X = np.column_stack([train_hdd, train_cdd, np.ones_like(train_hdd)])
    coef, *_ = np.linalg.lstsq(X, train_energy, rcond=None)
    pred = X @ coef
    ss_res = np.sum((train_energy - pred) ** 2)
    ss_tot = np.sum((train_energy - train_energy.mean()) ** 2)
    r2 = 1 - ss_res / ss_tot if ss_tot > 0 else float("nan")
    return coef[0], coef[1], coef[2], r2


def predict_regression(coef, hdd, cdd, annual_total):
    """用回归系数预测季度能耗，并归一化到该年实际年总量（保证季度和=年总量）。"""
    a, b, c = coef
    raw = a * np.array(hdd) + b * np.array(cdd) + c
    raw = np.clip(raw, 0, None)
    if raw.sum() <= 0:
        return np.full(4, annual_total / 4.0)
    return annual_total * raw / raw.sum()


# ====================================================================
# 3. 评价指标
# ====================================================================
def metrics(true, pred):
    true = np.array(true, dtype=float)
    pred = np.array(pred, dtype=float)
    rmse = float(np.sqrt(np.mean((true - pred) ** 2)))
    mask = true != 0
    mape = float(np.mean(np.abs((true[mask] - pred[mask]) / true[mask])) * 100)
    return rmse, mape


# ====================================================================
# 4. 合成数据（演示用；真实研究请用 load_real_data 替换）
# ====================================================================
def make_synthetic(seed=42):
    """
    生成 2022-2025 北京式逐日气温 + 一个"气候驱动型部门"(如居民/服务业)的
    真实季度能耗（由度日决定 + 噪声）。冷暖年差异让固定权重法失效。
    """
    rng = np.random.default_rng(seed)
    years = [2022, 2023, 2024, 2025]
    # 各年冷暖偏移（模拟暖冬/冷冬），单位℃
    year_shift = {2022: 0.0, 2023: +1.5, 2024: -1.8, 2025: +0.8}
    rows = []
    for y in years:
        for doy in range(1, 366):
            date = pd.Timestamp(year=y, month=1, day=1) + pd.Timedelta(days=doy - 1)
            if date.year != y:
                continue
            # 季节正弦：年均12℃，振幅15℃，最低在1月
            base = 12 - 15 * np.cos(2 * np.pi * (doy - 15) / 365)
            temp = base + year_shift[y] + rng.normal(0, 2.5)
            rows.append({"Date": date, "平均气温": round(temp, 1)})
    daily = pd.DataFrame(rows)

    dd = compute_degree_days(daily)

    # "真实"季度能耗 = 基荷 + 气候敏感项(0.9·HDD + 0.6·CDD) + 噪声
    true_rows = []
    annual_totals = {}
    for y in years:
        sub = dd[dd["Year"] == y].sort_values("Quarter")
        q_energy = 800 + 0.9 * sub["HDD"].values + 0.6 * sub["CDD"].values
        q_energy = q_energy * (1 + rng.normal(0, 0.03, size=4))  # 3% 随机扰动
        annual_totals[y] = q_energy.sum()
        for q, e in zip(sub["Quarter"].values, q_energy):
            true_rows.append({"Year": y, "Quarter": int(q), "TrueEnergy": float(e)})
    true_df = pd.DataFrame(true_rows)
    return daily, dd, true_df, annual_totals


def load_real_data():
    """
    真实数据接口（论文用）：
      temp_path  : 逐日气温 Excel/CSV，列含 年/月/日 或 Date + 平均气温
      energy_path: 季度实测能耗(或碳排) Excel/CSV，列含 Year, Quarter, TrueEnergy
    返回 (daily, dd, true_df, annual_totals)。当前返回 None 表示用合成数据。
    """
    temp_path = None      # 例: r"d:\Desktop\大兴\64\日均温_2022_2025.xlsx"
    energy_path = None    # 例: r"d:\Desktop\大兴\64\季度能耗实测.xlsx"
    if not temp_path or not energy_path:
        return None
    daily = pd.read_excel(temp_path) if temp_path.endswith("x") else pd.read_csv(temp_path)
    if "年" in daily.columns:
        daily["Date"] = pd.to_datetime(daily[["年", "月", "日"]]
                                       .rename(columns={"年": "year", "月": "month", "日": "day"}))
    dd = compute_degree_days(daily)
    true_df = pd.read_excel(energy_path) if energy_path.endswith("x") else pd.read_csv(energy_path)
    annual_totals = true_df.groupby("Year")["TrueEnergy"].sum().to_dict()
    return daily, dd, true_df, annual_totals


# ====================================================================
# 5. 主实验：留一年外推对比
# ====================================================================
def run_experiment(daily, dd, true_df, annual_totals, test_year=2025):
    years = sorted(annual_totals.keys())
    train_years = [y for y in years if y != test_year]

    # 固定权重 = 训练年的"真实季度占比"多年平均
    train_shares = []
    for y in train_years:
        t = true_df[true_df["Year"] == y].sort_values("Quarter")["TrueEnergy"].values
        train_shares.append(t / t.sum())
    fixed_w = np.mean(train_shares, axis=0)

    # 回归在训练年上拟合
    tr = pd.merge(dd, true_df, on=["Year", "Quarter"])
    tr_train = tr[tr["Year"].isin(train_years)]
    coef = fit_regression(tr_train["HDD"].values, tr_train["CDD"].values,
                          tr_train["TrueEnergy"].values)
    reg_r2 = coef[3]
    coef = coef[:3]

    # 测试年真值与各方法预测
    test_true = true_df[true_df["Year"] == test_year].sort_values("Quarter")["TrueEnergy"].values
    test_dd = dd[dd["Year"] == test_year].sort_values("Quarter")
    A = annual_totals[test_year]

    pred_fixed = split_fixed(A, fixed_w)
    pred_dd = split_degree_day(A, (test_dd["HDD"] + test_dd["CDD"]).values)
    pred_reg = predict_regression(coef, test_dd["HDD"].values, test_dd["CDD"].values, A)

    results = {
        "固定权重法 (Fixed)":     (pred_fixed, *metrics(test_true, pred_fixed)),
        "度日权重法 (Degree-Day)": (pred_dd,    *metrics(test_true, pred_dd)),
        "度日回归法 (Regression)": (pred_reg,   *metrics(test_true, pred_reg)),
    }
    return test_true, results, fixed_w, coef, reg_r2, test_year


def main():
    real = load_real_data()
    if real is None:
        print("【数据】未配置真实数据，使用合成演示数据（北京式气温+气候驱动能耗）\n")
        daily, dd, true_df, annual_totals = make_synthetic()
    else:
        print("【数据】已载入真实数据\n")
        daily, dd, true_df, annual_totals = real

    test_true, results, fixed_w, coef, reg_r2, test_year = run_experiment(
        daily, dd, true_df, annual_totals)

    print(f"留出测试年 = {test_year}   （训练年用于定权重/拟合回归）")
    print(f"回归拟合优度 R² = {reg_r2:.4f}   系数 a(HDD)={coef[0]:.3f} b(CDD)={coef[1]:.3f} c={coef[2]:.1f}")
    print("固定权重(多年平均) =", np.round(fixed_w, 3), "\n")

    print("测试年真实季度值 =", np.round(test_true, 1))
    print("-" * 64)
    print(f"{'方法':<22}{'Q1':>8}{'Q2':>8}{'Q3':>8}{'Q4':>8}{'RMSE':>9}{'MAPE%':>8}")
    print("-" * 64)
    best = None
    for name, (pred, rmse, mape) in results.items():
        q = np.round(pred, 1)
        print(f"{name:<20}{q[0]:>8.1f}{q[1]:>8.1f}{q[2]:>8.1f}{q[3]:>8.1f}{rmse:>9.2f}{mape:>8.2f}")
        if best is None or rmse < best[1]:
            best = (name, rmse)
    print("-" * 64)
    print(f"\n>>> 最优方法：{best[0]}（RMSE 最低 = {best[1]:.2f}）")

    # 结论提示（对比"含基荷的度日回归"与固定权重；并指出纯度日权重的基荷陷阱）
    rmse_fixed = results["固定权重法 (Fixed)"][1]
    rmse_dd    = results["度日权重法 (Degree-Day)"][1]
    rmse_reg   = results["度日回归法 (Regression)"][1]
    print()
    if rmse_reg < rmse_fixed:
        imp = (rmse_fixed - rmse_reg) / rmse_fixed * 100
        print(f">>> 度日回归法相对固定权重法 RMSE 降低 {imp:.1f}% —— 支撑创新点 C2（能捕捉冷暖年波动）")
    else:
        print(">>> 本例回归法未明显优于固定权重（该部门或为弱气候驱动，论文需分部门讨论）")
    if rmse_dd > rmse_fixed:
        print(">>> ⚠ 重要发现：纯『度日权重法』因忽略【基荷】而严重失真（高估采暖/制冷季）。")
        print("    论文应采用含截距的『度日回归法』(基荷 + 气候敏感项)，")
        print("    并据此升级平台现有的纯度日权重实现（64.py 中 w_q=Σ(HDD+CDD)/Σ年 的写法）。")

    # 落盘，供论文作图/附表
    out = []
    for name, (pred, rmse, mape) in results.items():
        for q in range(4):
            out.append({"方法": name, "季度": f"Q{q+1}",
                        "预测值": round(float(pred[q]), 2),
                        "真实值": round(float(test_true[q]), 2),
                        "RMSE": round(rmse, 3), "MAPE%": round(mape, 3)})
    out_df = pd.DataFrame(out)
    csv_path = r"d:\Desktop\大兴\64\季度分解验证结果.csv"
    out_df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"\n结果已保存：{csv_path}（可直接用于论文附表/作图）")


if __name__ == "__main__":
    main()
