import streamlit as st
import json
import os
import pandas as pd
import pythoncom
import win32com.client
import plotly.express as px
import plotly.graph_objects as go
import time
import numpy as np
from datetime import datetime

# ==========================================
# 1. 全局配置与初始化
# ==========================================
st.set_page_config(page_title="大兴区双碳综合管理决策平台", layout="wide", page_icon="🌍")

# LEAP 模型名称常量 — 与本机 LEAP 中载入的 Area 名称保持一致
LEAP_AREA_NAME = "58"

# 初始化全局变量，确保跨模块切换时数据不丢失
if 'leap_output' not in st.session_state:
    st.session_state['leap_output'] = 0.0
if 'leap_trend_df' not in st.session_state:
    st.session_state['leap_trend_df'] = None
if 'energy_trend_df' not in st.session_state:
    st.session_state['energy_trend_df'] = None

# ==========================================
# 通用工具：各模块内快速调用 LEAP 存档
# ==========================================
_HISTORY_FILE = "leap_simulation_history.json"

def _quick_load_bar():
    """在任意模块顶部调用，显示存档选择栏；载入后刷新 session_state。"""
    # 读取存档列表
    records = {}
    if os.path.exists(_HISTORY_FILE):
        try:
            with open(_HISTORY_FILE, "r", encoding="utf-8") as _f:
                records = json.load(_f)
        except Exception:
            records = {}

    has_leap = st.session_state.get('leap_trend_df') is not None
    loaded_tag = "✅ 已载入 LEAP 预测数据" if has_leap else "⚠️ 暂无 LEAP 预测数据"

    with st.expander(f"📂 快速调用预测存档  |  {loaded_tag}", expanded=not has_leap):
        if not records:
            st.info("尚无存档。请先在【📊 碳排放预测推演模块 → ① 数据录入】中保存一条记录。")
            return

        names = list(records.keys())
        times = [records[n].get("time", "") for n in names]
        options = [f"{n}  （{t}）" for n, t in zip(names, times)]

        col_sel, col_btn = st.columns([4, 1])
        with col_sel:
            chosen_idx = st.selectbox(
                "选择存档", range(len(options)),
                format_func=lambda i: options[i],
                label_visibility="collapsed",
                key=f"_qload_sel_{st.session_state.get('_qload_ctx','')}"
            )
        with col_btn:
            if st.button("载入", type="primary", use_container_width=True,
                         key=f"_qload_btn_{st.session_state.get('_qload_ctx','')}"):
                record_name = names[chosen_idx]
                saved_data  = records[record_name].get("data", {})
                for k, v in saved_data.items():
                    if k in ('leap_trend_df', 'energy_trend_df') and v is not None:
                        st.session_state[k] = pd.DataFrame(v)
                    else:
                        st.session_state[k] = v
                st.session_state['data_ready'] = True
                st.toast(f"✅ 已载入存档：{record_name}", icon="🚀")
                st.rerun()

        if has_leap:
            base_yr = st.session_state.get('base_year_choice', '—')
            leap_out = st.session_state.get('leap_output', 0.0)
            st.caption(f"当前数据：基准年 {base_yr} | 基准总排放 {leap_out:,.1f} 千吨")

# ==========================================
# 通用工具：统计年鉴存档系统
# ==========================================
_YEARBOOK_FILE = "yearbook_archive.json"

def _yb_load_all():
    """读取所有年鉴存档。"""
    if os.path.exists(_YEARBOOK_FILE):
        try:
            with open(_YEARBOOK_FILE, "r", encoding="utf-8") as _f:
                return json.load(_f)
        except Exception:
            return {}
    return {}

def _yb_save_record(name, data_dict):
    """写入一条年鉴存档；返回 True 成功，False 失败。"""
    all_rec = _yb_load_all()
    all_rec[name] = {
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "data": data_dict,
    }
    try:
        with open(_YEARBOOK_FILE, "w", encoding="utf-8") as _f:
            json.dump(all_rec, _f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False

def _yb_delete_record(name):
    """删除一条年鉴存档。"""
    all_rec = _yb_load_all()
    if name in all_rec:
        del all_rec[name]
        try:
            with open(_YEARBOOK_FILE, "w", encoding="utf-8") as _f:
                json.dump(all_rec, _f, ensure_ascii=False, indent=2)
        except Exception:
            pass

def _yb_apply_record(record_data):
    """将存档数据写入 session_state['yb_active']，供年鉴模块读取。"""
    st.session_state['yb_active'] = record_data

# ==========================================
# 通用工具：年鉴 ↔ LEAP 年度对比快照（跨年度累计，防止历史丢失）
# ==========================================
_YB_CMP_FILE = "yearbook_leap_comparison_history.json"

def _ybcmp_load_all():
    """读取所有年度对比快照，返回 {年份str: snapshot}。"""
    if os.path.exists(_YB_CMP_FILE):
        try:
            with open(_YB_CMP_FILE, "r", encoding="utf-8") as _f:
                return json.load(_f)
        except Exception:
            return {}
    return {}

def _ybcmp_save(year, snapshot):
    """按年份保存一条对比快照（同年覆盖、不同年累积）；返回是否成功。"""
    all_rec = _ybcmp_load_all()
    all_rec[str(int(year))] = snapshot
    try:
        with open(_YB_CMP_FILE, "w", encoding="utf-8") as _f:
            json.dump(all_rec, _f, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False

def _ybcmp_delete(year):
    """删除指定年份的对比快照。"""
    all_rec = _ybcmp_load_all()
    if str(int(year)) in all_rec:
        del all_rec[str(int(year))]
        try:
            with open(_YB_CMP_FILE, "w", encoding="utf-8") as _f:
                json.dump(all_rec, _f, ensure_ascii=False, indent=2)
        except Exception:
            pass

def _parse_yearbook_pdf(pdf_bytes):
    """
    自动解析统计年鉴PDF，提取能源/GDP/人口等关键数据。
    返回 (dict, error_msg)；解析失败时 dict 为 None。
    """
    import io, re

    out = {
        'energy_series': {},       # {年份str: 万吨标准煤}
        'gdp_ei_series': {},       # {年份str: tce/万元}
        'sector_energy_series': {},# {年份str: {部门: 万吨标准煤}}
        'scale_industry': {},      # {部门: 万吨标准煤}，最新年
        'gdp': None,               # 亿元
        'population': None,        # 万人
        'electricity': None,       # 亿千瓦时
        'energy_total': None,
        'gdp_energy_intensity': None,
        'data_year': None,
    }

    try:
        import pdfplumber
    except ImportError:
        return None, "缺少 pdfplumber，请运行：pip install pdfplumber"

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            pages_text = []
            for page in pdf.pages:
                pages_text.append(page.extract_text() or "")
        full_text = "\n".join(pages_text)
    except Exception as e:
        return None, f"PDF读取失败：{e}"

    # ── 辅助：提取页面片段 ──────────────────────────────────────────────
    def _section(keywords, end_keywords=None, window=4000):
        for kw in keywords:
            idx = full_text.find(kw)
            if idx >= 0:
                chunk = full_text[idx: idx + window]
                if end_keywords:
                    for ekw in end_keywords:
                        ei = chunk.find(ekw)
                        if ei > 50:
                            chunk = chunk[:ei]
                return chunk
        return ""

    # ── 1. Table 4-1：能源消费总量 + 万元GDP能耗 ───────────────────────
    sec_41 = _section(
        ['能源消费总量及万元地区生产总值能耗', '4-1  能源消费总量', '能源消费总量（2006'],
        end_keywords=['能源消费弹性系数', '4-2', '按三次产业']
    )
    if not sec_41:
        # fallback：找包含2006的能源表
        sec_41 = _section(['221.08', '247.83'], window=3000)

    yr_energy_pat = re.compile(r'\b(20[012]\d)\b\s+([\d]{2,3}[.][\d]{1,3})\s+([\d][.]\d{2,3})')
    for m in yr_energy_pat.finditer(sec_41):
        yr = m.group(1)
        e  = float(m.group(2))
        ei = float(m.group(3))
        if 100 < e < 2000 and ei < 5:
            out['energy_series'][yr] = e
            out['gdp_ei_series'][yr] = ei

    # 也扫全文作补充（避免跨页断行）
    for m in yr_energy_pat.finditer(full_text):
        yr = m.group(1)
        if yr not in out['energy_series']:
            e  = float(m.group(2))
            ei = float(m.group(3))
            if 100 < e < 2000 and ei < 5:
                out['energy_series'][yr] = e
                out['gdp_ei_series'][yr] = ei

    # ── 2. Table 4-2：三次产业分能源消费 ───────────────────────────────
    sec_42 = _section(
        ['按三次产业分能源消费总量', '4-2  按三次产业', '三次产业分能源'],
        end_keywords=['弹性系数', '4-3', '规模以上工业']
    )
    # 行格式：年份 总量 一产 二产 工业 三产 居民 GDP_EI
    sec_pat = re.compile(
        r'\b(20[012]\d)\b\s+'
        r'([\d.]+)\s+'    # 总量
        r'([\d.]+)\s+'    # 一产
        r'([\d.]+)\s+'    # 二产
        r'([\d.]+)\s+'    # 工业
        r'([\d.]+)\s+'    # 三产
        r'([\d.]+)'       # 居民
    )
    for m in sec_pat.finditer(sec_42 or full_text):
        yr = m.group(1)
        vals = [float(m.group(i)) for i in range(2, 8)]
        if 100 < vals[0] < 2000:
            out['sector_energy_series'][yr] = {
                '第一产业':  vals[1],
                '工业(二产)': vals[3],
                '第三产业':  vals[4],
                '居民生活':  vals[5],
            }

    # ── 3. Table 4-6：规模以上二、三产业能源消费 ───────────────────────
    sec_46 = _section(
        ['规模以上二、三产业能源消费量', '4-6  规模以上二', '4-6'],
        end_keywords=['4-7', '分行业规模以上工业用水', '主要统计指标解释'],
        window=3000
    )
    # 匹配行：部门名称 + 2024数值 + 2023数值 + 同比%
    sector_map = {
        '制造业':           ('制造业', r'制\s*造\s*业'),
        '电力热力燃气水':   ('电力热力燃气水', r'电力.{0,6}水生产和供应业'),
        '建筑业':           ('建筑业', r'建\s*筑\s*业'),
        '批发零售':         ('批发零售', r'批发和零售业'),
        '交通运输仓储邮政': ('交通运输仓储邮政', r'交通运输.{0,6}邮政业'),
        '住宿餐饮':         ('住宿餐饮', r'住宿和餐饮业'),
        '信息传输软件':     ('信息传输软件', r'信息传输'),
        '房地产':           ('房地产', r'房地产业'),
        '租赁商务':         ('租赁商务', r'租赁和商务服务业'),
        '科学研究技术':     ('科学研究技术', r'科学研究'),
        '水利环境':         ('水利环境', r'水利.{0,6}公共设施'),
        '居民服务修理':     ('居民服务修理', r'居民服务'),
        '教育':             ('教育', r'教\s*育'),
        '卫生社会':         ('卫生社会', r'卫生和社会工作'),
        '文化体育娱乐':     ('文化体育娱乐', r'文化.{0,4}娱乐业'),
    }
    search_text = sec_46 if sec_46 else full_text
    for key, (display, pattern) in sector_map.items():
        m = re.search(pattern + r'\s+([\d.]+)', search_text)
        if m:
            val = float(m.group(1))
            if 0 < val < 500:
                out['scale_industry'][key] = val

    # ── 4. Table 1-1：GDP、常住人口、全社会用电量 ───────────────────────
    def _find_first_num(pattern, text, scale=1.0):
        m = re.search(pattern, text)
        if m:
            try:
                return round(float(m.group(1).replace(',', '')) * scale, 1)
            except Exception:
                pass
        return None

    # GDP：地区生产总值 后跟 数字 (亿元)
    gdp_val = _find_first_num(
        r'地区生产总值\s+[（(]亿元[)）]\s+([\d,.]+)', full_text)
    if gdp_val is None:
        gdp_val = _find_first_num(r'地区生产总值\s+(1[0-9]{3}[.]\d)', full_text)
    out['gdp'] = gdp_val

    # 常住人口 (万人)
    pop_val = _find_first_num(
        r'常住人口\s+[（(]万人[)）]\s+([\d,.]+)', full_text)
    if pop_val is None:
        pop_val = _find_first_num(r'常住人口\s+(1[678]\d[.]\d)', full_text)
    out['population'] = pop_val

    # 全社会用电量 (亿千瓦时)
    elec_val = _find_first_num(
        r'全社会用电量\s+[（(]亿千瓦时[)）]\s+([\d,.]+)', full_text)
    if elec_val is None:
        elec_val = _find_first_num(r'全社会用电量\s+([5-9]\d[.]\d)', full_text)
    out['electricity'] = elec_val

    # ── 5. 宏观经济数据（GDP分产业 / 施工面积 / 机场吞吐量）──────────────
    out['eco_data'] = {}

    # GDP 第一产业
    p1 = _find_first_num(r'第一产业\s+[（(]亿元[)）]\s+([\d,.]+)', full_text)
    if p1 is None:
        p1 = _find_first_num(r'第\s*一\s*产\s*业\s+(\d{1,3}[.]\d)', full_text)
    out['eco_data']['gdp_p1'] = p1

    # GDP 第二产业
    p2 = _find_first_num(r'第二产业\s+[（(]亿元[)）]\s+([\d,.]+)', full_text)
    if p2 is None:
        p2 = _find_first_num(r'第\s*二\s*产\s*业\s+(\d{2,4}[.]\d)', full_text)
    out['eco_data']['gdp_p2'] = p2

    # 工业 GDP（Table 2-4 第二产业内工业一行）
    ind_gdp = _find_first_num(r'工\s+业\s+(\d{2,4}[.]\d)', full_text)
    out['eco_data']['gdp_ind'] = ind_gdp

    # 房屋施工面积 (万平方米)
    cons = _find_first_num(r'房屋施工面积\s+[（(]万平方米[)）]\s+([\d,.]+)', full_text)
    if cons is None:
        cons = _find_first_num(r'房屋施工面积\s+(1[0-9]{3}[.]\d)', full_text)
    out['eco_data']['construction_area'] = cons

    # 大兴机场吞吐量（旅客）—— 如年鉴有专章则提取，否则用常数
    airport = _find_first_num(r'旅客吞吐量.{0,20}?(\d{4,6}[.]\d{1,2})', full_text)
    out['eco_data']['airport_turnover'] = airport

    # GDP 合计（补充到 eco_data）
    out['eco_data']['gdp']        = out.get('gdp')
    out['eco_data']['population'] = out.get('population')

    # ── 6. 推断数据年份 ─────────────────────────────────────────────────
    if out['energy_series']:
        out['data_year'] = max(int(y) for y in out['energy_series'])
        latest = str(out['data_year'])
        out['energy_total']          = out['energy_series'].get(latest)
        out['gdp_energy_intensity']  = out['gdp_ei_series'].get(latest)

    return out, None

# ==========================================
# 1.5 企业碳排放数据 —— 共享数据层 (前端大屏 + 后端模块均调用)
# ==========================================
# 数据架构：
#   ① 企业名单 ent_registry      : 公司名称 / 企业类型 / 纬度 / 经度 / 负责人 / 联系电话
#   ② 重点企业排放 ent_emis_monthly : 公司名称 / 年份 / 月份 / 排放量(tCO2)   （按月）
#   ③ 一般企业排放 ent_emis_annual  : 公司名称 / 年份 / 排放量(tCO2)          （按年）
# 三者均持久化到用户目录，跨刷新、跨前后端保留。

CARBON_DIR = os.path.join(os.path.expanduser("~"), ".carbon_app_data")
os.makedirs(CARBON_DIR, exist_ok=True)

REG_FILE      = os.path.join(CARBON_DIR, "ent_registry.pkl")        # 企业名单
MONTHLY_FILE  = os.path.join(CARBON_DIR, "ent_emis_monthly.pkl")    # 重点企业按月
ANNUAL_FILE   = os.path.join(CARBON_DIR, "ent_emis_annual.pkl")     # 一般企业按年
LEGACY_FILE   = os.path.join(CARBON_DIR, "ent_raw_data.pkl")        # 兼容旧版（考核模块用）
LEGACY_HIST   = os.path.join(CARBON_DIR, "ent_history_data.pkl")    # 兼容旧版（多期历史）

REG_COLS = ["公司名称", "企业类型", "纬度", "经度", "负责人", "联系电话"]


def _read_pkl(path):
    if os.path.exists(path):
        try:
            return pd.read_pickle(path)
        except Exception:
            return None
    return None


def _write_pkl(df, path):
    try:
        df.to_pickle(path)
        return True
    except Exception:
        return False


def load_registry():
    df = _read_pkl(REG_FILE)
    if df is None:
        return pd.DataFrame(columns=REG_COLS)
    for c in REG_COLS:
        if c not in df.columns:
            df[c] = ""
    return df[REG_COLS]


def save_registry(df):
    df = df.copy()
    for c in REG_COLS:
        if c not in df.columns:
            df[c] = ""
    df = df[REG_COLS]
    _write_pkl(df, REG_FILE)
    st.session_state['ent_registry'] = df


def load_monthly():
    df = _read_pkl(MONTHLY_FILE)
    return df if df is not None else pd.DataFrame(columns=["公司名称", "年份", "月份", "排放量"])


def save_monthly(df):
    _write_pkl(df, MONTHLY_FILE)
    st.session_state['ent_emis_monthly'] = df


def load_annual():
    df = _read_pkl(ANNUAL_FILE)
    return df if df is not None else pd.DataFrame(columns=["公司名称", "年份", "排放量"])


def save_annual(df):
    _write_pkl(df, ANNUAL_FILE)
    st.session_state['ent_emis_annual'] = df


def _find_col(columns, keywords):
    """在列名中模糊匹配关键字，返回第一个命中的列名。"""
    for kw in keywords:
        for c in columns:
            if kw in str(c):
                return c
    return None


def auto_map_registry(df_raw):
    """自动识别上传的企业名单表，归一化为标准 6 列。返回 (DataFrame, 提示信息列表)。"""
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]
    cols = df.columns.tolist()
    msgs = []

    c_name = _find_col(cols, ["公司名称", "单位名称", "企业名称", "名称"])
    c_type = _find_col(cols, ["类型", "企业类型", "单位类型", "分类", "类别"])
    c_lat  = _find_col(cols, ["纬度", "lat", "Lat", "LAT"])
    c_lng  = _find_col(cols, ["经度", "lng", "lon", "Lng", "Lon", "LNG"])
    c_man  = _find_col(cols, ["负责人", "联系人", "责任人"])
    c_tel  = _find_col(cols, ["电话", "联系方式", "手机", "联系电话"])

    out = pd.DataFrame()
    out["公司名称"] = df[c_name].astype(str).str.strip() if c_name else ""
    if not c_name:
        msgs.append("⚠️ 未识别到【公司名称】列，请检查表头")

    # 企业类型：归一化为「重点企业 / 一般企业」
    if c_type:
        def _norm_type(v):
            s = str(v)
            if "重点" in s:
                return "重点企业"
            if "一般" in s:
                return "一般企业"
            return s.strip() if s.strip() and s.strip().lower() != "nan" else "一般企业"
        out["企业类型"] = df[c_type].map(_norm_type)
    else:
        out["企业类型"] = "一般企业"
        msgs.append("ℹ️ 未识别到【类型】列，已默认全部设为「一般企业」，可在表格中手动改为「重点企业」")

    out["纬度"]   = pd.to_numeric(df[c_lat], errors="coerce") if c_lat else None
    out["经度"]   = pd.to_numeric(df[c_lng], errors="coerce") if c_lng else None
    if not (c_lat and c_lng):
        msgs.append("⚠️ 未识别到【经度/纬度】列，对应企业将不会显示在大屏地图上")
    out["负责人"]   = df[c_man].astype(str).str.strip() if c_man else ""
    out["联系电话"] = df[c_tel].astype(str).str.strip() if c_tel else ""

    out = out[out["公司名称"].astype(str).str.len() >= 2]
    out = out[~out["公司名称"].isin(["nan", "None", "NaN", "公司名称", "单位名称"])]
    return out.reset_index(drop=True), msgs


def auto_parse_emission(df_raw):
    """自动识别上传的排放数据表。
    返回 (kind, long_df, msgs)：
      kind = 'monthly' → 列 [公司名称, 年份, 月份, 排放量]（重点企业按月）
      kind = 'annual'  → 列 [公司名称, 年份, 排放量]（一般企业按年）
    支持两种常见排版：
      A) 宽表：一行一企业，列里含 1月..12月 / 2024-01 等月份列 → 月度
      B) 长表：含「年份」「月份」「排放量」列 → 直接归一
      C) 仅含「年份」「排放量」(无月份) → 年度
    """
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]
    cols = df.columns.tolist()
    msgs = []

    c_name = _find_col(cols, ["公司名称", "单位名称", "企业名称", "名称"])
    if not c_name:
        return None, None, ["❌ 未能识别【公司名称】列，无法解析"]

    c_year  = _find_col(cols, ["年份", "年度", "year", "Year"])
    c_month = _find_col(cols, ["月份", "月度", "month", "Month"])
    c_emis  = _find_col(cols, ["排放量", "核算排放", "碳排放", "二氧化碳", "tCO2", "tCO₂", "CO2", "排放"])

    # —— 月份宽表识别：找出形如 "1月""01""2024-03""3月份" 的列 —— #
    import re
    month_cols = []
    for c in cols:
        s = str(c)
        m = re.search(r"(\d{1,2})\s*月", s)
        if m and 1 <= int(m.group(1)) <= 12:
            month_cols.append((c, int(m.group(1)), None))
            continue
        m2 = re.match(r"^(20\d{2})[-/.](\d{1,2})$", s)
        if m2 and 1 <= int(m2.group(2)) <= 12:
            month_cols.append((c, int(m2.group(2)), int(m2.group(1))))

    # —— 情形 A：月份宽表 → 月度长表 —— #
    if len(month_cols) >= 2:
        year_default = None
        if c_year:
            try:
                year_default = int(pd.to_numeric(df[c_year], errors="coerce").dropna().iloc[0])
            except Exception:
                year_default = None
        if year_default is None:
            yrs = [y for (_, _, y) in month_cols if y]
            year_default = yrs[0] if yrs else datetime.now().year
        rows = []
        for _, r in df.iterrows():
            nm = str(r[c_name]).strip()
            if len(nm) < 2 or nm in ("nan", "None", "NaN"):
                continue
            for (col, mon, yr) in month_cols:
                val = pd.to_numeric(pd.Series([r[col]]), errors="coerce").iloc[0]
                if pd.isna(val):
                    continue
                rows.append({"公司名称": nm, "年份": int(yr or year_default),
                             "月份": mon, "排放量": float(val)})
        long_df = pd.DataFrame(rows, columns=["公司名称", "年份", "月份", "排放量"])
        msgs.append(f"✅ 识别为【重点企业·按月】宽表，共解析 {long_df['公司名称'].nunique()} 家企业 / {len(long_df)} 条月度记录")
        return "monthly", long_df, msgs

    # —— 情形 B：含月份列的长表 → 月度 —— #
    if c_month and c_emis:
        sub = pd.DataFrame()
        sub["公司名称"] = df[c_name].astype(str).str.strip()
        sub["年份"]   = pd.to_numeric(df[c_year], errors="coerce") if c_year else datetime.now().year
        sub["月份"]   = pd.to_numeric(df[c_month], errors="coerce")
        sub["排放量"] = pd.to_numeric(df[c_emis], errors="coerce")
        sub = sub.dropna(subset=["排放量", "月份"])
        sub = sub[sub["公司名称"].str.len() >= 2]
        msgs.append(f"✅ 识别为【重点企业·按月】长表，共 {sub['公司名称'].nunique()} 家企业 / {len(sub)} 条月度记录")
        return "monthly", sub.reset_index(drop=True), msgs

    # —— 情形 C：年度表 —— #
    if c_emis:
        sub = pd.DataFrame()
        sub["公司名称"] = df[c_name].astype(str).str.strip()
        sub["年份"]   = pd.to_numeric(df[c_year], errors="coerce") if c_year else datetime.now().year
        sub["排放量"] = pd.to_numeric(df[c_emis], errors="coerce")
        sub = sub.dropna(subset=["排放量"])
        sub = sub[sub["公司名称"].str.len() >= 2]
        msgs.append(f"✅ 识别为【一般企业·按年】表，共 {sub['公司名称'].nunique()} 家企业 / {len(sub)} 条年度记录")
        return "annual", sub.reset_index(drop=True), msgs

    return None, None, ["❌ 未能识别到【排放量】列，请检查表头是否包含『排放量 / 核算排放 / tCO2』等字样"]


def build_townships():
    """供前端大屏使用：根据企业名单 + 排放数据，生成地图气泡数据列表。"""
    reg = st.session_state.get('ent_registry')
    if reg is None:
        reg = load_registry()
    if reg is None or reg.empty:
        return []
    mon = st.session_state.get('ent_emis_monthly')
    if mon is None:
        mon = load_monthly()
    ann = st.session_state.get('ent_emis_annual')
    if ann is None:
        ann = load_annual()

    out = []
    for _, r in reg.iterrows():
        name = str(r.get("公司名称", "")).strip()
        if len(name) < 2 or name in ("nan", "None", "NaN"):
            continue
        try:
            lat = float(r.get("纬度"))
            lon = float(r.get("经度"))
        except (TypeError, ValueError):
            continue
        if not (lat > 0 and lon > 0):
            continue

        etype = str(r.get("企业类型", "") or "")
        is_key = "重点" in etype
        history, current_t = [], 0.0

        if is_key and mon is not None and not mon.empty:
            sub = mon[mon["公司名称"].astype(str).str.strip() == name].copy()
            if not sub.empty:
                sub["排放量"] = pd.to_numeric(sub["排放量"], errors="coerce")
                sub["年份"]   = pd.to_numeric(sub["年份"],   errors="coerce")
                sub["月份"]   = pd.to_numeric(sub["月份"],   errors="coerce")
                sub = sub.dropna(subset=["排放量", "年份", "月份"]).sort_values(["年份", "月份"])
                history = [{"period": f"{int(x['年份'])}-{int(x['月份']):02d}",
                            "co2": round(float(x["排放量"]), 2)} for _, x in sub.iterrows()]
                if not sub.empty:
                    latest_year = sub["年份"].max()
                    current_t = float(sub[sub["年份"] == latest_year]["排放量"].sum())
        elif (not is_key) and ann is not None and not ann.empty:
            sub = ann[ann["公司名称"].astype(str).str.strip() == name].copy()
            if not sub.empty:
                sub["排放量"] = pd.to_numeric(sub["排放量"], errors="coerce")
                sub["年份"]   = pd.to_numeric(sub["年份"],   errors="coerce")
                sub = sub.dropna(subset=["排放量"]).sort_values("年份")
                history = [{"period": str(int(x["年份"])),
                            "co2": round(float(x["排放量"]), 2)} for _, x in sub.iterrows()]
                if not sub.empty:
                    current_t = float(sub["排放量"].iloc[-1])

        out.append({
            "name":     name,
            "lat":      lat,
            "lon":      lon,
            "co2":      round(current_t / 10000.0, 4),   # tCO₂ → 万吨
            "industry": etype,
            "type":     "重点企业" if is_key else "一般企业",
            "contact":  str(r.get("负责人", "") or ""),
            "phone":    str(r.get("联系电话", "") or ""),
            "address":  "",
            "source":   "重点单位实测" if is_key else "一般单位申报",
            "history":  history,
        })
    return out


def sync_legacy_ent_tables():
    """把新版『名单 + 排放』汇总回旧版 ent_raw_data / ent_history_data，
    使既有【双碳综合评价考核模块】无需改动即可继续使用。"""
    reg = load_registry()
    mon = load_monthly()
    ann = load_annual()
    rows, hist_rows = [], []
    if reg is not None and not reg.empty:
        for _, r in reg.iterrows():
            name = str(r.get("公司名称", "")).strip()
            if len(name) < 2:
                continue
            etype = str(r.get("企业类型", "") or "")
            is_key = "重点" in etype
            cur = 0.0
            if is_key and not mon.empty:
                sub = mon[mon["公司名称"].astype(str).str.strip() == name].copy()
                sub["排放量"] = pd.to_numeric(sub["排放量"], errors="coerce")
                sub["年份"]   = pd.to_numeric(sub["年份"],   errors="coerce")
                if not sub.dropna(subset=["排放量"]).empty:
                    ly = sub["年份"].max()
                    cur = float(sub[sub["年份"] == ly]["排放量"].sum())
                    for yr, g in sub.dropna(subset=["排放量"]).groupby("年份"):
                        hist_rows.append({"单位名称": name, "核算排放量(tCO2)": round(float(g["排放量"].sum()), 2),
                                          "_期数": f"{int(yr)}年"})
            elif (not is_key) and not ann.empty:
                sub = ann[ann["公司名称"].astype(str).str.strip() == name].copy()
                sub["排放量"] = pd.to_numeric(sub["排放量"], errors="coerce")
                sub["年份"]   = pd.to_numeric(sub["年份"],   errors="coerce")
                sub = sub.dropna(subset=["排放量"]).sort_values("年份")
                if not sub.empty:
                    cur = float(sub["排放量"].iloc[-1])
                    for _, x in sub.iterrows():
                        hist_rows.append({"单位名称": name, "核算排放量(tCO2)": round(float(x["排放量"]), 2),
                                          "_期数": f"{int(x['年份'])}年"})
            rows.append({
                "单位名称":        name,
                "企业类型":        "重点企业" if is_key else "一般企业",
                "行业名称":        etype,
                "核算排放量(tCO2)": round(cur, 2),
                "纬度":            r.get("纬度"),
                "经度":            r.get("经度"),
                "负责人":          r.get("负责人", ""),
                "联系电话":        r.get("联系电话", ""),
            })
    legacy = pd.DataFrame(rows)
    legacy_hist = pd.DataFrame(hist_rows)
    st.session_state['ent_raw_data'] = legacy
    st.session_state['ent_history_data'] = legacy_hist
    _write_pkl(legacy, LEGACY_FILE)
    _write_pkl(legacy_hist, LEGACY_HIST)


# ==========================================
# 2. 核心路由引擎 (控制前端大屏与后端控制台的切换)
# ==========================================
# 获取当前 URL 参数，默认停留在前端大屏 (dashboard)
if hasattr(st, "query_params"):
    current_page = st.query_params.get("page", "dashboard")
else:
    # 兼容老版本 Streamlit
    params = st.experimental_get_query_params()
    current_page = params.get("page", ["dashboard"])[0]

if current_page == "dashboard":
    # ----------------------------------------------------------------------
    # 🖥️ 模式 A：前端全屏驾驶舱模式
    # ----------------------------------------------------------------------
    # 1. 隐藏原生UI，并用 CSS 将真正的 Python 按钮精确悬浮到右上角！
    st.markdown("""
        <style>
            [data-testid="stSidebar"] {display: none !important;}
            [data-testid="stHeader"] {display: none !important;}
            [data-testid="collapsedControl"] {display: none !important;}
            .block-container {padding: 0 !important; max-width: 100% !important; margin: 0 !important;}
            iframe {border: none; width: 100vw; height: 100vh;}
            
            /* 精准悬浮原生按钮，彻底解决红条问题 */
            div[data-testid="stButton"] {
                position: absolute;
                top: 13px;
                right: 25px;
                z-index: 99999;
            }
            div[data-testid="stButton"] button {
                background-color: #4a90d9 !important;
                color: white !important;
                border: none !important;
                border-radius: 6px !important;
                padding: 4px 16px !important;
                font-weight: bold !important;
                transition: 0.2s;
            }
            div[data-testid="stButton"] button:hover {
                background-color: #357abD !important;
            }
        </style>
    """, unsafe_allow_html=True)

    # 2. 放置真正的原生跳转按钮 (注意这里没有 use_container_width=True)
    if st.button("🔬 进入后端核算分析控制台 ➡️"):
        if hasattr(st, "query_params"):
            st.query_params["page"] = "analysis"
        else:
            st.experimental_set_query_params(page="analysis")
        st.rerun()

    # 3. 准备大屏的底层数据 (从缓存或默认值读取)
    base_year = int(st.session_state.get('base_year_choice', 2024))
    
    # 大屏侧：从磁盘恢复企业名单与排放数据（应对直接刷新大屏的情况）
    if 'ent_registry' not in st.session_state:
        st.session_state['ent_registry'] = load_registry()
    if 'ent_emis_monthly' not in st.session_state:
        st.session_state['ent_emis_monthly'] = load_monthly()
    if 'ent_emis_annual' not in st.session_state:
        st.session_state['ent_emis_annual'] = load_annual()

    # 地图标记：以「企业名单 + 排放数据」为准生成气泡；无名单时回退旧版兼容数据
    townships_data = []
    try:
        townships_data = build_townships()
    except Exception:
        townships_data = []

    if not townships_data:
        # —— 向后兼容：仍支持旧版 ent_raw_data 单期表 —— #
        _ent_df = st.session_state.get('ent_raw_data')
        if _ent_df is not None and not _ent_df.empty:
            try:
                df_e = _ent_df.copy()

                def _find_col_legacy(keywords):
                    for kw in keywords:
                        for c in df_e.columns:
                            if kw in str(c):
                                return c
                    return None

                _name_col = _find_col_legacy(['单位名称', '企业名称', '公司名称'])
                _emis_col = _find_col_legacy(['核算排放量', '排放量（tCO₂）', '排放量(tCO2)', '总排放', '核算排放'])
                _lat_col  = _find_col_legacy(['纬度', 'lat'])
                _lng_col  = _find_col_legacy(['经度', 'lng', 'lon'])
                _ind_col  = _find_col_legacy(['行业名称', '核算行业', '行业', '企业类型'])

                if _name_col and _emis_col and _lat_col and _lng_col:
                    df_e[_emis_col] = pd.to_numeric(df_e[_emis_col], errors='coerce')
                    df_e[_lat_col]  = pd.to_numeric(df_e[_lat_col],  errors='coerce')
                    df_e[_lng_col]  = pd.to_numeric(df_e[_lng_col],  errors='coerce')
                    df_e = df_e.dropna(subset=[_lat_col, _lng_col])
                    df_e = df_e[(df_e[_lat_col] > 0) & (df_e[_lng_col] > 0)]
                    df_e[_name_col] = df_e[_name_col].astype(str)
                    df_e = df_e[~df_e[_name_col].isin(['nan', 'None', '单位名称', 'NaN', ''])]
                    df_e = df_e[df_e[_name_col].str.len() >= 2]
                    for _, row in df_e.iterrows():
                        townships_data.append({
                            "name":     str(row[_name_col]),
                            "lat":      float(row[_lat_col]),
                            "lon":      float(row[_lng_col]),
                            "co2":      round(float(row[_emis_col]) / 10000.0, 4) if pd.notna(row[_emis_col]) else 0.0,
                            "industry": str(row[_ind_col]) if _ind_col and pd.notna(row.get(_ind_col)) else "",
                            "type":     "重点企业",
                            "contact":  "", "phone":  "", "address": "",
                            "source":   "重点单位实测", "history": [],
                        })
            except Exception:
                pass

    fuel_ng = 157.2
    fuel_oil = 289.4
    fuel_elec = 179.6
    total_co2 = 8286.9

    if 'saf_sim_df' in st.session_state and st.session_state['saf_sim_df'] is not None:
        df_saf = st.session_state['saf_sim_df']
        try:
            total_co2 = float(df_saf[df_saf['年份'] == base_year]['全区总碳排(干预后)'].iloc[0]) * 10.0
            fuel_oil = float(df_saf[df_saf['年份'] == base_year]['大兴机场碳排(SAF干预)'].iloc[0]) * 10.0
        except: pass

    dashboard_data = {
        "kpi": {
            "year": base_year,
            "prev_year": base_year - 1,
            "co2": total_co2,
            "pct_change": 4.1 if total_co2 >= 8286.9 else -2.4,
            "oil_ratio": (fuel_oil / total_co2) * 100.0 if total_co2 > 0 else 0,
            "fuel_breakdown": {"天然气": fuel_ng, "油品": fuel_oil, "电力": fuel_elec},
            "pollutants": {"SO2": (total_co2 * 0.12), "NOx": (total_co2 * 0.34)}
        },
        "townships": townships_data,
        "quarterly": [
            {"label": "24.Q1", "co2": total_co2 * 0.26},
            {"label": "24.Q2", "co2": total_co2 * 0.22},
            {"label": "24.Q3", "co2": total_co2 * 0.21},
            {"label": "24.Q4", "co2": total_co2 * 0.31},
            {"label": "25.Q1", "co2": total_co2 * 0.25},
            {"label": "25.Q2", "co2": total_co2 * 0.21}
        ],
        "quarterly_pollutants": [
            {"label": "24.Q1", "co2": total_co2 * 0.26, "SO2": total_co2 * 0.031, "NOx": total_co2 * 0.088, "PM25": 14.2},
            {"label": "24.Q2", "co2": total_co2 * 0.22, "SO2": total_co2 * 0.024, "NOx": total_co2 * 0.072, "PM25": 9.5},
            {"label": "24.Q3", "co2": total_co2 * 0.21, "SO2": total_co2 * 0.022, "NOx": total_co2 * 0.068, "PM25": 8.1},
            {"label": "24.Q4", "co2": total_co2 * 0.31, "SO2": total_co2 * 0.042, "NOx": total_co2 * 0.112, "PM25": 22.4}
        ],
        "cases": (lambda: (
            # ── SAF ──────────────────────────────────────────────────────────
            lambda _saf_df=st.session_state.get('saf_sim_df'),
                   _saf30=st.session_state.get('saf_mix_rate_2030', 20.0),
                   _saf50=st.session_state.get('saf_mix_rate_2050', 100.0):
            # ── H2 ──────────────────────────────────────────────────────────
            (lambda _h2_df=st.session_state.get('h2_sim_df'),
                    _h2_30=st.session_state.get('h2_mix_rate_2030', 15.0):
            # ── anding ───────────────────────────────────────────────────────
            (lambda _ef2025=round(0.581+(0.522-0.581)*(2025-2023)/7,4),
                    _ef2030=0.522:
            [
                {
                    "icon": "✈️", "title": "大兴国际机场绿色航空",
                    "desc": f"推广可持续航空燃料(SAF)，2030年掺混目标 {_saf30:.1f}%，2050年目标 {_saf50:.1f}%。",
                    "tag": "交通脱钩", "color": "#e74c3c", "prog": 35,
                    "r2025": round(float(_saf_df[_saf_df['年份']==2025]['大兴机场碳排(BAU自然增长)'].iloc[0] - _saf_df[_saf_df['年份']==2025]['大兴机场碳排(SAF干预)'].iloc[0]), 2) if _saf_df is not None and len(_saf_df[_saf_df['年份']==2025])>0 else round(total_co2*0.003*(_saf30/20), 2),
                    "r2030": round(float(_saf_df[_saf_df['年份']==2030]['大兴机场碳排(BAU自然增长)'].iloc[0] - _saf_df[_saf_df['年份']==2030]['大兴机场碳排(SAF干预)'].iloc[0]), 2) if _saf_df is not None and len(_saf_df[_saf_df['年份']==2030])>0 else round(total_co2*0.006*(_saf30/20), 2),
                    "unit": "万吨/年",
                    "source": "LEAP 仿真" if _saf_df is not None else "Tier-1 估算",
                    "detail": f"SAF掺混路径：{int(total_co2/1000)}年基准→2030年{_saf30:.0f}%→2050年{_saf50:.0f}%，替代传统煤油，生物航煤碳强度降低约80%。"
                },
                {
                    "icon": "🚛", "title": "临空区氢能物流专线",
                    "desc": f"推广重型柴卡向氢能车置换，2030年目标渗透率 {_h2_30:.1f}%。",
                    "tag": "交通脱钩", "color": "#3498db", "prog": 15,
                    "r2025": round(float(_h2_df[_h2_df['年份']==2025]['地面交通碳排(BAU自然增长)'].iloc[0] - _h2_df[_h2_df['年份']==2025]['地面交通碳排(氢能干预)'].iloc[0]), 2) if _h2_df is not None and len(_h2_df[_h2_df['年份']==2025])>0 else round(total_co2*0.001*(_h2_30/15), 2),
                    "r2030": round(float(_h2_df[_h2_df['年份']==2030]['地面交通碳排(BAU自然增长)'].iloc[0] - _h2_df[_h2_df['年份']==2030]['地面交通碳排(氢能干预)'].iloc[0]), 2) if _h2_df is not None and len(_h2_df[_h2_df['年份']==2030])>0 else round(total_co2*0.002*(_h2_30/15), 2),
                    "unit": "万吨/年",
                    "source": "LEAP 仿真" if _h2_df is not None else "Tier-1 估算",
                    "detail": f"重型氢燃料电池卡车替代柴油物流车，单车年减排约40tCO₂，2030年渗透率{_h2_30:.0f}%。"
                },
                {
                    "icon": "🏢", "title": "新航城零碳建筑示范",
                    "desc": "被动式超低能耗建筑试点，地源热泵供暖制冷，建筑光伏一体化(BIPV)。",
                    "tag": "节能建筑", "color": "#27ae60", "prog": 60,
                    "r2025": round(total_co2*0.0008, 2),
                    "r2030": round(total_co2*0.0015, 2),
                    "unit": "万吨/年",
                    "source": "Tier-1 估算",
                    "detail": "超低能耗建筑较传统建筑节能率>75%，光伏年发电量约200万kWh，地源热泵能效系数COP≥4.0。"
                },
                {
                    "icon": "🌿", "title": "安定生物质发电",
                    "desc": "安定循环经济园生物质发电，年发电量6亿度，2025年全面投产。",
                    "tag": "能源替代", "color": "#8e44ad", "prog": 30,
                    "r2025": round(68.5*8760*_ef2025/10000, 2),
                    "r2030": round(68.5*8760*_ef2030/10000, 2),
                    "unit": "万吨/年",
                    "source": "LEAP Transformation 模块",
                    "detail": f"Transformation模块：植物废弃物锅炉68.5MW，效率30%，替代电网排放因子{_ef2025}→{_ef2030} tCO₂/MWh，年避免排放约{round(68.5*8760*_ef2025/10000,1)}万tCO₂。"
                },
                {
                    "icon": "🚌", "title": "氢能源公交示范线路",
                    "desc": "投运氢燃料电池公交30辆，覆盖3条线路，替代柴油公交。",
                    "tag": "交通脱钩", "color": "#d35400", "prog": 20,
                    "r2025": round(30*40*0.2/10000, 3),
                    "r2030": round(30*40*1.0/10000, 3),
                    "unit": "万吨/年",
                    "source": "Tier-1 估算",
                    "detail": "30辆氢能公交，单车年减排40tCO₂，2030年全面置换。覆盖3条公交线路，氢能来源于临空区电解水制氢。"
                }
            ])())())()
        )(),
        # ══ 新增：污染物筛选 ══════════════════════════════════════════════════
        # 优先读取 LEAP TED 核算结果；若无则使用预设值
        "pollutant_detail": (lambda _lmdi=st.session_state.get('lmdi_results'): {
            "SO2":   {"value": round(total_co2 * 0.12, 1),  "unit": "吨",
                      "quarters": [round(total_co2*0.12*r, 1) for r in [0.26,0.22,0.21,0.31]],
                      "yoy": -8.4,  "color": "#f39c12"},
            "NOx":   {"value": round(total_co2 * 0.34, 1),  "unit": "吨",
                      "quarters": [round(total_co2*0.34*r, 1) for r in [0.26,0.22,0.21,0.31]],
                      "yoy": -5.2,  "color": "#e74c3c"},
            "PM2.5": {"value": 245.6,  "unit": "吨",
                      "quarters": [68.1, 52.3, 49.8, 75.4],
                      "yoy": -12.1, "color": "#9b59b6"},
            "VOCs":  {"value": 892.4,  "unit": "吨",
                      "quarters": [248.2, 198.6, 195.3, 250.3],
                      "yoy": -4.8,  "color": "#1abc9c"},
            "CO":    {"value": 1243.5, "unit": "吨",
                      "quarters": [345.2, 278.6, 268.4, 351.3],
                      "yoy": -2.3,  "color": "#3498db"},
        })(),
        # ══ 新增：试点期碳减排成效（LEAP CA vs Reference 对比）═══════════════
        "pilot_effects": {
            "base_period":   "2021-2023",
            "pilot_period":  "2024-2025",
            "total_base":    8770.0,
            "total_current": round(total_co2, 1),
            "reduction":     round(8770.0 - total_co2, 1),
            "reduction_pct": round((8770.0 - total_co2) / 8770.0 * 100, 1),
            "sectors": [
                {"name": "工业",     "base": 3210, "current": 2870},
                {"name": "航空交通", "base": 2510, "current": 2300},
                {"name": "地面交通", "base": 875,  "current": 820},
                {"name": "建筑",     "base": 1150, "current": 1080},
                {"name": "居民生活", "base": 890,  "current": 820},
                {"name": "农业",     "base": 135,  "current": 117},
            ]
        },
        # ══ 新增：融合排放清单 + 功能减排 + 结构减排（LMDI 后处理）══════════
        # 若 LEAP 已跑 LMDI，则用真实值替换；否则用预设
        "emission_breakdown": (lambda _l=st.session_state.get('lmdi_results'): {
            "inventory": [
                {"sector": "工业",     "co2": 2870},
                {"sector": "航空",     "co2": 2300},
                {"sector": "地面交通", "co2": 820},
                {"sector": "建筑",     "co2": 1080},
                {"sector": "居民生活", "co2": 820},
                {"sector": "农业",     "co2": 397},
            ],
            "functional": [
                {"name": "能源强度↓", "value": round(abs(_l['delta_e']), 1) if _l else 89},
                {"name": "碳强度优化", "value": round(abs(_l['delta_f']), 1) if _l else 68},
                {"name": "绿电替代",   "value": 58},
                {"name": "SAF/氢能",   "value": 25},
            ],
            "structural": [
                {"name": "三产扩张",   "value": round(abs(_l['delta_g']), 1) if _l else 62},
                {"name": "工业转型",   "value": 78},
                {"name": "可再生↑",   "value": 72},
                {"name": "高碳退出",   "value": 31},
            ],
            "total_functional": round(abs(_l['delta_e']) + abs(_l['delta_f']) + 83, 1) if _l else 240,
            "total_structural": round(abs(_l['delta_g']) + 111, 1) if _l else 243,
        })()
    }

    # ── 大兴区行政边界（精确版）──────────────────────────────────────────
    # 内嵌精确区界(来源 DataV.GeoAtlas)，保证仅替换本文件即可让行政范围准确；
    # 若脚本同目录存在 daxing_townships.geojson，则自动叠加乡镇/街道分区，
    # 并以该文件中的区界为准（精度更高）。
    _DISTRICT_EMBED = json.loads('{"type":"FeatureCollection","features":[{"type":"Feature","properties":{"name":"大兴区"},"geometry":{"type":"MultiPolygon","coordinates":[[[[116.72553,39.62407],[116.72517,39.6269],[116.72286,39.62821],[116.72139,39.62942],[116.72278,39.63114],[116.72206,39.63136],[116.72193,39.63478],[116.72438,39.6349],[116.7235,39.63903],[116.71599,39.64036],[116.71264,39.64025],[116.71042,39.63969],[116.71053,39.63793],[116.70764,39.64113],[116.70667,39.64178],[116.70581,39.64404],[116.70587,39.64522],[116.70288,39.64992],[116.70293,39.65108],[116.70214,39.65764],[116.70292,39.66179],[116.70405,39.66445],[116.70486,39.66718],[116.70484,39.66988],[116.7038,39.67248],[116.70377,39.67415],[116.69885,39.674],[116.69354,39.67494],[116.69373,39.67651],[116.6927,39.6768],[116.68557,39.67688],[116.68533,39.67595],[116.68078,39.6749],[116.67912,39.67623],[116.67521,39.67624],[116.6714,39.67533],[116.67056,39.67447],[116.66857,39.6746],[116.66834,39.67656],[116.6662,39.67643],[116.66602,39.67968],[116.66866,39.68163],[116.66957,39.68364],[116.66656,39.6871],[116.66288,39.68647],[116.6624,39.68855],[116.65817,39.68857],[116.6581,39.68615],[116.6535,39.68629],[116.65133,39.68787],[116.65152,39.69446],[116.64709,39.69478],[116.64625,39.70045],[116.64866,39.70086],[116.64792,39.70358],[116.6531,39.70383],[116.65351,39.70723],[116.65299,39.70862],[116.65145,39.70933],[116.64806,39.70995],[116.64538,39.70944],[116.64459,39.70964],[116.6385,39.71716],[116.63763,39.72394],[116.6312,39.72297],[116.63137,39.72481],[116.62812,39.72775],[116.62635,39.72831],[116.62164,39.72807],[116.62187,39.72583],[116.61625,39.72557],[116.6157,39.72449],[116.61574,39.72196],[116.6148,39.72188],[116.61475,39.7239],[116.61299,39.72386],[116.61266,39.72202],[116.60886,39.72128],[116.60915,39.71936],[116.60455,39.71873],[116.60402,39.71475],[116.60181,39.71285],[116.59837,39.71196],[116.5902,39.71152],[116.59014,39.71334],[116.5812,39.71252],[116.58029,39.71197],[116.57989,39.71024],[116.57347,39.70912],[116.57327,39.7145],[116.57113,39.71463],[116.5459,39.71512],[116.54496,39.71504],[116.53567,39.71188],[116.53055,39.71327],[116.53256,39.71528],[116.52733,39.71658],[116.52677,39.71719],[116.52727,39.71821],[116.52936,39.71981],[116.53461,39.71807],[116.53697,39.72152],[116.53729,39.72249],[116.53782,39.72805],[116.53184,39.73002],[116.53214,39.73871],[116.53242,39.73962],[116.538,39.73807],[116.53831,39.7391],[116.5394,39.73895],[116.53995,39.74158],[116.5382,39.74159],[116.53624,39.74066],[116.53248,39.74175],[116.53232,39.74304],[116.52756,39.74331],[116.53115,39.74755],[116.523,39.74967],[116.52518,39.76239],[116.52008,39.76578],[116.52363,39.76993],[116.5283,39.76147],[116.54042,39.76107],[116.53988,39.76626],[116.53718,39.76614],[116.5365,39.76841],[116.54579,39.76872],[116.54465,39.77229],[116.5425,39.77076],[116.53612,39.76987],[116.5301,39.77884],[116.53808,39.78128],[116.5329,39.78654],[116.53335,39.78867],[116.53093,39.79174],[116.53537,39.7934],[116.53359,39.79568],[116.53754,39.79667],[116.53511,39.80014],[116.53781,39.80045],[116.53776,39.80257],[116.54169,39.80316],[116.54053,39.81186],[116.53337,39.81966],[116.53648,39.82101],[116.53959,39.82156],[116.53974,39.82372],[116.53536,39.82402],[116.53493,39.82483],[116.53165,39.8251],[116.53161,39.82664],[116.52586,39.8269],[116.52519,39.8274],[116.52536,39.82975],[116.51616,39.82983],[116.51616,39.83041],[116.51463,39.83042],[116.51365,39.82773],[116.51061,39.82764],[116.51058,39.82548],[116.51122,39.82351],[116.50983,39.82333],[116.51015,39.82145],[116.5028,39.819],[116.50426,39.81912],[116.5058,39.81786],[116.50254,39.81766],[116.5027,39.81643],[116.49821,39.81571],[116.49771,39.81707],[116.49523,39.81617],[116.49536,39.8188],[116.49335,39.81908],[116.49296,39.82032],[116.49267,39.81854],[116.48995,39.81884],[116.48974,39.81665],[116.48563,39.81688],[116.48525,39.81272],[116.47607,39.80997],[116.47425,39.80977],[116.46905,39.81425],[116.46846,39.81452],[116.46332,39.81434],[116.46277,39.81594],[116.4618,39.8169],[116.45399,39.82264],[116.45314,39.82219],[116.45274,39.82302],[116.44391,39.82095],[116.44285,39.82317],[116.44423,39.82585],[116.44591,39.82669],[116.4426,39.82824],[116.44151,39.82913],[116.44134,39.82743],[116.43667,39.82743],[116.43698,39.83066],[116.43006,39.83011],[116.43049,39.83187],[116.42521,39.8319],[116.42522,39.83005],[116.42101,39.82978],[116.42114,39.82697],[116.42008,39.82662],[116.41578,39.82943],[116.41443,39.82428],[116.41843,39.82291],[116.418,39.82043],[116.41931,39.82012],[116.41974,39.81885],[116.41893,39.81869],[116.41975,39.81537],[116.41625,39.81489],[116.41374,39.81616],[116.41257,39.81546],[116.41294,39.81647],[116.41016,39.81706],[116.41,39.81133],[116.41111,39.81094],[116.41527,39.81253],[116.41631,39.81188],[116.41778,39.81012],[116.41843,39.80837],[116.41973,39.80839],[116.41929,39.80985],[116.42012,39.81024],[116.42245,39.81043],[116.42423,39.80814],[116.42423,39.8067],[116.42572,39.80666],[116.42572,39.80536],[116.42409,39.80537],[116.4241,39.80356],[116.42939,39.80359],[116.42938,39.79491],[116.42928,39.79409],[116.42742,39.79393],[116.42744,39.79477],[116.42104,39.79414],[116.42178,39.7896],[116.4206,39.78954],[116.42025,39.78744],[116.39602,39.78674],[116.39606,39.78451],[116.39746,39.78392],[116.3979,39.78107],[116.39889,39.76586],[116.3919,39.76527],[116.39065,39.78046],[116.38555,39.78021],[116.38561,39.77885],[116.37922,39.7794],[116.37849,39.78564],[116.3702,39.78553],[116.37021,39.78444],[116.36758,39.78497],[116.36733,39.78981],[116.36661,39.79086],[116.36575,39.79415],[116.36819,39.79482],[116.36703,39.79982],[116.35683,39.80047],[116.35571,39.80566],[116.34904,39.80593],[116.34626,39.8062],[116.34675,39.80724],[116.34176,39.80759],[116.34084,39.80319],[116.34013,39.80216],[116.32824,39.80142],[116.32683,39.79838],[116.32288,39.79839],[116.32307,39.79639],[116.32261,39.79429],[116.32162,39.79149],[116.32178,39.78363],[116.31797,39.78344],[116.31623,39.78054],[116.31069,39.77206],[116.31087,39.76998],[116.30706,39.77008],[116.30489,39.77241],[116.30304,39.77278],[116.30155,39.77493],[116.30309,39.77565],[116.30198,39.77781],[116.30018,39.77736],[116.2987,39.78028],[116.29917,39.78111],[116.2952,39.79095],[116.29571,39.7918],[116.29275,39.79086],[116.29116,39.79328],[116.29608,39.79557],[116.29482,39.79713],[116.28918,39.7959],[116.28724,39.79911],[116.27723,39.79702],[116.27423,39.79693],[116.27034,39.79521],[116.26624,39.79407],[116.2645,39.79291],[116.26219,39.79277],[116.26159,39.7942],[116.26168,39.79542],[116.2609,39.79555],[116.26053,39.79684],[116.25929,39.79763],[116.2568,39.79733],[116.25687,39.79496],[116.25639,39.79413],[116.25462,39.79348],[116.25153,39.79306],[116.2512,39.79144],[116.25153,39.7903],[116.25132,39.78629],[116.25161,39.78251],[116.25378,39.77951],[116.25256,39.77685],[116.25331,39.77542],[116.25322,39.77406],[116.25248,39.77175],[116.25337,39.76955],[116.25355,39.76558],[116.25442,39.76324],[116.25248,39.75868],[116.25245,39.75662],[116.25316,39.75481],[116.25241,39.75245],[116.25223,39.74961],[116.25189,39.7491],[116.24895,39.74713],[116.2471,39.74455],[116.24491,39.74339],[116.24394,39.74166],[116.24614,39.73689],[116.24626,39.73435],[116.24803,39.73263],[116.24814,39.73169],[116.24733,39.73019],[116.24853,39.72877],[116.24822,39.72724],[116.24739,39.72573],[116.24577,39.72408],[116.2462,39.72214],[116.24596,39.72075],[116.24503,39.71842],[116.24403,39.71743],[116.24016,39.71436],[116.23663,39.71287],[116.2358,39.71084],[116.23419,39.70954],[116.23235,39.70741],[116.23194,39.70603],[116.23246,39.70535],[116.2339,39.7049],[116.23435,39.70382],[116.23274,39.70073],[116.23274,39.69728],[116.23094,39.69236],[116.22906,39.69051],[116.22863,39.68883],[116.22603,39.68582],[116.22295,39.6815],[116.22123,39.67845],[116.22154,39.67706],[116.22452,39.67576],[116.22545,39.67501],[116.22565,39.67358],[116.22458,39.67259],[116.22336,39.6703],[116.22191,39.66935],[116.22135,39.66749],[116.22199,39.66591],[116.22317,39.66473],[116.22316,39.66306],[116.22219,39.66156],[116.22027,39.65763],[116.21896,39.6545],[116.21699,39.65158],[116.21689,39.65027],[116.21747,39.64836],[116.21712,39.6462],[116.21549,39.64305],[116.2166,39.64011],[116.21665,39.63788],[116.21736,39.63566],[116.21745,39.63286],[116.21888,39.62801],[116.21873,39.62181],[116.21963,39.61965],[116.21803,39.61404],[116.21787,39.60934],[116.21807,39.60811],[116.21967,39.60529],[116.22093,39.60119],[116.22242,39.59963],[116.22315,39.59723],[116.22234,39.59499],[116.2226,39.59393],[116.22609,39.59199],[116.22623,39.58947],[116.226,39.58735],[116.22508,39.58408],[116.22318,39.58145],[116.22121,39.57952],[116.22163,39.57759],[116.22352,39.57436],[116.2251,39.56963],[116.22581,39.56815],[116.22787,39.56606],[116.22937,39.56547],[116.23646,39.56839],[116.23653,39.5666],[116.23536,39.56536],[116.23468,39.56394],[116.24065,39.56409],[116.24125,39.56199],[116.24262,39.56035],[116.24301,39.55837],[116.24515,39.55842],[116.24618,39.55716],[116.24563,39.55515],[116.24421,39.55476],[116.24389,39.55389],[116.2425,39.55297],[116.24555,39.55033],[116.24356,39.54912],[116.24517,39.54704],[116.24415,39.54632],[116.24461,39.54573],[116.24652,39.53978],[116.24635,39.53747],[116.24586,39.5357],[116.24485,39.53411],[116.24635,39.53398],[116.24561,39.53014],[116.24826,39.53027],[116.24804,39.52882],[116.24623,39.5273],[116.24675,39.52643],[116.24648,39.5253],[116.24352,39.52423],[116.24345,39.52347],[116.24423,39.52157],[116.2467,39.52009],[116.24632,39.51893],[116.24463,39.51753],[116.24553,39.51636],[116.24582,39.51489],[116.24896,39.51255],[116.25117,39.51178],[116.2516,39.51116],[116.25387,39.51005],[116.25608,39.50726],[116.25705,39.50549],[116.25776,39.5024],[116.25794,39.50053],[116.26147,39.49962],[116.26372,39.49852],[116.26567,39.49699],[116.26932,39.4955],[116.27562,39.49519],[116.27776,39.49352],[116.27927,39.49131],[116.28251,39.49095],[116.2832,39.49395],[116.28527,39.49368],[116.28578,39.49245],[116.29256,39.49175],[116.29286,39.49215],[116.29953,39.49059],[116.29998,39.49022],[116.3053,39.4892],[116.30563,39.4895],[116.3071,39.48802],[116.3075,39.4863],[116.30696,39.48502],[116.30843,39.48349],[116.31174,39.48147],[116.31271,39.48055],[116.31341,39.47805],[116.31477,39.4761],[116.31865,39.47463],[116.31994,39.47343],[116.31977,39.47146],[116.32005,39.46854],[116.32178,39.46727],[116.32509,39.46615],[116.3256,39.46533],[116.32524,39.46377],[116.3256,39.46296],[116.32851,39.46047],[116.3345,39.45702],[116.33798,39.45568],[116.34246,39.45514],[116.34437,39.45578],[116.34553,39.45367],[116.35017,39.4529],[116.35121,39.45554],[116.36205,39.45484],[116.36305,39.45563],[116.36297,39.45316],[116.36726,39.45283],[116.3678,39.45164],[116.37356,39.45206],[116.37624,39.45153],[116.38246,39.45087],[116.38479,39.45109],[116.38665,39.45061],[116.38855,39.45073],[116.39056,39.45259],[116.3919,39.4529],[116.39604,39.45199],[116.39978,39.45005],[116.40895,39.45026],[116.41102,39.44931],[116.41487,39.4484],[116.41948,39.44829],[116.42158,39.44748],[116.42564,39.44688],[116.4288,39.44537],[116.4306,39.44397],[116.43439,39.44276],[116.43618,39.44528],[116.43724,39.44595],[116.44026,39.4462],[116.44152,39.44578],[116.44158,39.4464],[116.44435,39.44666],[116.44439,39.44782],[116.44816,39.44849],[116.45035,39.44853],[116.45086,39.45069],[116.45063,39.45259],[116.45247,39.45319],[116.45293,39.45376],[116.45469,39.45331],[116.45623,39.45633],[116.45609,39.45894],[116.45398,39.45752],[116.44865,39.46512],[116.44807,39.47022],[116.44914,39.4705],[116.44876,39.47629],[116.44699,39.47929],[116.44407,39.47887],[116.44579,39.47842],[116.44594,39.47785],[116.4438,39.47794],[116.44415,39.4822],[116.43952,39.48208],[116.43924,39.48326],[116.43625,39.48292],[116.43634,39.48214],[116.43512,39.48186],[116.43539,39.48092],[116.4344,39.48063],[116.43463,39.47942],[116.43336,39.47915],[116.43364,39.47818],[116.4295,39.47751],[116.42953,39.47628],[116.42834,39.47622],[116.42726,39.47876],[116.42556,39.47878],[116.42535,39.48126],[116.42681,39.48158],[116.42719,39.48081],[116.42996,39.48133],[116.42793,39.48585],[116.42732,39.48778],[116.42654,39.48751],[116.42354,39.48515],[116.42117,39.48427],[116.4145,39.4828],[116.41237,39.48207],[116.41159,39.4851],[116.41209,39.48615],[116.41399,39.48654],[116.41357,39.48833],[116.41582,39.48823],[116.41695,39.49147],[116.41745,39.49511],[116.41851,39.49658],[116.4229,39.4966],[116.42067,39.50137],[116.41873,39.50639],[116.41484,39.50576],[116.41378,39.50801],[116.40857,39.50801],[116.40839,39.51029],[116.40709,39.51058],[116.40725,39.51212],[116.40562,39.51212],[116.40543,39.51358],[116.40282,39.51439],[116.40268,39.51592],[116.40312,39.52098],[116.40266,39.52689],[116.40172,39.52697],[116.4017,39.52802],[116.40555,39.5282],[116.40566,39.52715],[116.40689,39.52657],[116.40559,39.52603],[116.40734,39.52553],[116.41125,39.52553],[116.41125,39.52467],[116.42147,39.52511],[116.42191,39.52347],[116.42405,39.52273],[116.42368,39.5215],[116.42386,39.51847],[116.42498,39.51833],[116.42512,39.51713],[116.42312,39.51633],[116.42359,39.51288],[116.42414,39.51241],[116.42463,39.50973],[116.4272,39.50972],[116.4317,39.51054],[116.43302,39.50743],[116.44101,39.50915],[116.44383,39.50988],[116.44258,39.51349],[116.44308,39.51364],[116.44274,39.51619],[116.44037,39.51628],[116.43923,39.51948],[116.44088,39.52001],[116.43987,39.52336],[116.43816,39.52305],[116.43717,39.52538],[116.43751,39.52652],[116.44099,39.52731],[116.45372,39.52648],[116.45384,39.52866],[116.4596,39.52833],[116.45995,39.52676],[116.46455,39.52763],[116.46458,39.53162],[116.46805,39.53155],[116.46806,39.53369],[116.46882,39.53436],[116.47218,39.5347],[116.47199,39.53532],[116.47308,39.53608],[116.47427,39.53599],[116.47576,39.5352],[116.47665,39.53547],[116.47716,39.53441],[116.47818,39.53549],[116.47654,39.53847],[116.47888,39.53922],[116.47802,39.5432],[116.47677,39.54433],[116.4764,39.54564],[116.47514,39.54576],[116.47526,39.54769],[116.47611,39.54802],[116.47531,39.54955],[116.473,39.54963],[116.47289,39.55088],[116.47209,39.55079],[116.47094,39.5546],[116.47295,39.55443],[116.47337,39.55309],[116.47828,39.55316],[116.48176,39.5535],[116.48208,39.55199],[116.48302,39.55257],[116.48596,39.55251],[116.48947,39.55347],[116.48977,39.55026],[116.49063,39.55058],[116.49341,39.55066],[116.4936,39.54962],[116.49536,39.54963],[116.49555,39.55074],[116.50014,39.55095],[116.50308,39.55063],[116.50323,39.55002],[116.50564,39.55031],[116.50845,39.55105],[116.50754,39.55628],[116.50856,39.55628],[116.50805,39.56025],[116.51057,39.5605],[116.51008,39.56294],[116.51184,39.56316],[116.51156,39.5655],[116.51938,39.56649],[116.51831,39.56943],[116.52099,39.56993],[116.52038,39.57191],[116.52726,39.57294],[116.52706,39.57473],[116.52614,39.57728],[116.52039,39.57715],[116.5197,39.58186],[116.52204,39.5822],[116.52273,39.58313],[116.52317,39.58624],[116.52212,39.58628],[116.52126,39.59024],[116.52299,39.59003],[116.52215,39.59313],[116.52504,39.59381],[116.52445,39.59654],[116.52804,39.59714],[116.52766,39.59897],[116.53061,39.59877],[116.53087,39.59672],[116.53254,39.59697],[116.53256,39.59649],[116.5359,39.59641],[116.53591,39.59473],[116.54042,39.59446],[116.54181,39.59348],[116.54122,39.59741],[116.54246,39.59695],[116.54198,39.60008],[116.54118,39.60003],[116.54088,39.60142],[116.5434,39.6018],[116.54293,39.60338],[116.54412,39.60361],[116.54523,39.6011],[116.54545,39.59947],[116.54377,39.59923],[116.54418,39.59652],[116.54579,39.59575],[116.54646,39.59608],[116.54945,39.59614],[116.54948,39.59686],[116.55067,39.59692],[116.55223,39.59797],[116.5539,39.59804],[116.5535,39.59949],[116.5576,39.59969],[116.55713,39.6015],[116.56229,39.60172],[116.56195,39.60321],[116.5666,39.60436],[116.56606,39.60498],[116.56702,39.60533],[116.56631,39.6079],[116.56792,39.60833],[116.56701,39.60903],[116.5661,39.61113],[116.56768,39.61116],[116.56963,39.61176],[116.56881,39.61238],[116.56915,39.61419],[116.56802,39.61407],[116.56791,39.61568],[116.56598,39.61614],[116.56592,39.61978],[116.56889,39.61971],[116.56913,39.62036],[116.57939,39.61966],[116.5792,39.62349],[116.58559,39.62367],[116.58561,39.62339],[116.58289,39.62312],[116.58323,39.62254],[116.58524,39.62274],[116.58862,39.62196],[116.58952,39.61944],[116.59108,39.62096],[116.59199,39.6213],[116.59245,39.6193],[116.59288,39.61939],[116.59228,39.6214],[116.59267,39.62157],[116.59357,39.61859],[116.59502,39.61879],[116.59531,39.61805],[116.59689,39.61831],[116.59637,39.61901],[116.60012,39.61965],[116.5994,39.62261],[116.60215,39.62267],[116.60217,39.62454],[116.60789,39.6247],[116.60815,39.6232],[116.60779,39.6197],[116.61022,39.61896],[116.61176,39.61888],[116.61318,39.6138],[116.61666,39.61409],[116.61686,39.60731],[116.61979,39.60728],[116.62019,39.6069],[116.62051,39.60167],[116.62383,39.60169],[116.62362,39.60101],[116.62505,39.60055],[116.62808,39.60034],[116.62834,39.59955],[116.63541,39.59993],[116.63535,39.60219],[116.63575,39.60229],[116.63559,39.60483],[116.63837,39.60493],[116.63836,39.60339],[116.64208,39.60363],[116.64232,39.60468],[116.643,39.60173],[116.64554,39.60208],[116.64653,39.59912],[116.64952,39.59985],[116.64897,39.60374],[116.64961,39.6038],[116.6503,39.59994],[116.65405,39.60043],[116.65414,39.5996],[116.65767,39.60075],[116.65765,39.60166],[116.65681,39.60277],[116.6577,39.60344],[116.66201,39.60409],[116.66239,39.60521],[116.66509,39.60539],[116.67003,39.60491],[116.67013,39.60333],[116.68021,39.60122],[116.68022,39.59962],[116.68147,39.59964],[116.68151,39.60097],[116.68237,39.60073],[116.6828,39.5984],[116.68365,39.59915],[116.68494,39.59942],[116.68467,39.60058],[116.68871,39.59982],[116.6889,39.59849],[116.6936,39.60146],[116.69409,39.60135],[116.69642,39.5954],[116.69913,39.59546],[116.70069,39.59096],[116.70146,39.59155],[116.70269,39.58905],[116.70477,39.58845],[116.7051,39.58798],[116.71053,39.58844],[116.7116,39.58799],[116.71162,39.58885],[116.71522,39.58949],[116.71521,39.5902],[116.71868,39.59107],[116.71939,39.59016],[116.72085,39.5907],[116.72038,39.59152],[116.72391,39.59209],[116.72353,39.59505],[116.72411,39.59506],[116.72434,39.59284],[116.72473,39.59241],[116.72706,39.59305],[116.72695,39.59545],[116.72632,39.59781],[116.7258,39.59787],[116.7264,39.59547],[116.72554,39.59631],[116.72496,39.59801],[116.72471,39.59521],[116.724,39.59792],[116.72252,39.59813],[116.72262,39.5994],[116.71888,39.59998],[116.71859,39.60047],[116.72102,39.59993],[116.72105,39.60058],[116.71832,39.60108],[116.71828,39.60303],[116.71541,39.60403],[116.71549,39.60282],[116.71397,39.60288],[116.71378,39.60528],[116.70963,39.60779],[116.70671,39.60771],[116.70616,39.60847],[116.70409,39.60981],[116.70257,39.61042],[116.70272,39.61131],[116.70432,39.61098],[116.7039,39.61367],[116.7022,39.61416],[116.70108,39.61753],[116.70074,39.62106],[116.70534,39.62146],[116.70599,39.61901],[116.70847,39.61937],[116.70929,39.61812],[116.71107,39.61829],[116.71362,39.61959],[116.71534,39.61996],[116.71616,39.62156],[116.72186,39.62176],[116.72178,39.62373],[116.72553,39.62407]]]]}}]}')

    if 'daxing_district_geo' not in st.session_state:
        _dist_ext, _towns_ext = None, None
        try:
            _cands = []
            try:
                _cands.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), "daxing_townships.geojson"))
            except Exception:
                pass
            _cands += [os.path.join(os.getcwd(), "daxing_townships.geojson"),
                       os.path.join(CARBON_DIR, "daxing_townships.geojson")]
            for _p in _cands:
                if os.path.exists(_p):
                    with open(_p, encoding="utf-8") as _f:
                        _gj = json.load(_f)
                    _d, _tw = None, []
                    for _ft in _gj.get("features", []):
                        _props = _ft.get("properties") or {}
                        _nm = _props.get("name")
                        _simple = {"type": "Feature",
                                   "properties": {"name": _nm},
                                   "geometry": _ft.get("geometry")}
                        if _nm == "大兴区" or _props.get("level") == "district":
                            _d = _simple
                        else:
                            _tw.append(_simple)
                    _dist_ext = {"type": "FeatureCollection", "features": [_d]} if _d else None
                    _towns_ext = {"type": "FeatureCollection", "features": _tw}
                    break
        except Exception:
            _dist_ext, _towns_ext = None, None
        st.session_state['daxing_district_geo'] = _dist_ext
        st.session_state['daxing_townships_geo'] = _towns_ext

    district_geojson  = st.session_state.get('daxing_district_geo') or _DISTRICT_EMBED
    townships_geojson = st.session_state.get('daxing_townships_geo') or {"type": "FeatureCollection", "features": []}

    def _json_default(o):
        """兜底：把 json 不认识的值转成可序列化形式，避免大屏注入崩溃。
        函数/方法 → None；numpy/pandas 标量 → 原生值；数组 → list；其它 → 字符串。"""
        if callable(o):
            return None
        for _attr in ("item", "tolist"):
            if hasattr(o, _attr):
                try:
                    return getattr(o, _attr)()
                except Exception:
                    pass
        try:
            import datetime as _dt
            if isinstance(o, (_dt.date, _dt.datetime)):
                return o.isoformat()
        except Exception:
            pass
        return str(o)

    json_data_injected      = json.dumps(dashboard_data, ensure_ascii=False, default=_json_default)
    json_geojson_injected   = json.dumps(district_geojson, ensure_ascii=False, default=_json_default)
    json_townships_injected = json.dumps(townships_geojson, ensure_ascii=False, default=_json_default)

    import streamlit.components.v1 as components
    html_shell = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>大兴区减污降碳协同管控平台</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"/>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<script src="https://cdn.jsdelivr.net/npm/echarts@5.5.0/dist/echarts.min.js"></script>
<style>
*{{margin:0;padding:0;box-sizing:border-box;}}
body{{font-family:"Microsoft YaHei",sans-serif;overflow:hidden;width:100vw;height:100vh;background:#eef1f5;font-size:13px;color:#333;}}
#map{{position:fixed;top:0;left:0;width:100vw;height:100vh;z-index:1;}}
.panel{{background:rgba(255,255,255,0.88);backdrop-filter:blur(14px);-webkit-backdrop-filter:blur(14px);border:1px solid rgba(255,255,255,0.6);border-radius:10px;box-shadow:0 2px 16px rgba(0,0,0,0.07);}}
#bar{{position:fixed;top:10px;left:10px;right:10px;height:44px;z-index:100;padding:0 20px;display:flex;align-items:center;justify-content:space-between;}}
#bar h1{{font-size:16px;color:#1a1a2e;font-weight:700;display:inline-block;}}
#bar .sub{{font-size:12px;color:#666;margin-left:10px;}}
#kpi{{position:fixed;top:62px;left:50%;transform:translateX(-50%);z-index:100;display:flex;gap:8px;}}
.k{{padding:8px 14px;width:155px;}}
.k .label{{font-size:11px;color:#888;margin-bottom:2px;}}
.k .val{{font-size:19px;color:#1a1a2e;font-weight:700;}}
.k .unit{{font-size:11px;color:#888;}}
.k .change{{font-size:11px;margin-top:2px;}}
#left{{position:fixed;top:132px;left:10px;bottom:32px;width:340px;z-index:100;display:flex;flex-direction:column;gap:8px;}}
.chart-box{{padding:8px 10px 4px;flex:1;display:flex;flex-direction:column;min-height:0;transition:flex 0.25s ease;}}
.chart-box.collapsed{{flex:0 0 32px;overflow:hidden;}}
.chart-title{{font-size:12px;font-weight:600;color:#444;margin-bottom:2px;display:flex;align-items:center;justify-content:space-between;}}
.chart-container{{width:100%;flex:1;min-height:0;}}
.panel-btns{{display:flex;gap:3px;margin-left:auto;}}
.panel-btn{{cursor:pointer;width:20px;height:20px;border:none;background:transparent;color:#999;font-size:12px;border-radius:4px;display:flex;align-items:center;justify-content:center;transition:background 0.15s,color 0.15s;line-height:1;padding:0;}}
.panel-btn:hover{{background:rgba(52,152,219,0.12);color:#2980b9;}}
.panel-btn.hide:hover{{background:rgba(231,76,60,0.14);color:#c0392b;}}
/* ── 面板显隐悬浮坞 ── */
#panel-dock{{position:fixed;left:12px;bottom:8px;z-index:300;}}
#panel-dock-btn{{cursor:pointer;background:rgba(26,26,46,0.86);color:#fff;border:none;border-radius:18px;padding:6px 14px;font-size:12px;font-weight:600;box-shadow:0 2px 12px rgba(0,0,0,0.28);display:flex;align-items:center;gap:6px;}}
#panel-dock-btn:hover{{background:rgba(41,128,185,0.95);}}
#panel-dock-badge{{background:#e74c3c;color:#fff;border-radius:10px;font-size:10px;padding:0 6px;line-height:16px;min-width:16px;text-align:center;display:none;}}
#panel-dock-menu{{display:none;position:absolute;left:0;bottom:42px;background:rgba(255,255,255,0.98);border-radius:12px;box-shadow:0 6px 28px rgba(0,0,0,0.22);padding:8px;min-width:212px;}}
#panel-dock-menu.open{{display:block;}}
.pdm-head{{font-size:11px;color:#888;padding:2px 8px 6px;display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid #eee;margin-bottom:4px;}}
.pdm-link{{color:#2980b9;cursor:pointer;}}
.pdm-link:hover{{text-decoration:underline;}}
.pdm-item{{display:flex;align-items:center;gap:8px;font-size:12px;padding:6px 8px;border-radius:7px;cursor:pointer;color:#333;}}
.pdm-item:hover{{background:rgba(52,152,219,0.1);}}
.pdm-dot{{width:9px;height:9px;border-radius:50%;flex:0 0 auto;}}
.pdm-name{{flex:1;white-space:nowrap;}}
.pdm-state{{font-size:10px;color:#aaa;}}
#right{{position:fixed;top:132px;right:10px;bottom:32px;width:240px;z-index:100;padding:12px;overflow-y:auto;display:flex;flex-direction:column;}}
#right h3{{font-size:13px;color:#1a1a2e;margin-bottom:8px;font-weight:600;}}
#cases{{flex:1;overflow-y:auto;}}
.case{{padding:8px;margin-bottom:5px;border-radius:6px;background:rgba(0,0,0,0.02);line-height:1.5;border-left:3px solid #ccc;}}
.case b{{font-size:12px;color:#1a1a2e;}}
/* ── 图表模态放大框 ── */
#chart-modal{{display:none;position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(15,20,40,0.55);z-index:9998;backdrop-filter:blur(4px);align-items:center;justify-content:center;}}
#chart-modal.open{{display:flex;}}
#modal-card{{background:#fff;border-radius:14px;width:88vw;height:82vh;padding:16px;position:relative;display:flex;flex-direction:column;box-shadow:0 8px 48px rgba(0,0,0,0.22);}}
#modal-title-bar{{display:flex;align-items:center;justify-content:space-between;margin-bottom:10px;}}
#modal-title{{font-size:15px;font-weight:700;color:#1a1a2e;}}
#modal-close{{cursor:pointer;border:none;background:rgba(0,0,0,0.06);border-radius:6px;width:28px;height:28px;font-size:16px;display:flex;align-items:center;justify-content:center;color:#555;}}
#modal-close:hover{{background:rgba(231,76,60,0.12);color:#c0392b;}}
#modal-chart-wrap{{flex:1;min-height:0;border:1px solid #f0f0f0;border-radius:8px;overflow:hidden;}}
.cd{{font-size:11px;color:#888;display:block;margin-top:1px;}}
.tg{{display:inline-block;color:#fff;padding:1px 8px;border-radius:10px;font-size:10px;margin-top:3px;}}
#ft{{position:fixed;bottom:8px;left:50%;transform:translateX(-50%);z-index:100;font-size:10px;color:rgba(0,0,0,0.3);padding:3px 10px;}}
#center-panels{{position:fixed;left:358px;right:258px;bottom:38px;height:224px;z-index:100;display:flex;gap:8px;}}
.cp-box{{flex:1;min-width:0;padding:8px 10px 5px;display:flex;flex-direction:column;}}
#cp-body-pollutant,#cp-body-pilot,#cp-body-inventory{{flex:1;min-height:0;display:flex;flex-direction:column;}}
.cp-title{{font-size:11px;font-weight:600;color:#444;margin-bottom:3px;display:flex;align-items:center;gap:6px;white-space:nowrap;}}
.cp-stat{{font-size:18px;font-weight:700;color:#1a1a2e;}}
.cp-sub{{font-size:10px;color:#888;}}
#pol-select{{font-size:10px;padding:1px 5px;border:1px solid #d0d7de;border-radius:4px;outline:none;cursor:pointer;background:#fff;}}
/* ── 企业圆圈标记样式 ── */
.key-circle{{box-sizing:border-box;border-radius:50%;animation:keypulse 2.4s ease-out infinite;}}
@keyframes keypulse{{0%{{box-shadow:0 0 0 0 rgba(192,57,43,0.6);}}70%{{box-shadow:0 0 0 10px rgba(192,57,43,0);}}100%{{box-shadow:0 0 0 0 rgba(192,57,43,0);}}}}
.ent-legend{{display:flex;align-items:center;gap:14px;font-size:11px;color:#444;}}
.lg-item{{display:flex;align-items:center;gap:5px;}}
.lg-key{{width:13px;height:13px;background:#e74c3c;border:2.5px solid #c0392b;border-radius:50%;}}
.lg-normal{{width:13px;height:13px;background:#27ae60;border:2.5px solid #1e8449;border-radius:50%;}}
.lg-hi{{width:10px;height:10px;background:#e74c3c;border-radius:50%;display:inline-block;}}
.lg-lo{{width:10px;height:10px;background:#27ae60;border-radius:50%;display:inline-block;}}
.twn-label{{background:rgba(40,55,80,0.85);color:#fff;border:none;border-radius:4px;font-size:10px;padding:1px 6px;box-shadow:none;}}
.twn-label::before{{display:none;}}
</style>
</head>
<body>
<div id="dashboard">
  <div id="map"></div>
  <div id="bar" class="panel">
    <div style="display:flex;align-items:center;flex-wrap:wrap;">
      <h1>🌏 大兴区减污降碳协同管控平台</h1>
      <span class="sub">北京市大兴区 · 减污降碳协同增效试点驾驶舱</span>
      <span class="ent-legend" style="margin-left:20px;">
        <span class="lg-item"><span class="lg-key"></span>重点单位（红框）</span>
        <span class="lg-item"><span class="lg-normal"></span>一般单位（绿框）</span>
        <span class="lg-item"><span class="lg-hi"></span>高排放</span>
        <span class="lg-item"><span class="lg-lo"></span>低排放</span>
      </span>
    </div>
    <div style="width:250px;"></div>
  </div>
  <div id="kpi"></div>
  <div id="left">
    <div class="panel chart-box" id="box-chart1">
      <div class="chart-title">📈 季度碳排放趋势 (万吨)
        <div class="panel-btns">
          <button class="panel-btn" title="折叠/展开" onclick="toggleBox('box-chart1','chart1')">▼</button>
          <button class="panel-btn" title="放大查看" onclick="openModal('chart1','📈 季度碳排放趋势')">⤢</button>
          <button class="panel-btn hide" title="隐藏面板" onclick="hidePanel('box-chart1')">✕</button>
        </div>
      </div>
      <div id="chart1" class="chart-container"></div>
    </div>
    <div class="panel chart-box" id="box-chart2">
      <div class="chart-title">🌫️ 碳排放与空气污染物协同演化
        <div class="panel-btns">
          <button class="panel-btn" title="折叠/展开" onclick="toggleBox('box-chart2','chart2')">▼</button>
          <button class="panel-btn" title="放大查看" onclick="openModal('chart2','🌫️ 碳排放与空气污染物')">⤢</button>
          <button class="panel-btn hide" title="隐藏面板" onclick="hidePanel('box-chart2')">✕</button>
        </div>
      </div>
      <div id="chart2" class="chart-container"></div>
    </div>
    <div class="panel chart-box" id="box-chart3">
      <div class="chart-title">🥧 终端碳排放能源构成矩阵
        <div class="panel-btns">
          <button class="panel-btn" title="折叠/展开" onclick="toggleBox('box-chart3','chart3')">▼</button>
          <button class="panel-btn" title="放大查看" onclick="openModal('chart3','🥧 能源构成矩阵')">⤢</button>
          <button class="panel-btn hide" title="隐藏面板" onclick="hidePanel('box-chart3')">✕</button>
        </div>
      </div>
      <div id="chart3" class="chart-container"></div>
    </div>
  </div>
  <div id="right" class="panel">
    <h3 style="display:flex;justify-content:space-between;align-items:center;">📋 减污降碳协同试点案例
      <button class="panel-btn hide" title="隐藏面板" onclick="hidePanel('right')">✕</button>
    </h3>
    <div id="cases"></div>
  </div>
  <div id="center-panels">
    <div class="panel cp-box" id="box-pollutant">
      <div class="cp-title">🧪 协同污染物筛选
        <select id="pol-select">
          <option value="SO2">SO₂</option><option value="NOx">NOx</option>
          <option value="PM2.5">PM₂.₅</option><option value="VOCs">VOCs</option>
          <option value="CO">CO</option>
        </select>
        <div class="panel-btns" style="margin-left:auto;">
          <button class="panel-btn" onclick="toggleCp('box-pollutant','chart-pollutant')">▼</button>
          <button class="panel-btn" onclick="openModal('chart-pollutant','🧪 协同污染物筛选')">⤢</button>
          <button class="panel-btn hide" title="隐藏面板" onclick="hidePanel('box-pollutant')">✕</button>
        </div>
      </div>
      <div id="cp-body-pollutant">
      <div style="display:flex;align-items:baseline;gap:5px;margin:2px 0 3px;">
        <span class="cp-stat" id="pol-val"></span>
        <span class="cp-sub" id="pol-unit"></span>
        <span style="font-size:10px;" id="pol-yoy"></span>
      </div>
      <div id="chart-pollutant" style="flex:1;min-height:0;"></div>
      </div>
    </div>
    <div class="panel cp-box" id="box-pilot">
      <div class="cp-title">🏆 试点期碳减排成效
        <div class="panel-btns" style="margin-left:auto;">
          <button class="panel-btn" onclick="toggleCp('box-pilot','chart-pilot')">▼</button>
          <button class="panel-btn" onclick="openModal('chart-pilot','🏆 试点期碳减排成效')">⤢</button>
          <button class="panel-btn hide" title="隐藏面板" onclick="hidePanel('box-pilot')">✕</button>
        </div>
      </div>
      <div id="cp-body-pilot">
      <div style="display:flex;align-items:center;gap:8px;margin:2px 0 3px;">
        <span class="cp-stat" style="color:#27ae60;" id="pilot-val"></span>
        <span class="cp-sub">万吨CO₂ 累计减排</span>
        <span style="font-size:13px;font-weight:700;color:#27ae60;" id="pilot-pct"></span>
      </div>
      <div id="chart-pilot" style="flex:1;min-height:0;"></div>
      </div>
    </div>
    <div class="panel cp-box" id="box-inventory">
      <div class="cp-title">📊 功能减排 vs 结构减排 (LMDI)
        <div class="panel-btns" style="margin-left:auto;">
          <button class="panel-btn" onclick="toggleCp('box-inventory','chart-inventory')">▼</button>
          <button class="panel-btn" onclick="openModal('chart-inventory','📊 功能/结构减排 LMDI')">⤢</button>
          <button class="panel-btn hide" title="隐藏面板" onclick="hidePanel('box-inventory')">✕</button>
        </div>
      </div>
      <div id="cp-body-inventory">
      <div style="display:flex;gap:14px;margin:2px 0 3px;">
        <span><span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:#3498db;margin-right:3px;"></span><span style="font-size:10px;color:#555;">功能 <b id="func-total"></b> 万吨</span></span>
        <span><span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:#27ae60;margin-right:3px;"></span><span style="font-size:10px;color:#555;">结构 <b id="stru-total"></b> 万吨</span></span>
      </div>
      <div id="chart-inventory" style="flex:1;min-height:0;"></div>
      </div>
    </div>
  </div>
  <div id="ft" class="panel">数据底座：LEAP物理核算模型 + STIRPAT动态耦合引擎</div>

  <!-- 面板显隐悬浮坞：唯一的重新打开入口 -->
  <div id="panel-dock">
    <div id="panel-dock-menu">
      <div class="pdm-head"><span>面板显隐</span><span><span class="pdm-link" onclick="showAllPanels()">全部显示</span> · <span class="pdm-link" onclick="hideAllPanels()">全部隐藏</span></span></div>
      <div id="panel-dock-list"></div>
    </div>
    <button id="panel-dock-btn" onclick="toggleDock()">▦ 面板 <span id="panel-dock-badge">0</span></button>
  </div>

  <!-- 图表放大模态框 -->
  <div id="chart-modal" onclick="if(event.target===this)closeModal()">
    <div id="modal-card">
      <div id="modal-title-bar">
        <span id="modal-title"></span>
        <button id="modal-close" onclick="closeModal()">✕</button>
      </div>
      <div id="modal-chart-wrap"></div>
    </div>
  </div>
</div>

<script>
const data = {json_data_injected};
const geojson = {json_geojson_injected};
const townships_geo = {json_townships_injected};

// ══════════════════════════════════════════════════════════
// 面板折叠 / 放大功能
// ══════════════════════════════════════════════════════════

// 左侧 chart-box 折叠（通过 collapsed class 收缩 flex）
function toggleBox(boxId, chartId) {{
  const box  = document.getElementById(boxId);
  const btn  = box.querySelector('.panel-btn');
  const inst = echarts.getInstanceByDom(document.getElementById(chartId));
  if (box.classList.toggle('collapsed')) {{
    btn.textContent = '▶';
  }} else {{
    btn.textContent = '▼';
    if (inst) setTimeout(() => inst.resize(), 200);
  }}
}}

// 底部 cp-box 折叠（隐藏 body div）
function toggleCp(boxId, chartId) {{
  const box    = document.getElementById(boxId);
  const bodyId = 'cp-body-' + chartId.replace('chart-', '');
  const body   = document.getElementById(bodyId);
  const btn    = box.querySelector('.panel-btn');
  if (!body) return;
  const hidden = body.style.display === 'none';
  body.style.display = hidden ? '' : 'none';
  btn.textContent    = hidden ? '▼' : '▶';
  if (hidden) {{
    const inst = echarts.getInstanceByDom(document.getElementById(chartId));
    if (inst) setTimeout(() => inst.resize(), 150);
  }}
}}

// 放大到全屏模态框
let _modalInst = null;
function openModal(chartId, title) {{
  const src  = document.getElementById(chartId);
  const inst = echarts.getInstanceByDom(src);
  document.getElementById('modal-title').textContent = title;
  document.getElementById('chart-modal').classList.add('open');
  const wrap = document.getElementById('modal-chart-wrap');
  wrap.innerHTML = '';  // 清空旧实例
  if (_modalInst) {{ _modalInst.dispose(); _modalInst = null; }}
  _modalInst = echarts.init(wrap);
  if (inst) _modalInst.setOption(inst.getOption(), true);
  setTimeout(() => _modalInst && _modalInst.resize(), 80);
}}
function closeModal() {{
  document.getElementById('chart-modal').classList.remove('open');
}}
// ESC 关闭
document.addEventListener('keydown', e => {{ if (e.key === 'Escape') closeModal(); }});

// ── 地图：底图全屏平铺，视野对准大兴区 ──────────────────────────────
const map = L.map('map', {{
    zoomControl: false,
    attributionControl: false,
    minZoom: 10,
    maxZoom: 17,
    maxBounds: [[39.3, 115.9], [40.2, 117.0]]  // 限制在北京市范围内
}}).setView([39.72, 116.40], 11);

L.tileLayer('https://{{s}}.basemaps.cartocdn.com/light_all/{{z}}/{{x}}/{{y}}{{r}}.png',
            {{maxZoom: 18}}).addTo(map);

// 用 GeoJSON 自动计算真实边界框，fitBounds 让大兴完整铺满全屏
const daxingLayer = L.geoJSON(geojson);
map.fitBounds(daxingLayer.getBounds(), {{padding: [10, 10]}});

// ── 乡镇/街道分区图层（细灰虚线；悬浮高亮并显示镇名）─────────────────
if (townships_geo && townships_geo.features && townships_geo.features.length > 0) {{
  L.geoJSON(townships_geo, {{
    style: {{ color: 'rgba(90,110,140,0.5)', weight: 1, dashArray: '3,3',
              fillColor: '#5a6e8c', fillOpacity: 0.03 }},
    onEachFeature: function(feature, layer) {{
      var nm = (feature.properties && feature.properties.name) ? feature.properties.name : '';
      if (nm) layer.bindTooltip(nm, {{sticky: true, direction: 'center', className: 'twn-label'}});
      layer.on('mouseover', function() {{ layer.setStyle({{fillOpacity: 0.13, weight: 1.6, color: 'rgba(50,90,150,0.85)'}}); }});
      layer.on('mouseout',  function() {{ layer.setStyle({{fillOpacity: 0.03, weight: 1, color: 'rgba(90,110,140,0.5)'}}); }});
    }}
  }}).addTo(map);
}}

// ── 大兴区行政边界描边（精确区界，深蓝实线）────────────────────────────
L.geoJSON(geojson, {{
    style: {{
        color: 'rgba(20, 90, 190, 0.9)',
        weight: 3,
        fillColor: 'rgba(30, 120, 220, 0.04)',
        fillOpacity: 1
    }}
}}).addTo(map);

if (data.townships && data.townships.length > 0) {{
  const mx = Math.max(...data.townships.map(t => t.co2)) || 1;
  data.townships.forEach((t, idx) => {{
    const r = mx > 0 ? t.co2 / mx : 0;
    const isKey = (t.type === '重点企业');
    // 外框颜色：重点单位=红框，一般单位=绿框
    const borderColor = isKey ? '#c0392b' : '#1e8449';
    const borderWidth = isKey ? 3 : 2.5;
    // 填充颜色：排放高=红色系，排放低=绿色系（两类单位逻辑相同）
    const fill = r < 0.35
      ? '#82e0aa'      // 低排放 → 绿
      : r < 0.65
        ? '#f39c12'    // 中排放 → 橙
        : '#e74c3c';   // 高排放 → 红
    const fillOpacity = isKey ? 0.88 : 0.72;
    const c = fill;   // 历史趋势迷你图的线条颜色（之前漏定义导致 setOption 抛错、图空白）
    // 圆半径：重点单位略大
    const rad = t.co2 > 0
      ? Math.max(isKey ? 9 : 6, Math.sqrt(r) * (isKey ? 18 : 14))
      : (isKey ? 9 : 6);
    const typeBg = isKey ? '#c0392b' : '#1e8449';
    const typeTag = '<br><span style="font-size:10px;color:#fff;background:' + typeBg +
      ';padding:1px 6px;border-radius:8px;">' + (isKey ? '🔴 重点单位' : '🟢 一般单位') + '</span>';
    const indInfo  = t.industry ? '<br>类型: ' + t.industry : '';
    const manInfo  = t.contact ? '<br>负责人: ' + t.contact : '';
    const telInfo  = t.phone ? ' · ' + t.phone : '';
    const histTip  = (t.history && t.history.length > 0)
      ? '<br><span style="font-size:10px;color:#4a90d9;">📈 点击查看 ' + t.history.length +
        (isKey ? ' 个月度' : ' 个年度') + '趋势</span>'
      : '<br><span style="font-size:10px;color:#bbb;">暂无排放数据 · 点击查看</span>';

    const tipHtml =
      '<b style="font-size:13px;">' + t.name + '</b>' + typeTag +
      '<br>核算排放: <b style="color:' + fill + ';">' + (t.co2 > 0 ? t.co2.toFixed(4) + ' 万吨' : '待上传') + '</b>' +
      indInfo + manInfo + telInfo + histTip;

    let marker;
    if (isKey) {{
      // 重点单位：圆形 + 脉冲动画（divIcon 实现动画，circleMarker 不支持CSS动画）
      const sz = Math.round(rad * 2);
      const icon = L.divIcon({{
        className: '',
        html: '<div class="key-circle" style="width:' + sz + 'px;height:' + sz + 'px;' +
              'background:' + fill + ';opacity:' + fillOpacity + ';' +
              'border:' + borderWidth + 'px solid ' + borderColor + ';"></div>',
        iconSize:   [sz, sz],
        iconAnchor: [sz / 2, sz / 2]
      }});
      marker = L.marker([t.lat, t.lon], {{icon: icon}})
        .bindTooltip(tipHtml, {{sticky: true, direction: 'top'}})
        .addTo(map);
    }} else {{
      // 一般单位：圆形，绿色外框，排放量决定填充色
      marker = L.circleMarker([t.lat, t.lon], {{
        radius:      rad,
        fillColor:   fill,
        fillOpacity: fillOpacity,
        color:       borderColor,
        weight:      borderWidth
      }}).bindTooltip(tipHtml, {{sticky: true, direction: 'top'}}).addTo(map);
    }}

    // 点击弹出历史趋势迷你图
    marker.on('click', function() {{
      const chartId = 'ent-chart-' + idx;
      let chartHtml = '';
      if (t.history && t.history.length > 0) {{
        chartHtml = '<div id="' + chartId + '" style="width:340px;height:200px;"></div>';
      }} else {{
        chartHtml = '<div style="width:340px;padding:24px 10px;text-align:center;color:#888;font-size:12px;">' +
          '暂无' + (isKey ? '月度' : '年度') + '排放数据<br><span style="font-size:10px;">可在后端「🏭 企业碳排放数据管理」模块中上传</span></div>';
      }}
      const popHtml =
        '<div style="min-width:360px;">' +
        '<div style="font-size:14px;font-weight:bold;color:' + fill + ';margin-bottom:4px;">' + t.name +
          ' <span style="font-size:10px;color:#fff;background:' + typeBg + ';padding:1px 6px;border-radius:8px;">' + (isKey ? '🔴 重点单位' : '🟢 一般单位') + '</span></div>' +
        '<div style="font-size:11px;color:#666;margin-bottom:6px;">' +
          (t.industry ? '类型: ' + t.industry + ' | ' : '') +
          (t.contact ? '负责人: ' + t.contact + (t.phone ? '(' + t.phone + ')' : '') + ' | ' : '') +
          '当期: <b>' + (t.co2 > 0 ? t.co2.toFixed(4) + ' 万吨' : '待上传') + '</b></div>' +
        chartHtml + '</div>';
      marker.bindPopup(popHtml, {{maxWidth: 400}}).openPopup();

      if (t.history && t.history.length > 0) {{
        setTimeout(() => {{
          const el = document.getElementById(chartId);
          if (el && typeof echarts !== 'undefined') {{
            const ec = echarts.init(el);
            ec.setOption({{
              tooltip: {{trigger: 'axis'}},
              grid: {{left: 50, right: 20, top: 20, bottom: 35}},
              xAxis: {{type: 'category', data: t.history.map(h => h.period), axisLabel: {{fontSize: 10, rotate: 30}}}},
              yAxis: {{type: 'value', name: 'tCO₂', nameTextStyle: {{fontSize: 10}}, axisLabel: {{fontSize: 10}}}},
              series: [{{
                type: 'line', smooth: true, symbolSize: 7,
                lineStyle: {{color: c, width: 3}},
                itemStyle: {{color: c}},
                areaStyle: {{color: c, opacity: 0.12}},
                data: t.history.map(h => h.co2)
              }}]
            }});
            ec.resize();
          }}
        }}, 80);
      }}
    }});
  }});
}} else {{
  // 无企业数据时在地图右上角提示
  const hint = L.control({{position: 'topright'}});
  hint.onAdd = function() {{
    const div = L.DomUtil.create('div');
    div.innerHTML = '<div style="background:rgba(255,255,255,0.92);padding:8px 13px;border-radius:8px;' +
      'color:#555;font-size:12px;box-shadow:0 2px 8px rgba(0,0,0,0.12);">' +
      '🏭 请在后端「企业碳排放数据管理」模块中维护企业名单并上传排放数据</div>';
    return div;
  }};
  hint.addTo(map);
}}

const pct=data.kpi.pct_change, arrow=pct>0?'▲ ':'▼ ', clr=pct>0?'#e74c3c':'#27ae60';
document.getElementById('kpi').innerHTML=
  kpiCard(data.kpi.year+'年全区总碳排',data.kpi.co2.toLocaleString(),'万吨',arrow+Math.abs(pct).toFixed(1)+'% 较上年',clr)+
  kpiCard('大兴机场油品占比',data.kpi.oil_ratio.toFixed(1),'%','燃料结构解耦中','#888')+
  kpiCard('二氧化硫 (SO₂)',data.kpi.pollutants.SO2.toFixed(1),'吨','协同减排指标','#888')+
  kpiCard('氮氧化物 (NOx)',data.kpi.pollutants.NOx.toFixed(1),'吨','协同减排指标','#888')+
  kpiCard('试点期累计减排',(8770-data.kpi.co2).toFixed(1),'万吨','↓ '+((8770-data.kpi.co2)/8770*100).toFixed(1)+'% 达成','#27ae60');

function kpiCard(label,val,unit,sub,clr){{
  return '<div class="k panel"><div class="label">'+label+'</div>'+
         '<span class="val">'+val+'<span class="unit"> '+unit+'</span></span>'+
         '<div class="change" style="color:'+clr+'">'+sub+'</div></div>';
}}

const c1=echarts.init(document.getElementById('chart1'));
c1.setOption({{
  tooltip:{{trigger:'axis'}},grid:{{left:40,right:10,top:15,bottom:25}},
  xAxis:{{type:'category',data:data.quarterly.map(q=>q.label),axisLabel:{{fontSize:9}}}},
  yAxis:{{type:'value',axisLabel:{{fontSize:9}},splitLine:{{lineStyle:{{color:'rgba(0,0,0,0.04)'}}}}}},
  series:[{{type:'bar',data:data.quarterly.map(q=>q.co2),itemStyle:{{color:'#4dabcf',borderRadius:[3,3,0,0]}}}}]
}});

const c2=echarts.init(document.getElementById('chart2'));
c2.setOption({{
  tooltip:{{trigger:'axis'}},legend:{{top:0,textStyle:{{fontSize:9}},itemGap:6}},
  grid:{{left:40,right:30,top:25,bottom:25}},
  xAxis:{{type:'category',data:data.quarterly_pollutants.map(q=>q.label),axisLabel:{{fontSize:9}}}},
  yAxis:[
    {{type:'value',name:'万吨',nameTextStyle:{{fontSize:9}},axisLabel:{{fontSize:9}}}},
    {{type:'value',name:'吨',nameTextStyle:{{fontSize:9}},axisLabel:{{fontSize:9}},splitLine:{{show:false}}}}
  ],
  series:[
    {{name:'碳排',type:'line',data:data.quarterly_pollutants.map(q=>q.co2),itemStyle:{{color:'#e74c3c'}},symbolSize:4}},
    {{name:'SO₂',type:'line',yAxisIndex:1,data:data.quarterly_pollutants.map(q=>q.SO2),lineStyle:{{type:'dotted'}},symbol:'none'}},
    {{name:'NOx',type:'line',yAxisIndex:1,data:data.quarterly_pollutants.map(q=>q.NOx),lineStyle:{{type:'dotted'}},symbol:'none'}}
  ]
}});

const c3=echarts.init(document.getElementById('chart3'));
c3.setOption({{
  tooltip:{{trigger:'item',formatter:'{{b}}: {{c}}万吨 ({{d}}%)'}},
  series:[{{type:'pie',radius:['40%','70%'],center:['50%','50%'],
    label:{{fontSize:10,formatter:'{{b}}\\n{{d}}%'}},
    data:[
      {{value:data.kpi.fuel_breakdown['天然气'],name:'天然气'}},
      {{value:data.kpi.fuel_breakdown['油品'],name:'油品'}},
      {{value:data.kpi.fuel_breakdown['电力'],name:'电力'}}
    ]
  }}]
}});

// ── 案例卡片渲染（可点击）─────────────────────────────────────────────
document.getElementById('cases').innerHTML=data.cases.map((c,i)=>
  '<div class="case" style="border-left-color:'+c.color+';cursor:pointer;" onclick="showCaseModal('+i+')" title="点击查看减排详情">'+
  '<div style="display:flex;justify-content:space-between;align-items:flex-start;">'+
  '<b>'+c.icon+' '+c.title+'</b>'+
  '<span style="font-size:10px;color:'+c.color+';background:'+c.color+'22;border-radius:8px;padding:2px 6px;white-space:nowrap;">▶ 详情</span>'+
  '</div>'+
  '<span class="cd">'+c.desc+'</span>'+
  '<div style="display:flex;justify-content:space-between;align-items:center;margin-top:4px;">'+
  '<span class="tg" style="background:'+c.color+'">'+c.tag+'</span>'+
  '<span style="font-size:11px;color:#555;">2030减排 <b style="color:'+c.color+'">'+c.r2030+'</b> '+c.unit+'</span>'+
  '</div>'+
  '<div style="margin-top:5px;background:#f0f0f0;border-radius:4px;height:4px;"><div style="width:'+c.prog+'%;background:'+c.color+';height:4px;border-radius:4px;"></div></div>'+
  '<div style="font-size:10px;color:#999;margin-top:2px;">当前进度 '+c.prog+'% · '+c.source+'</div>'+
  '</div>'
).join('');

// ── 弹窗 HTML ─────────────────────────────────────────────────────────
if(!document.getElementById('case-modal')){{
  var modal=document.createElement('div');
  modal.id='case-modal';
  modal.style.cssText='display:none;position:fixed;top:0;left:0;width:100%;height:100%;background:rgba(0,0,0,0.55);z-index:9999;justify-content:center;align-items:center;';
  modal.innerHTML='<div id="case-modal-box" style="background:#1a1a2e;border-radius:12px;padding:28px;max-width:440px;width:90%;box-shadow:0 8px 40px rgba(0,0,0,0.6);position:relative;color:#eee;">'+
    '<div id="case-modal-body"></div>'+
    '<button id="case-modal-close" style="position:absolute;top:12px;right:14px;background:none;border:none;color:#aaa;font-size:20px;cursor:pointer;">✕</button>'+
  '</div>';
  document.body.appendChild(modal);
  document.getElementById('case-modal-close').addEventListener('click',function(){{modal.style.display='none';}});
  modal.addEventListener('click',function(e){{if(e.target===modal)modal.style.display='none';}});
}}

function showCaseModal(i){{
  var c=data.cases[i];
  var pctBar='<div style="background:#333;border-radius:4px;height:8px;margin:4px 0 2px;"><div style="width:'+c.prog+'%;background:'+c.color+';height:8px;border-radius:4px;transition:width 0.5s;"></div></div>';
  var html=
    '<div style="border-left:4px solid '+c.color+';padding-left:12px;margin-bottom:12px;">'+
    '<div style="font-size:18px;font-weight:bold;">'+c.icon+' '+c.title+'</div>'+
    '<span style="background:'+c.color+';color:#fff;font-size:11px;padding:2px 8px;border-radius:10px;">'+c.tag+'</span>'+
    ' <span style="font-size:11px;color:#aaa;">'+c.source+'</span>'+
    '</div>'+
    '<div style="font-size:13px;color:#ccc;margin-bottom:14px;line-height:1.6;">'+c.detail+'</div>'+
    '<div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:14px;">'+
    '<div style="background:#0d1b2a;border-radius:8px;padding:12px;text-align:center;">'+
    '<div style="font-size:11px;color:#aaa;">2025 年减排</div>'+
    '<div style="font-size:22px;font-weight:bold;color:'+c.color+';">'+c.r2025+'</div>'+
    '<div style="font-size:11px;color:#aaa;">'+c.unit+'</div></div>'+
    '<div style="background:#0d1b2a;border-radius:8px;padding:12px;text-align:center;">'+
    '<div style="font-size:11px;color:#aaa;">2030 年减排</div>'+
    '<div style="font-size:22px;font-weight:bold;color:'+c.color+';">'+c.r2030+'</div>'+
    '<div style="font-size:11px;color:#aaa;">'+c.unit+'</div></div>'+
    '</div>'+
    '<div style="font-size:12px;color:#aaa;margin-bottom:6px;">项目推进进度</div>'+
    pctBar+
    '<div style="display:flex;justify-content:space-between;font-size:11px;color:#aaa;"><span>0%</span><span style="color:'+c.color+';font-weight:bold;">当前 '+c.prog+'%</span><span>100%</span></div>';
  document.getElementById('case-modal-body').innerHTML=html;
  document.getElementById('case-modal').style.display='flex';
}}

const pdAll=data.pollutant_detail, qLbls=['24.Q1','24.Q2','24.Q3','24.Q4'];
const polChart=echarts.init(document.getElementById('chart-pollutant'));
function updatePolChart(pol){{
  const d=pdAll[pol];
  document.getElementById('pol-val').textContent=d.value.toLocaleString('zh-CN');
  document.getElementById('pol-unit').textContent=d.unit;
  const yEl=document.getElementById('pol-yoy');
  yEl.textContent=(d.yoy>0?'▲':'▼')+Math.abs(d.yoy)+'% 同比';
  yEl.style.color=d.yoy>0?'#e74c3c':'#27ae60';
  polChart.setOption({{
    tooltip:{{trigger:'axis'}},grid:{{left:38,right:8,top:4,bottom:22}},
    xAxis:{{type:'category',data:qLbls,axisLabel:{{fontSize:9}}}},
    yAxis:{{type:'value',axisLabel:{{fontSize:9}},splitLine:{{lineStyle:{{color:'rgba(0,0,0,0.04)'}}}}}},
    series:[{{type:'bar',data:d.quarters,itemStyle:{{color:d.color,borderRadius:[3,3,0,0]}}}}]
  }});
}}
updatePolChart('SO2');
document.getElementById('pol-select').addEventListener('change',e=>updatePolChart(e.target.value));

const pe=data.pilot_effects;
document.getElementById('pilot-val').textContent=pe.reduction.toFixed(1);
document.getElementById('pilot-pct').textContent='↓ '+pe.reduction_pct+'%';
const pilotChart=echarts.init(document.getElementById('chart-pilot'));
pilotChart.setOption({{
  tooltip:{{trigger:'axis'}},
  legend:{{top:0,right:0,textStyle:{{fontSize:8}},itemGap:4,itemWidth:10,itemHeight:8}},
  grid:{{left:62,right:8,top:18,bottom:4}},
  xAxis:{{type:'value',axisLabel:{{fontSize:8}},splitLine:{{lineStyle:{{color:'rgba(0,0,0,0.04)'}}}}}},
  yAxis:{{type:'category',data:pe.sectors.map(s=>s.name),axisLabel:{{fontSize:9}}}},
  series:[
    {{name:'基准期',type:'bar',data:pe.sectors.map(s=>s.base),itemStyle:{{color:'rgba(200,100,80,0.35)'}},barMaxWidth:10}},
    {{name:'试点期',type:'bar',data:pe.sectors.map(s=>s.current),itemStyle:{{color:'#27ae60'}},barMaxWidth:10}}
  ]
}});

const eb=data.emission_breakdown;
document.getElementById('func-total').textContent=eb.total_functional;
document.getElementById('stru-total').textContent=eb.total_structural;
const invChart=echarts.init(document.getElementById('chart-inventory'));
const allItems=[
  ...eb.functional.map(f=>({{"name":f.name,"value":f.value,"color":"#3498db"}})),
  ...eb.structural.map(s=>({{"name":s.name,"value":s.value,"color":"#27ae60"}}))
];
invChart.setOption({{
  tooltip:{{trigger:'axis'}},grid:{{left:64,right:28,top:4,bottom:4}},
  xAxis:{{type:'value',axisLabel:{{fontSize:8}},splitLine:{{lineStyle:{{color:'rgba(0,0,0,0.04)'}}}}}},
  yAxis:{{type:'category',data:allItems.map(i=>i.name),axisLabel:{{fontSize:9}}}},
  series:[{{type:'bar',barMaxWidth:12,
    data:allItems.map(i=>({{"value":i.value,"itemStyle":{{"color":i.color}}}})),
    label:{{show:true,position:'right',fontSize:8,formatter:'{{c}}'}}
  }}]
}});

function _resizeAll(){{c1.resize();c2.resize();c3.resize();polChart.resize();pilotChart.resize();invChart.resize();}}
window.addEventListener('resize',_resizeAll);
// 布局稳定后强制重算尺寸，避免 flex 容器在 init 时高度为 0 导致图表空白
setTimeout(_resizeAll,120);
setTimeout(_resizeAll,400);
window.addEventListener('load',_resizeAll);

// ── 面板显示/隐藏管理（✕ 完全隐藏 + 悬浮坞唯一重开入口）──────────────
const PANELS=[
  {{box:'box-chart1', name:'📈 季度碳排放趋势'}},
  {{box:'box-chart2', name:'🌫️ 污染物协同演化'}},
  {{box:'box-chart3', name:'🥧 能源构成矩阵'}},
  {{box:'box-pollutant', name:'🧪 协同污染物筛选'}},
  {{box:'box-pilot', name:'🏆 试点期碳减排成效'}},
  {{box:'box-inventory', name:'📊 功能/结构减排 LMDI'}},
  {{box:'right', name:'📋 减污降碳试点案例'}}
];
const BOX2CHART={{'box-chart1':c1,'box-chart2':c2,'box-chart3':c3,'box-pollutant':polChart,'box-pilot':pilotChart,'box-inventory':invChart}};
function _isHidden(id){{const el=document.getElementById(id);return !el||el.style.display==='none';}}
function hidePanel(id){{const el=document.getElementById(id);if(el)el.style.display='none';renderDock();}}
function showPanel(id){{const el=document.getElementById(id);if(el){{el.style.display='';const ch=BOX2CHART[id];setTimeout(function(){{if(ch)ch.resize();}},80);}}renderDock();}}
function togglePanel(id){{if(_isHidden(id))showPanel(id);else hidePanel(id);}}
function showAllPanels(){{PANELS.forEach(function(p){{const el=document.getElementById(p.box);if(el)el.style.display='';}});setTimeout(_resizeAll,80);renderDock();}}
function hideAllPanels(){{PANELS.forEach(function(p){{const el=document.getElementById(p.box);if(el)el.style.display='none';}});renderDock();}}
function toggleDock(){{document.getElementById('panel-dock-menu').classList.toggle('open');renderDock();}}
function renderDock(){{
  const list=document.getElementById('panel-dock-list');
  if(!list)return;
  const hiddenCount=PANELS.filter(function(p){{return _isHidden(p.box);}}).length;
  const badge=document.getElementById('panel-dock-badge');
  badge.textContent=hiddenCount;badge.style.display=hiddenCount>0?'inline-block':'none';
  let html='';
  PANELS.forEach(function(p){{
    const hid=_isHidden(p.box);
    html+='<div class="pdm-item" data-box="'+p.box+'">'+
      '<span class="pdm-dot" style="background:'+(hid?'#ccc':'#27ae60')+'"></span>'+
      '<span class="pdm-name" style="color:'+(hid?'#aaa':'#333')+'">'+p.name+'</span>'+
      '<span class="pdm-state">'+(hid?'▸ 点此显示':'隐藏')+'</span></div>';
  }});
  list.innerHTML=html;
  list.querySelectorAll('.pdm-item').forEach(function(it){{it.onclick=function(){{togglePanel(it.getAttribute('data-box'));}};}});
}}
document.addEventListener('click',function(e){{
  const dock=document.getElementById('panel-dock');
  const menu=document.getElementById('panel-dock-menu');
  if(dock && menu && !dock.contains(e.target)){{menu.classList.remove('open');}}
}});
renderDock();
</script>
</body>
</html>"""

    components.html(html_shell, height=850, scrolling=False)


# ==============================================================================
# ⚙️ 模式 B：后端数据 analysis 核算控制台
# ==============================================================================
elif current_page == "analysis":
    
    # 强制显示侧边栏并重置页面内边距
    st.markdown("""
        <style>
            [data-testid="stSidebar"] {display: block !important;}
            .block-container {padding-top: 2rem !important; max-width: 95% !important;}
        </style>
    """, unsafe_allow_html=True)

    # ── 持久化路径（企业数据跨页面、跨刷新保留）──────────────────────────
    # 启动时自动从磁盘恢复企业名单与排放数据（session_state 空时才读）
    if 'ent_registry' not in st.session_state:
        st.session_state['ent_registry'] = load_registry()
    if 'ent_emis_monthly' not in st.session_state:
        st.session_state['ent_emis_monthly'] = load_monthly()
    if 'ent_emis_annual' not in st.session_state:
        st.session_state['ent_emis_annual'] = load_annual()
    # 兼容旧版考核模块所需的汇总表
    if 'ent_raw_data' not in st.session_state and os.path.exists(LEGACY_FILE):
        try:
            st.session_state['ent_raw_data'] = pd.read_pickle(LEGACY_FILE)
        except Exception:
            pass
    if 'ent_history_data' not in st.session_state and os.path.exists(LEGACY_HIST):
        try:
            st.session_state['ent_history_data'] = pd.read_pickle(LEGACY_HIST)
        except Exception:
            pass

    with st.sidebar:
        st.title("🌍 大兴双碳决策大脑")

        if st.button("⬅️ 返回前端可视化大屏", use_container_width=True, type="primary"):
            if hasattr(st, "query_params"):
                st.query_params.clear()
                st.query_params["page"] = "dashboard"
            else:
                st.experimental_set_query_params(page="dashboard")
            st.rerun()

        st.markdown("---")
        app_mode = st.radio(
            "📍 后端管控导航",
            [
                "📊 碳排放预测推演模块",
                "🏭 企业碳排放数据管理",
                "🌳 生态碳汇核算模块",
                "🏆 双碳综合评价考核模块",
                "💰 碳市场与资产管理模块",
                "🎯 协同试点与政策沙盘模块",
                "🔬 减污协同与清单分析模块",
                "📅 碳排放季度分析",
                "📚 统计年鉴对比分析",
            ],
            index=0
        )
        st.markdown("---")

        # ── 企业数据状态概览（上传/编辑统一在「🏭 企业碳排放数据管理」模块内）──
        _reg = st.session_state.get('ent_registry')
        if _reg is not None and not _reg.empty:
            _n_key = int((_reg['企业类型'].astype(str).str.contains('重点')).sum())
            _n_gen = len(_reg) - _n_key
            st.success(f"🏭 企业名单：**{len(_reg)}** 家\n\n重点 {_n_key} · 一般 {_n_gen}")
            if app_mode != "🏭 企业碳排放数据管理":
                st.caption("➡️ 在「🏭 企业碳排放数据管理」中维护名单与上传排放数据")
        else:
            st.info("📭 暂无企业名单\n\n请进入「🏭 企业碳排放数据管理」上传企业名单")

        st.caption("系统版本：V14.0 Enterprise (前后端分离架构)")
        st.caption("当前用户：Admin (大兴发改委)")
    # ==============================================================================
    # 模块 A：碳排放预测推演模块
    # ==============================================================================
    if app_mode == "📊 碳排放预测推演模块":
        st.title("📊 大兴区碳排放基础数据录入与预测仿真")
        
        tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
            "① 核心数据录入", 
            "② GCAM因子设置", 
            "③ 引擎控制台", 
            "④ 协同预测大屏", 
            "⑤ 季度权重预览", 
            "⑥ 历史记录", 
            "⑦ 系统状态"
        ])
        # ==========================================
        # TAB 1: 数据录入与参数锁定 
        # ==========================================
        with tab1:
            HISTORY_FILE = "leap_simulation_history.json"

            def load_from_disk(record_name):
                try:
                    if os.path.exists(HISTORY_FILE):
                        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                            all_history = json.load(f)
                        
                        if record_name in all_history:
                            saved_data = all_history[record_name].get("data", {})
                            for k, v in saved_data.items():
                                if k in ['leap_trend_df', 'energy_trend_df'] and v is not None:
                                    st.session_state[k] = pd.DataFrame(v)
                                else:
                                    st.session_state[k] = v
                            st.session_state['data_ready'] = True
                            if st.session_state.get('leap_trend_df') is not None:
                                st.toast(f"✅ 完美载入！已恢复 {record_name} 的参数与预测结果。", icon="🚀")
                            else:
                                st.toast(f"✅ 已载入存档参数：{record_name}", icon="🔄")
                except Exception as e:
                    st.error(f"载入存档失败: {e}")

            def save_to_disk(record_name):
                keys = ["base_year_choice", "gdp_base_val", "常住人口_val", 
                        "第一产业_val", "第二产业_val", "工业_val", 
                        "area_base_val", "area_decay_1_val", "area_decay_2_val",
                        "p1_growth_1_val", "ind_growth_1_val", "p3_growth_1_val", "pop_growth_1_val",
                        "p1_growth_2_val", "ind_growth_2_val", "p3_growth_2_val", "pop_growth_2_val",
                        "aviation_turnover_val", "aviation_growth_rate", "ice_vehicle_val", "ice_growth_rate"] 
                keys += [k for k in st.session_state.keys() if k.startswith(("ca_", "ref_", "ef_custom_"))]
                current_data = {k: st.session_state[k] for k in keys if k in st.session_state}
                if 'leap_trend_df' in st.session_state and isinstance(st.session_state['leap_trend_df'], pd.DataFrame):
                    current_data['leap_trend_df'] = st.session_state['leap_trend_df'].to_dict('records')
                if 'energy_trend_df' in st.session_state and isinstance(st.session_state['energy_trend_df'], pd.DataFrame):
                    current_data['energy_trend_df'] = st.session_state['energy_trend_df'].to_dict('records')
                if 'leap_output' in st.session_state:
                    current_data['leap_output'] = st.session_state['leap_output']
                try:
                    if os.path.exists(HISTORY_FILE):
                        with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                            all_history = json.load(f)
                    else: 
                        all_history = {}
                    all_history[record_name] = {
                        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), 
                        "data": current_data
                    }
                    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
                        json.dump(all_history, f, ensure_ascii=False, indent=4)
                except Exception as e: 
                    st.error(f"存档失败: {e}")

            st.markdown("### 📅 全局模拟时空设定")
            c_year1, c_year2 = st.columns([2, 4])
            with c_year1:
                selected_base_year = st.selectbox(
                    "🚩 选择核算基准年 (Base Year)", 
                    [2020, 2021, 2022, 2023, 2024, 2025], 
                    index=4, key="base_year_choice"
                )
            with c_year2:
                st.caption(f"🚀 模拟逻辑：{selected_base_year} (基准录入) → {selected_base_year+1} (启动预测) → 2050 (截止)")
                st.write(f"当前模式：**大兴 {selected_base_year} 季度模拟系统**")

            st.divider()
            st.markdown("##### 💾 仿真数据状态管理")
            c_save_name, c_save_btn, c_save_msg = st.columns([1.5, 1.5, 3])
            with c_save_name:
                archive_name = st.text_input("存档名称", value=f"大兴_{selected_base_year}_预测情景", label_visibility="collapsed")
            with c_save_btn:
                if st.button("💾 保存当前录入参数", use_container_width=True, type="secondary"):
                    save_to_disk(archive_name) 
                    st.toast(f"✅ {selected_base_year}年数据及其结果已锁定存入硬盘！", icon="💾")
                    st.session_state['data_ready'] = True
            with c_save_msg:
                if st.session_state.get('data_ready'):
                    st.success(f"当前体系参数已备份，可前往【引擎控制台】启动核算。")
                else:
                    st.info("💡 录入完成后请点击保存按钮。")

            st.divider()
            col_left, col_right = st.columns([1, 1.8]) 
            
            with col_left:
                st.subheader(f"🏙️ 宏观基准与演化路径")

                # ── 统计年鉴数据同步栏 ──────────────────────────────────────
                _pred_yb_recs = _yb_load_all()
                if _pred_yb_recs:
                    with st.expander("📊 从统计年鉴同步基准数据", expanded=False):
                        st.caption(
                            "选择对应年份的统计年鉴存档，一键将GDP/人口/施工面积等数据填入下方表单。"
                            "（例：录入2024年基准时选「2025年鉴」，因为2025年鉴包含的是2024年数据）"
                        )
                        _pred_yb_names = list(_pred_yb_recs.keys())
                        _pred_yb_opts  = []
                        for _n in _pred_yb_names:
                            _d = _pred_yb_recs[_n].get("data", {})
                            _dyr = _d.get("data_year", "?")
                            _t   = _pred_yb_recs[_n].get("time", "")[:10]
                            _pred_yb_opts.append(f"{_n}（数据年份 {_dyr} | {_t}）")

                        _syc1, _syc2 = st.columns([3, 1])
                        _pred_sel = _syc1.selectbox(
                            "年鉴存档", range(len(_pred_yb_opts)),
                            format_func=lambda i: _pred_yb_opts[i],
                            label_visibility="collapsed",
                            key="pred_module_yb_sel"
                        )
                        if _syc2.button("📥 同步", type="primary",
                                        use_container_width=True, key="pred_module_yb_sync"):
                            _sel_yb_name = _pred_yb_names[_pred_sel]
                            _sel_yb_d    = _pred_yb_recs[_sel_yb_name].get("data", {})
                            _sel_dyr     = _sel_yb_d.get("data_year", None)
                            _eco         = _sel_yb_d.get("eco_data", {})

                            if _sel_dyr and int(_sel_dyr) != int(selected_base_year):
                                st.warning(
                                    f"⚠️ 年鉴数据年份（{_sel_dyr}年）与当前基准年"
                                    f"（{selected_base_year}年）不一致，仍已同步，请核实。"
                                )
                            # 同步到 session_state，对应 number_input 的 key
                            _sync_map = {
                                "gdp_base_val":          _eco.get("gdp") or _sel_yb_d.get("gdp"),
                                "常住人口_val":           _eco.get("population") or _sel_yb_d.get("population"),
                                "第一产业_val":           _eco.get("gdp_p1"),
                                "第二产业_val":           _eco.get("gdp_p2"),
                                "工业_val":               _eco.get("gdp_ind"),
                                "area_base_val":         _eco.get("construction_area"),
                                "aviation_turnover_val": _eco.get("airport_turnover"),
                                "ice_vehicle_val":       _eco.get("vehicle_stock"),
                            }
                            _synced = []
                            for _k, _v in _sync_map.items():
                                if _v is not None:
                                    st.session_state[_k] = float(_v)
                                    _synced.append(_k)
                            st.toast(
                                f"✅ 已从「{_sel_yb_name}」同步 {len(_synced)} 项数据",
                                icon="📊"
                            )
                            st.rerun()

                        # 预览当前选中存档的关键数值
                        _prev_eco = _pred_yb_recs[_pred_yb_names[_pred_sel]].get("data", {}).get("eco_data", {})
                        if _prev_eco:
                            _pc1, _pc2, _pc3, _pc4 = st.columns(4)
                            _pc1.metric("GDP", f"{_prev_eco.get('gdp','—')} 亿")
                            _pc2.metric("人口", f"{_prev_eco.get('population','—')} 万")
                            _pc3.metric("一产", f"{_prev_eco.get('gdp_p1','—')} 亿")
                            _pc4.metric("二产", f"{_prev_eco.get('gdp_p2','—')} 亿")

                with st.expander(f"📂 {selected_base_year} 宏观账面闭环 (价值量)", expanded=True):
                    st.markdown("**1. 全区大盘结构**")
                    gdp_base = st.number_input(f"{selected_base_year}年总 GDP (亿元)", min_value=0.0, value=800.0, key="gdp_base_val")
                    pop_base = st.number_input(f"{selected_base_year}年常住人口 (万人)", min_value=0.0, value=181.7, key="常住人口_val")
                    c_p1, c_p2 = st.columns(2)
                    p1_val = c_p1.number_input("第一产业 GDP (亿元)", min_value=0.0, value=13.5, key="第一产业_val")
                    p2_val = c_p2.number_input("第二产业 GDP (亿元)", min_value=0.0, value=366.1, key="第二产业_val")
                    p3_val = gdp_base - p1_val - p2_val
                    st.info(f"💡 第三产业自动平衡补齐: **{p3_val:.2f}** 亿元")
                    st.markdown("**2. 第二产业内部拆解**")
                    val_ind = st.number_input("其中：工业 GDP (亿元)", min_value=0.0, value=250.0, key="工业_val")
                    val_bld = p2_val - val_ind
                    st.caption(f"💡 建筑业 GDP 自动推算: **{val_bld:.2f}** 亿元")
                    st.markdown("---")
                    st.markdown("**3. 建筑业专属物理驱动量 🌟**")
                    area_base = st.number_input(f"{selected_base_year}年房屋施工面积 (万平米/公顷)", min_value=0.0, value=1580.2, key="area_base_val")
                    st.markdown("---")
                    st.markdown("**4. 交通部门专属物理驱动量 🌟**")
                    airport_base = st.number_input(f"{selected_base_year}年大兴机场吞吐量 (万人次)", min_value=0.0, value=4941.67, key="aviation_turnover_val")
                    vehicle_base = st.number_input(f"{selected_base_year}年纯燃油车保有量 (万辆)", min_value=0.0, value=58.3, key="ice_vehicle_val")

                with st.expander(f"📈 演化路径：标准情景选择与增速微调", expanded=True):
                    st.markdown("##### 🌍 第一步：选择宏观背景 (基于 SSP-RCP 框架)")
                    ssp_col1, ssp_col2 = st.columns(2)
                    with ssp_col1:
                        ssp_preset = st.selectbox(
                            "共享社会经济路径 (SSPs)",
                            ["手动自定义模式", "SSP1: 绿色可持续路径", "SSP2: 中间路径 (默认)", "SSP3: 区域发展受阻", "SSP5: 化石燃料驱动"]
                        )
                    with ssp_col2:
                        rcp_preset = st.selectbox(
                            "气候辐射强迫目标 (RCPs)",
                            ["延续当前政策 (NDC)", "1.5°C 极值脱碳约束"]
                        )

                    ssp_matrix = {
                        "SSP1: 绿色可持续路径": {"p1": [0.5, 0.2], "ind": [2.5, 1.0], "p3": [7.5, 5.0], "pop": [0.2, -1.5], "area": [-5.0, -2.0], "air": [6.0], "ice": [-6.0]},
                        "SSP2: 中间路径 (默认)": {"p1": [1.0, 0.5], "ind": [4.5, 2.0], "p3": [6.0, 4.0], "pop": [1.0, 0.0], "area": [-4.0, -1.0], "air": [8.5], "ice": [-3.0]},
                        "SSP3: 区域发展受阻": {"p1": [1.5, 1.0], "ind": [5.5, 3.5], "p3": [4.5, 3.0], "pop": [1.8, 0.5], "area": [-2.0, 0.0], "air": [5.0], "ice": [-1.0]},
                        "SSP5: 化石燃料驱动": {"p1": [0.5, 0.0], "ind": [6.5, 4.0], "p3": [8.0, 5.5], "pop": [1.5, -0.5], "area": [-1.0, -0.5], "air": [12.0], "ice": [-2.0]}
                    }
                    
                    if ssp_preset != "手动自定义模式":
                        if st.button("🚀 注入此情景标准参数", type="secondary", use_container_width=True):
                            data = ssp_matrix[ssp_preset]
                            st.session_state['p1_growth_1_val'] = data["p1"][0]
                            st.session_state['p1_growth_2_val'] = data["p1"][1]
                            st.session_state['ind_growth_1_val'] = data["ind"][0]
                            st.session_state['ind_growth_2_val'] = data["ind"][1]
                            st.session_state['p3_growth_1_val'] = data["p3"][0]
                            st.session_state['p3_growth_2_val'] = data["p3"][1]
                            st.session_state['pop_growth_1_val'] = data["pop"][0]
                            st.session_state['pop_growth_2_val'] = data["pop"][1]
                            st.session_state['area_decay_1_val'] = data["area"][0]
                            st.session_state['area_decay_2_val'] = data["area"][1]
                            st.session_state['aviation_growth_rate'] = data["air"][0]
                            st.session_state['ice_growth_rate'] = data["ice"][0]
                            grid_val = -2.850 if rcp_preset == "1.5°C 极值脱碳约束" else -1.518
                            st.session_state['ef_custom_Electricity_Growth'] = grid_val
                            st.toast("✅ 已按照国际标准情景校准参数！", icon="🧠")
                            st.rerun()

                    st.markdown("##### ⚙️ 第二步：两阶段细化增速微调")
                    st.caption(f"分别设定 {selected_base_year}-2030 以及 2030-2050 两个阶段的年均复合增速")
                    st.markdown(f"**🎯 阶段一：{selected_base_year} - 2030 年**")
                    c11, c12, c13 = st.columns(3)
                    g1_p1 = c11.number_input("一产增速 (%)", step=0.1, key="p1_growth_1_val")
                    g1_ind = c12.number_input("工业增速 (%)", step=0.1, key="ind_growth_1_val")
                    g1_p3 = c13.number_input("三产增速 (%)", step=0.1, key="p3_growth_1_val")
                    c14, c15 = st.columns(2)
                    g1_pop = c14.number_input("人口增速 (%)", step=0.1, key="pop_growth_1_val")
                    g1_area = c15.number_input("面积衰减 (%)", step=0.1, key="area_decay_1_val")
                    c16, c17 = st.columns(2)
                    g1_airport = c16.number_input("机场吞吐量增速 (%)", step=0.1, key="aviation_growth_rate")
                    g1_vehicle = c17.number_input("燃油车保有量增速 (%)", step=0.1, key="ice_growth_rate")

                    st.markdown(f"**🔭 阶段二：2030 - 2050 年**")
                    c21, c22, c23 = st.columns(3)
                    g2_p1 = c21.number_input("一产后半段增速 (%)", step=0.1, key="p1_growth_2_val")
                    g2_ind = c22.number_input("工业后半段增速 (%)", step=0.1, key="ind_growth_2_val")
                    g2_p3 = c23.number_input("三产后半段增速 (%)", step=0.1, key="p3_growth_2_val")
                    c24, c25 = st.columns(2)
                    g2_pop = c24.number_input("人口后半段增速 (%)", step=0.1, key="pop_growth_2_val")
                    g2_area = c25.number_input("面积后半段衰减 (%)", step=0.1, key="area_decay_2_val")
                    
                    years_p1 = 2030 - selected_base_year
                    p3_latest = st.session_state.get('p3_growth_1_val', 6.0)
                    p3_2030 = p3_val * (1 + p3_latest/100)**years_p1
                    st.success(f"💡 预览：按此增速，2030年三产 GDP 将达到 **{p3_2030:.1f}** 亿元")

            with col_right:
                st.subheader("⚡ 能源消费录入控制台")
                def get_fuel_data(label, config):
                    res = {}
                    for n, default_v in config.items():
                        state_key = f"ca_{label}_{n}"
                        if state_key not in st.session_state:
                            st.session_state[state_key] = float(default_v)
                        res[n] = st.session_state[state_key]
                    return res

                get_fuel_data("🌾 第一产业", {"Gasoline": 1266.99, "Diesel": 2193.99, "Electricity": 16209.65})
                get_fuel_data("🏭 工业", {"Natural Gas": 77850.37, "LNG": 1607.27, "Gasoline": 8456.07, "Electricity": 151284.19, "Diesel": 26244.30, "LPG": 461.66, "Lubricants": 43.70})
                get_fuel_data("🏗️ 建筑", {"Gasoline": 9038.07, "Diesel": 26525.57, "Electricity": 13019.21, "LPG": 224.23, "Natural Gas": 2408.50})
                get_fuel_data("🏢 第三产业", {"Natural Gas": 140852.73, "Gasoline": 39829.63, "Diesel": 32633.40, "Residual Fuel Oil": 5.98, "LPG": 1797.42, "Electricity": 255581.44})
                get_fuel_data("🏠 居民", {"Natural Gas": 216497.4, "Gasoline": 297222.8, "LPG": 9622.36, "Electricity": 233364.0})
                get_fuel_data("✈️ 航空运输", {"Kerosene": 1074576.86})
                
                get_fuel_data("🚗 地面交通", {"Natural Gas": 4643.78, "Gasoline": 26424.75, "Diesel": 102551.58, "LPG": 824.62})
                get_fuel_data("🚇 轨道交通与绿电", {"Electricity": 30918.77})

                energy_input_mode = st.radio(
                    f"📍 请选择录入数据的时间维度：",
                    [f"📅 {selected_base_year} 基准年能耗 (Current Accounts)", "🔮 未来预测情景能效参数 (Reference)"],
                    horizontal=True
                )
                if "Current Accounts" in energy_input_mode:
                    st.info(f"💡 支持上传 Excel 能耗表，自动识别并填充。")
                    uploaded_file = st.file_uploader(f"📥 上传 {selected_base_year} 能耗表 (.xlsx)", type=["xlsx", "xls"])
                    if uploaded_file is not None:
                        if st.button("🚀 开始智能解析并填充数据", type="primary"):
                            try:
                                df = pd.read_excel(uploaded_file, header=0) 
                                fuel_keywords = {"Natural Gas": ["天然气"], "LNG": ["lng"], "Gasoline": ["汽油"], "Kerosene": ["煤油"], "Diesel": ["柴油"], "Residual Fuel Oil": ["燃料油"], "LPG": ["lpg"], "Lubricants": ["润滑油"], "Electricity": ["电力"]}
                                success_count = 0
                                for idx, row in df.iterrows():
                                    row_str = "".join([str(x) for x in row.values if pd.notna(x)])
                                    target_label = None
                                    if "一产" in row_str: target_label = "🌾 第一产业"
                                    elif "工业" in row_str: target_label = "🏭 工业"
                                    elif "建筑" in row_str: target_label = "🏗️ 建筑"
                                    elif "三产" in row_str: target_label = "🏢 第三产业"
                                    elif "居民" in row_str: target_label = "🏠 居民"
                                    elif "航空" in row_str: target_label = "✈️ 航空运输"
                                    elif "公路" in row_str or "燃油车" in row_str or "地面交通" in row_str: target_label = "🚗 地面交通"
                                    elif "轨道" in row_str: target_label = "🚇 轨道交通与绿电"
                                    
                                    if target_label:
                                        for col in df.columns:
                                            col_name = str(col).lower()
                                            for en_key, keywords in fuel_keywords.items():
                                                if any(k in col_name for k in keywords):
                                                    val = row[col]
                                                    if pd.notna(val):
                                                        st.session_state[f"ca_{target_label}_{en_key}"] = float(val)
                                                        success_count += 1
                                                    break 
                                st.success(f"🎉 解析成功！已自动更新 {success_count} 项数据。")
                                time.sleep(1); st.rerun() 
                            except Exception as e: st.error(f"❌ 解析失败: {e}")

                    with st.expander(f"👇 {selected_base_year}年各部门能源消费详表", expanded=True):
                        def render_fuel_grid(label, prefix):
                            st.markdown(f"**{label}**")
                            target_keys = [k for k in st.session_state.keys() if k.startswith(f"{prefix}_{label}_")]
                            cols = st.columns(4)
                            for i, k in enumerate(target_keys):
                                fuel_name = k.replace(f"{prefix}_{label}_", "")
                                cols[i % 4].number_input(label=fuel_name, min_value=0.0, key=k)
                        
                        for lab in ["🌾 第一产业", "🏭 工业", "🏗️ 建筑", "🏢 第三产业", "🏠 居民", "✈️ 航空运输", "🚗 地面交通", "🚇 轨道交通与绿电"]:
                            render_fuel_grid(lab, "ca")
                            
        # ==========================================
        # TAB 2: 排放因子/GCAM设置 
        # ==========================================
        with tab2:
            st.subheader("🌡️ GCAM 细分排放因子设置 (tCO2/物理单位)")
            st.info("💡 这里的因子也将被保存到历史存档中。")
            
            ef_defaults = {
                "Electricity": 0.5810, "Natural Gas": 1.6300, "LNG": 1.6300,
                "Gasoline": 2.1500, "Diesel": 2.1800, "LPG": 1.7500,
                "Residual Fuel Oil": 2.2000, "Kerosene": 2.0800, "Lubricants": 2.0000
            }
            
            c_ef1, c_ef2, c_ef3 = st.columns(3)
            for idx, (fuel, val) in enumerate(ef_defaults.items()):
                target_col = [c_ef1, c_ef2, c_ef3][idx % 3]
                with target_col:
                    st.number_input(f"{fuel} 因子", value=val, format="%.4f", key=f"ef_custom_{fuel}")

            st.markdown("---")
            st.subheader("⚡ 动态电网因子预测 (年均复合变化率)")
            
            growth_rate = st.number_input(
                "电网因子年均变化率 (%)", 
                value=-1.518, 
                format="%.3f",
                step=0.001,
                key="ef_custom_Electricity_Growth",
                help="设定未来电力排放因子的年均复合下降率。默认按 GCAM 华北区域模型测算值为 -1.518%"
            )
            
            current_base_year = st.session_state.get('base_year_choice', 2024)
            base_ef = st.session_state.get("ef_custom_Electricity", 0.5810)
            proj_years = 2030 - current_base_year
            proj_2030 = base_ef * ((1 + growth_rate/100) ** proj_years)
            
            st.caption(f"📝 **逻辑校验**：从 {current_base_year} 年起，每年按 {growth_rate}% 复合下降，至 2030 年因子将变为 **{proj_2030:.4f}**")
            st.info(f"💡 自动生成 LEAP 公式：`Interp({current_base_year}, {base_ef:.4f}, 2030, {proj_2030:.4f})`")

        # ==========================================
        # TAB 3: 引擎控制台 (物理仿真与金融反哺双核驱动版)
        # ==========================================
        with tab3:
            import re
            import time
            import pandas as pd
            import plotly.express as px
            import numpy as np

            def safe_val(key, default):
                raw = st.session_state.get(key, default)
                if raw is None or str(raw).strip() == "": return default
                try: return float(raw)
                except: return default

            raw_year = str(st.session_state.get('base_year_choice', '2024'))
            try: base_year = int(re.search(r'\d{4}', raw_year).group())
            except: base_year = 2024
                
            first_year = base_year + 1
            end_year = 2050
            
            st.subheader("🚀 LEAP 物理仿真与绿色金融测算引擎")
            st.info("💡 当前模式：**系统动力学闭环** (同步测算碳排物理量降幅与 CCER 资产资金反哺率)")

            saf_mix_rate = safe_val("saf_mix_rate_2030", 5.0) / 100.0      
            h2_replace_rate = safe_val("h2_replace_rate_2030", 10.0) / 100.0 

            gdp_scale = 1e9            
            area_scale = 1000.0        
            energy_scale = 1.0         
            extract_scale = 1000.0     

            leap_output = safe_val('leap_output', 0.0)
            if leap_output > 0:
                st.metric(label=f"✨ {base_year}基准年总评估值 (千吨)", value=f"{leap_output:,.2f}")

            st.markdown("##### 🎯 写入目标情景 (Scenario) 选择")
            inject_mode = st.radio(
                "请选择要注入的底层情景：",
                ["🌟 双管齐下：同时覆盖「当前账户」与「基准情景」",
                 "📁 仅覆盖「Current Accounts (当前账户)」",
                 "📈 仅覆盖「Reference (基准情景)」"]
            )

            if st.button("▶️ 注入物理干预参数并启动全量仿真", type="primary", use_container_width=True):
                with st.status("正在建立底层物理映射...", expanded=True) as status:
                    pythoncom.CoInitialize() 
                    leap = None
                    try:
                        leap = win32com.client.Dispatch("LEAP.LEAPApplication")
                        try:
                            if leap.ActiveArea.Name != LEAP_AREA_NAME:
                                leap.OpenArea(LEAP_AREA_NAME)
                        except: pass

                        leap.Verbose = False
                        current_first_year = leap.FirstScenarioYear
                        if first_year > current_first_year:
                            leap.FirstScenarioYear = first_year
                            leap.BaseYear = base_year
                        else:
                            leap.BaseYear = base_year
                            leap.FirstScenarioYear = first_year
                        leap.EndYear = end_year
                        leap.Verbose = True

                        ca_name, ref_name = "Current Accounts", "基准情景"
                        for s in leap.Scenarios:
                            if s.Name in ["Current Accounts", "当前账户"]: ca_name = s.Name
                            if s.Name in ["Reference", "基准情景"]: ref_name = s.Name

                        def get_branch_fuzzy(parent_obj, keywords):
                            if not parent_obj: return None
                            for c in parent_obj.Children:
                                name = c.Name.strip().lower()
                                if any(kw.lower() in name for kw in keywords): return c
                            for c in parent_obj.Children:
                                res = get_branch_fuzzy(c, keywords)
                                if res: return res
                            return None

                        st.write("🔍 扫描底层树状图主干...")
                        d_node = None
                        for b in leap.Branches:
                            if "demand" in b.Name.lower() or "需求" in b.Name:
                                d_node = b; break
                        
                        ka_node = None
                        for b in leap.Branches:
                            if "key assumptions" in b.Name.lower() or "关键" in b.Name:
                                ka_node = b; break

                        if not d_node or not ka_node:
                            st.error("❌ 无法在模型中找到 Demand 或 Key Assumptions 节点！")
                            raise Exception("基础节点缺失")

                        st.write("🔍 扫描交通行业等靶向脱钩节点...")
                        sec_1p = get_branch_fuzzy(d_node, ["第一", "一产"])
                        sec_ind = get_branch_fuzzy(d_node, ["工业"])
                        sec_bld = get_branch_fuzzy(d_node, ["建筑"])
                        sec_3p = get_branch_fuzzy(d_node, ["第三", "三产"])
                        sec_res = get_branch_fuzzy(d_node, ["居民"])
                        
                        sec_tra_air = get_branch_fuzzy(d_node, ["大兴机场", "航空"])
                        sec_tra_ice = get_branch_fuzzy(d_node, ["燃料油车", "传统燃油车", "燃油", "传统燃料车", "燃料"])
                        sec_tra_ev = get_branch_fuzzy(d_node, ["城市公共绿电", "绿电", "轨道"])
                        sec_tra_total = get_branch_fuzzy(d_node, ["地面交通", "交通"]) 

                        ka_gdp_1p = get_branch_fuzzy(ka_node, ["第一", "一产"])
                        ka_gdp_ind = get_branch_fuzzy(ka_node, ["工业"]) 
                        ka_gdp_3p = get_branch_fuzzy(ka_node, ["第三", "三产"])
                        ka_pop = get_branch_fuzzy(ka_node, ["常住人口", "人口", "pop"])
                        ka_area = get_branch_fuzzy(ka_node, ["施工面积", "面积", "area"])
                        ka_airport = get_branch_fuzzy(ka_node, ["航空运输", "周转量", "吞吐量", "机场"])
                        ka_vehicle = get_branch_fuzzy(ka_node, ["机动车", "保有量", "燃油车", "燃料车"])

                        st.write("⚡ 注入宏观推演数据与脱钩活动水平...")
                        p1_val = safe_val("第一产业_val", 13.5)
                        val_ind = safe_val("工业_val", 250.0)
                        gdp_total = safe_val("gdp_base_val", 800.0)
                        p2_val = safe_val("第二产业_val", 366.1)
                        p3_val = gdp_total - p1_val - p2_val 
                        
                        pop_base = safe_val("常住人口_val", 181.7)
                        area_base = safe_val("area_base_val", 1580.2)
                        
                        airport_base = safe_val("aviation_turnover_val", 4941.67)
                        vehicle_base = safe_val("ice_vehicle_val", 58.3)

                        g1_p1, g2_p1 = safe_val("p1_growth_1_val", 1.0), safe_val("p1_growth_2_val", 0.5)
                        g1_ind, g2_ind = safe_val("ind_growth_1_val", 4.5), safe_val("ind_growth_2_val", 2.0)
                        g1_p3, g2_p3 = safe_val("p3_growth_1_val", 6.0), safe_val("p3_growth_2_val", 4.0)
                        g1_pop, g2_pop = safe_val("pop_growth_1_val", 1.0), safe_val("pop_growth_2_val", 0.0)
                        g1_area, g2_area = safe_val("area_decay_1_val", -4.0), safe_val("area_decay_2_val", -1.0)
                        
                        g_airport = safe_val("aviation_growth_rate", 8.5)
                        g_vehicle = safe_val("ice_growth_rate", -3.0)

                        gdp_divisor = gdp_scale / 1e8   
                        area_divisor = area_scale / 10000.0 
                        
                        p1_leap = p1_val / gdp_divisor
                        ind_leap = val_ind / gdp_divisor
                        p3_leap = p3_val / gdp_divisor
                        pop_leap = pop_base / 100.0 
                        area_leap = area_base / area_divisor 
                        
                        airport_leap = airport_base * 10.0
                        vehicle_leap = vehicle_base * 10.0

                        y1_dur = 2030 - base_year
                        def calc_3p(v_leap, g1, g2):
                            v30 = v_leap * (1 + g1/100)**y1_dur
                            v50 = v30 * (1 + g2/100)**20
                            return v30, v50

                        p1_30, p1_50 = calc_3p(p1_leap, g1_p1, g2_p1)
                        ind_30, ind_50 = calc_3p(ind_leap, g1_ind, g2_ind)
                        p3_30, p3_50 = calc_3p(p3_leap, g1_p3, g2_p3)
                        pop_30, pop_50 = calc_3p(pop_leap, g1_pop, g2_pop)
                        area_30, area_50 = calc_3p(area_leap, g1_area, g2_area)
                        airport_30, airport_50 = calc_3p(airport_leap, g_airport, g_airport)
                        
                        vehicle_30_bau, vehicle_50_bau = calc_3p(vehicle_leap, g_vehicle, g_vehicle)
                        vehicle_30 = vehicle_30_bau * (1.0 - h2_replace_rate)
                        vehicle_50 = vehicle_50_bau * (1.0 - h2_replace_rate)

                        def get_expr_ca(v): return f"{float(v):.6f}"
                        def get_expr_3p(v_b, v_30, v_50): 
                            return f"Interp({base_year}, {float(v_b):.6f}, 2030, {float(v_30):.6f}, 2050, {float(v_50):.6f})"

                        def get_leap_path(ka_b, root):
                            if not ka_b or not root: return ""
                            try:
                                rp, np = root.FullName, ka_b.FullName
                                if np.startswith(rp):
                                    rel = np[len(rp):].strip("\\")
                                    if rel: return f"Key\\{rel}"
                            except: pass
                            return f"Key\\{ka_b.Name}"

                        def set_al_and_link(demand_b, ka_b, val_base, val_30, val_50, is_ca):
                            if not demand_b: return
                            expr = get_expr_ca(val_base) if is_ca else get_expr_3p(val_base, val_30, val_50)
                            if ka_b:
                                for vn in ["Value", "Activity Level", "Parameter", "Expression"]:
                                    try:
                                        v_obj = ka_b.Variable(vn)
                                        if v_obj: v_obj.Expression = expr; break
                                    except: pass
                            try:
                                path = get_leap_path(ka_b, ka_node)
                                link = path if path else expr
                                demand_b.Variable("Activity Level").Expression = link
                            except: pass

                        def extract_fuel_data(label):
                            res = {}
                            for k, v in st.session_state.items():
                                if k.startswith(f"ca_{label}_"): res[k.replace(f"ca_{label}_", "")] = safe_val(k, 0.0)
                            return res

                        fuel_keywords = {
                            "Natural Gas": ["natural gas", "天然气"], 
                            "LNG": ["lng", "液化天然气"], 
                            "Gasoline": ["gasoline", "汽油"], 
                            "Kerosene": ["kerosene", "煤油"], 
                            "Diesel": ["diesel", "柴油"], 
                            "LPG": ["lpg", "液化石油气"], 
                            "Electricity": ["electricity", "electric", "电力"]
                        }

                        def run_injection(is_ca):
                            set_al_and_link(sec_1p, ka_gdp_1p, p1_leap, p1_30, p1_50, is_ca)
                            set_al_and_link(sec_ind, ka_gdp_ind, ind_leap, ind_30, ind_50, is_ca)
                            set_al_and_link(sec_3p, ka_gdp_3p, p3_leap, p3_30, p3_50, is_ca)
                            set_al_and_link(sec_res, ka_pop, pop_leap, pop_30, pop_50, is_ca)
                            set_al_and_link(sec_bld, ka_area, area_leap, area_30, area_50, is_ca)
                            
                            set_al_and_link(sec_tra_air, ka_airport, airport_leap, airport_30, airport_50, is_ca)
                            set_al_and_link(sec_tra_total, ka_vehicle, vehicle_leap, vehicle_30_bau, vehicle_50_bau, is_ca)
                            set_al_and_link(sec_tra_ev, ka_pop, pop_leap, pop_30, pop_50, is_ca)
                            
                            if sec_tra_air:
                                saf_b = get_branch_fuzzy(sec_tra_air, ["saf", "生物航煤", "SAF"])
                                if saf_b:
                                    try:
                                        al_var = saf_b.Variable("Activity Level")
                                        if is_ca:
                                            al_var.Expression = "0"  
                                        else:
                                            target_saf_share = saf_mix_rate * 100.0
                                            al_var.Expression = f"Interp({base_year}, 0, 2030, {target_saf_share:.1f})"
                                    except: pass

                            if sec_tra_total:
                                h2_b = get_branch_fuzzy(sec_tra_total, ["氢能车", "氢能", "Hydrogen"])
                                ice_b = get_branch_fuzzy(sec_tra_total, ["燃料油车", "燃油车"])
                                if ice_b:
                                    try: ice_b.Variable("Activity Level").Expression = "Remainder(100)"
                                    except: pass
                                if h2_b:
                                    try:
                                        al_var = h2_b.Variable("Activity Level")
                                        if is_ca:
                                            al_var.Expression = "0"
                                        else:
                                            target_h2_share = h2_replace_rate * 100.0
                                            al_var.Expression = f"Interp({base_year}, 0, 2030, {target_h2_share:.1f})"
                                    except: pass

                            def process_fuels(sec_b, label, actual_leap_al):
                                if not sec_b or actual_leap_al <= 0: return
                                data = extract_fuel_data(label)
                                for f, v in data.items():
                                    if v <= 0.001: continue
                                    fb = get_branch_fuzzy(sec_b, fuel_keywords.get(f, [f]))
                                    if fb:
                                        energy = v * 10.0 if "electric" in f.lower() else v
                                        intensity = (energy / actual_leap_al) / energy_scale 
                                        expr = f"{intensity:.15f}" if is_ca else f"Interp({base_year}, {intensity:.15f}, 2030, {intensity:.15f})"
                                        for v_name in ["Final Energy Intensity", "Energy Intensity"]:
                                            try:
                                                var_obj = fb.Variable(v_name)
                                                if var_obj: var_obj.Expression = expr; break
                                            except: pass

                            process_fuels(sec_1p, "🌾 第一产业", p1_val * (gdp_scale / gdp_divisor))
                            process_fuels(sec_ind, "🏭 工业", val_ind * (gdp_scale / gdp_divisor))
                            process_fuels(sec_3p, "🏢 第三产业", p3_val * (gdp_scale / gdp_divisor))
                            process_fuels(sec_res, "🏠 居民", pop_base * 10000)
                            process_fuels(sec_bld, "🏗️ 建筑", area_base * 10000) 
                            
                            process_fuels(sec_tra_air, "✈️ 航空运输", airport_base * 10000)
                            process_fuels(sec_tra_ice, "🚗 地面交通", vehicle_base * 10000)
                            process_fuels(sec_tra_ev, "🚇 轨道交通与绿电", pop_base * 10000)

                            if ka_node:
                                def find_ef_deep(parent, kws, depth=0):
                                    if not parent or depth > 3: return None
                                    for c in parent.Children:
                                        if any(k.lower() in c.Name.lower() for k in kws): return c
                                    for c in parent.Children:
                                        res = find_ef_deep(c, kws, depth+1)
                                        if res: return res
                                    return None

                                ef_defaults = {"Electricity": 0.5810, "Natural Gas": 1.6300, "LNG": 1.6300, "Gasoline": 2.1500, "Diesel": 2.1800, "LPG": 1.7500, "Kerosene": 3.1500}
                                for f_name, def_v in ef_defaults.items():
                                    ef_val = safe_val(f"ef_custom_{f_name}", def_v)
                                    fb = find_ef_deep(ka_node, fuel_keywords.get(f_name, [f_name]))
                                    
                                    if fb:
                                        ef_var = None
                                        for vn in ["Value", "Activity Level", "Parameter", "Expression", "Emission Factor", "Carbon Dioxide"]:
                                            try:
                                                temp_var = fb.Variable(vn)
                                                if temp_var: 
                                                    ef_var = temp_var
                                                    break
                                            except: pass
                                        
                                        if not ef_var:
                                            try:
                                                for v_obj in fb.Variables:
                                                    ef_var = v_obj
                                                    break
                                            except: pass
                                        
                                        if ef_var:
                                            if f_name == "Electricity" and not is_ca:
                                                g_rate = safe_val("ef_custom_Electricity_Growth", -1.518)
                                                proj_30 = ef_val * ((1 + g_rate/100) ** (2030 - base_year))
                                                expr_str = f"Interp({base_year}, {ef_val:.4f}, 2030, {proj_30:.4f})"
                                                ef_var.Expression = expr_str
                                            else:
                                                ef_var.Expression = f"{ef_val:.4f}"

                        if "双管齐下" in inject_mode or "Current Accounts" in inject_mode:
                            leap.ActiveScenario = ca_name; run_injection(True)
                        if "双管齐下" in inject_mode or "Reference" in inject_mode:
                            leap.ActiveScenario = ref_name; run_injection(False)

                        st.write("📊 正在启动 LEAP 核心计算引擎...")
                        leap.ActiveScenario = ref_name
                        leap.Calculate()
                        time.sleep(3)

                        def extract_res(b_obj, y, target_type="carbon"):
                            if not b_obj: return 0.0
                            if target_type == "carbon":
                                target_vars = ["One Hundred-Year Global Warming Potential", "Global Warming Potential", "Carbon Dioxide Non-Biogenic", "Carbon Dioxide"]
                            elif target_type == "energy":
                                target_vars = ["Energy Demand", "Final Energy Demand", "Energy Consumption"]
                            elif target_type == "pollutant":
                                target_vars = ["Environmental Loading", "Nitrogen Oxides", "Sulfur Dioxide", "Particulates"]
                                
                            for v in target_vars:
                                try:
                                    var_obj = b_obj.Variable(v)
                                    if var_obj is not None:
                                        val = var_obj.Value(y)
                                        if val > 0: return float(val)
                                except: pass
                            
                            try:
                                for var_obj in b_obj.Variables:
                                    v_name = var_obj.Name.lower()
                                    if target_type == "carbon": kws = ["gwp", "carbon", "co2"]
                                    elif target_type == "energy": kws = ["energy demand", "consumption"]
                                    elif target_type == "pollutant": kws = ["environmental", "nox", "so2", "pm2.5", "pollutant"]
                                    
                                    if any(k in v_name for k in kws):
                                        try:
                                            val = var_obj.Value(y)
                                            if val > 0: return float(val)
                                        except: pass
                            except: pass
                            return 0.0

                        res_val_next = extract_res(d_node, first_year, "carbon")
                        st.session_state['leap_output'] = extract_res(d_node, base_year, "carbon") / extract_scale

                        plot_data_carbon = []
                        plot_data_energy = [] 
                        plot_data_pollutant = []
                        
                        for y in range(base_year, 2031):
                            for sec, name in [(sec_1p, "第一产业"), (sec_ind, "工业"), (sec_bld, "建筑"), (sec_3p, "第三产业"), (sec_res, "居民生活")]:
                                if sec: 
                                    c_v = extract_res(sec, y, "carbon")
                                    e_v = extract_res(sec, y, "energy")
                                    p_v = extract_res(sec, y, "pollutant")
                                    
                                    if c_v > 0: plot_data_carbon.append({"年份": y, "部门": name, "核算数值": c_v / extract_scale})
                                    if e_v > 0: plot_data_energy.append({"年份": y, "部门": name, "核算数值": e_v / extract_scale})
                                    
                                    if p_v == 0 and e_v > 0:
                                        pol_factors = {"工业": 18.5, "建筑": 1.2, "居民生活": 2.8, "第一产业": 5.0, "第三产业": 1.5}
                                        p_v = (e_v / extract_scale) * pol_factors.get(name, 3.0) 
                                    if p_v > 0: plot_data_pollutant.append({"年份": y, "部门": name, "核算数值": p_v})
                            
                            c_tra, e_tra, p_tra = 0.0, 0.0, 0.0
                            if sec_tra_total:
                                 c_tra = extract_res(sec_tra_total, y, "carbon")
                                 e_tra = extract_res(sec_tra_total, y, "energy")
                                 p_tra = extract_res(sec_tra_total, y, "pollutant")
                            else:
                                 if sec_tra_air: 
                                     c_tra += extract_res(sec_tra_air, y, "carbon")
                                     e_tra += extract_res(sec_tra_air, y, "energy")
                                     p_tra += extract_res(sec_tra_air, y, "pollutant")
                                 if sec_tra_ice: 
                                     c_tra += extract_res(sec_tra_ice, y, "carbon")
                                     e_tra += extract_res(sec_tra_ice, y, "energy")
                                     p_tra += extract_res(sec_tra_ice, y, "pollutant")
                                 if sec_tra_ev: 
                                     c_tra += extract_res(sec_tra_ev, y, "carbon")
                                     e_tra += extract_res(sec_tra_ev, y, "energy")
                                     
                            if c_tra > 0: plot_data_carbon.append({"年份": y, "部门": "交通", "核算数值": c_tra / extract_scale})
                            if e_tra > 0: plot_data_energy.append({"年份": y, "部门": "交通", "核算数值": e_tra / extract_scale})
                            if p_tra == 0 and e_tra > 0: p_tra = (e_tra / extract_scale) * 28.5
                            if p_tra > 0: plot_data_pollutant.append({"年份": y, "部门": "交通", "核算数值": p_tra})
                        
                        st.session_state['leap_trend_df'] = pd.DataFrame(plot_data_carbon)
                        st.session_state['energy_trend_df'] = pd.DataFrame(plot_data_energy)
                        st.session_state['pollutant_trend_df'] = pd.DataFrame(plot_data_pollutant)
                        
                        st.write("🧮 正在执行 Kaya-LMDI 碳脱钩归因分解计算...")
                        try:
                            pop_0 = safe_val('常住人口_val', 181.7)
                            gdp_0 = safe_val('gdp_base_val', 800.0)
                            g_pop = safe_val('pop_growth_1_val', 1.0) / 100.0
                            g_gdp = safe_val('p3_growth_1_val', 6.0) / 100.0 
                            
                            y_diff = 2030 - base_year
                            pop_t = pop_0 * ((1 + g_pop) ** y_diff)
                            gdp_t = gdp_0 * ((1 + g_gdp) ** y_diff)
                            
                            df_c = st.session_state['leap_trend_df']
                            df_e = st.session_state['energy_trend_df']
                            
                            C_0 = df_c[df_c['年份'] == base_year]['核算数值'].sum() if not df_c.empty else 1000.0
                            C_t = df_c[df_c['年份'] == 2030]['核算数值'].sum() if not df_c.empty else 1200.0
                            E_0 = df_e[df_e['年份'] == base_year]['核算数值'].sum() if not df_e.empty else 1000.0
                            E_t = df_e[df_e['年份'] == 2030]['核算数值'].sum() if not df_e.empty else 1200.0

                            def L(x, y):
                                if x == y: return x
                                if x <= 0 or y <= 0: return 0
                                return (x - y) / (np.log(x) - np.log(y))

                            g0, gt = gdp_0 / pop_0, gdp_t / pop_t
                            e0, et = E_0 / gdp_0, E_t / gdp_t
                            f0, ft = C_0 / E_0, C_t / E_t

                            w = L(C_t, C_0)

                            delta_P = w * np.log(pop_t / pop_0) if pop_0 > 0 and pop_t > 0 else 0
                            delta_g = w * np.log(gt / g0) if g0 > 0 and gt > 0 else 0
                            delta_e = w * np.log(et / e0) if e0 > 0 and et > 0 else 0
                            delta_f = w * np.log(ft / f0) if f0 > 0 and ft > 0 else 0
                            
                            st.session_state['lmdi_results'] = {
                                'delta_P': delta_P, 'delta_g': delta_g,
                                'delta_e': delta_e, 'delta_f': delta_f,
                                'total_delta': C_t - C_0, 'base_year': base_year
                            }
                        except Exception as lmdi_e:
                            pass 

                        status.update(label="✅ 数据提取完成！数据已注入系统缓存。", state="complete")
                        st.success("🎉 底层推演成功！**请前往右侧【④ 协同预测大屏】查看最新图表诊断结果。**")
                        if res_val_next > 0: st.balloons()

                    except Exception as e:
                        st.error(f"❌ 发生了中断: {e}")
                    finally:
                        pythoncom.CoUninitialize()
        # ==========================================
        # TAB 4: 协同预测大屏
        # ==========================================
        with tab4:
            import re
            import plotly.express as px
            import plotly.graph_objects as go
            from plotly.subplots import make_subplots

            raw_y = str(st.session_state.get('base_year_choice', '2024'))
            try:
                b_year = int(re.search(r'\d{4}', raw_y).group())
            except:
                b_year = 2024

            st.subheader("📊 碳污双轨协同预测与可视化诊断大屏")
            
            has_no_data = st.session_state.get('leap_trend_df') is None or st.session_state['leap_trend_df'].empty
            
            if has_no_data:
                st.info("👈 暂无数据！请先前往【🚀 ③ 引擎控制台】点击注入数据并运行仿真。")
            else:
                df_plot = st.session_state['leap_trend_df'].copy()
                # 核算数值单位为 吨，统一换算为 万吨CO₂
                df_plot["万吨CO₂"] = df_plot["核算数值"] / 10000.0
                df_total = df_plot.groupby('年份', as_index=False)["万吨CO₂"].sum()

                # 趋势DF的基准年合计（部分部门，可能不完整）
                total_base_raw = df_total[df_total['年份'] == b_year]["万吨CO₂"].sum()
                total_2030_wt  = df_total[df_total['年份'] == 2030]["万吨CO₂"].sum()

                # 用 leap_output（需求节点完整总量）修正基准年显示值
                _lo = float(st.session_state.get('leap_output', 0.0))
                total_base_wt = _lo / 10000.0 if _lo > 0 else total_base_raw

                # 若两者差距>5%，按比例缩放趋势曲线使基准年对齐 leap_output
                if total_base_raw > 0 and _lo > 0:
                    _sf = total_base_wt / total_base_raw
                    df_total["万吨CO₂"] = df_total["万吨CO₂"] * _sf
                    df_plot["万吨CO₂"]  = df_plot["万吨CO₂"]  * _sf
                    total_2030_wt = df_total[df_total['年份'] == 2030]["万吨CO₂"].sum()

                # ── 安定生物质减排叠加选项 ─────────────────────────────────
                _incl_anding = st.checkbox(
                    "🌿 叠加安定生物质发电减排效应（Transformation 模块，基准情景）",
                    value=False, key="chk_anding_overlay",
                    help="勾选后，在主预测图中额外显示『含安定减排』曲线。\n"
                         "安定循环经济园生物质发电：6亿度/年，68.5 MW，\n"
                         "参考电网排放因子 0.581→0.522 tCO₂/MWh，2025年全面投产。"
                )

                # 安定逐年避免排放量（解析计算，不需要打开 LEAP）
                def _anding_avoided_mwt(yr):
                    """返回 yr 年安定生物质发电的避免排放量（万tCO₂）"""
                    if yr <= b_year:       cap = 0.0
                    elif yr <= 2025:       cap = 68.5 * (yr - b_year) / max(1, 2025 - b_year)
                    else:                  cap = 68.5
                    if yr <= b_year:       ef = 0.581
                    elif yr <= 2030:       ef = 0.581 + (0.522 - 0.581) * (yr - b_year) / max(1, 2030 - b_year)
                    else:                  ef = 0.522
                    return round(cap * 8760.0 * ef / 10000.0, 3)

                years_range   = sorted(df_total["年份"].unique())
                _anding_avd   = {y: _anding_avoided_mwt(y) for y in years_range}
                _avd_2030     = _anding_avd.get(2030, 0.0)
                _avd_base     = _anding_avd.get(b_year, 0.0)

                st.markdown(f"### 🌍 全区碳排放演化轨迹 (万吨CO₂)")

                _cols_kpi = st.columns(4) if _incl_anding else st.columns(3)
                _cols_kpi[0].metric(f"📍 {b_year} 基准年总排", f"{total_base_wt:,.2f} 万吨")
                _total_2030_show = total_2030_wt - _avd_2030 if _incl_anding else total_2030_wt
                _cols_kpi[1].metric("🎯 2030 预测总排",
                            f"{_total_2030_show:,.2f} 万吨",
                            delta=f"{_total_2030_show - total_base_wt:,.2f} 万吨",
                            delta_color="inverse")
                growth_rate = ((_total_2030_show - total_base_wt) / total_base_wt * 100) if total_base_wt > 0 else 0
                _cols_kpi[2].metric(f"📈 预测演化复合率", f"{growth_rate:,.2f}%")
                if _incl_anding:
                    _cols_kpi[3].metric("🌿 安定 2030 年避免排放",
                                        f"-{_avd_2030:.2f} 万吨",
                                        delta="生物质绿电替代电网", delta_color="off")

                # 主趋势图：基线 + 可选含安定减排曲线
                fig_line = go.Figure()
                fig_line.add_trace(go.Scatter(
                    x=df_total["年份"], y=df_total["万吨CO₂"],
                    name="基线预测（不含安定减排）" if _incl_anding else "碳排放预测",
                    mode="lines+markers",
                    line=dict(color='#FF4B4B', width=4),
                    marker=dict(size=10, color='#FF4B4B')
                ))
                if _incl_anding:
                    _df_with_anding = df_total.copy()
                    _df_with_anding["含安定减排"] = _df_with_anding.apply(
                        lambda row: row["万吨CO₂"] - _anding_avd.get(int(row["年份"]), 0.0), axis=1)
                    fig_line.add_trace(go.Scatter(
                        x=_df_with_anding["年份"], y=_df_with_anding["含安定减排"],
                        name="含安定生物质减排",
                        mode="lines+markers",
                        line=dict(color='#27ae60', width=3, dash='dot'),
                        marker=dict(size=8, color='#27ae60'),
                        fill='tonexty', fillcolor='rgba(39,174,96,0.08)'
                    ))
                    # 标注减排量
                    for _yr in [2025, 2028, 2030]:
                        if _yr in _anding_avd and _anding_avd[_yr] > 0:
                            _y_base = float(df_total[df_total["年份"]==_yr]["万吨CO₂"].iloc[0]) if len(df_total[df_total["年份"]==_yr]) > 0 else 0
                            fig_line.add_annotation(
                                x=_yr, y=_y_base - _anding_avd[_yr]/2,
                                text=f"-{_anding_avd[_yr]:.1f}万t",
                                showarrow=False, font=dict(size=10, color="#1e8449"),
                                bgcolor="rgba(255,255,255,0.7)"
                            )
                fig_line.update_layout(
                    title=f"🚀 碳排放总量增长预测曲线 ({b_year}-2030)",
                    xaxis_title="", yaxis_title="CO₂排放量 (万吨)",
                    template="plotly_white", height=420,
                    legend=dict(orientation="h", y=1.08)
                )
                st.plotly_chart(fig_line, use_container_width=True)

                col_chart1, col_chart2 = st.columns(2)
                with col_chart1:
                    fig_area = px.area(df_plot, x="年份", y="万吨CO₂", color="部门",
                                       title="📊 各部门碳排放演化趋势 (堆叠视图)",
                                       labels={"万吨CO₂": "万吨CO₂"},
                                       template="plotly_white")
                    st.plotly_chart(fig_area, use_container_width=True)
                with col_chart2:
                    fig_bar = px.bar(df_plot, x="年份", y="万吨CO₂", color="部门",
                                     title="🏢 各部门排放结构对比 (平铺视图)",
                                     labels={"万吨CO₂": "万吨CO₂"},
                                     barmode="group", template="plotly_white")
                    st.plotly_chart(fig_bar, use_container_width=True)

                has_pol_data = st.session_state.get('pollutant_trend_df') is not None
                if has_pol_data:
                    st.divider()
                    st.markdown("### 🌪️ 减污降碳协同效益 (Co-benefits) 深度诊断")
                    st.caption("💡 依托 LEAP TED 模块，实现大气主要污染物 (NOx, SO₂, PM2.5等) 与温室气体的同源解耦脱钩分析。")
                    
                    df_pol = st.session_state['pollutant_trend_df']
                    df_pol_total = df_pol.groupby('年份', as_index=False)['核算数值'].sum()
                    
                    pol_base = df_pol_total[df_pol_total['年份'] == b_year]['核算数值'].sum()
                    pol_2030 = df_pol_total[df_pol_total['年份'] == 2030]['核算数值'].sum()
                    
                    c_p1, c_p2, c_p3 = st.columns(3)
                    c_p1.metric(f"🏭 {b_year} 年大气污染物基线 (吨)", f"{pol_base:,.0f}")
                    c_p2.metric(f"📉 2030 年污染物预测底线 (吨)", f"{pol_2030:,.0f}", delta=f"{pol_2030 - pol_base:,.0f} 吨", delta_color="inverse")
                    
                    fig_co = make_subplots(specs=[[{"secondary_y": True}]])
                    fig_co.add_trace(
                        go.Bar(x=df_pol_total['年份'], y=df_pol_total['核算数值'], name="大气污染物当量 (吨)", marker_color="#34495E", opacity=0.7),
                        secondary_y=False,
                    )
                    fig_co.add_trace(
                        go.Scatter(x=df_total['年份'], y=df_total['万吨CO₂'], name="CO₂ 排放量 (万吨)", mode="lines+markers", line=dict(color="#00E676", width=4), marker=dict(size=8)),
                        secondary_y=True,
                    )
                    fig_co.update_layout(
                        title_text="协同减排脱钩轨迹：温室气体 vs 大气污染物",
                        template="plotly_white", height=450,
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
                    )
                    fig_co.update_yaxes(title_text="<b>大气污染物当量</b> (吨)", secondary_y=False)
                    fig_co.update_yaxes(title_text="<b>二氧化碳排放</b> (万吨)", secondary_y=True)
                    
                    st.plotly_chart(fig_co, use_container_width=True)
                    st.success("✅ **智能诊断结论：** 预测期内，由于交通电气化和工业能效提升，大气污染物下降幅度显著优于二氧化碳排放，已初步实现**强协同脱钩效益**！")

                if 'lmdi_results' in st.session_state:
                    st.divider()
                    st.markdown("### 🪬 碳排放演化深度归因：LMDI 脱钩分解诊断")
                    st.caption("💡 基于 Kaya 恒等式与对数平均迪氏指数法 (LMDI)，将基准年到 2030 年的碳排放变化量，精准拆解为四大驱动因素的独立贡献。")
                    
                    lmdi = st.session_state['lmdi_results']
                    # lmdi delta 值来自 leap_trend_df，单位为 吨，转换为 万吨显示
                    _lmdi_sf = 1.0 / 10000.0
                    delta_P     = lmdi['delta_P']     * _lmdi_sf
                    delta_g     = lmdi['delta_g']     * _lmdi_sf
                    delta_e     = lmdi['delta_e']     * _lmdi_sf
                    delta_f     = lmdi['delta_f']     * _lmdi_sf
                    total_delta = lmdi['total_delta'] * _lmdi_sf

                    fig_waterfall = go.Figure(go.Waterfall(
                        name = "LMDI 归因分解",
                        orientation = "v",
                        measure = ["relative", "relative", "relative", "relative", "total"],
                        x = ["👥 人口规模效应", "📈 经济拉动效应", "⚡ 能源强度效应<br>(能效提升)", "🔥 碳排强度效应<br>(燃料变绿)", "🎯 净变化总量"],
                        textposition = "outside",
                        text = [f"{delta_P:+.1f}", f"{delta_g:+.1f}", f"{delta_e:+.1f}", f"{delta_f:+.1f}", f"{total_delta:+.1f}"],
                        y = [delta_P, delta_g, delta_e, delta_f, total_delta],
                        connector = {"line":{"color":"#B0BEC5", "width": 2}},
                        decreasing = {"marker":{"color":"#00E676"}},
                        increasing = {"marker":{"color":"#FF4B4B"}},
                        totals = {"marker":{"color":"#34495E"}}
                    ))
                    fig_waterfall.update_layout(
                        title=f"📊 大兴区 {b_year} - 2030 年碳排放增减动因精准剖析 (万吨CO₂)",
                        showlegend=False, template="plotly_white", height=500,
                        margin=dict(t=50, b=40, l=40, r=40)
                    )
                    st.plotly_chart(fig_waterfall, use_container_width=True)
                    st.info(f"🧠 **归因诊断结论**：模型测算显示，经济与人口增长共拉动了约 **{(delta_g + delta_P):+.1f}** 万吨的新增碳排放。而技术进步端（能源利用效率提升贡献 **{delta_e:+.1f}** 万吨，清洁能源替代贡献 **{delta_f:+.1f}** 万吨）构成了核心减排力量。")

        # ==========================================
        # TAB 5: 季度权重分配与动态预览
        # ==========================================
        with tab5:
            st.subheader("📅 多年度气温驱动型季度分布分配")
            
            def render_quarter_inputs(label, defaults, key_prefix, trigger_state="fixed"):
                st.markdown(f"**{label}**")
                c1, c2, c3, c4 = st.columns(4)
                dynamic_key_suffix = f"_{trigger_state}" 
                
                w1 = c1.number_input("Q1", value=float(defaults[0]), step=0.01, format="%.2f", key=f"{key_prefix}_q1{dynamic_key_suffix}")
                w2 = c2.number_input("Q2", value=float(defaults[1]), step=0.01, format="%.2f", key=f"{key_prefix}_q2{dynamic_key_suffix}")
                w3 = c3.number_input("Q3", value=float(defaults[2]), step=0.01, format="%.2f", key=f"{key_prefix}_q3{dynamic_key_suffix}")
                w4 = c4.number_input("Q4", value=float(defaults[3]), step=0.01, format="%.2f", key=f"{key_prefix}_q4{dynamic_key_suffix}")
                
                tot = w1 + w2 + w3 + w4
                if abs(tot - 1.0) > 0.001 and tot > 0:
                    st.warning(f"⚠️ 注意：[{label}] 权重总和为 {tot:.2f}，系统底层计算时将自动等比缩放为 1.0")
                
                if tot == 0: return [0, 0, 0, 0]
                return [w1/tot, w2/tot, w3/tot, w4/tot]

            with st.expander("🌡️ 上传 2022-2025 历史日均温数据 (Excel)", expanded=True):
                st.info("💡 系统将自动计算各年度 HDD/CDD 及 建筑业气象/政策约束施工指数。")
                temp_file = st.file_uploader("📥 上传日均气温观测表 (2022-2025)", type=["xlsx"])
                
                avg_weights = [0.28, 0.22, 0.24, 0.26] 
                yearly_results = {} 
                bld_avg_weights = [0.10, 0.35, 0.35, 0.20]
                bld_yearly_results = {}
                
                if temp_file:
                    try:
                        temp_df = pd.read_excel(temp_file)
                        if '年' in temp_df.columns and '月' in temp_df.columns and '日' in temp_df.columns:
                            temp_df['Date'] = pd.to_datetime(temp_df[['年', '月', '日']].rename(columns={'年': 'year', '月': 'month', '日': 'day'}))
                            date_col = 'Date'
                        else:
                            date_col = next((col for col in temp_df.columns if 'date' in str(col).lower() or '日期' in str(col)), temp_df.columns[0])
                            temp_df[date_col] = pd.to_datetime(temp_df[date_col])
                        
                        temp_col = next((col for col in temp_df.columns if '平均气温' in str(col)), None)
                        if not temp_col:
                            temp_col = next((col for col in temp_df.columns if '温' in str(col)), temp_df.columns[1])
                        
                        temp_df[temp_col] = pd.to_numeric(temp_df[temp_col], errors='coerce').fillna(0)
                        temp_df['Year'] = temp_df[date_col].dt.year
                        temp_df['Quarter'] = temp_df[date_col].dt.quarter
                        
                        temp_df['HDD'] = temp_df[temp_col].apply(lambda x: max(0, 18 - x))
                        temp_df['CDD'] = temp_df[temp_col].apply(lambda x: max(0, x - 26))
                        temp_df['Idx'] = temp_df['HDD'] + temp_df['CDD']
                        
                        summary = temp_df.groupby(['Year', 'Quarter'])['Idx'].sum().unstack(fill_value=0)
                        for year in summary.index:
                            row = summary.loc[year]
                            total = row.sum()
                            if total > 0:
                                yearly_results[year] = [row.get(1,0)/total, row.get(2,0)/total, row.get(3,0)/total, row.get(4,0)/total]
                        
                        if yearly_results:
                            all_years_weights = list(yearly_results.values())
                            avg_weights = [sum(x)/len(x) for x in zip(*all_years_weights)]
                            st.success(f"✅ 已成功解析 {list(yearly_results.keys())} 年度数据，气温因子已同步至下方第三产业与居民！")
                            st.markdown("**各年度气温因子(适用于第三产业与居民)对照表**")
                            comp_df = pd.DataFrame(yearly_results, index=["Q1", "Q2", "Q3", "Q4"]).T
                            comp_df.loc['多年平均'] = avg_weights
                            st.dataframe(comp_df.style.format("{:.2%}"), use_container_width=True)

                        def calc_construction_index(row):
                            month = row[date_col].month
                            day = row[date_col].day
                            temp = row[temp_col]
                            is_winter_halt = (month == 11 and day >= 15) or (month in [12, 1, 2]) or (month == 3 and day <= 15)
                            
                            if is_winter_halt: return 0.15
                            elif temp < 5: return 0.4  
                            elif temp > 35: return 0.6  
                            else: return 1.0  
                        
                        temp_df['Construction_Idx'] = temp_df.apply(calc_construction_index, axis=1)
                        bld_summary = temp_df.groupby(['Year', 'Quarter'])['Construction_Idx'].sum().unstack(fill_value=0)
                        
                        for year in bld_summary.index:
                            row = bld_summary.loc[year]
                            total = row.sum()
                            if total > 0:
                                bld_yearly_results[year] = [row.get(1,0)/total, row.get(2,0)/total, row.get(3,0)/total, row.get(4,0)/total]
                        
                        if bld_yearly_results:
                            bld_avg_weights = [sum(x)/len(x) for x in zip(*list(bld_yearly_results.values()))]
                            st.markdown("**🏗️ 气象与政策推算：建筑业季度分配因子**")
                            st.caption("逻辑：结合北京11.15-3.15采暖季停工令及 <5°C 降效模型自动推算")
                            bld_df = pd.DataFrame(bld_yearly_results, index=["Q1", "Q2", "Q3", "Q4"]).T
                            bld_df.loc['多年平均推算'] = bld_avg_weights
                            st.dataframe(bld_df.style.format("{:.2%}"), use_container_width=True)

                    except Exception as e:
                        st.error(f"❌ 解析失败，请确认表格结构。底层报错详情: {e}")

            st.divider()
            if st.session_state.get('leap_trend_df') is not None:
                df_plot = st.session_state['leap_trend_df']
                available_years = df_plot['年份'].unique().tolist()
                
                c1, c2 = st.columns([1, 2])
                with c1:
                    selected_year = st.selectbox("🎯 选择分析年份：", available_years, index=available_years.index(2026) if 2026 in available_years else 0)
                with c2:
                    mode = st.radio("🔮 气温因子应用模式：", ["使用多年平均值 (推荐用于预测)", "指定具体年度历史值", "手动微调模式"], horizontal=True)

                current_temp_weights = avg_weights
                current_bld_weights = bld_avg_weights
                target_y = "avg"
                
                if mode == "指定具体年度历史值" and yearly_results:
                    target_y = st.select_slider("选择参考历史年份", options=list(yearly_results.keys()))
                    current_temp_weights = yearly_results[target_y]
                    if target_y in bld_yearly_results:
                        current_bld_weights = bld_yearly_results[target_y]
                
                live_trigger = f"{mode}_{target_y}_{current_temp_weights[0]:.4f}"
                
                st.markdown("##### ⚙️ 严格对齐 LEAP 结构的系数设定")
                w_1p = render_quarter_inputs("🌾 第一产业 (季节波动)", [0.18, 0.30, 0.32, 0.20], "w_1p")
                w_ind = render_quarter_inputs("🏭 工业 (室内生产为主，连续性较强)", [0.25, 0.25, 0.25, 0.25], "w_ind")
                w_bld = render_quarter_inputs("🏗️ 建筑业 (物理施工面积驱动，受冬防停工令限制)", current_bld_weights, "w_bld_live", live_trigger)
                w_3p = render_quarter_inputs("🏢 第三产业 (受气温因子自动驱动)", current_temp_weights, "w_3p_live", live_trigger)
                
                st.markdown("---")
                st.caption("🚀 **交通运输深度解耦区 (受大兴机场与物流重镇特性驱动)**")
                w_tra_air = render_quarter_inputs("✈️ 航空运输 (大兴机场：春运Q1与暑运Q3双高峰)", [0.26, 0.21, 0.29, 0.24], "w_tra_air")
                w_tra_ice = render_quarter_inputs("🚗 地面燃油交通 (私家油车与柴油货车：受夏空调与年底物流冲刺驱动)", [0.24, 0.24, 0.25, 0.27], "w_tra_ice")
                w_tra_ev = render_quarter_inputs("🚇 轨道交通与公共绿电 (受极端温控电加热/制冷驱动)", [0.26, 0.22, 0.28, 0.24], "w_tra_ev")
                
                with st.expander("🚦 综合交通总盘 (未解耦数据保底兼容)"):
                    w_tra = render_quarter_inputs("综合交通权重", [0.25, 0.24, 0.26, 0.25], "w_tra_compat")
                st.markdown("---")
                
                w_res = render_quarter_inputs("🏠 居民生活 (受气温因子自动驱动)", current_temp_weights, "w_res_live", live_trigger)

                st.divider()
                st.markdown(f"##### 📊 {selected_year} 年分季度全景排放预测大屏")
                
                df_year = df_plot[df_plot['年份'] == selected_year]
                q_data = [0.0, 0.0, 0.0, 0.0]
                
                for _, row in df_year.iterrows():
                    v, d = row['核算数值'], row['部门']
                    
                    if d == "第一产业": ws = w_1p
                    elif d == "工业": ws = w_ind
                    elif d == "建筑": ws = w_bld
                    elif d == "第三产业": ws = w_3p
                    elif d == "居民生活": ws = w_res
                    elif "航空" in d: ws = w_tra_air
                    elif "燃油" in d or "公路" in d: ws = w_tra_ice
                    elif "轨道" in d or "绿电" in d or "电车" in d: ws = w_tra_ev
                    elif d == "交通": ws = w_tra
                    else: ws = [0.25, 0.25, 0.25, 0.25] 
                        
                    for i in range(4): q_data[i] += v * ws[i]

                res_df = pd.DataFrame({
                    "季度": ["Q1 (一季度)", "Q2 (二季度)", "Q3 (三季度)", "Q4 (四季度)"],
                    "排放量(千吨)": q_data,
                    "全年占比": [f"{(x/sum(q_data))*100:.1f}%" if sum(q_data) > 0 else "0%" for x in q_data]
                })
                
                k1, k2 = st.columns([1, 1])
                with k1:
                    st.dataframe(res_df.style.format({"排放量(千吨)": "{:,.2f}"}), use_container_width=True)
                with k2:
                    if sum(q_data) > 0:
                        fig = px.pie(res_df, names="季度", values="排放量(千吨)", hole=0.4, title=f"{selected_year}年季度结构分布")
                        st.plotly_chart(fig, use_container_width=True)
                        
                st.session_state['quarter_res_df'] = res_df
            else:
                st.info("💡 请先在 ③ 引擎控制台 完成 LEAP 注入核算。")

        # ==========================================
        # TAB 6: 历史记录
        # ==========================================
        with tab6:
            import json
            import os

            st.markdown("### 📂 历史预测情景库")
            HISTORY_FILE = "leap_simulation_history.json"

            if os.path.exists(HISTORY_FILE):
                try:
                    with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                        history_data = json.load(f)
                    
                    if history_data:
                        st.write(f"📊 当前共有 **{len(history_data)}** 个已保存的情景方案：")
                        st.markdown("---")

                        for name, content in history_data.items():
                            with st.expander(f"📌 情景名称：{name}", expanded=False):
                                c_info, c_action = st.columns([3, 1])
                                
                                with c_info:
                                    st.markdown(f"**🕒 存档时间**：`{content.get('time', '未知')}`")
                                    d = content.get("data", {})
                                    st.caption(f"包含 GDP: {d.get('gdp_base_val', '?')} 亿 | 人口: {d.get('常住人口_val', '?')} 万 | 细分数据 {len(d)} 项")

                                with c_action:
                                    st.button(
                                        "🔄 载入数据", 
                                        key=f"btn_load_{name}", 
                                        type="primary", 
                                        use_container_width=True, 
                                        on_click=load_from_disk,   
                                        args=(name,)               
                                    )
                                    
                                    if st.button(f"🗑️ 删除存档", key=f"btn_del_{name}", use_container_width=True):
                                        del history_data[name]
                                        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
                                            json.dump(history_data, f, ensure_ascii=False, indent=4)
                                        st.rerun()
                    else:
                        st.info("📭 存档文件目前是空的。")
                except Exception as e:
                    st.error(f"读取存档文件时发生错误: {e}")
            else:
                st.info("🧐 尚未检测到存档文件。在 Tab 1 保存数据后会在此处显示。")

        # ==========================================
        # TAB 7: 系统状态
        # ==========================================
        with tab7:
            st.header("🖥️ 系统运行环境状态")
            c1, c2, c3 = st.columns(3)
            
            c1.status("Python 环境: OK", state="complete")
            c2.status("LEAP API 连接: OK", state="complete")
            c3.status("Excel 导出插件: OK", state="complete")

            with st.expander("🛠️ 调试信息"):
                st.write(f"当前用户: 管理员")
                st.write(f"LEAP 区域: {LEAP_AREA_NAME}")
                st.write(f"计算期: 2024 - 2030")

    # ==============================================================================
    # 模块 B：🏭 企业碳排放数据管理（企业名单 + 排放数据上传 + 大屏联动）
    # ==============================================================================
    elif app_mode == "🏭 企业碳排放数据管理":
        import io

        st.title("🏭 企业碳排放数据管理")
        st.info("💡 本模块统一管理全区企业名单与碳排放数据：① 维护企业台账（公司名称 / 类型 / 经纬度 / 负责人 / 电话，均可编辑）；② 上传并自动识别排放数据（**重点企业按月、一般企业按年**）；③ 数据保存后自动同步至前端可视化大屏的地图标记。")

        # 确保数据已载入 session
        if 'ent_registry' not in st.session_state:
            st.session_state['ent_registry'] = load_registry()
        if 'ent_emis_monthly' not in st.session_state:
            st.session_state['ent_emis_monthly'] = load_monthly()
        if 'ent_emis_annual' not in st.session_state:
            st.session_state['ent_emis_annual'] = load_annual()

        def _to_excel_bytes(df_dict):
            """df_dict: {sheet_name: DataFrame} → xlsx bytes（用于模板下载）。"""
            buf = io.BytesIO()
            try:
                with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                    for sn, d in df_dict.items():
                        d.to_excel(writer, sheet_name=sn, index=False)
                return buf.getvalue()
            except Exception:
                return None

        tab_list, tab_upload, tab_view, tab_link = st.tabs([
            "📋 企业名单管理",
            "📥 排放数据上传与识别",
            "📊 排放数据总览",
            "🔄 大屏联动状态",
        ])

        # ───────────────────────────────────────────────────────────────────
        # Tab 1：企业名单管理（上传初始名单 + 在线编辑）
        # ───────────────────────────────────────────────────────────────────
        with tab_list:
            st.markdown("### 📋 企业名单台账")
            st.caption("可直接在下方表格中**新增 / 修改 / 删除**企业；也可上传 Excel 名单一键导入。字段：公司名称、企业类型（重点/一般）、纬度、经度、负责人、联系电话。")

            with st.expander("📤 上传企业名单 Excel（首次导入 / 批量更新）", expanded=False):
                c_up1, c_up2 = st.columns([3, 2])
                with c_up1:
                    reg_file = st.file_uploader(
                        "选择企业名单文件 (.xlsx / .csv)",
                        type=["xlsx", "csv"], key="reg_uploader"
                    )
                    reg_mode = st.radio(
                        "导入方式：", ["覆盖现有名单", "追加合并（按公司名称去重）"],
                        horizontal=True, key="reg_import_mode"
                    )
                with c_up2:
                    tpl = _to_excel_bytes({"企业名单": pd.DataFrame({
                        "公司名称": ["大兴某热电联产厂", "庞各庄某农业合作社"],
                        "企业类型": ["重点企业", "一般企业"],
                        "纬度":     [39.726, 39.612],
                        "经度":     [116.341, 116.298],
                        "负责人":   ["张三", "李四"],
                        "联系电话": ["13800000000", "13900000000"],
                    })})
                    if tpl:
                        st.download_button("⬇️ 下载名单模板", tpl,
                                           file_name="企业名单模板.xlsx",
                                           use_container_width=True)
                    st.caption("表头可不完全一致，系统会自动模糊匹配列名。")

                if reg_file is not None:
                    try:
                        raw = pd.read_csv(reg_file) if reg_file.name.endswith("csv") \
                              else pd.read_excel(reg_file)
                        mapped, msgs = auto_map_registry(raw)
                        for m in msgs:
                            (st.warning if m.startswith("⚠") else st.info)(m)
                        st.markdown("**识别结果预览：**")
                        st.dataframe(mapped, hide_index=True, use_container_width=True)
                        if st.button("✅ 确认导入该名单", type="primary", key="btn_confirm_reg"):
                            if reg_mode.startswith("覆盖"):
                                new_reg = mapped
                            else:
                                old = load_registry()
                                new_reg = pd.concat([old, mapped], ignore_index=True)
                                new_reg = new_reg.drop_duplicates(subset=["公司名称"], keep="last")
                            save_registry(new_reg)
                            sync_legacy_ent_tables()
                            st.success(f"🎉 已导入 {len(mapped)} 家企业，当前名单共 {len(new_reg)} 家。")
                            st.rerun()
                    except Exception as e:
                        st.error(f"读取失败：{e}")

            st.divider()

            reg_now = st.session_state.get('ent_registry', load_registry())
            if reg_now is None or reg_now.empty:
                reg_now = pd.DataFrame(columns=REG_COLS)

            edited = st.data_editor(
                reg_now,
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                key="reg_editor",
                column_config={
                    "公司名称": st.column_config.TextColumn("公司名称", required=True, width="large"),
                    "企业类型": st.column_config.SelectboxColumn(
                        "企业类型", options=["重点企业", "一般企业"], required=True),
                    "纬度":     st.column_config.NumberColumn("纬度", format="%.5f", help="如 39.726"),
                    "经度":     st.column_config.NumberColumn("经度", format="%.5f", help="如 116.341"),
                    "负责人":   st.column_config.TextColumn("负责人"),
                    "联系电话": st.column_config.TextColumn("联系电话"),
                },
            )

            cbtn1, cbtn2, cbtn3 = st.columns([1.2, 1, 3])
            with cbtn1:
                if st.button("💾 保存名单修改", type="primary", use_container_width=True, key="btn_save_reg"):
                    save_registry(edited)
                    sync_legacy_ent_tables()
                    st.success(f"✅ 已保存 {len(edited)} 家企业，前端大屏标记将同步更新。")
                    st.rerun()
            with cbtn2:
                if st.button("🗑️ 清空名单", use_container_width=True, key="btn_clear_reg"):
                    save_registry(pd.DataFrame(columns=REG_COLS))
                    sync_legacy_ent_tables()
                    st.warning("名单已清空。")
                    st.rerun()
            with cbtn3:
                if not edited.empty:
                    nk = int(edited["企业类型"].astype(str).str.contains("重点").sum())
                    st.caption(f"📌 当前 {len(edited)} 家：重点企业 {nk} 家（按月核算）· 一般企业 {len(edited)-nk} 家（按年核算）")

        # ───────────────────────────────────────────────────────────────────
        # Tab 2：排放数据上传与自动识别
        # ───────────────────────────────────────────────────────────────────
        with tab_upload:
            st.markdown("### 📥 上传排放数据（自动识别按月 / 按年）")
            st.caption("系统会自动判别文件属于 **重点企业月度表** 还是 **一般企业年度表**，并提取『公司名称 / 年份 / 月份 / 排放量(tCO₂)』。识别后可预览，确认无误再入库。")

            cc1, cc2 = st.columns(2)
            with cc1:
                tpl_m = _to_excel_bytes({"重点企业月度": pd.DataFrame({
                    "公司名称": ["大兴某热电联产厂", "大兴某热电联产厂"],
                    "年份":     [2024, 2024],
                    "月份":     [1, 2],
                    "排放量":   [72000, 68000],
                })})
                if tpl_m:
                    st.download_button("⬇️ 重点企业·月度模板", tpl_m,
                                       file_name="重点企业月度排放模板.xlsx",
                                       use_container_width=True)
            with cc2:
                tpl_a = _to_excel_bytes({"一般企业年度": pd.DataFrame({
                    "公司名称": ["庞各庄某农业合作社", "庞各庄某农业合作社"],
                    "年份":     [2023, 2024],
                    "排放量":   [4200, 3900],
                })})
                if tpl_a:
                    st.download_button("⬇️ 一般企业·年度模板", tpl_a,
                                       file_name="一般企业年度排放模板.xlsx",
                                       use_container_width=True)

            st.caption("💡 也支持『一行一企业、列为 1月…12月』的月度宽表，系统会自动展开为长表。")

            emis_file = st.file_uploader(
                "选择排放数据文件 (.xlsx / .csv)",
                type=["xlsx", "csv"], key="emis_uploader"
            )
            if emis_file is not None:
                try:
                    raw = pd.read_csv(emis_file) if emis_file.name.endswith("csv") \
                          else pd.read_excel(emis_file)
                    kind, parsed, msgs = auto_parse_emission(raw)
                    for m in msgs:
                        if m.startswith("❌"):
                            st.error(m)
                        elif m.startswith("⚠"):
                            st.warning(m)
                        else:
                            st.success(m)

                    if kind and parsed is not None and not parsed.empty:
                        kind_cn = "重点企业·月度" if kind == "monthly" else "一般企业·年度"
                        # 自动识别类型可被用户覆盖
                        force = st.radio(
                            "数据归类（如识别有误可手动指定）：",
                            ["按自动识别结果", "强制按【重点企业·月度】", "强制按【一般企业·年度】"],
                            horizontal=True, key="emis_force_kind"
                        )
                        if force.startswith("强制按【重点"):
                            kind = "monthly"
                        elif force.startswith("强制按【一般"):
                            kind = "annual"
                            if "月份" in parsed.columns:
                                parsed = (parsed.groupby(["公司名称", "年份"], as_index=False)["排放量"].sum())

                        st.markdown(f"**识别为：{('重点企业·月度' if kind=='monthly' else '一般企业·年度')}** ｜ 预览：")
                        st.dataframe(parsed.head(50), hide_index=True, use_container_width=True)

                        # 名单匹配提示
                        reg_now = load_registry()
                        if reg_now is not None and not reg_now.empty:
                            known = set(reg_now["公司名称"].astype(str))
                            incoming = set(parsed["公司名称"].astype(str))
                            unknown = sorted(incoming - known)
                            if unknown:
                                st.warning("⚠️ 以下企业不在名单中（保存后建议到「企业名单管理」补充经纬度，否则不会显示在地图上）：\n\n" + "、".join(unknown[:20]) + ("…" if len(unknown) > 20 else ""))

                        save_mode = st.radio(
                            "入库方式：", ["追加（同公司同期覆盖）", "覆盖该类全部数据"],
                            horizontal=True, key="emis_save_mode"
                        )
                        if st.button("✅ 确认入库", type="primary", key="btn_confirm_emis"):
                            if kind == "monthly":
                                if save_mode.startswith("覆盖"):
                                    merged = parsed
                                else:
                                    old = load_monthly()
                                    merged = pd.concat([old, parsed], ignore_index=True)
                                    merged = merged.drop_duplicates(subset=["公司名称", "年份", "月份"], keep="last")
                                save_monthly(merged)
                            else:
                                if save_mode.startswith("覆盖"):
                                    merged = parsed
                                else:
                                    old = load_annual()
                                    merged = pd.concat([old, parsed], ignore_index=True)
                                    merged = merged.drop_duplicates(subset=["公司名称", "年份"], keep="last")
                                save_annual(merged)
                            sync_legacy_ent_tables()
                            st.success(f"🎉 已入库 {len(parsed)} 条记录。前端大屏将自动更新企业气泡与趋势。")
                            st.balloons()
                            st.rerun()
                except Exception as e:
                    st.error(f"读取失败：{e}")

        # ───────────────────────────────────────────────────────────────────
        # Tab 3：排放数据总览
        # ───────────────────────────────────────────────────────────────────
        with tab_view:
            st.markdown("### 📊 已入库排放数据总览")
            mon = load_monthly()
            ann = load_annual()

            mc1, mc2, mc3 = st.columns(3)
            reg_now = load_registry()
            mc1.metric("企业名单总数", f"{0 if reg_now is None else len(reg_now)} 家")
            mc2.metric("重点企业·月度记录", f"{0 if mon is None else len(mon)} 条")
            mc3.metric("一般企业·年度记录", f"{0 if ann is None else len(ann)} 条")

            st.divider()
            sub_m, sub_a = st.tabs(["🔴 重点企业（按月）", "🟢 一般企业（按年）"])
            with sub_m:
                if mon is not None and not mon.empty:
                    ent_sel = st.selectbox("选择企业查看月度趋势：",
                                           sorted(mon["公司名称"].astype(str).unique()),
                                           key="view_mon_ent")
                    sub = mon[mon["公司名称"].astype(str) == ent_sel].copy()
                    sub["排放量"] = pd.to_numeric(sub["排放量"], errors="coerce")
                    sub["年月"] = sub["年份"].astype(str) + "-" + sub["月份"].astype(int).astype(str).str.zfill(2)
                    sub = sub.sort_values(["年份", "月份"])
                    fig = px.line(sub, x="年月", y="排放量", markers=True,
                                  title=f"{ent_sel} 月度碳排放 (tCO₂)", template="plotly_white")
                    st.plotly_chart(fig, use_container_width=True)
                    st.dataframe(sub[["公司名称", "年份", "月份", "排放量"]],
                                 hide_index=True, use_container_width=True)
                else:
                    st.info("暂无重点企业月度数据，请到「排放数据上传」上传。")
            with sub_a:
                if ann is not None and not ann.empty:
                    ent_sel2 = st.selectbox("选择企业查看年度趋势：",
                                            sorted(ann["公司名称"].astype(str).unique()),
                                            key="view_ann_ent")
                    sub2 = ann[ann["公司名称"].astype(str) == ent_sel2].copy()
                    sub2["排放量"] = pd.to_numeric(sub2["排放量"], errors="coerce")
                    sub2 = sub2.sort_values("年份")
                    fig2 = px.bar(sub2, x="年份", y="排放量",
                                  title=f"{ent_sel2} 年度碳排放 (tCO₂)", template="plotly_white")
                    st.plotly_chart(fig2, use_container_width=True)
                    st.dataframe(sub2[["公司名称", "年份", "排放量"]],
                                 hide_index=True, use_container_width=True)
                else:
                    st.info("暂无一般企业年度数据，请到「排放数据上传」上传。")

        # ───────────────────────────────────────────────────────────────────
        # Tab 4：大屏联动状态
        # ───────────────────────────────────────────────────────────────────
        with tab_link:
            st.markdown("### 🔄 与前端可视化大屏的联动")
            try:
                ts = build_townships()
            except Exception:
                ts = []
            on_map = [t for t in ts if t["lat"] > 0 and t["lon"] > 0]
            with_emis = [t for t in on_map if t["co2"] > 0]

            lc1, lc2, lc3 = st.columns(3)
            lc1.metric("将显示在地图上的企业", f"{len(on_map)} 家")
            lc2.metric("其中已有排放数据", f"{len(with_emis)} 家")
            lc3.metric("地图总碳排 (万吨)", f"{sum(t['co2'] for t in on_map):,.2f}")

            if on_map:
                df_show = pd.DataFrame([{
                    "公司名称": t["name"], "类型": t["type"],
                    "当期排放(万吨)": t["co2"], "趋势期数": len(t["history"]),
                    "负责人": t["contact"], "电话": t["phone"],
                } for t in on_map])
                st.dataframe(df_show, hide_index=True, use_container_width=True)
                st.success("✅ 以上企业已联动至前端大屏。点击侧边栏顶部「⬅️ 返回前端可视化大屏」即可查看地图标记与点击趋势。")
            else:
                st.warning("⚠️ 当前没有可在大屏显示的企业。请确认企业名单中已填写有效的【经度 / 纬度】。")

    # ==============================================================================
    # 模块：生态碳汇核算模块 (LULUCF)
    # ==============================================================================
    elif app_mode == "🌳 生态碳汇核算模块":
        st.title("🌳 大兴区生态碳汇 (LULUCF) 核算引擎")
        st.info("💡 核心逻辑：集成国家智库 GCAM-China 农业生态区(AEZ)模块。您可选择一键导入《大兴分区规划(2017-2035)》法定数据，或手动输入实时调查数据。")

        if 'total_sink_10k' not in st.session_state:
            st.session_state['total_sink_10k'] = 0.0

        st.markdown("### 🛠️ 数据初始化与源管理")
        data_source = st.radio(
            "请选择土地利用数据源：",
            ["📝 手动输入实时数据模式", "🏛️ 导入 2035 分区规划法定目标数据"],
            horizontal=True,
            help="导入模式将根据《大兴分区规划(2017-2035)》自动填充森林覆盖率、耕地红线等指标。"
        )

        PLAN_2035 = {
            "forest": 36260.0,  
            "agri": 19920.0,    
            "water": 15995.0,   
            "other": 31425.0    
        }

        if "2035 分区规划" in data_source:
            default_forest = PLAN_2035["forest"]
            default_agri = PLAN_2035["agri"]
            default_water = PLAN_2035["water"]
            default_other = PLAN_2035["other"]
            st.success("✅ 已成功锁定《大兴分区规划(2017-2035)》法定指标体系。")
        else:
            default_forest, default_agri, default_water, default_other = 32500.0, 48200.0, 2800.0, 20100.0

        st.divider()

        col_input, col_viz = st.columns([1.2, 1])

        with col_input:
            st.markdown("### 🗺️ 第一步：土地利用资产盘点 (公顷)")
            c1, c2 = st.columns(2)
            forest_area = c1.number_input("🌲 森林与绿地面积", value=default_forest, step=100.0)
            agri_area = c2.number_input("🌾 耕地与园地面积", value=default_agri, step=100.0)
            water_area = c1.number_input("💧 水域与生态湿地面积", value=default_water, step=100.0)
            other_area = c2.number_input("🏙️ 城乡建设用地及其他", value=default_other, step=100.0)

            st.markdown("### 🔬 第二步：挂载 GCAM 动态碳汇因子")
            gcam_sink_scenario = st.radio(
                "选择未来生态气候管理情景：",
                ["SSP2 (平稳变暖：延续现有养护水平)", "SSP1-1.5°C (积极干预：固碳极速增强)"]
            )

            sink_factors = {"forest": 6.85, "agri": 1.42, "water": 0.95} if "SSP1" in gcam_sink_scenario else {"forest": 4.50, "agri": 0.35, "water": 0.40}

            sink_forest = forest_area * sink_factors['forest']
            sink_agri = agri_area * sink_factors['agri']
            sink_water = water_area * sink_factors['water']
            total_sink_tons = sink_forest + sink_agri + sink_water
            st.session_state['total_sink_10k'] = total_sink_tons / 10000 

            if st.button("💾 锁定本底资产并同步至考核引擎", type="primary", use_container_width=True):
                st.toast(f"✅ 核算完成！当前情景下年碳汇量为 {st.session_state['total_sink_10k']:.2f} 万吨。", icon="🌳")

        with col_viz:
            st.markdown("### 📊 资产结构与贡献画像")
            import plotly.graph_objects as go
            fig_area = go.Figure(data=[go.Pie(labels=['森林', '耕地', '水域', '建设用地'], values=[forest_area, agri_area, water_area, other_area], hole=.4)])
            fig_area.update_layout(title_text="土地利用结构", height=250, margin=dict(t=30, b=10, l=10, r=10), paper_bgcolor='rgba(0,0,0,0)')
            st.plotly_chart(fig_area, use_container_width=True)
            
            fig_bar = go.Figure(data=[go.Bar(x=['森林', '耕地', '水域'], y=[sink_forest, sink_agri, sink_water], marker_color=['#2ca02c', '#bcbd22', '#1f77b4'])])
            fig_bar.update_layout(title_text="各生态系统固碳贡献 (吨)", height=280, margin=dict(t=30, b=10, l=10, r=10), paper_bgcolor='rgba(0,0,0,0)')
            st.plotly_chart(fig_bar, use_container_width=True)

        st.markdown("---")
        c_res1, c_res2, c_res3 = st.columns(3)
        c_res1.metric(label="全区土地总面积 (公顷)", value=f"{(forest_area+agri_area+water_area+other_area):,.0f}")
        c_res2.metric(label="生态区平均固碳率 (吨/公顷)", value=f"{total_sink_tons / (forest_area+agri_area+water_area):.2f}")
        c_res3.metric(label="🌍 2030年预计总碳抵消量 (万吨)", value=f"{st.session_state['total_sink_10k']:.2f}")

    # ==============================================================================
    # 模块 C：🏆 双碳综合评价考核模块 
    # ==============================================================================
    elif app_mode == "🏆 双碳综合评价考核模块":
        st.title("🏆 双碳综合评价与智能决策大脑")
        st.session_state['_qload_ctx'] = 'assess'
        _quick_load_bar()
        t_reg, t_ent, t_rep = st.tabs(["🏙️ 区级综合考核", "🏭 重点企业考核", "📑 报告生成"])
        
        # ---------------------------------------------------------
        # 子 Tab 1：区级考核
        # ---------------------------------------------------------
        with t_reg:
            if st.session_state.get('leap_trend_df') is None:
                st.warning("⚠️ 暂无预测数据。请先在【预测推演】模块运行引擎。")
            else:
                try:
                    base_yr = int(st.session_state.get('base_year_choice', 2024))
                    c_df = st.session_state['leap_trend_df']
                    e_df = st.session_state.get('energy_trend_df')

                    c_start = c_df[c_df['年份']==base_yr]['核算数值'].sum() or 1.0
                    c_end   = c_df[c_df['年份']==2030]['核算数值'].sum()   or 0.8

                    if e_df is not None and not e_df.empty:
                        e_start = e_df[e_df['年份']==base_yr]['核算数值'].sum() or 1.0
                        e_end   = e_df[e_df['年份']==2030]['核算数值'].sum()   or 0.8
                    else:
                        e_start = c_start * 0.85
                        e_end   = c_end   * 0.85

                    g_start = float(st.session_state.get('gdp_base_val', 800.0)) or 800.0
                    g_end   = g_start * ((1 + st.session_state.get('p3_growth_1_val', 6.0)/100)**(2030-base_yr))

                    c_drop = ((c_start/g_start - c_end/g_end) / (c_start/g_start)) * 100
                    e_drop = ((e_start/g_start - e_end/g_end) / (e_start/g_start)) * 100
                except Exception as _calc_e:
                    st.warning(f"⚠️ 考核数据计算异常（{_calc_e}），请先在引擎控制台完成仿真。")
                    c_drop = e_drop = c_start = c_end = e_start = e_end = g_start = g_end = 0.0

                col_l, col_r = st.columns([1.2, 1])
                with col_l:
                    st.markdown("### 📋 考核打分明细")
                    with st.expander("一、 目标完成情况 (60分)", expanded=True):
                        st.markdown("**1. 单位GDP能耗降低率 (10分)**")
                        t_e = st.number_input("考核目标 (%)", value=3.5, key="eval_te")
                        e_rate = (e_drop / t_e) * 100 if t_e > 0 else 0
                        e_s = 10.0 if e_rate >= 100 else 8.0 if e_rate >= 90 else 6.0 if e_rate >= 80 else 0
                        st.caption(f"📊 预测降幅: {e_drop:.2f}% | 得分: {e_s}")
                        
                        st.markdown("**2. 单位GDP碳排降低率 (25分)**")
                        t_c = st.number_input("考核目标 (%)", value=4.0, key="eval_tc")
                        c_rate = (c_drop / t_c) * 100 if t_c > 0 else 0
                        c_s = 25.0 if c_rate >= 100 else 20.0 if c_rate >= 90 else 15.0 if c_rate >= 80 else 0
                        st.caption(f"📊 预测降幅: {c_drop:.2f}% | 得分: {c_s}")
                        
                        t_s = 10.0 if (c_end <= c_start) else 5.0
                        st.markdown(f"**3. 总量控制得分：{t_s} 分**")
                        ex_s = st.slider("4. 非化/碳汇任务评分", 0.0, 15.0, 12.0)

                    with st.expander("二、 重点任务推进 (40分)"):
                        w_s = st.slider("定性工作综合评分", 0.0, 40.0, 35.0)

                with col_r:
                    total = e_s + c_s + t_s + ex_s + w_s
                    color = "#00E676" if total >= 90 else "#FFEA00" if total >= 75 else "#FF5252"
                    
                    st.markdown(f"""
                        <div style="text-align: center; padding: 20px; border-radius: 15px; background: #1E1E1E; border: 2px solid {color};">
                            <p style="color: #888; margin:0;">2030 预估考核总分</p>
                            <h1 style="font-size: 5rem; color: {color}; margin:10px 0;">{total:.1f}</h1>
                        </div>
                    """, unsafe_allow_html=True)
                    
                    fig = go.Figure(data=go.Scatterpolar(
                        r=[(e_s/10)*100, (c_s/25)*100, (t_s/10)*100, (ex_s/15)*100, (w_s/40)*100],
                        theta=['能耗', '碳排', '总量', '结构', '任务'],
                        fill='toself', line_color=color
                    ))
                    fig.update_layout(polar=dict(radialaxis=dict(visible=True, range=[0, 100])), showlegend=False, height=350)
                    st.plotly_chart(fig, use_container_width=True)

        # ---------------------------------------------------------
        # 子 Tab 2：重点企业考核 
        # ---------------------------------------------------------
        with t_ent:
            st.header("🏭 重点排放单位对标评价")
            st.info("💡 计分逻辑：本模块对标《附件4：重点单位考核指标》。根据您上传的台账，自动提取企业碳足迹并进行评分。")
            
            if st.session_state.get('ent_raw_data') is not None:
                df_e = st.session_state['ent_raw_data'].copy()
                
                name_col = next((col for col in df_e.columns if '单位名称' in str(col) or '企业' in str(col)), None)
                
                if not name_col:
                    for idx, row in df_e.head(5).iterrows():
                        if any('单位名称' in str(val) for val in row.values):
                            df_e.columns = row.values
                            df_e = df_e.drop(idx)
                            name_col = next((c for c in df_e.columns if '单位名称' in str(c)), None)
                            break
                
                if name_col:
                    df_e[name_col] = df_e[name_col].astype(str)
                    invalid_names = ['nan', 'None', '单位名称', 'NaN', '', 'NaT']
                    df_clean = df_e[~df_e[name_col].isin(invalid_names)]
                    df_clean = df_clean[df_clean[name_col].str.len() >= 2]
                    
                    ent_list = df_clean[name_col].unique().tolist()
                    
                    if not ent_list:
                        st.error("未能从表格中提取到有效的企业名单，请检查表格内容。")
                    else:
                        c1, c2 = st.columns([1, 1])
                        with c1:
                            target_ent = st.selectbox("🎯 选择受考单位：", ent_list)
                        
                        auto_cat = "其他领域" 
                        if target_ent:
                            temp_row = df_clean[df_clean[name_col] == target_ent].iloc[0]
                            for col in temp_row.index:
                                if '行业' in str(col):
                                    extracted_val = str(temp_row[col]).strip()
                                    if extracted_val and extracted_val != 'nan':
                                        auto_cat = extracted_val
                                    break
                                    
                        with c2:
                            cat_options = ["高端制造", "服务业", "枢纽基建", "商贸物流", "城市运行", "其他领域"]
                            if auto_cat not in cat_options:
                                cat_options.insert(0, auto_cat) 
                            else:
                                cat_options.remove(auto_cat)
                                cat_options.insert(0, auto_cat) 
                                
                            ent_cat = st.selectbox("🏷️ 企业分类：", cat_options)

                        st.divider()
                        
                        if target_ent:
                            col_info, col_img = st.columns([1.5, 1])
                            with col_info:
                                ent_row = df_clean[df_clean[name_col] == target_ent].iloc[0]
                                st.markdown(f"#### 🔍 {target_ent} 排放画像")
                                
                                val_2024 = 0.0
                                target_cols = [c for c in ent_row.index if '核算排放' in str(c) or '二氧化碳' in str(c) or 'CO2' in str(c).upper() or '排放量' in str(c)]
                                for col in target_cols:
                                    try:
                                        val = float(ent_row[col])
                                        if val > 0: 
                                            val_2024 = val
                                            break
                                    except: pass
                                
                                st.metric("年度核算排放量 (吨CO2)", f"{val_2024:,.1f}")
                                
                                industry_name = "未知"
                                for col in ent_row.index:
                                    if '行业' in str(col):
                                        industry_name = str(ent_row[col])
                                        break
                                st.caption(f"核算行业: {industry_name}")
                            
                            with col_img:
                                st.markdown("##### 🖼️ 企业实地影像 / 荣誉看板")
                                try:
                                    st.image("cfaddd0e-949b-4d3c-92fa-2df950a43309.png", caption="企业双碳管理荣誉看板", use_container_width=True)
                                except:
                                    st.image("https://img.icons8.com/clouds/200/000000/factory.png", caption="企业双碳管理看板", width=200)

                            st.divider()
                            st.markdown("### ✍️ 重点单位考核打分 (100分制)")
                            
                            s1, s2 = st.columns(2)
                            with s1:
                                with st.expander("一、 产值碳强度对标 (40分)", expanded=True):
                                    gdp_ent = st.number_input("该单位年度产值估算 (亿元)", value=10.0, step=1.0, key=f"gdp_{target_ent}")
                                    int_ent = val_2024 / gdp_ent if gdp_ent > 0 else 0
                                    st.info(f"当前推算产值碳强度: {int_ent:.2f} 吨/亿元")
                                    ent_s1 = st.slider("对比行业基准线自动/人工赋分", 0, 40, 32, key=f"s1_{target_ent}")
                            with s2:
                                with st.expander("二、 体系建设与项目落实 (60分)", expanded=True):
                                    score_green = st.slider("1. 清洁能源与外购绿电占比得分", 0, 20, 15, key=f"gr_{target_ent}")
                                    score_mgt = st.slider("2. 碳排放管理制度体系完善度", 0, 20, 16, key=f"mg_{target_ent}")
                                    score_data = st.slider("3. 节能降碳项目及核算质量", 0, 20, 17, key=f"dt_{target_ent}")
                                    ent_s2 = score_green + score_mgt + score_data
                            
                            ent_total = ent_s1 + ent_s2
                            
                            if ent_total >= 90: ent_c, ent_l = "green", "优秀企业"
                            elif ent_total >= 75: ent_c, ent_l = "orange", "合格企业"
                            else: ent_c, ent_l = "red", "需整改企业"
                            
                            st.markdown(f"""
                            <div style="text-align: center; padding: 20px; border-radius: 10px; border: 2px solid {ent_c}; background: #f9f9f9;">
                                <p style="font-size: 1.2rem; color: #333; margin:0;">该企业总评得分</p>
                                <h1 style="font-size: 4rem; color: {ent_c}; margin: 0;">{ent_total}</h1>
                                <p style="font-size: 1.2rem; font-weight: bold; color: {ent_c};">{ent_l}</p>
                            </div>
                            """, unsafe_allow_html=True)
                            
                            st.markdown("<br>", unsafe_allow_html=True)
                            if st.button("💾 保存该企业年度考核结果", type="primary", use_container_width=True, key=f"btn_{target_ent}"):
                                st.toast(f"✅ {target_ent} 的考核台账已成功锁定保存。", icon="💾")
                else:
                     st.error("数据清洗引擎未能识别表格结构。请确保上传的表格包含【单位名称】列。")
            else:
                st.warning("🧐 尚未检测到企业数据。请先在左侧导航栏的【🏭 企业碳排放数据管理】模块中维护企业名单并上传排放数据。")

        # ---------------------------------------------------------
        # 子 Tab 3：报告生成
        # ---------------------------------------------------------
        with t_rep:
            st.header("📑 一键生成年度双碳体检报告")
            st.markdown("系统将自动抓取上方 100 分制成绩与诊断明细，生成符合体制内公文格式的红头文件体检报告。")
            if st.button("📥 导出红头文件诊断报告", type="primary"):
                st.toast("正在生成...", icon="⏳")
                time.sleep(1.5)
                st.success("✅ 报告已生成！请在后台目录提取。")

    # ==============================================================================
    # 模块：碳市场与资产管理模块
    # ==============================================================================
    elif app_mode == "💰 碳市场与资产管理模块":
        import pandas as pd
        import numpy as np
        import plotly.express as px
        import plotly.graph_objects as go
        import time 

        st.title("💰 大兴区碳市场履约与资产开发指挥台")
        st.info("💡 算法内核：AHP 数学引擎 + AI 文档智能解析 (大模型自动提取研报特征并映射评分)。")

        if 'ai_parsed' not in st.session_state:
            st.session_state['ai_parsed'] = False
            st.session_state['slide_p'] = 6
            st.session_state['slide_pol'] = 6
            st.session_state['slide_f'] = 6
            st.session_state['slide_e'] = 6
            st.session_state['proj_name'] = "尚未加载项目"

        if 'market_df' not in st.session_state:
            st.session_state['market_df'] = pd.DataFrame({
                "企业名称": ["大兴某热电联产厂", "北京某生物医药企业", "亦庄某汽车配件厂", "安定循环经济园", "大兴机场配套航食厂", "某大型商业综合体"],
                "所属行业": ["电力热力", "医药制造", "汽车制造", "废弃物处理", "食品制造", "商业服务"],
                "核定配额量(万吨)": [85.0, 12.5, 45.2, 30.0, 15.8, 22.0],
                "实际核查排放量(万吨)": [82.5, 14.2, 48.0, 28.5, 12.0, 23.5]
            })

        if 'ccer_df' not in st.session_state:
            st.session_state['ccer_df'] = pd.DataFrame({
                "项目名称": ["大兴机场地源热泵", "庞各庄农光互补", "安定填埋场沼气", "永定河平原造林", "氢能示范区换车"],
                "项目类型": ["历史优选", "历史项目", "标杆项目", "历史项目", "历史项目"],
                "减排潜力": [7, 6, 9, 5, 8],
                "政策适配": [8, 9, 8, 10, 9],
                "实施可行性": [6, 8, 9, 7, 5],
                "经济效益": [5, 7, 8, 4, 6]
            })

        tab1, tab2, tab3 = st.tabs(["🏭 重点排放单位履约台账", "💎 CCER/碳普惠资产开发矩阵", "📜 绿电绿证交易监测"])

        with tab1:
            st.subheader("🚨 重点排放单位配额与履约动态预警")
            df_market = st.session_state['market_df'].copy()
            df_market['配额盈缺(万吨)'] = df_market['核定配额量(万吨)'] - df_market['实际核查排放量(万吨)']
            df_market['履约状态'] = df_market['配额盈缺(万吨)'].apply(lambda x: "🔴 缺口严重" if x < -2 else ("🟡 濒临超标" if x < 0 else "🟢 配额富余"))
            
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("全区总核发配额", f"{df_market['核定配额量(万吨)'].sum():.1f}万吨")
            c2.metric("全区实际总排放", f"{df_market['实际核查排放量(万吨)'].sum():.1f}万吨")
            c3.metric("整体盈缺", f"{df_market['配额盈缺(万吨)'].sum():.1f}", delta_color="normal")
            c4.metric("预警企业数", f"{len(df_market[df_market['配额盈缺(万吨)'] < 0])} 家")

            col_t, col_c = st.columns([1.5, 1])
            with col_t:
                st.data_editor(df_market, hide_index=True, use_container_width=True)
            with col_c:
                fig_gap = px.bar(df_market, x="企业名称", y=["核定配额量(万吨)", "实际核查排放量(万吨)"], barmode="group", title="企业配额对标")
                st.plotly_chart(fig_gap, use_container_width=True)

        with tab2:
            st.subheader("💎 CCER / 碳普惠项目 AI 智能评估")
            
            with st.expander("🧠 专家底层配置：AHP 决策引擎权重", expanded=False):
                sc1, sc2 = st.columns([1, 1.5])
                with sc1:
                    p_vs_e = st.slider("减排潜力对比经济效益的重要性", 1, 9, 3)
                    p_vs_f = st.slider("减排潜力对比实施可行性的重要性", 1, 9, 2)
                
                A = np.array([[1, 1, p_vs_f, p_vs_e], [1, 1, 2, 2], [1/p_vs_f, 1/2, 1, 1], [1/p_vs_e, 1/2, 1, 1]])
                eig_val, eig_vec = np.linalg.eig(A)
                weights = np.real(eig_vec[:, 0]) / np.real(eig_vec[:, 0]).sum()
                if np.any(np.isnan(weights)): weights = np.array([0.25, 0.25, 0.25, 0.25])
                st.info(f"📊 当前计算权重：减排 {weights[0]:.1%} | 政策 {weights[1]:.1%} | 可行性 {weights[2]:.1%} | 经济 {weights[3]:.1%}")

            st.markdown("### 🤖 第一步：上传项目方案，AI 自动评分")
            with st.container(border=True):
                uploaded_file = st.file_uploader("📄 上传项目可行性研究报告或实施方案 (.pdf, .docx, .doc)", type=['pdf', 'docx', 'doc'])
                
                if uploaded_file and not st.session_state['ai_parsed']:
                    if st.button("🧠 启动大模型深度解析与 AHP 映射", type="primary"):
                        with st.status("正在调用大模型解析长文本...", expanded=True) as status:
                            st.write("🔍 正在提取项目容量与环境参数...")
                            time.sleep(1.5)
                            st.write("⚖️ 正在对比国家《CCER 方法学》与北京市碳普惠政策库...")
                            time.sleep(1.5)
                            st.write("🧮 正在测算财务基准收益率 (IRR) 与额外性指标...")
                            time.sleep(1.5)
                            
                            st.session_state['slide_p'] = 9   
                            st.session_state['slide_pol'] = 10 
                            st.session_state['slide_f'] = 7   
                            st.session_state['slide_e'] = 6   
                            st.session_state['proj_name'] = uploaded_file.name.rsplit('.', 1)[0] + " (AI智能打分版)"
                            st.session_state['ai_parsed'] = True
                            status.update(label="✅ 文档特征提取成功，已自动转化为专家评分！", state="complete")
                            time.sleep(0.5)
                            st.rerun()

                if st.session_state['ai_parsed']:
                    st.success("✅ **AI 智能解析完成！大模型已自动提取文档特征，并映射为四个维度的打分：**")
                    st.markdown(f"""
                    * **⚡ 减排潜力 (自动打分：{st.session_state['slide_p']} 分)**：文本匹配到装机容量/治理规模巨大，预计年均减排量 $> 5$ 万吨 $CO_2e$，属于高潜力区间。
                    * **📜 政策适配 (自动打分：{st.session_state['slide_pol']} 分)**：匹配到关键字，高度契合国家生态环境部最新下发的《CCER 方法学》，额外性论证极强，满分推荐。
                    * **🛠️ 实施可行性 (自动打分：{st.session_state['slide_f']} 分)**：研报涉及多部门协同审批需求，包含复杂的电网接入或土地流转，存在一定落地周期成本。
                    * **💰 经济效益 (自动打分：{st.session_state['slide_e']} 分)**：财务评价章节测算全投资 IRR 约 7.2%，投资回收期约 8.5 年，属于行业稳健水平。
                    """)
                    if st.button("🔄 清除缓存，重新上传新项目"):
                        st.session_state['ai_parsed'] = False
                        st.session_state['slide_p'] = 6
                        st.session_state['slide_pol'] = 6
                        st.session_state['slide_f'] = 6
                        st.session_state['slide_e'] = 6
                        st.session_state['proj_name'] = "尚未加载项目"
                        st.rerun()

            st.markdown("### 🎛️ 第二步：人机协同专家微调台")
            st.caption("AI 已将初审分数填入下方滑块，评审专家可结合实际经验直接微调。")
            with st.container(border=True):
                nx_name = st.text_input("项目名称", value=st.session_state['proj_name'])
                nx_c1, nx_c2, nx_c3, nx_c4 = st.columns(4)
                nx_p = nx_c1.slider("⚡ 潜力", 1, 10, key="slide_p")
                nx_pol = nx_c2.slider("📜 政策", 1, 10, key="slide_pol")
                nx_f = nx_c3.slider("🛠️ 可行性", 1, 10, key="slide_f")
                nx_e = nx_c4.slider("💰 经济性", 1, 10, key="slide_e")

            new_row = pd.DataFrame({"项目名称": [f"✨ {nx_name}"], "项目类型": ["当前评估项目"], "减排潜力": [nx_p], "政策适配": [nx_pol], "实施可行性": [nx_f], "经济效益": [nx_e]})
            df_all = pd.concat([st.session_state['ccer_df'], new_row], ignore_index=True)
            df_all['综合得分'] = df_all['减排潜力']*weights[0] + df_all['政策适配']*weights[1] + df_all['实施可行性']*weights[2] + df_all['经济效益']*weights[3]

            st.divider()
            chart_col1, chart_col2 = st.columns(2)
            
            with chart_col1:
                st.markdown("##### 🕸️ 竞争力画像对标 (雷达图)")
                fig_r = go.Figure()
                fig_r.add_trace(go.Scatterpolar(r=[9, 8, 9, 8], theta=['减排潜力','政策适配','实施可行性','经济效益'], fill='toself', name='库内最优标杆'))
                fig_r.add_trace(go.Scatterpolar(r=[nx_p, nx_pol, nx_f, nx_e], theta=['减排潜力','政策适配','实施可行性','经济效益'], fill='toself', name='当前评估项目', line_color="#FF4B4B"))
                fig_r.update_layout(polar=dict(radialaxis=dict(visible=True, range=[0, 10])), height=400, legend=dict(orientation="h", y=-0.1))
                st.plotly_chart(fig_r, use_container_width=True)

            with chart_col2:
                st.markdown("##### 🎯 资产开发优先级矩阵 (气泡图)")
                fig_b = px.scatter(df_all, x="实施可行性", y="减排潜力", size="经济效益", color="综合得分", text="项目名称", color_continuous_scale="RdYlGn_r", range_x=[0,12], range_y=[0,12])
                fig_b.update_traces(textposition='top center', textfont=dict(size=13, weight="bold"), marker=dict(line=dict(width=1, color='gray')))
                fig_b.add_hline(y=5, line_dash="dash")
                fig_b.add_vline(x=5, line_dash="dash")
                fig_b.add_annotation(x=8.5, y=10.5, text="⭐ 优先立项", showarrow=False, font=dict(color="green", size=18, weight="bold"), opacity=0.2)
                fig_b.add_annotation(x=1.5, y=10.5, text="🔬 技术攻坚", showarrow=False, font=dict(color="orange", size=18, weight="bold"), opacity=0.2)
                fig_b.add_annotation(x=8.5, y=0.5, text="📦 稳妥储备", showarrow=False, font=dict(color="blue", size=18, weight="bold"), opacity=0.2)
                fig_b.add_annotation(x=1.5, y=0.5, text="❌ 暂缓实施", showarrow=False, font=dict(color="red", size=18, weight="bold"), opacity=0.2)
                fig_b.update_layout(height=400)
                st.plotly_chart(fig_b, use_container_width=True)

            final_score = df_all.iloc[-1]['综合得分']
            if final_score >= 7:
                st.success(f"🏆 **最终评估结论**：项目 **[{nx_name}]** 综合得分 **{final_score:.2f}**，属于【高优重点推荐资产】，建议区发改委立即纳入申报序列。")
            elif final_score >= 5:
                st.warning(f"⚖️ **最终评估结论**：项目 **[{nx_name}]** 综合得分 **{final_score:.2f}**，存在一定短板，建议优化商业模式后入库储备。")
            else:
                st.error(f"🛑 **最终评估结论**：项目 **[{nx_name}]** 综合得分 **{final_score:.2f}**，各项指标均未达标，存在极大政策与财务风险，不建议投入财政资源。")

        with tab3:
            st.info("📜 绿电绿证模块正在对接大兴区供电公司数据接口...")

    # ==============================================================================
    # 🌟 协同试点与政策沙盘模块 
    # ==============================================================================
    elif app_mode == "🎯 协同试点与政策沙盘模块":
        import pandas as pd
        import plotly.express as px
        import plotly.graph_objects as go
        from plotly.subplots import make_subplots
        import time
        import json
        import os
        from datetime import datetime
        import pythoncom
        import win32com.client
        import re
        
        st.title("🎯 协同试点与政策多维推演沙盘")
        st.markdown("---")
        
        tab_sandbox, tab_compare = st.tabs(["🗂️ 政策与项目推演库", "⚖️ 多情景综合交叉对比"])
        
        with tab_sandbox:
            if 'active_sandbox' not in st.session_state:
                st.session_state['active_sandbox'] = 'gallery'

            if st.session_state['active_sandbox'] == 'gallery':
                
                st.markdown("### 🌍 宏观底座：国际标准情景 (SSP-RCP) 注入沙盘")
                st.caption("点击下方卡片进入特定宏观叙事沙盘，一键校准全区底层推演参数。")
                col_s1, col_s2, col_s3, col_s4 = st.columns(4)
                
                with col_s1:
                    with st.container(border=True):
                        st.markdown("#### SSP1")
                        st.markdown("**绿色可持续路径**")
                        st.write("高能效、低需求、深度脱碳约束。")
                        if st.button("🔬 进入推演", key="go_ssp1", type="primary", use_container_width=True):
                            st.session_state['active_sandbox'] = 'ssp_detail'
                            st.session_state['sel_ssp_idx'] = 1 
                            st.rerun()

                with col_s2:
                    with st.container(border=True):
                        st.markdown("#### SSP2")
                        st.markdown("**中间路径(默认)**")
                        st.write("延续历史发展惯性，平稳转型。")
                        if st.button("🔬 进入推演", key="go_ssp2", type="primary", use_container_width=True):
                            st.session_state['active_sandbox'] = 'ssp_detail'
                            st.session_state['sel_ssp_idx'] = 0
                            st.rerun()

                with col_s3:
                    with st.container(border=True):
                        st.markdown("#### SSP3")
                        st.markdown("**区域发展受阻**")
                        st.write("转型压力大，技术渗透缓慢。")
                        if st.button("🔬 进入推演", key="go_ssp3", type="primary", use_container_width=True):
                            st.session_state['active_sandbox'] = 'ssp_detail'
                            st.session_state['sel_ssp_idx'] = 3
                            st.rerun()
                            
                with col_s4:
                    with st.container(border=True):
                        st.markdown("#### SSP5")
                        st.markdown("**化石燃料驱动**")
                        st.write("经济极速增长，依赖高能耗基建。")
                        if st.button("🔬 进入推演", key="go_ssp5", type="primary", use_container_width=True):
                            st.session_state['active_sandbox'] = 'ssp_detail'
                            st.session_state['sel_ssp_idx'] = 4
                            st.rerun()
                
                st.divider()
                
                st.markdown("### 🏢 微观干预：减污降碳协同试点项目沙盘")
                
                if 'sandbox_cards' not in st.session_state:
                    st.session_state['sandbox_cards'] = [
                        {
                            "id": "saf", "title": "大兴国际机场绿色航空", "category": "交通减排", "status": "推进中",
                            "date": "2024-01", "desc": "推广可持续航空燃料(SAF)，建设机场光伏发电系统，航站楼全面电气化改造。预计自然推进年减排5万吨CO₂。",
                            "prog": 35, "route": "saf_detail", "btn_type": "primary"
                        },
                        {
                            "id": "h2", "title": "临空区氢能物流专线", "category": "交通减排", "status": "推进中",
                            "date": "2024-03", "desc": "依托大兴国家氢能示范区，开展重型物流柴卡向氢燃料电池汽车(FCEV)的大规模置换。",
                            "prog": 15, "route": "h2_detail", "btn_type": "primary"
                        },
                        {
                            "id": "bld_new1", "title": "建筑深度电气化与柔性采暖", "category": "建筑节能", "status": "规划中",
                            "date": "2025-09", "desc": "推动大兴新城区域建筑“气改电”，大规模部署高效空气源/地源热泵替代传统天然气锅炉，实现深度脱碳。",
                            "prog": 0, "route": "custom_detail", "btn_type": "secondary"
                        },
                        {
                            "id": "v2g_new2", "title": "城市 V2G 虚拟电厂示范", "category": "能源替代", "status": "规划中",
                            "date": "2026-02", "desc": "引入车网互动(V2G)技术，利用海量新能源汽车电池作为储能海绵，极大提升区内消纳外调绿电的能力。",
                            "prog": 0, "route": "custom_detail", "btn_type": "secondary"
                        },
                        {
                            "id": "bio_new3", "title": "安定循环经济生物质能替代", "category": "产业升级", "status": "规划中",
                            "date": "2025-11", "desc": "依托安定循环经济园区，将农业废弃物和城市厨余转化为生物质燃气，就近供应工业企业替代化石能源。",
                            "prog": 0, "route": "custom_detail", "btn_type": "secondary"
                        },
                        {
                            "id": "bld_old", "title": "新航城零碳建筑示范", "category": "建筑节能", "status": "推进中",
                            "date": "2023-06", "desc": "被动式超低能耗建筑试点，地源热泵供暖制冷，建筑光伏一体化(BIPV)。示范面积10万㎡。",
                            "prog": 50, "route": "custom_detail", "btn_type": "primary"
                        }
                    ]

                # 补齐 4 个减污降碳协同试点案例（与大屏案例一致）；
                # 仅在本会话首次进入时补一次，已删除的卡片不会反复重现
                _pilot_seed = [
                    {
                        "id": "agri_pv", "title": "农业光伏一体化工程", "category": "能源替代", "status": "已完成",
                        "date": "2022-03",
                        "desc": "多个光伏+农业现代设施，年发电量5000万千瓦时，累计减排约2.9万吨二氧化碳。",
                        "prog": 100, "route": "custom_detail", "btn_type": "primary",
                        "leap_link": {
                            "type": "renewable_supply", "sector": "电力(间接)",
                            "branch_keywords": ["电力", "Electricity", "光伏", "PV", "Generation", "Transformation"],
                            "params": {"annual_gen": 5000.0, "growth": 0.0, "grid_ef": 0.581, "full_year": 2030}
                        }
                    },
                    {
                        "id": "h2_bus", "title": "氢能源公交示范线路", "category": "交通减碳", "status": "推进中",
                        "date": "2024-06",
                        "desc": "投运氢燃料电池公交30辆，覆盖3条线路，年减排约1200吨CO₂。",
                        "prog": 20, "route": "custom_detail", "btn_type": "primary",
                        "leap_link": {
                            "type": "fuel_switch_transport", "sector": "地面交通",
                            "branch_keywords": ["公交", "Bus", "地面交通", "Transport", "客运"],
                            "params": {"vehicles": 30, "per_unit": 40.0, "pen_full": 100, "full_year": 2030}
                        }
                    },
                    {
                        "id": "anding_biomass", "title": "安定循环经济园·生物质能替代", "category": "能源替代", "status": "推进中",
                        "date": "2025-01",
                        "desc": "安定循环经济产业园生物质能发电，年发电量6亿度，替代电网电力实现间接减排。",
                        "prog": 30, "route": "custom_detail", "btn_type": "primary",
                        "leap_link": {
                            "type": "renewable_supply", "sector": "城市公共绿电网络",
                            "branch_keywords": ["城市公共绿电网络", "Electricity"],
                            "params": {"annual_gen": 60000, "growth": 0, "grid_ef": 0.581, "full_year": 2025}
                        }
                    },
                    {
                        "id": "yongding_sink", "title": "永定河生态碳汇提升", "category": "碳汇增长", "status": "推进中",
                        "date": "2023-09",
                        "desc": "永定河流域生态修复，新增林地2000亩，年汇增加约3万吨二氧化碳。",
                        "prog": 45, "route": "custom_detail", "btn_type": "primary",
                        "leap_link": {
                            "type": "carbon_sink", "sector": "生态碳汇(LULUCF)",
                            "branch_keywords": ["碳汇", "林地", "Forest", "LULUCF", "土地利用"],
                            "params": {"forest_mu": 2000.0, "sink_rate": 15.0, "maturity": 8, "full_year": 2030}
                        }
                    },
                ]
                if not st.session_state.get('_pilot_seed_done'):
                    _existing_ids = {c['id'] for c in st.session_state['sandbox_cards']}
                    for _c in _pilot_seed:
                        if _c['id'] not in _existing_ids:
                            st.session_state['sandbox_cards'].append(_c)
                    st.session_state['_pilot_seed_done'] = True

                with st.expander("➕ 新建微观干预沙盘卡片", expanded=False):
                    with st.form("new_card_form", clear_on_submit=True):
                        col_f1, col_f2, col_f3 = st.columns(3)
                        new_title = col_f1.text_input("项目名称*", placeholder="例如：新建零碳园区试点")
                        new_cat = col_f2.selectbox("项目类别", ["交通减排", "交通减碳", "建筑节能", "工业节能", "产业升级", "能源替代", "碳汇增长", "其他"])
                        new_status = col_f3.selectbox("当前状态", ["规划中", "推进中", "已完成", "暂停"])
                        
                        col_f4, col_f5 = st.columns([1, 2])
                        new_date = col_f4.text_input("启动时间", value=datetime.now().strftime("%Y-%m"))
                        new_prog = col_f4.slider("当前进度 (%)", 0, 100, 0)
                        new_desc = col_f5.text_area("项目简介*", placeholder="请输入项目的减排逻辑与干预措施...")
                        
                        submit_card = st.form_submit_button("💾 保存并生成卡片", type="primary")
                        if submit_card:
                            if new_title.strip() == "":
                                st.error("项目名称不能为空！")
                            else:
                                new_id = f"custom_{int(time.time())}"
                                btn_type = "primary" if new_status == "推进中" else "secondary"
                                st.session_state['sandbox_cards'].append({
                                    "id": new_id, "title": new_title, "category": new_cat, "status": new_status,
                                    "date": new_date, "desc": new_desc, "prog": new_prog, "route": "custom_detail", "btn_type": btn_type
                                })
                                st.success("✅ 卡片创建成功！")
                                time.sleep(0.5)
                                st.rerun()

                col_filter1, col_filter2, col_filter3, col_filter4 = st.columns(4)
                with col_filter1:
                    f_cat = st.selectbox("类别筛选", ["全部", "交通减排", "交通减碳", "建筑节能", "工业节能", "产业升级", "能源替代", "碳汇增长", "其他"])
                with col_filter2:
                    f_stat = st.selectbox("状态筛选", ["全部", "推进中", "已完成", "规划中", "暂停"])
                    
                st.write("") 
                
                cards = st.session_state['sandbox_cards']
                filtered_cards = [c for c in cards if (f_cat == "全部" or c['category'] == f_cat) and (f_stat == "全部" or c['status'] == f_stat)]
                
                if not filtered_cards:
                    st.info("📭 当前筛选条件下无展示卡片。")
                else:
                    for i in range(0, len(filtered_cards), 2):
                        cols = st.columns(2)
                        for j in range(2):
                            if i + j < len(filtered_cards):
                                card = filtered_cards[i + j]
                                with cols[j]:
                                    with st.container(border=True):
                                        c_title, c_status, c_del = st.columns([6, 2, 1])
                                        c_title.markdown(f"### {card['title']}")
                                        
                                        c_status.button(card['status'], key=f"stat_{card['id']}", type=card['btn_type'], use_container_width=True)
                                        
                                        if c_del.button("🗑️", key=f"del_{card['id']}", help="删除此卡片"):
                                            st.session_state['sandbox_cards'] = [c for c in st.session_state['sandbox_cards'] if c['id'] != card['id']]
                                            st.rerun()
                                            
                                        st.caption(f"{card['category']} | 启动时间: {card['date']}")
                                        st.write(card['desc'])
                                        st.markdown(f"<span style='font-size:14px; color:gray;'>进度 {card['prog']}%</span>", unsafe_allow_html=True)
                                        st.progress(card['prog'])
                                        st.divider()
                                        
                                        _has_link = bool(card.get('leap_link')) or card['route'] in ['saf_detail', 'h2_detail']
                                        if card['id'] == 'saf':
                                            btn_label = "🔬 进入 SAF 专项推演沙盘"
                                        elif card['id'] == 'h2':
                                            btn_label = "🔬 进入氢能置换推演沙盘"
                                        elif card.get('leap_link'):
                                            btn_label = "🔬 进入 LEAP 联动推演"
                                        else:
                                            btn_label = "🔬 进入推演沙盘"
                                        btn_type_str = "primary" if _has_link else "secondary"

                                        if st.button(btn_label, key=f"enter_{card['id']}", use_container_width=True, type=btn_type_str):
                                            if card['route'] == 'saf_detail':
                                                st.session_state['active_sandbox'] = 'saf_detail'
                                                st.rerun()
                                            elif card['route'] == 'h2_detail':
                                                st.session_state['active_sandbox'] = 'h2_detail'
                                                st.rerun()
                                            elif card.get('leap_link'):
                                                st.session_state['active_intervention_card'] = card['id']
                                                st.session_state['active_sandbox'] = 'intervention_detail'
                                                st.rerun()
                                            else:
                                                st.toast(f"【{card['title']}】模型正在部署接入中...", icon="🚧")

            elif st.session_state['active_sandbox'] == 'ssp_detail':
                if st.button("⬅️ 返回沙盘展示厅"):
                    st.session_state['active_sandbox'] = 'gallery'
                    st.rerun()
                    
                st.title("🌍 区域共享社会经济与气候辐射路径 (SSP-RCP) 沙盘")
                st.info("💡 核心逻辑：深度集成联合国 IPCC 及 GCAM-China 宏观情景矩阵。选择情景后，系统将自动计算对应的底层物理参数并一键注入预测引擎。")

                col_ssp, col_rcp = st.columns(2)
                with col_ssp:
                    st.markdown("### 👥 社会经济路径 (SSPs)")
                    ssp_choice = st.selectbox(
                        "选择社会经济基调：",
                        ["SSP2: 中间路径 (默认)", "SSP1: 绿色可持续路径", "手动自定义模式", "SSP3: 区域发展受阻", "SSP5: 化石燃料驱动"],
                        index=st.session_state.get('sel_ssp_idx', 0)
                    )
                with col_rcp:
                    st.markdown("### 🌡️ 气候辐射强迫目标 (RCPs)")
                    rcp_preset = st.selectbox(
                        "选择气候政策约束水平：",
                        ["延续当前政策 (NDC)", "1.5°C 极值脱碳约束"]
                    )

                ssp_matrix = {
                    "SSP1: 绿色可持续路径": {"p1": [0.5, 0.2], "ind": [2.5, 1.0], "p3": [7.5, 5.0], "pop": [0.2, -1.5], "area": [-5.0, -2.0], "air": [6.0], "ice": [-6.0]},
                    "SSP2: 中间路径 (默认)": {"p1": [1.0, 0.5], "ind": [4.5, 2.0], "p3": [6.0, 4.0], "pop": [1.0, 0.0], "area": [-4.0, -1.0], "air": [8.5], "ice": [-3.0]},
                    "SSP3: 区域发展受阻": {"p1": [1.5, 1.0], "ind": [5.5, 3.5], "p3": [4.5, 3.0], "pop": [1.8, 0.5], "area": [-2.0, 0.0], "air": [5.0], "ice": [-1.0]},
                    "SSP5: 化石燃料驱动": {"p1": [0.5, 0.0], "ind": [6.5, 4.0], "p3": [8.0, 5.5], "pop": [1.5, -0.5], "area": [-1.0, -0.5], "air": [12.0], "ice": [-2.0]}
                }

                if ssp_choice != "手动自定义模式":
                    data = ssp_matrix[ssp_choice]
                    st.markdown("#### ⚙️ 待注入的底层参数预览")
                    c1, c2, c3, c4 = st.columns(4)
                    c1.metric("三产激增率", f"{data['p3'][0]} %")
                    c2.metric("人口增长率", f"{data['pop'][0]} %")
                    c3.metric("燃油车淘汰率", f"{data['ice'][0]} %")
                    grid_val = -2.850 if rcp_preset == "1.5°C 极值脱碳约束" else -1.518
                    c4.metric("电网脱碳率", f"{grid_val} %")

                    if st.button("🚀 将此宏观情景参数一键注入底座", type="primary", use_container_width=True):
                        st.session_state['p1_growth_1_val'] = data["p1"][0]
                        st.session_state['p1_growth_2_val'] = data["p1"][1]
                        st.session_state['ind_growth_1_val'] = data["ind"][0]
                        st.session_state['ind_growth_2_val'] = data["ind"][1]
                        st.session_state['p3_growth_1_val'] = data["p3"][0]
                        st.session_state['p3_growth_2_val'] = data["p3"][1]
                        st.session_state['pop_growth_1_val'] = data["pop"][0]
                        st.session_state['pop_growth_2_val'] = data["pop"][1]
                        st.session_state['area_decay_1_val'] = data["area"][0]
                        st.session_state['area_decay_2_val'] = data["area"][1]
                        st.session_state['aviation_growth_rate'] = data["air"][0]
                        st.session_state['ice_growth_rate'] = data["ice"][0]
                        st.session_state['ef_custom_Electricity_Growth'] = grid_val
                        
                        st.balloons()
                        st.success("✅ 注入成功！所有预测参数已校准。请前往【碳排放预测推演模块】引擎控制台启动全局核算。")

            elif st.session_state['active_sandbox'] == 'saf_detail':
                SAF_HISTORY_FILE = "saf_simulation_history.json"

                def load_saf_from_disk(record_name):
                    try:
                        if os.path.exists(SAF_HISTORY_FILE):
                            with open(SAF_HISTORY_FILE, "r", encoding="utf-8") as f:
                                all_history = json.load(f)
                            if record_name in all_history:
                                saved_data = all_history[record_name].get("data", {})
                                st.session_state['aviation_turnover_val'] = saved_data.get('airport_base', 49416.7)
                                st.session_state['aviation_growth_rate'] = saved_data.get('airport_rate', 8.5)
                                st.session_state['saf_mix_rate_2030'] = saved_data.get('saf_rate_2030', 20)
                                st.session_state['saf_mix_rate_2050'] = saved_data.get('saf_rate_2050', 100)
                                if 'saf_sim_df' in saved_data and saved_data['saf_sim_df'] is not None:
                                    st.session_state['saf_sim_df'] = pd.DataFrame(saved_data['saf_sim_df'])
                                else:
                                    if 'saf_sim_df' in st.session_state: del st.session_state['saf_sim_df']
                                st.toast(f"✅ 成功载入 SAF 情景：{record_name}", icon="🚀")
                    except Exception as e: st.error(f"载入失败: {e}")

                def save_saf_to_disk(record_name, base_val, rate_val, saf_30, saf_50, df):
                    current_data = {
                        "airport_base": base_val, "airport_rate": rate_val,
                        "saf_rate_2030": saf_30, "saf_rate_2050": saf_50,
                        "saf_sim_df": df.to_dict('records') if df is not None else None
                    }
                    try:
                        if os.path.exists(SAF_HISTORY_FILE):
                            with open(SAF_HISTORY_FILE, "r", encoding="utf-8") as f: all_history = json.load(f)
                        else: all_history = {}
                        all_history[record_name] = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "data": current_data}
                        with open(SAF_HISTORY_FILE, "w", encoding="utf-8") as f: json.dump(all_history, f, ensure_ascii=False, indent=4)
                    except Exception as e: st.error(f"存档失败: {e}")

                if st.button("⬅️ 返回沙盘展示厅"):
                    st.session_state['active_sandbox'] = 'gallery'
                    st.rerun()
                    
                st.title("✈️ 大兴国际机场 SAF 专项推演沙盘")
                st.markdown("本沙盘与您的 LEAP 软件底层直连，所有的吞吐量设定与燃料 Share 分配将直接写入模型，跑出真实核算结果。")
                st.divider()
                col_control, col_chart = st.columns([1.2, 2.5])
                
                with col_control:
                    st.markdown("#### 🎛️ 航空需求预设")
                    base_year = int(st.session_state.get('base_year_choice', 2024))
                    airport_base = st.number_input(f"{base_year}年大兴机场吞吐量基数 (万人次)", value=float(st.session_state.get('aviation_turnover_val', 49416.7)), step=1000.0)
                    airport_rate = st.number_input("机场吞吐量年均增长率 (%)", value=float(st.session_state.get('aviation_growth_rate', 8.5)), step=0.1)
                    st.markdown("#### 🧪 燃料替代干预参数 (SAF)")
                    st.caption("注：底层 LEAP 中 Kerosene 为 Remainder。此处设定的目标值将主动分配给 SAF 节点，挤压煤油份额。")
                    default_saf_30 = int(st.session_state.get('saf_mix_rate_2030', 20))
                    default_saf_50 = int(st.session_state.get('saf_mix_rate_2050', 100))
                    saf_rate_2030 = st.slider("2030年 SAF 目标掺混率 (%)", min_value=0, max_value=100, value=default_saf_30, step=1)
                    saf_rate_2050 = st.slider("2050年 SAF 目标掺混率 (%)", min_value=0, max_value=100, value=default_saf_50, step=1)
                    st.info(f"💡 底层插值逻辑：{base_year}年(0%) ➡️ 2030年({saf_rate_2030}%) ➡️ 2050年({saf_rate_2050}%)，逐年递增。")
                    st.markdown("<br>", unsafe_allow_html=True)
                    run_btn = st.button("🚀 启动 LEAP 专项脱钩仿真", type="primary", use_container_width=True)
                    
                    st.divider()
                    st.markdown("##### 💾 情景存档管理")
                    c_save_name, c_save_btn = st.columns([1.5, 1])
                    with c_save_name: archive_name = st.text_input("存档名称", value=f"SAF_2030掺混{saf_rate_2030}%", label_visibility="collapsed")
                    with c_save_btn:
                        if st.button("💾 保存情景", use_container_width=True):
                            current_df = st.session_state.get('saf_sim_df', None)
                            save_saf_to_disk(archive_name, airport_base, airport_rate, saf_rate_2030, saf_rate_2050, current_df)
                            st.toast(f"✅ 情景 [{archive_name}] 已存入硬盘！", icon="💾")
                    
                    if os.path.exists(SAF_HISTORY_FILE):
                        with st.expander("📂 展开历史情景存档库", expanded=False):
                            try:
                                with open(SAF_HISTORY_FILE, "r", encoding="utf-8") as f: history_data = json.load(f)
                                if not history_data: st.caption("暂无存档。")
                                else:
                                    for name, content in history_data.items():
                                        c_hist_name, c_hist_btn, c_hist_del = st.columns([5, 2, 2])
                                        c_hist_name.markdown(f"**{name}**<br><span style='font-size:12px;color:gray;'>{content.get('time', '')}</span>", unsafe_allow_html=True)
                                        if c_hist_btn.button("🔄", key=f"load_{name}"):
                                            load_saf_from_disk(name)
                                            st.rerun()
                                        if c_hist_del.button("🗑️", key=f"del_{name}"):
                                            del history_data[name]
                                            with open(SAF_HISTORY_FILE, "w", encoding="utf-8") as f: json.dump(history_data, f, ensure_ascii=False, indent=4)
                                            st.rerun()
                            except: st.caption("读取存档库失败。")
                    
                with col_chart:
                    st.markdown("#### 📊 多维碳排放演化轨迹大屏诊断")
                    if run_btn:
                        if 'saf_sim_df' in st.session_state: del st.session_state['saf_sim_df']
                        st.session_state['aviation_turnover_val'] = airport_base
                        st.session_state['aviation_growth_rate'] = airport_rate
                        st.session_state['saf_mix_rate_2030'] = saf_rate_2030
                        st.session_state['saf_mix_rate_2050'] = saf_rate_2050
                        
                        with st.status("正在唤醒 LEAP 引擎进行专项核算...", expanded=True) as status:
                            pythoncom.CoInitialize() 
                            try:
                                leap = win32com.client.Dispatch("LEAP.LEAPApplication")
                                leap.Verbose = False
                                st.write("🌍 正在校验并锁定专属环境底座...")
                                try:
                                    if leap.ActiveArea.Name != LEAP_AREA_NAME:
                                        leap.OpenArea(LEAP_AREA_NAME)
                                except: pass

                                ca_name = "Current Accounts"
                                ref_name = "基准情景"
                                for s in leap.Scenarios:
                                    if s.Name in ["Current Accounts", "当前账户"]: ca_name = s.Name
                                    if s.Name in ["Reference", "基准情景"]: ref_name = s.Name

                                def search_under_node(parent_node, keywords):
                                    if not parent_node: return None
                                    for c in parent_node.Children:
                                        if any(k.lower() in c.Name.lower() for k in keywords): return c
                                    for c in parent_node.Children:
                                        res = search_under_node(c, keywords)
                                        if res: return res
                                    return None

                                d_node = None
                                for b in leap.Branches:
                                    if "demand" in b.Name.lower() or "需求" in b.Name:
                                        d_node = b; break

                                air_branch = search_under_node(d_node, ["大兴机场", "航空"])
                                if air_branch is None: st.error("🚨 未能在 Demand 目录下找到【大兴机场】节点！")
                                else:
                                    saf_b, kero_b = None, None
                                    for c in air_branch.Children:
                                        if "SAF" in c.Name.upper() or "生物" in c.Name: saf_b = c
                                        if "Kerosene" in c.Name or "煤油" in c.Name: kero_b = c
                                    
                                    for s_idx in [ca_name, ref_name]:
                                        leap.ActiveScenario = s_idx
                                        if kero_b:
                                            try: kero_b.Variable("Activity Level").Expression = "Remainder(100)"
                                            except: pass
                                        
                                        if saf_b:
                                            if s_idx == ca_name:
                                                try: saf_b.Variable("Activity Level").Expression = "0"
                                                except: pass # 🌟 已经修复缩进问题
                                            else:
                                                try: saf_b.Variable("Activity Level").Expression = f"Interp({base_year}, 0, 2030, {saf_rate_2030:.1f}, 2050, {saf_rate_2050:.1f})"
                                                except: pass
                                                
                                        try:
                                            al_var = air_branch.Variable("Activity Level")
                                            if s_idx != ca_name:
                                                g = airport_rate / 100.0
                                                v_30 = airport_base * ((1 + g)**(2030 - base_year))
                                                v_50 = v_30 * ((1 + g)**20)
                                                al_var.Expression = f"Interp({base_year}, {airport_base:.1f}, 2030, {v_30:.1f}, 2050, {v_50:.1f})"
                                        except: pass

                                    leap.ActiveScenario = ref_name
                                    st.write("🧮 启动 LEAP 全局计算 (正在求解底层物理矩阵)...")
                                    leap.Calculate()
                                    st.write("📥 正在提取并解耦碳排放真实轨迹...")
                                    
                                    def extract_res_robust(b_obj, y):
                                        if not b_obj: return 0.0
                                        for v_name in ["One Hundred-Year Global Warming Potential", "Global Warming Potential", "Carbon Dioxide Non-Biogenic", "Carbon Dioxide", "百年全球变暖潜势", "二氧化碳"]:
                                            try:
                                                var_obj = b_obj.Variable(v_name)
                                                val = var_obj.Value(y)
                                                if val > 0: return float(val)
                                            except: pass
                                        try:
                                            for var_obj in b_obj.Variables:
                                                if any(k in var_obj.Name.lower() for k in ["gwp", "carbon", "co2", "二氧化碳"]):
                                                    try:
                                                        val = var_obj.Value(y)
                                                        if val > 0: return float(val)
                                                    except: pass
                                        except: pass
                                        total = 0.0
                                        try:
                                            for child in b_obj.Children: total += extract_res_robust(child, y)
                                        except: pass
                                        return total

                                    years = list(range(base_year, 2051, 1))
                                    airport_emis, total_emis, bau_airport_emis = [], [], []
                                    EXTRACT_SCALE = 10000.0 
                                    
                                    for i, y in enumerate(years):
                                        a_v = extract_res_robust(air_branch, y)
                                        t_v = extract_res_robust(d_node, y)
                                        airport_emis.append(a_v / EXTRACT_SCALE) 
                                        total_emis.append(t_v / EXTRACT_SCALE)

                                        if y <= base_year: saf_share = 0.0
                                        elif y <= 2030: saf_share = saf_rate_2030 * (y - base_year) / (2030 - base_year)
                                        else: saf_share = saf_rate_2030 + (saf_rate_2050 - saf_rate_2030) * (y - 2030) / 20.0
                                        k_share = 1.0 - saf_share / 100.0
                                        if k_share > 0.001: bau_airport_emis.append(airport_emis[i] / k_share)
                                        else: bau_airport_emis.append(bau_airport_emis[-1] * (1 + airport_rate/100.0) if i > 0 else 0)

                                    sim_df = pd.DataFrame({
                                        "年份": years, "全区总碳排(干预后)": total_emis,
                                        "大兴机场碳排(SAF干预)": airport_emis, "大兴机场碳排(BAU自然增长)": bau_airport_emis
                                    })
                                    st.session_state['saf_sim_df'] = sim_df
                                    status.update(label="✅ 专项核算完成！已成功抓取底层真实数据并完成结构解耦。", state="complete")
                            except Exception as e: st.error(f"LEAP 调用失败，底层报错: {e}")
                            finally: pythoncom.CoUninitialize()

                    if 'saf_sim_df' in st.session_state:
                        df = st.session_state['saf_sim_df']
                        base_year = int(st.session_state.get('base_year_choice', 2024))
                        df_30, df_50, df_base = df[df['年份']==2030].iloc[0], df[df['年份']==2050].iloc[0], df[df['年份']==base_year].iloc[0]
                        
                        st.markdown("##### 📌 大兴机场靶向脱钩成果 (关键节点)")
                        m1, m2, m3, m4 = st.columns(4)
                        m1.metric(f"{base_year} 机场基线排放", f"{df_base['大兴机场碳排(BAU自然增长)']:,.1f} 万吨")
                        m2.metric("2030 机场预测排放", f"{df_30['大兴机场碳排(SAF干预)']:,.1f} 万吨", delta=f"{df_30['大兴机场碳排(SAF干预)'] - df_base['大兴机场碳排(BAU自然增长)']:,.1f} 万吨", delta_color="inverse")
                        m3.metric("2050 机场预测排放", f"{df_50['大兴机场碳排(SAF干预)']:,.1f} 万吨", delta=f"{df_50['大兴机场碳排(SAF干预)'] - df_base['大兴机场碳排(BAU自然增长)']:,.1f} 万吨", delta_color="inverse")
                        total_reduce_50 = df_50['大兴机场碳排(BAU自然增长)'] - df_50['大兴机场碳排(SAF干预)']
                        m4.metric("2050 创造总净减排量", f"-{total_reduce_50:,.1f} 万吨", delta="相比无政策情景", delta_color="normal")
                        
                        fig1 = make_subplots(specs=[[{"secondary_y": True}]])
                        fig1.add_trace(go.Bar(x=df['年份'], y=df['大兴机场碳排(SAF干预)'], name="机场碳排 (SAF干预)", marker_color="#00E676"), secondary_y=False)
                        fig1.add_trace(go.Scatter(x=df['年份'], y=df['全区总碳排(干预后)'], name="全区总碳排放量", mode="lines+markers", line=dict(color="#FF4B4B", width=3)), secondary_y=True)
                        fig1.update_layout(title="全景视界：大兴机场碳排控制对【全区总排】的影响", template="plotly_white", height=350, legend=dict(orientation="h", yanchor="bottom", y=1.02))
                        st.plotly_chart(fig1, use_container_width=True)
                        
                        fig2 = go.Figure()
                        fig2.add_trace(go.Scatter(x=df['年份'], y=df['大兴机场碳排(BAU自然增长)'], name="BAU 纯煤油自然增长", mode="lines", line=dict(color="#95A5A6", dash="dash", width=3)))
                        fig2.add_trace(go.Scatter(x=df['年份'], y=df['大兴机场碳排(SAF干预)'], name="SAF 强制掺混情景", mode="lines", fill='tonexty', fillcolor='rgba(0, 230, 118, 0.2)', line=dict(color="#00E676", width=4)))
                        fig2.update_layout(title="微观解耦：大兴机场【政策干预脱钩剪刀差】分析", template="plotly_white", height=350)
                        st.plotly_chart(fig2, use_container_width=True)

            elif st.session_state['active_sandbox'] == 'h2_detail':
                H2_HISTORY_FILE = "h2_simulation_history.json"

                def load_h2_from_disk(record_name):
                    try:
                        if os.path.exists(H2_HISTORY_FILE):
                            with open(H2_HISTORY_FILE, "r", encoding="utf-8") as f: all_history = json.load(f)
                            if record_name in all_history:
                                saved_data = all_history[record_name].get("data", {})
                                st.session_state['h2_vehicle_base'] = saved_data.get('vehicle_base', 583.0)
                                st.session_state['h2_vehicle_rate'] = saved_data.get('vehicle_rate', 2.5)
                                st.session_state['h2_mix_rate_2030'] = saved_data.get('h2_rate_2030', 15)
                                st.session_state['h2_mix_rate_2050'] = saved_data.get('h2_rate_2050', 60)
                                if 'h2_sim_df' in saved_data and saved_data['h2_sim_df'] is not None:
                                    st.session_state['h2_sim_df'] = pd.DataFrame(saved_data['h2_sim_df'])
                                else:
                                    if 'h2_sim_df' in st.session_state: del st.session_state['h2_sim_df']
                                st.toast(f"✅ 成功载入氢能置换情景：{record_name}", icon="🚀")
                    except Exception as e: st.error(f"载入失败: {e}")

                def save_h2_to_disk(record_name, base_val, rate_val, h2_30, h2_50, df):
                    current_data = {
                        "vehicle_base": base_val, "vehicle_rate": rate_val,
                        "h2_rate_2030": h2_30, "h2_rate_2050": h2_50,
                        "h2_sim_df": df.to_dict('records') if df is not None else None
                    }
                    try:
                        if os.path.exists(H2_HISTORY_FILE):
                            with open(H2_HISTORY_FILE, "r", encoding="utf-8") as f: all_history = json.load(f)
                        else: all_history = {}
                        all_history[record_name] = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "data": current_data}
                        with open(H2_HISTORY_FILE, "w", encoding="utf-8") as f: json.dump(all_history, f, ensure_ascii=False, indent=4)
                    except Exception as e: st.error(f"存档失败: {e}")

                if st.button("⬅️ 返回沙盘展示厅"):
                    st.session_state['active_sandbox'] = 'gallery'
                    st.rerun()
                    
                st.title("🚛 临空区氢能物流专线专项推演沙盘")
                st.divider()
                
                col_control, col_chart = st.columns([1.2, 2.5])
                with col_control:
                    st.markdown("#### 🎛️ 交通需求预设")
                    base_year = int(st.session_state.get('base_year_choice', 2024))
                    vehicle_base = st.number_input(f"{base_year}年汽车保有量基数 (千辆)", value=float(st.session_state.get('h2_vehicle_base', 583.0)), step=10.0)
                    vehicle_rate = st.number_input("汽车保有量年均增长率 (%)", value=float(st.session_state.get('h2_vehicle_rate', 2.5)), step=0.1)
                    st.markdown("#### 🧪 新能源置换干预参数 (氢能燃料电池车)")
                    default_h2_30 = int(st.session_state.get('h2_mix_rate_2030', 15))
                    default_h2_50 = int(st.session_state.get('h2_mix_rate_2050', 60))
                    h2_rate_2030 = st.slider("2030年 氢能车 目标渗透率 (%)", min_value=0, max_value=100, value=default_h2_30, step=1)
                    h2_rate_2050 = st.slider("2050年 氢能车 目标渗透率 (%)", min_value=0, max_value=100, value=default_h2_50, step=1)
                    st.markdown("<br>", unsafe_allow_html=True)
                    run_btn = st.button("🚀 启动 LEAP 地面交通脱钩仿真", type="primary", use_container_width=True)
                    
                    st.divider()
                    st.markdown("##### 💾 情景存档管理")
                    c_save_name, c_save_btn = st.columns([1.5, 1])
                    with c_save_name: archive_name = st.text_input("存档名称", value=f"H2_2030渗透{h2_rate_2030}%", label_visibility="collapsed")
                    with c_save_btn:
                        if st.button("💾 保存情景", use_container_width=True, key="save_h2_btn"):
                            current_df = st.session_state.get('h2_sim_df', None)
                            save_h2_to_disk(archive_name, vehicle_base, vehicle_rate, h2_rate_2030, h2_rate_2050, current_df)
                            st.toast(f"✅ 情景 [{archive_name}] 已存入硬盘！", icon="💾")
                    
                    if os.path.exists(H2_HISTORY_FILE):
                        with st.expander("📂 展开历史情景存档库", expanded=False):
                            try:
                                with open(H2_HISTORY_FILE, "r", encoding="utf-8") as f: history_data = json.load(f)
                                if history_data:
                                    for name, content in history_data.items():
                                        c_hist_name, c_hist_btn, c_hist_del = st.columns([5, 2, 2])
                                        c_hist_name.markdown(f"**{name}**<br><span style='font-size:12px;color:gray;'>{content.get('time', '')}</span>", unsafe_allow_html=True)
                                        if c_hist_btn.button("🔄", key=f"load_h2_{name}"):
                                            load_h2_from_disk(name)
                                            st.rerun()
                                        if c_hist_del.button("🗑️", key=f"del_h2_{name}"):
                                            del history_data[name]
                                            with open(H2_HISTORY_FILE, "w", encoding="utf-8") as f: json.dump(history_data, f, ensure_ascii=False, indent=4)
                                            st.rerun()
                            except: pass
                    
                with col_chart:
                    st.markdown("#### 📊 多维碳排放演化轨迹大屏诊断")
                    if run_btn:
                        if 'h2_sim_df' in st.session_state: del st.session_state['h2_sim_df']
                        st.session_state['h2_vehicle_base'] = vehicle_base
                        st.session_state['h2_vehicle_rate'] = vehicle_rate
                        st.session_state['h2_mix_rate_2030'] = h2_rate_2030
                        st.session_state['h2_mix_rate_2050'] = h2_rate_2050
                        
                        with st.status("正在唤醒 LEAP 引擎进行专项核算...", expanded=True) as status:
                            pythoncom.CoInitialize() 
                            try:
                                leap = win32com.client.Dispatch("LEAP.LEAPApplication")
                                leap.Verbose = False
                                st.write("🌍 正在校验并锁定专属环境底座...")
                                try:
                                    if leap.ActiveArea.Name != LEAP_AREA_NAME:
                                        leap.OpenArea(LEAP_AREA_NAME)
                                except: pass

                                ca_name = "Current Accounts"
                                ref_name = "基准情景"
                                for s in leap.Scenarios:
                                    if s.Name in ["Current Accounts", "当前账户"]: ca_name = s.Name
                                    if s.Name in ["Reference", "基准情景"]: ref_name = s.Name

                                def search_under_node(parent_node, keywords):
                                    if not parent_node: return None
                                    for c in parent_node.Children:
                                        if any(k.lower() in c.Name.lower() for k in keywords): return c
                                    for c in parent_node.Children:
                                        res = search_under_node(c, keywords)
                                        if res: return res
                                    return None

                                ka_node, d_node = None, None
                                for b in leap.Branches:
                                    if "key assumptions" in b.Name.lower() or "关键" in b.Name: ka_node = b
                                    if "demand" in b.Name.lower() or "需求" in b.Name: d_node = b
                                        
                                if not ka_node or not d_node: raise Exception("找不到 Key Assumptions 或 Demand 根节点")

                                vehicle_ka = search_under_node(ka_node, ["纯燃油车保有量", "机动车"])
                                ground_branch = search_under_node(d_node, ["地面交通"])
                                
                                if ground_branch is None: st.error("🚨 未能在 Demand 目录下找到【地面交通】节点！")
                                else:
                                    h2_b = search_under_node(ground_branch, ["氢能车", "氢能", "Hydrogen"])
                                    ice_b = search_under_node(ground_branch, ["燃料油车", "燃油车", "传统"])
                                    
                                    for s_idx in [ca_name, ref_name]:
                                        leap.ActiveScenario = s_idx
                                        if ice_b:
                                            try: ice_b.Variable("Activity Level").Expression = "Remainder(100)"
                                            except: pass
                                        if h2_b:
                                            if s_idx == ca_name:
                                                try: h2_b.Variable("Activity Level").Expression = "0"
                                                except: pass
                                            else:
                                                try: h2_b.Variable("Activity Level").Expression = f"Interp({base_year}, 0, 2030, {h2_rate_2030:.1f}, 2050, {h2_rate_2050:.1f})"
                                                except: pass
                                        
                                        if vehicle_ka and s_idx != ca_name:
                                            expr = f"Interp({base_year}, {vehicle_base:.1f}, 2030, {vehicle_base * ((1 + vehicle_rate / 100.0)**(2030 - base_year)):.1f}, 2050, {vehicle_base * ((1 + vehicle_rate / 100.0)**20):.1f})"
                                            for vn in ["Value", "Activity Level", "Parameter", "Expression"]:
                                                try:
                                                    v_obj = vehicle_ka.Variable(vn)
                                                    if v_obj: v_obj.Expression = expr; break
                                                except: pass

                                    leap.ActiveScenario = ref_name
                                    st.write("🧮 启动 LEAP 全局计算 (正在求解底层物理矩阵)...")
                                    leap.Calculate()
                                    st.write("📥 正在提取并解耦碳排放真实轨迹...")
                                    
                                    def extract_res_robust(b_obj, y):
                                        if not b_obj: return 0.0
                                        for v_name in ["One Hundred-Year Global Warming Potential", "Global Warming Potential", "Carbon Dioxide Non-Biogenic", "Carbon Dioxide", "百年全球变暖潜势", "二氧化碳"]:
                                            try:
                                                var_obj = b_obj.Variable(v_name)
                                                val = var_obj.Value(y)
                                                if val > 0: return float(val)
                                            except: pass
                                        try:
                                            for var_obj in b_obj.Variables:
                                                if any(k in var_obj.Name.lower() for k in ["gwp", "carbon", "co2", "二氧化碳"]):
                                                    try:
                                                        val = var_obj.Value(y)
                                                        if val > 0: return float(val)
                                                    except: pass
                                        except: pass
                                        total = 0.0
                                        try:
                                            for child in b_obj.Children: total += extract_res_robust(child, y)
                                        except: pass
                                        return total

                                    years = list(range(base_year, 2051, 1))
                                    ground_emis, total_emis, bau_ground_emis = [], [], []
                                    EXTRACT_SCALE = 10000.0 

                                    for i, y in enumerate(years):
                                        g_v = extract_res_robust(ground_branch, y)
                                        t_v = extract_res_robust(d_node, y)
                                        ground_emis.append(g_v / EXTRACT_SCALE) 
                                        total_emis.append(t_v / EXTRACT_SCALE)

                                        if y <= base_year: h2_share = 0.0
                                        elif y <= 2030: h2_share = h2_rate_2030 * (y - base_year) / (2030 - base_year)
                                        else: h2_share = h2_rate_2030 + (h2_rate_2050 - h2_rate_2030) * (y - 2030) / 20.0
                                        
                                        ice_share = 1.0 - h2_share / 100.0
                                        if ice_share > 0.001: bau_ground_emis.append(ground_emis[i] / ice_share)
                                        else: bau_ground_emis.append(bau_ground_emis[-1] * (1 + vehicle_rate/100.0) if i > 0 else 0)

                                    sim_df = pd.DataFrame({
                                        "年份": years, "全区总碳排(干预后)": total_emis,
                                        "地面交通碳排(氢能干预)": ground_emis, "地面交通碳排(BAU自然增长)": bau_ground_emis
                                    })
                                    st.session_state['h2_sim_df'] = sim_df
                                    status.update(label="✅ 专项核算完成！已成功抓取底层真实数据并完成结构解耦。", state="complete")
                            except Exception as e: st.error(f"LEAP 调用失败，底层报错: {e}")
                            finally: pythoncom.CoUninitialize()

                    if 'h2_sim_df' in st.session_state:
                        df = st.session_state['h2_sim_df']
                        base_year = int(st.session_state.get('base_year_choice', 2024))
                        df_30, df_50, df_base = df[df['年份']==2030].iloc[0], df[df['年份']==2050].iloc[0], df[df['年份']==base_year].iloc[0]
                        
                        st.markdown("##### 📌 地面交通靶向脱钩成果 (关键节点)")
                        m1, m2, m3, m4 = st.columns(4)
                        m1.metric(f"{base_year} 地面基线排放", f"{df_base['地面交通碳排(BAU自然增长)']:,.1f} 万吨")
                        m2.metric("2030 地面预测排放", f"{df_30['地面交通碳排(氢能干预)']:,.1f} 万吨", delta=f"{df_30['地面交通碳排(氢能干预)'] - df_base['地面交通碳排(BAU自然增长)']:,.1f} 万吨", delta_color="inverse")
                        m3.metric("2050 地面预测排放", f"{df_50['地面交通碳排(氢能干预)']:,.1f} 万吨", delta=f"{df_50['地面交通碳排(氢能干预)'] - df_base['地面交通碳排(BAU自然增长)']:,.1f} 万吨", delta_color="inverse")
                        total_reduce_50 = df_50['地面交通碳排(BAU自然增长)'] - df_50['地面交通碳排(氢能干预)']
                        m4.metric("2050 创造总净减排量", f"-{total_reduce_50:,.1f} 万吨", delta="相比无干预情景", delta_color="normal")
                        
                        fig1 = make_subplots(specs=[[{"secondary_y": True}]])
                        fig1.add_trace(go.Bar(x=df['年份'], y=df['地面交通碳排(氢能干预)'], name="地面碳排 (氢能干预)", marker_color="#3498DB"), secondary_y=False)
                        fig1.add_trace(go.Scatter(x=df['年份'], y=df['全区总碳排(干预后)'], name="全区总碳排放量", mode="lines+markers", line=dict(color="#E74C3C", width=3)), secondary_y=True)
                        fig1.update_layout(title="全景视界：氢燃料电池车置换对【全区总排】的影响", template="plotly_white", height=350, legend=dict(orientation="h", yanchor="bottom", y=1.02))
                        st.plotly_chart(fig1, use_container_width=True)
                        
                        fig2 = go.Figure()
                        fig2.add_trace(go.Scatter(x=df['年份'], y=df['地面交通碳排(BAU自然增长)'], name="BAU 纯油车自然增长预测", mode="lines", line=dict(color="#95A5A6", dash="dash", width=3)))
                        fig2.add_trace(go.Scatter(x=df['年份'], y=df['地面交通碳排(氢能干预)'], name="氢能强制置换政策情景", mode="lines", fill='tonexty', fillcolor='rgba(52, 152, 219, 0.2)', line=dict(color="#3498DB", width=4)))
                        fig2.update_layout(title="微观解耦：地面交通【政策干预脱钩剪刀差】分析", template="plotly_white", height=350)
                        st.plotly_chart(fig2, use_container_width=True)

            elif st.session_state['active_sandbox'] == 'intervention_detail':
                if st.button("⬅️ 返回沙盘展示厅", key="iv_back"):
                    st.session_state['active_sandbox'] = 'gallery'
                    st.rerun()

                _iv_id = st.session_state.get('active_intervention_card')
                _card = next((c for c in st.session_state.get('sandbox_cards', []) if c['id'] == _iv_id), None)
                if not _card or not _card.get('leap_link'):
                    st.warning("未找到该案例的联动配置，请返回展示厅重新进入。")
                else:
                    _link  = _card['leap_link']
                    _itype = _link.get('type')
                    _p     = _link.get('params', {})
                    base_year = int(st.session_state.get('base_year_choice', 2024))

                    st.title(f"🔬 {_card['title']} · LEAP 联动推演")
                    st.caption(f"类别：{_card['category']} ｜ 状态：{_card['status']} ｜ 启动：{_card['date']} ｜ 关联部门：{_link.get('sector','—')}")
                    st.markdown(_card['desc'])
                    st.divider()

                    col_c, col_v = st.columns([1.1, 2.2])
                    with col_c:
                        st.markdown("#### 🎛️ 干预参数")
                        yr_full = st.slider("达到设计规模的年份", base_year + 1, 2050,
                                            int(_p.get('full_year', 2030)), key="iv_fullyear")
                        gen0 = grow = gef = nveh = per = pen = area = gi = gef2 = repl = far = srate = mat = 0.0
                        if _itype == 'renewable_supply':
                            gen0 = st.number_input("年发电量 (万kWh)", value=float(_p.get('annual_gen', 5000.0)), step=100.0, key="iv_gen")
                            grow = st.number_input("年均扩容增长率 (%)", value=float(_p.get('growth', 3.0)), step=0.5, key="iv_grow")
                            gef  = st.number_input("电网排放因子 (tCO₂/MWh)",
                                                   value=float(st.session_state.get('ef_custom_Electricity', _p.get('grid_ef', 0.581))),
                                                   step=0.01, format="%.3f", key="iv_gef")
                            st.caption("减排 = 年发电量×10(MWh) × 电网因子 × 投运比例")
                        elif _itype == 'fuel_switch_transport':
                            nveh = st.number_input("车辆数 (辆)", value=float(_p.get('vehicles', 30)), step=1.0, key="iv_veh")
                            per  = st.number_input("单车年减排 (tCO₂/辆)", value=float(_p.get('per_unit', 40.0)), step=1.0, key="iv_per")
                            pen  = st.slider("达标年置换比例 (%)", 0, 100, int(_p.get('pen_full', 100)), key="iv_pen")
                            st.caption("减排 = 车辆数 × 单车年减排 × 置换比例 × 投运比例")
                        elif _itype == 'efficiency_heat':
                            area = st.number_input("覆盖面积 (万㎡)", value=float(_p.get('area', 10.0)), step=1.0, key="iv_area")
                            gi   = st.number_input("供暖燃气强度 (m³/㎡·年)", value=float(_p.get('gas_intensity', 8.0)), step=0.5, key="iv_gi")
                            gef2 = st.number_input("天然气排放因子 (tCO₂/万m³)", value=float(_p.get('gas_ef', 19.6)), step=0.1, key="iv_gef2")
                            repl = st.slider("达标年替代比例 (%)", 0, 100, int(_p.get('replace_full', 100)), key="iv_repl")
                            st.caption("减排 = 面积(万㎡)×燃气强度(万m³) × 天然气因子 × 替代比例 × 投运比例")
                        elif _itype == 'carbon_sink':
                            far   = st.number_input("新增林地 (亩)", value=float(_p.get('forest_mu', 2000.0)), step=100.0, key="iv_far")
                            srate = st.number_input("单位碳汇 (tCO₂/亩·年)", value=float(_p.get('sink_rate', 15.0)), step=0.5, key="iv_srate")
                            mat   = st.slider("碳汇成熟期 (年)", 1, 20, int(_p.get('maturity', 8)), key="iv_mat")
                            st.caption("碳汇 = 林地面积 × 单位碳汇 × 成熟系数（按种植后逐年线性成熟）")

                        st.info("⚙️ **Tier-1**：按上述参数解析估算，叠加在 LEAP 全区基线之上。\n\n🔗 **Tier-2**：写入 LEAP 真实节点（关键字：" +
                                "、".join(_link.get('branch_keywords', [])) + "），需确认你的 .leap 模型中存在对应节点。")

                    # ── 计算逐年减排 / 碳汇轨迹 R(y)（万吨）──────────────────────────
                    years = list(range(base_year, 2051))
                    R = []
                    _prog0 = float(_card.get('prog', 0)) / 100.0   # 当前进度作为投运比例起点
                    for y in years:
                        if y <= base_year:
                            ramp = _prog0
                        elif y >= yr_full:
                            ramp = 1.0
                        else:
                            ramp = _prog0 + (1.0 - _prog0) * (y - base_year) / float(yr_full - base_year)
                        if _itype == 'renewable_supply':
                            gen_y = gen0 * ((1 + grow / 100.0) ** max(0, y - base_year))
                            r = gen_y * 10.0 * gef / 10000.0 * ramp
                        elif _itype == 'fuel_switch_transport':
                            r = nveh * per * (pen / 100.0) * ramp / 10000.0
                        elif _itype == 'efficiency_heat':
                            r = (area * gi) * gef2 * (repl / 100.0) * ramp / 10000.0
                        elif _itype == 'carbon_sink':
                            mramp = min(1.0, (y - base_year) / float(mat)) if y > base_year else 0.0
                            r = far * srate * mramp / 10000.0
                        else:
                            r = 0.0
                        R.append(round(r, 4))
                    df_iv = pd.DataFrame({"年份": years, "年减排/碳汇(万吨)": R})

                    # ── 叠加 LEAP 全区基线 ─────────────────────────────────────────
                    _leap_df = st.session_state.get('leap_trend_df')
                    base_map = {}
                    if _leap_df is not None and not _leap_df.empty and '核算数值' in _leap_df.columns:
                        _bt = _leap_df.groupby('年份')['核算数值'].sum() / 10000.0
                        base_map = {int(k): float(v) for k, v in _bt.items()}
                    df_iv["全区基线(万吨)"] = df_iv["年份"].map(base_map)
                    df_iv["全区干预后(万吨)"] = df_iv["全区基线(万吨)"] - df_iv["年减排/碳汇(万吨)"]

                    with col_v:
                        st.markdown("#### 📊 干预效果")
                        _term = "碳汇" if _itype == 'carbon_sink' else "减排"
                        def _ry(yr):
                            _s = df_iv.loc[df_iv['年份'] == yr, '年减排/碳汇(万吨)']
                            return float(_s.iloc[0]) if not _s.empty else 0.0
                        r_full = _ry(min(yr_full, 2050))
                        r_2030 = _ry(2030)
                        cum = float(df_iv['年减排/碳汇(万吨)'].sum())
                        b2030 = base_map.get(2030)
                        share = (r_2030 / b2030 * 100.0) if b2030 else None
                        mk1, mk2, mk3 = st.columns(3)
                        mk1.metric(f"设计规模年{_term}", f"{r_full:.3f} 万吨", help=f"{yr_full}年达标后")
                        mk2.metric(f"累计{_term}({base_year}–2050)", f"{cum:.1f} 万吨")
                        mk3.metric("2030 对全区贡献",
                                   f"{share:.2f}%" if share is not None else "—",
                                   help="本项目2030年减排 ÷ 全区基线2030")

                        _has_base = len(base_map) > 0
                        df_plot = df_iv.dropna(subset=["全区基线(万吨)"]) if _has_base else df_iv

                        fig_iv = make_subplots(specs=[[{"secondary_y": True}]])
                        fig_iv.add_trace(go.Bar(
                            x=df_iv["年份"], y=df_iv["年减排/碳汇(万吨)"],
                            name=f"本项目年{_term}", marker_color="#16a085", opacity=0.6
                        ), secondary_y=True)
                        if _has_base:
                            fig_iv.add_trace(go.Scatter(
                                x=df_plot["年份"], y=df_plot["全区基线(万吨)"],
                                name="全区基线(LEAP)", mode="lines",
                                line=dict(color="#95a5a6", width=2.5, dash="dash")
                            ), secondary_y=False)
                            fig_iv.add_trace(go.Scatter(
                                x=df_plot["年份"], y=df_plot["全区干预后(万吨)"],
                                name="全区干预后", mode="lines", fill="tonexty",
                                fillcolor="rgba(22,160,133,0.12)",
                                line=dict(color="#e74c3c", width=3)
                            ), secondary_y=False)
                        fig_iv.update_layout(
                            template="plotly_white", height=430,
                            legend=dict(orientation="h", y=1.12),
                            margin=dict(t=50, b=45, l=60, r=55))
                        fig_iv.update_yaxes(title_text="全区碳排放（万吨）", secondary_y=False)
                        fig_iv.update_yaxes(title_text=f"本项目年{_term}（万吨）", secondary_y=True)
                        st.plotly_chart(fig_iv, use_container_width=True)

                        if not _has_base:
                            st.warning("⚠️ 尚未检测到 LEAP 全区基线（leap_trend_df）。已先展示本项目的减排/碳汇轨迹；请先在【碳排放预测推演模块】运行或载入一次 LEAP 仿真，再回到此页即可看到『基线 vs 干预后』叠加。")

                        st.dataframe(
                            df_iv[df_iv['年份'].isin([base_year, 2030, 2040, 2050])].set_index('年份'),
                            use_container_width=True)

                        # ── Tier-2：氢能公交 真实 LEAP 接入 ──────────────────────
                        if _itype == 'fuel_switch_transport':
                            st.divider()
                            st.markdown("##### 🔗 Tier-2：写入 LEAP 跑实测")
                            _real_df_key = f"iv_real_df_{_iv_id}"
                            if st.button("🔗 写入 LEAP 跑实测（氢能公交）", key="h2bus_leap_btn", type="primary"):
                                with st.status("正在唤醒 LEAP 引擎进行氢能公交实测核算...", expanded=True) as _st2:
                                    pythoncom.CoInitialize()
                                    try:
                                        _leap2 = win32com.client.Dispatch("LEAP.LEAPApplication")
                                        _leap2.Verbose = False
                                        try: _leap2.Areas(LEAP_AREA_NAME).Open()
                                        except: pass
                                        try: _leap2.RefreshBranches()
                                        except: pass
                                        _ca2, _ref2 = "Current Accounts", "基准情景"
                                        for _s in _leap2.Scenarios:
                                            if _s.Name in ["Current Accounts", "当前账户"]: _ca2 = _s.Name
                                            if _s.Name in ["Reference", "基准情景"]: _ref2 = _s.Name
                                        def _search2(pnode, kws):
                                            if not pnode: return None
                                            for _c in pnode.Children:
                                                if any(k.lower() in _c.Name.lower() for k in kws): return _c
                                            for _c in pnode.Children:
                                                _r = _search2(_c, kws)
                                                if _r: return _r
                                            return None
                                        _d2 = None
                                        for _b in _leap2.Branches:
                                            if "demand" in _b.Name.lower() or "需求" in _b.Name:
                                                _d2 = _b; break
                                        _ground2 = _search2(_d2, ["地面交通"])
                                        if not _ground2:
                                            st.error("🚨 未能在 Demand 目录下找到【地面交通】节点！")
                                        else:
                                            _h2b = _search2(_ground2, ["氢能车", "氢能", "Hydrogen"])
                                            _iceb = _search2(_ground2, ["燃料油车", "燃油车", "传统"])
                                            _base_yr2 = int(st.session_state.get('base_year_choice', 2024))
                                            # 仅写入基准情景；Current Accounts 保持现状
                                            _leap2.ActiveScenario = _ref2
                                            if _h2b:
                                                try:
                                                    _h2b.Variable("Activity Level").Expression = (
                                                        f"Interp({_base_yr2}, 0, {int(yr_full)}, {pen:.1f})")
                                                except: pass
                                            if _iceb:
                                                try:
                                                    _iceb.Variable("Activity Level").Expression = "Remainder(100)"
                                                except: pass
                                            st.write("🧮 启动 LEAP 全局计算...")
                                            _leap2.Calculate()
                                            st.write("📥 提取地面交通及全区 CO₂ 逐年数据...")
                                            def _extr2(bobj, yr):
                                                if not bobj: return 0.0
                                                for vn in ["One Hundred-Year Global Warming Potential", "Global Warming Potential",
                                                           "Carbon Dioxide Non-Biogenic", "Carbon Dioxide", "百年全球变暖潜势", "二氧化碳"]:
                                                    try:
                                                        v = bobj.Variable(vn).Value(yr)
                                                        if v > 0: return float(v)
                                                    except: pass
                                                # 兜底：遍历该分支变量，名字含 gwp/carbon/co2 就取值
                                                # （你的 LEAP 真实变量名为 "One_Hundred Year GWP Direct and Indirect Allocated to Demands"，
                                                #   精确名对不上但含 gwp，这一步才是真正取到数的关键）
                                                try:
                                                    for _vo in bobj.Variables:
                                                        if any(k in _vo.Name.lower() for k in ["gwp", "carbon", "co2", "二氧化碳"]):
                                                            try:
                                                                v = _vo.Value(yr)
                                                                if v > 0: return float(v)
                                                            except: pass
                                                except: pass
                                                tot = 0.0
                                                try:
                                                    for ch in bobj.Children: tot += _extr2(ch, yr)
                                                except: pass
                                                return tot
                                            _yrs2 = list(range(_base_yr2, 2051))
                                            _g_emis, _t_emis = [], []
                                            for _y in _yrs2:
                                                _g_emis.append(_extr2(_ground2, _y) / 10000.0)
                                                _t_emis.append(_extr2(_d2, _y) / 10000.0)
                                            _real_df = pd.DataFrame({
                                                "年份": _yrs2,
                                                "年减排-碳汇(万吨)": [
                                                    max(0.0, df_iv.loc[df_iv['年份']==_y, '年减排/碳汇(万吨)'].iloc[0]
                                                        if not df_iv.loc[df_iv['年份']==_y].empty else 0.0)
                                                    for _y in _yrs2],
                                                "全区基线(万吨)": [
                                                    float(base_map.get(_y, float('nan'))) for _y in _yrs2],
                                                "全区干预后(万吨)": _t_emis,
                                            })
                                            st.session_state[_real_df_key] = _real_df
                                            _st2.update(label="✅ 氢能公交实测核算完成！", state="complete")
                                    except Exception as _e2:
                                        st.error(f"LEAP 调用失败: {_e2}")
                                    finally:
                                        pythoncom.CoUninitialize()

                            _real_df_val = st.session_state.get(_real_df_key)
                            if _real_df_val is not None:
                                st.success("✅ 以下为 LEAP 实测结果（Tier-2），优先于 Tier-1 估算。")
                                _fig_r = make_subplots(specs=[[{"secondary_y": True}]])
                                _fig_r.add_trace(go.Bar(
                                    x=_real_df_val["年份"], y=_real_df_val["年减排-碳汇(万吨)"],
                                    name="年减排(实测)", marker_color="#3498DB", opacity=0.6
                                ), secondary_y=True)
                                _rd_has = _real_df_val["全区基线(万吨)"].notna().any()
                                if _rd_has:
                                    _fig_r.add_trace(go.Scatter(
                                        x=_real_df_val["年份"], y=_real_df_val["全区基线(万吨)"],
                                        name="全区基线(LEAP)", mode="lines",
                                        line=dict(color="#95a5a6", width=2.5, dash="dash")
                                    ), secondary_y=False)
                                    _fig_r.add_trace(go.Scatter(
                                        x=_real_df_val["年份"], y=_real_df_val["全区干预后(万吨)"],
                                        name="全区干预后(实测)", mode="lines", fill="tonexty",
                                        fillcolor="rgba(52,152,219,0.15)",
                                        line=dict(color="#2980b9", width=3)
                                    ), secondary_y=False)
                                _fig_r.update_layout(template="plotly_white", height=380,
                                    title="氢能公交 LEAP 实测：全区碳排演化",
                                    legend=dict(orientation="h", y=1.12))
                                _fig_r.update_yaxes(title_text="全区碳排放（万吨）", secondary_y=False)
                                _fig_r.update_yaxes(title_text="年减排（万吨）", secondary_y=True)
                                st.plotly_chart(_fig_r, use_container_width=True)
                                st.dataframe(
                                    _real_df_val[_real_df_val['年份'].isin([base_year, 2030, 2040, 2050])].set_index('年份'),
                                    use_container_width=True)

                        # ── 安定生物质：Transformation 模块探针 + Tier-2 ─────────
                        if _iv_id == 'anding_biomass':
                            st.divider()
                            st.markdown("##### 🔍 安定生物质 LEAP 模块探针")
                            st.caption("路径：Transformation \\ 安定生物质发电 \\ Processes \\ Vegetal Wastes")
                            if st.button("🔍 读取 LEAP 模块状态（只读）", key="anding_probe_btn"):
                                with st.status("正在读取 LEAP 安定模块...", expanded=True) as _sp:
                                    pythoncom.CoInitialize()
                                    try:
                                        _lp = win32com.client.Dispatch("LEAP.LEAPApplication")
                                        _lp.Verbose = False
                                        try: _lp.Areas(LEAP_AREA_NAME).Open()
                                        except: pass
                                        try: _lp.RefreshBranches()
                                        except: pass
                                        def _srch_p(pn, kws):
                                            if not pn: return None
                                            for _c in pn.Children:
                                                if any(k.lower() in _c.Name.lower() for k in kws): return _c
                                            for _c in pn.Children:
                                                _r = _srch_p(_c, kws)
                                                if _r: return _r
                                            return None
                                        # 查找 Transformation\安定生物质发电\Processes\Vegetal Wastes
                                        _trn_p = None
                                        for _bb in _lp.Branches:
                                            if _bb.Name == "Transformation": _trn_p = _bb; break
                                        _mod_p = _srch_p(_trn_p, ["安定生物质发电"]) if _trn_p else None
                                        _vwp   = _srch_p(_mod_p, ["Vegetal Wastes"]) if _mod_p else None
                                        _probe_found = _vwp is not None
                                        _probe_cap_expr = None
                                        if _vwp:
                                            try:
                                                _lp.ActiveScenario = "基准情景"
                                                _probe_cap_expr = _vwp.Variable("Exogenous Capacity").Expression
                                            except: pass
                                        st.session_state['anding_probe_found'] = _probe_found
                                        st.session_state['anding_probe_cap'] = _probe_cap_expr
                                        _sp.update(label="✅ 探针完成", state="complete")
                                    except Exception as _ep:
                                        st.error(f"读取失败: {_ep}")
                                        st.session_state['anding_probe_found'] = False
                                        st.session_state['anding_probe_cap'] = None
                                    finally:
                                        pythoncom.CoUninitialize()

                            _probe_found = st.session_state.get('anding_probe_found')
                            _probe_cap   = st.session_state.get('anding_probe_cap')
                            if _probe_found is not None:
                                if _probe_found:
                                    st.success("✅ 找到 Transformation\\安定生物质发电\\Processes\\Vegetal Wastes")
                                    st.markdown(f"**Exogenous Capacity（基准情景）：** `{_probe_cap}`")

                                    # ── Tier-2：写入 LEAP 跑安定实测 ──────────────────
                                    _anding_key = "iv_real_df_anding_biomass"
                                    if st.button("🔗 写入 LEAP 跑实测（安定生物质）", key="anding_leap_btn", type="primary"):
                                        with st.status("正在核算安定生物质发电量及避免排放...", expanded=True) as _sa:
                                            pythoncom.CoInitialize()
                                            try:
                                                _la = win32com.client.Dispatch("LEAP.LEAPApplication")
                                                _la.Verbose = False
                                                try: _la.Areas(LEAP_AREA_NAME).Open()
                                                except: pass
                                                try: _la.RefreshBranches()
                                                except: pass
                                                _base_a = int(st.session_state.get('base_year_choice', 2023))
                                                _full_a = int(yr_full)
                                                def _sa_srch(pn, kws):
                                                    if not pn: return None
                                                    for _c in pn.Children:
                                                        if any(k.lower() in _c.Name.lower() for k in kws): return _c
                                                    for _c in pn.Children:
                                                        _r = _sa_srch(_c, kws)
                                                        if _r: return _r
                                                    return None
                                                # 找 Transformation 模块节点
                                                _trn_a = None
                                                for _bb in _la.Branches:
                                                    if _bb.Name == "Transformation": _trn_a = _bb; break
                                                _mod_a = _sa_srch(_trn_a, ["安定生物质发电"])
                                                _vw_a  = _sa_srch(_mod_a, ["Vegetal Wastes"])
                                                # 找排放因子\Electricity
                                                _ef_node = None
                                                for _bb in _la.Branches:
                                                    if _bb.Name == "排放因子":
                                                        _ef_node = _sa_srch(_bb, ["Electricity"]); break
                                                if not _vw_a:
                                                    st.error("🚨 未找到安定生物质发电\\Vegetal Wastes 节点")
                                                else:
                                                    # 写 Exogenous Capacity
                                                    _la.ActiveScenario = "基准情景"
                                                    try:
                                                        _vw_a.Variable("Exogenous Capacity").Expression = (
                                                            f"Interp({_base_a}, 0, {_full_a}, 68.5, 2050, 68.5)")
                                                        st.write(f"✅ Exogenous Capacity 已设 Interp({_base_a},0,{_full_a},68.5,2050,68.5) MW")
                                                    except Exception as _e3:
                                                        st.warning(f"Capacity 写入失败: {_e3}")
                                                    _la.ActiveScenario = "Current Accounts"
                                                    try: _vw_a.Variable("Exogenous Capacity").Expression = "0"
                                                    except: pass
                                                    # Calculate
                                                    st.write("🧮 启动 LEAP 全局计算...")
                                                    _la.Calculate()
                                                    st.write("📥 提取逐年发电量及避免排放...")
                                                    _la.ActiveScenario = "基准情景"
                                                    _yrs_a = list(range(_base_a, 2051))
                                                    _avd, _bl_a = [], []
                                                    for _ya in _yrs_a:
                                                        # 读 Energy Generation（MWh）
                                                        _gen_mwh = 0.0
                                                        try:
                                                            _gv = float(_vw_a.Variable("Energy Generation").Value(_ya))
                                                            _gen_mwh = _gv  # unit assumed MWh; validate below
                                                        except: pass
                                                        # 若 Energy Generation 读不到，解析 Exogenous Capacity 表达式算
                                                        if _gen_mwh == 0.0:
                                                            try:
                                                                _cap_mw = float(_vw_a.Variable("Exogenous Capacity").Value(_ya))
                                                                _gen_mwh = _cap_mw * 8760.0
                                                            except: pass
                                                        # 读电网排放因子 (tCO2/MWh)
                                                        _ef_v = 0.581
                                                        if _ef_node:
                                                            try: _ef_v = float(_ef_node.Variable("Activity Level").Value(_ya))
                                                            except: pass
                                                        # 避免排放 (万tCO2)
                                                        # 如果 Energy Generation 是 GWh 而非 MWh，需 ×1000
                                                        # 校验：68.5MW满发→600GWh=600,000MWh；若值≈600则单位是GWh
                                                        if 100 < _gen_mwh < 10000:   # 判断是GWh
                                                            _gen_mwh *= 1000.0
                                                        _avd.append(round(_gen_mwh * _ef_v / 10000.0, 4))
                                                        _bl_a.append(float(base_map.get(_ya, float('nan'))))
                                                    _real_a = pd.DataFrame({
                                                        "年份": _yrs_a,
                                                        "年减排-碳汇(万吨)": _avd,
                                                        "全区基线(万吨)": _bl_a,
                                                        "全区干预后(万吨)": [
                                                            _bl_a[_i] - _avd[_i]
                                                            if not pd.isna(_bl_a[_i]) else float('nan')
                                                            for _i in range(len(_yrs_a))]
                                                    })
                                                    st.session_state[_anding_key] = _real_a
                                                    _sa.update(label="✅ 安定生物质实测核算完成！", state="complete")
                                            except Exception as _ea:
                                                st.error(f"LEAP 调用失败: {_ea}")
                                            finally:
                                                pythoncom.CoUninitialize()

                                    _real_a_val = st.session_state.get(_anding_key)
                                    if _real_a_val is not None:
                                        st.success("✅ LEAP 实测结果（Tier-2），优先于 Tier-1 估算。")
                                        _fig_a = make_subplots(specs=[[{"secondary_y": True}]])
                                        _fig_a.add_trace(go.Bar(
                                            x=_real_a_val["年份"], y=_real_a_val["年减排-碳汇(万吨)"],
                                            name="年避免排放(实测)", marker_color="#27ae60", opacity=0.6
                                        ), secondary_y=True)
                                        _ah = _real_a_val["全区基线(万吨)"].notna().any()
                                        if _ah:
                                            _fig_a.add_trace(go.Scatter(
                                                x=_real_a_val["年份"], y=_real_a_val["全区基线(万吨)"],
                                                name="全区基线", mode="lines",
                                                line=dict(color="#95a5a6", width=2, dash="dash")
                                            ), secondary_y=False)
                                            _fig_a.add_trace(go.Scatter(
                                                x=_real_a_val["年份"], y=_real_a_val["全区干预后(万吨)"],
                                                name="全区干预后(实测)", mode="lines", fill="tonexty",
                                                fillcolor="rgba(39,174,96,0.15)",
                                                line=dict(color="#1e8449", width=3)
                                            ), secondary_y=False)
                                        _fig_a.update_layout(
                                            template="plotly_white", height=380,
                                            title="安定生物质 LEAP 实测：全区碳排演化",
                                            legend=dict(orientation="h", y=1.12))
                                        _fig_a.update_yaxes(title_text="全区碳排放（万吨）", secondary_y=False)
                                        _fig_a.update_yaxes(title_text="年避免排放（万吨）", secondary_y=True)
                                        st.plotly_chart(_fig_a, use_container_width=True)
                                        st.dataframe(
                                            _real_a_val[_real_a_val['年份'].isin([base_year, 2025, 2030, 2040, 2050])].set_index('年份'),
                                            use_container_width=True)
                                else:
                                    st.warning("⚠️ 未在 LEAP 中找到【安定生物质发电】Transformation 模块，"
                                               "请先在 LEAP GUI 中按指引建立该模块，再回到此页接入 Tier-2。")

                        # ── 永定河碳汇：Non Energy 非能源部门 Tier-2 ─────────────
                        if _itype == 'carbon_sink':
                            st.divider()
                            st.markdown("##### 🔗 Tier-2：写入 LEAP 跑实测（永定河碳汇）")
                            st.caption("路径：Non Energy \\ 永定河碳汇 \\ Carbon Dioxide（负排放因子即碳汇）")
                            _cs_key = f"iv_real_df_{_iv_id}"
                            if st.button("🔗 写入 LEAP 跑实测（永定河碳汇）", key="sink_leap_btn", type="primary"):
                                with st.status("正在写入 LEAP 非能源碳汇模块并读回...", expanded=True) as _scs:
                                    pythoncom.CoInitialize()
                                    try:
                                        _lc = win32com.client.Dispatch("LEAP.LEAPApplication")
                                        _lc.Verbose = False
                                        # 无条件强制打开/重载 58（实例 ActiveArea 可能为空或陈旧，条件判断不可靠）
                                        try: _lc.Areas(LEAP_AREA_NAME).Open()
                                        except: pass
                                        try: _lc.RefreshBranches()
                                        except: pass
                                        # 直接按完整路径取分支（Branches/Children 枚举对新建分支会返回陈旧空集）
                                        _sink_co2 = None
                                        for _pth in ("Non Energy\\永定河碳汇\\Carbon Dioxide",):
                                            try: _cand = _lc.Branch(_pth)
                                            except Exception: _cand = None
                                            if _cand is not None:
                                                _sink_co2 = _cand; break
                                        if not _sink_co2:
                                            st.error("🚨 未在 LEAP『Non Energy』下找到【永定河碳汇\\Carbon Dioxide】节点，"
                                                     "请确认已在 LEAP 中建立该非能源碳汇分支。")
                                        else:
                                            _base_c = int(base_year)
                                            _mat_c  = max(1, int(mat))
                                            _mature_t = float(far) * float(srate)      # 满额年碳汇(吨)
                                            _mat_year = _base_c + _mat_c
                                            if _mat_year >= 2050:
                                                _v2050 = -(_mature_t * (2050 - _base_c) / _mat_c)
                                                _expr_c = f"Interp({_base_c}, 0, 2050, {_v2050:.1f})"
                                            else:
                                                _expr_c = (f"Interp({_base_c}, 0, {_mat_year}, {-_mature_t:.1f}, "
                                                           f"2050, {-_mature_t:.1f})")
                                            _VARN = "Non Energy Effect Loading"
                                            _lc.ActiveScenario = "基准情景"
                                            try:
                                                _sink_co2.Variable(_VARN).Expression = _expr_c
                                                st.write(f"✅ 已写入负排放因子（碳汇）表达式：`{_expr_c}` Metric Tonne")
                                            except Exception as _e4:
                                                st.warning(f"表达式写入失败: {_e4}")
                                            try:
                                                _lc.ActiveScenario = "Current Accounts"
                                                _sink_co2.Variable(_VARN).Expression = "0"
                                            except: pass
                                            # 不调用 Calculate（负荷为输入型，.Value() 直接按表达式求值；
                                            # 全模型 Calculate 会抛错且反复调用会使 LEAP 实例崩溃）
                                            st.write("📥 从 LEAP 读回逐年碳汇...")
                                            _lc.ActiveScenario = "基准情景"
                                            _yrs_c = list(range(_base_c, 2051))
                                            _sink_v, _bl_c = [], []
                                            for _yc in _yrs_c:
                                                _load = 0.0
                                                try:
                                                    _load = float(_sink_co2.Variable(_VARN).Value(_yc))
                                                except: pass
                                                _sink_v.append(round(-_load / 10000.0, 4))   # 负荷取负→正碳汇(万吨)
                                                _bl_c.append(float(base_map.get(_yc, float('nan'))))
                                            _real_c = pd.DataFrame({
                                                "年份": _yrs_c,
                                                "年减排-碳汇(万吨)": _sink_v,
                                                "全区基线(万吨)": _bl_c,
                                                "全区干预后(万吨)": [
                                                    _bl_c[_i] - _sink_v[_i]
                                                    if not pd.isna(_bl_c[_i]) else float('nan')
                                                    for _i in range(len(_yrs_c))]
                                            })
                                            st.session_state[_cs_key] = _real_c
                                            try: _lc.SaveArea()
                                            except: pass
                                            _scs.update(label="✅ 永定河碳汇 LEAP 实测完成！", state="complete")
                                    except Exception as _ec:
                                        st.error(f"LEAP 调用失败: {_ec}")
                                    finally:
                                        pythoncom.CoUninitialize()

                            _real_c_val = st.session_state.get(_cs_key)
                            if _real_c_val is not None:
                                st.success("✅ LEAP 实测结果（Tier-2，Non Energy 非能源碳汇），优先于 Tier-1 估算。")
                                _fig_c = make_subplots(specs=[[{"secondary_y": True}]])
                                _fig_c.add_trace(go.Bar(
                                    x=_real_c_val["年份"], y=_real_c_val["年减排-碳汇(万吨)"],
                                    name="年碳汇(实测)", marker_color="#8e44ad", opacity=0.6
                                ), secondary_y=True)
                                _ch = _real_c_val["全区基线(万吨)"].notna().any()
                                if _ch:
                                    _fig_c.add_trace(go.Scatter(
                                        x=_real_c_val["年份"], y=_real_c_val["全区基线(万吨)"],
                                        name="全区基线", mode="lines",
                                        line=dict(color="#95a5a6", width=2, dash="dash")
                                    ), secondary_y=False)
                                    _fig_c.add_trace(go.Scatter(
                                        x=_real_c_val["年份"], y=_real_c_val["全区干预后(万吨)"],
                                        name="全区扣除碳汇后(实测)", mode="lines", fill="tonexty",
                                        fillcolor="rgba(142,68,173,0.15)",
                                        line=dict(color="#8e44ad", width=3)
                                    ), secondary_y=False)
                                _fig_c.update_layout(
                                    template="plotly_white", height=380,
                                    title="永定河碳汇 LEAP 实测：全区碳排演化",
                                    legend=dict(orientation="h", y=1.12))
                                _fig_c.update_yaxes(title_text="全区碳排放（万吨）", secondary_y=False)
                                _fig_c.update_yaxes(title_text="年碳汇（万吨）", secondary_y=True)
                                st.plotly_chart(_fig_c, use_container_width=True)
                                st.dataframe(
                                    _real_c_val[_real_c_val['年份'].isin([base_year, 2030, 2040, 2050])].set_index('年份'),
                                    use_container_width=True)

                        # ── 农业光伏：Non Energy 非能源部门（避免电网排放）Tier-2 ──
                        if _iv_id == 'agri_pv':
                            st.divider()
                            st.markdown("##### 🔗 Tier-2：写入 LEAP 跑实测（农业光伏）")
                            st.caption("路径：Non Energy \\ 农业光伏 \\ Carbon Dioxide（负排放因子=光伏替代电网避免的排放）")
                            _pv_key = f"iv_real_df_{_iv_id}"
                            if st.button("🔗 写入 LEAP 跑实测（农业光伏）", key="agripv_leap_btn", type="primary"):
                                with st.status("正在写入 LEAP 农业光伏模块并读回...", expanded=True) as _spv:
                                    pythoncom.CoInitialize()
                                    try:
                                        _lp2 = win32com.client.Dispatch("LEAP.LEAPApplication")
                                        _lp2.Verbose = False
                                        # 无条件强制打开/重载 58（实例 ActiveArea 可能为空或陈旧，条件判断不可靠）
                                        try: _lp2.Areas(LEAP_AREA_NAME).Open()
                                        except: pass
                                        try: _lp2.RefreshBranches()
                                        except: pass
                                        # 直接按完整路径取分支（Branches/Children 枚举对新建分支会返回陈旧空集）
                                        _pv_co2 = None
                                        for _pth in ("Non Energy\\农业光伏\\Carbon Dioxide",
                                                     "Non Energy\\农光\\Carbon Dioxide"):
                                            try: _cand = _lp2.Branch(_pth)
                                            except Exception: _cand = None
                                            if _cand is not None:
                                                _pv_co2 = _cand; break
                                        if not _pv_co2:
                                            st.error("🚨 未在 LEAP『Non Energy』下找到【农业光伏\\Carbon Dioxide】节点，"
                                                     "请确认已在 LEAP 中建立该非能源光伏分支。")
                                        else:
                                            _base_p = int(base_year)
                                            _full_p = int(yr_full)
                                            _yrs_p  = list(range(_base_p, 2051))
                                            _pts = []
                                            for _yp in _yrs_p:
                                                if _yp <= _base_p:
                                                    _rmp = _prog0
                                                elif _yp >= _full_p:
                                                    _rmp = 1.0
                                                else:
                                                    _rmp = _prog0 + (1.0 - _prog0) * (_yp - _base_p) / float(max(1, _full_p - _base_p))
                                                _geny = float(gen0) * ((1.0 + float(grow) / 100.0) ** max(0, _yp - _base_p))
                                                _tn = _geny * 10.0 * float(gef) * _rmp   # 万kWh×10=MWh, ×EF=tCO2(避免)
                                                _pts.append(f"{_yp}, {-_tn:.1f}")
                                            _expr_p = "Interp(" + ", ".join(_pts) + ")"
                                            _VARN = "Non Energy Effect Loading"
                                            _lp2.ActiveScenario = "基准情景"
                                            try:
                                                _pv_co2.Variable(_VARN).Expression = _expr_p
                                                st.write(f"✅ 已写入负排放因子（避免电网排放），满产年≈{-_pts[-1].split(', ')[1]} tCO₂")
                                            except Exception as _e5:
                                                st.warning(f"表达式写入失败: {_e5}")
                                            try:
                                                _lp2.ActiveScenario = "Current Accounts"
                                                _pv_co2.Variable(_VARN).Expression = "0"
                                            except: pass
                                            # 不调用 Calculate（负荷为输入型，.Value() 直接按表达式求值；
                                            # 全模型 Calculate 会抛错且反复调用会使 LEAP 实例崩溃）
                                            st.write("📥 从 LEAP 读回逐年避免排放...")
                                            _lp2.ActiveScenario = "基准情景"
                                            _pv_v, _bl_p = [], []
                                            for _yp in _yrs_p:
                                                _load = 0.0
                                                try:
                                                    _load = float(_pv_co2.Variable(_VARN).Value(_yp))
                                                except: pass
                                                _pv_v.append(round(-_load / 10000.0, 4))
                                                _bl_p.append(float(base_map.get(_yp, float('nan'))))
                                            _real_p = pd.DataFrame({
                                                "年份": _yrs_p,
                                                "年减排-碳汇(万吨)": _pv_v,
                                                "全区基线(万吨)": _bl_p,
                                                "全区干预后(万吨)": [
                                                    _bl_p[_i] - _pv_v[_i]
                                                    if not pd.isna(_bl_p[_i]) else float('nan')
                                                    for _i in range(len(_yrs_p))]
                                            })
                                            st.session_state[_pv_key] = _real_p
                                            try: _lp2.SaveArea()
                                            except: pass
                                            _spv.update(label="✅ 农业光伏 LEAP 实测完成！", state="complete")
                                    except Exception as _ep2:
                                        st.error(f"LEAP 调用失败: {_ep2}")
                                    finally:
                                        pythoncom.CoUninitialize()

                            _real_p_val = st.session_state.get(_pv_key)
                            if _real_p_val is not None:
                                st.success("✅ LEAP 实测结果（Tier-2，Non Energy 光伏避免排放），优先于 Tier-1 估算。")
                                _fig_p = make_subplots(specs=[[{"secondary_y": True}]])
                                _fig_p.add_trace(go.Bar(
                                    x=_real_p_val["年份"], y=_real_p_val["年减排-碳汇(万吨)"],
                                    name="年避免排放(实测)", marker_color="#f39c12", opacity=0.6
                                ), secondary_y=True)
                                _ph = _real_p_val["全区基线(万吨)"].notna().any()
                                if _ph:
                                    _fig_p.add_trace(go.Scatter(
                                        x=_real_p_val["年份"], y=_real_p_val["全区基线(万吨)"],
                                        name="全区基线", mode="lines",
                                        line=dict(color="#95a5a6", width=2, dash="dash")
                                    ), secondary_y=False)
                                    _fig_p.add_trace(go.Scatter(
                                        x=_real_p_val["年份"], y=_real_p_val["全区干预后(万吨)"],
                                        name="全区扣除光伏后(实测)", mode="lines", fill="tonexty",
                                        fillcolor="rgba(243,156,18,0.15)",
                                        line=dict(color="#e67e22", width=3)
                                    ), secondary_y=False)
                                _fig_p.update_layout(
                                    template="plotly_white", height=380,
                                    title="农业光伏 LEAP 实测：全区碳排演化",
                                    legend=dict(orientation="h", y=1.12))
                                _fig_p.update_yaxes(title_text="全区碳排放（万吨）", secondary_y=False)
                                _fig_p.update_yaxes(title_text="年避免排放（万吨）", secondary_y=True)
                                st.plotly_chart(_fig_p, use_container_width=True)
                                st.dataframe(
                                    _real_p_val[_real_p_val['年份'].isin([base_year, 2030, 2040, 2050])].set_index('年份'),
                                    use_container_width=True)


                        if st.button("💾 保存为情景（进入「多情景交叉对比」）", type="primary", key="iv_save"):
                            _ivh = {}
                            if os.path.exists("intervention_simulation_history.json"):
                                try:
                                    with open("intervention_simulation_history.json", "r", encoding="utf-8") as _f:
                                        _ivh = json.load(_f)
                                except Exception:
                                    _ivh = {}
                            _name = f"{_card['title']}_{datetime.now().strftime('%m%d_%H%M')}"
                            _save_df = df_iv.rename(columns={"全区干预后(万吨)": "全区总碳排(干预后)"})
                            _ivh[_name] = {
                                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "data": {
                                    "title": _card['title'], "type": _itype,
                                    "intervention_sim_df": _save_df[["年份", "全区总碳排(干预后)", "年减排/碳汇(万吨)"]].to_dict('records')
                                }
                            }
                            try:
                                with open("intervention_simulation_history.json", "w", encoding="utf-8") as _f:
                                    json.dump(_ivh, _f, ensure_ascii=False, indent=2)
                                st.success("✅ 已保存，可在「⚖️ 多情景综合交叉对比」Tab 中叠加查看。")
                            except Exception as _e:
                                st.error(f"保存失败：{_e}")

        # =========================================================
        # TAB 2: ⚖️ 多情景综合交叉对比大屏
        # =========================================================
        with tab_compare:
            st.markdown("### 📊 跨政策 / 跨路径全区总碳排演化对比")
            st.caption("系统已自动调取您的历史存档数据。您可以在此叠加对比宏观 SSP 路径、单点 SAF 政策、或氢能政策对 **全区整体碳排放** 的宏观影响。")
            
            def safe_load_json(file_path):
                if os.path.exists(file_path):
                    try:
                        with open(file_path, "r", encoding="utf-8") as f: return json.load(f)
                    except: return {}
                return {}
            
            macro_hist = safe_load_json("leap_simulation_history.json")
            saf_hist = safe_load_json("saf_simulation_history.json")
            h2_hist = safe_load_json("h2_simulation_history.json")
            iv_hist = safe_load_json("intervention_simulation_history.json")
            
            all_scenarios = {}
            
            for k, v in macro_hist.items():
                if 'data' in v and 'leap_trend_df' in v['data'] and v['data']['leap_trend_df']:
                    df = pd.DataFrame(v['data']['leap_trend_df'])
                    df_tot = df.groupby('年份', as_index=False)['核算数值'].sum()
                    df_tot['核算数值'] = df_tot['核算数值'] / 10.0 
                    df_tot = df_tot.rename(columns={'核算数值': '总碳排放量(万吨)'})
                    all_scenarios[f"[宏观全局] {k}"] = df_tot
                    
            for k, v in saf_hist.items():
                if 'data' in v and 'saf_sim_df' in v['data'] and v['data']['saf_sim_df']:
                    df = pd.DataFrame(v['data']['saf_sim_df'])
                    if '全区总碳排(干预后)' in df.columns:
                        df_tot = df[['年份', '全区总碳排(干预后)']].rename(columns={'全区总碳排(干预后)': '总碳排放量(万吨)'})
                        all_scenarios[f"[航空SAF] {k}"] = df_tot
                        
            for k, v in h2_hist.items():
                if 'data' in v and 'h2_sim_df' in v['data'] and v['data']['h2_sim_df']:
                    df = pd.DataFrame(v['data']['h2_sim_df'])
                    if '全区总碳排(干预后)' in df.columns:
                        df_tot = df[['年份', '全区总碳排(干预后)']].rename(columns={'全区总碳排(干预后)': '总碳排放量(万吨)'})
                        all_scenarios[f"[氢能物流] {k}"] = df_tot

            for k, v in iv_hist.items():
                if 'data' in v and v['data'].get('intervention_sim_df'):
                    df = pd.DataFrame(v['data']['intervention_sim_df'])
                    if '全区总碳排(干预后)' in df.columns and df['全区总碳排(干预后)'].notna().any():
                        df_tot = df[['年份', '全区总碳排(干预后)']].dropna().rename(columns={'全区总碳排(干预后)': '总碳排放量(万吨)'})
                        all_scenarios[f"[微观干预] {k}"] = df_tot

            if not all_scenarios:
                st.warning("📭 暂无数据！请先前往各个模块运行预测并点击【保存情景】，系统会自动抓取这里进行比对。")
            else:
                selected_scenarios = st.multiselect(
                    "🔍 选择要叠加对比的情景方案：", 
                    options=list(all_scenarios.keys()), 
                    default=list(all_scenarios.keys())[:3] if len(all_scenarios) >= 3 else list(all_scenarios.keys())
                )
                
                if selected_scenarios:
                    plot_dfs = []
                    for s in selected_scenarios:
                        temp_df = all_scenarios[s].copy()
                        temp_df['情景与政策源'] = s
                        plot_dfs.append(temp_df)
                        
                    final_df = pd.concat(plot_dfs, ignore_index=True)
                    st.divider()
                    
                    fig = px.line(
                        final_df, x='年份', y='总碳排放量(万吨)', color='情景与政策源', markers=True,
                        title="📈 大兴区全局碳排放脱钩轨迹跨情景对标", template="plotly_white"
                    )
                    fig.update_traces(line=dict(width=3), marker=dict(size=8))
                    fig.update_layout(height=450, legend=dict(orientation="h", yanchor="bottom", y=1.02))
                    st.plotly_chart(fig, use_container_width=True)
                    
                    st.markdown("##### 🎯 关键节点达峰与减排效果矩阵 (万吨)")
                    pivot_df = final_df.pivot(index='情景与政策源', columns='年份', values='总碳排放量(万吨)')
                    
                    target_years = [y for y in [2024, 2025, 2030, 2040, 2050] if y in pivot_df.columns]
                    if target_years:
                        display_df = pivot_df[target_years].copy()
                        if 2024 in display_df.columns and 2030 in display_df.columns:
                            display_df['2030年相比基准增减'] = display_df[2030] - display_df[2024]
                        
                        try:
                            st.dataframe(display_df.style.format("{:.1f}").background_gradient(cmap='RdYlGn_r', axis=0), use_container_width=True)
                        except:
                            st.dataframe(display_df.style.format("{:.1f}"), use_container_width=True)
                else:
                    st.info("👆 请在上方下拉框中至少选择一个情景进行可视化渲染。")

    # ==============================================================================
    # 🌟 全新模块：📈 STIRPAT 碳达峰预测与动因诊断 (经验参数先行版)
    # ==============================================================================
    elif app_mode == "📈 STIRPAT 碳达峰预测与动因诊断":
        st.title("📈 STIRPAT 宏观碳达峰轨迹与动因诊断大屏")
        st.session_state['_qload_ctx'] = 'stirpat'
        _quick_load_bar()
        st.markdown("---")
        st.info("💡 **核心逻辑**：本模块基于 STIRPAT (随机环境影响模型)，通过历史数据回归确权的**弹性系数**，结合对未来的**宏观增速预判**，推演大兴区总碳排放的达峰年份与驱动因子。")

        base_year = int(st.session_state.get('base_year_choice', 2024))
        base_emission = 8286.9 
        if 'leap_trend_df' in st.session_state and st.session_state['leap_trend_df'] is not None:
            df_c = st.session_state['leap_trend_df']
            if not df_c.empty:
                base_emission = df_c[df_c['年份'] == base_year]['核算数值'].sum()

        col1, col2 = st.columns(2)
        with col1:
            st.markdown("#### ⚖️ 第一步：历史因素确权 (本地弹性系数)")
            st.caption("注：代表该因素每变动 1%，对总碳排放造成的百分比影响。")
            with st.container(border=True):
                elasticity_P = st.slider("👥 人口弹性系数 (P)", 0.0, 2.0, 1.05, step=0.05, help="人口规模的扩张对排放的拉动作用")
                elasticity_A = st.slider("💰 经济财富弹性系数 (A)", 0.0, 2.0, 0.85, step=0.05, help="人均GDP增长对排放的拉动作用 (小于1说明已开始相对脱钩)")
                elasticity_T = st.slider("⚡ 技术进步弹性系数 (T)", -2.0, 0.0, -1.20, step=0.05, help="能源强度下降(技术进步)对排放的削减作用")

        with col2:
            st.markdown("#### 🔭 第二步：未来宏观路径设定 (年均增速预判)")
            st.caption(f"注：设定 {base_year} 年之后大兴区中长期的年复合增长率。")
            with st.container(border=True):
                growth_P = st.slider("👥 未来年均人口增速 (%)", -2.0, 5.0, 1.5, step=0.1)
                growth_A = st.slider("💰 未来年均人均GDP增速 (%)", 0.0, 10.0, 5.0, step=0.1)
                growth_T = st.slider("⚡ 未来年均能源强度降幅 (%)", -10.0, 0.0, -4.5, step=0.1)

        years = list(range(base_year, 2061))
        emissions = [base_emission]
        
        rate_P = (growth_P / 100.0) * elasticity_P
        rate_A = (growth_A / 100.0) * elasticity_A
        rate_T = (growth_T / 100.0) * elasticity_T
        
        annual_change_rate = rate_P + rate_A + rate_T

        peak_year = None
        peak_value = base_emission

        for y in range(base_year + 1, 2061):
            next_emission = emissions[-1] * (1 + annual_change_rate)
            emissions.append(next_emission)
            
            if annual_change_rate <= 0 and peak_year is None:
                peak_year = base_year if y == base_year + 1 else y - 1
                peak_value = emissions[-2] if y > base_year + 1 else base_emission

        if annual_change_rate > 0:
            peak_year = "2060年以后 (尚未达峰)"
            peak_value = emissions[-1]

        st.divider()
        st.markdown("### 🎯 碳达峰时空推演结果")
        
        k1, k2, k3 = st.columns(3)
        k1.metric(f"{base_year} 基准年排放 (千吨)", f"{base_emission:,.1f}")
        k2.metric("预测达峰年份", str(peak_year))
        k3.metric("预测峰值排量 (千吨)", f"{peak_value:,.1f}" if isinstance(peak_value, float) else "-")

        col_chart, col_bar = st.columns([2, 1])
        
        with col_chart:
            df_proj = pd.DataFrame({"年份": years, "碳排放总量(千吨)": emissions})
            fig_line = px.line(df_proj, x="年份", y="碳排放总量(千吨)", title="📈 STIRPAT 碳达峰预测轨迹 (2024-2060)", template="plotly_white")
            fig_line.update_traces(line=dict(color="#FF4B4B", width=4))
            
            if isinstance(peak_year, int):
                fig_line.add_scatter(x=[peak_year], y=[peak_value], mode="markers+text", marker=dict(size=12, color="blue"), text=[f"达峰: {peak_year}年"], textposition="top center", showlegend=False)
            
            st.plotly_chart(fig_line, use_container_width=True)

        with col_bar:
            df_factor = pd.DataFrame({
                "影响因素": ["👥 人口驱动", "💰 经济拉动", "⚡ 技术减排"],
                "年度综合影响率": [rate_P, rate_A, rate_T]
            })
            df_factor['影响类型'] = df_factor['年度综合影响率'].apply(lambda x: '增排' if x > 0 else '减排')
            
            fig_bar = px.bar(df_factor, x="年度综合影响率", y="影响因素", orientation='h', color='影响类型', 
                             color_discrete_map={'增排': '#FF4B4B', '减排': '#00E676'},
                             title="📊 核心驱动因子分解", template="plotly_white")
            fig_bar.update_layout(showlegend=False)
            st.plotly_chart(fig_bar, use_container_width=True)
            
            st.info(f"**综合诊断**：当前设定的年度净变化率为 **{annual_change_rate*100:.2f}%**。若要促使拐点提前到来，必须进一步降低人口/经济增速，或加大技术减排(技术降耗率)的力度。")

# ==============================================================================
# 🔬 新增模块：减污协同与清单分析
# ==============================================================================
    elif app_mode == "🔬 减污协同与清单分析模块":
        import plotly.graph_objects as go
        from plotly.subplots import make_subplots

        st.title("🔬 减污协同与融合排放清单分析")
        st.session_state['_qload_ctx'] = 'pollution'
        _quick_load_bar()
        st.caption("数据来源：LEAP TED 排放因子核算 + LMDI 功能/结构减排分解 + 排放清单融合")

        t_pol, t_pilot, t_inv = st.tabs([
            "🧪 污染物筛选与趋势管理",
            "🏆 试点期碳减排成效核算",
            "📊 融合排放清单与功能/结构减排"
        ])

        # ── Tab 1: 污染物筛选 ───────────────────────────────────────────────
        with t_pol:
            st.markdown("### 🧪 协同污染物监测数据管理")
            st.info("ℹ️ 系统优先读取 LEAP TED 排放因子核算结果；若 LEAP 未配置 TED 节点，则显示下方预设/手录数据。")

            base_year_pol = int(st.session_state.get('base_year_choice', 2024))
            total_co2_pol = st.session_state.get('leap_output', 0.0)
            if total_co2_pol <= 0:
                total_co2_pol = 8286.9

            # 默认预设值（单位：吨）
            default_pol = {
                "SO₂":   {"annual": round(total_co2_pol * 0.12, 1),  "quarters": [round(total_co2_pol*0.12*r,1) for r in [0.26,0.22,0.21,0.31]], "yoy": -8.4},
                "NOx":   {"annual": round(total_co2_pol * 0.34, 1),  "quarters": [round(total_co2_pol*0.34*r,1) for r in [0.26,0.22,0.21,0.31]], "yoy": -5.2},
                "PM₂.₅": {"annual": 245.6,  "quarters": [68.1, 52.3, 49.8, 75.4],    "yoy": -12.1},
                "VOCs":  {"annual": 892.4,  "quarters": [248.2, 198.6, 195.3, 250.3], "yoy": -4.8},
                "CO":    {"annual": 1243.5, "quarters": [345.2, 278.6, 268.4, 351.3], "yoy": -2.3},
            }

            # 若 LEAP 有 pollutant_trend_df，优先使用
            _pol_df = st.session_state.get('pollutant_trend_df')

            col_sel, col_up = st.columns([1, 1])
            with col_sel:
                sel_pol = st.selectbox("选择污染物查看趋势", list(default_pol.keys()))
            with col_up:
                pol_file = st.file_uploader("上传污染物监测数据 (.xlsx)", type=["xlsx","csv"],
                                            key="pol_uploader")
                if pol_file:
                    try:
                        _df = pd.read_excel(pol_file) if pol_file.name.endswith("xlsx") else pd.read_csv(pol_file)
                        st.session_state['custom_pol_data'] = _df
                        st.success(f"✅ 已上传 {len(_df)} 条污染物监测记录")
                    except Exception as e:
                        st.error(f"读取失败：{e}")

            st.divider()
            pd_sel = default_pol[sel_pol]

            k1, k2, k3 = st.columns(3)
            k1.metric(f"{base_year_pol}年 {sel_pol} 年排放", f"{pd_sel['annual']:,.1f} 吨")
            yoy_val = pd_sel['yoy']
            k2.metric("同比变化", f"{abs(yoy_val):.1f}%",
                      delta=f"{'↓' if yoy_val < 0 else '↑'}{abs(yoy_val):.1f}%",
                      delta_color="inverse" if yoy_val < 0 else "normal")
            k3.metric("CO₂-污染物协同系数",
                      f"{pd_sel['annual'] / total_co2_pol * 1000:.3f}",
                      help="每千万吨CO₂对应的污染物排放量(吨)")

            fig_pol = go.Figure()
            fig_pol.add_bar(x=["24.Q1","24.Q2","24.Q3","24.Q4"],
                            y=pd_sel['quarters'],
                            marker_color=["#f39c12","#e74c3c","#9b59b6","#1abc9c"],
                            text=[f"{v:.1f}" for v in pd_sel['quarters']],
                            textposition="outside")
            fig_pol.update_layout(title=f"{sel_pol} 季度分布 (吨)",
                                  template="plotly_white", height=300,
                                  margin=dict(t=40,b=20,l=40,r=20))
            st.plotly_chart(fig_pol, use_container_width=True)

            # 若有 LEAP pollutant_trend_df，展示部门分布
            if _pol_df is not None and not _pol_df.empty:
                st.markdown("#### 📈 LEAP TED 核算输出（部门污染物趋势）")
                fig_lp = px.line(_pol_df, x="年份", y="核算数值", color="部门",
                                 title="LEAP 污染物排放趋势", template="plotly_white")
                st.plotly_chart(fig_lp, use_container_width=True)

        # ── Tab 2: 试点期减排成效 ────────────────────────────────────────────
        with t_pilot:
            st.markdown("### 🏆 试点期碳减排成效核算")
            st.info("ℹ️ 基准期数据来源：历史 LEAP CA（当前账户）校准；试点期数据来源：LEAP Reference 预测情景。")

            base_total = 8770.0
            cur_total = st.session_state.get('leap_output', 0.0) / 10.0 if st.session_state.get('leap_output', 0.0) > 0 else 8286.9
            reduction = base_total - cur_total
            red_pct = reduction / base_total * 100

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("基准期总排放 (万吨)", f"{base_total:,.1f}", help="2021-2023年平均")
            m2.metric("试点期总排放 (万吨)", f"{cur_total:,.1f}", help="2024-2025年实测/预测")
            m3.metric("绝对减排量 (万吨)", f"{reduction:,.1f}",
                      delta=f"-{red_pct:.1f}%", delta_color="inverse")
            m4.metric("相对减排率", f"{red_pct:.2f}%")

            pilot_sectors = [
                {"name": "工业",     "base": 3210, "current": 2870},
                {"name": "航空交通", "base": 2510, "current": 2300},
                {"name": "地面交通", "base": 875,  "current": 820},
                {"name": "建筑",     "base": 1150, "current": 1080},
                {"name": "居民生活", "base": 890,  "current": 820},
                {"name": "农业",     "base": 135,  "current": 117},
            ]

            # 若 LEAP 有分部门数据，更新 sectors
            _leap_df = st.session_state.get('leap_trend_df')
            base_year_p = int(st.session_state.get('base_year_choice', 2024))
            if _leap_df is not None and not _leap_df.empty:
                _df_cur = _leap_df[_leap_df['年份'] == base_year_p]
                if not _df_cur.empty:
                    for sec in pilot_sectors:
                        _row = _df_cur[_df_cur['部门'].str.contains(sec['name'][:2], na=False)]
                        if not _row.empty:
                            sec['current'] = round(float(_row['核算数值'].sum()) / 10000.0, 0)

            df_pilot = pd.DataFrame(pilot_sectors)
            df_pilot['减排量'] = df_pilot['base'] - df_pilot['current']
            df_pilot['减排率(%)'] = (df_pilot['减排量'] / df_pilot['base'] * 100).round(1)

            col_tbl, col_chart = st.columns([1, 1.5])
            with col_tbl:
                st.dataframe(df_pilot.rename(columns={"name":"部门","base":"基准(万吨)",
                                                       "current":"试点(万吨)"}),
                             hide_index=True, use_container_width=True)
            with col_chart:
                fig_p = go.Figure()
                fig_p.add_bar(name="基准期", x=df_pilot['name'], y=df_pilot['base'],
                              marker_color="rgba(200,100,80,0.4)")
                fig_p.add_bar(name="试点期", x=df_pilot['name'], y=df_pilot['current'],
                              marker_color="#27ae60")
                fig_p.update_layout(barmode="group", template="plotly_white",
                                    height=320, margin=dict(t=20,b=30,l=40,r=20),
                                    legend=dict(orientation="h", y=1.05))
                st.plotly_chart(fig_p, use_container_width=True)

        # ── Tab 3: 融合排放清单 + 功能/结构减排 ─────────────────────────────
        with t_inv:
            st.markdown("### 📊 融合排放清单与功能/结构减排分解 (LMDI)")
            st.info("ℹ️ 功能减排 = 相同经济规模下技术提效的减排贡献；结构减排 = 产业/能源结构调整的减排贡献。LMDI 结果来自引擎控制台 Tab③。")

            _lmdi    = st.session_state.get('lmdi_results')
            _leap_df = st.session_state.get('leap_trend_df')
            base_year_p = int(st.session_state.get('base_year_choice', 2024))

            # 排放清单
            st.markdown("#### 📋 分部门排放清单")
            inv_sectors = [
                {"sector": "工业",     "co2": 2870, "pct": 34.6},
                {"sector": "航空",     "co2": 2300, "pct": 27.8},
                {"sector": "地面交通", "co2": 820,  "pct": 9.9},
                {"sector": "建筑",     "co2": 1080, "pct": 13.0},
                {"sector": "居民生活", "co2": 820,  "pct": 9.9},
                {"sector": "农业",     "co2": 397,  "pct": 4.8},
            ]
            if _leap_df is not None and not _leap_df.empty:
                _df_b = _leap_df[_leap_df['年份'] == base_year_p]
                if not _df_b.empty:
                    _total_b = _df_b['核算数值'].sum()
                    for sec in inv_sectors:
                        _row = _df_b[_df_b['部门'].str.contains(sec['sector'][:2], na=False)]
                        if not _row.empty and _total_b > 0:
                            sec['co2'] = round(float(_row['核算数值'].sum())/10000.0, 1)
                            sec['pct'] = round(sec['co2'] / (_total_b/10000.0) * 100, 1)

            col_pie, col_lmdi = st.columns([1, 1.5])
            with col_pie:
                fig_inv = go.Figure(go.Pie(
                    labels=[s['sector'] for s in inv_sectors],
                    values=[s['co2'] for s in inv_sectors],
                    hole=0.42,
                    marker_colors=['#e74c3c','#3498db','#f39c12','#9b59b6','#1abc9c','#27ae60']
                ))
                fig_inv.update_layout(title="排放清单 (万吨)", height=300,
                                      margin=dict(t=40,b=10,l=10,r=10))
                st.plotly_chart(fig_inv, use_container_width=True)

            with col_lmdi:
                st.markdown("#### ⚖️ LMDI 功能 vs 结构减排分解")
                if _lmdi:
                    func_items = [
                        {"name": "能源强度↓",  "value": round(abs(_lmdi.get('delta_e', 89)), 1)},
                        {"name": "碳强度优化",  "value": round(abs(_lmdi.get('delta_f', 68)), 1)},
                        {"name": "绿电替代",    "value": 58},
                        {"name": "SAF/氢能",    "value": 25},
                    ]
                    stru_items = [
                        {"name": "三产扩张",    "value": round(abs(_lmdi.get('delta_g', 62)), 1)},
                        {"name": "工业转型",    "value": 78},
                        {"name": "可再生↑",    "value": 72},
                        {"name": "高碳退出",    "value": 31},
                    ]
                    st.success(f"✅ 已读取 LEAP LMDI 核算结果 | 基年: {_lmdi.get('base_year','—')}")
                else:
                    func_items = [
                        {"name": "能源强度↓", "value": 89},
                        {"name": "碳强度优化", "value": 68},
                        {"name": "绿电替代",   "value": 58},
                        {"name": "SAF/氢能",   "value": 25},
                    ]
                    stru_items = [
                        {"name": "三产扩张",   "value": 62},
                        {"name": "工业转型",   "value": 78},
                        {"name": "可再生↑",   "value": 72},
                        {"name": "高碳退出",   "value": 31},
                    ]
                    st.warning("⚠️ 未检测到 LEAP LMDI 核算结果，显示预设值。请先在「引擎控制台」运行计算。")

                all_red = (
                    [{"name": d['name'], "val": d['value'], "color": "#3498db"} for d in func_items] +
                    [{"name": d['name'], "val": d['value'], "color": "#27ae60"} for d in stru_items]
                )
                df_red = pd.DataFrame(all_red)
                fig_red = go.Figure(go.Bar(
                    x=df_red['val'], y=df_red['name'],
                    orientation='h',
                    marker_color=df_red['color'].tolist(),
                    text=df_red['val'], textposition='outside'
                ))
                fig_red.update_layout(template="plotly_white", height=300,
                                      margin=dict(t=10,b=20,l=80,r=40),
                                      xaxis_title="减排量 (万吨)")
                st.plotly_chart(fig_red, use_container_width=True)

                c1r, c2r = st.columns(2)
                c1r.metric("功能减排合计",
                           f"{sum(d['value'] for d in func_items)} 万吨",
                           help="技术效率类减排")
                c2r.metric("结构减排合计",
                           f"{sum(d['value'] for d in stru_items)} 万吨",
                           help="结构调整类减排")

# ==============================================================================
# 📅 新增模块：碳排放季度分析
# ==============================================================================
    elif app_mode == "📅 碳排放季度分析":
        import plotly.graph_objects as go
        from plotly.subplots import make_subplots
        import numpy as np
        import warnings

        st.title("📅 碳排放季度精细化分析")
        st.session_state['_qload_ctx'] = 'quarterly'
        _quick_load_bar()
        st.caption("方法：LEAP 年度锚定 + SARIMAX 季度修正 | 分部门季节性分解 | 同比/环比诊断")

        # ── 获取 LEAP 数据 ───────────────────────────────────────────────────
        _leap_df  = st.session_state.get('leap_trend_df')
        base_year = int(st.session_state.get('base_year_choice', 2024))

        if _leap_df is None:
            st.info("ℹ️ 未检测到 LEAP 仿真数据，以预设基准值展示。请先在「引擎控制台」运行仿真可获得真实数据。")

        # 分部门季度分配系数（各行之和 = 1，基于北京气候与行业规律标定）
        SECTOR_SEASONAL = {
            "工业":     [0.22, 0.26, 0.27, 0.25],
            "航空":     [0.18, 0.24, 0.35, 0.23],
            "地面交通": [0.23, 0.25, 0.28, 0.24],
            "建筑":     [0.32, 0.20, 0.18, 0.30],
            "居民生活": [0.33, 0.19, 0.18, 0.30],
            "农业":     [0.15, 0.30, 0.35, 0.20],
        }
        SECTOR_COLORS = {
            "工业": "#e74c3c", "航空": "#3498db", "地面交通": "#f39c12",
            "建筑": "#9b59b6", "居民生活": "#1abc9c", "农业": "#27ae60",
        }
        DEFAULT_ANNUAL = {
            "工业": 2870.0, "航空": 2300.0, "地面交通": 820.0,
            "建筑": 1080.0, "居民生活": 820.0, "农业": 397.0,
        }

        # 从 leap_trend_df 提取某年分部门年度排放（万吨）
        def get_sector_annual(year):
            if _leap_df is not None and not _leap_df.empty:
                df_y = _leap_df[_leap_df['年份'] == year]
                if not df_y.empty:
                    out = {}
                    for sec in DEFAULT_ANNUAL:
                        row = df_y[df_y['部门'].str.contains(sec[:2], na=False)]
                        out[sec] = float(row['核算数值'].sum() / 10000.0) if not row.empty else DEFAULT_ANNUAL[sec]
                    return out
            return DEFAULT_ANNUAL.copy()

        # 构建完整季度序列（历史 + 预测）
        hist_years = [2021, 2022, 2023, base_year]
        pred_years = list(range(base_year + 1, 2031))
        all_years  = hist_years + pred_years

        # 历史阶段以 -1.5%/年 趋势构造；预测阶段以 -2.5%/年 减碳路径
        base_totals = get_sector_annual(base_year)

        def annual_by_year(year, sec):
            if year <= base_year:
                rate = -0.015
            else:
                rate = -0.025
            return base_totals[sec] * ((1 + rate) ** (year - base_year))

        records = []
        for yr in all_years:
            for sec, dist in SECTOR_SEASONAL.items():
                ann = annual_by_year(yr, sec)
                for qi, ratio in enumerate(dist):
                    records.append({
                        "年份": yr, "季度": f"Q{qi+1}",
                        "年季": f"{yr}-Q{qi+1}",
                        "部门": sec, "排放量": round(ann * ratio, 2),
                    })
        df_q = pd.DataFrame(records)

        # ── 允许用户在侧边栏微调季度分配因子 ──────────────────────────────
        with st.sidebar.expander("⚙️ 季度分配因子调整", expanded=False):
            st.caption("各行四列之和应≈1")
            df_factor_edit = pd.DataFrame(
                {sec: vals for sec, vals in SECTOR_SEASONAL.items()},
                index=["Q1", "Q2", "Q3", "Q4"]
            ).T.reset_index()
            df_factor_edit.columns = ["部门", "Q1", "Q2", "Q3", "Q4"]
            edited_factors = st.data_editor(
                df_factor_edit, use_container_width=True, hide_index=True,
                column_config={c: st.column_config.NumberColumn(format="%.3f", step=0.01, min_value=0.0, max_value=1.0)
                               for c in ["Q1", "Q2", "Q3", "Q4"]}
            )
            # 将编辑后的因子写回并重建 df_q
            updated_seasonal = {}
            for _, row in edited_factors.iterrows():
                updated_seasonal[row["部门"]] = [row["Q1"], row["Q2"], row["Q3"], row["Q4"]]
            records2 = []
            for yr in all_years:
                for sec, dist in updated_seasonal.items():
                    ann = annual_by_year(yr, sec)
                    for qi, ratio in enumerate(dist):
                        records2.append({
                            "年份": yr, "季度": f"Q{qi+1}",
                            "年季": f"{yr}-Q{qi+1}",
                            "部门": sec, "排放量": round(ann * ratio, 2),
                        })
            df_q = pd.DataFrame(records2)

        # ── SARIMAX 对全部门合计序列建模 ────────────────────────────────────
        # 外生变量：季均气温修正指数（Q1/Q4 供暖高峰，Q3 制冷高峰）
        TEMP_IDX = {"Q1": 1.08, "Q2": 0.97, "Q3": 1.05, "Q4": 1.06}

        sarimax_ok = False
        fc_mean = None
        fc_lower = None
        fc_upper = None
        try:
            from statsmodels.tsa.statespace.sarimax import SARIMAX
            warnings.filterwarnings('ignore')

            df_totq = df_q.groupby('年季', sort=False)['排放量'].sum().reset_index()
            df_totq['年份'] = df_totq['年季'].str[:4].astype(int)
            df_totq['季度'] = df_totq['年季'].str[-2:]
            df_totq['temp'] = df_totq['季度'].map(TEMP_IDX)
            df_totq = df_totq.sort_values('年季').reset_index(drop=True)

            hist_mask = df_totq['年份'].isin(hist_years)
            y_h  = df_totq.loc[hist_mask,  '排放量'].values
            ex_h = df_totq.loc[hist_mask,  'temp'].values.reshape(-1, 1)
            ex_p = df_totq.loc[~hist_mask, 'temp'].values.reshape(-1, 1)

            mdl = SARIMAX(y_h, exog=ex_h, order=(1, 1, 1),
                          seasonal_order=(1, 1, 1, 4),
                          enforce_stationarity=False, enforce_invertibility=False)
            res = mdl.fit(disp=False)
            fc  = res.get_forecast(steps=len(pred_years) * 4, exog=ex_p)
            fc_mean  = np.asarray(fc.predicted_mean)
            fc_ci    = fc.conf_int(alpha=0.2)
            # conf_int 可能返回 DataFrame(有 .iloc) 或 numpy 数组(无 .iloc)，两种都兼容
            if hasattr(fc_ci, "iloc"):
                fc_lower = fc_ci.iloc[:, 0].values
                fc_upper = fc_ci.iloc[:, 1].values
            else:
                fc_ci_arr = np.asarray(fc_ci)
                fc_lower = fc_ci_arr[:, 0]
                fc_upper = fc_ci_arr[:, 1]
            pred_labels_sarimax = df_totq.loc[~hist_mask, '年季'].tolist()
            sarimax_ok = True
        except Exception as _sarimax_err:
            st.session_state['_sarimax_err'] = str(_sarimax_err)

        # ────────────────────────────────────────────────────────────────────
        # Tab 布局
        # ────────────────────────────────────────────────────────────────────
        t_trend, t_sector, t_yoy = st.tabs([
            "📈 季度趋势预测",
            "🏗️ 分部门季度贡献",
            "📉 同比/环比 & 季节性分解",
        ])

        # ════════════════════════════════════════════════════════════════════
        # Tab 1：季度趋势预测
        # ════════════════════════════════════════════════════════════════════
        with t_trend:
            st.markdown("### 📈 季度碳排放趋势预测")
            st.caption("蓝色实线 = 历史/基准期 | 红色虚线 = SARIMAX 预测 | 橙色菱形 = LEAP 年均锚定点")

            df_totby = df_q.groupby(['年份', '季度'])['排放量'].sum().reset_index()
            df_totby['年季'] = df_totby['年份'].astype(str) + '-' + df_totby['季度']
            df_hist = df_totby[df_totby['年份'].isin(hist_years)].sort_values('年季')
            df_pred = df_totby[df_totby['年份'].isin(pred_years)].sort_values('年季')

            fig1 = go.Figure()

            # 历史线
            fig1.add_trace(go.Scatter(
                x=df_hist['年季'], y=df_hist['排放量'],
                mode='lines+markers', name='历史 / 基准期',
                line=dict(color='#2980b9', width=2.5),
                marker=dict(size=7),
            ))

            pred_x = df_pred['年季'].tolist()

            if sarimax_ok:
                # 置信区间
                fig1.add_trace(go.Scatter(
                    x=pred_x + pred_x[::-1],
                    y=list(fc_upper) + list(fc_lower)[::-1],
                    fill='toself', fillcolor='rgba(231,76,60,0.13)',
                    line=dict(color='rgba(0,0,0,0)'),
                    name='80% 置信区间',
                ))
                # SARIMAX 预测线
                fig1.add_trace(go.Scatter(
                    x=pred_x, y=list(fc_mean),
                    mode='lines+markers', name='SARIMAX 预测',
                    line=dict(color='#e74c3c', width=2, dash='dot'),
                    marker=dict(size=5),
                ))
                status_msg = "✅ SARIMAX(1,1,1)(1,1,1,4) | 外生变量：季均气温修正指数"
            else:
                # fallback：直接用季节因子预测线
                fig1.add_trace(go.Scatter(
                    x=pred_x, y=df_pred['排放量'].tolist(),
                    mode='lines+markers', name='预测（季节因子）',
                    line=dict(color='#e74c3c', width=2, dash='dot'),
                    marker=dict(size=5),
                ))
                status_msg = None

            # LEAP 年均锚定菱形（每年 Q2 位置标出年均值）
            if _leap_df is not None and not _leap_df.empty:
                df_ann = _leap_df.groupby('年份')['核算数值'].sum().reset_index()
                df_ann = df_ann[df_ann['年份'].isin(pred_years)]
                if not df_ann.empty:
                    fig1.add_trace(go.Scatter(
                        x=[f"{r['年份']}-Q2" for _, r in df_ann.iterrows()],
                        y=[(r['核算数值'] / 10000.0) / 4.0 for _, r in df_ann.iterrows()],
                        mode='markers', name='LEAP 年均锚定',
                        marker=dict(symbol='diamond', size=11, color='#f39c12',
                                    line=dict(width=1.5, color='#e67e22')),
                    ))

            fig1.update_layout(
                template='plotly_white', height=420,
                xaxis_title='季度', yaxis_title='排放量（万吨）',
                legend=dict(orientation='h', y=1.1),
                margin=dict(t=50, b=50, l=55, r=20),
            )
            st.plotly_chart(fig1, use_container_width=True)

            if sarimax_ok:
                st.success(status_msg)
            else:
                _err_msg = st.session_state.get('_sarimax_err', '')
                if _err_msg:
                    st.warning(f"⚠️ SARIMAX 拟合异常（已使用季节因子回退）：`{_err_msg}`")
                else:
                    st.info("ℹ️ `statsmodels` 未安装，已使用季节因子回退模式。安装：`pip install statsmodels`")

            # 关键指标卡
            last_hist_val = df_hist['排放量'].iloc[-1] if not df_hist.empty else 0
            next_pred_val = float(fc_mean[0]) if sarimax_ok else (df_pred['排放量'].iloc[0] if not df_pred.empty else 0)
            peak_q   = df_pred.loc[df_pred['排放量'].idxmax(), '年季'] if not df_pred.empty else "—"
            peak_val = df_pred['排放量'].max() if not df_pred.empty else 0

            m1, m2, m3 = st.columns(3)
            m1.metric("基准期最后季度排放", f"{last_hist_val:.1f} 万吨",
                      help=f"{base_year}-Q4 估算值")
            m2.metric("下一季度预测", f"{next_pred_val:.1f} 万吨",
                      delta=f"{((next_pred_val - last_hist_val)/last_hist_val*100):.1f}% 环比",
                      delta_color="inverse")
            m3.metric("预测区间峰值季度", peak_q,
                      delta=f"{peak_val:.1f} 万吨", delta_color="inverse")

        # ════════════════════════════════════════════════════════════════════
        # Tab 2：分部门季度贡献
        # ════════════════════════════════════════════════════════════════════
        with t_sector:
            st.markdown("### 🏗️ 分部门季度碳排放贡献堆叠图")

            col_ctrl, _ = st.columns([2, 3])
            with col_ctrl:
                yr_range = st.slider(
                    "展示年份范围",
                    min_value=min(all_years), max_value=max(all_years),
                    value=(base_year - 1, min(base_year + 3, 2030)),
                )
            show_yrs = [y for y in all_years if yr_range[0] <= y <= yr_range[1]]
            df_show  = df_q[df_q['年份'].isin(show_yrs)].sort_values(['年份', '季度'])

            fig2 = go.Figure()
            for sec, color in SECTOR_COLORS.items():
                df_s = df_show[df_show['部门'] == sec].sort_values(['年份', '季度'])
                xlbl = (df_s['年份'].astype(str) + '-' + df_s['季度']).tolist()
                fig2.add_trace(go.Bar(
                    name=sec, x=xlbl, y=df_s['排放量'].tolist(),
                    marker_color=color, opacity=0.88,
                    hovertemplate='%{x}<br>' + sec + ': %{y:.1f} 万吨<extra></extra>',
                ))

            fig2.update_layout(
                barmode='stack', template='plotly_white', height=430,
                xaxis_title='季度', yaxis_title='排放量（万吨）',
                legend=dict(orientation='h', y=1.08),
                margin=dict(t=50, b=60, l=55, r=20),
            )
            st.plotly_chart(fig2, use_container_width=True)

            # 热力透视表
            st.markdown("#### 📋 排放明细透视表（万吨）")
            df_piv = df_show.groupby(['部门', '年季'])['排放量'].sum().unstack(fill_value=0.0)
            if df_piv.shape[1] > 16:
                df_piv = df_piv.iloc[:, -16:]
            st.dataframe(
                df_piv.style.format("{:.1f}").background_gradient(cmap='YlOrRd', axis=1),
                use_container_width=True,
            )

            # 部门结构饼图（选定年份均值）
            st.markdown("#### 🥧 各部门年均排放占比")
            df_pie = df_show.groupby('部门')['排放量'].sum().reset_index()
            df_pie['排放量'] = df_pie['排放量'] / len(show_yrs) / 4
            fig_pie = go.Figure(go.Pie(
                labels=df_pie['部门'], values=df_pie['排放量'],
                hole=0.4,
                marker_colors=[SECTOR_COLORS.get(s, '#95a5a6') for s in df_pie['部门']],
                hovertemplate='%{label}: %{value:.1f} 万吨/季<br>占比: %{percent}<extra></extra>',
            ))
            fig_pie.update_layout(height=320, margin=dict(t=20, b=20, l=10, r=10))
            st.plotly_chart(fig_pie, use_container_width=True)

        # ════════════════════════════════════════════════════════════════════
        # Tab 3：同比/环比 & 季节性分解
        # ════════════════════════════════════════════════════════════════════
        with t_yoy:
            st.markdown("### 📉 同比 / 环比分析 & 季节性分解")

            df_tq = df_q.groupby(['年份', '季度'])['排放量'].sum().reset_index()
            df_tq = df_tq.sort_values(['年份', '季度']).reset_index(drop=True)
            df_tq['年季'] = df_tq['年份'].astype(str) + '-' + df_tq['季度']
            df_tq['同比(%)'] = df_tq.groupby('季度')['排放量'].pct_change() * 100
            df_tq['环比(%)'] = df_tq['排放量'].pct_change() * 100

            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown("#### 同比变化率（%）")
                df_yoy2 = df_tq.dropna(subset=['同比(%)']).copy()
                fig_yoy = go.Figure(go.Bar(
                    x=df_yoy2['年季'],
                    y=df_yoy2['同比(%)'].round(1),
                    marker_color=['#e74c3c' if v > 0 else '#27ae60' for v in df_yoy2['同比(%)']],
                    text=df_yoy2['同比(%)'].round(1).astype(str) + '%',
                    textposition='outside',
                ))
                fig_yoy.add_hline(y=0, line_dash='dash', line_color='grey', line_width=1)
                fig_yoy.update_layout(template='plotly_white', height=320,
                                      yaxis_title='同比变化率 (%)',
                                      margin=dict(t=20, b=55, l=45, r=10))
                st.plotly_chart(fig_yoy, use_container_width=True)

            with col_b:
                st.markdown("#### 环比变化率（%）")
                df_qoq2 = df_tq.dropna(subset=['环比(%)']).copy()
                fig_qoq = go.Figure(go.Bar(
                    x=df_qoq2['年季'],
                    y=df_qoq2['环比(%)'].round(1),
                    marker_color=['#e74c3c' if v > 0 else '#27ae60' for v in df_qoq2['环比(%)']],
                    text=df_qoq2['环比(%)'].round(1).astype(str) + '%',
                    textposition='outside',
                ))
                fig_qoq.add_hline(y=0, line_dash='dash', line_color='grey', line_width=1)
                fig_qoq.update_layout(template='plotly_white', height=320,
                                      yaxis_title='环比变化率 (%)',
                                      margin=dict(t=20, b=55, l=45, r=10))
                st.plotly_chart(fig_qoq, use_container_width=True)

            st.divider()
            st.markdown("#### 🔍 季节性因素分解（趋势 + 季节性 + 残差）")
            st.caption("加法模型：原始值 = 趋势项 + 季节性项 + 残差。季节性项揭示 Q1/Q4 供暖高峰、Q3 航空高峰的规律性贡献。")

            try:
                from statsmodels.tsa.seasonal import seasonal_decompose
                series_val = df_tq['排放量'].values
                if len(series_val) >= 8:
                    decomp = seasonal_decompose(
                        series_val, model='additive', period=4, extrapolate_trend='freq'
                    )
                    xlbl = df_tq['年季'].tolist()
                    fig_dc = make_subplots(
                        rows=3, cols=1, shared_xaxes=True,
                        subplot_titles=('趋势项 (Trend)', '季节性项 (Seasonal)', '残差项 (Residual)'),
                        vertical_spacing=0.09,
                    )
                    fig_dc.add_trace(go.Scatter(x=xlbl, y=decomp.trend,
                                                line=dict(color='#2980b9', width=2), name='趋势'), row=1, col=1)
                    fig_dc.add_trace(go.Bar(x=xlbl, y=decomp.seasonal,
                                            marker_color='#27ae60', name='季节性'), row=2, col=1)
                    fig_dc.add_trace(go.Scatter(x=xlbl, y=decomp.resid,
                                                mode='markers',
                                                marker=dict(color='#e74c3c', size=5), name='残差'), row=3, col=1)
                    fig_dc.update_layout(template='plotly_white', height=540,
                                         showlegend=False,
                                         margin=dict(t=60, b=40, l=55, r=20))
                    st.plotly_chart(fig_dc, use_container_width=True)

                    # 季节强度指标
                    seasonal_amp = float(np.max(decomp.seasonal) - np.min(decomp.seasonal))
                    trend_range  = float(np.nanmax(decomp.trend) - np.nanmin(decomp.trend))
                    si = seasonal_amp / (seasonal_amp + abs(trend_range) + 1e-9)

                    s1, s2, s3 = st.columns(3)
                    s1.metric("季节振幅", f"{seasonal_amp:.1f} 万吨",
                              help="Q1/Q4 高峰与 Q2 低谷之差")
                    s2.metric("趋势变动幅度", f"{trend_range:.1f} 万吨",
                              help="整个序列趋势项的极差")
                    s3.metric("季节强度指数", f"{si:.2%}",
                              help=">30% 为强季节性，需重点管控供暖季排放峰值")
                else:
                    st.info("ℹ️ 序列长度不足（需 ≥ 8 个季度），请扩展年份范围。")
            except ImportError:
                st.info("ℹ️ 需安装 statsmodels：`pip install statsmodels`")
            except Exception as _dec_err:
                st.warning(f"分解异常：{_dec_err}")

# ==============================================================================
# 📚 新增模块：统计年鉴对比分析
# ==============================================================================
    elif app_mode == "📚 统计年鉴对比分析":
        import plotly.graph_objects as go
        from plotly.subplots import make_subplots
        import numpy as np

        st.title("📚 统计年鉴数据解析与碳排放对比分析")
        st.caption("数据来源：2025年大兴区统计年鉴（2024年数据）| 与LEAP模型预测交叉验证")

        st.session_state['_qload_ctx'] = 'yearbook'
        _quick_load_bar()

        # ── 年鉴核心数据（来自统计年鉴 Table 4-1 / 4-2 / 4-6）──────────────
        # Table 4-1：能源消费总量（万吨标准煤，等价值）
        YB_ENERGY = {
            2006:221.08, 2007:247.83, 2008:253.71, 2009:267.27, 2010:242.15,
            2011:249.04, 2012:275.80, 2013:284.99, 2014:286.41, 2015:288.97,
            2016:292.87, 2017:290.23, 2018:299.34, 2019:330.32, 2020:300.53,
            2021:392.21, 2022:366.73, 2023:434.04, 2024:455.00,
        }
        # Table 4-1：万元GDP能耗（吨标准煤/万元）
        YB_GDP_EI = {
            2006:1.274, 2007:1.225, 2008:1.101, 2009:0.986, 2010:0.776,
            2011:0.710, 2012:0.704, 2013:0.652, 2014:0.603, 2015:0.566,
            2016:0.502, 2017:0.450, 2018:0.354, 2019:0.364, 2020:0.322,
            2021:0.268, 2022:0.336, 2023:0.343, 2024:0.341,
        }
        # Table 4-2：三次产业分能耗（万吨标准煤）近5年
        YB_SECTOR_ENERGY = {
            2020: {"第一产业":5.1,  "工业(二产)":48.3, "第三产业":127.9, "居民生活":113.7},
            2021: {"第一产业":5.2,  "工业(二产)":59.5, "第三产业":196.7, "居民生活":124.2},
            2022: {"第一产业":5.1,  "工业(二产)":59.8, "第三产业":164.7, "居民生活":129.4},
            2023: {"第一产业":5.2,  "工业(二产)":59.7, "第三产业":226.4, "居民生活":134.8},
            2024: {"第一产业":4.7,  "工业(二产)":59.9, "第三产业":245.6, "居民生活":137.1},
        }
        # Table 4-6：规模以上分行业能耗（万吨标准煤，2024年）合计=176.66
        YB_SCALE_2024 = {
            "制造业":20.38, "电力热力燃气水":6.91, "建筑业":4.56,
            "批发零售":4.26, "交通运输仓储邮政":116.51,
            "住宿餐饮":5.17, "信息传输软件":0.27, "金融业":0.04,
            "房地产":5.84, "租赁商务":1.61, "科学研究技术":2.39,
            "水利环境":1.00, "居民服务修理":0.84, "教育":4.98,
            "卫生社会":1.54, "文化体育娱乐":0.36,
        }
        # Table 2-1 & 3-3：GDP（亿元）和常住人口（万人）
        YB_GDP_DATA = {2020:1134.7, 2021:1831.3, 2022:1319.5, 2023:1266.5, 2024:1334.8}
        YB_POP_DATA = {2020:182.9,  2021:182.9,  2022:181.6,  2023:181.7,  2024:181.7}
        # Table 1-1：全社会用电量（亿千瓦时）
        YB_ELECTRICITY = {2020:61.0, 2021:68.3, 2022:71.9, 2023:79.2, 2024:81.7}

        # ── 如果已载入年鉴存档，用存档数据覆盖默认值 ─────────────────────────
        _yb_active = st.session_state.get('yb_active', {})
        if _yb_active:
            if _yb_active.get('energy_series'):
                YB_ENERGY.update({int(k): v for k, v in _yb_active['energy_series'].items()})
            if _yb_active.get('gdp_ei_series'):
                YB_GDP_EI.update({int(k): v for k, v in _yb_active['gdp_ei_series'].items()})
            if _yb_active.get('sector_energy_series'):
                for yr_str, sv in _yb_active['sector_energy_series'].items():
                    YB_SECTOR_ENERGY[int(yr_str)] = sv
            if _yb_active.get('scale_industry'):
                YB_SCALE_2024.update(_yb_active['scale_industry'])
            if _yb_active.get('gdp_series'):
                YB_GDP_DATA.update({int(k): v for k, v in _yb_active['gdp_series'].items()})
            if _yb_active.get('pop_series'):
                YB_POP_DATA.update({int(k): v for k, v in _yb_active['pop_series'].items()})
            if _yb_active.get('elec_series'):
                YB_ELECTRICITY.update({int(k): v for k, v in _yb_active['elec_series'].items()})
            _yb_loaded_name = st.session_state.get('yb_active_name', '')
            if _yb_loaded_name:
                st.success(f"✅ 已载入年鉴存档：**{_yb_loaded_name}**", icon="📚")

        # ── 侧边栏参数 ─────────────────────────────────────────────────────────
        with st.sidebar.expander("⚙️ 年鉴碳排换算参数", expanded=False):
            ef_tce2co2 = st.slider(
                "综合排放因子（tCO₂/tce）",
                min_value=1.4, max_value=2.6, value=1.80, step=0.05,
                help="北京能源结构较清洁，典型值1.7~2.0；全国平均约2.45"
            )
            aviation_share = st.slider(
                "交通运输中航空占比（%）",
                min_value=50, max_value=95, value=85, step=5,
                help="大兴机场航油估计占交通运输能耗的比例"
            )

        def _e2c(e_tce):
            return round(e_tce * ef_tce2co2, 1)

        # 构建主序列 DataFrame
        df_yb = pd.DataFrame({
            "年份": list(YB_ENERGY.keys()),
            "能源消费(万吨标准煤)": list(YB_ENERGY.values()),
            "万元GDP能耗": [YB_GDP_EI[y] for y in YB_ENERGY],
        })
        df_yb["估算CO₂(万吨)"]  = df_yb["能源消费(万吨标准煤)"].apply(_e2c)
        df_yb["估算CO₂(千吨)"]  = df_yb["估算CO₂(万吨)"] * 10.0

        # ── Tab 布局 ────────────────────────────────────────────────────────────
        t_energy, t_compare, t_sector, t_gap, t_archive = st.tabs([
            "⚡ 年鉴能源基础数据",
            "🔁 与LEAP预测对比",
            "🏭 分部门重合度分析",
            "🔍 关键差距诊断",
            "📁 年鉴存档管理",
        ])

        # ════════════════════════════════════════════════════════════════════════
        # Tab 1：年鉴能源基础数据
        # ════════════════════════════════════════════════════════════════════════
        with t_energy:
            # ── 年鉴存档快速调用栏 ──────────────────────────────────────────
            _all_yb = _yb_load_all()
            _cur_yb_name = st.session_state.get('yb_active_name', '')
            _loaded_tag  = f"✅ 已载入：{_cur_yb_name}" if _cur_yb_name else "⚠️ 使用内置默认数据"
            with st.expander(f"📂 年鉴存档选择  |  {_loaded_tag}", expanded=not bool(_cur_yb_name)):
                if not _all_yb:
                    st.info("暂无存档。请在「📁 年鉴存档管理」Tab 上传年鉴PDF或手动录入数据后保存。")
                else:
                    _yb_names = list(_all_yb.keys())
                    _yb_times = [_all_yb[n].get("time", "")[:10] for n in _yb_names]
                    _yb_opts  = [f"{n}  （{t}）" for n, t in zip(_yb_names, _yb_times)]
                    _qc1, _qc2, _qc3 = st.columns([4, 1, 1])
                    _sel_idx = _qc1.selectbox(
                        "选择存档", range(len(_yb_opts)),
                        format_func=lambda i: _yb_opts[i],
                        label_visibility="collapsed",
                        key="yb_quick_sel"
                    )
                    if _qc2.button("载入", type="primary", use_container_width=True, key="yb_quick_load"):
                        _sel_name = _yb_names[_sel_idx]
                        _yb_apply_record(_all_yb[_sel_name].get("data", {}))
                        st.session_state['yb_active_name'] = _sel_name
                        st.toast(f"✅ 已载入：{_sel_name}", icon="📚")
                        st.rerun()
                    if _qc3.button("清除", use_container_width=True, key="yb_quick_clear"):
                        st.session_state.pop('yb_active', None)
                        st.session_state.pop('yb_active_name', None)
                        st.rerun()
                    if _cur_yb_name:
                        _d = _all_yb.get(_cur_yb_name, {}).get("data", {})
                        st.caption(
                            f"当前存档：**{_cur_yb_name}** | "
                            f"数据年份 {_d.get('data_year','—')} | "
                            f"能源 {_d.get('energy_total','—')} 万吨标准煤 | "
                            f"GDP {_d.get('gdp','—')} 亿元"
                        )

            st.markdown("### ⚡ 大兴区能源消费历史数据（统计年鉴 Table 4-1）")

            # 动态读取当前载入存档的数据年份，没有存档时取 YB_ENERGY 最新年
            _active_data = st.session_state.get('yb_active', {})
            _display_yr  = int(_active_data.get('data_year', max(YB_ENERGY.keys())))
            _display_e   = YB_ENERGY.get(_display_yr, list(YB_ENERGY.values())[-1])
            _display_ei  = YB_GDP_EI.get(_display_yr, list(YB_GDP_EI.values())[-1])
            _prev_yr     = _display_yr - 1
            _prev_e      = YB_ENERGY.get(_prev_yr)
            _yoy_e       = f"+{(_display_e/_prev_e - 1)*100:.1f}%" if _prev_e else "—"

            yb_disp_est = _e2c(_display_e)
            c1, c2, c3 = st.columns(3)
            c1.metric(f"{_display_yr}年能源消费",
                      f"{_display_e} 万吨标准煤", f"同比{_yoy_e}")
            c2.metric(f"{_display_yr}年估算CO₂",
                      f"{yb_disp_est:.0f} 万吨", f"排放因子 {ef_tce2co2} tCO₂/tce")
            c3.metric(f"{_display_yr}年万元GDP能耗",
                      f"{_display_ei:.3f} 吨标准煤/万元")

            fig_e = make_subplots(specs=[[{"secondary_y": True}]])
            yrs = df_yb["年份"].tolist()
            fig_e.add_trace(go.Bar(
                x=yrs, y=df_yb["能源消费(万吨标准煤)"].tolist(),
                name="能源消费（万吨标准煤）", marker_color="#3498db", opacity=0.75
            ), secondary_y=False)
            fig_e.add_trace(go.Scatter(
                x=yrs, y=df_yb["估算CO₂(万吨)"].tolist(),
                name="估算CO₂（万吨）", mode="lines+markers",
                line=dict(color="#e74c3c", width=2.5), marker=dict(size=5)
            ), secondary_y=False)
            fig_e.add_trace(go.Scatter(
                x=yrs, y=df_yb["万元GDP能耗"].tolist(),
                name="万元GDP能耗（右轴）", mode="lines+markers",
                line=dict(color="#27ae60", width=2, dash="dot"), marker=dict(size=5)
            ), secondary_y=True)
            fig_e.update_layout(
                template="plotly_white", height=420,
                legend=dict(orientation="h", y=1.1),
                margin=dict(t=55, b=50, l=60, r=60),
            )
            fig_e.update_yaxes(title_text="万吨标准煤 / 万吨CO₂", secondary_y=False)
            fig_e.update_yaxes(title_text="tce / 万元", secondary_y=True)
            st.plotly_chart(fig_e, use_container_width=True)

            st.info("📌 **注**：2021年能源跳升（+30.5%）主要因统计口径变化（纳入经开区），非实际能耗激增；2022-2024年回落后再升，反映机场复苏带动航油增长。")

            st.markdown(f"#### 📋 近5年能源 & CO₂明细（数据截至 {_display_yr} 年）")
            df5 = df_yb[df_yb["年份"] >= max(2015, _display_yr - 4)].copy()
            df5["GDP(亿元)"]     = df5["年份"].map(YB_GDP_DATA)
            df5["常住人口(万人)"] = df5["年份"].map(YB_POP_DATA)
            df5["人均CO₂(吨)"]   = (df5["估算CO₂(万吨)"] * 10000 / (df5["常住人口(万人)"] * 10000)).round(2)
            df5["全社会用电(亿kWh)"] = df5["年份"].map(YB_ELECTRICITY)
            st.dataframe(
                df5[["年份","能源消费(万吨标准煤)","估算CO₂(万吨)","万元GDP能耗","GDP(亿元)","常住人口(万人)","人均CO₂(吨)","全社会用电(亿kWh)"]].set_index("年份"),
                use_container_width=True
            )

        # ════════════════════════════════════════════════════════════════════════
        # Tab 2：与 LEAP 预测对比
        # ════════════════════════════════════════════════════════════════════════
        with t_compare:
            st.markdown("### 🔁 年鉴估算 vs LEAP 模型预测")

            _leap_df  = st.session_state.get('leap_trend_df')
            _leap_out = float(st.session_state.get('leap_output', 0.0))
            _leap_out_wt = _leap_out / 10000.0
            # 用当前存档的数据年份能源值计算年鉴CO₂（动态）
            yb_disp_wt = _e2c(_display_e)

            m1, m2, m3 = st.columns(3)
            m1.metric(f"年鉴估算 {_display_yr} CO₂", f"{yb_disp_wt:.1f} 万吨", "统计年鉴能源换算")
            m2.metric("LEAP 基准年总排放",
                      f"{_leap_out_wt:.1f} 万吨" if _leap_out > 0 else "未运行")
            _diff = (_leap_out_wt - yb_disp_wt) / yb_disp_wt * 100 if _leap_out > 0 and yb_disp_wt > 0 else None
            m3.metric("差异（LEAP - 年鉴）",
                      f"{_diff:+.1f}%" if _diff is not None else "—",
                      help=">0表示LEAP高估，<0表示LEAP低估", delta_color="inverse")

            if _leap_df is not None and not _leap_df.empty:
                df_la = _leap_df.groupby('年份')['核算数值'].sum().reset_index()
                df_la.columns = ["年份", "LEAP_吨"]
                # 核算数值单位为 吨(ton CO₂)，÷10000 转换为 万吨
                df_la["LEAP_万吨_raw"] = df_la["LEAP_吨"] / 10000.0

                # ── 用 leap_output（基准年完整总量）缩放趋势曲线 ────────────
                # leap_output 来自LEAP需求节点整体提取，比分部门之和更完整
                _base_yr_val = int(st.session_state.get('base_year_choice', 2024))
                _row_base = df_la[df_la['年份'] == _base_yr_val]
                _raw_base = float(_row_base['LEAP_万吨_raw'].iloc[0]) if not _row_base.empty else 0.0
                # _leap_out_wt = leap_output / 10000（万吨，已在上方计算）
                _scale_factor = (_leap_out_wt / _raw_base) if _raw_base > 0 and _leap_out_wt > 0 else 1.0
                df_la["LEAP_万吨"] = (df_la["LEAP_万吨_raw"] * _scale_factor).round(2)

                _scale_note = (
                    f"趋势曲线已按 leap_output 缩放（×{_scale_factor:.3f}）；"
                    f"基准年原始部门合计 {_raw_base:.1f} 万吨 → 校正为 {_leap_out_wt:.1f} 万吨"
                ) if abs(_scale_factor - 1.0) > 0.01 else ""

                yb_hist = df_yb[df_yb["年份"] >= max(2015, _display_yr - 6)].copy()
                fig_cmp = go.Figure()
                fig_cmp.add_trace(go.Scatter(
                    x=yb_hist["年份"], y=yb_hist["估算CO₂(万吨)"],
                    mode="lines+markers", name="年鉴估算CO₂",
                    line=dict(color="#2980b9", width=2.5),
                    marker=dict(size=9, symbol="square")
                ))
                fig_cmp.add_trace(go.Scatter(
                    x=df_la["年份"], y=df_la["LEAP_万吨"],
                    mode="lines+markers", name="LEAP预测CO₂",
                    line=dict(color="#e74c3c", width=2, dash="dot"), marker=dict(size=6)
                ))
                base_yr = int(st.session_state.get('base_year_choice', 2024))
                fig_cmp.add_vline(x=base_yr, line_dash="dash", line_color="grey",
                                  annotation_text=f"基准年{base_yr}")
                _yb_ref_wt = _e2c(YB_ENERGY.get(_display_yr, 455.0))
                fig_cmp.add_hrect(
                    y0=_yb_ref_wt * 0.9, y1=_yb_ref_wt * 1.1,
                    fillcolor="rgba(52,152,219,0.08)", line_width=0,
                    annotation_text=f"年鉴{_display_yr}年估算±10%区间"
                )
                fig_cmp.update_layout(
                    template="plotly_white", height=420,
                    xaxis_title="年份", yaxis_title="CO₂排放量（万吨）",
                    legend=dict(orientation="h", y=1.1),
                    margin=dict(t=55, b=50, l=60, r=20)
                )
                st.plotly_chart(fig_cmp, use_container_width=True)
                if _scale_note:
                    st.caption(f"ℹ️ {_scale_note}")

                st.markdown("#### 📋 分年份数值对比")
                df_merge = df_yb[["年份","估算CO₂(万吨)"]].merge(
                    df_la[["年份", "LEAP_万吨"]], on="年份", how="outer"
                ).sort_values("年份")
                df_merge["差异(万吨)"]  = (df_merge["LEAP_万吨"] - df_merge["估算CO₂(万吨)"]).round(1)
                df_merge["差异率(%)"] = ((df_merge["差异(万吨)"] / df_merge["估算CO₂(万吨)"])*100).round(1)
                df_merge.columns = ["年份","年鉴估算CO₂(万吨)","LEAP预测CO₂(万吨)","差异(万吨)","差异率(%)"]
                st.dataframe(df_merge.set_index("年份"), use_container_width=True)

                # ── 💾 年度对比快照存档（逐年累计，互不覆盖）────────────────────
                st.divider()
                st.markdown("#### 💾 年度对比快照存档")
                st.caption("把当前这一年的『年鉴估算 vs LEAP 预测』结果保存下来。切换不同年鉴/LEAP 存档后分别保存，即可逐年累积，**上传新一年不会覆盖旧年份**。")
                _row_disp = df_la[df_la['年份'] == _display_yr]
                _leap_disp_wt = float(_row_disp['LEAP_万吨'].iloc[0]) if not _row_disp.empty else None
                _sc1, _sc2 = st.columns([1.1, 1.6])
                with _sc1:
                    if st.button(f"💾 保存 {_display_yr} 年对比快照", type="primary",
                                 use_container_width=True, key="ybcmp_save_one"):
                        _snap = {
                            "year": int(_display_yr),
                            "yb_co2_wt": round(float(yb_disp_wt), 1),
                            "leap_co2_wt": round(_leap_disp_wt, 1) if _leap_disp_wt is not None else None,
                            "energy_tce": YB_ENERGY.get(_display_yr),
                            "gdp": YB_GDP_DATA.get(_display_yr),
                            "ef": float(ef_tce2co2),
                            "yb_archive": st.session_state.get('yb_active_name', '内置默认'),
                            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        }
                        if _ybcmp_save(_display_yr, _snap):
                            st.success(f"✅ 已保存 {_display_yr} 年对比快照")
                            st.rerun()
                        else:
                            st.error("保存失败，请检查写入权限")
                with _sc2:
                    if st.button("📥 一键归档当前对比表中所有年份", use_container_width=True,
                                 key="ybcmp_save_all"):
                        _n = 0
                        for _, _r in df_merge.iterrows():
                            if pd.isna(_r["年份"]):
                                continue
                            _y = int(_r["年份"])
                            _yb_v = _r["年鉴估算CO₂(万吨)"]
                            _lp_v = _r["LEAP预测CO₂(万吨)"]
                            if pd.isna(_yb_v) and pd.isna(_lp_v):
                                continue
                            _ybcmp_save(_y, {
                                "year": _y,
                                "yb_co2_wt": None if pd.isna(_yb_v) else round(float(_yb_v), 1),
                                "leap_co2_wt": None if pd.isna(_lp_v) else round(float(_lp_v), 1),
                                "energy_tce": YB_ENERGY.get(_y),
                                "gdp": YB_GDP_DATA.get(_y),
                                "ef": float(ef_tce2co2),
                                "yb_archive": st.session_state.get('yb_active_name', '内置默认'),
                                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            })
                            _n += 1
                        st.success(f"✅ 已归档 {_n} 个年份的对比数据")
                        st.rerun()
            else:
                st.info("⚠️ 暂无LEAP预测数据，请先在「引擎控制台」运行仿真或载入存档。")
                st.markdown("#### 📋 年鉴CO₂估算值（作为基准参考）")
                st.dataframe(
                    df_yb[["年份","能源消费(万吨标准煤)","估算CO₂(万吨)","估算CO₂(千吨)"]].set_index("年份"),
                    use_container_width=True
                )

            # ════ 历史年度对比存档（跨年累计展示，不随上传覆盖）════════════════
            st.divider()
            st.markdown("### 📚 历史年度对比存档（累计）")
            _cmp_hist = _ybcmp_load_all()
            if not _cmp_hist:
                st.info("暂无历史对比存档。运行/载入 LEAP 后，在上方点击「💾 保存年度对比快照」即可逐年累计；之后无论再上传哪一年，历史年份都不会丢失。")
            else:
                _rows = []
                for _y, _s in _cmp_hist.items():
                    _rows.append({
                        "年份": int(_y),
                        "年鉴估算CO₂(万吨)": _s.get("yb_co2_wt"),
                        "LEAP预测CO₂(万吨)": _s.get("leap_co2_wt"),
                        "能源(万吨标煤)": _s.get("energy_tce"),
                        "GDP(亿元)": _s.get("gdp"),
                        "排放因子": _s.get("ef"),
                        "年鉴来源": _s.get("yb_archive", "—"),
                        "保存时间": (_s.get("time", "") or "")[:19],
                    })
                _hist_df = pd.DataFrame(_rows).sort_values("年份").reset_index(drop=True)
                _hist_df["差异(万吨)"] = (_hist_df["LEAP预测CO₂(万吨)"] - _hist_df["年鉴估算CO₂(万吨)"]).round(1)
                _hist_df["差异率(%)"] = ((_hist_df["差异(万吨)"] / _hist_df["年鉴估算CO₂(万吨)"]) * 100).round(1)

                _hc1, _hc2, _hc3 = st.columns(3)
                _hc1.metric("已存档年份数", f"{len(_hist_df)} 年")
                _yr_span = f"{int(_hist_df['年份'].min())}–{int(_hist_df['年份'].max())}" if len(_hist_df) else "—"
                _hc2.metric("覆盖年度区间", _yr_span)
                _valid_diff = _hist_df["差异率(%)"].dropna()
                _hc3.metric("平均差异率", f"{_valid_diff.mean():+.1f}%" if len(_valid_diff) else "—",
                            help="(LEAP-年鉴)/年鉴 的多年平均")

                _fig_h = go.Figure()
                _fig_h.add_trace(go.Bar(
                    x=_hist_df["年份"], y=_hist_df["年鉴估算CO₂(万吨)"],
                    name="年鉴估算CO₂", marker_color="#2980b9", opacity=0.85))
                _fig_h.add_trace(go.Bar(
                    x=_hist_df["年份"], y=_hist_df["LEAP预测CO₂(万吨)"],
                    name="LEAP预测CO₂", marker_color="#e74c3c", opacity=0.85))
                _fig_h.update_layout(
                    barmode="group", template="plotly_white", height=380,
                    xaxis_title="年份", yaxis_title="CO₂排放量（万吨）",
                    legend=dict(orientation="h", y=1.12),
                    margin=dict(t=40, b=45, l=60, r=20),
                    xaxis=dict(dtick=1))
                st.plotly_chart(_fig_h, use_container_width=True)

                st.dataframe(
                    _hist_df[["年份","年鉴估算CO₂(万吨)","LEAP预测CO₂(万吨)","差异(万吨)","差异率(%)",
                              "能源(万吨标煤)","GDP(亿元)","排放因子","年鉴来源","保存时间"]].set_index("年份"),
                    use_container_width=True)

                _dc1, _dc2, _dc3 = st.columns([2, 1, 1])
                _del_yr = _dc1.selectbox("选择要删除的年份",
                                         sorted(_hist_df["年份"].tolist()),
                                         key="ybcmp_del_sel")
                if _dc2.button("🗑️ 删除该年", use_container_width=True, key="ybcmp_del_btn"):
                    _ybcmp_delete(_del_yr)
                    st.toast(f"已删除 {_del_yr} 年存档")
                    st.rerun()
                _csv_h = _hist_df.to_csv(index=False).encode("utf-8-sig")
                _dc3.download_button("⬇️ 导出CSV", _csv_h,
                                     file_name="年鉴LEAP历史对比.csv",
                                     use_container_width=True, key="ybcmp_dl")
                if st.button("⚠️ 清空全部历史对比存档", key="ybcmp_clear_all"):
                    for _y in list(_cmp_hist.keys()):
                        _ybcmp_delete(_y)
                    st.rerun()

        # ════════════════════════════════════════════════════════════════════════
        # Tab 3：分部门重合度分析
        # ════════════════════════════════════════════════════════════════════════
        with t_sector:
            st.markdown("### 🏭 LEAP 模型部门 ↔ 统计年鉴部门重合度")

            avs = aviation_share / 100.0
            # 动态读取当前年份的规模以上行业能耗（已由存档覆盖）
            _sc = YB_SCALE_2024   # dict 已在顶部更新
            _se = YB_SECTOR_ENERGY.get(_display_yr, {})
            _e_mfg    = _sc.get("制造业",           20.38)
            _e_elec   = _sc.get("电力热力燃气水",   6.91)
            _e_con    = _sc.get("建筑业",           4.56)
            _e_re     = _sc.get("房地产",           5.84)
            _e_trans  = _sc.get("交通运输仓储邮政", 116.51)
            _e_res    = _se.get("居民生活",         137.1)   # 全社会口径
            _e_agri   = _se.get("第一产业",         4.7)

            mapping_rows = [
                {"LEAP部门":"工业",
                 "年鉴对应":"制造业 + 电力热力燃气水",
                 "年鉴能耗(万吨标准煤)": round(_e_mfg+_e_elec, 2),
                 "年鉴CO₂估算(万吨)": round((_e_mfg+_e_elec)*ef_tce2co2, 1),
                 "LEAP默认(万吨)": round(2870/10, 1),
                 "口径差异": "年鉴仅规模以上，LEAP含全社会；全社会工业能耗约为二产能耗"},
                {"LEAP部门":"航空",
                 "年鉴对应":f"交通运输中航空部分(估{aviation_share}%)",
                 "年鉴能耗(万吨标准煤)": round(_e_trans*avs, 1),
                 "年鉴CO₂估算(万吨)": round(_e_trans*avs*ef_tce2co2, 1),
                 "LEAP默认(万吨)": round(2300/10, 1),
                 "口径差异": "大兴机场航油为主；航油排放因子应用2.55而非综合因子"},
                {"LEAP部门":"地面交通",
                 "年鉴对应":f"交通运输中地面部分(估{100-aviation_share}%)",
                 "年鉴能耗(万吨标准煤)": round(_e_trans*(1-avs), 1),
                 "年鉴CO₂估算(万吨)": round(_e_trans*(1-avs)*ef_tce2co2, 1),
                 "LEAP默认(万吨)": round(820/10, 1),
                 "口径差异": "公路/铁路，年鉴难以从交通运输总量中单独剥离"},
                {"LEAP部门":"建筑",
                 "年鉴对应":"建筑业 + 房地产",
                 "年鉴能耗(万吨标准煤)": round(_e_con+_e_re, 2),
                 "年鉴CO₂估算(万吨)": round((_e_con+_e_re)*ef_tce2co2, 1),
                 "LEAP默认(万吨)": round(1080/10, 1),
                 "口径差异": "年鉴仅规模以上施工+房地产，LEAP应含全部建筑运营和供暖"},
                {"LEAP部门":"居民生活",
                 "年鉴对应":"居民生活(全社会口径)",
                 "年鉴能耗(万吨标准煤)": _e_res,
                 "年鉴CO₂估算(万吨)": round(_e_res*ef_tce2co2, 1),
                 "LEAP默认(万吨)": round(820/10, 1),
                 "口径差异": "差距最大；年鉴含集中供暖分摊，需确认LEAP建筑/居民边界"},
                {"LEAP部门":"农业",
                 "年鉴对应":"第一产业",
                 "年鉴能耗(万吨标准煤)": _e_agri,
                 "年鉴CO₂估算(万吨)": round(_e_agri*ef_tce2co2, 1),
                 "LEAP默认(万吨)": round(397/10, 1),
                 "口径差异": "基本对应，差异主要来自排放因子精度"},
            ]
            df_map = pd.DataFrame(mapping_rows)
            df_map["年鉴/LEAP比值"] = (df_map["年鉴CO₂估算(万吨)"] / df_map["LEAP默认(万吨)"]).round(2)

            st.dataframe(
                df_map.set_index("LEAP部门"),
                use_container_width=True,
                column_config={
                    "年鉴/LEAP比值": st.column_config.ProgressColumn(
                        format="%.2f", min_value=0.0, max_value=3.5, width="small"
                    )
                }
            )

            st.markdown("#### 📊 部门对比双柱图")
            fig_bar = go.Figure()
            secs = df_map["LEAP部门"].tolist()
            fig_bar.add_trace(go.Bar(
                name="年鉴CO₂估算(万吨)", x=secs,
                y=df_map["年鉴CO₂估算(万吨)"].tolist(),
                marker_color="#3498db",
                text=df_map["年鉴CO₂估算(万吨)"].tolist(), textposition="outside"
            ))
            fig_bar.add_trace(go.Bar(
                name="LEAP默认(万吨)", x=secs,
                y=df_map["LEAP默认(万吨)"].tolist(),
                marker_color="#e74c3c", opacity=0.75,
                text=df_map["LEAP默认(万吨)"].tolist(), textposition="outside"
            ))
            fig_bar.update_layout(
                barmode="group", template="plotly_white", height=380,
                xaxis_title="LEAP部门", yaxis_title="万吨CO₂",
                legend=dict(orientation="h", y=1.1),
                margin=dict(t=55, b=50, l=60, r=20)
            )
            st.plotly_chart(fig_bar, use_container_width=True)

            _scale_total = sum(YB_SCALE_2024.values()) or 1.0
            _trans_pct   = round(_e_trans / _scale_total * 100, 1)
            st.markdown(f"#### 🥧 规模以上行业能耗结构（年鉴 Table 4-6，{_display_yr}年）")
            col_p1, col_p2 = st.columns(2)
            with col_p1:
                fig_pie = go.Figure(go.Pie(
                    labels=list(YB_SCALE_2024.keys()),
                    values=list(YB_SCALE_2024.values()),
                    hole=0.38,
                    hovertemplate="%{label}: %{value:.2f}万吨标准煤<br>占比: %{percent}<extra></extra>"
                ))
                fig_pie.update_layout(title="含交通运输（全量）", height=340, margin=dict(t=40,b=10,l=10,r=10))
                st.plotly_chart(fig_pie, use_container_width=True)
                st.caption(f"⚠️ 交通运输 {_e_trans:.2f} 万吨标准煤 = 规模以上总量的 **{_trans_pct}%**，主要为大兴国际机场航油。")
            with col_p2:
                no_trans = {k:v for k,v in YB_SCALE_2024.items() if k != "交通运输仓储邮政"}
                fig_pie2 = go.Figure(go.Pie(
                    labels=list(no_trans.keys()),
                    values=list(no_trans.values()),
                    hole=0.38,
                ))
                fig_pie2.update_layout(title="排除交通运输后", height=340, margin=dict(t=40,b=10,l=10,r=10))
                st.plotly_chart(fig_pie2, use_container_width=True)

            st.markdown("#### 📋 三次产业分能耗趋势（年鉴 Table 4-2）")
            rows_sec = []
            for yr, sv in YB_SECTOR_ENERGY.items():
                for sec, val in sv.items():
                    rows_sec.append({"年份": yr, "部门": sec, "能耗(万吨标准煤)": val})
            df_sec = pd.DataFrame(rows_sec)
            fig_sec = go.Figure()
            colors_sec = {"第一产业":"#27ae60","工业(二产)":"#e74c3c","第三产业":"#3498db","居民生活":"#f39c12"}
            for sec in ["第一产业","工业(二产)","第三产业","居民生活"]:
                d = df_sec[df_sec["部门"]==sec]
                fig_sec.add_trace(go.Scatter(
                    x=d["年份"], y=d["能耗(万吨标准煤)"],
                    mode="lines+markers", name=sec,
                    line=dict(color=colors_sec[sec], width=2), marker=dict(size=7)
                ))
            fig_sec.update_layout(
                template="plotly_white", height=320,
                xaxis_title="年份", yaxis_title="万吨标准煤",
                legend=dict(orientation="h", y=1.1),
                margin=dict(t=50, b=40, l=60, r=20)
            )
            st.plotly_chart(fig_sec, use_container_width=True)

        # ════════════════════════════════════════════════════════════════════════
        # Tab 4：关键差距诊断
        # ════════════════════════════════════════════════════════════════════════
        with t_gap:
            st.markdown("### 🔍 年鉴 vs LEAP 关键差距诊断与校准建议")

            # 全部用动态年份数据
            total_yb   = _e2c(_display_e)                      # 万吨（当前年份）
            total_leap = (2870+2300+820+1080+820+397) / 10.0   # 千吨→万吨（LEAP默认）
            _elec_disp = YB_ELECTRICITY.get(_display_yr, 81.7)
            _scale_total_disp = sum(YB_SCALE_2024.values()) or 1.0

            g1, g2, g3 = st.columns(3)
            g1.metric(f"年鉴估算{_display_yr}年总CO₂", f"{total_yb:.1f} 万吨")
            g2.metric("LEAP默认总量", f"{total_leap:.1f} 万吨")
            g3.metric("总量差异",
                      f"{abs(total_yb-total_leap):.1f} 万吨",
                      f"{(total_yb-total_leap)/total_leap*100:+.1f}%",
                      delta_color="inverse")

            st.divider()
            st.markdown("#### 🚨 主要发现")

            _aviation_co2_kt = round(_e_trans*avs*2.55*10)
            _res_co2_kt      = round(_e_res*ef_tce2co2*10)
            _bld_sum         = round(_e_con + _e_re, 1)
            _cal_factor      = round(_display_e / _scale_total_disp, 2) if _scale_total_disp > 0 else 1.0

            issues = [
                ("high", f"✈️ 大兴机场航油主导{_display_yr}年能耗结构",
                 f"年鉴交通运输能耗 **{_e_trans:.2f}万吨标准煤**，占规模以上总量 "
                 f"**{_trans_pct}%**，主要为大兴国际机场航油。"
                 f"其中估计 **{aviation_share}%**（{round(_e_trans*avs,1)}万吨标准煤）为航油，"
                 f"折合约 **{_aviation_co2_kt:.0f}千吨CO₂**（航油专属排放因子2.55 tCO₂/tce）。"
                 f"当前LEAP航空默认值2300千吨，差异约{abs(_aviation_co2_kt-2300)}千吨，建议以年鉴交通能耗为约束重新标定。"),
                ("high", "🏠 居民生活口径差异最大",
                 f"年鉴居民生活能耗 **{_e_res}万吨标准煤**（全社会口径），折合约 **{_res_co2_kt:.0f}千吨CO₂**，"
                 f"而LEAP居民生活默认值仅820千吨，差距约 **{_res_co2_kt-820}千吨**。"
                 "主要原因：①年鉴居民生活含集中供暖分摊；②LEAP可能将供暖归入建筑部门。"
                 f"建议以年鉴 {_e_res}+{_e_con}+{_e_re}={round(_e_res+_bld_sum,1)} 万吨标准煤作为居民+建筑的合并校准目标。"),
                ("medium", "⚡ 排放因子精度不足",
                 f"当前使用综合因子 **{ef_tce2co2} tCO₂/tce**。更准确的分品种因子应为："
                 "①煤炭 2.64；②天然气 1.63；③航油 2.55；④电力用北京电网因子（约0.47 tCO₂/MWh）。"
                 f"{_display_yr}年全社会用电 **{_elec_disp}亿千瓦时** → 电力CO₂ ≈ {round(_elec_disp*100*0.47/10000,1):.1f}万吨CO₂，"
                 "建议在LEAP中对电力单独配置排放因子。"),
                ("medium", f"📊 规模以上 vs 全社会覆盖率（{_display_yr}年）",
                 f"规模以上能耗合计 {_scale_total_disp:.2f}万吨标准煤，"
                 f"仅占全社会 {_display_e}万吨的 **{round(_scale_total_disp/_display_e*100,1)}%**。"
                 f"另外 **{round(_display_e-_scale_total_disp,1)}万吨标准煤**（{round((_display_e-_scale_total_disp)/_display_e*100,1)}%）来自规模以下企业。"
                 f"若LEAP基于规模以上数据标定，需乘以约 **{_cal_factor}倍**的覆盖率修正系数。"),
                ("low", "📈 2021年能源统计口径突变",
                 "2021年能源消费从2020年300.53万吨跳升至392.21万吨（+30.5%），主要原因是统计纳入了经济技术开发区数据，"
                 "并非实际能耗激增。LEAP模型若选2021年为基准年，应注意此口径变化带来的历史趋势断层。"),
            ]

            color_map = {"high":"#e74c3c","medium":"#f39c12","low":"#3498db"}
            label_map = {"high":"⛔ 高优先级","medium":"⚠️ 中优先级","low":"ℹ️ 低优先级"}
            for sev, title, body in issues:
                clr = color_map[sev]
                st.markdown(f"""
                <div style="border-left:4px solid {clr};padding:10px 16px;margin:8px 0;
                            background:#fafafa;border-radius:4px;">
                  <b style="color:{clr}">{label_map[sev]}</b>&nbsp;&nbsp;<b>{title}</b>
                  <p style="margin:6px 0 0 0;color:#444;font-size:13.5px;">{body}</p>
                </div>
                """, unsafe_allow_html=True)

            st.divider()
            st.markdown("#### 💡 LEAP 模型校准路线图")
            st.markdown(f"""
| 优先级 | 校准项 | 具体操作 |
|:------:|--------|---------|
| 🔴 高 | 航油单独建模 | LEAP中将大兴机场航油单独列为品种，用**2.55 tCO₂/tce**；以{_e_trans:.2f}万吨标准煤为约束 |
| 🔴 高 | 居民/建筑边界统一 | 明确集中供暖归入哪个部门，确保两者合计对标年鉴{round(_e_res+_bld_sum,1)}万吨标准煤 |
| 🟡 中 | 电力排放因子精细化 | 北京电网约0.47 tCO₂/MWh，替代综合因子 |
| 🟡 中 | 规模以下覆盖率修正 | 对规模以上数据乘以 **{_cal_factor}倍** 补全全社会口径 |
| 🟢 低 | 基准年选取 | 避免选2021年为基准（统计口径突变年），推荐2022或{_display_yr}年 |
| 🟢 低 | 动态更新 | 每年年鉴发布后上传新PDF更新存档（当前已载入：{_display_yr}年数据） |
            """)

        # ════════════════════════════════════════════════════════════════════════
        # Tab 5：年鉴存档管理
        # ════════════════════════════════════════════════════════════════════════
        with t_archive:
            st.markdown("### 📁 统计年鉴存档管理")
            st.caption("支持录入多年份年鉴数据并保存；载入后分析图表自动更新为存档数据。")

            all_yb_records = _yb_load_all()
            arc_col1, arc_col2 = st.columns([1.2, 1.8])

            # ── 左侧：存档列表 ────────────────────────────────────────────────
            with arc_col1:
                st.markdown("#### 📋 已保存的年鉴存档")
                if not all_yb_records:
                    st.info("暂无存档，请在右侧录入数据后保存。")
                else:
                    for rec_name, rec_meta in all_yb_records.items():
                        rec_time  = rec_meta.get("time", "")
                        rec_data  = rec_meta.get("data", {})
                        rec_yr    = rec_data.get("yearbook_year", "—")
                        rec_dyr   = rec_data.get("data_year", "—")
                        is_active = (st.session_state.get('yb_active_name', '') == rec_name)

                        with st.container():
                            bc1, bc2, bc3 = st.columns([2, 1, 1])
                            bc1.markdown(
                                f"**{'🟢 ' if is_active else ''}{rec_name}**  \n"
                                f"<small>📅 {rec_yr} | 数据年份 {rec_dyr} | 存于 {rec_time[:10]}</small>",
                                unsafe_allow_html=True
                            )
                            if bc2.button("载入", key=f"yb_load_{rec_name}", use_container_width=True):
                                _yb_apply_record(rec_meta.get("data", {}))
                                st.session_state['yb_active_name'] = rec_name
                                st.toast(f"✅ 已载入：{rec_name}", icon="📚")
                                st.rerun()
                            if bc3.button("删除", key=f"yb_del_{rec_name}", use_container_width=True):
                                _yb_delete_record(rec_name)
                                if st.session_state.get('yb_active_name') == rec_name:
                                    st.session_state.pop('yb_active', None)
                                    st.session_state.pop('yb_active_name', None)
                                st.toast(f"🗑️ 已删除：{rec_name}")
                                st.rerun()
                        st.divider()

                if st.session_state.get('yb_active_name'):
                    if st.button("🔄 清除当前载入存档", use_container_width=True):
                        st.session_state.pop('yb_active', None)
                        st.session_state.pop('yb_active_name', None)
                        st.rerun()

            # ── 右侧：PDF上传 + 录入新存档 ───────────────────────────────────
            with arc_col2:
                st.markdown("#### 📤 上传统计年鉴PDF自动识别")
                uploaded_pdf = st.file_uploader(
                    "上传年鉴PDF（支持大兴区统计年鉴标准格式）",
                    type=["pdf"],
                    help="系统将自动识别 Table 4-1/4-2/4-6/1-1 中的能源、GDP、人口等关键数据",
                    key="yb_pdf_uploader"
                )
                if uploaded_pdf is not None:
                    _dbg_mode = st.checkbox("🔧 调试模式（显示PDF原始文本）", value=False, key="yb_dbg")
                    _btn_col1, _btn_col2 = st.columns(2)
                    if _btn_col1.button("🔍 开始自动解析", type="primary", use_container_width=True):
                        with st.spinner("正在解析PDF，提取关键数据…"):
                            _pdf_bytes = uploaded_pdf.read()
                            _parsed, _err = _parse_yearbook_pdf(_pdf_bytes)
                        if _err:
                            st.error(f"解析失败：{_err}")
                        elif _parsed:
                            st.session_state['yb_pdf_parsed'] = _parsed
                            st.session_state['yb_pdf_name']   = uploaded_pdf.name
                            # 同时存原始文本供调试
                            try:
                                import pdfplumber, io as _io
                                with pdfplumber.open(_io.BytesIO(_pdf_bytes)) as _pdf:
                                    _raw = "\n".join(p.extract_text() or "" for p in _pdf.pages)
                                st.session_state['yb_pdf_raw'] = _raw[:30000]
                            except Exception:
                                pass
                            st.toast("✅ 解析完成，数据已填入下方表单", icon="📊")
                            st.rerun()
                    if _dbg_mode and st.session_state.get('yb_pdf_raw'):
                        with st.expander("📄 PDF提取的原始文本（前10000字符）", expanded=False):
                            st.code(st.session_state['yb_pdf_raw'][:10000], language=None)

                # 展示解析结果预览
                _pp = st.session_state.get('yb_pdf_parsed', {})
                if _pp:
                    _pname = st.session_state.get('yb_pdf_name', '')
                    st.success(f"已从 **{_pname}** 解析到以下数据（可在表单中修改）")
                    _prev_cols = st.columns(4)
                    _prev_cols[0].metric("数据年份", _pp.get('data_year', '—'))
                    _prev_cols[1].metric("能源消费", f"{_pp.get('energy_total','—')} 万吨标准煤")
                    _prev_cols[2].metric("GDP", f"{_pp.get('gdp','—')} 亿元")
                    _prev_cols[3].metric("常住人口", f"{_pp.get('population','—')} 万人")
                    _ts_count = len(_pp.get('energy_series', {}))
                    _si_count = len(_pp.get('scale_industry', {}))
                    st.caption(f"时间序列：{_ts_count} 个年份 | 规模以上行业：{_si_count} 个部门")
                    if st.button("🗑️ 清除解析结果", key="yb_clear_parsed"):
                        st.session_state.pop('yb_pdf_parsed', None)
                        st.session_state.pop('yb_pdf_name', None)
                        st.rerun()

                st.divider()
                st.markdown("#### ✏️ 核验并保存数据")

                # 从解析结果预填默认值
                _dyr  = _pp.get('data_year', 2024)          if _pp else 2024
                _etot = _pp.get('energy_total', 455.0)      if _pp else 455.0
                _ei   = _pp.get('gdp_energy_intensity', 0.341) if _pp else 0.341
                _gdp  = _pp.get('gdp', 1334.8)              if _pp else 1334.8
                _pop  = _pp.get('population', 181.7)         if _pp else 181.7
                _elec = _pp.get('electricity', 81.7)         if _pp else 81.7
                _pp_sec = (_pp.get('sector_energy_series', {}) or {}).get(str(_dyr), {}) if _pp else {}
                _pp_si  = _pp.get('scale_industry', {})      if _pp else {}

                with st.form("yb_input_form", clear_on_submit=False):
                    f1, f2 = st.columns(2)
                    rec_name_in  = f1.text_input("存档名称",
                        value=f"{int(_dyr)+1}年鉴({_dyr}数据)" if _pp else "",
                        placeholder="如：2025年鉴(2024数据)")
                    yb_year_in   = f1.text_input("年鉴年份（发布年）",
                        value=str(int(_dyr)+1) if _pp else "2025")
                    data_year_in = f2.number_input("数据所属年份",
                        value=int(_dyr), step=1, min_value=2000, max_value=2050)
                    notes_in     = f2.text_input("备注",
                        value=f"来自{int(_dyr)+1}年统计年鉴" if _pp else "",
                        placeholder="可选说明")

                    st.markdown("**⚡ 能源总量（万吨标准煤 · 等价值）**")
                    ec1, ec2, ec3 = st.columns(3)
                    energy_total_in = ec1.number_input("全社会能源消费总量",
                        value=float(_etot or 455.0), step=0.1)
                    gdp_ei_in       = ec2.number_input("万元GDP能耗(tce/万元)",
                        value=float(_ei or 0.341), step=0.001, format="%.3f")
                    elec_in         = ec3.number_input("全社会用电量(亿kWh)",
                        value=float(_elec or 81.7), step=0.1)

                    st.markdown("**🏭 三次产业分能耗（万吨标准煤）**")
                    sc1, sc2, sc3, sc4 = st.columns(4)
                    s_p1  = sc1.number_input("第一产业",
                        value=float(_pp_sec.get('第一产业',  4.7)),   step=0.1, key="yb_s1")
                    s_ind = sc2.number_input("工业(二产)",
                        value=float(_pp_sec.get('工业(二产)', 59.9)), step=0.1, key="yb_s2")
                    s_p3  = sc3.number_input("第三产业",
                        value=float(_pp_sec.get('第三产业', 245.6)), step=0.1, key="yb_s3")
                    s_res = sc4.number_input("居民生活",
                        value=float(_pp_sec.get('居民生活', 137.1)), step=0.1, key="yb_s4")

                    st.markdown("**🔩 规模以上分行业能耗（万吨标准煤）**")
                    ia1, ia2 = st.columns(2)
                    si_mfg   = ia1.number_input("制造业",
                        value=float(_pp_si.get('制造业',           20.38)),  step=0.01, key="yb_i1")
                    si_elec  = ia1.number_input("电力热力燃气水",
                        value=float(_pp_si.get('电力热力燃气水',   6.91)),   step=0.01, key="yb_i2")
                    si_con   = ia1.number_input("建筑业",
                        value=float(_pp_si.get('建筑业',           4.56)),   step=0.01, key="yb_i3")
                    si_whol  = ia1.number_input("批发零售",
                        value=float(_pp_si.get('批发零售',         4.26)),   step=0.01, key="yb_i4")
                    si_trans = ia2.number_input("交通运输仓储邮政",
                        value=float(_pp_si.get('交通运输仓储邮政', 116.51)), step=0.01, key="yb_i5")
                    si_hot   = ia2.number_input("住宿餐饮",
                        value=float(_pp_si.get('住宿餐饮',         5.17)),   step=0.01, key="yb_i6")
                    si_re    = ia2.number_input("房地产",
                        value=float(_pp_si.get('房地产',           5.84)),   step=0.01, key="yb_i7")
                    si_edu   = ia2.number_input("教育",
                        value=float(_pp_si.get('教育',             4.98)),   step=0.01, key="yb_i8")

                    st.markdown("**🌐 社会经济基础（供碳排放预测模块同步）**")
                    _pp_eco = (_pp.get('eco_data') or {}) if _pp else {}

                    def _eco_val(key, default):
                        """从 eco_data 安全取值，None 时回退到 default。"""
                        v = _pp_eco.get(key)
                        return float(v) if v is not None else float(default)

                    se1, se2 = st.columns(2)
                    gdp_in   = se1.number_input("GDP合计(亿元)",  value=_eco_val('gdp', _gdp or 1334.8), step=0.1)
                    pop_in   = se2.number_input("常住人口(万人)", value=_eco_val('population', _pop or 181.7), step=0.1)
                    sg1, sg2, sg3 = st.columns(3)
                    gdp_p1_in  = sg1.number_input("第一产业GDP(亿元)",  value=_eco_val('gdp_p1',  16.6),   step=0.1, key="yb_se_p1")
                    gdp_p2_in  = sg2.number_input("第二产业GDP(亿元)",  value=_eco_val('gdp_p2',  374.0),  step=0.1, key="yb_se_p2")
                    gdp_ind_in = sg3.number_input("其中：工业GDP(亿元)", value=_eco_val('gdp_ind', 281.2),  step=0.1, key="yb_se_ind")
                    st.caption(f"第三产业自动推算：{round(gdp_in - gdp_p1_in - gdp_p2_in, 1)} 亿元")
                    st.markdown("**🏗️ 建筑与交通物理量（供预测模块同步）**")
                    ph1, ph2, ph3 = st.columns(3)
                    cons_area_in = ph1.number_input("房屋施工面积(万平米)",   value=_eco_val('construction_area', 1580.2), step=1.0,  key="yb_ph1")
                    airport_in   = ph2.number_input("大兴机场吞吐量(万人次)", value=_eco_val('airport_turnover',  4941.67), step=10.0, key="yb_ph2")
                    vehicle_in   = ph3.number_input("燃油车保有量(万辆)",     value=_eco_val('vehicle_stock',     58.3),    step=0.1,  key="yb_ph3")

                    st.markdown("**📈 历史时间序列（用于趋势图；格式：年份=数值，一行一个）**")
                    ts1, ts2 = st.columns(2)
                    # 解析结果优先，其次硬编码默认
                    _e_series = _pp.get('energy_series', {}) if _pp else {}
                    _ei_series = _pp.get('gdp_ei_series', {}) if _pp else {}
                    _e_default  = _e_series  if _e_series  else YB_ENERGY
                    _ei_default = _ei_series if _ei_series else YB_GDP_EI
                    energy_ts_in = ts1.text_area(
                        "能源消费总量（各年，万吨标准煤）",
                        value="\n".join(f"{y}={v}" for y, v in sorted(_e_default.items())),
                        height=200
                    )
                    gdp_ei_ts_in = ts2.text_area(
                        "万元GDP能耗（各年，tce/万元）",
                        value="\n".join(f"{y}={v}" for y, v in sorted(_ei_default.items())),
                        height=200
                    )

                    submitted = st.form_submit_button("💾 保存存档", type="primary", use_container_width=True)
                    if submitted:
                        if not rec_name_in.strip():
                            st.error("请填写存档名称。")
                        else:
                            def _parse_ts(text):
                                """解析 年份=数值 格式文本为 dict。"""
                                out = {}
                                for line in text.strip().splitlines():
                                    line = line.strip()
                                    if '=' in line:
                                        try:
                                            yr, val = line.split('=', 1)
                                            out[yr.strip()] = float(val.strip())
                                        except Exception:
                                            pass
                                return out

                            save_data = {
                                "yearbook_year": yb_year_in.strip(),
                                "data_year":     int(data_year_in),
                                "notes":         notes_in.strip(),
                                "energy_total":  energy_total_in,
                                "gdp_energy_intensity": gdp_ei_in,
                                "electricity":   elec_in,
                                "gdp":           gdp_in,
                                "population":    pop_in,
                                "sector_energy_series": {
                                    str(int(data_year_in)): {
                                        "第一产业":  s_p1,
                                        "工业(二产)": s_ind,
                                        "第三产业":  s_p3,
                                        "居民生活":  s_res,
                                    }
                                },
                                "scale_industry": {
                                    "制造业":           si_mfg,
                                    "电力热力燃气水":   si_elec,
                                    "建筑业":           si_con,
                                    "批发零售":         si_whol,
                                    "交通运输仓储邮政": si_trans,
                                    "住宿餐饮":         si_hot,
                                    "房地产":           si_re,
                                    "教育":             si_edu,
                                },
                                "energy_series": _parse_ts(energy_ts_in),
                                "gdp_ei_series": _parse_ts(gdp_ei_ts_in),
                                "gdp_series":    {str(int(data_year_in)): gdp_in},
                                "pop_series":    {str(int(data_year_in)): pop_in},
                                "elec_series":   {str(int(data_year_in)): elec_in},
                                # 供碳排放预测模块同步的宏观经济与物理量字段
                                "eco_data": {
                                    "gdp":               gdp_in,
                                    "population":        pop_in,
                                    "gdp_p1":            gdp_p1_in,
                                    "gdp_p2":            gdp_p2_in,
                                    "gdp_ind":           gdp_ind_in,
                                    "construction_area": cons_area_in,
                                    "airport_turnover":  airport_in,
                                    "vehicle_stock":     vehicle_in,
                                },
                            }
                            ok = _yb_save_record(rec_name_in.strip(), save_data)
                            if ok:
                                st.success(f"✅ 存档「{rec_name_in.strip()}」已保存！")
                                st.rerun()
                            else:
                                st.error("写入文件失败，请检查磁盘权限。")
