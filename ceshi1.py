# -*- coding: utf-8 -*-
"""
LEAP 模型结构导出器（只读，不改动你的模型）
------------------------------------------------------------------
作用：连接本机正在运行的 LEAP，打开指定 Area，把整棵分支树的
      【完整路径 / 类型 / 可设变量】导出到 leap_tree_dump.txt。
用途：把导出文件发给我，我据此把 4 个试点案例精确接到你的真实
      LEAP 节点上（Tier-2 真·直连），路径不会出错。

使用：
  1. 打开 LEAP，载入你的大兴 Area。
  2. 在装了 pywin32 的环境运行：python leap_inspector.py
  3. 把生成的 leap_tree_dump.txt 发给我。
"""

import sys

# ★ 如果你的 Area 名称不同，改这里（留空则用当前打开的 Area）
AREA_NAME = ""        # 例如 "大兴2024季度模拟第一季度"
OUT_FILE  = "leap_tree_dump.txt"
MAX_DEPTH = 12        # 递归最大深度（防意外死循环）

try:
    import pythoncom
    import win32com.client
except ImportError:
    print("缺少 pywin32，请先：pip install pywin32")
    sys.exit(1)


def safe(obj, attr, default=""):
    try:
        return getattr(obj, attr)
    except Exception:
        return default


def dump_branch(branch, lines, depth=0):
    """递归打印单个分支：路径、类型，以及它的变量名。"""
    if depth > MAX_DEPTH:
        return
    indent = "  " * depth
    name = safe(branch, "Name", "?")
    # 完整路径（API 里 \Demand\居民 这种）
    full = safe(branch, "FullName", "") or safe(branch, "Path", "")
    btype = ""
    for cand in ("BranchType", "TypeName", "Type"):
        v = safe(branch, cand, "")
        if v:
            btype = str(v)
            break

    # 收集该分支下可用的变量名（最多列 12 个，避免过长）
    var_names = []
    try:
        for v in branch.Variables:
            vn = safe(v, "Name", "")
            if vn:
                var_names.append(vn)
            if len(var_names) >= 12:
                var_names.append("...")
                break
    except Exception:
        pass

    lines.append(f"{indent}• {name}")
    if full:
        lines.append(f"{indent}    路径: {full}")
    if btype:
        lines.append(f"{indent}    类型: {btype}")
    if var_names:
        lines.append(f"{indent}    变量: {', '.join(var_names)}")

    # 递归子分支
    try:
        for child in branch.Children:
            dump_branch(child, lines, depth + 1)
    except Exception:
        pass


def main():
    pythoncom.CoInitialize()
    lines = []
    try:
        leap = win32com.client.Dispatch("LEAP.LEAPApplication")
        leap.Verbose = False

        if AREA_NAME:
            try:
                leap.ActiveArea = AREA_NAME
            except Exception:
                try:
                    leap.OpenArea(AREA_NAME)
                except Exception as e:
                    print(f"打开 Area 失败：{e}（将使用当前已打开的 Area）")

        area_name = safe(leap.ActiveArea, "Name", "未知")
        lines.append("=" * 70)
        lines.append(f"LEAP Area: {area_name}")
        lines.append("=" * 70)

        # 1) 情景
        lines.append("\n【情景 Scenarios】")
        try:
            for s in leap.Scenarios:
                lines.append(f"  - {safe(s, 'Name', '?')}")
        except Exception as e:
            lines.append(f"  (读取失败: {e})")

        # 2) 燃料
        lines.append("\n【燃料 Fuels】")
        try:
            fnames = [safe(f, "Name", "?") for f in leap.Fuels]
            lines.append("  " + ", ".join(fnames))
        except Exception as e:
            lines.append(f"  (读取失败: {e})")

        # 3) 完整分支树
        lines.append("\n【分支树 Branch Tree】")
        try:
            for b in leap.Branches:
                dump_branch(b, lines, 0)
        except Exception as e:
            lines.append(f"  (读取失败: {e})")

        text = "\n".join(lines)
        with open(OUT_FILE, "w", encoding="utf-8") as f:
            f.write(text)
        print(text[:2000])
        print("\n......")
        print(f"\n✅ 已导出完整结构到 {OUT_FILE}（共 {len(lines)} 行），把它发给我即可。")

    except Exception as e:
        print(f"连接 LEAP 失败：{e}\n请确认 LEAP 已打开并载入了你的 Area。")
    finally:
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
