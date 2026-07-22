"""
色温数据读取脚本
功能：
  1. 动态解析 输出格式参考.txt 的完整格式（宏名称、缩进、分隔符）
  2. 从 Excel 自动识别所有色温模式（按色温数值如 5000/6500/7500/8200/9300/11500）
  3. Excel 色温模式与参考格式宏名称自动匹配
  4. 输出格式与参考文件逐字符一致，仅替换数值

用法：将 Excel 文件和 输出格式参考.txt 放在脚本同目录，运行即可。
"""

import os
import sys
import re
from datetime import datetime
import openpyxl


# ============================================================
#  第一部分：色温数值 → 名称映射表（名称↔数值双向）
# ============================================================

# 色温常见名称 → 数值 (K)
TEMP_NAME_TO_VALUE = {
    "COOL":    9300,
    "NORMAL":  7500,
    "WARM":    6500,
    "COLD":    9300,
    "HOT":     5000,
    "BLUISH":  9300,
    "REDDISH": 5000,
     # 也支持直接用数值字符串
}

# 反向：数值 → 标准名称
TEMP_VALUE_TO_STD = {
    5000:  "5000",
    6500:  "6500",
    7500:  "7500",
    8200:  "8200",
    9300:  "9300",
    11500: "11500",
}


def normalize_temp_key(raw):
    """
    将任何色温标识统一转为标准温度数值字符串。
    例如: "COOL" -> "9300", "9300K" -> "9300", "5000色温" -> "5000"
    仅接受 4000-15000 范围内的色温数值，避免误识别年份/型号中的数字。
    返回标准温度字符串(如"9300")，无法识别则返回None。
    """
    if raw is None:
        return None
    s = str(raw).strip().upper()

    # 先尝试名称匹配 (COOL/NORMAL/WARM 等)
    for name, value in TEMP_NAME_TO_VALUE.items():
        if name.upper() in s:
            return TEMP_VALUE_TO_STD.get(value, str(value))

    # 再尝试提取数字，只接受合理色温范围 (4000-15000K)
    num_match = re.search(r'(\d{4,5})', s)
    if num_match:
        num = int(num_match.group(1))
        if 4000 <= num <= 15000:
            return TEMP_VALUE_TO_STD.get(num, str(num))

    return None


# ============================================================
#  第二部分：解析参考格式文件
# ============================================================

def parse_reference_file(ref_path):
    """
    解析 输出格式参考.txt，逐行保留格式。

    返回:
      lines: [{
        "type":         "define" | "blank",
        "indent":       "#define 之前的空白",
        "define_space": "#define 和宏名之间的空白",
        "macro_name":   完整宏名称 (如 "Def9300k_RedColor"),
        "macro_base":   去掉 _数字 后缀的基名,
        "suffix":       后缀如 "_3" 或 "",
        "separator":    宏名和数值之间的空白,
        "ref_value":    参考数值原文 (如 "115" 或 "(115)" 或 "(DEF_BRIGHTNESS)"),
        "value_paren":  数值是否用括号包裹,
        "temp_key":     色温标识 (如 "9300", "6500"),
        "channel_std":  通道标识 ("Red"/"Green"/"Blue"),
      }]
      group_count: 参考格式中的最大组号
    """
    if not os.path.exists(ref_path):
        print(f"[ERROR] 未找到参考格式文件: {ref_path}")
        sys.exit(1)

    with open(ref_path, "r", encoding="utf-8") as f:
        raw_lines = f.read().splitlines()

    # 支持: 115 / (115) / (DEF_BRIGHTNESS) 等
    line_pattern = re.compile(
        r'^(\s*)'           # indent
        r'#define'          # #define
        r'(\s+)'            # #define 后的空白
        r'(\w+)'            # macro_name
        r'(\s+)'            # separator
        r'(.+?)'            # value (数字、带括号数字、宏表达式)
        r'\s*$'
    )

    parsed_lines = []
    for raw_line in raw_lines:
        stripped = raw_line.strip()
        if not stripped:
            # 保留空行，维持参考文件块间距
            if parsed_lines and parsed_lines[-1].get("type") != "blank":
                parsed_lines.append({"type": "blank"})
            continue
        if stripped.startswith("//") or stripped.startswith("/*"):
            continue

        m = line_pattern.match(raw_line)
        if not m:
            continue

        macro_name = m.group(3)
        indent = m.group(1)
        define_space = m.group(2)
        separator = m.group(4)
        ref_value = m.group(5).strip()
        value_paren = ref_value.startswith("(") and ref_value.endswith(")")

        # 拆解后缀 _数字（仅纯数字后缀，避免吃掉 _6500K）
        suffix_match = re.search(r'_(\d+)$', macro_name)
        if suffix_match:
            suffix = suffix_match.group(0)
            macro_base = macro_name[:suffix_match.start()]
        else:
            suffix = ""
            macro_base = macro_name

        # 识别色温数值和通道
        temp_key, channel_std = identify_from_macro(macro_base)

        parsed_lines.append({
            "type":         "define",
            "indent":       indent,
            "define_space": define_space,
            "macro_name":   macro_name,
            "macro_base":   macro_base,
            "suffix":       suffix,
            "separator":    separator,
            "ref_value":    ref_value,
            "value_paren":  value_paren,
            "temp_key":     temp_key,
            "channel_std":  channel_std,
        })

    define_count = sum(1 for p in parsed_lines if p.get("type") == "define")
    if define_count == 0:
        print("[ERROR] 参考文件中未找到有效的 #define 行")
        sys.exit(1)

    # 计算最大组号
    max_group = 1
    for pl in parsed_lines:
        if pl.get("type") == "define" and pl["suffix"]:
            num = int(pl["suffix"][1:])
            if num > max_group:
                max_group = num

    return parsed_lines, max_group


# ============================================================
#  第三部分：从宏名称识别色温数值和通道
# ============================================================

# 通道关键词 → 标准通道名
CHANNEL_KEYWORDS = [
    (["RedColor", "REDCOLOR", "RCOLOR", "Rcolor", "Red", "RED", "R"], "Red"),
    (["GreenColor", "GREENCOLOR", "GCOLOR", "Gcolor", "Green", "GREEN", "G"], "Green"),
    (["BlueColor", "BLUECOLOR", "BCOLOR", "Bcolor", "Blue", "BLUE", "B"], "Blue"),
]


def identify_from_macro(macro_base):
    """
    从宏基名中提取 (temp_key, channel_std)。
    支持多种命名风格：
      "Def9300k_RedColor"   -> ("9300", "Red")
      "DEF_F5000KRCOLOR"    -> ("5000", "Red")
      "DefWarm_GreenColor"  -> ("6500", "Green")
      "DEF_RED_COLOR_6500K" -> ("6500", "Red")
    """
    temp_key = None
    channel_std = None

    # 按 _ 分段，同时也直接在整个基名中搜索（无下划线时有用）
    parts = macro_base.split("_")

    # 找通道：在各段中做子串匹配，优先长关键词
    all_keywords = []
    for keywords, std_name in CHANNEL_KEYWORDS:
        for kw in keywords:
            all_keywords.append((kw, std_name))
    # 按长度降序，避免 "R" 误匹配到 "RCOLOR" 等
    all_keywords.sort(key=lambda x: -len(x[0]))

    for part in parts:
        for kw, std_name in all_keywords:
            # 单字母关键词必须整段精确匹配，避免 "R" 误匹配 "COLOR"
            if len(kw) == 1:
                if part.upper() == kw.upper():
                    channel_std = std_name
                    break
            elif kw in part:
                channel_std = std_name
                break
        if channel_std:
            break

    # 找色温（在各段及整体中匹配）
    for part in parts:
        tk = normalize_temp_key(part)
        if tk:
            temp_key = tk
            break

    if temp_key is None:
        tk = normalize_temp_key(macro_base)
        if tk:
            temp_key = tk

    return temp_key, channel_std


# ============================================================
#  第四部分：从 Excel 动态提取所有色温数据
# ============================================================

def _is_rgb_header(cell_str):
    """表头是否表示 R/G/B 数值列（排除 x/y/Y 色度列）。"""
    s = cell_str.upper().replace(" ", "")
    if "X/Y/Y" in s or "X/Y" in s:
        return False
    return ("R/G/B" in s) or ("RGB" in s) or ("RＧＢ" in s)


def _sheet_has_temp_keyword(ws, sheet_name):
    """sheet 名或前 10 行单元格是否含色温/白平衡。"""
    if "色温" in sheet_name or "白平衡" in sheet_name:
        return True, [{"row": 0, "col": 0, "text": f"[sheet_name]{sheet_name}"}]
    hits = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 10), values_only=True), 1):
        for col_idx, cell in enumerate(row, 1):
            if cell and isinstance(cell, str) and ("色温" in cell or "白平衡" in cell):
                hits.append({"row": row_idx, "col": col_idx, "text": str(cell)[:120]})
    return bool(hits), hits


def _extract_horizontal_layout(ws):
    """
    横向表头布局：
      第1行: 9300R/G/B值 | 9300色温x/y/Y | 7500色温R/G/B值 | ...
      第2行: R G B | x y Y | R G B | ...
      数据行/平均值行: 对应列填入 RGB
    返回 temp_key -> [(r,g,b), ...]；无法识别则返回 {}。
    """
    max_scan = min(ws.max_row or 1, 5)
    rgb_cols = []  # [(temp_key, r_col0, g_col0, b_col0)]  0-based

    for row in ws.iter_rows(min_row=1, max_row=max_scan, values_only=True):
        for col_idx, cell in enumerate(row):
            if cell is None or not isinstance(cell, str):
                continue
            cell_str = str(cell)
            if not _is_rgb_header(cell_str):
                continue
            tk = normalize_temp_key(cell_str)
            if not tk:
                continue
            # 合并单元格：表头在起始列，R/G/B 占其后三列
            rgb_cols.append((tk, col_idx, col_idx + 1, col_idx + 2))
        if rgb_cols:
            break

    if not rgb_cols:
        return {}, []

    result = {tk: [] for tk, *_ in rgb_cols}
    avg_rows = []
    normal_rows = []

    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True), 1):
        label = row[0] if row else None
        is_avg = isinstance(label, str) and ("平均" in label or "均值" in label)
        triples = {}
        ok = True
        for tk, r_i, g_i, b_i in rgb_cols:
            r_val = row[r_i] if r_i < len(row) else None
            g_val = row[g_i] if g_i < len(row) else None
            b_val = row[b_i] if b_i < len(row) else None
            if not (isinstance(r_val, (int, float)) and
                    isinstance(g_val, (int, float)) and
                    isinstance(b_val, (int, float))):
                ok = False
                break
            triples[tk] = (int(r_val), int(g_val), int(b_val))
        if not ok or not triples:
            continue
        (avg_rows if is_avg else normal_rows).append((row_idx, triples))

    # 优先用平均值行；没有则用各机台数据行
    chosen = avg_rows if avg_rows else normal_rows
    for _, triples in chosen:
        for tk, rgb in triples.items():
            result[tk].append(rgb)

    return result, [{"tk": tk, "cols": [r + 1, g + 1, b + 1]} for tk, r, g, b in rgb_cols]


def _extract_vertical_layout(ws):
    """
    纵向模式块布局（旧格式）：
      某行含"9300 冷色温"等切换模式，随后前三列为 R/G/B 的数据行。
    """
    result = {}
    current_temp_key = None

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
        mode_detected = False
        for cell in row:
            if cell is None:
                continue
            cell_str = str(cell)
            tk = None
            # 表头/模式行：含色温关键词，或本身就是色温标识
            if "色温" in cell_str or "白平衡" in cell_str:
                tk = normalize_temp_key(cell_str)
            elif normalize_temp_key(cell_str) and not isinstance(cell, (int, float)):
                # 允许 "9300R/G/B值" 这类不含"色温"字样的表头
                if _is_rgb_header(cell_str) or re.search(r'\d{4}', cell_str):
                    tk = normalize_temp_key(cell_str)
            if tk:
                current_temp_key = tk
                if tk not in result:
                    result[tk] = []
                mode_detected = True
                break
        if mode_detected or current_temp_key is None:
            continue

        r_val = row[0] if len(row) > 0 else None
        g_val = row[1] if len(row) > 1 else None
        b_val = row[2] if len(row) > 2 else None
        if not (isinstance(r_val, (int, float)) and
                isinstance(g_val, (int, float)) and
                isinstance(b_val, (int, float))):
            continue
        # 第4列若存在且非数字，仍接受（平均值行左侧可能是标签已不在col0）
        result[current_temp_key].append((int(r_val), int(g_val), int(b_val)))

    return result


def extract_all_data(excel_path):
    """
    从 Excel 动态识别所有色温模式，提取数据。

    支持两种布局：
      1) 横向表头：各色温 R/G/B 分列（如"白平衡数据"表）
      2) 纵向模式块：先出现色温标题行，再跟 R/G/B 数据行

    返回:
      {
        "9300":  [(r,g,b), ...],
        "7500":  [(r,g,b), ...],
        "6500":  [(r,g,b), ...],
        ...  (动态增加)
      }
    """
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    result = {}

    # 优先处理 sheet 名含「白平衡/色温」的表，避免「问题点」等误匹配
    def _sheet_priority(name):
        if "白平衡" in name or "色温" in name:
            return 0
        return 1

    ordered_sheets = sorted(wb.sheetnames, key=_sheet_priority)

    for sheet_name in ordered_sheets:
        ws = wb[sheet_name]
        found, _ = _sheet_has_temp_keyword(ws, sheet_name)
        if not found:
            continue

        # 先尝试横向布局
        horiz, _ = _extract_horizontal_layout(ws)
        if any(len(v) > 0 for v in horiz.values()):
            result = horiz
            break

        # 再回退纵向布局
        vert = _extract_vertical_layout(ws)
        if any(len(v) > 0 for v in vert.values()):
            result = vert
            break

    wb.close()
    return result


# ============================================================
#  第五部分：生成输出
# ============================================================

def build_output(rgb_data, parsed_lines, group_count):
    """
    按参考格式模板生成输出。

    rgb_data:  {"9300": [(r,g,b),...], "6500": [...], ...}
    parsed_lines: 参考格式每行的模板
    group_count:  数据的实际组数
    """
    channel_to_col = {"Red": 0, "Green": 1, "Blue": 2}

    def format_value(tpl, numeric_value):
        if tpl.get("value_paren"):
            return f"({numeric_value})"
        return str(numeric_value)

    def is_numeric_ref(ref_value):
        """参考值是否为可替换的数字（含可选括号）。"""
        s = str(ref_value).strip()
        if s.startswith("(") and s.endswith(")"):
            s = s[1:-1].strip()
        return bool(re.fullmatch(r'-?\d+', s))

    # 参考是否使用 _1/_2 组后缀（旧格式）；新格式色温写在宏名中则不追加后缀
    ref_uses_group_suffix = any(
        pl.get("type") == "define" and pl.get("suffix") for pl in parsed_lines
    )

    all_blocks = []

    for g in range(group_count):
        block_lines = []

        for tpl in parsed_lines:
            if tpl.get("type") == "blank":
                if block_lines and block_lines[-1] != "":
                    block_lines.append("")
                continue

            if group_count > 1 and (ref_uses_group_suffix or not tpl.get("temp_key")):
                macro_name = tpl["macro_base"] + f"_{g + 1}"
            elif group_count > 1 and ref_uses_group_suffix is False and not re.search(r'\d{4,5}', tpl["macro_base"]):
                # 旧 Cool/Normal/Warm 命名、无数字后缀时追加组号
                macro_name = tpl["macro_base"] + f"_{g + 1}"
            else:
                macro_name = tpl["macro_base"]

            ch = tpl["channel_std"]
            col_idx = channel_to_col.get(ch) if ch else None
            tk = tpl["temp_key"]
            excel_rows = rgb_data.get(tk, []) if tk else []
            if (col_idx is not None and g < len(excel_rows) and is_numeric_ref(tpl["ref_value"])):
                r_val, g_val, b_val = excel_rows[g]
                value = format_value(tpl, [r_val, g_val, b_val][col_idx])
            else:
                value = tpl["ref_value"]

            block_lines.append(
                f"{tpl['indent']}#define{tpl['define_space']}"
                f"{macro_name}{tpl['separator']}{value}"
            )

        while block_lines and block_lines[-1] == "":
            block_lines.pop()

        if block_lines:
            all_blocks.append("\n".join(block_lines))

    return "\n\n".join(all_blocks)


# ============================================================
#  第六部分：查找文件 & 主程序
# ============================================================

def find_excel_files(directory):
    extensions = (".xlsx", ".xlsm", ".xls")
    excel_files = []
    for f in os.listdir(directory):
        full_path = os.path.join(directory, f)
        if os.path.isfile(full_path) and f.lower().endswith(extensions) and not f.startswith("~$"):
            excel_files.append(full_path)
    return sorted(excel_files)


def main():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    ref_path = os.path.join(script_dir, "输出格式参考.txt")

    print(f"色温数据读取脚本")
    print(f"工作目录: {script_dir}")
    print(f"运行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()

    # ---- 解析参考格式 ----
    print(f"[1] 解析参考格式: {ref_path}")
    parsed_lines, group_count = parse_reference_file(ref_path)

    # 汇总参考格式中的色温
    temp_keys_seen = []
    for pl in parsed_lines:
        if pl.get("type") != "define":
            continue
        if pl["temp_key"] not in temp_keys_seen:
            temp_keys_seen.append(pl["temp_key"])

    print(f"    色温模式: {temp_keys_seen}")
    print(f"    参考组数: {group_count}")
    for pl in parsed_lines:
        if pl.get("type") != "define":
            continue
        print(f"    {pl['macro_name']:<40} temp={pl['temp_key']}, ch={pl['channel_std']}, group={pl['suffix'] or '无'}")
    print()

    # ---- 查找 Excel ----
    excel_files = find_excel_files(script_dir)
    if not excel_files:
        print("[ERROR] 当前目录下未找到任何 Excel 文件 (.xlsx/.xls)")
        sys.exit(1)

    print(f"[2] 找到 {len(excel_files)} 个 Excel 文件:")
    for f in excel_files:
        print(f"    - {os.path.basename(f)}")
    print()

    # ---- 逐文件处理 ----
    for filepath in excel_files:
        filename = os.path.basename(filepath)
        print(f"[3] 处理: {filename}")

        try:
            rgb_data = extract_all_data(filepath)

            total = sum(len(v) for v in rgb_data.values())
            if total == 0:
                print(f"    [WARN] 未找到色温数据")
                continue

            # 打印数据概况
            actual_groups = 0
            for tk in sorted(rgb_data.keys(), key=lambda x: int(x) if x.isdigit() else 99999):
                rows = rgb_data[tk]
                if rows:
                    print(f"    {tk}K: {len(rows)}组")
                    for i, (r, g, b) in enumerate(rows):
                        print(f"      第{i+1}组: R={r}, G={g}, B={b}")
                    if len(rows) > actual_groups:
                        actual_groups = len(rows)

            if actual_groups < 1:
                actual_groups = 1

            print(f"    实际组数: {actual_groups}, 参考组数: {group_count}")

            # 检查参考格式是否覆盖了 Excel 中的所有色温
            ref_temps = set(
                pl["temp_key"] for pl in parsed_lines
                if pl.get("type") == "define" and pl.get("temp_key")
            )
            excel_temps = set(rgb_data.keys())
            missing_in_ref = excel_temps - ref_temps
            if missing_in_ref:
                print(f"    [WARN] Excel 中有但参考格式中没有的色温: {missing_in_ref}")
                print(f"           请在 输出格式参考.txt 中添加对应的 #define 行")

            # 生成输出
            output_text = build_output(rgb_data, parsed_lines, actual_groups)

            # 输出文件
            base_name = os.path.splitext(filename)[0]
            output_filename = f"{base_name}_色温数据.txt"
            output_path = os.path.join(script_dir, output_filename)

            with open(output_path, "w", encoding="utf-8", newline="\n") as f:
                f.write(output_text)
                f.write("\n")

            print(f"    [OK] -> {output_filename}")
            print()

        except Exception as e:
            print(f"    [FAIL] {e}")
            import traceback
            traceback.print_exc()

    print("处理完成！")


if __name__ == "__main__":
    main()
