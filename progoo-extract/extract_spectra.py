"""
Progoo 原始 Excel 光谱数据提取工具

从 Progoo 网页下载的原始 Excel 文件中提取光谱数据：
- 自动动态匹配列名（备注、中心波长、反射率），禁止硬编码列号
- 输出格式：第一列 = 备注，后续每列 = 各波长的反射率，列标题 = 中心波长值
- 支持单个文件 (--input) 及批量扫描当前目录两种模式

用法:
  python extract_spectra.py                          # 批量处理当前目录下所有 "数据列表_*.xls*"
  python extract_spectra.py --input 文件.xls         # 处理单个文件
  python extract_spectra.py --input 文件.xls --output-dir ./提取结果
  python extract_spectra.py --input 文件.xls --suffix _extracted

依赖: pandas, openpyxl
"""
from pathlib import Path
import pandas as pd
import argparse
import sys


HEADER_PATTERNS = {
    "note": ["备注"],
    "wavelength": ["中心波长"],
    "reflectance": ["反射率"],
}


def parse_args():
    parser = argparse.ArgumentParser(description="从 Progoo 原始 Excel 提取光谱数据")
    parser.add_argument("--input", type=str, help="输入文件路径（单个 .xls 文件）")
    parser.add_argument("--output-dir", type=str, default=None, help="输出目录（默认与输入文件同目录）")
    parser.add_argument("--suffix", type=str, default="_extracted", help="输出文件后缀 (默认 _extracted)")
    return parser.parse_args()


def find_matching_col(columns, patterns):
    for col in columns:
        col_text = str(col).strip()
        if any(pattern in col_text for pattern in patterns):
            return col_text
    return None


def build_data_frame(raw_df):
    if raw_df.shape[0] < 2:
        raise ValueError("文件行数不足（至少需要 2 行表头）")

    for header_row in (0, 1):
        col_names = [str(v).strip() for v in raw_df.iloc[header_row, :].values]
        note_col = find_matching_col(col_names, HEADER_PATTERNS["note"])
        wave_col = find_matching_col(col_names, HEADER_PATTERNS["wavelength"])
        refl_col = find_matching_col(col_names, HEADER_PATTERNS["reflectance"])
        if note_col and wave_col and refl_col:
            data_df = raw_df.iloc[header_row + 1:].copy()
            data_df.columns = col_names
            return data_df, col_names

    fallback_col_names = [str(v).strip() for v in raw_df.iloc[1, :].values]
    raise KeyError("动态列名匹配失败。\n可用列名: " + str(fallback_col_names))


def extract_spectra(input_path, output_dir=None, suffix="_extracted"):
    """从单个 Progoo 原始 Excel 提取光谱数据并保存。

    软编码规则（禁止硬编码列号）：
      1. 通过子字符串匹配动态定位 备注 / 中心波长 / 反射率 列
      2. 先过滤空行，再安全解析逗号分隔字符串
    """
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"文件不存在: {input_path}")

    # --- 读取文件，跳过前 2 行表头 ---
    # row 0 = 大类标签（如 "设备参数"），row 1 = 子字段名（如 "备注"、"中心波长"）
    try:
        df = pd.read_excel(input_path, header=None, skiprows=0)
    except Exception as e:
        raise ValueError(f"无法读取文件 {input_path}: {e}")

    data_df, col_names = build_data_frame(df)

    # --- 动态选列（软编码核心） ---
    note_col = find_matching_col(data_df.columns, HEADER_PATTERNS["note"])

    # 中心波长：可能列名是 "中心波长" 或 "中心波长(原始)" 等
    wave_col = find_matching_col(data_df.columns, HEADER_PATTERNS["wavelength"])

    # 反射率：可能列名是 "反射率" 或 "反射率(原始)" 等
    refl_col = find_matching_col(data_df.columns, HEADER_PATTERNS["reflectance"])

    # 安全处理：未匹配到时打印可用列名供排查
    errors = []
    if note_col is None:
        errors.append(f"备注列：已匹配 '备注'\n  可用列名: {col_names}")
    if wave_col is None:
        errors.append(f"中心波长列：已匹配 '中心波长'\n  可用列名: {col_names}")
    if refl_col is None:
        errors.append(f"反射率列：已匹配 '反射率'\n  可用列名: {col_names}")
    if errors:
        raise KeyError("动态列名匹配失败。\n" + "\n".join(errors))

    # --- 过滤空行 ---
    valid = data_df[note_col].notna()
    valid_count = valid.sum()
    if valid_count == 0:
        raise ValueError(f"文件 {input_path.name} 中无有效数据（备注列均为空）")

    data_df = data_df[valid].copy()

    # --- 安全解析波长列 ---
    try:
        # 取第一行有效波长串，拆分为数值列表
        wave_str = str(data_df[wave_col].iloc[0])
        wavelength = [float(x) for x in wave_str.split(",") if x.strip()]
    except Exception as e:
        raise ValueError(f"解析中心波长列 '{wave_col}' 失败: {e}")

    n_bands = len(wavelength)

    # --- 逐行解析反射率 ---
    records = []
    notes = []
    for idx, row in data_df.iterrows():
        note_val = str(row[note_col]).strip()
        refl_str = str(row[refl_col])
        try:
            reflectance = [float(x) for x in refl_str.split(",") if x.strip()]
        except Exception as e:
            print(f"  [WARN] 行 {idx} (备注='{note_val}') 反射率解析失败，已跳过: {e}")
            continue

        if len(reflectance) != n_bands:
            print(f"  [WARN] 行 {idx} (备注='{note_val}') 反射率数量 {len(reflectance)} "
                  f"!= 波长数 {n_bands}，已跳过")
            continue

        records.append(reflectance)
        notes.append(note_val)

    if not records:
        raise ValueError(f"文件 {input_path.name} 中无有效反射率数据")

    # --- 构建输出 DataFrame ---
    # 列标题 = 中心波长值，保留必要精度，去掉尾部多余的 0
    col_headers = []
    for w in wavelength:
        # 去掉尾部多余的 0，但保留至少 3 位小数
        s = f"{w:.8f}".rstrip("0").rstrip(".")
        col_headers.append(s)
    out_df = pd.DataFrame(records, columns=col_headers)
    out_df.insert(0, note_col, notes)

    # --- 保存 ---
    out_filename = input_path.stem + suffix + ".xlsx"
    if output_dir:
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)
        out_path = output_dir / out_filename
    else:
        out_path = input_path.parent / out_filename

    out_df.to_excel(out_path, index=False)
    print(f"  [OK] {input_path.name} -> {out_path.name}  "
          f"({len(records)} 条光谱, {n_bands} 波段)")
    return out_path


def main():
    args = parse_args()

    if args.input:
        # 单文件模式
        files = [Path(args.input)]
    else:
        # 批量模式：扫描当前目录下所有 "数据列表_*.xls*"
        files = list(Path(".").glob("数据列表_*.xls*"))
        if not files:
            files = list(Path(".").glob("*数据列表_*.xls*"))
        if not files:
            print("当前目录下未找到 '数据列表_*.xls*' 文件。")
            print("提示: 在含有 Progoo 原始 Excel 的目录下运行，或使用 --input 指定文件。")
            sys.exit(1)

    # 过滤临时文件和已提取的文件
    files = [f for f in files if not f.name.startswith("~$") and not f.name.endswith("_extracted.xlsx")]

    print(f"共找到 {len(files)} 个文件待处理\n")
    success = 0
    for fpath in sorted(files):
        try:
            extract_spectra(fpath, output_dir=args.output_dir, suffix=args.suffix)
            success += 1
        except Exception as e:
            print(f"  [ERR] {fpath.name}: {e}")

    print(f"\n处理完成: {success}/{len(files)} 成功")


if __name__ == "__main__":
    main()
