"""
Progoo 光谱数据清洗工具：对已提取的宽表光谱数据去重，每组只保留 1 条。

清洗逻辑：
1. 按备注列分组，同一备注值为一组
2. 每组计算中位数光谱（逐波段 median）作为参考中心
3. 每条光谱与中位数算光谱角（Spectral Angle Mapper, SAM）
4. 选 SAM 最小的那条保留（形状最接近组内中心）
5. 仅 1 条的组直接保留

输出格式：备注 + 选取行号（标注在原文件中的索引）+ 各波长反射率

用法:
  python clean_spectra.py                              # 批量处理当前目录下所有 *_extracted.xlsx
  python clean_spectra.py --input 文件.xlsx             # 处理单个文件
  python clean_spectra.py --suffix _cleaned             # 自定义输出后缀（默认 _cleaned）

依赖: pandas, numpy, openpyxl
"""
from pathlib import Path
import pandas as pd
import numpy as np
import argparse
import sys


def parse_args():
    parser = argparse.ArgumentParser(description="光谱数据去重清洗（按备注分组，取 SAM 最接近中位数的一条）")
    parser.add_argument("--input", type=str, help="输入文件路径（单个 .xlsx 文件）")
    parser.add_argument("--output-dir", type=str, default=None, help="输出目录（默认与输入文件同目录）")
    parser.add_argument("--suffix", type=str, default="_cleaned", help="输出文件后缀 (默认 _cleaned)")
    return parser.parse_args()


def spectral_angle(a, b):
    """计算两条光谱间的光谱角（弧度）。SAM = arccos( dot(a,b) / (|a| * |b|) )"""
    dot = np.dot(a, b)
    norm = np.linalg.norm(a) * np.linalg.norm(b)
    cos_angle = np.clip(dot / norm, -1.0, 1.0)
    return np.arccos(cos_angle)


def clean_file(input_path, output_dir=None, suffix="_cleaned"):
    """对单个光谱文件做去重清洗。"""
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"文件不存在: {input_path}")

    # 读取
    df = pd.read_excel(input_path)
    note_col = df.columns[0]          # 第一列 = 备注
    wave_cols = df.columns[1:]         # 后续列 = 波长
    notes = df[note_col].values
    spectra = df[wave_cols].values

    # 按备注分组处理
    unique_notes = np.unique(notes)
    result_rows = []

    for note in unique_notes:
        mask = notes == note
        sub = spectra[mask]
        orig_indices = np.where(mask)[0]   # 在原文件中的行索引

        if len(sub) == 1:
            # 仅 1 条，直接保留
            best_idx = 0
        else:
            # SAM 最佳选取
            median_spec = np.median(sub, axis=0)
            sam_vals = [spectral_angle(median_spec, sub[i]) for i in range(len(sub))]
            best_idx = int(np.argmin(sam_vals))

        chosen_orig_idx = orig_indices[best_idx]
        chosen_spec = sub[best_idx]

        result_rows.append({
            note_col: note,
            "选取行号": chosen_orig_idx + 2,   # +2: pandas 0-index + 1行表头 + 1(Excel 1-based)
            **dict(zip(wave_cols, chosen_spec)),
        })

    # 构建输出
    out_df = pd.DataFrame(result_rows)
    # 排序：按备注（自然排序）
    out_df = out_df.sort_values(by=note_col).reset_index(drop=True)

    # 保存
    out_filename = input_path.stem + suffix + ".xlsx"
    if output_dir:
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)
        out_path = output_dir / out_filename
    else:
        out_path = input_path.parent / out_filename

    out_df.to_excel(out_path, index=False)
    print(f"  [OK] {input_path.name} -> {out_path.name}  "
          f"({len(out_df)} 条光谱, {len(wave_cols)} 波段)")

    return out_path


def main():
    args = parse_args()

    if args.input:
        files = [Path(args.input)]
    else:
        # 批量模式：扫描当前目录下所有 *_extracted.xlsx
        files = list(Path(".").glob("*_extracted.xlsx"))
        if not files:
            print("当前目录下未找到 '*_extracted.xlsx' 文件。")
            print("提示: 在含有已提取光谱数据的目录下运行，或使用 --input 指定文件。")
            sys.exit(1)

    # 过滤临时文件和已清洗的输出
    s = args.suffix
    files = [f for f in files if not f.name.startswith("~$") and not f.name.endswith(s + ".xlsx")]

    print(f"共找到 {len(files)} 个文件待处理\n")
    success = 0
    for fpath in sorted(files):
        try:
            clean_file(fpath, output_dir=args.output_dir, suffix=args.suffix)
            success += 1
        except Exception as e:
            print(f"  [ERR] {fpath.name}: {e}")

    print(f"\n处理完成: {success}/{len(files)} 成功")


if __name__ == "__main__":
    main()
