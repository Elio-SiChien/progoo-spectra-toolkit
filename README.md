# Progoo 光谱工具箱 (progoo-spectra-toolkit)

从 Progoo 高光谱仪器原始 Excel 文件中提取光谱数据并做去重清洗的两步式 Python 工具。

## 两步流程概览

```
原始 .xls 文件 (Progoo 网页下载)
     │
     ▼  Step 1: progoo-extract
     │  python progoo-extract/extract_spectra.py
     │
     ▼  *_extracted.xlsx
     │  (备注 + 各波长反射率宽表)
     │
     ▼  Step 2: progoo-clean
     │  python progoo-clean/clean_spectra.py
     │
     ▼  *_cleaned.xlsx
     (每组备注只保留 1 条形状最稳定的真实光谱)
```

## 环境要求

- Python 3.7+
- pandas, numpy, openpyxl

```bash
pip install pandas numpy openpyxl
```

---

## Step 1: 提取原始数据 (progoo-extract)

将 Progoo 网页下载的原始 `.xls` 文件解析为标准宽表格式。

**解析逻辑：**
- 自动通过列名匹配定位"备注"、"中心波长"、"反射率"三列
- "中心波长"列（逗号分隔的波长值）拆分为列标题
- "反射率"列（逗号分隔的反射率值）逐行拆分为数据行
- 过滤备注为空的无效行

**输出格式：** 第一列 = 备注，后续列 = 各中心波长对应的反射率

```bash
# 批量处理当前目录下所有 "数据列表_*.xls*" 文件
cd "原始数据目录/"
python /path/to/progoo-extract/extract_spectra.py

# 处理单个文件
python /path/to/progoo-extract/extract_spectra.py --input "数据列表_XJL0032_20260701090419.xls"

# 指定输出目录
python /path/to/progoo-extract/extract_spectra.py --input 文件.xls --output-dir ./提取结果
```

**自动识别逻辑：**

| 项目 | 匹配方式 |
|:----|:---------|
| 备注列 | 列名包含 "备注" |
| 中心波长列 | 列名包含 "中心波长" |
| 反射率列 | 列名包含 "反射率" |
| 不同波段数 | 自动适应 109 / 405 等 |

---

## Step 2: 去重清洗 (progoo-clean)

对已提取的宽表数据进行去重，同一备注值（同一液样）的多次测量只保留形状最接近中位数的那一条。

**清洗逻辑（光谱角 SAM）：**
1. 按备注列分组（同一备注值为一组）
2. 每组计算逐波段中位数光谱作为参考中心
3. 每条光谱与中位数计算光谱角 (Spectral Angle Mapper)
4. 保留 SAM 最小的那一条（形状最接近组内中心）
5. 仅 1 条的组直接保留

> 光谱角只关心光谱形状，不受整体亮度/幅度影响，比 RMSE 更有物理意义。

**输出格式：** 备注 + 选取行号 + 各波长反射率

| 备注 | 选取行号 | 199.6555 | 201.619928 | ... |
|:----:|:--------:|:--------:|:----------:|:---:|
| 蒸馏水 | 6 | 0.784 | 0.797 | ... |

"选取行号"为该条光谱在原始输入文件中的 Excel 行号，方便回溯验证。

```bash
# 批量处理当前目录下所有 *_extracted.xlsx 文件
cd "提取结果目录/"
python /path/to/progoo-clean/clean_spectra.py

# 处理单个文件
python /path/to/progoo-clean/clean_spectra.py --input "数据列表_XJL0032_extracted.xlsx"

# 指定输出目录
python /path/to/progoo-clean/clean_spectra.py --input 文件.xlsx --output-dir ./清洗结果
```

---

## 快速上手（示例）

仓库 `example/` 目录下提供了一个示例原始文件，可以一键体验完整流程：

```bash
cd example/
python ../progoo-extract/extract_spectra.py
python ../progoo-clean/clean_spectra.py
```

或在 Windows 下双击 `example/run_pipeline.bat`。

---

## 软编码规范

本项目的所有脚本遵循以下编码规范（详见 `CLAUDE.md`）：

- **禁止硬编码索引**：列定位全部通过子字符串动态匹配完成
- **安全解析**：逗号分隔的值串先过滤空行，使用异常处理防止崩溃

---

## 项目结构

```
progoo-spectra-toolkit/
├── README.md                      # 本文件
├── CLAUDE.md                      # 软编码及项目规范
├── progoo-extract/                 # Step 1: 光谱提取
│   ├── SKILL.md
│   └── extract_spectra.py
├── progoo-clean/                   # Step 2: 光谱清洗
│   ├── SKILL.md
│   └── clean_spectra.py
└── example/                        # 示例数据
    ├── raw/                        # 原始 .xls 文件
    │   └── 数据列表_SCU系列第三代-20光程_XJS0185_20260701090837.xls
    └── run_pipeline.bat            # 一键批处理脚本
```

## 许可

MIT
