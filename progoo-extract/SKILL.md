---
name: "progoo-extract"
description: "从 Progoo 网页下载的原始 Excel 提取光谱数据（备注+中心波长+反射率），自动拆分为标准宽表格式。支持单文件或批量处理。"
---

# Progoo 光谱数据提取 (progoo-extract)

从 Progoo 网页下载的原始 `.xls` 文件中提取光谱数据，整理为第一列为备注、后续列为中心波长值（列标题）对应反射率的宽表格式。

## 软编码规则

本工具严格遵守以下规范（已沉淀至全局 CLAUDE.md）：

**核心铁律：禁止硬编码索引。** 列定位全部通过子字符串动态匹配完成。

> 例如 `wave_col = next((c for c in df.columns if '中心波长' in c), None)`

## 用法

```bash
# 批量处理当前目录下所有 "数据列表_*.xls*" 文件
python ~/.claude/skills/progoo-extract/extract_spectra.py

# 处理单个文件
python ~/.claude/skills/progoo-extract/extract_spectra.py --input "raw data/数据列表_XJL0032_20260701090419.xls"

# 指定输出目录
python ~/.claude/skills/progoo-extract/extract_spectra.py --input 文件.xls --output-dir ./提取结果

# 自定义输出文件后缀（默认 _extracted）
python ~/.claude/skills/progoo-extract/extract_spectra.py --suffix _光谱提取
```

## 输出

每个输入文件生成 `原文件名_extracted.xlsx`，格式为：

| 备注 | 199.65550000 | 201.61992800 | ... | 997.84314800 |
|:----:|:-----------:|:-----------:|:---:|:-----------:|
| 蒸馏水 | 1.047 | 1.026 | ... | 1.644 |
| 0.8ml | 1.053 | 1.045 | ... | 1.523 |
| ... | ... | ... | ... | ... |

- 列标题 = 中心波长数值（浮点数，保留原始精度）
- 第一列 = 备注
- 后续列 = 各波长的反射率

## 自动识别逻辑

| 项目 | 匹配方式 |
|:----|:---------|
| 备注列 | 列名包含 "备注" |
| 中心波长列 | 列名包含 "中心波长" |
| 反射率列 | 列名包含 "反射率" |
| 不同软件版本 | 列名匹配不受模板版本号影响 |
| 不同波段数 | 自动适应 109 / 405 等波段数 |

## 输出文件

- 生成 `.xlsx` 格式（非 `.xls`），兼容 Excel 2007+
- 保留备注内容作为光谱标识
- 空备注行自动跳过
- 反射率数量与波长数量不一致的行自动跳过并给出警告
