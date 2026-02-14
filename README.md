# FPA 功能点评估 Skill

## 简介

FPA (Function Point Analysis) 工作量评估专家 Skill，用于阅读需求文档、系统功能文档或架构文档，通过 IFPUG 功能点分析法评估软件开发工作量，生成专业的 Excel 评估报告。

## 特性

✅ **下拉框选择** - 复杂度列支持下拉选择（低/中/高），功能类型列同样支持下拉选择  
✅ **公式联动** - 功能点值通过公式自动计算，修改复杂度后自动更新  
✅ **自动汇总** - 汇总区域使用 COUNTIF/SUMIF 公式自动统计  
✅ **参数表** - 隐藏的参数表存储功能点值对照表，便于维护  
✅ **数据验证** - 评分列限制 0-5 范围，防止无效输入  
✅ **颜色标识** - 黄色=可编辑，绿色=公式计算

## 目录结构

```
fpa-evaluator/
├── SKILL.md              # Skill 主文档（Claude Agent 使用指南）
├── README.md             # 本文件
└── scripts/
    ├── fpa_generator.py  # Excel 报告生成主脚本
    ├── fpa_helper.py     # 辅助计算工具
    └── fpa_config.json   # FPA 配置参数
```

## 依赖要求

- Python 3.6+
- openpyxl 库

安装依赖：
```bash
pip install openpyxl
```

## 快速使用

### 1. 作为 Claude Agent Skill 使用

将整个 `fpa-evaluator` 目录放置到 Claude Agent 的 skills 目录下，然后在对话中提及：
- "FPA 评估"
- "功能点分析"
- "工作量估算"

### 2. 直接调用脚本

```bash
python3 scripts/fpa_generator.py generate \
    --project_name "项目名称" \
    --system_boundary "系统边界描述" \
    --ilf_data '[{"name":"用户信息","description":"存储用户基本信息","det":25,"ret":3,"complexity":"中"}]' \
    --output_path "./fpa_report.xlsx"
```

### 3. 辅助工具

```bash
# 查看参考值
python3 scripts/fpa_helper.py reference

# 计算 ILF 复杂度
python3 scripts/fpa_helper.py calc_ilf --det 25 --ret 3

# 计算 EI 复杂度
python3 scripts/fpa_helper.py calc_ei --det 12 --ftr 2

# 分析已生成的报告
python3 scripts/fpa_helper.py analyze ./fpa_report.xlsx
```

## Excel 报告交互说明

### 可编辑区域（黄色背景）

以下单元格可以在 Excel 中直接编辑，编辑后公式会自动重新计算：

| 工作表 | 可编辑项 | 说明 |
|--------|----------|------|
| 功能点计数工作表 | 功能类型 | 下拉选择 ILF/EIF/EI/EO/EQ |
| 功能点计数工作表 | DET | 输入数据元素类型数量 |
| 功能点计数工作表 | RET/FTR | 输入记录/文件类型数量 |
| 功能点计数工作表 | 复杂度 | 下拉选择 低/中/高 |
| 调整因子评估表 | 评分 | 输入 0-5 的整数 |
| 工作量估算报告 | 项目名称 | 输入项目名称 |
| 工作量估算报告 | 生产率 | 输入 FP/人天 |

### 自动计算区域（绿色背景）

以下数值由公式自动计算，无需手动输入：

- 功能点值（根据功能类型和复杂度自动计算）
- 各类型功能点汇总统计
- 特性评分总和
- VAF（价值调整因子）
- AFP（调整后功能点数）
- 工作量估算（人天/人月/人年）

## 输出报告说明

生成的 Excel 文件包含四个工作表：

### Sheet 1: 参数表（隐藏）
- 功能点值对照表
- 复杂度选项列表
- 功能类型选项列表

### Sheet 2: 功能点计数工作表
- 详细列出所有识别的功能点（ILF/EIF/EI/EO/EQ）
- 包含 DET、RET/FTR、复杂度、功能点值
- 支持下拉选择和公式联动
- 按类型汇总统计

### Sheet 3: 调整因子评估表
- 14 个通用系统特性评分（0-5）
- VAF（价值调整因子）公式计算

### Sheet 4: 工作量估算报告
- 项目基本信息
- 系统边界描述
- 功能点计数汇总（UFP/VAF/AFP）
- 生产率参数及依据
- 工作量估算结果（人天/人月/人年）

## FPA 方法论参考

### 功能点类型

| 类型 | 简写 | 定义 |
|------|------|------|
| 内部逻辑文件 | ILF | 系统内部维护的数据存储 |
| 外部接口文件 | EIF | 系统引用的外部数据 |
| 外部输入 | EI | 输入数据到系统维护ILF |
| 外部输出 | EO | 输出数据含计算/派生 |
| 外部查询 | EQ | 输出数据不含计算 |

### 功能点值对照表

| 类型 | 低复杂度 | 中复杂度 | 高复杂度 |
|------|---------|---------|---------|
| ILF | 7 | 10 | 15 |
| EIF | 5 | 7 | 10 |
| EI | 3 | 4 | 6 |
| EO | 4 | 5 | 7 |
| EQ | 3 | 4 | 6 |

### 计算公式

```
VAF = 0.65 + 0.01 × Σ(14个特性评分)
AFP = UFP × VAF
工作量 = AFP ÷ 生产率
```

## 许可证

Internal Tool
