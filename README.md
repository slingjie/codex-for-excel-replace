# AvgFix

配置驱动的 Excel 公式改写工具：按用户选择的“列 + 纵向日期/行范围（blocks）”定位单元格，改写公式中的 `AVERAGE(...)` 引用范围，并同步更新时间长度（hours）常量。

---

## Features

- CLI + Streamlit UI（本机离线）
- 支持 YAML / CSV 导入 blocks，批量表格编辑后再运行
- blocks 覆盖规则：同一 `(date+col)` 命中多个 block 时，后者覆盖前者
- 仅改写“时间轴区间引用”的 `AVERAGE(...)`，避免误伤其它统计公式
- 小时数更新：同一单元格内识别到唯一 `old_hours` 时，全局统一替换同字面值常量
- 输出审计报告：`rewrite_summary.csv` + `rewrite_summary.json`（JSON 含 `meta.config_echo`）

---

## Project Assumptions (Current Template)

针对当前样例模板的默认假设（可在 YAML 的 `targets` 中调整部分项）：

- 目标 sheet：`负荷数据&测算`
- 日期列：A 列（`A2` 开始为每天一行）
- 15min 时间轴：从 `B1` 开始，共 `96` 列（覆盖 24h）
- 数据行终止：日期列出现 `年平均负荷`（可配置多个关键字）
- 不读取 `基本数据输入&测算结果` sheet（仅改写目标 sheet 的公式字符串）

---

## Requirements

- Python 3.x（使用 `python3` 运行）
- 依赖：`openpyxl`、`pyyaml`
- UI 依赖：`streamlit`、`pandas`

## Getting Started（启动项目）

下面给出“从零开始跑通”的最短步骤（离线运行，不会上传 Excel 到外网）。

### 1) 环境准备（推荐 venv）

```bash
python3 -m venv .venv
source .venv/bin/activate
python3 -V
```

### 2) 安装依赖

**仅 CLI（最小依赖）**

```bash
python3 -m pip install -U pip
python3 -m pip install openpyxl pyyaml
```

**CLI + UI（Streamlit，可选）**

```bash
python3 -m pip install -U pip
python3 -m pip install openpyxl pyyaml streamlit pandas
```

### 3) 用仓库自带样例文件跑通（CLI）

本仓库包含样例 Excel（你也可以替换为自己的文件）：

- `测试文件/安徽2025储能收益测算-按容-安徽省司尔特肥业股份有限公司_20009991018535_回填.xlsx`

Dry-run（不写 Excel，只出报告）：

```bash
python3 avgfix.py --config 配置文件/config.example.yaml --in "测试文件/安徽2025储能收益测算-按容-安徽省司尔特肥业股份有限公司_20009991018535_回填.xlsx" --dry-run
```

Run（生成新 Excel + 报告；默认输出 `*_auto.xlsx`）：

```bash
python3 avgfix.py --config 配置文件/config.example.yaml --in "测试文件/安徽2025储能收益测算-按容-安徽省司尔特肥业股份有限公司_20009991018535_回填.xlsx"
```

产物（默认）：
- `rewrite_summary.csv`
- `rewrite_summary.json`
- `*_auto.xlsx`（仅 Run 模式生成；dry-run 不生成）

---

## Quickstart (CLI)

1) 参考 `配置文件/config.example.yaml`（或用 UI 生成配置）

2) Dry-run（不写 Excel，只输出报告）：

`python3 avgfix.py --config 配置文件/config.example.yaml --in "你的文件.xlsx" --dry-run`

默认生成：
- `rewrite_summary.csv`
- `rewrite_summary.json`

3) 正式改写并输出新文件（默认 `*_auto.xlsx`）：

`python3 avgfix.py --config 配置文件/config.example.yaml --in "你的文件.xlsx"`

4) 自定义输出路径：

`python3 avgfix.py --config 配置文件/config.example.yaml --in "你的文件.xlsx" --out out.xlsx --report-csv reports/rewrite.csv --report-json reports/rewrite.json`

---

## Quickstart (UI / Streamlit)

启动 UI：

`streamlit run ui_streamlit.py`

使用流程：
- 选择 Excel（浏览器选择文件；文件内容只交给本机 Streamlit 进程处理）
- 导入配置：`blocks.csv` 或完整 `config.yaml`
- 在表格中批量编辑 blocks（列字母 + 中文表头同显）
- 下载导出的 `blocks.csv` / `config.generated.yaml`（用于留存复跑）
- 勾选“我已确认配置无误”后再点击 `Dry-run` / `Run`
- 下载：`out_auto.xlsx`、`rewrite_summary.csv`、`rewrite_summary.json`

---

## Blocks CSV Format (Recommended for Many Blocks)

文件：`配置文件/blocks.example.csv`

每行 = 一个 `block + col`：

`block_idx,block_name,col,date_ranges,row_ranges,windows`

- `date_ranges`：多个用 `;` 分隔；范围用 `~`（支持 `YYYY-MM-DD` 或 `MM-DD`）
  - 例：`01-01~01-31;02-01~02-28`
- `row_ranges`：多个用 `;` 分隔；范围用 `~`
  - 例：`2~32;40~60`
- `windows`：多个用 `;` 分隔；范围用 `~`
  - 例：`00:00~06:00;23:00~24:00`

覆盖顺序：
- `block_idx` 越大越靠后，后者覆盖前者。

---

## YAML Config (Schema v1)

顶层字段：

- `version`: 固定 `1`
- `options`: 全局选项（粒度、时间不对齐策略、终止关键字）
- `targets`: Excel 定位（sheet、时间轴起点/列数等）
- `missing_cycle_policy`: block 选中列但未提供该列 windows 时的策略
  - `keep_formula` / `zero` / `mark_na`
- `mark_na_text`: `mark_na` 写入文本
- `blocks`: 选择要改写的单元格 + 按列提供窗口

示例：`配置文件/config.example.yaml`

---

## Rewrite Rules (Core)

对被选中的单元格：

1) 识别公式中所有 `AVERAGE(...)`
2) 仅当其参数是“当前行的时间轴区间引用”（且落在时间轴范围内）时才改写 ranges
3) 小时数更新：
   - 若能识别到唯一 `old_hours`（如 `*7`），则把该单元格内所有同字面值 `7` 统一替换为新 `hours`
   - 若存在多个不同 `old_hours`：默认仅改 ranges，并给警告

---

## Outputs

### `rewrite_summary.csv`

每行对应一个单元格（row+col），包含：
- `block_idx/block_date_ranges/block_windows`（便于核对输入选区与输出改写）
- `action/ranges/hours/code/message`

### `rewrite_summary.json`

- `meta.stats`: 汇总统计
- `meta.config_echo`: 本次运行的配置原样回显
- `rows`: 逐单元格明细记录

---

## Troubleshooting

- UI 不显示 xlsx 下载按钮：
  - Dry-run 模式不会生成 xlsx；Run 模式会生成并提供下载。
- 导入 CSV 报 `row_range: 'nan'`：
  - 已在 UI 做了 NaN 清洗；请更新到最新代码并重启 UI。
- `ModuleNotFoundError: No module named ...`：
  - 说明缺依赖；优先按上面“仅 CLI / CLI+UI”方式安装依赖后再运行。
