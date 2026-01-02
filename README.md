# AvgFix（配置驱动 Excel 公式改写）

AvgFix 是一个离线 CLI 工具（Python），用于按用户配置批量改写 Excel 中指定单元格公式里的：

1. `AVERAGE(...)` 引用范围（按时间窗口映射到 15min 时间轴列）
2. 与该范围对应的“小时数/时长”常量（例如 `*7`）

本项目当前针对样例模板的核心假设：
- 目标 sheet：`负荷数据&测算`
- 日期列：A 列（`A2` 开始为每天一行）
- 15min 时间轴：从 `B1` 开始，共 `96` 列（覆盖 24h）
- 数据行终止：遇到 `年平均负荷`（可配置关键字）
- 不读取 `基本数据输入&测算结果` sheet（仅改写目标 sheet 的公式字符串）

---

## 环境要求

- Python 3.x（本仓库用 `python3` 运行）
- 依赖：`openpyxl`、`pyyaml`

如果你本机缺依赖，可用（可选）：
- `python3 -m pip install openpyxl pyyaml`

---

## 快速开始

1) 准备配置（可参考 `config.example.yaml`）

2) dry-run（不写 Excel，只输出报告）：

`python3 avgfix.py --config config.example.yaml --in "你的文件.xlsx" --dry-run`

默认生成：
- `rewrite_summary.csv`
- `rewrite_summary.json`

3) 正式改写并输出新文件（默认 `*_auto.xlsx`）：

`python3 avgfix.py --config config.example.yaml --in "你的文件.xlsx"`

4) 自定义输出路径：

`python3 avgfix.py --config config.example.yaml --in "你的文件.xlsx" --out out.xlsx --report-csv reports/rewrite.csv --report-json reports/rewrite.json`

---

## 配置说明（YAML Schema v1）

### 顶层字段

- `version`: 固定 `1`
- `options`: 全局选项
- `targets`: Excel 结构假设/定位
- `missing_cycle_policy`: 当 block 选中列但未提供该列窗口时的策略
  - `keep_formula`：不改该格
  - `zero`：写入 `0`
  - `mark_na`：写入 `mark_na_text`
- `mark_na_text`: 缺失标记文本（默认 `无数据/数据缺失`）
- `blocks`: **核心**，用来“选择要改哪些单元格”，并为这些单元格提供“按列窗口”

### blocks（按“列 + 纵向范围”选中单元格）

每个 block 结构：

- `name`: block 名称（用于报告）
- `columns`: 选中的列（优先用列字母：`CT/CV/CX/CZ/DC/...`；也可扩展支持表头中文别名）
- `selector`: 纵向范围（可同时提供，AND 生效）
  - `date_ranges`: 以日期范围选行（推荐）
    - 支持 `YYYY-MM-DD` 或 `MM-DD`
    - 例如：`["01-01","01-31"]`
  - `row_ranges`: 以行号范围选行（快捷方式）
    - 例如：`[2,32]` 或 `"2~32"`
- `windows`: **按列分别提供窗口**（你选了 B 方案）
  - 例如 `CT: [["00:00","06:00"],["23:00","24:00"]]`

重叠覆盖规则（已确认）：
- 同一 `(date + col)` 命中多个 block：按 `blocks` 顺序，**后者覆盖前者**

示例见 `config.example.yaml`。

---

## 时间窗口与 ranges/hours 计算

- 粒度：`options.time_granularity_minutes`（默认 15）
- 窗口格式：`["HH:MM","HH:MM"]`，允许 `24:00` 仅作为结束时间
- 跨午夜支持：如 `["23:00","02:00"]` 会拆为两段
- `ranges`：把命中的 15min 列索引合并为连续区间，多段用逗号拼接
- `hours`：`slot_count * gran / 60`（可能为小数，例如 `5.5`）

---

## 公式改写规则（重要）

对每个被选中的单元格：

1) 识别公式中所有 `AVERAGE(...)`
2) 仅当 `AVERAGE(...)` 的参数是“当前行的时间轴区间引用”（例如 `B6:Y6,CP6:CS6` 且列落在时间轴范围内）时才改写 ranges
3) 小时数替换（按你需求的“同字面值全局统一”）：
   - 若能从目标 `AVERAGE(...)` 识别到唯一的 `old_hours`（如 `*7`），则把该单元格公式内所有同字面值 `7` 统一替换为新 `hours`
   - 若存在多个不同 `old_hours`，为避免误伤：默认只改 ranges，并在报告给警告

---

## 报告输出

### CSV（`rewrite_summary.csv`）

每行对应一个单元格（row+col）：
- `row`, `date`, `col`
- `block`, `block_idx`
- `block_date_ranges`, `block_row_ranges`, `block_windows`（便于对比输入选区/窗口）
- `action`: `rewritten/skip/missing->*/error`
- `ranges`, `hours`
- `code`, `message`

### JSON（`rewrite_summary.json`）

- `meta.stats`: 汇总统计
- `meta.config_echo`: 本次运行的配置原样回显（便于对照）
- `rows`: 逐单元格的明细记录

---

## 常见用法建议

- 先用 `--dry-run` 看报告里：
  - block 是否命中到你预期的日期段/行号
  - `ranges/hours` 是否符合窗口定义
  - `action` 是否为 `rewritten`
- 确认无误后再不加 `--dry-run` 输出 `*_auto.xlsx`

---

## 已知限制 / 注意事项

- 目前默认按模板假设：时间轴从 `B` 开始 96 列；若你的模板不同，需要调整 `targets.time_col_start/time_col_count`
- 目前仅对“时间轴范围内的 AVERAGE 参数”做安全改写；其它 AVERAGE（如统计列）不会动
- 复杂公式场景（例如多个不同口径的 hours 常量混用）会触发“仅改 ranges，给警告”的保护策略

