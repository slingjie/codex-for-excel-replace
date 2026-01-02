# Project Context

## Purpose
本项目是 `AvgFix`：一个**离线**的 Excel 公式改写工具，用于按用户配置批量改写指定单元格公式中的：
- `AVERAGE(...)` 引用范围（按时间窗口映射到 15min 时间轴列）
- 与该范围对应的“小时数/时长”乘数（如 `*7` → `*5.5`）

核心目标：
- 用配置（YAML/CSV）表达“哪些列 + 哪些日期/行”需要改写、每列对应的时间窗口
- **最小侵入**地改写公式字符串（只改写可安全识别的 `AVERAGE(...)` 与小时乘数）
- 输出可审计报告（CSV+JSON），并默认不覆盖原始 Excel

## Tech Stack
- 语言：Python 3.9+（仓库当前环境为 3.9.6）
- Excel：`openpyxl`（读取/写入 `.xlsx`，`data_only=False` 以保留公式）
- 配置：`PyYAML`（YAML Schema v1）
- CLI：`argparse`（入口在 `avgfix.py`）
- 可选 UI：`Streamlit`（入口在 `ui_streamlit.py`）
- 可选依赖：`pandas`（仅用于 Streamlit 里的 CSV 表格编辑/预览）

## Project Conventions

### Code Style
- 以**可读性优先**：函数/类型名清晰，避免过度抽象；当前主实现以单文件为主（`avgfix.py`），保持结构清楚即可。
- 使用类型标注与 `dataclasses`（如 `Config/Block/TimeWindow`），尽量让配置与中间数据结构显式可读。
- 重要规则使用“错误码 + 可读中文消息”反馈（见 `avgfix.py` 的 `ERROR_MESSAGES` 与 `ConfigError`）。
- I/O 编码约定：
  - CSV 默认用 `utf-8-sig`，便于 Excel 直接打开不乱码。
  - JSON 用 `utf-8`，`ensure_ascii=False` 以保留中文。

### Architecture Patterns
当前采用**配置驱动的流水线**：
1) 读取/校验配置（Schema v1）
2) 打开 Excel（仅处理目标 sheet）
3) 遍历数据行（从 `data_start_row` 开始；遇到关键字/空行可终止）
4) 对每个 `(row, col)` 选择命中 block（同一 `date+col` 多命中时“后者覆盖前者”）
5) 将窗口映射为 15min 列索引 → 合并为 Excel ranges（如 `B6:Y6,CP6:CS6`）并计算 `hours`
6) 对目标单元格公式进行**安全改写**：
   - 仅改写“可确认是时间轴范围引用”的 `AVERAGE(...)` 参数
   - 小时乘数替换遵循“尽量避免误伤”的策略（见下方约束）
7) 输出报告（CSV+JSON）；非 dry-run 时输出新 Excel（默认 `*_auto.xlsx`）

主要入口与文件：
- `avgfix.py`：核心逻辑（配置解析、窗口映射、公式改写、报告输出、CLI）
- `ui_streamlit.py`：本地 Streamlit UI（导入/编辑 blocks，生成配置并调用 `avgfix.run`）
- `config.example.yaml`：配置示例

### Testing Strategy
- 当前仓库暂无自动化测试目录；主要依赖：
  - `python3 avgfix.py --dry-run ...` 生成报告做人工核对
  - 以样例 Excel 抽样验证 ranges/hours 与打开 Excel 无“修复提示”
- 若后续引入测试：优先为纯逻辑模块补最小单元测试（时间解析/跨午夜拆分、slot→ranges、公式改写），再做端到端用例。

### Git Workflow
- 当前仓库以 `main` 为主分支（提交历史较短）。
- 约定：一次提交只做一类改动（例如“窗口映射修正/公式改写规则调整/报告字段变更”）。
- 与 OpenSpec 的关系：
  - **新增能力/破坏性变更/架构调整**：先在 `openspec/changes/` 创建 change proposal 并通过校验，再开始实现。
  - 小型 bugfix / 文档修订：可直接改代码与文档。

## Domain Context
业务背景：新能源/储能收益测算 Excel 模板中，`负荷数据&测算` sheet 的若干指标列（常见如 `CT/CV/CX/CZ/DC`）包含 `AVERAGE(...)`，其取值范围随日期段与时段策略变化，需要批量更新。

模板核心假设（可由配置覆盖的部分以 `targets/options` 为准）：
- 目标 sheet：默认 `负荷数据&测算`
- 日期列：默认 `A` 列，每天一行（从 `data_start_row` 开始）
- 15min 时间轴：默认从 `B1` 开始，共 96 列覆盖 24h（15min 粒度）
- 数据终止：常见关键字 `年平均负荷`（支持配置多个 stop 关键字）

配置表达方式（Schema v1）：
- 用 `blocks` 选择“要改哪些单元格”：按列（优先列字母）+ 纵向范围（`date_ranges` 为主，`row_ranges` 可选）
- 每个 block 内按列分别提供 `windows`（支持多段、跨午夜、`24:00` 仅作结束时间）

## Important Constraints
- **离线/隐私**：工具应在本机离线运行；不得上传 Excel 内容到外部服务（Streamlit UI 也仅在本机进程处理）。
- **不覆盖源文件**：默认输出新文件 `*_auto.xlsx`。
- **最小侵入 & 可逆性**：只改写必要片段（`AVERAGE(...)` 范围与对应时长乘数）；其余公式结构保持不变。
- **安全失败**：遇到无法解析/无法安全改写的情况，默认不强行修改单元格，并在报告中记录原因/错误码。
- **兼容性**：输出 Excel 打开时尽量避免触发“修复”提示；报告字段可追加但尽量保持向后兼容。

## External Dependencies
- Python 依赖（运行时）：
  - `openpyxl`
  - `pyyaml`
- 可选（仅 UI/体验相关）：
  - `streamlit`
  - `pandas`
- 外部服务：无（按设计不依赖网络与第三方 API）
