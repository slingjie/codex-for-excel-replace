# AvgFix 配置驱动公式改写工具｜需求文档（PRD）
> 版本：v1.0（可实施）  
> 日期：2026-01-02  
> 决策：**配置驱动**（不读取基础 sheet），**DC 手动窗口**；**用户按“列+纵向日期/行范围”选择要改写的单元格（blocks）**。

---

## 1. 背景
「负荷数据&测算」sheet 中 CT/CV/CX/CZ/DC 等指标列公式包含 `AVERAGE(...)`，其引用范围需要随着日期段和时段策略变化而改变。人工调整公式引用费时易错，且难以在多客户/多省份模板之间复用。

---

## 2. 目标（Goals）
- **自动化改写**：按配置批量改写指定列的 AVERAGE 引用范围与对应小时乘数。
- **适配复杂规则**：支持同月不同日期不同策略；支持半小时等 15min 对齐窗口；支持跨午夜窗口。
- **可审计**：输出逐行逐列报告（命中规则、窗口、时长、范围、结果、错误码）。
- **安全可靠**：失败不破坏原文件；对无法改写的单元格安全跳过并记录。

---

## 3. 非目标（Non-Goals）
- 不从基础 sheet 推导策略（完全以用户输入窗口为准）
- 不做收益优化与策略推荐
- 不改变 Excel 的其它计算逻辑与结构（仅改写必要部分）

---

## 4. 用户与场景
- **用户**：新能源收益测算工程师 / 项目经理
- **场景**：
  - 省份电价政策变化：修改配置日期段与窗口后再次运行
  - 同月分段：如 7/1-7/14 与 7/15-7/31 两套策略
  - 有/无 23 点补电：通过 CT 是否包含 `23:00-24:00` 控制

---

## 5. 产品形态
- MVP：**命令行（CLI）工具**
- 输入：Excel + YAML
- 输出：改写后的 Excel + CSV 报告
- 支持 `--dry-run`（仅生成报告）

---

## 6. 功能需求（Functional Requirements）

### FR-01 配置加载与校验
- 读取 YAML（UTF-8）
- 校验：
  - version=1
  - blocks 非空
  - block.selector 合法（date_ranges / row_ranges）
  - date_ranges 支持 `YYYY-MM-DD` 或 `MM-DD`
  - 时间格式 `HH:MM`，允许 `24:00` 仅作为结束时间
  - 时间粒度对齐（默认 15min）按策略处理：error/floor/round
- 输出：校验失败给出错误码与说明，不执行改写

### FR-02 选区 blocks（列 + 日期/行范围 → 单元格集合）
用户通过 `blocks` 选择要改写的单元格：
- block 由 `columns + selector + windows` 组成
  - `columns`：用户选择要改写的列（优先用列字母，如 CT/CV/...；可选支持表头中文别名）
  - `selector`：纵向范围（`date_ranges` 为主，`row_ranges` 为快捷方式；可同时提供）
  - `windows`：按列分别提供时间窗口（同一日期段内 CT/CV/... 可不同）
- 命中规则：
  - `(row, date, col)` 命中 block：满足 selector 且 col 在 columns 内
  - 同一 `(date + col)` 命中多个 block：按 blocks 顺序，**后者覆盖前者**
- 未命中任何 block：该单元格记录 `E401`（默认不改写）

### FR-03 窗口映射（time windows → Excel ranges）
- 将窗口映射为 15min slot 列索引集合
- 支持：
  - 多段窗口（逗号拼接）
  - 半小时（00:30-05:30）等 15min 对齐
  - 跨午夜（23:00-02:00）
- 输出：
  - `ranges`：Excel 引用字符串（如 `B2:Y2,CP2:CS2`）
  - `hours`：窗口总小时数（可小数）

### FR-04 目标列定位
- 优先按列字母定位（CT/CV/CX/CZ/DC 等）
- 可选支持表头中文别名 → 列字母的映射（当用户用中文选择列时）
- 必须能定位日期列（固定 A）与目标 sheet（默认「负荷数据&测算」）
- 若 block 选中列但列不存在：记录 `E204`（不中断其它列）

### FR-05 公式改写（核心）
对目标列单元格：
1) 识别公式中所有 `AVERAGE(...)`
2) 仅对参数为“当前行时间轴区间引用”的 AVERAGE 做替换：`AVERAGE(old_ranges)` → `AVERAGE(new_ranges)`
3) 若能识别到该处 `AVERAGE(...)*old_hours`，记录 `old_hours`；当本单元格可确定唯一 `old_hours` 时，将公式内所有同字面值的 `old_hours` 统一替换为 `new_hours`
3) 若未识别乘数：仅替换 AVERAGE 参数并记录警告 `E603`
4) 单元格非公式/无 AVERAGE：跳过并记录 `E601/E602`

### FR-06 缺失窗口处理（例如无 CX/CZ）
当 block 选中列但未配置该列窗口：
- `missing_cycle_policy=zero`：该单元格写 `0`
- `missing_cycle_policy=keep_formula`：不改单元格
- `missing_cycle_policy=mark_na`：写入 `无数据/数据缺失`

### FR-07 报告输出
- 输出 CSV + JSON，至少包含：
  - row, date, block
  - 每个指标的 action（rewritten/skip/missing->policy/error）
  - ranges、hours
  - error/warn code 与 message

---

## 7. 业务口径说明（关键决策）

### 7.1 23 点补电算进第一次充电
在配置驱动方案中，**由配置表达**：
- 需要补电：`windows.CT` 包含 `["23:00","24:00"]`
- 不需要补电：不包含该段  
工具不推导“第几次”，避免跨模板/跨省份口径误判。

### 7.2 DC（尖电价比例）手动窗口
- 每条规则可为 `windows.DC` 提供任意窗口
- 工具只按 DC 窗口映射改写公式，不与 CV 取交集、不读取电价表

---

## 8. 非功能需求（NFR）
- NFR-01：离线运行，不依赖网络
- NFR-02：默认不覆盖源文件
- NFR-03：运行稳定，对异常行不影响其它行处理
- NFR-04：可解释与可审计（报告完整、错误码明确）
- NFR-05：兼容 Excel 公式（不产生修复弹窗为目标）

---

## 9. 错误码（v1）
- E001 配置文件不存在/无法读取
- E002 YAML 解析失败
- E003 配置字段缺失/非法
- E101 时间格式不合法
- E102 时间未对齐粒度且 policy=error
- E201 目标工作表不存在
- E203 找不到日期列
- E204 找不到目标列
- E301 日期解析失败
- E401 日期未匹配任何规则
- E501 窗口映射为空
- E601 单元格不是公式
- E602 公式中无 AVERAGE
- E603 未找到 AVERAGE 后小时乘数（仅改范围）

---

## 10. 验收用例（Acceptance Tests）
1) 全年单规则：抽样 3 天验证 CT/CV/DC AVERAGE ranges 与 hours 正确
2) 半小时窗口：00:30-05:30 映射与 hours=5.0
3) 多段 CT：00:00-06:00 + 23:00-24:00 → hours=7.0 且 ranges 多段
4) 同月分段：7/1-7/14 与 7/15-7/31 命中不同 rule
5) 跨午夜：23:00-02:00 拆分为两段 ranges
6) 缺失 CX/CZ：按 missing_cycle_policy 生效，并在报告中可追溯
7) 公式无 AVERAGE：跳过并记录 E602，不影响其它单元格
8) 不对齐时间：00:10-01:10 在 policy=error 下报 E102
9) 找不到 DC 列：规则含 DC 窗口但表头缺失 → E204
10) dry-run：不生成 output xlsx，仅输出报告

---

## 11. 交付物
- `avgfix.py`（或模块化包）
- `README.md`（使用方式、配置说明、常见问题）
- `rewrite_summary.csv`（运行产出）
