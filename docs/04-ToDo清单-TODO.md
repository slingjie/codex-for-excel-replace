# AvgFix 配置驱动公式改写工具｜ToDo 清单
> 版本：v1.0  
> 日期：2026-01-02  
> 使用方式：按优先级（P0/P1/P2）推进；每项可作为独立 issue。

---

## P0（必须完成，形成可用 MVP）
- [ ] 定义并冻结 Config Schema v1（options/targets/blocks/windows）
- [ ] 实现 YAML 加载与基础校验（version、blocks、selector、windows）
- [ ] 实现时间解析 `HH:MM`（允许 24:00 仅作 end）
- [ ] 实现粒度对齐策略 invalid_time_policy：error/floor/round
- [ ] 实现选区 blocks：
  - [ ] 列选择：优先列字母（CT/CV/...），可选支持表头中文别名
  - [ ] selector：date_ranges（主）+ row_ranges（快捷），可同时提供（AND）
  - [ ] 重叠优先级：同一(日期+列)命中多个 block，后者覆盖前者
- [ ] Excel 读取：openpyxl data_only=False
- [ ] 定位 sheet：targets.sheet_load
- [ ] 定位日期列：targets.date_col（固定 A）
- [ ] 定位目标列：按列字母定位（CT/CV/...）
- [ ] 15min 时间轴：固定模板（默认 B 列起 96 列）
- [ ] 窗口映射：windows → 15min slots → 列索引
- [ ] 列索引合并：连续区间 → range 字符串（多段逗号拼接）
- [ ] 计算 hours：slot_count * gran / 60
- [ ] 公式改写：
  - [ ] 仅改写“时间轴区间引用”的 AVERAGE(...)
  - [ ] 识别并替换小时乘数：当本单元格可确定唯一 `old_hours` 时，全局替换同字面值 `old_hours` → `new_hours`
- [ ] 缺失窗口处理 missing_cycle_policy：zero/keep_formula/mark_na
- [ ] 报告输出 CSV + JSON：逐行逐指标 action/ranges/hours/error/warn
- [ ] CLI 参数：--config --in --out --report-csv --report-json --dry-run
- [ ] 运行不覆盖原文件（默认输出 _auto）

---

## P1（强烈建议，提升可靠性）
- [ ] 配置 lint：检查规则覆盖范围（是否存在未覆盖日期）
- [ ] 配置 lint：检测重叠规则（同日期可能命中多条）并提示
- [ ] 窗口合法性：start=end 直接告警；映射为空 E501
- [ ] 公式健壮性：支持 `AVERAGE(…)/…*hours` 等变体的更稳健乘数定位（可选）
- [ ] 目标列缺失时的策略（fail-fast 或跳过），提供开关
- [ ] 支持 `--stop-at`：遇到“年平均负荷”等关键字停止
- [ ] 增加运行日志（INFO/WARN/ERROR）与统计摘要（成功/跳过/错误）
- [ ] 端到端回归脚本：随机抽样几天输出 ranges 对比

---

## P2（增强体验与可维护性）
- [ ] 模块化重构：config/excel_locator/window_mapper/formula_rewriter/reporter
- [ ] 单元测试覆盖：
  - [ ] 跨午夜拆分
  - [ ] 半小时窗口
  - [ ] 多段 ranges 拼接
  - [ ] 多处 *old_hours 替换
- [ ] 打包 exe（pyinstaller）
- [ ] 交互式生成配置（问答式 CLI）
- [ ] GUI（Tkinter）选择文件与配置并运行
- [ ] 支持更多函数/更多列（SUM/AVERAGEIFS 等）
- [ ] 公式 AST（提升解析准确性，降低正则误伤风险）

---

## 验收前检查清单（Release Checklist）
- [ ] dry-run 输出报告正确、无写文件
- [ ] 改写输出 Excel 打开无修复提示
- [ ] 抽样 10 行检查 ranges 与 hours 与配置一致
- [ ] 异常行/异常列在报告中可定位（含错误码）
- [ ] README 说明齐全（安装、运行、配置字段、常见错误）
