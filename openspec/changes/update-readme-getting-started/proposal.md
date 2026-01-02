# Proposal: update-readme-getting-started

## Why
当前 `README.md` 虽然已经包含 CLI/UI 的基本用法，但缺少更“从零开始”的启动步骤（如：创建虚拟环境、安装依赖的推荐方式、用仓库自带样例文件快速跑通的最短路径）。这会导致第一次使用的同学容易卡在环境准备与“我应该怎么跑起来验证”的环节。

## What Changes
- 为 `README.md` 增加清晰的“Getting Started / 启动项目”章节：
  - 环境准备：Python 版本、（可选）venv/conda
  - 安装依赖：最小依赖与 UI 可选依赖的安装方式
  - 快速跑通：基于仓库自带 `config.example.yaml` 与样例 `.xlsx` 的一键 Dry-run/Run 示例
  - 产物说明：输出文件命名、报告位置与如何验证
  - 常见问题：缺依赖、UI 需要 pandas、dry-run 不会生成 xlsx 等
- 不改动业务逻辑与代码实现；本变更仅涉及文档（必要时可补充一个 `requirements.txt` 的讨论，但本提案默认不新增文件，以保持最小改动）。

## Impact
- Affected code/docs:
  - `README.md`
- Affected specs:
  - 新增 `documentation` 能力的规格（在本 change 中以 delta 形式定义），用于固化“README 至少要包含哪些启动步骤”的要求。
- Compatibility:
  - 无破坏性影响；仅提升可用性与 onboarding 体验。

## Out of Scope
- 不在本 change 中引入打包（exe）、发布到 PyPI、CI 校验等流程。
- 不在本 change 中更改 `avgfix.py`/`ui_streamlit.py` 的行为。

