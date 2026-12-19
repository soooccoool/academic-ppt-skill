# 更新记录

## 3.1.0（公开版）

- 视觉与设计体系升级：新增 `design/decision.md`（主题、构图、局部处理、表现素材四维决策）与 `resources/design-catalog.json` 候选检索；新增 `oriental` 主题与开放 / 细线 / 浅底等处理方式。
- 引擎新增：原句精确强调（`emphasis`，严格校验必须来自可见正文）、图文方向与多组图文 `gallery`、比较表与证据布局细化、候选检索脚本 `scripts/select_design.py`。
- 示例与资源全部重做为原创合成内容与自绘示意图；新增 GitHub Actions 回归工作流与贡献指南 / 来源声明。
- 跨平台：Windows 下无 `fc-match` 时自动映射系统中文字体（默认 Microsoft YaHei），`review` 可通过本机 PowerPoint COM 导出预览；测试脚本补齐 UTF-8 读写。
- `tests/run.py` 与 `tests/test_design.py` 均在 Windows 上实际构建、渲染并通过（Linux CI 仍走 LibreOffice + Poppler）。
- Skill 名称与仓库统一为 `academic-ppt-skill`。

## 2.0.0

- 首个公开纯净版：移除个人/第三方素材，自制 6 页模板、合成样例与回归测试；保留 10 种原生版式、模板原页继承、超容量报错与局部 patch。
