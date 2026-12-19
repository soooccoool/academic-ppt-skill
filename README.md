# academic-ppt-skill
## 学术演示与教学课件设计 · V3.1.0

面向中文学术汇报、论文答辩、专业教学课件和知识演示的设计 Skill。兼顾信息容量、条目递进、可读性、美观和可编辑性。

- **信息结构**：完整上屏文稿、来源、解释与必要证据；标题和重点服务扫读。
- **视觉设计**：根据真实知识关系选择开放排版、分区、层级图、时间轴、图文展陈和对照。
- **统一主题**：现代学术、东方雅致、局部手绘、纪实编辑等按任务组合，保持色彩角色和字号层级。
- **执行机制**：设计候选检索、可编辑 PPTX 基线生成、模板选页及局部修改、内容和几何检查、实际渲染。
- **质量控制**：支持完整信息与原句强调检查，不能用自动技术检查替代人工审美、现场投影或学术准确性审查。

## 使用方式

在支持 Agent Skills 的环境中，按平台说明导入包含 SKILL.md 的整个目录。使用示例：

> 使用 academic-ppt-skill，根据所给材料生成中文学术汇报，保留核心论述及出处，按内容组织视觉层级，完成代表页及渲染验收。

该技能可和学科、研究方法、教学备课等专业技能协同；无需安装其他自定义技能即可阅读本项目的规则。实际生成遵守所在平台的演示制作规范。

## 本地快速开始

需要 Python 3.10+。Linux 使用 fontconfig（`fc-match`）测量已安装字体，默认中文字体为 Noto Sans CJK SC；Windows 无 fontconfig 时自动映射系统字体（默认 Microsoft YaHei）；也可在计划里显式指定本机可用字体。没有附带字体或外部图片。渲染在 Linux 上需要 LibreOffice/soffice 和 Poppler 的 pdftoppm，在 Windows 上自动调用本机 PowerPoint 导出预览。

```bash
python -m pip install -r engine/requirements.txt
python scripts/select_design.py --scene academic --relation argument --density high
python engine/main.py build tests/fixtures/academic.json -o demo.pptx
python engine/main.py review demo.pptx -d demo-review --plan tests/fixtures/academic.json
python tests/run.py --out /tmp/apd-standard --render
python tests/test_design.py --out /tmp/apd-design --render
```

Windows 用户可将 /tmp 路径换为可写目录；字体测量和缩略图渲染均可在 Windows 上直接运行。若环境缺少渲染工具，可以省略测试的 --render 参数执行结构检查，但不可声称已经进行视觉验收。

## 目录与示例

| 路径 | 内容 |
|---|---|
| SKILL.md | 技能入口与统一执行流程 |
| design/ | 系统、决策、场景与验收 |
| resources/design-catalog.json | 关系、密度与候选设计检索 |
| resources/references/ | 原创案例的知识结构说明、学术内容规范及公开延伸阅读 |
| resources/illustrations/ | 原创合成示意图 |
| scripts/ | 候选检索、示意图生成 |
| engine/ | 可运行的基线引擎与 JSON 计划格式 |
| tests/ | 原创模拟文稿、自动测试（模板由测试自动生成） |
| examples/ | 真实渲染的模拟示例预览 |

[高信息密度学术示例](examples/academic.png) · [教学课件示例](examples/teaching.png) · [局部视觉处理对比](examples/variants.png)

示例仅演示技术和结构，全部为虚构、合成内容，不能作为实证材料。艺术与手绘的复杂视觉处理需另行设计素材；当前基线没有自动完成所有艺术表达。表格当前为独立可编辑形状；需要原生 PowerPoint 表格时使用合适的制作工具。

## 隐私、素材与发布

本公开发行包只包含独立编写的规则、代码、合成计划和原创示意图、预览。专用机构模板、原始研究文件、真实人物影像和未经授权的第三方素材应由使用者在私有工作区处理，不得提交本公共目录。见 [CONTRIBUTING.md](CONTRIBUTING.md) 与 [NOTICE.md](NOTICE.md)。

## 许可

项目默认采用 [MIT License](LICENSE)，适用于本项目有权授权的原创代码、文档和原创示例。不包含依赖库、第三方材料、机构标识或用户导入的资料的许可。发布人应在首次公开发布前核对版权归属、署名及所选许可，并保留原许可声明。
