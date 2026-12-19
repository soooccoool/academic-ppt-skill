---
name: academic-presentation-skill
description: PPT 设计与制作 Skill：面向中文学术答辩、开题汇报、学术会议、理论与专业教学课件的 PPT 信息设计及可编辑 PPTX 生成。适用于新建 PPT、模板继承、已有 PPT 修改、版式设计审查与范例学习；支持 10 种原生版式、模板原页编辑、文字容量测量与渲染验收，输出可在 PowerPoint / WPS 继续编辑的 PPTX。
---
# academic-presentation-skill · 学术演示与教学课件设计 2.0.0

## 统一入口
目标：看标题知主题，看布局知关系，看条目知重点，看正文得知识与依据，听讲解进一步理解。以美观、清晰、信息厚度和场景适配为共同目标。所有设计判断以 `design/system.md` 为唯一规范；`design/scenarios.md` 只补充场景差异，`design/quality.md` 规定验收。`resources/registry.json` 是统一资源索引；`engine/main.py` 是本包可运行的基线生成与检查入口。不得把包内示例内容当成新任务的事实来源。

## 优先级
1. 用户明确要求、来源真实性、学科术语、研究阶段、授权与真实知识关系。重要内容不得擅删、捏造或移至备注以掩盖容量问题。
2. 指定模板、场景及投影可读性。用户指定原样继承时保留母版、原图、组件及原构图；局部调整需有容量或语义依据。用户禁止的样式仍须遵守。
3. 内容组织、分级分色、UI阅读路径、整体美感与视觉节奏。图形与文字都服务于信息及构图，避免重复强调。
4. 默认主题、示例参数和可选组件可调整，不得反过来支配内容。出现冲突时换版式、调空间或拆页，并说明必要取舍。

## 执行顺序
1. 判断用户要讨论/审查/正文/新建/继承/局部修改；只做授权范围。学术与教学场景读取 scenarios。核对完整有效来源、需求、场景、模板、参考图；未知非关键参数使用明确记录的默认值，不反复要求审批。
2. 按原文提取必保留内容、出处、研究状态或知识层级。优先使用有意义的条目标题 + 核心判断 + 完整解释/依据/例证（按需）。短项可短，长论述保留。建立统一 `deck-plan.json`，见 `engine/schema.json`。先写真实正文，严禁以占位语或只有关键词的提纲充当完成稿。
3. 识别各页主关系及局部关系、阅读顺序和信息容量；读取 registry 对应的真实参考图或原始页，选主构图与局部组件。主题规则全套锁定。同类教学知识可连续同版式；任务改变时改变构图。避免统一五区、每页三栏、固定导图、过量UI。模板模式先 scan、实际渲染查看全模板，记录原始页号和对象ID，然后原页编辑；无需原创重画。
4. 用真实正文试排代表性高密度页、关系/分类页及图文复合页；检查文字容量、比例、阅读路径。可使用基线引擎，也可按需使用当前环境的其他可靠原生PPTX工具扩展复杂设计；所有扩展仍遵守同一规范、计划及验收，不得为调用程序硬套现有布局。若引擎不支持的任务，明确采用扩展方法，不假称其自动完成。
5. 生成可编辑PPTX；图形关系使用节点边界与正交几何计算。教师/汇报者专用提示放备注，课堂投影默认无上一页下一页等控件，确需跳转优先使用已有标题或节点。局部修改以实际文件为基础，锁定未授权改动的页面与对象，不重做整套。
6. 运行可用技术检查、渲染最终文件，逐页查看，再看整套缩略图及参考范例。修复后重新渲染；核对必保留内容、实际页数、图形及可编辑性。仅把真实执行的检查写入交付说明。技术通过不等于审美或教学效果通过。

## 调用速查（从 Skill 根目录）
```bash
python engine/main.py scan resources/templates/demo-template.pptx -o /tmp/template-index.json
python engine/main.py build tests/fixtures/teaching.json -o /tmp/teaching.pptx
python engine/main.py build tests/fixtures/template.json -o /tmp/template.pptx
python engine/main.py review /tmp/teaching.pptx -d /tmp/teaching-review --plan tests/fixtures/teaching.json
python engine/main.py patch /tmp/teaching.pptx edits.json -o /tmp/revised.pptx
python tests/run.py --out /tmp/skill-regression
```
详见 README。引擎不自动从未读原文编造正文，也不自动裁剪重要信息。超容量返回错误，请重选构图或分配页数。模板基线支持同一源文件选页、重排、原对象文字编辑及局部位置调整；重复页、跨文件复杂合并及高级动画需另外实现并核验。最终文件路径应实际存在，禁止交付未核实链接。
