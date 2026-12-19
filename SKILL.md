---
name: academic-ppt-skill
description: 设计、制作、修订和审查中文学术答辩、会议/工作汇报、专业教学课件与知识演示PPT。保留完整论据、学术信息、学生可记笔记的层次；根据内容关系选择UI分区、图解、编辑排版、现代/东方/手绘表达，允许统一主题下组合；支持指定模板、原页修改、可编辑PPTX及真实渲染验收。
---
# 学术演示与教学课件设计 3.1（公开版）

## 优先级与路由
用户明确要求、真实来源与完整知识 > 指定模板、场景与投影可读性 > 内容关系、UI阅读顺序、构图美感与全套节奏 > 示例/默认参数。用户仅请求分析、文稿或局部修订时止于授权范围。不要用新风格覆盖既定决定。若任务同时使用开题、音乐学汇报或备课技能，由专门技能确定研究论证/课程内容，本技能负责跨场景视觉设计；实际制作遵守当前环境的演示制作技能及其要求；无专门技能时可用本包独立流程。公开发行版只内置原创、合成演示材料。不得将私人文稿、照片、学校或企业专用模板写回共享技能、测试、日志或仓库。

## 单一执行流程（每一步产生可核验结果）
1. **材料与约束**：实际读原文、任务、场景、受众、时长、页数、参考图/模板、已确认或否定要求。指定模板先扫描及渲染全套，选择原始页和真实对象；原样继承时不得重画背景、图标、版式。学术论述区分事实、学者观点、材料、解释和拟研究判断；教师提示、逐页进度视实际课堂需要决定。
2. **内容计划**：建立逐页上屏稿和讲解备注，标明必保留事实/定义/判断/依据/例证及其来源。标题与分项提供扫读入口，正文解释完整；可用完整段落及递进条目。不得以关键词、重复标语、标签或讲稿替代正文。参阅 `design/system.md` §1、`design/scenarios.md`，并对照 `resources/references/casebook.md` 的实物原则。
3. **全局设计约定**：根据内容和场景按 `design/decision.md` 选择主题；在 plan 写入统一字体角色、色彩角色、网格、间距、强调、边界与允许的局部表达；读取 `resources/registry.json` 中匹配的真实任务所适配的原创案例或已获许可的参考。正式学术可选择学校样式/现代编辑式；教学可选择知识UI；东方、手绘、纪实为可选表达。色彩/字体不随页任意重置。
4. **逐页构图**：先判断页面任务、真实主关系、次关系与材料，再从 `design/decision.md` 选择主构图、局部组件、处理方式、视觉材料与容量；混合时保持全局规则。全局主题与单页构图相互独立。记录理由、重点原句、阅读顺序、密度、材料来源。固定 UI 数量、三栏、五区、导图、卡片均非默认。使用 `engine/schema.json` 保存基线可实现字段；其他引擎方案仍按同一设计约定保存计划。可查 `python scripts/select_design.py --relation ... --scene ... --density ...` 获得候选（仅推荐，不自动代替内容判断）。
5. **代表页与修订**：先用最难的高密度论述、图文证据、关系/比较页进行真实试排；若要表现国风/手绘，再验证一张内容适合的页，不用漂亮封面冒充验证。实际与公开原创范式对照：标题层级、重点原句、材料邻近、完整正文、主次及分区；检查能否远读。失败先调比例、布局与边界再拆页，保留要点与对应依据。用户明确要求看样稿时展示后停；已有授权则内部通过后继续。
6. **原生实现**：使用单一生成/修改工具。可用 `engine/main.py` 或当前可靠的原生 PPTX 工具；复杂非对称、手绘插画和高级图解可外部设计素材后单独置入，文字/表格/关系连接线优先原生可编辑；不因基线功能限制设计。绘制直线、正交连接、稳定端点及真实箭头；课堂无无意义应用控件，确需互动优先真实标题/知识节点。局部修订锁定未授权页面与对象。
7. **验收**：按 `design/quality.md` 对照原文、全局与单页计划、真实任务所适配的原创案例或已获许可的参考、实际成品。重开PPTX、渲染每页，检查全套节奏及逐页内容、版式、字号、图文、溢出和线条。修复重新生成/渲染；实际可打开且检查通过后才交付。无法渲染时明确候选和缺失项；不得用静态报告宣称审美通过。

## 资源路由
- `design/system.md`：共同信息结构、视觉与模板规范，所有任务必读。
- `design/decision.md`：风格/构图/组件选择、复合处理、低高密度、公开案例范式；设计或审阅必读。
- `design/scenarios.md`：开题、会议、教学等任务差异，按需执行。
- `design/quality.md`：成品验收，交付前必读。
- `resources/registry.json`：公开案例及原创示例索引；`resources/references/casebook.md`：通用版式分析与原创案例（仅示例，不作真实研究证据）；`resources/references/academic-content.md`：学术信息保持参考。
- `scripts/select_design.py` + `resources/design-catalog.json`：按语义、场合、密度检索候选与禁忌；未匹配时报告并依据规范人工选择。
- `engine/schema.json` / `engine/main.py`：可执行基线支持原生构图、主题、开放/分隔/色带处理、材料方向、多组图文 gallery、目标原句强调、模板选页与补丁。比较表为独立可编辑形状，不是 PowerPoint 原生表格；若用户要求表格单元格编辑，采用当前原生表格工具。局部处理主要作用于行列与证据布局，重点仅作用于正文类文本，表格单元格另行处理。手绘、复杂版式仍需单独实际绘制/放置证据，不能声称一键生成。
- `tests/run.py`：现有构建、模板对象保留、局部修改、溢出和资源测试；`tests/test_design.py`：新增决策与设计处理测试。

## 基线命令（从本技能根目录运行）
```bash
python scripts/select_design.py --scene teaching --relation classification --density high
python engine/main.py build tests/fixtures/academic.json -o /tmp/example-template.pptx
python engine/main.py scan /tmp/example-template.pptx -o /tmp/template-index.json
python engine/main.py build tests/fixtures/teaching.json -o /tmp/teaching.pptx
python engine/main.py review /tmp/teaching.pptx -d /tmp/teaching-review --plan tests/fixtures/teaching.json
python engine/main.py patch /tmp/teaching.pptx edits.json -o /tmp/revised.pptx
python tests/run.py --out /tmp/skill-regression
python tests/test_design.py --out /tmp/design-regression
```
基线依赖见 engine/requirements.txt，需已安装中文字体；实际渲染工具取决于环境。模板工具仅支持同一源文件不同页选取、重排、原对象编辑；重复页、跨文件、复杂动画需另行实现与核验。
