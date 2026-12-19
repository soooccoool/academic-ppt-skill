# academic-presentation-skill · 学术 PPT 设计与可编辑 PPTX 生成 Skill

面向中文学术答辩、开题汇报、学术会议与教学课件的 **PPT 设计 Skill：信息设计规范 + 可编辑 PPTX 生成引擎**。它不是“帮我把字变少”的商业风模板，而是要求在可读、美观的同时保留论证、解释和依据，并让生成结果可以继续在 PowerPoint / WPS 里编辑。

本仓库是一个 Agent Skill：可被 Claude Code 等支持 Skills 的环境以 `SKILL.md` 为入口加载，也可以直接把 `engine/` 当命令行工具用。

## 样例预览

下图为仓库自带合成样例的实际渲染（PowerPoint 导出），不是设计稿：

**学术汇报（4 页，`tests/fixtures/academic.json`）**

![学术样例](resources/previews/academic.png)

**教学课件（7 页，`tests/fixtures/teaching.json`）**

![教学样例](resources/previews/teaching.png)

**模板继承（自制 6 页通用模板中的 3 页，`tests/fixtures/template.json`）**

![模板样例](resources/previews/template.png)

## 它解决什么问题

- **学术内容不能只剩关键词。** 页面允许条目化，但每条要有核心判断、完整解释或依据；容量不够时换构图、调比例或拆页，不删正文、不缩成不可读字号。
- **信息关系决定版式。** 总分、并列、递进、时间、比较、论证、图文证据、复合结构分别对应不同主构图，不套“每页三栏卡片”。
- **模板继承要真继承。** 指定模板时先扫描全部原页、渲染查看，再在原文件上改指定对象；保留母版、原图、组合与构图，不只换一张背景。
- **生成后可检查。** 文字宽度先测量再排版，超容量直接报错；`review` 检查页面边界与计划文字是否完整落页，并渲染缩略图；`patch` 按 shape_id 局部修改，未授权页面保持不变。

## 快速开始

环境要求：Python 3.10+，安装依赖：

```bash
pip install -r engine/requirements.txt
```

文字测量在 Linux 上使用 `fc-match`（需要 fontconfig 与中文字体，默认 `Noto Sans CJK SC`），在 Windows 上自动回退到系统字体（默认 `Microsoft YaHei`）。渲染缩略图在 Linux 上用 LibreOffice + Poppler，在 Windows 上自动调用本机 PowerPoint COM；不做渲染时加 `--no-render`。

在仓库根目录运行：

```bash
# 查看资源索引
python engine/main.py catalog 三列

# 扫描一个模板，得到每页对象 ID / 坐标 / 文字
python engine/main.py scan resources/templates/demo-template.pptx -o /tmp/template-index.json

# 从页面计划生成可编辑 PPTX
python engine/main.py build tests/fixtures/teaching.json -o /tmp/teaching.pptx

# 检查并渲染（Windows 需安装 PowerPoint；Linux 需 LibreOffice + pdftoppm）
python engine/main.py review /tmp/teaching.pptx -d /tmp/review --plan tests/fixtures/teaching.json

# 局部修改指定对象
python engine/main.py patch /tmp/teaching.pptx edits.json -o /tmp/revised.pptx

# 回归测试（--render 会实际渲染）
python tests/run.py --out /tmp/skill-regression --render
```

`review` 的报告里 `visual_review_required` 恒为 `true`：程序只检查结构与文字覆盖，审美、事实和教学效果仍需人看实际渲染。

## 页面计划格式

直接复制 `tests/fixtures/academic.json` 或 `teaching.json` 修改。核心字段：

- `mode`：`original`（原生版式生成）或 `template`（继承模板原页）
- `theme`：`ink` / `scholar` / `warm`，可用 `colors` 覆盖
- 每页 `layout` 为以下之一：`title`、`hierarchy`、`tree`、`columns`、`sequence`、`timeline`、`comparison`、`evidence`、`narrative`、`composite`
- 每页正文放在 `sections` 里：`heading` + `claim` / `body` / `items` / `example`，必要时附 `source`
- 教材/汇报内容必须直接写进计划，不能只列抽象关键词；必保留文本不会被自动删减

完整 JSON Schema 见 `engine/schema.json`。

## 目录结构

```
SKILL.md                  技能入口：优先级与执行顺序
design/
  system.md               唯一设计规范（内容结构、构图关系、视觉语言、几何与模板）
  scenarios.md            学术与教学场景差异
  quality.md              制作验收清单
engine/
  main.py                 命令行引擎：catalog / scan / build / review / patch
  schema.json             页面计划 JSON Schema
resources/
  templates/demo-template.pptx   自制 6 页通用学术模板（封面、目录、章节、三类内容页）
  templates/demo-template-index.json
  previews/               三份样例的实际渲染预览
  registry.json           模板原页、原生版式与预览的统一索引
  references/             学术内容与表达规则、参考资料清单
tests/
  fixtures/               合成演示样例与自绘示意图
  outputs/                回归测试生成的 PPTX 与报告
  run.py                  结构回归测试
```

## 数据与素材说明

- `tests/fixtures/` 中的研究计划、教学示例与示意图均为**合成演示内容**，用于展示版式和测试容量，不代表真实研究数据、结论或教材引文。
- `resources/templates/demo-template.pptx` 为仓库自制模板，不含任何学校标识、真实姓名或第三方模板素材，可自由替换或二次修改。
- 所有预览图均来自上述样例的真实渲染。

## 已知局限

- 模板模式基线支持同一源文件选页、重排、原对象文字编辑与局部位置调整；重复原页、跨文件合并、复杂动画与交互跳转需另行实现并核验。
- 表格用原生矩形与文字对象构成，不是 PowerPoint 表格对象。
- 中文文字测量基于字体实际宽度；未在真实课堂投影、PowerPoint/WPS 多版本或全部版式容量下做过系统测试。
- 渲染结果受本机字体与软件影响；Linux 渲染不等于 Windows PowerPoint 完全一致。

## 许可

代码与文档采用 MIT License，见 [LICENSE](LICENSE)。欢迎提 issue 或 PR 改进设计规则、增加版式或补充测试样例。
