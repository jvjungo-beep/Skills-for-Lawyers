---
name: md2word
homepage: https://github.com/cat-xierluo/legal-skills
author: 杨卫薪律师（微信ywxlaw）
version: "3.1.1-local"
license: MIT
description: Markdown转Word文档技能。将Markdown文档转换为符合中文排版标准的专业格式Word文档，支持多种预设格式。legal 与 minimal 预设默认抬头加粗顶格、此致下一行受文单位顶格、文末落款整块右对齐且前空两行。内置三个法律文书 Word 模板（contract/litigation/professional），支持五类文书自动分类选模板、用户模板 {{字段}} 占位符填充、gongwen 公文档式预设。适用于正式文档、法律文书、论文、报告等需要规范排版的文档转换。
---

# Markdown转Word文档Skill

## 概述

将 Markdown 文档转换为符合中文排版标准的 Word 文档。支持完整的 Markdown 语法，自动应用专业格式设置。

## 法律文书版式铁律（legal、minimal 预设默认生效；最高优先级）

1. **必须走 `scripts/md2word.py` 转换。** 禁止绕过脚本自行用 python-docx / editor_sdk / pandoc 重排；禁止对脚本产出再做手工对齐、缩进修改后交付。
2. **用户只说"MD 转 Word / 转格式 / 导出 docx"时，默认就用 `legal` 预设**（不传 `--preset` 即默认 legal），不得擅自换成 academic / minimal / report。
3. **抬头（标题之后、正文之前，如 `致：XX公司`、`尊敬的XX：`、`XX企业：`）必须加粗、左对齐顶格、首行缩进 0。** 严禁按正文缩进 2 字符或不加粗，也不要写成 `##` 小标题（会按小标题缩进）。
4. **`此致` 下一行的受文单位/受理机关（法院、公司等）必须左对齐顶格、首行缩进 0。**
5. **落款（文末连续的机构名/律所名、人员署名、日期、盖章行、联系方式）必须整块右对齐、无缩进，且落款前空两行。**
   严禁把律所名称、经办律师、日期留在左边，或按正文套用两端对齐 + 首行缩进 24pt。
6. **交付前必须看到脚本打印的 `✅ 关键版式检查通过`（版式自检）。** 若出现 `⚠️ 自检发现问题`，禁止直接交付，须修正源文结构后重跑脚本。
7. 上述规则由 `scripts/legal_layout.py` 自动实现（`legal_layout.enabled: true` 时启用；内置 `legal` 与 `minimal` 预设默认开启，`minimal` 保持黑白无配色表格）。**不要删改判定规则**；其他预设（academic / book-publish / report / service-plan 等）默认不启用，按各自通用排版规则输出。

### 法律文书结构识别口径（脚本自动，不要手工替代）

| 元素 | 识别位置/规则 | 版式结果 |
|------|--------------|----------|
| 大标题 | 首个 `# ` 一级标题 | 居中加粗（legal 预设：15pt） |
| 抬头 | 一级标题之后、正文之前的前 2 条普通段落：`致：…` / `致 …` / `敬致：…` / `尊敬的…：` / 机构名+冒号（如 `XX有限公司：`、`XX人民法院：`） | **加粗**、左对齐顶格、首行缩进 0（`salutation_bold` 默认 `true`） |
| 此致 | 普通段落内容恰为 `此致` | 保持正文格式（缩进 24pt） |
| 受文单位/受理机关 | `此致` 之后紧邻的第一条非空普通段落（短行、无句内标点；法院/公司/个人均可） | 左对齐顶格，首行缩进 0 |
| 落款 | 从文末向前扫描连续落款块：日期行（`2026年12月16日`、`2026年 12 月`、`二〇二六年十二月十六日`）、人员署名（`具状人：`/`申请人：`/`经办律师：`/`审判长：` 等）、机构署名（以 `律师事务所/事务所/有限公司/公司/集团/中心/银行/研究院/医院/大学/学院/协会/工作室` 等结尾的短行）、盖章签字行（含 `（盖章）`/`（签章）`/`（签字）`）、联系方式行（`地址：`/`电话：` 等） | **整块右对齐**、首行缩进 0，块首前空两行 |
| 普通正文 | 其他普通段落 | 两端对齐（justify）、首行缩进 24pt（legal 预设） |

> 落款判定只在**文末连续块**内生效，不会把文首当事人行（如 `申请人：张三，男，…`）误判为落款。
> 文末落款与正文之间不要用空行以外的内容隔开；`此致` 下一行若写了正文长句会被视为正文。

## 模板使用铁律（用户指定模板或 `--template` 关键字时；最高优先级，移植自 v3.0.0）

> **核心方法论：以模板为基底，按模板替换/填充文字；禁止正向构建版式。** 模板（含样例结构与版式）是版式唯一来源，不得清空、脱敏或改用其他模板替代。

1. **用户指定模板（含 `--template` 关键字或路径）时，输出必须以模板副本为基底。** 打开 `Document(template_path)` 模板副本后在其上填充内容，不得绕过模板 `Document()` 无参新建。用户未指定模板时，允许按默认预设新建文档。
2. **一切版式资源只能来自模板与预设。** 模板提供页眉、页脚、样式库；正文排版参数（页面、字体、行距、缩进、页码）由预设 YAML 驱动。两者皆未规定的版式不得由 Agent 自行设计或推测。
3. **不新增样式定义。** 只使用模板已有样式与 Normal 样式 + 直接 run 格式，不得新建样式或手工拼凑版式冒充模板。
4. **不得正向生成版式兜底。** 内置模板/预设不足以承载原文结构时，报告问题并请用户提供更合适的模板，不得自行设计版式。
5. **内容保真优先于版式便利。** 源文档标题（各级 Markdown 标题）一律原样保留，不得替换、删除、跳过或重命名；不得自动重新编号；不得为套用格式删减表格、列表或关键事实；凡来自源文档的内容一个字不许增、删、改。案件名称、文号、日期等槽位信息仅当用户显式提供时才填，禁止从源文档自动猜测。
6. **三个内置模板（contract / litigation / professional_report）带完整样例结构与正文，属于核心资产，严禁清空或脱敏。** 模板样例文字（如 `[统一社会信用代码]`、【金额甲】）只是版式参考；转换时正文内容来自源 Markdown，模板本身始终保留原样。

## 依赖要求

### Python 依赖

```bash
pip install python-docx Pillow beautifulsoup4 PyYAML
```

### 可选依赖

```bash
npm install -g @mermaid-js/mermaid-cli   # Mermaid 图表渲染
brew install librsvg                       # SVG→PNG（推荐，rsvg-convert）
# 或 pip install cairosvg                  # SVG→PNG 备选
# 或 npm install puppeteer                 # SVG→PNG 备选（scripts/svg2png.js）
```

> 正文内联 `<svg>...</svg>` 块会自动渲染为 PNG 嵌入，渲染优先级 rsvg-convert → cairosvg → svg2png.js(puppeteer)，三者任一即可；全部不可用时降级为代码框显示 SVG 源码。

## 快速开始

主转换脚本：`scripts/md2word.py`

> WorkBuddy 环境优先用托管 Python 执行（路径含空格时加引号）：
> `VENV="$HOME/.workbuddy/binaries/python/envs/default/bin/python3"`，
> `cd "$HOME/.workbuddy/skills/md2word/scripts"` 后运行 `$VENV md2word.py "<输入绝对路径>" "<输出绝对路径>"`。
> 单文件模式的输出路径是**第二个位置参数**（不是 `-o`，`-o` 仅用于 `--book`）；省略输出路径时默认写到输入同目录。

```bash
# 法律文书（默认 legal 预设：自动 抬头顶格 / 受文单位顶格 / 落款右对齐前空两行 + 版式自检）
python scripts/md2word.py input.md output.docx

# 使用其他预设格式
python scripts/md2word.py input.md --preset=academic

# 使用自定义配置
python scripts/md2word.py input.md --config=my-config.yaml

# 脚注/尾注模式（默认 footnote 页面脚注；endnote=文档末注释+上标编号）
python scripts/md2word.py input.md --notes=endnote

# 全书合并：多章 md → 单 docx（目录+按输入文件分章+页眉，配合 -o 指定输出）
python scripts/md2word.py --book ch01.md ch02.md ch03.md -o book.docx --preset=book-publish
```

> `--book` 只把相邻输入文件的边界转换为新 section。章节正文里的 Markdown 水平线 `---`、`***`、`___` 在单章和全书模式下都会保留为水平线，不承担分页或分章语义。1.3.8 起水平线默认以 Word 原生段落底边框渲染（空段落 + `w:pBdr/w:bottom` 单线），宽度自适应正文栏，不再因字体回退把 55 个 `─` 字符撑到折行；`horizontal_rule.style: character` 可回退旧行为。

> `--book` 会在合并前按每个章节 Markdown 自己所在的目录解析本地相对图片路径，再写入临时合并稿。Markdown 图片与 HTML `<img src>` 均支持；HTTP/HTTPS、data URI、锚点和绝对路径保持原样。单章转换的图片解析流程不变。

> `book-publish` 默认让标题文字精确等于“本章小结”或“动手练习”的 Markdown 标题从新页开始；转换器在标题段自身写入 Word 原生 `pageBreakBefore`，不插入空段、分页 run 或新 section。该规则同样适用于单章转换，其他预设默认关闭；可通过 `pagination.page_break_before_headings` 覆盖。

> 同一 `[^label]` 在正文重复出现时，原生 `footnote` 模式会为每次出现生成独立的 Word 脚注，并重复相同定义文本，确保每个引用位置都能看到脚注；`endnote` 模式仍复用同一编号与一条尾注定义。

> 原生 `footnote` 模式下，两个脚注标记在源码中直接相邻时，输出会在两个上标之间加入一个同为 9pt 上标的 NBSP；源码已有空格或标点时不额外添加。页面脚注段落固定为段前段后 0、单倍自动行距；`endnote` 不应用这两项规则。

> 页面脚注在普通正文与 Markdown 引用块（`>`）中都可使用；引用块内的 `[^label]` 会生成原生 Word 脚注引用，不会作为字面标记留在正文，同时保留引用段落和加粗等行内格式。

> 所有 Markdown 引用块统一读取一套 `quote` 配置，不按“本章导读”“案例”等文字标签分流。内置预设的引用框与 fenced code block 共用中性浅灰视觉 token `#F5F5F5`，样式为正文全宽、无可见边框的段落底纹；不使用表格容器，因此 Word 的“查看网格线”不会出现虚线外框。文字通过 `padding` 保留左右和首尾内边距；内部空引用行会生成同底色的 `paragraph_spacing` exact 空段，使多段 callout 保持一整块连续灰底。连续多个内部空引用行确定性折叠为一个，首尾空引用行忽略。

> 行内代码优先保护反引号范围：其中的 `_`、`*` 等 Markdown 标记按字面量保留，不会与相邻代码段拼成斜体或粗体；例如 `` `law_keyword` `` 会完整输出为一个代码 run。

> 普通技术标识内部的下划线按字面量保留：正文与 Markdown 表格中的 `payment_instance_id`、`API_SERVER_KEY` 等名称不会被解释为斜体或粗体。下划线强调须位于单词边界，明确的 `_斜体_`、`__粗体__` 与 `___粗斜体___` 仍按原语义渲染。

> 所有 fenced code block（包括 `text`、`markdown` 与无语言围栏）均沿用既有等宽、紧凑的代码内容样式；可通过 `code_block.content.space_before` 与 `space_after` 仅调整整个框与前后正文的垂直间距。

> Markdown 表格固定在页面正文可用宽度内；多列长表头会自动换行，转换器会统一表格总宽、网格列宽和单元格宽度，避免表格越过左右页边距。

> Markdown 与 HTML 数据表都由表格组件自身追加 `table.space_after` 固定高度留白（默认 6pt exact）；后续正文保持普通正文的 1.5 倍行距与 0 段前距。图片和图注不使用这项表格留白。

> 普通 Markdown 表题（如 `**表 10-5：标题**`）会自动水平居中并取消首行缩进；显式 `<div align="center">...</div>` 仍可继续使用。表题原有字号和粗体不受自动对齐影响。

## 配置系统

### 内置预设

预设信息从 YAML 文件动态读取，运行以下命令查看完整列表：

```bash
python scripts/config.py --list
```

常用预设：

- **legal** — 法律文书格式（默认；已启用法律文书结构识别：抬头顶格、此致受文单位顶格、落款整块右对齐且前空两行）
- **service-plan** — 法律服务方案（含分层配色）
- **minimal** — 极简黑白格式（纯黑白表格无底色；默认抬头加粗顶格、落款右对齐前空两行）
- **academic** — 学术论文格式
- **report** — 工作报告格式
- **book-publish** — 中文书籍出版格式（正文宋体、标题黑体、TOC/页眉书名，配合 `--book` 全书合并导出）
- **gongwen** — 公文档式（仿宋正文、固定 24 磅行距、当事人角色标签加粗、"此致"缩进、受理机关左对齐、落款右对齐前空两行、中文大写日期识别、"第X页"页码；由 `formatter.apply_gongwen_pass()` 后处理，键门控 `gongwen.enabled`，其他预设零影响）

> 完整配置见 `assets/presets/*.yaml`，设计说明见 `assets/theme-notes/`

### 自定义配置

复制配置模板并修改：
```bash
cp assets/config-template.yaml my-config.yaml
```

自定义配置若也需要抬头/落款/受文单位规则，保留配置中的：
```yaml
legal_layout:
  enabled: true
  blank_lines_before_signature: 2
```

### 法律文书版式自检与禁止事项

脚本处理文档后会打印 `🔎 版式自检：`，包含大标题居中、抬头加粗顶格、受文单位顶格、落款右对齐及落款前空行数检查；最终必须看到 `✅ 关键版式检查通过`。

- ❌ 把 `广东连越（深圳）律师事务所`、`经办律师：居君`、日期留在左边/缩进两字符 → 必须整块右对齐。
- ❌ 给 `致：XX公司` / `尊敬的XX：` 等抬头加首行缩进 2 字符或不加粗 → 必须加粗并顶格。
- ❌ 把 `此致` 下一行法院/公司缩进 → 必须顶格。
- ❌ 不运行 `md2word.py`，自己用 python-docx / editor_sdk 重排后交付。
- ❌ 自检报告显示 `⚠️ 自检发现问题` 仍直接交付（应先修正源文结构再重跑）。

### Word 模板文件

将 `.docx` 模板放入 `assets/templates/` 目录，或使用 `--template` 指定。

**内置三个法律文书模板**（带完整样例结构与正文：合同样例 / 民事起诉状样例 / 法律分析意见样例，**核心资产，严禁清空或脱敏**），`--template` 支持关键字直接调用：

```bash
python scripts/md2word.py input.md --template=litigation      # 诉讼仲裁程序文书
python scripts/md2word.py input.md --template=contract        # 合同协议文书
python scripts/md2word.py input.md --template=professional    # 通用报告/律师函/刑事材料（=report）
```

- 关键字：`contract` / `litigation` / `professional` / `report`；也可直接给 `.docx` 文件路径。
- **模板不存在时直接报错退出（exit 1）**，不再静默降级为无模板新建。
- 默认（不传 `--template` 也不传 `--auto-template`）不加载任何模板，避免律所 logo 等视觉元素意外混入。
- 模板提供**页眉、页脚、样式库与页面设置**（正文样例仅作版式参考）；转换时以模板副本为基底，正文按源 Markdown 填充。

**Word 模板 vs 配置文件**：
- **Word 模板**：控制视觉元素（页眉、页脚、Logo）与样式库
- **配置文件**：控制格式参数（字号、行距、页边距）

## 五类文书分类与模板选择

法律文书转换前，先按 `references/classification-rules.md` 判定文书类型，再选模板/预设：

| 类别 | 典型文书 | 模板/预设 |
| --- | --- | --- |
| A 诉讼仲裁程序 | 起诉状、答辩状、申请书、上诉状 | `--template=litigation` |
| B 合同协议 | 合同、协议、补充协议 | `--template=contract` |
| C 普通抬头正文 | 函、说明、通知 | 默认 legal 预设 |
| D 律师函 | 律师函、催告函 | `--template=professional` + legal 预设 |
| E 刑事案件材料 | 辩护词、法律意见书（刑事） | `--template=professional` + legal 预设 |

- 分类评分细则、冲突处理与阈值见 `references/classification-rules.md`（移植自 ly-legalformatter）。
- **低置信度统一回退 `professional` 模板**，不询问用户，在转换说明中注明。
- 用户明确指定模板/预设时，以用户指示为准，不再走分类。

## 用户模板占位符填充（路径2）

当用户提供**带 `{{字段}}` 占位符的自有 Word 模板**时，走 `scripts/fill_template.py`（不改版式，只填内容）：

```bash
python scripts/fill_template.py --template 用户模板.docx --data data.json --inspect   # 先看模板要哪些字段
python scripts/fill_template.py --template 用户模板.docx --data data.json -o 输出.docx
```

- `--inspect` 打印模板占位符清单；必填字段用 `--required` 指定。
- 方法论见 `references/fill-template-guide.md`。

## 三条执行路径

1. **默认样式引擎**（绝大多数场景）：`md2word.py` + 预设（legal 默认）±内置模板关键字。
2. **用户模板占位符填充**：用户提供带 `{{字段}}` 的模板时，走 `fill_template.py`。
3. **公文档式**：内部统一公文排版时，用 `--preset=gongwen`。

## 参考文档

- **配置参考**: [references/config-reference.md](references/config-reference.md)
- **样式映射**: [references/style-mappings.md](references/style-mappings.md)
- **使用示例**: [references/examples.md](references/examples.md)

## 所需权限与安全说明

本技能会调用本地脚本执行文档转换，涉及以下能力边界，请在使用前知悉：

### 本地代码执行

- `scripts/md2word.py` 通过 `subprocess.run` 调用外部渲染工具渲染图表与 SVG：
  - **Mermaid 图表**：调用 `mmdc`（MMDCCMD 环境变量 → 脚本同目录 `node_modules/.bin/mmdc` → 系统 PATH），仅渲染用户输入的 mermaid 代码，命令以参数数组拼接，不经过 shell 字符串拼接。
  - **SVG 渲染**：按优先级调用 `rsvg-convert` → `cairosvg` → `node scripts/svg2png.js`（Puppeteer）。内联 SVG 为不可信输入时，可能触发渲染器解析问题或资源消耗，请只转换可信来源的文档。

### 网络访问（默认启用）

- 转换含外部 URL 图片的 Markdown 时会**自动向任意 HTTP/HTTPS 地址发起请求**（`urllib.request`，超时 20s），用于下载图片嵌入 Word。
- 这是**默认行为**：外链图片会正常下载并嵌入文档；下载失败时降级为文字占位符。
- 请知悉风险：处理不可信 Markdown 可能触发 **SSRF**（访问内网地址）、向第三方泄露转换方 IP/时间等元数据、引入恶意或超大图片负载。请仅转换可信来源的文档。
- 上述下载请求不会上传文档内容，只按 Markdown 中的图片 URL 拉取图片。

### 环境变量读取

- `chart_handler.py` 读取 `MMDCCMD` 环境变量以定位 mermaid-cli 可执行文件（可选，未设置时回退到脚本同目录 node_modules 与系统 PATH）。

### 文件访问

- 读取用户指定的 Markdown 输入文件、`assets/templates/` 下的 Word 模板与 `assets/presets/` 下的 YAML 配置。
- 在输出目录生成 Word 文档（`--book` 模式会生成临时合并 Markdown，转换结束后自动删除；章节本地相对图片会先按各自源文件目录重定位）。

## 错误处理

- **文件编码**：自动检测 UTF-8 和 GBK
- **模板找不到**：`--template` 显式指定（关键字或路径）而文件不存在 → 报错退出（exit 1）；未指定模板 → 无模板新建
- **Mermaid 失败**：降级为文本描述
- **图片过大**：自动压缩和调整尺寸

## 目录结构

```
md2word/
├── SKILL.md               # 本文档
├── CHANGELOG.md           # 版本记录
├── references/            # 参考文档
│   ├── config-reference.md
│   ├── style-mappings.md
│   ├── classification-rules.md   # 五类文书分类评分规则
│   ├── fill-template-guide.md    # 用户模板占位符填充方法论
│   └── examples.md
├── scripts/               # 转换脚本
│   ├── md2word.py         # 主脚本
│   ├── config.py          # 配置模块（含 --list 查看预设）
│   ├── extract_template_config.py  # 从 Word 模板提取配置
│   ├── formatter.py       # 文本格式化模块（含 gongwen 后处理）
│   ├── legal_layout.py    # 法律文书版式识别与自检（legal 预设）
│   ├── fill_template.py   # 用户模板 {{字段}} 占位符填充
│   ├── table_handler.py   # 表格处理模块
│   ├── footnote_handler.py # 脚注/尾注处理
│   ├── svg_handler.py     # SVG 渲染模块
│   └── chart_handler.py   # 图表渲染模块
└── assets/                # 资源文件
    ├── presets/           # YAML 预设配置（含 gongwen 公文预设）
    ├── theme-notes/       # 预设设计说明文档
    ├── templates/         # Word 模板文件（contract/litigation/professional）
    └── config-template.yaml
```
