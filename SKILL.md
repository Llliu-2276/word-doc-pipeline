---
name: word-doc-pipeline
description: 将中文技术文档 / 课程设计 / 学位论文从 Markdown 转换为符合排版规范的 Word（.docx），并提供写作约束检查、成品格式校验与批量构建：A4 页面、页眉页码、装订线与镜像边距、章前分节、宋体/Times New Roman、固定 22 磅或倍数行距、首行缩进、三级/四级标题、三线表与全线表、公文 22 行 × 28 字文档网格、奇偶页外侧页码、图注表注按章编号；带 UTF-8 BOM 的 Markdown 必须以 utf-8-sig 读取，封面/目录与正文用两节实现（封面目录节不设页眉页脚、正文节 w:pgNumType 从 1 编号），交付前用 python-docx 与 zipfile 做 sections、页码起始值、页眉页脚、TOC 域与 updateFields 的结构化验收；单位提供 .docx 模板时用模板接管（{{占位符}} 替换 + 正文注入 {{正文}} 锚点，版式完全沿用模板）。排版参数由 profiles/*.toml 定义（默认 ug-thesis-bit，可切换 tech-doc、thesis-bit、cn-gov 等文档类型），同一份 profile 同时驱动转换与校验，并把生成参数写进 docx 以便校验器区分「要求缺失」与「显式关闭」。当用户要编写、转换、检查或批量生成中文 Word 文档（课程设计说明书、可行性分析报告、需求/设计/测试文档、规范文档、技术文档、学位论文、公文/通知/请示），想按某类文档的排版规范出稿，需要把 Markdown→Word 文档管线迁移到新项目，或排查 docx 的页面、字体、行距、表格、图表注、页码、装订线问题时使用。
---

# 中文文档 Markdown → Word 流水线

## 用途

本 Skill 把「Markdown 写源文件、脚本转 docx、人工补封面、导出 PDF」这套文档工程固化下来：

- `scripts/`：转换与校验脚本，确定性执行，不依赖 Word。
- `profiles/`：排版参数 profile（TOML），一份文件定义一个文档类型的全部版式。
- `references/`：文档工程约定、Word 成品参数、Markdown 写作约束、图表规范、工具链、验收清单。
- `assets/templates/`：新文档骨架、图表绘制说明模板、gitignore 追加片段。

排版参数的唯一来源是 `profiles/<文档类型>.toml`，`references/02-Word格式规范.md` 记录这些值的来历与规范出处；改格式只改 profile，不改脚本常量。

## 路径与调用方式（全局安装必读）

本 Skill 可能装在任意位置：DSH 全局 `~/.dsh/skills/`、Codex 的 `~/.codex/skills/`、Claude Code 的 `~/.claude/skills/`，或某个项目目录里。下文出现的 `scripts/xxx.py`、`profiles/`、`references/`、`assets/` **都相对本 Skill 目录**，不是相对用户当前项目：

- 知道 Skill 目录时，用绝对路径调用：`python "<Skill 目录>/scripts/md2docx.py" ...`；
- 不确定目录、或想让命令与 cwd 无关时，优先用 pip 装出来的命令：`python -m pip install word-doc-pipeline`，然后 `wdp-md2docx`、`wdp-check-docx` 等，profile 已随包安装；
- 在本仓库里开发 Skill 自身时，照旧 `python scripts/md2docx.py`。

给用户项目做文档时，建议把 Skill 的 `scripts/` 与 `profiles/` 复制进项目（见下节第 2 步），这样文档与工具版本绑定、换机器也能跑。

## 快速接入新项目

1. 在项目根创建 `docs/`，按文档类型分子目录（如 `docs/需求文档/`、`docs/设计文档/`）；每份文档一个 `.md` 源文件，图片放同目录 `images/`。
2. 把本 Skill 的 `scripts/` 与 `profiles/` 复制到项目（或保留 Skill 目录、用绝对路径调用）；项目有自己的版式时，从 `profiles/ug-thesis-bit.toml` 复制一份改名再改数值。若项目已有 `scripts/finalize_docx.py` 这类封面/目录后处理脚本，也一并保留并在标准流程第 6 步调用。不想复制也可以 `python -m pip install word-doc-pipeline`，之后用 `wdp-*` 命令（如 `wdp-md2docx`），profile 随包装在 `<Python>/share/word-doc-pipeline/profiles`，自定义目录用 `WORD_DOC_PROFILES` 指定。
3. 设置项目名（页眉与校验共用，可省略则无页眉）：
   - Windows PowerShell：`$env:DOC_PROJECT_NAME="项目名"`
   - bash：`export DOC_PROJECT_NAME="项目名"`
4. 自检：`python scripts/selftest.py`，40 项全过说明脚本在本机可用（不需要 Word、不联网）；失败先按报错修环境，别急着写文档。
5. 复制 `assets/templates/文档骨架.md` 起稿；需要画图时复制 `图表绘制说明模板.md` 到文档目录维护图清单。
6. 把 `assets/templates/gitignore.append` 内容追加到项目 `.gitignore`。

## Steps（标准流程）

1. **选 profile**：默认 `ug-thesis-bit`（中文技术/课程设计基线）；技术文档类用 `tech-doc`，学位论文类用 `thesis-bit`（装订线 + 镜像边距 + 章前分节 + 四级标题）；公文用 `cn-gov`；都不合适就从现有 profile 复制一份改。`python scripts/profile.py --list` 看可用项。
   **例外**：单位给了 .docx 模板、版式说不清也改不动时，第 4 步改用 `fill_template.py`（见 `references/07-模板接管.md`）。
2. **写 Markdown**：严格使用 `references/03-Markdown写作约束.md` 允许的语法子集。
3. **检查源文件**：`python scripts/check_md.py docs --profile tech-doc`（不加 `--profile` 用默认；目录扫描默认跳过 `*绘制说明.md`、`*核查报告.md` 工作笔记）。
4. **转换单篇**：`python scripts/md2docx.py docs/<类型>/<文档>.md docs/<类型>/<文档>.docx --profile tech-doc`；需要脚本生成目录域时加 `--toc`（若第 6 步用项目内 `finalize_docx.py` 补目录，这里不要加，否则重复目录域）。
5. **检查 BOM 与首个标题**：先看 md 文件头三个字节，再用 `utf-8-sig` 读首行：
   ```bash
   python -c "p=r'docs/<类型>/<文档>.md'; print(open(p,'rb').read(3)); print(open(p,encoding='utf-8-sig').readline().rstrip())"
   ```
   若输出以 `b'\xef\xbb\xbf'` 开头，确认 `md2docx.py`（以及任何读 md 的后处理脚本）用 `encoding='utf-8-sig'` 读取，而不是 `encoding='utf-8'`。重转后用段落样式抽查：首个一级标题必须是 `Heading 1`，不是 `Normal`，文本也不得以不可见 BOM 开头。
6. **补封面/目录（可选，两节）**：二选一，不要同时开 `--toc`。① 让 `md2docx.py --toc` 生成目录前置节，封面仍在 Word 手工补；② 项目内有 `scripts/finalize_docx.py` 时，用它在正文前一次补封面与目录域：
   ```bash
   python scripts/finalize_docx.py "docs/<类型>/<文档>.docx" --cover --toc --title "文档标题" --subtitle "分册名"
   ```
   该脚本必须在正文首个标题前插入分节符，使封面/目录与正文分属两节：第 1 节页眉页脚为空，第 2 节设置页眉页脚并在其 `w:sectPr` 写 `w:pgNumType w:start="1"`，同时在 `word/settings.xml` 写 `w:updateFields`（`w:val="true"`）。第 2 节设页眉前先 `header.is_linked_to_previous = False`，否则会改到第 1 节。封面信息表（课程、班级、学号、姓名、日期）放在封面节，不要写进 Markdown 正文；脚本模板缺这些字段时先补模板/脚本再生成。先用 `tmp/test_*.md` 小样验证两节结构，再套正式文档。
7. **校验成品**：`python scripts/check_docx.py docs/<类型>/<文档>.docx --profile tech-doc --project "项目名"`（profile 必须与转换时一致，否则报的差异是假的）。
8. **批量转换**：`python scripts/build_docs.py docs --project "项目名" --profile tech-doc`，转换后自动逐篇校验。
9. **Word 手工步骤**（脚本不做）：补封面（未用后处理脚本时）、更新目录域（F9；已写 `updateFields` 时 Word 打开会提示更新）、检查分页与图表位置、另存 PDF。
10. **交付前验收**：按 `references/06-验收检查清单.md` 逐项勾选，并执行下方「Verification」的结构化断言；回复中报告 sections 数、正文页码起始值、TOC 域是否存在三项。

## 命令速查

下表按仓库写法（`python scripts/x.py`）列；`pip install word-doc-pipeline` 之后把每行开头换成对应的 `wdp-profile` / `wdp-md2docx` / `wdp-check-md` / `wdp-check-docx` / `wdp-build-docs` / `wdp-fill-template` / `wdp-selftest`，参数完全一致。

| 命令 | 作用 |
| --- | --- |
| `python scripts/profile.py --list` / `--show <名>` / `--check <名>` | 列出、展开、校验 profile（含缺字体提示与未核实项清单） |
| `python scripts/md2docx.py <in.md> <out.docx> [--profile 名] [--toc|--no-toc] [--project 名称] [--no-header] [--no-footer] [--page-size A4|B5|16K|Letter]` | 单篇转换；省略 `--profile` 用默认 profile，行为与改造前一致 |
| `python scripts/check_md.py <md 或目录>... [--profile 名] [--all]` | 检查禁用语法、图注表注、图片缺失/宽度、图号连续性（按 profile 的编号方案） |
| `python scripts/check_docx.py <docx 或目录>... [--profile 名] [--project 名称]` | 按 profile 期望值检查纸张、边距、页眉页码、图片宽度、三线表、正文字体行距、标题、目录域 |
| `python scripts/build_docs.py <docs 目录> [--profile 名] [--toc|--no-toc] [--project 名称] [--include "*.md"] [--skip-suffix ...] [--dry-run] [--no-check]` | 批量转换并校验 |
| `python scripts/fill_template.py <模板.docx> [<正文.md> <输出.docx>] [--profile 名] [--vars 变量.toml] [--var 键=值 ...] [--list] [--strict]` | 模板接管：替换 `{{占位符}}` 并把正文注入 `{{正文}}` 锚点（版式完全沿用模板）；只填变量时可省略正文与输出 |
| `python scripts/selftest.py` | 管线自检：用示例文档与反例跑完整链路，40 项断言；改过脚本后先跑它 |

项目内若有 `scripts/finalize_docx.py`（本项目的封面/目录后处理脚本），用法为 `python scripts/finalize_docx.py <docx> --cover --toc --title "文档标题" --subtitle "分册名"`；它不属于本 Skill 的 pip 命令，迁移项目时要连同脚本一起复制。

`check_md.py` / `check_docx.py` 存在错误时退出码为 1，可直接用于 CI 或提交前拦截。`check_docx.py` 遇到 profile 中 `verified = false` 的块只给警告，不判失败。

## 硬性格式（默认 profile：ug-thesis-bit）

以下是默认 profile 的取值，与改造前脚本完全一致；换 profile 后以那份文件为准。

- 纸张 A4（21.0×29.7cm），上下边距 2.54cm、左右 3.18cm；python-docx 默认是 Letter，必须显式设置。
- 正文：宋体小四 12pt，西文/数字 Times New Roman，固定行距 22 磅，首行缩进 2 字符，两端对齐。
- 标题：一级黑体三号 16pt 不加粗、二级黑体小三 15pt 不加粗、三级黑体小四 12pt 加粗；段前段后各 0.5 行、无缩进。四级标题默认写作 `**4.4.1 标题**` 加粗段落；profile 定义了 `[[headings]] level = 4` 时（如 `thesis-bit`）`#### 4.4.1 标题` 生成真正的标题 4。
- 图注/表注：宋体小五 9pt、居中；默认图注在图下、表注在表上（`numbering.figure.caption` / `numbering.table.caption` 可改为 `above` / `below`）；按章编号「图 4-1 说明」「表 4-1 说明」，附录可用「图 A-1」，章号连接符取 `numbering.*.sep`。
- 三线表：上下框线 1.5 磅、表头下框线 0.75 磅、无竖线与内横线、表头加粗、跨页重复标题行；表内文字 10pt。
- 图片：嵌入式、最大宽 14.5cm；图片段落 1.5 倍行距（固定行距会裁切图片），图注行距仍随正文。
- 页眉可选项目名（宋体小五）；页码位置由 `header_footer.page_number.position` 决定：`footer-center`（页脚居中「- 1 -」）、`header-right`（页眉文字靠左、页码靠右）、`odd-even-outside`（奇偶页外侧，公文用）。
- 封面不进入 Markdown：封面可由 Word 手工排版，也可用项目内 `scripts/finalize_docx.py --cover --toc` 生成（封面信息表 + 目录域）。用后处理脚本时，封面/目录与正文必须是两个 section：第 1 节不设页眉页脚，第 2 节设页眉页脚并 `w:pgNumType w:start=1` 从 1 编号；`word/settings.xml` 写 `w:updateFields`。
- 生成标记：`md2docx.py` 把 profile 名、页面尺寸、是否输出页眉/页脚/目录等写进 docx 的 `docProps/custom.xml`（`wdp_*` 属性）。`check_docx.py` 据此区分「profile 要求而没有」与「生成时用 `--no-header/--no-footer/--no-toc` 显式关闭」，并拒绝拿错 profile 校验。

## 资源导航

| 资源 | 何时读取 |
| --- | --- |
| `profiles/ug-thesis-bit.toml` | 默认版式；要知道某个数值从哪来、想微调时 |
| `profiles/tech-doc.toml` | 技术文档版式；也是「用 base 继承改少量项」的范例 |
| `profiles/thesis-bit.toml` | 学位论文版式：装订线 1.0cm、镜像边距、章前奇数页分节、四级标题、罗马前置页码 |
| `profiles/cn-gov.toml` | 党政机关公文（GB/T 9704—2012）：22 行 × 28 字网格、仿宋_GB2312 三号、全线表、奇偶页外侧「— 1 —」页码 |
| `references/01-文档工程与目录约定.md` | 规划 docs 目录、md/docx/pdf 成对规则、提交版命名、文档间变更传播 |
| `references/02-Word格式规范.md` | 调整排版参数、核对字体字号段落图表规格、解释 profile 键与规范条款的对应 |
| `references/03-Markdown写作约束.md` | 写文档前；查某语法是否支持、禁用语法如何替代 |
| `references/04-图表与表格规范.md` | 画图、截图、编号、写图表注、维护图表绘制说明时 |
| `references/05-工具链与环境.md` | 第一次安装依赖、换机器、排查 python-docx/字体/PDF 工具问题 |
| `references/06-验收检查清单.md` | 每次转 docx 后、导出 PDF 前、提交前 |
| `references/07-模板接管.md` | 单位给了 .docx 模板（实验报告、课程设计、申请书、申请表）、版式藏在模板里时：占位符与正文注入的做法、限制与验收 |
| `docs/document-type-specs.md` | 想新增文档类型、比较各类文档的版式差异与实现难度时 |
| `docs/profile-decisions.md` | 想了解 profile 字段设计、分期规划与取舍理由时 |
| `examples/示例文档.md` | 需要可转换的最小样例，验证脚本是否正常 |

## 脚本接口要点

- `md2docx.py` 支持的 Markdown 子集：`#/##/###`（profile 定义了 level 4 时还有 `####`）、管道表格、`-`/`1.` 列表、`**加粗**`、`---`、`![图注](images/figX-Y.png)`、表格上方 `**表 x-x 说明**`。表注与表格之间允许空行；其余不支持语法会告警或退化，不会中断转换。
- `md2docx.py` 只管正文与（可选）目录前置节；封面不在 md 中，未用后处理脚本时需在 Word 手工排版，重新生成 docx 后要重新补封面/目录。项目内 `finalize_docx.py` 可把封面、目录域与正文分节一起补上（见「Steps」第 6 步）。
- 目录：`--toc`（或 profile 的 `structure.toc = true`）生成「目录」前置分节 + TOC 域，正文另起一节并从 `body_start_at` 重新编号，前置节页码按 `front_numbering` 设置。域内容仍需在 Word 中更新；重新生成 docx 会重建空域。若改用项目内 `finalize_docx.py --toc` 补目录，不要再给 `md2docx.py` 加 `--toc`，避免两个目录域。
- `check_docx.py` 从同一份 profile 推导期望值：字体、字号、行距、边距、图表规格随 profile 变化；不传 `--project` 时不校验页眉文字，页眉项目名也可由 `DOC_PROJECT_NAME` 提供。
- `build_docs.py` 递归查找 md，跳过 `资料/`、`附件/`、`.git/`、`node_modules/` 与工作笔记后缀；`--dry-run` 先看清单。
- `fill_template.py` 用于「版式藏在单位模板里」的文档（实验报告、课程设计、申请书、申请表）：读入既有 .docx，替换 `{{占位符}}`（正文/表格/页眉页脚），把 Markdown 正文渲染进 `{{正文}}` 锚点；页面、页眉页脚、页码、封面、目录全部沿用模板，只有正文段落排版按 `--profile`。产物带 `wdp_mode = template` 标记，`check_docx.py` 据此跳过版式校验。变量文件里的中文键要加引号：`"姓名" = "张三"`。
- `selftest.py`：30 秒跑完的管线自检（编码、表格、页眉页码、图注位置、目录深度、模板接管、批量构建），改过 `scripts/` 之后先跑它——它失败说明是脚本坏了，不是文档坏了。
- 编码：所有读取 Markdown 的入口（`md2docx.py`、`check_md.py`、`fill_template.py --vars`、项目内后处理/批处理脚本）一律用 `encoding='utf-8-sig'`，不要用 `encoding='utf-8'`；`utf-8-sig` 对无 BOM 文件同样安全。`check_md.py` 对带 BOM 的 md 会报错提醒另存为「UTF-8 无 BOM」；`md2docx.py` 对非 UTF-8 直接报错退出（退出码 2）。写回 md 默认用 `encoding='utf-8'` 去 BOM，除非项目明确要求保留。

## Verification（交付前结构化验收）

`check_docx.py` 验版式，不验封面/目录两节结构与域；交付前另跑以下断言，并把结果写进回复。

验收清单：

1. 首个一级标题是 `Heading 1`，文本不以 U+FEFF 开头；`Heading 1` 数量与 md 中 `#` 标题数一致。
2. 恰好 2 个 section：第 1 节 hdr/ftr 为空、`pgNumType` 为空；第 2 节 hdr 含文档标题、ftr 含页码文本（如 `- 1 -`）、`pgNumType` 为 `['1']`。
3. `word/document.xml` 至少有一个 `TOC \o` 域；`word/settings.xml` 含 `updateFields`。
4. 第 2 节页脚 XML 含 `PAGE` 域（`w:instrText` 或 `w:fldSimple` 的指令为 ` PAGE `）。
5. `word/media/` 文件数等于 md 中实际图片数（必须排除 `word/media/` 目录项，否则会多 1）。
6. 分节位置正确：`sectPr` 段落位于目录最后一段与正文首个 H1 之间（`prev` 是目录末段，`next` 是 H1）。
7. 回复中报告三项结论：sections 数、第 2 节页码起始值、TOC 域是否存在。

对应命令（把路径换成实际文档）：

```bash
# 1. BOM 与首行
python -c "p=r'docs/<类型>/<文档>.md'; print(open(p,'rb').read(3)); print(open(p,encoding='utf-8-sig').readline().rstrip())"

# 2. 一级标题样式与数量
python -c "from docx import Document; d=Document(r'docs/<类型>/<文档>.docx'); hs=[p for p in d.paragraphs if p.style.name=='Heading 1']; print('H1',len(hs)); [print(i,repr(p.text[:60])) for i,p in enumerate(hs[:3])]"

# 3. sections、pgNumType、页眉页脚文本
python -c "from docx import Document; p=r'docs/<类型>/<文档>.docx'; d=Document(p); print('sections',len(d.sections)); [print(i,'start',s._sectPr.xpath('./w:pgNumType/@w:start'),'hdr',repr(' | '.join(x.text for x in s.header.paragraphs)),'ftr',repr(' | '.join(x.text for x in s.footer.paragraphs))) for i,s in enumerate(d.sections)]"

# 4. TOC 域与 updateFields
python -c "import zipfile; p=r'docs/<类型>/<文档>.docx'; z=zipfile.ZipFile(p); x=z.read('word/document.xml').decode('utf-8'); print('TOC',x.count('TOC \\o'),'updateFields',z.read('word/settings.xml').decode('utf-8').count('updateFields'))"

# 5. 页脚 PAGE 域
python -c "import zipfile; p=r'docs/<类型>/<文档>.docx'; z=zipfile.ZipFile(p); [print(n, z.read(n).decode('utf-8').count('PAGE')) for n in z.namelist() if n.startswith('word/footer')]"

# 6. 图片计数
python -c "import zipfile,sys; print(len([n for n in zipfile.ZipFile(sys.argv[1]).namelist() if n.startswith('word/media/') and not n.endswith('/')]))" "docs/<类型>/<文档>.docx"

# 7. 分节符位置
python -c "from docx import Document; from docx.oxml.ns import qn; d=Document(r'docs/<类型>/<文档>.docx'); ps=d.element.body.findall(qn('w:p')); print('paras',len(ps)); [print('sect at',i,'prev',repr(ps[i-1].text),'next',repr(ps[i+1].text)) for i,p in enumerate(ps) if p.find(qn('w:pPr')) is not None and p.find(qn('w:pPr')).find(qn('w:sectPr')) is not None]"
```

## 报错怎么处理

先分清三类：`profile.py` 报错 = 配置写错（改 toml）；`check_md.py` 报错 = Markdown 源文件的问题（改 md）；`check_docx.py` 报错 = 产物与 profile 不符（多半是 profile 传错，或生成时加了 `--no-header/--no-footer`）。拿不准时先跑 `python scripts/selftest.py`：它挂了是脚本的问题，它过了再查文档或配置。

| 报错 | 含义 | 处置 |
| --- | --- | --- |
| 「文件带 UTF-8 BOM」 | 记事本/旧编辑器写了 BOM；转换脚本用 `utf-8` 读取会把 BOM 留在首行，首个 H1 被吞成 Normal | 另存为「UTF-8 无 BOM」，或把读取改为 `encoding='utf-8-sig'` 后重转；用段落样式抽查首标题 |
| 「该行 N 列，表头 M 列」 | 单元格里写了裸竖线（没转义），或漏写单元格 | 竖线一律写成 `&#124;`（HTML 实体，源文件里就按字面写）；列数确实不同就补齐 |
| 「缺少分隔行」 | 表头下一行不是由短横与竖线组成的分隔行 | 表头下补一行分隔行：短横之间用竖线与空格隔开，例如三列表就是三个 `---` |
| 「表格上方缺少表注」 | 表注没写在表格正上方 | 把 `**表 x-x 说明**` 移到表格前一行 |
| 「页码域缺失」 | 生成时用了 `--no-footer`，或 profile 与转换不一致 | 用同一 profile 重新生成 |
| 「文档由 profile「X」生成」 | 校验时 profile 传错 | 换回生成时那份 |
| 「页面 17.60×25.00cm，应为 A4…」 | 纸张不符：B5 文档用了 A4 profile 校验 | 两边用同一 profile；`--page-size` 只在生成时用 |
| 「未知字段 … start_at」 | 用了已合并的键 | 起始页码改写 `structure.body_start_at` |
| 「未实现」 | schema 里有、本版没实现 | 按提示改用已支持的取值 |
| 「不是合法 TOML」 | 中文键没加引号，或文件不是 UTF-8 | 写 `"姓名" = "张三"`，另存 UTF-8 |
| `ReplaceFileW EIO (Win32 1175)` | `edit` 工具写盘失败：文件被 Word/同步盘/杀软占用，或路径过长 | 别连着重试；用 Python 以 `utf-8-sig` 读、`replace` 改、`utf-8` 写回（去 BOM），先打印命中计数再重跑转换与验收 |

## 新增或调整文档类型

集中在 `profiles/*.toml`，不碰脚本：

1. `cp profiles/ug-thesis-bit.toml profiles/<新类型>.toml`，或写 `base = "ug-thesis-bit"` 只覆盖差异项（参考 `tech-doc.toml`）。
2. 按文档类型改各段：
   - `[page]`：纸张、四边距、页眉页脚距、`different_first_page`；
   - `[body]`：中西文字体、字号、行距（`mode = "fixed"` 或 `"multiple"`）、首行缩进、对齐、图片最大宽；
   - `[[headings]]`：1–4 级标题的字体、字号、加粗、段前后（写 `level = 4` 才会启用真四级标题）；
   - `[table]`/`[figure]`：三线表或全线表（`style = "grid"`）、线宽（`border.outer/header/grid`）、表内字号、图表注字体字号；
   - `[header_footer]`/`[structure]`：页眉文字规则与开关（`header_enabled`）、页码格式（`dash`/`emdash`/`plain`/`cn`/`roman`）与位置（`footer-center`/`header-right`/`odd-even-outside`）、目录与前置页码、章前分节（`chapter_break` 与 `chapter_level`）；
   - `[body.grid]`：公文「每页 N 行 × 每行 M 字」网格（`lines`/`chars`），须配 `line_spacing = { mode = "grid" }`；
   - `[fonts.fallback]`：缺字体时的替换链；
   - `[numbering]`：图表编号方案（`numbering.figure.scheme` / `numbering.table.scheme` = `by_chapter` 或 `continuous`）、章号连接符 `sep`、图注表注上下位置 `caption`；`max_depth` 决定目录收录到第几级标题；`[page]` 的 `gutter`/`mirror` 管装订线与镜像边距。
   - `[special]`：签字页、印章留白、金额大写等要素开关（不影响图表编号）。
3. 尚未对照国标或校规核实的块写 `verified = false`，转换与校验会提示而不报错。
4. `python scripts/profile.py --check <新类型>` 确认字段、枚举值、字体都通过。
5. 同步 `references/02-Word格式规范.md` 中对该类型的描述，并在 `docs/profile-decisions.md` 记下取值依据。

## Pitfalls（已知坑）

- BOM 会把首个标题吞成 Normal 段落：md 以 `b'\xef\xbb\xbf'` 开头时，用 `encoding='utf-8'` 读入会把 U+FEFF 留在首行，`# 标题` 不再匹配 H1，转换后第一段是 `Normal` 且文本带不可见 BOM。所有读取 md 的入口统一 `encoding='utf-8-sig'`；它同样能读无 BOM 文件。改完重转，用 `docx` 段落样式抽查确认首个 H1 是 `Heading 1`。
- 封面/目录与正文两节：只在第 1 节设页眉页脚、或只加 `w:pgNumType` 而不分节，都会让封面目录带页码或正文不从 1 开始。做法是正文首个标题前插带 `w:sectPr` 的分节段落；第 1 节 header/footer 保持空，第 2 节先 `is_linked_to_previous = False` 再设页眉页脚并写 `w:pgNumType w:start='1'`；`word/settings.xml` 写 `w:updateFields`，Word 打开时才会提示更新 TOC。先用 `tmp/test_*.md` 小样验证 `sections 2`、第 1 节 hdr/ftr 为空、第 2 节 start `['1']`，再套正式文档。
- 用项目内 `finalize_docx.py --toc` 补目录时，不要再给 `md2docx.py` 加 `--toc`：两处都会生成目录域/前置节，成品会出现两个目录或空页。封面信息表也不要写进 Markdown 正文，否则会跟着正文分页、丢失封面版式。
- Windows 上 `edit` 工具写盘可能报 `ReplaceFileW EIO (Win32 1175)`（文件被 Word/同步盘/杀软占用或路径过长）。不要连续重试：用 Python 以 `utf-8-sig` 读、`str.replace` 改、以 `utf-8` 写回（去掉 BOM），先打印替换计数确认命中，再重跑转换/验收；若文件必须保留 BOM，最后用 `utf-8-sig` 写。
- 表注必须独占一行且以 `**表 x-x` 开头；普通加粗段落不会被当作表注。表注一律写在表格**上方**，`numbering.table.caption` 只决定渲染到表格上方还是下方；写在表格下方的会被当成普通加粗段落并告警。
- 表格单元格内不支持换行与合并单元格；单元格内容里的竖线要写成 `&#124;`，列数与表头不一致时脚本按表头补齐/截断并告警（`check_md.py` 会直接报错），需要复杂表格时拆表或改为列表。
- 表格必须有 `| --- | --- |` 分隔行，否则不被识别为表格、会按正文输出（`check_md.py` 会告警）。
- 图片路径相对 md 文件解析；图片缺失只告警并跳过，转换不会失败，需看 stderr。
- 固定行距会裁切行内图片，图片段落已自动改为 1.5 倍行距，勿手动改回。
- 生成的 docx 中页脚页码是 Word 域，首次打开或打印前需更新域；目录同理。
- 本机缺字体时按 `[fonts.fallback]` 替换并告警（如 `仿宋_GB2312` 缺失退到宋体），字形会变，正式提交前应在装有该字体的机器上复核。
- 转换与校验必须用同一个 `--profile`，否则校验报的差异不是文档的问题；脚本已把 profile 名写进 docx（生成标记），不一致会直接报错。
- 开启 `page.mirror`（镜像边距）后，Word 会让新节从右页开始，正文前可能多一张不带页码的空白页，属正常装订版式；`page.gutter`（装订线）会压缩版心宽度。
- 公文网格（`body.line_spacing.mode = "grid"`）不能只写 `w:docGrid`：实测 Word 只把它当字符格，行高仍由段落行距决定，只写网格时每页只有 17 行；脚本会同时写固定行距（版心高 ÷ 行数），两者缺一不可。
- 段前段后必须显式为 0：python-docx 默认模板的 `docDefaults` 带 `w:after="200"`（10 磅），不清掉会把公文行高顶成 39 磅；脚本现在总是写 `w:before="0" w:after="0"`。
- 设置 `structure.chapter_break` 后每章前有分节符：分节会克隆上一节的 `w:pgNumType`，脚本已清掉以保证页码连续，改脚本时不要丢这段。
- `check_docx.py` 与本节结构化断言只能发现版式/结构错误，封面版式、图表位置、孤行孤页仍需人工目视。
