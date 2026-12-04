---
name: restore-humanized-article
description: 降AI（Phrasly、CleverHumanizer 等改写工具）之后的文章还原与知识复核，适用于任何行业的文章。把降AI后的 DOCX/文本套回写作 Skill 原文 DOCX 的结构（H1/H2/H3、列表、表格、图片、FAQ、加粗关键词链接），用当时的 10_写作记录（资料包 K#/R#、原引用表）逐条找回被改错、说过头或丢失限定条件的知识点，只输出保留降AI语气的最小改动版 DOCX 与质量报告；质量闸门通过后直接定稿收尾，将该版设为本篇正式写作记录（原文版永久归档到 `_原文版/`）并更新文章台账（除非用户明确要求“先不定稿”或使用 `--format-only`）。用户说降AI后/humanized/Phrasly/CleverHumanizer 改写后要恢复知识库引用、恢复结构或链接、重做引用表、检查降AI有没有改坏事实时使用。不用于写新文章（用写作 Skill）、建库（用 compile-enterprise-knowledge）或独立 Faithfulness 审核（用 deepeval-article-audit）。
---

# 降AI文章还原与知识复核

写作 Skill 按 compile-enterprise-knowledge 的 `references/writer-guide.md` 写出原文 DOCX，并在 `<知识库>/04_文章任务/10_写作记录/<task_key>/` 留下 `大纲.md`、`资料包*.md/json`、`引用表.md`、`引用追溯.md`、`核对提示.md`。原文拿去 Phrasly、CleverHumanizer 之类工具降AI 后，通常会：

- 丢结构：没有标题样式、列表、表格、图片，全文加粗，链接消失，H1 被改；
- 丢知识：引用表原话全部对不上；还有句意走样（范围扩大、方向说反、“may”变“will”）、限定条件被删（版本/型号范围、适用工况、前提条件）、专业术语被换成近义词（DN50 → 2-inch、PTFE → Teflon、型号名被泛化）、引入资料包里没有的新说法（凭空出现的数字、单位、频段、认证）。

本 Skill 以**原文 DOCX 为骨架**、**降AI文字为血肉**、**当时的资料包为准绳**，做出可交付的还原稿，并把写作记录更新成与交付稿一致。它不针对任何行业或文章写死规则：结构、图片、链接按原文 DOCX 原样还原；知识以每篇自己的资料包和引用表为准；提醒规则用通用模式加上每篇 `大纲.md` 的关键词自动适配（见文末“跨行业通用”）。

给人看的说明和可复制的 Prompt 在 [README.md](README.md)。脚本：`scripts/restore_article.py`（只用 Python 标准库；核对调用 compile-enterprise-knowledge 的 `scripts/check_article.py`，自动在同级目录或 `~/.codex/skills/` 下找，找不到用 `--compile-scripts` 指定）。

## 范围与红线

- 只处理用户给的这一篇：原文 DOCX、降AI DOCX、对应的写作记录。不读别的客户知识库。
- 原文 DOCX、降AI DOCX 不改；还原稿另存为新文件（默认与降AI稿同目录）。
- 知识库里只写本篇写作记录目录（过程文件在 `降AI还原/<降AI文件名>/`，finalize 时更新记录本身和 `00_文章台账.md`）；正式知识、源资料只读。
- 事实只能来自本篇资料包（K#/R#）。不凭记忆补数字、型号、认证、承诺；资料包第三部分（口径避坑）的说法不写成确定事实；正文不出现“知识库/资料包（knowledge pack）”字样（降AI稿里提到的，换成第一人称 on file 说法，见第 3 步）；KUNGU 具名文件（如 transport and discharge guidance、FAQ section、overseas project checklist）可以原样保留；不写竞品。
- 保留降AI的语气和句子是目标之一：能改一个从句就不改整句，能改整句就不改整段。
- **必须走脚本，禁止自写替代脚本**：还原 DOCX 必须通过 `scripts/restore_article.py`（`prepare` → `decisions.json` → `build` → `finalize`）生成，严禁绕开脚本手写 `python-docx` / XML 重建脚本。
- **冲突与边界先确认再执行**：
  - 用户同时要求“其他内容不要改变”和“知识库复核/写回”时，明确告知两者互斥，请用户二选一（完整还原 vs `--format-only` 纯格式还原）；
  - 知识库里没有该篇 `10_写作记录` 时，不得套用别篇或伪造记录，确认后改走 `--format-only`；
  - 图片换底色/改图、新增原文不存在的超链接不属于本 Skill 职责，需明确边界、与还原拆开处理（且不要把页面底色当成图片底色）。

## 流程

### 1. 确认输入

需要：原文 DOCX（写作 Skill 交付的那份）、降AI稿（DOCX，或 `.txt`/`.md` 纯文本，或用户直接粘在聊天框里的降AI长文本）、知识库路径或写作记录目录。用户实际可能传入带 `< >`/引号的路径、文件夹路径（含中英文多份稿件或 Excel/图片）或 Windows 搜索框复制的 `search-ms:` 地址，脚本会自动清洗并按语言/文件名匹配对应文件；只有同一文件夹里存在多份无法区分的同语言稿件时再请用户确认。**如果用户没有传文件，而是直接在对话框里粘贴了降AI长文本**：AI 必须先将粘贴正文**逐字原样**（UTF-8、保留段落换行，严禁删改、缩写或漏行）落盘为 `<原文所在目录>/<原文名>-降AI.txt`（若落盘到过程目录，则 `build` 时必须显式传 `--out-dir <原文所在目录>`，防止成品 DOCX 掉进临时目录），同时检查段落换行未丢失、文末未疑似被聊天框截断，再把该 `.txt` 路径传给 `restore_article.py prepare --humanized`，绝不允许因此绕开脚本。标题可能被降AI改得面目全非，找记录时以原文 H1 / `大纲.md` 的 `title_or_topic` 为准（交付稿标题仍默认保留降AI文字，见第 2 步）；脚本用原文 H1 在 `10_写作记录/*/大纲.md` 里反查记录，查不到或多于一个时让用户指定 `--record`（若确实没有写作记录或用户只要纯格式还原，在 `prepare` 加 `--format-only`）。

### 2. prepare：对齐与工作单

```bash
python scripts/restore_article.py prepare --original "<原文.docx>" --humanized "<降AI.docx>" --vault "<知识库>"
# 或 --record "<知识库>/04_文章任务/10_写作记录/<task_key>"
```

生成 `<写作记录>/降AI还原/<降AI文件名>/`：

- `工作单.md`：原文逐单元（段落、列表项、表格单元格、标题）对齐到的降AI文字，以及该单元原引用的 K#/R# **资料原文**；标出“没对上 / 对上多段 / 含链接 / 含图片 / 大纲标题 / 标题丢了大纲关键词 / 丢了术语或数字 / 新增绝对范围词 / 提到资料或来源”。
- `decisions.json`：需要你逐条决定的单元（有原引用、含链接、降AI里缺失的、被上述自动检查标出的），预填降AI文字，`status: 待处理`。
- `plan.json`：脚本内部用，不要手改。

已有 `decisions.json` 时不会覆盖，确要重来加 `--force`。原引用表取自 `_原文版/`（finalize 过）或记录目录本身。

自动规则（标题）：**默认所有标题（H1、`大纲.md ## 大纲` 列出的 H2/H3、FAQ 问句、大纲外小标题）都保留降AI文字**，只沿用原文的标题样式和层级。原文标题含 `大纲.md` `keywords` 里的关键词、而降AI标题丢了时，该标题进入 `decisions.json`（标“标题丢了大纲关键词”），只在降AI标题里补回关键词，其余措辞不动，**严禁整句换回原文标题**——写作 Skill 的大纲标题多是祈使句模板（“Start with …”“Check whether …”“Make a go/no-go decision …”），整句回滚会让 AI 率大幅回升。确需锁定（SEO/记录对账要求标题与大纲一致）时，`prepare` 显式加 `--lock-headings h1`（只锁 H1 = `title_or_topic`）或 `--lock-headings outline`（H1 + 大纲 H2/H3 沿用原文，旧行为）。

### 3. 逐条核对并填写 decisions.json（核心，AI 判断）

先通读 `工作单.md`，核对对齐：段落被拆开或合并时，以原文单元为准把属于它的降AI文字放进 `minimal`。然后对 `decisions.json` 每个单元：

1. **对照资料原文判断降AI文字**：保持 / 丢了限定条件 / 改错或说过头 / 缺失。
2. **写 `minimal`（必须以 `降AI` 文字为底稿做词/短语级微调，目标正文重合度 ≥ 85%）**：
   - 能改一个词就不改从句，能改从句就不改整句；**严禁顺手重写未出错的句子、润色成 AI 腔或抄回原文**。
   - **严禁同义词回滚**：降AI工具靠把高频词和模板句式换成低频同义表达来降AI（如 `unloading ↔ discharge`、`lifting ↔ hoisting`、`confirmed ↔ validated`、`preliminary ↔ early`、`Only when ... ↔ Confirm ... before ...`），换回原文措辞会让 AI 率大幅反弹。**只要不改变事实边界、不改错型号/规格/材质/标准，一律保留降AI原词和原句式**。
   - **不要把原文里本没写的资料包长句在还原阶段新塞进正文**：只在降AI确实说错或漏关键限定时，补最小限定词/短语。
   - **提到资料包的降AI句：只换资料包短语，换成第一人称 on file 说法，每处说法不同，其余一字不改**：只处理明确提到资料包的短语——knowledge pack / the pack / our available knowledge pack / “no information in the pack”。示例：“in our knowledge pack” → “on our files”；“within our knowledge pack” → “that we have on file”；“within our available knowledge pack” → “we currently have on file”；“There is no information in the pack on …” → “We have nothing on file as yet on …”。**同一替换说法全文不得重复使用**（质量报告会提醒）。**严禁整句删除**，**严禁改写成第三人称中性句**（“As noted by KUNGU”“KUNGU has not yet confirmed …”“in line with the agreement”），**具名的 KUNGU 文件原样保留、不要替换**（“As noted in the transport and discharge guidance”“Although the FAQ section highlights”“within the overseas project checklist”）。实测（P-007，同一检测器）：降AI稿 13.5%；删掉 4 处资料包提法 44.7%；只把这 4 处换成不同的 on file 说法 14.5%（再加 3 处小事实修正仍 14.5%）；若把 transport and discharge guidance、FAQ section、overseas project checklist 也换成 “what we have on file”（同一说法重复约 7 次）升到 29.9%；改成 “As noted by KUNGU”“KUNGU has not yet confirmed …” 这类第三人称中性句也会回升。
   - **补限定条件必须借用降AI句已有的词和结构**：把限定词/从句并进原句（如在原句末加 “…, depending on the order” 或改动词 “will” → “may”），**不要另起独立的短祈使句或模板句**（如 “Do not assume these are standard K1 fittings.”“Responsibilities will differ depending on the order.”），也不要随手加 “as agreed”“in line with the agreement” 这类干净的套话。降AI句里 “in line with this guidance” 这类具名文件说法原样保留，不顺手改成别的限定。
   - **降AI只是同义换词且事实和限定条件都完整时，一字不改保留降AI原文**，只从降AI原文摘句填入 `cites`，`fixed` 保持 `false`。
   - 确实有问题时，只在降AI句子上做最小修改：改正错误、补回限定条件（版本/型号范围、平台或材质、适用工况、前提条件、数量、条件语气）、换回原文的专业术语和型号、把原文链接的**锚文本原样**自然写进句子（脚本按锚文本自动挂回原链接，找不到会报错）；降AI里缺失的单元用降AI语气重写一句；只有个别段落被降AI改得完全无法局部修补时，才在 `minimal` 里对该单段回退原句并在 `note` 注明。不加资料包没有的新事实。
3. **`fixed`**：只有确实出现事实说反、范围扩大、丢关键限定、专业型号/材质错换或无条件承诺语气时才设 `true`（用于质量报告的保真度阈值统计，单段尽量保持 `≥ 75%` 重合度）。只是挂链接、不改知识就保持 `false`。
4. **`cites`**：从 `minimal` 里**逐字摘**承载事实的原话，标资料编号，格式 `[{"quote": "...", "ids": ["K19", "R35"]}]`。尽量覆盖该单元原引用的全部编号（质量报告会列出丢失的编号）。
5. **`note`**：一句中文理由（如“K12：只覆盖 DN50–DN300，降AI写成 all sizes”“K31：PTFE 被换成 Teflon，换回”）。
6. `status` 改为 `已核对`。

prepare 已自动把以下降AI常见问题标进工作单并列入 decisions：

- **丢了术语/数字**：原文该段有、降AI没有的型号、规格、带数字的参数、缩写、专有名词和 `大纲.md` 关键词。逐个判断：被换成近义词或删掉的专业术语一律换回；只是同义改写（如 LAN ↔ local network）可以保留。
- **新增绝对范围词**：原文该段没有的 all/every/any + 产品类名词（通用名词加上本篇关键词的中心词，如 valves、kiosks、panels）、always / never / guaranteed / 100% 等（否定句不报）。有资料支撑可保留（在 note 写依据），否则改回原文的限定说法。
- **标题丢了大纲关键词**：只在降AI标题里补回关键词（可调整一两个词让语法通顺），其余保留降AI措辞。
- **提到资料包**：降AI句里出现 knowledge pack / the pack / material pack 等。按上面规则只把资料包短语换成第一人称 on file 说法（每处不同），不删、不改成第三人称；guidance / FAQ section / checklist 等具名文件不标、不改。
- 不强制统一英式/美式拼写（如 `analyse` vs `analyze`），避免因改拼写诱发过度重写；仅在原词引发歧义时再改。

还要扫一遍**不在 decisions 里的单元**：降AI可能引入新数字、单位或更确定的语气（“will”“ensures”）。需要改的，照同样字段在 `decisions.json` 里新增该单元（键为单元编号）。

词数超出 `大纲.md` constraints 时，优先删降AI加进来的空话、套话和重复过渡句，不删事实和限定条件；不在 decisions 里的单元也可以照同样字段加进来精简。

### 4. build：生成最小改动版 DOCX + 质量报告

```bash
python scripts/restore_article.py build --work "<写作记录>/降AI还原/<降AI文件名>"
```

输出（默认与降AI稿同目录）：`<降AI文件名>-还原.docx`。以原文 DOCX 为模板逐段只替换文字，所以样式、标题层级、列表、表格、页面设置、页眉页脚、链接关系与原文完全一致；**图片**（独立成段的、和图注同段的）、文本框、书签和**原稿自带批注**（`word/comments.xml`）原样保留在原位置，`word/media` 里的图片文件和图片 alt 文本不动。

过程目录里写：`引用表.md`、`引用追溯.md`、`核对提示.md`、`质量报告.md`、`修改说明.md`（相对降AI稿改了哪些单元、为什么）。

**质量闸门**（`质量报告.md`）：标题保留降AI文字（整句回滚成原文标题为 ❌；用 `--lock-headings` 时改为检查锁定标题）；原文标题里的大纲关键词在还原标题里都还在；图片、媒体文件、文本框、表格、批注数量与原文一致；链接数量、锚文本、目标与原文一致且不指向联系页；引用表全部通过；硬事实覆盖 100%；没有“资料包里没有 / 口径避坑 / 竞品”；原文知识点编号无丢失；词数在 `大纲.md` constraints 范围内；**降AI保真度（正文与降AI重合度 ≥ 85%，非知识修改段 ≥ 85%；知识修正段 < 75% 会标 ⚠ 提醒检查同义词回滚）**。另给“与降AI版文字重合度”（越高越接近降AI稿），以及 ⚠ 提醒（不挡交付，逐条看完再交）：关键词出现次数（还原/原文）、丢失的术语/型号/数字、新增绝对范围词、正文仍提到资料包、重复的 on file 替换说法、整句删掉的降AI句（应改写保留）、新增独立短句/模板句（限定条件应并进原句）。

有 ❌ 就回到第 3 步改 `decisions.json` 再 build，直到除词数外全部通过；词数超出或丢失编号确属有意（如降AI删掉的冗余句），在汇报里说明。

### 5. finalize：默认直接定稿收尾（设为正式写作记录）

`build` 质量闸门通过后，**不要停下来等用户第二次口令确认**，直接在同一轮执行 `finalize`（仅当用户明确要求“先不要定稿 / 先不定稿”，或本次走 `--format-only` 纯格式还原时跳过此步）：

```bash
python scripts/restore_article.py finalize --work "<过程目录>"
```

- 第一次：把记录目录里原文版的 `引用表.md / 引用追溯.md / 核对提示.md` 归档到 `_原文版/`；以后再 finalize（如交付前在 Word 里又手改过，按 `finalize --work "<过程目录>" --docx "<最终.docx>"` 重新收尾），把当前版归档到 `_历史/<时间>/`，`_原文版/` 永远保留原文版。
- 用还原版的 `引用表.md` 覆盖记录目录的 `引用表.md`，对最终 DOCX 重跑 `check_article.py --task 大纲.md`，更新 `引用追溯.md`、`核对提示.md` 和 `00_文章台账.md` 的覆盖率。
- 在 `大纲.md ## 交付记录` 追加一行：交付稿路径、降AI来源、引用通过数与覆盖率、归档位置（同一交付稿再次 finalize 时替换那一行，不重复追加）。

### 6. 汇报

告诉用户：交付稿路径；修正了哪些知识点（按 K#/R# 简述）；质量闸门结果；已完成定稿收尾（`00_文章台账.md` 覆盖率及 `_原文版/` 归档状态；若后续在 Word 里手改过可用最终 DOCX 重跑收尾）；仍需人工确认的事项（如全文加粗以外的手工排版、词数、丢失但有意删去的编号）。要正式记入文章支撑（manage-article-knowledge）时，建议另用 deepeval-article-audit 做独立语义审核——`check_article.py` 只核原话在不在、数字和编号对不对。

## 常见情况

- **无写作记录或用户只要纯格式还原**：使用 `prepare --original ... --humanized ... --format-only` + `build`（仅输出 `<降AI文件名>-格式还原.docx`，不做知识库复核与 `finalize`）；若用户明确禁止改句子且降AI改写了原锚文本，可在 `decisions.json` 对应单元写 `"anchor_overrides": {"原锚文本": "降AI稿现有词组"}` 以沿用原链接样式与目标。
- **用户直接在对话框粘贴降AI长文本**：先将粘贴内容逐字原样存为 `<原文所在目录>/<原文名>-降AI.txt`（UTF-8，保留换行；若存到别处则 `build` 时加 `--out-dir <原文所在目录>`），确认没有整篇粘成单行或被输入框截断后，照常走 `prepare --humanized <该txt>` → `build` → `finalize`。
- **降AI稿是纯文本段落**（无表格）或 .txt/.md：正常，脚本按顺序把表格单元格也对齐到段落。
- **降AI `.docx` 含残留 Markdown 星号**：`prepare` 会自动清理 `**`、`*`、`#`、列表符号，并保留 `M3*18T`、`100 * 200` 等技术星号。
- **原文末尾带 SEO 元数据表**：脚本自动识别并原样保留，不参与正文对齐。
- **降AI稿已有部分格式、链接或图片**：照样以原文为骨架；降AI稿里的格式和图片不沿用（图片以原文为准）。
- **原文有图片、图注、文本框、批注**：只含图片的段落不参与对齐、原样保留；图片和文字同段时图片留在原来的前/后位置，只换文字；文本框内容保持原文（工作单不列出），需要时人工在 Word 里改；原稿自带的 Word 批注（含批注内容与跨段起止位置）会保留在对应段落上（若原批注划中段内某几个词，改写后变为包住还原后的整段）。
- **原文段落内有多种字体格式**（如加粗引导词）：还原后统一成该段主体格式（字数最多的样式，避免开头加粗把整段刷粗），工作单会提示，交付前在 Word 里补。
- **同一篇降AI多次**：每份降AI稿一个过程目录，互不覆盖；finalize 哪个，记录就以哪个为准。

## 跨行业通用

脚本里没有任何行业、产品或客户的写死规则：

| 环节 | 怎么做到通用 | 效果取决于 |
| --- | --- | --- |
| 结构、图片、表格、链接 | 以原文 DOCX 为模板只换文字；标题按样式显示名识别（中文 Word 的 styleId “1/2/3”、德法西语标题样式、大纲级别都能认） | 基本无差异 |
| 段落对齐 | 词形重合 + 数字/缩写/型号重合 + 段落位置 + 长度，四者综合；不依赖专业词表，支持带重音字母等非英文字符 | 降AI工具是否大幅合并、拆分或重排段落：Phrasly 这类逐段改写几乎全对；大幅重写的工具会多出“没对上”，由 AI 在工作单里人工对齐 |
| 知识复核 | 以每篇自己的资料包（K#/R#）和原引用表为准 | 写作阶段引用表标得越全，复核越完整；参数、型号、标准密集的行业（阀门、机械、电子）脚本能自动核对的数字更多；以定性描述为主的行业（服务、面料手感、设计风格）更多依赖 AI 逐条判断，建议定稿后再跑 deepeval-article-audit |
| 丢失术语 | 通用模式：带数字的参数、全大写缩写、驼峰专有名词、程序文件名，加上本篇 `大纲.md` 关键词 | 普通名词术语（如 butterfly valve、twill weave）只有写进关键词才会被单独盯住，其余靠 AI 对照资料判断 |
| 绝对范围词 | 通用产品类名词 + 本篇关键词的中心词自动加入 | 同上 |
| 绝对范围词语言开关 | 英文规则；`大纲.md` 的 `target_language` 不是 en 时自动跳过 | 非英文文章只做结构、链接、对齐和引用核对 |
