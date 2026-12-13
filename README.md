# translate_paper.py：科研文献段落级翻译工作台

`translate_paper.py` 是 weekly-skill（科研文献翻译）的执行工具。它把翻译任务拆成两部分：

- **脚本做确定性的事**：读取案例，分段并给每段稳定段号和原文位置，维护并执行术语表，逐段核对数字、单位、公式、引用和图表编号，检测漏段、重复、错位，生成双语对照、核验报告和 result.json；
- **Agent 做翻译和语义判断**：逐批翻译、决定译名，回原文确认否定、情态、数量限定、因果、转折、条件和指代，说明原文残缺或有歧义的地方。

单文件，约 400 KB。文本工作流只用 Python 标准库，PDF 处理使用内嵌的版面引擎 1.0.1 以及下文列出的 PDF/OCR 依赖。

工具版本为 1.0.1。Poppler 路径会读入 UTF-8、传递加密件密码并对空文字层触发 OCR。重新导出时会保留用户对自动填充合同字段的手工修改。

---

## 1. 依赖

| 用途 | 依赖 | 缺失时 |
|---|---|---|
| 基本功能（docx/html/md/txt、case 分段、全部核验与输出） | Python ≥ 3.8，仅标准库 | — |
| PDF 版面解析 | 推荐 PyMuPDF（`pip install pymupdf`） | 依次退化到 pdfplumber、poppler `pdftotext`、pypdf；退化后续段合并与表格结构变弱，并在结果中写明 |
| 扫描件 / 无文字层页面 | `tesseract` 命令 + Pillow（numpy 可选，用于纠斜） | 无法 OCR 的页记为原文问题，相关段落不会被编造 |

环境变量：`TP_OUT`、`TP_WORK` 覆盖输出和工作目录；`PDF_SKILL_NO_PYMUPDF=1` 强制使用退化后端（测试用）。

## 2. 输入与输出

**输入（按顺序查找）**
1. `--case` 指定的 case.json；否则 `/input/case.json`（或 `/input` 下的第一个非术语表 JSON）。
2. task.md：case.json 所在目录或 `--input-dir` 下的 `task.md`。
3. 材料：case.json 里出现的文件路径，加上案例目录下的 PDF、图片、docx、html、md、txt、tex；文件名含 glossary/term/术语/词表 的 TSV/CSV/JSON/MD 视为术语表。也可以用 `--material a.pdf,b.docx` 直接指定。
4. case.json 自带分段时（对象列表，每项有 text/source/原文 等文本字段和 id/segment_id 等编号字段），直接按其段号翻译，不再重新分段。case.json 里的 glossary/terminology/术语表 字段会被读作锁定术语。
5. 语言：优先使用参数 `--src/--tgt`，其次是 case.json 的 source_language/target_language 等字段，再次是 task.md 中的“译为中文 / into English”等表述，最后根据材料文字检测（目标语言默认取另一种：英文材料译中文，中文材料译英文）。

**输出（默认 `/app/output`，否则 `./tp_output`）**

| 文件 | 内容 |
|---|---|
| `result.json` | output_contract 的全部字段 + `case_id`、`status`、`status_reason`、`sources`、`uncertainty`、`change_log`、`translation_qa`（指标）、`artifacts`（产物路径） |
| `bilingual.md` / `bilingual.html` | 逐段：段号、类型、页码、bbox、续段组成、原文、译文、术语执行情况、✗/△ 核验结果、Agent 的 `??` 说明和 `==` 依据 |
| `alignment.json` | 机器可读的逐段对齐：位置、原文、译文、状态、检查明细；句数相同时附句对照 |
| `translation.md` | 纯译文（未译段标为【缺】） |
| `glossary.tsv` / `glossary.json` | 术语表；json 里有每条术语的出现次数、所在段落、违规段落 |
| `qa_report.md` / `qa_report.json` | 指标与逐段问题，并注明每项由脚本还是 Agent 判定 |
| `tp/` | 工作区：`state.json`、`segments.jsonl`（分段清单）、`translations.json`、`revisions.jsonl`（每次修改的旧译文、新译文和原因） |
| `parsed/<文档>/` | PDF 版面解析结果（document.json、表格 CSV、表格/图/公式裁剪图） |

工作目录（默认 `/app/work`，否则 `./tp_work`）只放 OCR 临时文件。

## 3. Agent 流程（与 SKILL.md 一致）

```bash
TP="python3 /skills/weekly-skill/translate_paper.py"
$TP init                                   # 读任务，分段清点，写 result.json 骨架（partial）
$TP scope --sections 3.1,abstract          # 如 task 限定了范围（init 会打印线索）
$TP glossary <<'EOF'                       # 锁定术语，并打印第一批
message passing => 消息传递 | forbid=信息传递
GNN => KEEP
EOF
$TP put <<'EOF'                            # 回写一批，立即核验，并打印下一批
@@ p1:b4
译文……
EOF
$TP next --redo                            # 列出未通过的段
$TP check                                  # 全局核验
$TP finalize                               # 最终 result.json、双语对照、报告
```

## 4. 命令参考

所有子命令都接受 `--out DIR`（默认 `$TP_OUT` → `/app/output` → `./tp_output`）。

| 命令 | 作用与主要参数 |
|---|---|
| `init` | `--case`、`--input-dir`、`--material`、`--work`、`--src/--tgt`、`--pages 1-3,5`、`--sections 3,4.2,abstract`、`--ids p2:b3~p3:b7`、`--include`、`--exclude`、`--add`、`--glossary FILE`、`--batch-words 1100`、`--candidates 30`、`--ocr auto/on/off`、`--lang eng+chi_sim`、`--password`、`--time-budget 300`、`--force`（重建工作区；旧 result.json 移为 result.prev.json）、`--no-task-print` |
| `scope` | `--pages/--sections/--ids/--include/--exclude/--add`；传空字符串清除某项。列出范围内正文引用、但题注/表头不在范围内的图表 |
| `glossary` | stdin 每行一条（格式见第 5 节）；`--lock "a => b"`、`--keep NAME`、`--ignore TERM`（均可重复）、`--import FILE`、`--show`、`--no-backfill`、`--drop-candidates`、`--stdin`、`--no-next`、`--words` |
| `next` | 打印下一批：术语表、每段原文、保护项、表头单元格数、原文问题、上一段译文结尾。`--words N`；`--redo` 只列出未通过的段及上次译文 |
| `put` | 从 stdin 或 `--file` 读取回写内容（格式见下）；`--reason` 记入修订记录；`--no-next`；`--words` |
| `import FILE` | 导入已有译文用于复核：`@@` 格式、JSON（id→译文），或纯文本（空行分段，用动态规划按长度和保护项指纹对齐到段号，报告缺失、多出、合并的段）。`--format auto/text/put/json` |
| `check` | 全量核验并刷新所有产物；`--all` 同时列出警告和待确认提示。范围内未完成或有错误时返回码为 1 |
| `finalize` | 写最终产物；`--status success/partial/failed --reason …` 人工覆盖状态；`--note` 追加说明 |
| `show` | 段落清单；`--id 段号` 查看单段详情；`--glossary` 查看术语使用情况；`--issues` 查看问题清单 |
| `status` | 进度与指标 |
| `parse PDF` | 只做版面解析（调试用） |
| `demo [-o DIR] [--markdown] [-v]` | 合成样例的完整演示（第 10 节） |

**put 格式**

```text
@@ 段号                      ← 一段一个；段号也可以写成续段的组成块号，会自动映射
译文（可换行；中文直接拼接，英文以空格拼接；表体/代码保留换行）
?? 不确定说明                ← 写入 uncertainty
== 译法依据 / 已核对：…       ← 把该段的全部语义提示标为已确认（逐项核对后再写），并写入依据
@@ 段号 [keep]               ← 保留原文（可附 ?? 说明理由）
@@ 段号 [skip: 原因]
@@ 段号 [unreadable: 原因]    ← 无法辨认；结果为 partial，并写明原因
```

重复 put 同一段会覆盖译文，版本号加 1，并在 `tp/revisions.jsonl` 记录旧译文、新译文和原因。

## 5. 术语表格式

`glossary.tsv`（UTF-8，制表符分隔，首行为表头）：

```text
term	translation	status	context	exceptions	forbidden	note
message passing	消息传递	locked			信息传递	
kernel	核函数	locked	SVM|support vector			按语境区分
kernel	卷积核	locked	convolution			
depth	深度	locked		table_header=层数;p5:b3=深度值		表头中指层数
GNN	GNN	keep				缩写保留
receptive field		candidate				候选（init 抽取，尚未生效）
```

| 列 | 含义 |
|---|---|
| `term` | 源语言术语。英文按词边界匹配，不区分大小写（全大写缩写除外），允许复数、所有格和连字符/空格变体；中文按子串匹配 |
| `translation` | 目标语言译名 |
| `status` | `locked`（强制执行）、`keep`（保留原文，如模型名、数据集名）、`candidate`（候选，不执行）、`ignore`（放弃） |
| `context` | 对原文段落的正则；同一术语有多条时，按语境选用第一条匹配的条目，否则用不带 context 的条目；也可以写 `§3`，表示只在第 3 节生效 |
| `exceptions` | `范围=译名`，多条用 `;` 分隔。范围可以是段号（含续段组成块号）、`p5`（第 5 页）、`§4.2`（章节）、段落类型（`table_header`、`caption`、`heading`、`footnote`…） |
| `forbidden` | 禁用译法，用 `,` 或 `|` 分隔；出现即报错。修改禁用项时，已译段中的禁用译法会被回填替换 |
| `note` | 来源与备注（例如 “case 术语表文件 terms.tsv”） |

`glossary` 命令的 stdin 单行写法：`term => 译名 | context=正则 | except=范围=译名;… | forbid=a,b | note=…`；`term => KEEP` 表示保留原文，`term => IGNORE` 表示放弃。案例里的术语表可以是 TSV、CSV、JSON（`{"en":"zh"}`、`[{term, translation}]`）、Markdown 表格或 “术语 => 译名” 行，读入后都为 `locked`。

执行规则：同一段内先匹配较长的术语（例如先匹配 “deep residual net”，再匹配 “residual”）；锁定术语在该段出现时，译文必须包含期望译名（例外按范围替换），且不得出现禁用译法。修改已锁定术语的译名时，默认把已译段落里的旧译名替换为新译名（仅限原文含该术语的段），每次替换都写进修订记录；`--no-backfill` 可以关闭。

## 6. 段落对应规则

- **段号**
  - PDF：`p页:b块`（物理页，从 1 起；块按阅读顺序编号）。跨栏、跨页续段合并为一个段，段号取第一块，`merged_from` 列出全部组成块；用组成块号回写也能识别。表头是 `T1:h0`（表 T1 的第 0 行）；表体是 `T1:body`；图片表格是 `T1:img`。
  - docx：`P段落序号`，表格 `T序号:h0`、`T序号:body`；html：`H元素序号`；md/txt：`L起始行号`；case 自带分段：沿用原段号。
  - 多份材料时，段号前加文档名：`paper/p3:b2`。
- **位置**：每段记录页码（跨页时为范围）、各组成块的 bbox（PDF 点坐标，原点在左上角，与 parse_pdf.py 相同）、行号或 docx/html 元素序号。
- **默认处理**

  | 类别 | 默认 | 说明 |
  |---|---|---|
  | title、heading、paragraph、abstract、caption、footnote、table_header、table_note、list_item | 翻译 | |
  | equation、code | 保留原文 | 公式编号和符号由保护项检查 |
  | references | 保留原文 | 正文中的引用标记仍逐段核对；`--include references` 可改为翻译 |
  | table_body | 保留原文 | 数值和方法名；`--include table_body` 可改为翻译 |
  | front_matter（作者、单位） | 保留原文 | `--include front_matter` |
  | figure_text（坐标轴、图例） | 不译 | `--include figure_text` |

- **范围**：`--pages`、`--sections`（章节号前缀匹配，例如 3 包含 3.2；也可以写标题关键词或 abstract；未编号的小节归入它前面的编号节）、`--ids`（单个段号或 `a~b` 区间）可以叠加，`--add` 额外加入指定段。范围外的段在结果中标为 out_of_scope，不计入漏段。
- **跨栏/跨页续段**：版面引擎根据阅读顺序、句末标点和段首大小写判断续段，可以跳过中间的图、表、页眉页脚。未能合并、以小写字母开头的残段会被标为原文问题，提醒 Agent 按片段翻译并说明。
- **上下文携带**：每批都附上一段译文的结尾，保证衔接；同一术语在全篇只有一个译名（例外除外）。

## 7. 核验项与判定

| 检查 | 级别 | 由谁判定 | 说明 |
|---|---|---|---|
| 漏段 | ✗ | 脚本 | 范围内待译段没有终态（translated/keep/skip/unreadable） |
| 重复 | ✗ | 脚本 | 两段原文不同而译文相同；段内重复句为 △ |
| 错位 | ✗ | 脚本 | 某段译文的保护项指纹（数字、引用、编号、名称）明显更像前后 3 段内的另一段 |
| 术语 | ✗ | 脚本 | 缺少期望译名，或出现禁用译法 |
| 保护项 | ✗ | 脚本 | 数字（含千分位、科学计数、1.5k/800M、上下标指数）、引用 `[1-3]`、作者-年份引用、图/表/式/节/附录/算法编号（必须与对应标签相邻，Figure 1→图 1）、带数字的标识符（ResNet-50、CIFAR-10）、公式记号（F(x)、hₜ、x_i^2、希腊字母和运算符）、URL/DOI/邮箱 |
| 表头单元格数 | ✗ | 脚本 | 用 ` | ` 分隔的单元格数必须与原文一致 |
| 疑似未译 | ✗ | 脚本 | 去掉保护项后译文仍主要是源语言文字 |
| 单位、额外数字、句数差异、长度比异常、warn 级名称 | △ | 脚本提示，Agent 判断 | 例如 “7.7% point” 译成 “7.7 个百分点” 可以通过单位检查 |
| 否定、情态、数量限定、因果、转折、条件 | △ | 脚本提示，Agent 确认 | 句数相同时逐句比较，否则整段比较；语法否定必须严格对应（“难以”不能替代被丢掉的“不”），其余类别接受近义表达；译文中新增否定也会提示 |
| 指代 | △ | Agent 确认 | 以 It/This/These/Such/Both、其/该/此/这 等开头的句子（排除 “It is … to/that …” 这类形式主语） |

**status 判定**：范围内全部有终态且 ✗ 为 0 时为 `success`（未确认的 △ 写进 status_reason 和 uncertainty）；有未译、跳过、无法辨认、未解决的 ✗、重复或错位时为 `partial`，并逐条列出；没有得到任何段落（无材料、无法解析、加密且无密码）时为 `failed`。合同里的 status 有枚举值时（例如 completed/partial/failed），会映射到对应的值。

**合同字段自动填写**：按字段名和描述识别，并遵循合同声明的类型——语言 → src/tgt；translation/segments/对照 → 逐段列表（声明为 string 时给全文）；glossary/terms → 实际执行的术语（只含 locked/keep，附次数）；uncertain/issues/问题 → 不确定项与未解决问题列表；qa/check → 指标；status → 判定结果。识别不了的字段保持 null，finalize 会列出这些字段，由 Agent 按合同描述手工填写；之后再运行 finalize 不会覆盖手工填写的内容。

## 8. 异常处理

| 情况 | 处理 |
|---|---|
| 无文字层 / 扫描件 | 自动 OCR；整页结果带置信度，低置信词作为该段的原文问题；需要时 `--ocr on --lang eng+chi_sim` |
| 扫描模糊 | 低置信词逐段列出，关键数值请 Agent 对照 `parsed/*/crops` 确认，看不清就 `[unreadable: …]` |
| 公式、表格是图片 | 表格生成 `T*:img` 段（不翻译，写入 uncertainty）；二维版式公式带“二维版式”提示；正文中的符号照抄 |
| 参考文献无法解析 | 参考文献整体保留原文；正文引用标记照常核对 |
| 原文残缺、跨页残段 | 段首小写且未合并的段标为“可能是续文”；Agent 按片段翻译并用 `??` 说明 |
| 语言混杂 | 根据全篇主体判断方向，可用 `--src/--tgt` 指定；未译检查会扣除保护项和保留原文的术语 |
| 加密 PDF | `--password`；无密码时为 failed，并给出原因 |
| 材料缺失 / 解析失败 | result.json 为 failed，写明原因；不编造译文 |
| 字形无法映射（�） | 作为原文问题列出，提示对照原页 |
| 时间不足 | 已回写的部分随时可用；`finalize` 交付 partial，未译段逐条列出 |

## 9. 可复现最小双语示例（示例）

以下输入、命令和输出均为**示例**，输出是该命令在作者环境中的实际运行结果（时间戳等字段会不同）。正式评测的案例和结果由平台在评测时提供和生成。

**输入** `paper.md`

```markdown
# Robust Estimation

The trimmed mean is not affected by a single outlier [3]. As shown in Table 1, it reduces the error by 12.5% on contaminated data.

Table 1: Error of two estimators.

| Estimator | Clean | 10% outliers |
|---|---|---|
| Mean | 0.10 | 2.31 |
| Trimmed mean | 0.11 | 0.35 |
```

`glossary.tsv`（制表符分隔）

```text
term	translation	status	context	exceptions	forbidden	note
trimmed mean	截尾均值	locked			修剪均值	
outlier	离群值	locked			异常点	
estimator	估计量	locked				
```

**命令与输出（示例）**

```bash
python3 translate_paper.py init --material paper.md --glossary glossary.tsv --out out --work work
```
```text
[init] 材料：paper.md（text，5 段）
[init] 语言：en → zh（源语言按材料文字检测：en；目标语言默认：zh）
[init] 分段清单：共 5 段；范围内待译 4 段（title 1, paragraph 1, caption 1, table_header 1），约 37 词；自动保留原文 1 段；…
[init] 术语表：已锁定 3 条（来自案例/任务）：trimmed mean→截尾均值；outlier→离群值；estimator→估计量
```

```bash
python3 translate_paper.py next --out out
```
```text
=== 待译批次：4 段，约 37 词（L1 … L7）；之后还剩 0 段 ===
术语表（必须使用）：
  trimmed mean → 截尾均值（禁用：修剪均值）
  outlier → 离群值（禁用：异常点）
  estimator → 估计量
@@ L3    [paragraph | line 3]
The trimmed mean is not affected by a single outlier [3]. As shown in Table 1, it reduces the error by 12.5% on contaminated data.
  [保护项] [3] · Table 1 · 12.5 %
@@ L7    [table_header | line 7]
Estimator | Clean | 10% outliers
  [保护项] 10 %
  [表头] 共 3 个单元格，译文用 ' | ' 分隔并保持相同个数
```

第一轮回写（L3 故意用了禁用译法，并漏掉引用）：

```bash
python3 translate_paper.py put --out out --no-next <<'EOF'
@@ L1
稳健估计
@@ L3
修剪均值不受单个离群值的影响。如表 1 所示，它在受污染数据上将误差降低了 12.5%。
@@ L5
表 1：两种估计量的误差。
@@ L7
估计量 | 干净数据 | 10% 离群值
EOF
```
```text
已保存 4 段。进度 4/4；本批核验：
  ✓ L1
  ✗ L3：术语“trimmed mean”应译为“截尾均值”；术语“trimmed mean”出现禁用译法：修剪均值；保护项缺失：引用「[3]」
  ✓ L5
  ✓ L7
```

修正后：

```bash
python3 translate_paper.py put --out out --no-next --reason "按核验修正术语与引用" <<'EOF'
@@ L3
截尾均值不受单个离群值的影响 [3]。如表 1 所示，它在受污染数据上将误差降低了 12.5%。
EOF
python3 translate_paper.py finalize --out out
```
```text
最终状态：success（范围内 4 段全部完成，脚本核验 0 错误）
指标：进度 4/4｜漏段 0｜重复 0｜疑似错位 0｜误译术语 0（术语检查 5，一致率 1.0）｜保护项遗漏 0/5｜表头不一致 0｜…
```

`out/alignment.json` 中 L3 的记录（节选，示例）：

```json
{"id": "L3", "status": "translated", "location": {"loc": "line 3", "parts": [{"line_start": 3, "line_end": 3}]},
 "source": "The trimmed mean is not affected by a single outlier [3]. As shown in Table 1, it reduces the error by 12.5% on contaminated data.",
 "target": "截尾均值不受单个离群值的影响 [3]。如表 1 所示，它在受污染数据上将误差降低了 12.5%。", "revision": 2}
```

`out/tp/revisions.jsonl` 的最后一行记录了旧译文 “修剪均值不受单个离群值的影响。……” 和修订原因。表体（`L9`，数值行）默认保留原文。

## 10. 自带演示：`demo`

```bash
python3 translate_paper.py demo -o tp_demo        # 约 1 秒；--markdown 用 Markdown 样例，不需要 PyMuPDF
```

演示会现场生成一篇**合成的**双栏两页论文（非真实论文，内容为演示虚构；其中 6 条参考文献是真实文献）：包含跨栏段、隔着一幅图的跨页段、表格、公式、引用，以及 12 条术语（其中 1 条带表头例外）。在同一样例上跑三种条件：

- **A**：注入 11 处错误的对照译文，按纯文本（无段号）导入，由脚本对齐后核验；
- **B**：同一草稿按段号回写，再按 ✗/△ 提示修订并写明已核对的项；
- **C**：正确译文，但两段互换、一段重复，按纯文本导入。

输出 `tp_demo/demo_report.md|json`，以及三个条件各自的完整产物。全部注入错误被检出、B 的最终错误为 0 时，返回码为 0。实测数字见 SUBMISSION.md。

## 11. 局限

- 语义关系检查基于中英文关系词，只用来提示，不判定对错；近义表达可能漏检或误报，需要 Agent 回原文确认。目前只有中英文有关系词表，其他语言只做结构类和保护项检查。
- 术语匹配基于词形规则（复数、连字符变体），不做词形还原；“pre-train” 与 “pre-training” 视为不同术语。
- 版面引擎能处理常见的单栏和双栏论文；复杂杂志版式、跨页长表、旋转页和公式密集页面的分段可能不完美。浮动体（图、表）按阅读位置归属章节，按章节限定范围时用 `scope` 的提示和 `--add` 补齐。
- 自动填写合同字段依靠字段名、描述和类型识别；识别不了的字段需要 Agent 手工填写。
- 数字检查要求原样保留阿拉伯数字（个位数可以写成汉字或英文单词）；“800M → 8 亿” 这类换算会被报为缺失。
