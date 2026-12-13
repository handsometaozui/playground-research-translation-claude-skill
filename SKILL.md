---
name: weekly-skill
description: 科研文献翻译 Skill（段落级双语对照，术语一致性优先）。读取 /input/case.json、task.md 和材料（PDF/扫描件/docx/html/md/txt，或 case 自带分段），用 translate_paper.py 做确定性的分段清点、跨栏跨页续段合并、术语表执行与回填、数字/单位/公式/引用/图表编号核对、漏段/重复/错位检测；Agent 逐批翻译，并回原文逐项确认否定、情态、数量、因果、转折、条件和指代；输出可逐段回查原文位置的双语对照，以及按 output_contract 填写、含 case_id 的 result.json。适用于论文和技术文献的英译中、中译英，以及已有译文的复核。
---

# 科研文献翻译：段落级双语对照 + 术语一致

## 0. 先记住

- 工具路径：`/skills/weekly-skill/translate_paper.py`。每条命令都写**完整路径**（不同命令可能在不同 shell 里执行，变量不会保留）。下文用 `TP` 代指 `python3 /skills/weekly-skill/translate_paper.py`。
- 默认读 `/input`（case.json、task.md、材料），产物写 `/app/output`，临时文件放 `/app/work`。
- 事实依据只有原文和案例材料：不补造缺失内容，不改数字、单位、公式、引用和图表编号，不提交预先写好的答案。
- 预算：64 次模型请求、900 秒、每次回复 16384 token（含推理）。`init` 之后 result.json 已经是一份诚实的 partial 结果；之后每次 `put` 都会刷新全部产物。时间不够就直接 `finalize`，交付写明缺口的 partial 结果，不要空手结束。

## 1. 流程

### 1.1 init：读任务、分段、清点（1 次请求）

```bash
python3 /skills/weekly-skill/translate_paper.py init
```

逐项读输出：case_id、task.md 全文、output_contract 字段、语言判断及依据、分段清单（各类别段数、已合并的跨栏/跨页续段、原文问题）、**范围线索**、术语候选。

- 语言判断不对时，加 `--src en --tgt zh` 后用 `init --force` 重跑。
- task 规定了范围时，按 init 打印的线索执行，例如 `TP scope --sections 3.1,abstract`、`TP scope --pages 2-3`、`TP scope --ids p2:b3~p3:b7`。未编号的小节（如 “Task #2 …”）归入它前面的编号节。正文引用了范围外的图表时，scope 会列出这些题注/表头的段号；任务要求一并翻译时执行 `TP scope --add T2:h0,p5:b2`。
- 默认翻译：标题、各级标题、正文、摘要、图表题注、表头、脚注。默认保留原文：公式、代码、参考文献条目、表体单元格、作者与单位。图内文字默认不译。任务另有要求时用 `--include table_body,references,front_matter,figure_text` 或 `--exclude caption,...`（init 和 scope 都可用）。

### 1.2 glossary：锁定术语（1 次请求）

案例提供的术语表在 init 时已经锁定（locked），按它执行，不得改动。对 init 列出的候选，只锁定有把握、会反复出现的术语；模型名、数据集、软件、人名用 KEEP。stdin 每行一条：

```bash
python3 /skills/weekly-skill/translate_paper.py glossary <<'EOF'
residual learning => 残差学习
shortcut connection => 捷径连接 | forbid=快捷连接,跳跃连接
kernel => 核函数 | context=SVM|support vector
kernel => 卷积核 | context=convolution
depth => 深度 | except=table_header=层数;p5:b3=深度值
ImageNet => KEEP
EOF
```

`context=` 是对原文段落的正则，用来按语境选择译名；`except=范围=译名` 中的范围可以是段号、`p页码`、`§节号` 或段落类型（table_header、caption 等）；`forbid=` 列出禁用译法。修改已锁定的译名会自动回填已译段落，并写入修订记录。命令结束时会打印第一批待译段。

### 1.3 翻译循环（每批 1 次请求）

每批开头列出本批必须使用的术语。每段给出 `@@ 段号 [类型 | 位置 | 章节 | 合并信息]`、原文、`[保护项]`、`[表头] 单元格数`、`[原文问题]`，并附上一段译文的结尾，供衔接。回写格式：

```bash
python3 /skills/weekly-skill/translate_paper.py put <<'EOF'
@@ p1:b9
整段译文（一段对应一个 @@；可以换行，脚本会拼接）
?? 不确定处：哪个词或哪句、原因、你的处理
== 已核对：对 △ 语义提示的确认，或译法依据
@@ p2:b3 [keep]
@@ p4:b7 [unreadable: OCR 低置信，关键数值无法辨认]
EOF
```

翻译要求：
1. **完整**：不漏句，不合并段，不增加原文没有的信息或解释。跨栏/跨页合并的段按一段翻译。
2. **术语**：严格使用批次表里的译名（例外按表执行）；禁用译法不得出现。
3. **保护项原样保留**：数字和单位（12.5%、3.5 天、800M）、引用（[1, 2]、Peters et al. (2018)）、名称/标识符（ResNet-50、CIFAR-10、top-5）、公式和符号（F(x)、hₜ、Tᵢ）、URL、DOI。图表编号必须紧挨对应标签：Figure 1→图 1，Table 2→表 2，Eq. (3)→式 (3)，Section 3.2→3.2 节，Appendix C.2→附录 C.2。脚注标记（¹、∗、†）留在原位置附近。
4. **表头**：单元格用 ` | ` 分隔，个数与原文一致。
5. **逻辑关系**：否定（not/no/without/fail to）、情态（may/might/suggest）、数量限定（only/about/at least/up to/over）、因果（because/thus/due to）、转折（however/although/whereas/instead）、条件（if/unless）、指代（it/this/these/the former）逐项对照原文。
6. **原文残缺、OCR 可疑或有歧义**：翻译能确定的部分，用 `??` 写明问题；整段无法辨认时用 `[unreadable: 原因]`，不要猜。段首为小写的残段（脚本会标“可能是续文”）按片段翻译并说明。

批量较大时，用 `put --words 1800` 或 `next --words 1800` 调整下一批的大小。

### 1.4 处理核验结果

`put` 会立即逐段打印核验结果：
- **✗ 脚本错误**（术语、保护项、编号与标签不对应、表头单元格数、疑似未译）：必须修。按同样格式重新 put 该段即可（覆盖原译文，并记入修订记录）。
- **△ 警告**（单位、额外数字、重复句、句数或长度异常、warn 级名称缺失）：回原文判断；确实无误的可以保留，必要时用 `==` 说明。
- **△ 语义提示**（关系词未检出、指代待确认）：回到原文对应句逐项确认。有错就改；无误就在该段加一行 `== 已核对：<哪一项、为什么正确>` 后重新 put。一行 `==` 会把该段**全部**提示标为已确认，所以只在逐项核对完之后再写。不要为了消除提示而改坏译文。

`TP next --redo` 列出所有未通过的段及上次译文；`TP show --id p3:b2` 查看单段详情；`TP show --issues` 查看全部问题。

### 1.5 收尾（1–2 次请求）

```bash
python3 /skills/weekly-skill/translate_paper.py check
python3 /skills/weekly-skill/translate_paper.py finalize
```

- `check` 做全局核验：漏段、重复、疑似错位（某段译文的保护项指纹更像邻近段）。
- `finalize` 自动填写能识别的合同字段（语言、逐段译文或全文、实际执行的术语表、问题与不确定项、状态等，按合同声明的类型与枚举值输出），并写入 case_id、status、status_reason、sources、uncertainty、change_log、translation_qa、artifacts。
- 如果提示“仍为空的合同字段”，按合同描述把内容写进 `/app/output/result.json`（用 python 读写 JSON），内容只能来自本次产物（alignment.json、bilingual.md、qa_report.md），然后再运行一次 finalize（不会覆盖手工填写的字段）。
- status 的含义：`success` 仅当范围内全部完成且脚本 0 错误；有未译、跳过、无法辨认或未解决错误时为 `partial`，并逐条写明；无材料或材料无法解析时为 `failed`。需要人工覆盖时用 `finalize --status partial --reason "..."`。

**时间控制**：init 会给出约多少词、分几批。范围超过约 6000 词时，用 `--words 1800` 减少往返；用时接近 700 秒就停止新批次，直接 finalize（未译段会逐条写进 uncertainty）。

## 2. 分工

| 脚本（确定性，可复现） | Agent（语义判断） |
|---|---|
| 分段与稳定段号、原文定位（页码/bbox/续段各部分）、范围筛选 | 判断任务要求的范围与例外 |
| 术语候选抽取；锁定术语逐段执行（语境、例外、禁用译法）、回填 | 决定译名、确认例外是否成立 |
| 数字+单位、引用、作者-年份、图/表/式/节编号与标签对应、名称、公式符号、URL/DOI | 翻译本身 |
| 漏段、重复、错位（保护项指纹）、表头单元格数、疑似未译、句数/长度异常、重复句 | 否定、情态、数量、因果、转折、条件、指代是否忠实（脚本只提示） |
| 双语对照、核验报告、result.json 自动填写与状态判定 | 原文缺损、歧义、OCR 可疑处的处理与说明 |

## 3. 异常与边界

- **无文字层/扫描件**：自动 OCR（tesseract），低置信词列为原文问题；关键数字看不清就用 `??` 或 `[unreadable: …]`。
- **表格是图片**：生成 `T*:img` 段（不翻译），问题写入 uncertainty；不要凭空补表头。
- **公式是图片或二维版式**：公式段保留原文并带“二维版式”提示，正文里的符号照抄。
- **参考文献无法解析**：参考文献默认保留原文；正文里的引用标记仍逐段核对。
- **原文残缺、跨页残段、语言混杂**：按片段翻译并说明；混杂语言时用 `--src/--tgt` 指定方向。
- **加密 PDF**：`init --password …`；没有密码时结果为 failed，并写明原因。
- **case.json 自带分段或术语表**：直接使用其段号和术语，不重新分段。
- **找不到材料**：result.json 为 failed，写明原因；不要编造译文。

## 4. 产物（/app/output）

- `result.json`：合同全部字段 + case_id、status、status_reason、sources、uncertainty、change_log、translation_qa、artifacts。
- `bilingual.md`、`bilingual.html`：逐段 原文/译文/段号/页码/bbox/核验结果。
- `alignment.json`：机器可读的逐段对齐（含句对照、各项检查）。
- `translation.md`：纯译文。
- `glossary.tsv`、`glossary.json`：术语表（含使用次数、所在段落、违规段）。
- `qa_report.md`、`qa_report.json`：指标（漏段数、误译术语数、保护项遗漏数等）与逐段问题。
- `tp/`：工作区（状态、分段、译文、`revisions.jsonl` 修订记录）；`parsed/`：版面解析结果与裁剪图。
