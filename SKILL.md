---
name: academic-ppt-adapt
description: "把论文或研究材料按指定 PPTX 模板生成可编辑、证据可追溯的学术汇报演示稿。真正继承模板母版、版式与占位符（几何、字体、主题色来自版式），处理文本框溢出、图表等比缩放、图号引用、讲稿备注、批量一致性，并导出 PDF/PNG 渲染件与逐页校验记录。输入为论文 PDF 与模板 PPTX，输出 presentation.pptx、presentation.pdf、逐页 PNG、页级证据映射与 result.json。"
---

# 学术 PPT 模板与格式适配（academic-ppt-adapt）

把论文/研究材料组织成**结构清楚、证据可追溯、可编辑、真实继承指定模板**的学术汇报 deck。机制部分全部由纯标准库 Python 脚本完成（评测沙箱无 python-pptx、无 pip，脚本只 import 标准库；本地开发机可用 python-pptx 交叉验证）；LLM 只负责论文主线提炼、页级主张与讲稿——脚本负责版式落地与证据留存。

## 输入接口（以 /input 实际文件为准，逐条读取，不要臆断）

- `/input/case.json`：`case_id`、`mode`（create=按模板新建整册 / edit=在起点稿上局部适配）、`slides`（{min,max}）、`audience`、时长、`language`、`source_preservation`（数字与原文逐字一致等规则）、`template`（如 `artifacts/target-template.pptx`）。
- `/input/material.json`：材料清单与元数据（论文路径、图件路径、图表说明）。
- `/input/artifacts/slide-workorder.json`（若有）：逐页工作单，含叙事角色与指定编辑项，**优先遵守**。
- `/input/artifacts/target-template.pptx`：目标模板（母版+版式）。
- `/input/artifacts/starting-deck.pptx`：`mode=edit` 时的编辑起点稿。
- 论文 PDF：源内容与图表/数据（扫描 /input 下所有 .pdf，材料清单未指明时取正文最长的那个；扫描件无文本层时用 OCR 工具并如实标注）。

## 输出契约（全部写到 /app/output/，文件名即契约）

| 文件 | 内容 |
|-|-|
| `presentation.pptx` | 可编辑演示稿；slide 引用模板版式，占位符只写 (type,idx)，继承链可查 |
| `presentation.pdf` | 实际导出的 PDF（soffice） |
| `pages/page-01.png ...` | 逐页 PNG 预览 |
| `plan.json` / `plan.md` | 页级计划（每页角色、主张、图引用、备注） |
| `claim-source.md` | 页级证据映射（主张 → 图/表/章节/页 + 逐字证据） |
| `change-log.md` | 修改记录（由 change_record.json 生成） |
| `timing.md` | 时间线（手写 3–5 行，或注明见运行日志时间戳） |
| `inspection.json` | 输入盘点摘要 |
| `template_report.json` | 模板母版/版式/占位符/主题盘点 |
| `verify_report.json` | 逐页结构校验（继承链、文本适配、图片比例、备注、页数） |
| `export_report.json` | 导出步骤与 PDF 文本交叉检查 |
| `result.json` | 7 个根字段：`case_id, status, editable_source, export_artifact, content_map, compliance_checks, exceptions` |

## 执行流程（按顺序；每步 1 条 shell 命令，不重复执行）

### 第 0 步 输入盘点（1 次模型请求）

```bash
SKILL_DIR=/skills/weekly-skill; [ -f "$SKILL_DIR/SKILL.md" ] || SKILL_DIR=/app/submission
python3 "$SKILL_DIR/scripts/inspect_input.py" /input /app/work --out /app/work/inspection.json
cat /input/case.json
```

记下：mode、页数上下限、audience、language、source_preservation、模板路径、材料清单里论文与图件的实际路径。

```bash
python3 "$SKILL_DIR/scripts/env_probe.py" --out /app/work/env_report.json
```

### 第 1 步 论文文本提取与分页（脚本）

```bash
python3 "$SKILL_DIR/scripts/split_pdf_text.py" /input/<论文.pdf> --out-dir /app/work/paper_text
```

产出全文 `paper_text/paper.txt` 与逐页 `paper_text/pages/NNNN.txt`。**所有证据引用必须基于实际文本与页码**；数字、图号与原文逐字一致（遵守 case.json 的 source_preservation）。

### 第 2 步 模板盘点（脚本）

```bash
python3 "$SKILL_DIR/scripts/inspect_template.py" /input/artifacts/target-template.pptx --out /app/work/template_report.json
```

读出版式名、每个版式的占位符（type/idx/几何）、主题字体与主题色、有无 notesMaster。**选版式只从该报告里选**。

### 第 3 步 论文主线（2–3 次请求，读实际文本）

读 `paper.txt`（长文先读首页+摘要页+结论页，按需抽查 pages），写 `/app/work/paper_summary.json`：research_question、methods、results（每条带 claim、figure、page、quote、numbers 原样）、limitations、conclusion、figures_tables（id、page、原文图注）、uncertainty。若 workorder 已规定页面角色，以 workorder 为准。

### 第 4 步 页级计划（1–2 次请求）

写 `/app/work/plan.json`（两种方言均可，build_deck.py 自动归一）：

```json
{
  "mode": "create", "title": "论文标题", "audience": "...", "language": "...",
  "slides": [
    {"index": 1, "role": "title", "title": "论文标题",
     "bullets": ["作者、期刊、年份（原文）"],
     "sources": [{"kind": "section", "ref": "Title/Author", "location": "p.1"}]},
    {"index": 3, "role": "result", "title": "一句话结果主张",
     "bullets": ["核心数字（与原文逐字一致）", "与基线/对照的比较（原文数字）"],
     "figure": {"ref": "Fig. 2", "redraw": false, "image": "figures/fig2.png",
                "caption": "Fig. 2: 原文图注（p.5）"},
     "speaker_notes": "先指图，再讲数据，最后讲意义（40–90 字）",
     "sources": [{"kind": "figure", "ref": "Fig. 2", "location": "Sec 3.2 / p.5",
                  "verbatim": "原文逐字摘录"}]}
  ]
}
```

规则：
- 页类型覆盖主线：封面 → 问题/背景 → 方法 → 结果（一图/表一页，图号与正文引用一致）→ 限制 → 结论 →（可选）参考文献/致谢；
- 每页要点 ≤ 4–6 条、每条 ≤ 90 字；结果页骨架 =「一条核心数字 + 一张图/表」；
- 页数满足 `slides.min–max`；时长按 case 时长 ÷ 页数给每页讲稿标时间预算；
- 图表：只插入**真实存在的图片文件**（`image` 用 /input 下实际路径）；没有图片时画「带原文编号的占位框」并把缺图写入 exceptions，**绝不伪造曲线**；有真实数据时才允许重绘；
- `sources` 每条带 kind/ref/location/verbatim（原文逐字），支撑 claim-source 复核；
- `mode=edit` 时给每页 `existing_slide`（0 起索引，来自 starting-deck 的页码），只改指定页。

### 第 5 步 继承式建册（脚本，确定性）

```bash
python3 "$SKILL_DIR/scripts/build_deck.py" /app/work/plan.json /input/artifacts/target-template.pptx \
  --out /app/output/presentation.pptx --evidence /app/work/slide_evidence.json \
  --changes /app/work/change_record.json --rules "$SKILL_DIR/rules/layout_rules.json" \
  --figures-dir /input
```

- `mode=create/rebuild`：模板 zip 逐字节保留母版/版式/主题，新页引用版式，占位符只写 (type,idx) 不写几何——尺寸、位置、主题字体、主题色真实继承；模板样例页删除并记录。
- `mode=edit/adapt`：以 starting-deck 为底本，仅替换 `existing_slide` 指定页的占位符文本/图片/备注，不动母版与其余页。
- 溢出处理：字号阶梯（标题 30→16、正文 18→12、图注 12→10，行高 1.25；CJK 字宽≈1×字号、拉丁≈0.52×字号），到下限仍溢出才截断加省略号，每步记入 change_record.json。
- 图片等比 contain 居中，绝不拉伸；图注固定格式「图/Fig N | 来源：论文 Fig. N（p. 页号）」。
- 讲稿写入真实 notesSlide 部件（模板无 notesMaster 时脚本合成并记录）。

### 第 6 步 结构校验（脚本）

```bash
python3 "$SKILL_DIR/scripts/verify_deck.py" /app/output/presentation.pptx \
  --max-slides <case 的 slides.max> --rules "$SKILL_DIR/rules/layout_rules.json" \
  --out /app/work/verify_report.json
```

逐页验证 slide→layout→master 继承链、占位符合法性、文本适配估计（`est.` 标注为估算）、图片宽高比（对像素复核）、备注部件、页数。exit code 非 0 = 有失败项，必须修。

### 第 7 步 导出渲染与交叉检查（脚本）

```bash
python3 "$SKILL_DIR/scripts/export_previews.py" /app/output/presentation.pptx \
  --out-dir /app/output --slide-evidence /app/work/slide_evidence.json
```

soffice → `presentation.pdf`；pdftoppm → `pages/page-01.png…`；pdftotext 回读 PDF 逐页检查标题/图注 token（捕获字体替换与内容丢失）。**渲染器缺失时如实 skipped，不伪造渲染件**；此时 result.status 只能 partial。

### 第 8 步 修复循环（预算内最多 2 轮）

仅当 verify 有 failure、溢出警告、导出交叉检查缺 token 或页数不达标：改 plan（删条、换版式、缩讲稿、换图），重跑第 5–7 步。禁止靠把字号压到可读性阈值以下硬塞。

### 第 9 步 结果装配（脚本 + 1 次请求）

```bash
python3 "$SKILL_DIR/scripts/make_result.py" --case-id <case_id> \
  --plan /app/work/plan.json --outdir /app/output \
  --verify /app/work/verify_report.json --evidence /app/work/slide_evidence.json \
  --changes /app/work/change_record.json \
  --min-slides <min> --max-slides <max>
cp /app/work/{inspection.json,template_report.json,verify_report.json,export_report.json,slide_evidence.json,change_record.json,paper_summary.json} /app/output/ 2>/dev/null || true
```

再手写 `/app/output/timing.md`（3–5 行时间线）。核对 `result.json` 七个根字段齐全、status 诚实：complete=全部产物齐且校验无 fail；partial=有产物但缺项/警告；failed=无 presentation.pptx。

## 六类要素落实点

| 要素 | 落实 |
|-|-|
| 论文主线 | 第 3 步 paper_summary + 第 4 步页级主张，数字/图号与原文逐字一致 |
| 页结构 | 封面→问题→方法→结果→限制→结论全类型，页数遵守 min–max，workorder 优先 |
| 图表引用 | 图号与原文一致，图注带来源页码，占位框绝不伪造曲线 |
| 讲解逻辑 | 每页 speaker_notes + 时间预算 +「指图-讲数据-讲意义」 |
| 模板约束 | 真实继承版式与主题，字号阶梯可解释，截断/兜底全部记录 |
| 导出渲染 | PDF/PNG 导出 + pdftotext 回读交叉检查 + 失败如实记录 |

## 异常处理矩阵

| 异常 | 处置 |
|-|-|
| 模板无某版式/占位符 | `layout:"*"` 自动匹配；仍缺则最接近版式 + 显式文本框兜底，记 change |
| 模板无 notesMaster | 脚本合成最小 notesMaster，记 change |
| 模板完全不可用 | 脚本合成最小模板（母版+版式+主题），记 change 并写入 exceptions |
| 文本框溢出 | 字号阶梯 → 下限截断加省略号 → 记 change（可解释、可复核） |
| 图件缺失/坏图 | 跳过该图 + warning + exceptions；宽高未知按占位符框放置并注明 aspect_unknown |
| 字体缺失 | 不硬编码字体，继承主题字体；导出回读交叉检查捕获替换，记 uncertainty |
| pdftotext 不可用 | 论文文本提取失败→报告并用 OCR 工具/页图替代，标注低置信 |
| soffice 不可用 | 导出 skipped，status 降 partial，exceptions 说明缺预览 |
| 时间不足（900s 预算） | 先保 presentation.pptx + result.json + claim-source.md，其余次之 |

## 硬性纪律

1. 事实只来自实际读到的论文文本与材料；不补造数字、图注、引用页码；扫描件用 OCR 后标注。
2. 每个脚本命令可独立复跑；verify/change 报告是复核依据，不删不覆盖。
3. 不提交预制答案；三个固定案例分别独立走完本流程，案例间不复制内容。
4. 预算：论文阅读 ≤ 4 次、计划 ≤ 3 次、修复 ≤ 2 轮 × 2 次，其余交给脚本；发现时间紧张立即把已有产物落盘。
5. 失败定位顺序：inspection.json → env_report.json → change_record.json 最后一条 → verify_report.json failures。
