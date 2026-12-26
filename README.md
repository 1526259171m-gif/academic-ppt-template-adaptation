# academic-ppt-template-adaptation — 学术 PPT 模板与格式适配 Skill

把论文/研究材料按**指定模板**组织成可编辑、证据可追溯的学术汇报 deck：真实继承模板母版/版式/主题，逐页校验，并导出 PDF/PNG 渲染件。

> 对应 Playground 题目：`ppt-710fbc72`（Academic Presentation Template and Layout Adaptation）。

## 设计要点

- **真实模板套用**：不改配色、不把版式复制成普通文本框。新建 slide 引用模板版式，占位符只写 `(type, idx)` 不写几何——尺寸/位置/字体/主题色全部从版式与主题继承；`verify_report.json` 逐页可查 slide → layout → master 继承链。
- **纯标准库**：评测沙箱没有 python-pptx 也没有 pip。全部脚本只 `import` Python 标准库（`zipfile`/`xml.etree`/`struct`/`subprocess`/`json`/`argparse`），CPython ≥ 3.8 即可运行。
- **可解释的版式规则**：文本溢出按字号阶梯（标题 30→16、正文 18→12、图注 12→10，行高 1.25，CJK 字宽≈1×字号、拉丁≈0.52×字号）降档，到下限才截断并记入 `change_record.json`；图片按像素等比 contain 缩放居中，绝不拉伸。
- **证据可追溯**：每页 `sources`（kind/ref/location/verbatim 原文逐字），汇总为 `content_map` 与 `claim-source.md`；讲稿写入真实 notesSlide 部件。
- **导出可复核**：soffice → `presentation.pdf`、pdftoppm → `pages/page-*.png`、pdftotext 回读 PDF 逐页交叉检查 token（捕获字体替换与内容丢失）；渲染器缺失时如实记录。

## 目录

```
SKILL.md                    Skill 本体（frontmatter name/description + 执行工作流）
scripts/
  pptx_kit.py               核心库：OOXML 模板模型、继承式建页、fit/校验、zip 读写
  inspect_input.py          输入盘点（/input 文件与 JSON 结构摘要）
  env_probe.py              环境能力盘点（pdftotext/soffice/字体等）
  split_pdf_text.py         论文 PDF → 全文 + 逐页文本（证据定位用）
  inspect_template.py       模板盘点：母版/版式/占位符/主题字体与主题色
  build_deck.py             plan.json + 模板 → presentation.pptx + 证据 + 变更记录
  verify_deck.py            结构校验：继承链/占位符/文本适配/图片比例/备注/页数
  export_previews.py        PDF/PNG 导出 + pdftotext 交叉检查（pages/page-NN.png）
  make_result.py            result.json（7 契约字段）+ plan.md/claim-source.md/change-log.md
rules/layout_rules.json     字号阶梯、间距、图注格式、可读性阈值（可改）
docs/USAGE.md               使用与方法说明
docs/EXAMPLE.md             最小调用示例（示意，非正式案例结果）
archive/previous-draft/     早前草案归档（python-pptx 方案，未完成，仅存档）
```

## 完整调用流程（论文 + 模板 → pptx + PDF）

```bash
SKILL_DIR=<本仓库根目录>
python3 "$SKILL_DIR/scripts/inspect_input.py" /input /app/work --out /app/work/inspection.json
python3 "$SKILL_DIR/scripts/env_probe.py" --out /app/work/env_report.json
python3 "$SKILL_DIR/scripts/split_pdf_text.py" paper.pdf --out-dir /app/work/paper_text
python3 "$SKILL_DIR/scripts/inspect_template.py" template.pptx --out /app/work/template_report.json
# （LLM 按 SKILL.md 第 3–4 步产出 paper_summary.json 与 plan.json）
python3 "$SKILL_DIR/scripts/build_deck.py" /app/work/plan.json template.pptx \
  --out /app/output/presentation.pptx --evidence /app/work/slide_evidence.json \
  --changes /app/work/change_record.json --rules "$SKILL_DIR/rules/layout_rules.json" --figures-dir /input
python3 "$SKILL_DIR/scripts/verify_deck.py" /app/output/presentation.pptx --max-slides 12 \
  --rules "$SKILL_DIR/rules/layout_rules.json" --out /app/work/verify_report.json
python3 "$SKILL_DIR/scripts/export_previews.py" /app/output/presentation.pptx \
  --out-dir /app/output --slide-evidence /app/work/slide_evidence.json
python3 "$SKILL_DIR/scripts/make_result.py" --case-id <case_id> --plan /app/work/plan.json \
  --outdir /app/output --verify /app/work/verify_report.json \
  --evidence /app/work/slide_evidence.json --changes /app/work/change_record.json \
  --min-slides 8 --max-slides 12
```

最小调用示例（示意输入与输出）见 [`docs/EXAMPLE.md`](docs/EXAMPLE.md)；方法与自查见 [`docs/USAGE.md`](docs/USAGE.md)。

## 适用条件与限制

- 模板需为含母版/版式的真实 pptx；版式缺失时脚本自建兜底并记录；`mode=edit` 支持在起点稿上局部适配（`existing_slide` 指定页）。
- 文本适配与溢出判断是估算模型（字宽启发式，报告标 `est.`），最终以 PDF/PNG 预览人工复核为准。
- PDF 导出依赖容器内 LibreOffice（office-renderer）；缺失时产物降级并如实说明。
- 只读原论文文本，不依据领域标签补造数据；页级证据一律带原文页码与逐字引文。

## 复跑与复核

所有步骤为确定性脚本 + JSON 中间产物：同一 `plan.json`、同一模板与论文可复跑出同一 `presentation.pptx`；`verify_report.json` 的逐页记录与 `change_record.json` 的每次变更支持逐项核对。
