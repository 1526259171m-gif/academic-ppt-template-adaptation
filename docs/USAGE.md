# 使用与方法说明（academic-ppt-adapt）

## 1. 用途

把一份固定的科研材料（论文 PDF / 研究材料）转成结构清楚、证据可追溯、可编辑、真实继承模板版式的学术演示稿（组会 / 开题 / 答辩 / 评审 / 基金）。Skill 面向可被 Agent 调用的场景：LLM 负责论文主线与页级主张（组织页面），纯标准库脚本负责版式落地、校验与导出（保留证据映射）。

## 2. 输入（平台运行环境提供）

- `/input/case.json` —— 任务要求：`case_id`、`mode`（create/edit）、`slides`{min,max}、`audience`、时长、`language`、`source_preservation`、`template` 路径；
- `/input/material.json` —— 材料清单与元数据（论文路径、图件路径）；
- `/input/artifacts/slide-workorder.json`（若有）—— 逐页工作单（叙事角色/指定编辑项）；
- `/input/artifacts/target-template.pptx` —— 目标模板（母版+版式）；
- `/input/artifacts/starting-deck.pptx` —— `mode=edit` 时的编辑起点稿；
- 论文 PDF —— 源内容与图表/数据。

## 3. 输出（写到 `/app/output/`）

| 文件 | 说明 |
|-|-|
| `presentation.pptx` | 真实可编辑演示稿（slide 引用模板版式，占位符只写 (type,idx)，继承链可查） |
| `presentation.pdf` | 实际导出的 PDF |
| `pages/page-01.png …` | 逐页 PNG 预览 |
| `plan.json` / `plan.md` | 页级计划（每页角色、主张、图引用、备注） |
| `claim-source.md` | 页级证据映射（主张 → 图/表/章节/页 + 逐字证据） |
| `change-log.md` / `timing.md` | 修改记录 / 时间线 |
| `template_report.json` | 模板盘点（母版/版式/占位符/主题字体与主题色） |
| `verify_report.json` | 逐页结构校验（继承链、文本适配、图片比例、备注、页数） |
| `export_report.json` | 导出步骤与 PDF 文本交叉检查 |
| `result.json` | 7 个根字段：`case_id, status, editable_source, export_artifact, content_map, compliance_checks, exceptions` |

## 4. 调用流程

```bash
SKILL_DIR=<Skill 安装目录>   # 评测环境为 /skills/weekly-skill；本地为本仓库根

# ① 输入盘点
python3 "$SKILL_DIR/scripts/inspect_input.py" /input /app/work --out /app/work/inspection.json
python3 "$SKILL_DIR/scripts/env_probe.py" --out /app/work/env_report.json
# ② 读 case.json / material.json / workorder，提取约束
# ③ 论文文本提取与分页
python3 "$SKILL_DIR/scripts/split_pdf_text.py" /input/<paper.pdf> --out-dir /app/work/paper_text
# ④ 模板盘点
python3 "$SKILL_DIR/scripts/inspect_template.py" /input/artifacts/target-template.pptx --out /app/work/template_report.json
# ⑤（LLM）写 /app/work/plan.json（页级计划，含逐字证据与讲稿）
# ⑥ 继承式建册
python3 "$SKILL_DIR/scripts/build_deck.py" /app/work/plan.json /input/artifacts/target-template.pptx \
    --out /app/output/presentation.pptx --evidence /app/work/slide_evidence.json \
    --changes /app/work/change_record.json --rules "$SKILL_DIR/rules/layout_rules.json" --figures-dir /input
#   mode=edit：plan 中每页写 existing_slide（起点稿 0 起页码）
# ⑦ 结构校验
python3 "$SKILL_DIR/scripts/verify_deck.py" /app/output/presentation.pptx \
    --max-slides <slides.max> --rules "$SKILL_DIR/rules/layout_rules.json" --out /app/work/verify_report.json
# ⑧ 导出 PDF + 逐页 PNG + 文本交叉检查
python3 "$SKILL_DIR/scripts/export_previews.py" /app/output/presentation.pptx \
    --out-dir /app/output --slide-evidence /app/work/slide_evidence.json
# ⑨ 汇总结论
python3 "$SKILL_DIR/scripts/make_result.py" --case-id <case_id> --plan /app/work/plan.json \
    --outdir /app/output --verify /app/work/verify_report.json \
    --evidence /app/work/slide_evidence.json --changes /app/work/change_record.json \
    --min-slides <min> --max-slides <max>
# ⑩ 手写 timing.md；核对 result.json 七字段与 status 诚实
```

## 5. 关键方法

- **页级主张规划**：一页一个叙事角色（封面/问题/方法/结果/讨论/结论），每页要点 ≤ 6 条、每条 ≤ 90 字；「结果页 = 一条核心数字 + 一张图/表」为默认骨架；页数遵守 case 的 min–max。
- **证据映射**：每条要点在 `plan.json` 带 `sources`（kind/ref/location/verbatim 原文逐字），由 `make_result.py` 汇总为 `content_map` 与 `claim-source.md`，数字可复核、不按印象取整。
- **模板约束**：脚本复制模板 zip 后**逐字节保留母版/版式/主题**，新页只写占位符 (type,idx) 不写几何——尺寸/位置/字体/主题色随版式继承；不删改母版与版式；`verify_report.json` 逐页验证 slide→layout→master 继承链。
- **溢出阶梯**：文本适配按字号阶梯（标题 30→16、正文 18→12、图注 12→10，行高 1.25，CJK 字宽≈1×字号、拉丁≈0.52×字号）降档，到下限才截断加省略号；每步记入 `change_record.json`，可复核、可解释。
- **图表诚实性**：只插入真实图片文件，按像素等比 contain 缩放居中（绝不拉伸）；缺图/坏图记 exceptions 并画带原文编号的占位框；有真实数据时才允许重绘；图注固定「图/Fig N | 来源：论文 Fig. N（p. 页号）」。
- **导出交叉检查**：soffice 出 PDF → pdftoppm 出 PNG → pdftotext 回读 PDF，逐页核对标题/图注 token，捕获字体替换与内容丢失；渲染器缺失时如实 `skipped`。

## 6. 依赖与环境

- Python 3（≥3.8），**仅标准库**，无第三方运行依赖；
- LibreOffice（`soffice --headless`）PPTX→PDF；
- `pdftoppm` 逐页 PNG、`pdftotext` 论文文本提取（扫描件改用 OCR 工具并标注）。

## 7. 适用边界与限制

- 适用：已有明确源材料、需要「同一材料 → 幻灯片」且要求可复核的场景。
- 不适用：文献综述精读、科研绘图算法本身、文字润色、PPT 软件插件开发。
- 已知限制：文本适配是估算模型（`verify_report.json` 标 `est.`），最终以 PNG 预览人工复核；跨语言术语一致性依赖 `plan.json` 阶段保留原文措辞；论文正文图若无法提取为图像，用带编号占位框 + exceptions 说明。

## 8. 自查清单

1. 页数符合 case min–max；2. 关键数字与论文逐字一致；3. 每页有来源定位（页/图/表/章节）；4. 图注与编号同原文；5. PDF 可打开、无溢出/裁切（对照 PNG）；6. 模板母版/版式未被修改（verify 继承链 pass）；7. `result.json` 七个根字段齐备、status 诚实。
