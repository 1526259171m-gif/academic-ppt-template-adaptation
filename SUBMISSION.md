# SUBMISSION — 学术 PPT 模板与格式适配（ppt-710fbc72）

## 好任务

科研人员需要稳定完成「模板套用、版式约束、字体颜色、图表适配、批量一致性」，但现有 Agent 常见失败模式是：论文原文整段粘进默认模板（母版与版式并未真正继承）、文本框溢出靠把字号压到不可读、图表被拉伸变形、图号与正文引用错位、只修封面和前三页、导出 PDF 后字体被替换或图片丢失。产物"看起来像 PPT"却进不了真实科研流程。

本题要求围绕「学术 PPT 模板与格式适配」制作可被 Agent 调用的 Skill，在组织方 3 个固定科研案例上真实运行：把论文组织成结构清楚、证据可追溯、可编辑并符合模板要求的学术汇报，且全过程可复核。选题真实、边界清晰，值得做，因为「真实继承版式 + 证据可追溯 + 可复跑」正是科研汇报流水线的缺口。

## 好作品

本作品是**工作流型 Skill + 纯标准库确定性脚本**的组合：LLM 负责论文主线与页级主张（组织页面），脚本负责版式落地与证据留存（保留证据映射）。

关键流程（详见 `SKILL.md` 与 `README.md`）：

1. **输入盘点**：读 `/input/case.json` 得材料与约束（页数、时长、output_contract 字段）。
2. **论文分页提取**：`split_pdf_text.py` 用 pdftotext 产出全文与逐页文本，证据定位到页。
3. **模板盘点**：`inspect_template.py` 列出母版/版式/占位符/主题字体与主题色，只从盘点结果选版式。
4. **页级设计**：LLM 产 `plan.json`（每页 purpose/layout/title/bullets/figures/notes/evidence）。
5. **继承式建册**：`build_deck.py` 复制模板 zip 后逐字节保留母版/版式/主题，新页只写 `(type, idx)` 占位符绑定（不写几何），字号阶梯处理溢出（下限截断并记录），图片等比 contain、图注带来源，讲稿入真实 notesSlide。
6. **结构校验**：`verify_deck.py` 逐页验证 slide→layout→master 继承链、占位符合法性、文本适配、图片比例、备注、页数。
7. **导出渲染**：`export_previews.py` 用 soffice/pdftoppm 出 PDF/PNG，pdftotext 回读逐页交叉检查 token。
8. **结果装配**：`result.json` 含 case_id、全部 output_contract 字段、诚实 status、sources、uncertainty、change_records。

输入：论文 PDF、模板 PPTX、图件、case 约束。输出：可编辑 `deck.pptx`、`preview.pdf`、逐页 PNG、页级证据映射、校验与变更记录。适用条件：真实 PowerPoint 模板 + 学术汇报场景；模板无版式/无 notesMaster/渲染器缺失均有兜底或如实降级路径（见 SKILL.md 异常处理矩阵）。脚本只依赖 Python 标准库，可在无 python-pptx、无 pip 的评测沙箱运行。

## 好效果

与基础 Agent（无 Skill）的预期对照（按本题失败模式逐条）：

- 母版/版式继承：基础 Agent 常把原文粘成普通文本框；本 Skill 每个 slide 引用模板版式且占位符只写 type/idx，继承链由 `verify_report.json` 逐页可查。
- 溢出处理：基础 Agent 靠压字号硬塞；本 Skill 用可解释字号阶梯（30→16/18→12/12→10，行高 1.25，字宽启发式），每步降档与截断记录在 `change_record.json`。
- 图表：基础 Agent 拉伸变形；本 Skill 按像素等比 contain 缩放，校验脚本对实际像素复核宽高比。
- 图号/引用：图注固定「图 N | 来源：论文 Fig. N（p. 页号）」格式，证据映射逐页含原文引文与页码。
- 批量一致性：页脚统一、页码继承版式、整册一次生成后逐页校验，而非只修前三页。
- 导出渲染：PDF 回读交叉检查捕获字体替换/内容丢失，渲染器缺失时如实记录而非伪造。

可验证性：同一 plan.json + 同一模板/论文可复跑出同一 deck；`verify_report.json` 与 `change_record.json` 支持逐页、逐项核对；`slide_evidence.json` 把每页内容定位到论文页码与原文引文。提交包只含文本文件，不夹带预制答案或正式测试输出。
