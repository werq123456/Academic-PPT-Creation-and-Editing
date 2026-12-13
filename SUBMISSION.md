# 学术 PPT 生成与编辑 — 作品提交说明

## 好任务

科研人员在组会汇报、开题中期、学位答辩、项目评审与基金汇报中，反复需要将同一篇论文与实验数据表转化为符合机构母版规范的学术幻灯片，并在导师或审稿人反馈后经历多轮局部修订。现有通用 Agent 在该任务中存在五类高频失效：

1. **信息堆砌与叙事失焦**：直接把论文摘要或大段正文复制进文本框，忽视听众背景与时长预算，缺乏“一页一主张”的讲解主线。
2. **证据断链与数据失真**：凭印象取整、错抄单位或样本量，或用占位图/编造曲线替代真实论文图表；更严重的是，当实验数据表发生复核修正时，手工逐处改稿极易导致“图表柱高、嵌入 Excel 工作簿、页标题结论、数据表格、演讲备注”五处数值彼此打架。
3. **改一页毁全局**：重新导出或粗暴覆写 PPTX 时误改母版、主题配色、页脚或其他未请求修改的页面，缺乏字节级作用域隔离与回退依据。
4. **渲染塌版与字体漂移**：缺少真实 LibreOffice / PowerPoint PDF 导出与几何检查，导致文字重叠、溢出边界、图片裁切或字体替换无人察觉。
5. **不可复核与不可比对**：多轮改稿后无法以客观证据证明“到底改了哪几页、为什么改、其他页面是否确实零变化”。

## 好作品

本作品交付一套完整、可独立复跑的学术 PPT 生成与精密修订 Skill（`academic-presentation-creation-and-editing`），由 6 个模块化脚本、4 份工程指南与合成离线验证套件构成：

- **统一证据摄取（`scripts/paper_intake.py`）**：单命令解析 `/input` 下的 PDF 原文（含页码索引与图表标题识别）、CSV/TSV/XLSX 表格、模板母版/版式/主题字体与系统可用字体，并记录所有输入文件的 SHA-256 哈希；支持高 DPI 无损裁剪 PDF 原图（`--crop`）。
- **母版保真生成与结构编辑（`scripts/build_deck.py`）**：严格基于真实 `.pptx`/`.potx` 模板生成可编辑演示稿（`--mode new`）或执行增删重排页（`--mode edit` + `keep_slides`），支持粗体引导短句、原生可编辑图表与表格、等比例安全裁图、公式与卡片块、页底来源脚注及结构化演讲备注，自动输出 `slide_evidence_map.json` 与 `speaker_notes.md`，并通过规范化 XML 哈希校验模板零破坏。
- **源表联动原子修订引擎（`scripts/revise_deck.py`）**：先通过 `inspect` 精确盘点每页 `shape_id`、原生图表系列/数据点/类目、表格行列与备注；再通过 `apply` 在 OOXML ZIP 部件层级执行定点修订。核心创新是 **`source_updates` 原子联动机制**：从 `before_table` 与 `after_table`（CSV/TSV，或经核实的勘误值）读取一次修订数值，同步更新原生图表 XML 缓存（`<c:numCache>`）、嵌入 `.xlsx` 工作簿单元格、页标题、数据表格单元格与演讲备注，自动校验固定坐标轴范围、在备注追加来源定位，**校验所有未涉及的 PPTX ZIP 部件保持 100% 字节一致**，并在保存后重新打开 PPTX 逐项复验（`verified_after_reopen: true`）。
- **真实渲染审计与逐页像素差异对比（`scripts/render_and_audit.py` + `scripts/visual_diff.py`）**：调用真实 LibreOffice Impress 或 Windows PowerPoint 导出 PDF 与逐页 PNG、拼合全局缩略图 `contact_sheet.png`，执行空白页、文本越界/重叠、字体一致性与整稿一致性审计；修订场景下使用 `visual_diff.py` 在同等 DPI 下逐页像素级比对修订前后 PDF（支持 `--allow-page`、`--require-page` 与增删页 `--page-map`），输出红框标注的三联差异对比图（`Before | After | Pixel Delta`），以像素级证据证实修改局部性。
- **动态契约封装（`scripts/build_result.py`）**：读取 `/input/case.json` 的 `output_contract`，自动汇总交付件、证据映射、修订日志、像素差异报告与诚实不确定性说明，写入 `/app/output/result.json`。

**适用条件与边界**：依赖 Python 3.9+（`python-pptx`、`lxml`、`PyMuPDF`、`Pillow`、`openpyxl`、`pandas`），真实渲染依赖 LibreOffice 或 Windows PowerPoint。不负责论文代写、数据编造或外部链接工作簿的跨文件修改；当遇到扫描位图缺原始表、字体缺失或渲染器不可用时，工具显式降级并在 `uncertainties` 中如实披露。

## 好效果

我们在完全离线的合成科研演示基准（`scripts/self_test.py`，基于 `examples/paper_excerpt.md` 与 `evaporation_before.csv` → `evaporation_reviewed.csv`）上进行了端到端实测验证（正式测评案例得分由评测平台独立产生，此处不编造任何平台分数）：

1. **端到端建稿与母版保真**：在真实 16:9 `.potx` 模板上生成 4 页学术汇报稿（时长预算 `290 s / 300 s`），包含原生可编辑柱状图、数据表、粗体要点、页底引用与讲稿；`template_preserved_intact = true`，真实渲染审计 `verdict = PASS`，`single_master_coverage_pct = 100.0%`，内容页标题纵坐标离散度 `0.0 in`。
2. **源表驱动四处同步原子修订**：将 `Bi-Layer` 蒸发速率从 `2.48` 修正为 `2.61 kg m^-2 h^-1`，一次 `revise_deck.py apply` 同步更新第 3 页原生图表 `<c:numCache>`、嵌入 `.xlsx` 单元格、第 3 页标题、第 3 页表格单元格 `[4, 2]` 及第 3 页演讲备注并追加来源定位，重开复验全部通过（`verified_after_reopen = true`）；PPTX 压缩包内其余所有未修改部件（包括第 1、2、4 页、母版、版式与主题）100% 字节一致。
3. **像素级局部性验证与对抗拦截**：`visual_diff.py` 对前后真实导出 PDF 的 120 DPI 逐页像素比对证实仅第 3 页发生变化（`changed_pages = [3]`，`unchanged_pages = [1, 2, 4]`，`outside_requested_scope = []`，`verdict = PASS`），并生成清晰的三联差异图供人工核验；同时对抗测试验证了错误 `source_sha256` 拦截、越界页面修改拦截、动态契约字段对齐与提交包纯文本约束合规。
