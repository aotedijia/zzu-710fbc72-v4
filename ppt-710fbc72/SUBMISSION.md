# SUBMISSION — Academic PPT Template & Layout Adaptation Skill (`academic-ppt-template-adapter`)

## 1. 好任务（Problem & Motivation）

在科研投稿、项目答辩和国际会议中，研究者常需要将已有学术演示文稿或原论文材料迁移套用至指定机构/会议 `.pptx` 模板（如 4:3 转 16:9、更换母版主题色与字体、统一页脚页码与图表比例）。基础 Agent 在此场景下存在五类高频失效：
- 仅修改局部配色或只改封面与前几页，导致整册仍挂在旧母版下或前后版式割裂；
- 忽视模板占位符几何坐标与页脚区域，导致文本框溢出画布或遮挡机构页脚/页码；
- 强行拉伸论文图表填满容器，造成坐标轴与字号变形失真；
- 迁移过程中丢失原生表格、演讲备注或论文页级证据定位；
- 忽略字体可用性与色觉/明度对比度，导出 PDF 后发生字体替换与版面崩坏。

## 2. 好作品（Skill Architecture, Usage & Applicability）

本作品交付一个独立可运行的 Agent Skill（入口 [SKILL.md](SKILL.md)，脚本位于 `scripts/`，规范与预设位于 `references/`），覆盖**存量文稿跨模板迁移**、**论文+模板从零构建**与**整册批量一致性审计**三大核心链路：
1. **深度模板画像**（`inspect_pptx_template.py`）：直接解析目标 `.pptx` 的 Slide Master、全部 Slide Layouts、占位符类型与坐标、`a:clrScheme` 12 项主题色、`a:fontScheme` 主题字体与页脚安全区，输出 `template_profile.json`。
2. **整册无损跨模板迁移引擎**（`migrate_deck_to_template.py`）：完整抽取源文稿全部页面（标题、要点、嵌入图片原始二进制、原生表格与演讲备注），在目标模板真实母版与版式上逐页重建整册（兼容 4:3 ↔ 16:9 画布切换），自动等比缩放图片、避让目标模板页脚、继承主题色与字体，并输出逐页 `migration_deviation_report.json` 与 `slide_evidence_map.json`。
3. **论文+模板保真构建与保源编修**（`extract_paper_assets.py`、`validate_deck_spec.py`、`build_deck.py`、`edit_pptx.py`）：支持 PDF 文本/图注/结构化表格抽取与 200 DPI 裁图、单图与多图并列排版、原生 `BODY`/`Two Content` 占位符真实复用（按宽高与中英文有效宽度防溢出、Linux 等宽字体映射、10 行高亮保留表格）、中英文图注/数值/过度断言前置校验、三段式非复读备注及原地编辑（含 `insert_slide`/`add_image` 与 `change_log.json`）。
4. **LibreOffice 渲染与 14 项模板合规/批量一致性审计**（`render_and_audit_pptx.py`、`build_result_json.py`）：导出真实 PDF 与逐页 PNG，除越界、重叠、图片畸变（≤8%）、备注去重与证据覆盖外，专门校验**母版真实继承 (`template_master_inheritance`)**、**跨页批量一致性 (`batch_consistency_check`)** 与 **WCAG 明度对比度 (`wcag_color_contrast`)**，汇总生成契约校验的 `result.json`。

- **适用条件**：已有 `.pptx` 跨模板/跨比例（4:3 ↔ 16:9）无损迁移、论文材料套用指定 `.pptx` 机构/会议模板、以及整册批量排版一致性修复与导出核验。
- **能力边界**：不负责替代研究者重算统计检验或重绘原始实验图像；对缺少特定自定义母版版式的模板，以安全版心内对齐元素作为明确记录的回退策略。

## 3. 好效果（Verification & Comparative Evidence）

- **公平对照原则**：正式 3 案例 × 3 次重复的 Baseline Agent vs. Skill Agent 评分由 Harbor 评测平台统一运行生成，本提交不包含预制答案或编造基准分数。
- **确定性增益机制**：通过直接读取 `a:clrScheme`/`a:fontScheme` 与占位符坐标，彻底消除“只改前几页”或“硬编码覆盖配色”问题；通过整册自动化迁移脚本与 14 项母版继承/批量一致性/WCAG 对比度审计，显著降低人工返工页数并保障导出 PDF/PNG 与源 `.pptx` 一致。
- **本地自动化自测**：`tests/run_self_test.py` 在临时沙箱动态构造 4:3 旧主题源文稿（含真实图片、原生表格与备注）与 16:9 自定义绿色主题机构模板（含页脚/页码占位符），实测跨比例整册迁移、论文+模板新建、原地编修、14 项合规审计与 `result.json` 契约校验全部 PASS。
