---
name: resume-cn-optimizer
description: 面向中国大陆求职场景的中文简历优化与排版技能，内置用户认可的两套单栏样式：A 墨蓝稳投版（ATS/网申主投）与 B 青灰轻设计版（线下/展示）。当用户要求优化中文简历、按 JD 改写简历、把简历排成一页、重做墨蓝或青灰风格、生成 ATS 友好 DOCX/PDF、或制作简历模板样张时使用。强制遵守事实边界，不编造经历、数据、学校、公司或证书。
---

# 中文简历优化与两套样式生成

## 先读规则

动手前按需读取：

- 内容、事实边界、ATS 与广告合规：`references/content-rules.md`
- JD 拆解、证据映射与评分：`references/jd-and-scoring.md`
- 改写示例与反例：`references/rewrite-examples.md`
- A/B 两套版式的色值、字号、间距和交付检查：`references/style-spec.md`
- 数据结构示例：`assets/example_data.json`

## 硬规则

1. 只使用用户提供的简历、JD、补充回答和明确标注的估算；不编造学校、公司、岗位、项目、证书、工具、职责、数据或成果。
2. 不把“参与/协助/跟进”升级为“负责/主导/独立完成”。
3. 缺少年限、数字、公司、学校、目标岗位等关键信息时，先问不超过 8 个高价值问题；不要用模型推断补齐。
4. 没有 JD 时只做基础诊断和改写，明确说明不能计算岗位匹配度。
5. 简历必须控制在 1 页、单栏；不使用照片、图标、双栏或文本框堆叠正文。
6. 版面只允许 A 或 B 两套样式，不重新发明第三套；不改已定色值和字号。
7. 虚拟样张必须带 `sample_notice`（如“虚拟样张 · 仅供版式展示”），公开广告中使用“示例姓名/示例城市/示例院校/示例公司/example.com”，不暗示真实客户或保证录用。
8. 评分和检查只代表材料质量/解析结果，不代表真实 ATS 通过率或录用概率。

## 工作流

### 1. 收集与判断

读取用户简历和 JD，提取：

- 目标岗位、行业、学历/年限、城市、联系方式
- 必须项、加分项、职责关键词、工具关键词
- 现有经历中可验证的事实与数字
- 缺什么：缺岗位目标、缺经历细节、缺量化数据、缺学历/证书信息

信息不足会影响结论时，先列“还需要你补充的信息”，再暂停生成；信息足够则进入下一步。

### 2. 内容改写

按 `references/content-rules.md` 执行：

- 一页结构：页头 → 摘要 → 核心优势 → 工作/实习经历 → 专业技能 → 教育背景。
- 摘要 2–3 行，包含学历/年限 + 岗位 + 最强 2–3 个证据。
- 核心优势 2–3 条，每条与 JD 的必须项对应。
- 经历每条使用“前导词：动作 + 对象 + 结果/数字”，每段 3–5 条。
- 关键数字和工具名加粗，但每段不超过 2–3 处。
- 输出“改写说明”和“待确认事实”各不超过 5 条；未确认事实不得进入最终投递版。
- 把结果写入 `resume_data.json`，字段结构参照 `assets/example_data.json`：
  - `personal`: `name`, `target_role`, `location`, `phone`, `email`
  - `header_tags`（B 版页头 3 个标签）
  - `summary`: `text`, `highlights`
  - `highlights`: 全局强调词，正文出现的子串会加粗
  - `advantages`: `[{label, text}]`
  - `experience`: `[{company, date, role, location, bullets:[{label, text, highlights?}]}]`
  - `skills`: `[{label, text}]`
  - `education`: `[{school, detail, date}]`
  - `sample_notice`: 仅虚拟样张填写

写完 JSON 后先预检：

```bash
python scripts/preflight_check.py --input resume_data.json --style A
```

`errors` 必须修完；`warnings` 要逐条判断：日期格式、示例提示、超页风险不能忽略，条数/字数建议按实际内容取舍并在交付说明中写清。

### 3. 选择样式

- 默认主投：A 墨蓝稳投版（`--style A`）——白底、深墨蓝、摘要浅灰蓝框，适合网申/ATS/国企/传统行业。
- 展示或线下：B 青灰轻设计版（`--style B`）——深青绿页头、浅青绿栏目条，仍是单栏。
- 用户指定“墨蓝/青灰”时直接按指定样式；用户没有指定且是网申场景时默认 A。
- 仅当用户明确要对比或有展示需求时，同时生成 A、B 两版。

### 4. 生成 DOCX

运行：

```bash
python scripts/build_resume_docx.py --input resume_data.json --output 姓名_岗位_墨蓝稳投版.docx --style A
python scripts/build_resume_docx.py --input resume_data.json --output 姓名_岗位_青灰轻设计版.docx --style B
```

要求：

- 脚本会按固定版式生成，不要手动改字体/颜色/边距。
- 输出文件名用 `姓名_岗位_样式名.docx`；保存到用户项目目录。
- 若现有 DOCX 来自用户认可的旧样张，优先用 JSON 重新生成，不要直接在旧稿上叠格式。
- 若当前 Python 缺少 `python-docx`，不要静默安装到 C 盘；先说明环境，请用户确认安装位置或改用可用的 Word 自动化方式。

### 5. 导出 PDF 并验证页数

Windows 且装有 Word 时运行：

```powershell
pwsh -File scripts/export_and_check.ps1 -DocxPath "姓名_岗位_墨蓝稳投版.docx" -PdfPath "姓名_岗位_墨蓝稳投版.pdf"
```

- 读取 JSON 输出：`ok=true` 才是 1 页；`pages>1` 必须删减内容后重跑，不得缩小字号或页边距。
- 若返回 `error` 或当前环境没有 Word：明确说明“页数未机器验证”，请用户打开 DOCX 检查；不要把未验证说成 1 页。
- 有开源 ATS 解析工具时，可额外检查：1 页、单栏、文本可复制、栏目识别通过；没有工具则不编造分数。

### 6. 交付前自查

按 `references/style-spec.md` 的清单检查，并在回复中列出 3 个最容易错的点及依据：

- 是否 1 页、单栏、无照片/图标/双栏；
- 是否保留原事实强度、没有新增数据或成果；
- 栏目标题是否为纯中文（无 `▍` 等装饰字符）；
- 日期是否右对齐、格式统一；
- 虚拟样张是否带页脚提示，客户版是否删除 `sample_notice`；
- 需要给分时，按 `references/jd-and-scoring.md` 的五维评分写依据，不能写成“真实 ATS 通过率”。

### 7. 交付与清理

- 交付最终 DOCX（必需）；PDF 在成功导出时一并交付；不交付 JSON、脚本和中间 PDF，除非用户索要。
- 不生成压缩包，除非用户明确要求。
- 不把测试样张、预览图、解析缓存留在用户项目目录；临时文件放系统临时目录并删除。
- 回复先给结论，再用简短表格说明 A/B 差异、修改点和待确认事实；不要重复长篇报告。

## 常用触发说法

“帮我改中文简历”“按这个 JD 优化”“做一页简历”“墨蓝版/青灰版”“ATS 友好”“校招/社招中文简历”“把这份简历排得好看点”“做一份虚拟样张”。