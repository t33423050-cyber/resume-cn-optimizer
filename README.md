# resume-cn-optimizer

面向中国大陆求职场景的中文简历优化 Skill：岗位拆解、事实边界检查、内容改写、五维诊断，以及 **A 墨蓝稳投版 / B 青灰轻设计版** 两套单栏 DOCX 生成。

## 能力

- 按目标岗位 JD 拆解必须项、加分项与关键词，不编造经历或数据。
- 将经历改写为“前导词 + 动作 + 对象 + 结果/数字”，控制在一页单栏。
- 固定两套版式：
  - **A 墨蓝稳投版**：白底、深墨蓝、浅灰蓝摘要框，适合网申 / ATS / 国企 / 传统行业。
  - **B 青灰轻设计版**：深青绿页头、浅青绿栏目条，适合线下展示 / 轻设计场景。
- 内置预检脚本和 Word 导出页数检查脚本。

## 目录结构

```text
resume-cn-optimizer/
├── SKILL.md
├── assets/
│   └── example_data.json
├── references/
│   ├── content-rules.md
│   ├── jd-and-scoring.md
│   ├── rewrite-examples.md
│   └── style-spec.md
└── scripts/
    ├── build_resume_docx.py
    ├── preflight_check.py
    └── export_and_check.ps1
```

## 使用方式

将本目录作为 Skill 加载后，对助手说：

> 帮我按这份 JD 优化中文简历，生成墨蓝版和青灰版各一份。

生成前建议先准备 `resume_data.json`，字段结构参考 [`assets/example_data.json`](assets/example_data.json)。

```bash
python scripts/preflight_check.py --input resume_data.json --style A

python scripts/build_resume_docx.py --input resume_data.json --output 姓名_岗位_墨蓝稳投版.docx --style A
python scripts/build_resume_docx.py --input resume_data.json --output 姓名_岗位_青灰轻设计版.docx --style B
```

Windows 且本机装有 Word 时，可导出 PDF 并检查页数：

```powershell
pwsh -File scripts/export_and_check.ps1 -DocxPath "姓名_岗位_墨蓝稳投版.docx" -PdfPath "姓名_岗位_墨蓝稳投版.pdf"
```

依赖：Python 3、`python-docx`；PDF 页数检查需要 Windows + Microsoft Word（通过 COM 调用）。

## 规则要点

- 只使用简历原文、JD 和候选人明确确认的信息；不编造学校、公司、岗位、证书、工具、职责、数据或成果。
- 简历默认 1 页、单栏、无照片/图标/双栏；不靠缩小字号或页边距塞内容。
- 虚拟样张必须标“虚拟样张 · 仅供版式展示”，公开广告使用示例姓名、示例城市、示例院校、示例公司。
- 评分只代表材料诊断与解析结果，不代表真实 ATS 通过率或录用概率。

## License

仓库未附带开源许可证；如要复用或二次分发，请先联系仓库所有者确认授权。
