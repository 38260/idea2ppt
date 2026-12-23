# idea2ppt

一个可移植的 Agent Skill，用于从论文或项目材料与现有 PPT 模板制作模板一致、内容可编辑、经过真实 PowerPoint 渲染校准的汇报。

版本：`0.1.0`

GitHub：<https://github.com/38260/idea2ppt>

## 能力范围

- 阅读论文终稿与模板，按用户指定的汇报时长、页数或页数范围规划结题、答辩和组会汇报。
- 先生成每页高清参考预览，支持用户逐页评审后再制作。
- 沿用模板母版和页面尺寸，用原生文本框、形状、渐变和表格重建 PPTX。
- 从论文 PDF 提取架构图、曲线、公式图与样例。
- 用真实 PowerPoint 渲染，比较参考图并验收。
- 写入隐藏口播备注，检查对象边界、字体、表格与占位残留。

## 目录

```text
idea2ppt/
├── SKILL.md
├── README.md
├── requirements.txt
├── assets/
│   ├── preview_starter.html
│   ├── plan_template.md
│   ├── todo_template.md
│   └── audit_config.example.json
├── evals/
│   └── evals.json
├── references/
│   ├── workflow.md
│   ├── template_measurement.md
│   ├── native_objects.md
│   ├── rendering_qa.md
│   └── case_study.md
└── scripts/
    ├── deck_lib.py
    ├── inspect_template.py
    ├── extract_pdf_assets.py
    ├── render_html_previews.py
    ├── render_pptx.ps1
    ├── audit_pptx.py
    ├── compare_images.py
    └── smoke_test.py
```

## 安装到其他 Agent

### 1. 复制 Skill 源目录

直接把整个 `idea2ppt` 目录复制到目标 Agent 的 Skill 搜索目录。Codex 常见位置包括用户级 `~/.codex/skills/idea2ppt` 或项目级 `.codex/skills/idea2ppt`。其他兼容 Agent 使用其自身的 Skill 目录规范。

Windows PowerShell 示例：

```powershell
git clone https://github.com/38260/idea2ppt.git D:/skills/idea2ppt
$source = 'D:/skills/idea2ppt'
$target = Join-Path $HOME '.codex/skills/idea2ppt'
Copy-Item -LiteralPath $source -Destination $target -Recurse
```

复制前确认目标不存在，避免覆盖旧版本。安装后重新加载 Agent 或新开会话，让 Skill 列表刷新。

### 2. 安装 Python 依赖

在目标 Agent 的项目虚拟环境中运行：

```powershell
python -m pip install -r requirements.txt
```

至少需要 Python 3.10。`python-pptx`、`Pillow`、`PyMuPDF`、`lxml` 和 `numpy` 用于生成、提取和验收。`PyYAML` 用于 Skill 结构校验。

### 3. 准备渲染环境

- 生成原生 PPTX 可在 Windows、macOS 或 Linux 上完成。
- 精确验收建议使用 Windows 桌面版 Microsoft PowerPoint，以支持 COM 自动化。
- HTML 预览优先使用 Python Playwright。未安装时脚本会尝试本机 Chrome 或 Edge 无头截图。
- 没有 PowerPoint 时仍可生成 PPTX，但必须向用户说明未完成真机渲染验收。

### 4. 运行安装冒烟测试

```powershell
python scripts/smoke_test.py
```

测试会在临时目录生成一个小型模板、两页原生 PPTX、备注与表格，运行结构审计。如果当前机器有 PowerPoint，还会调用 `render_pptx.ps1` 导出两页 PNG，再运行图像对比工具。测试结束自动清理临时目录。

## 使用方式

安装后可以直接用自然语言触发。

### 阶段 A，只做规划和预览

```text
根目录有我的论文终稿和 PPT 模板。请用 idea2ppt：
根据论文和模板规划一个 8 分钟、10 到 12 页的组会汇报，
每页生成一张最终参考预览图，放到单独文件夹，先不要制作 PPT。
```

预期交付：

- `plan.md`，含时间表、模板映射、数据口径和口播稿。
- 每页一张高清 PNG。
- 可选的 `overview.png` 总览。
- 预览阶段不生成 PPTX。

汇报时长、页数范围、听众和讲述深度均可由用户定制。Skill 不把 5 分钟或固定页数写死。用户没有指定时，Agent 应先询问关键约束，或说明采用的合理假设和可调整方式。

### 阶段 B，转为可编辑 PPT

```text
预览可以直接用。请按 idea2ppt 的最终制作流程，
参考图片一比一实现为可编辑 PowerPoint。
文字、形状、箭头和表格保持原生对象，写入口播备注，并用真实 PowerPoint 渲染验收。
```

预期交付：

- 继承原模板尺寸和主题的可编辑 PPTX。
- 每页 PowerPoint 真机渲染 PNG。
- 结构、字体、表格、备注、边界和图像对比报告。
- 如启用 Git，按逻辑功能分批提交。

## 手动工具示例

### 查看模板

```powershell
python scripts/inspect_template.py template.pptx --json template-info.json --export-media template-media
pwsh -NoProfile -File scripts/render_pptx.ps1 -InputPptx template.pptx -OutputDir template-renders
```

### 提取论文素材

```powershell
python scripts/extract_pdf_assets.py list paper.pdf --page 4
python scripts/extract_pdf_assets.py image paper.pdf --xref 81 --out assets/architecture.png
python scripts/extract_pdf_assets.py render paper.pdf --page 7 --clip 398,82,547,179 --zoom 6 --out assets/curve.png
```

### 渲染预览 HTML

每个 HTML 文件对应一页固定画布：

```powershell
python scripts/render_html_previews.py --html-dir preview-src --out-dir preview --width 1280 --height 720 --scale 2 --contact-sheet preview/overview.png
```

### 渲染并审计 PPTX

```powershell
pwsh -NoProfile -File scripts/render_pptx.ps1 -InputPptx final.pptx -OutputDir renders/final
python scripts/audit_pptx.py final.pptx --config audit.json --render-dir renders/final --reference-dir preview --json qa.json
python scripts/compare_images.py --actual-dir renders/final --reference-dir preview --json compare.json
```

## 关键设计

- 两阶段检查点保护用户时间，先预览后制作。
- 坐标换算从模板实际 EMU 和磅值推导，不硬编码 0.75 或 1.25。
- 原生对象库封装文本、字体、渐变、形状、图片、表格和备注。
- 真机渲染与结构审计分开，视觉问题不能只靠 XML 判断。
- 文件改名或 PowerPoint 重存后，以当前实际文件为准，不用 Git 旧版自动覆盖。

## 已知边界

- 论文图内部的公式、坐标轴和文字属于图片内容，不能作为普通文本框编辑。
- HTML 与 PowerPoint 使用不同字体光栅化和渐变实现，像素误差通常非零。
- 本 Skill 不依赖任何 GPT 或在线模型服务。实际由哪个 Agent 执行取决于宿主环境。
- 不包含用户特定论文、校标或模板资产。每次任务从工作区读取用户文件。
- 不提供压缩安装包，直接复制源目录即可。

## 校验

```powershell
python scripts/smoke_test.py
python C:/path/to/skill-creator/scripts/quick_validate.py .
```

更详细方法从 `SKILL.md` 开始，按需阅读 `references/` 下的专题文档。
