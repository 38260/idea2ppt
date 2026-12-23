# 渲染与验收

PPTX 能被解析只证明文件结构存在。版式是否正确，需要真实渲染和逐页检查。

## 1. PowerPoint 真机渲染

Windows 下运行：

```powershell
pwsh -NoProfile -File scripts/render_pptx.ps1 `
  -InputPptx E:/path/final.pptx `
  -OutputDir E:/path/renders/final `
  -Width 1920 -Height 1080
```

脚本通过 COM 创建 PowerPoint 实例，以只读、无窗口方式打开指定文件，逐页导出 PNG，只关闭该演示文稿。它不会退出用户正在使用的 PowerPoint，也不会修改输入文件。

注意：

- PowerShell 7 不支持旧的 `[Runtime.InteropServices.Marshal]::GetActiveObject`，使用 `New-Object -ComObject PowerPoint.Application`。
- COM 对 Windows 原生反斜杠路径最稳妥。传入前用 `Resolve-Path` 转为本机绝对路径。
- 只关闭自己打开的 `Presentation` 对象，不要调用全局 Quit。
- 同一文件若正在被 PowerPoint 编辑，渲染副本更安全。

## 2. 非 Windows 或没有 PowerPoint

可以继续用 `python-pptx` 生成和结构审计，但最终页面不能称为 PowerPoint 真机验收。

可选方案：

- 在 Windows 机器上补做 COM 渲染。
- 使用 LibreOffice 无头导出，并说明字体、渐变和表格可能不同。
- 仅交付 PPTX 与结构报告，明确未完成视觉渲染。

## 3. 审计配置

`scripts/audit_pptx.py` 接受 JSON 配置。示例见 `assets/audit_config.example.json`。

常用字段：

| 字段 | 含义 |
|---|---|
| `slide_count` | 期望页数 |
| `slide_size_emu` | `[宽, 高]` |
| `font` | 要求所有非空 run 使用的字体 |
| `notes_required` | 是否要求每页备注非空 |
| `bounds_tolerance_emu` | 允许的边界容差，通常很小 |
| `forbidden_markers` | 不允许出现的占位词或标签 |
| `min_total_text_boxes` | 原生非空文本框下限 |
| `min_total_pictures` | 图片数量下限 |
| `min_total_tables` | 原生表格数量下限 |
| `slides` | 按页定义必需文字、备注关键词、表格数据 |

每页规则示例：

```json
{
  "index": 7,
  "required_text": ["12 组实验的平均 PSNR 均有提升", "高斯最高 +2.77 dB"],
  "notes_contains": ["252 条配对记录"],
  "native_tables": 1,
  "tables": [
    {
      "data": [
        ["噪声类型", "档位", "Kodak24", "McMaster18"],
        ["高斯", "σ = 10", "+0.3980", "+0.2763"]
      ]
    }
  ]
}
```

审计命令：

```powershell
python scripts/audit_pptx.py final.pptx `
  --config audit.json `
  --render-dir renders/final `
  --reference-dir preview `
  --json qa-report.json
```

## 4. 自动检查项

审计脚本检查：

- ZIP 完整性。
- 页数、页面尺寸。
- 每页形状、原生文本框、图片、表格数量。
- 非空文本的字体和字号是否写入。
- 形状是否在页面边界内。
- 禁止标记是否残留。
- 备注是否存在及必需关键词。
- 指定原生表格的逐格数据。
- 渲染 PNG 是否存在且尺寸正确。
- 与参考目录同名 PNG 的平均绝对像素误差。

自动检查不能替代目检。它无法判断标题是否含糊、图表是否表达正确结论或视觉是否美观。

## 5. 图像对比

单独比较：

```powershell
python scripts/compare_images.py `
  --actual-dir renders/final `
  --reference-dir preview `
  --json compare.json `
  --diff-dir diffs
```

输出每页：

- `mae`：RGB 平均绝对像素误差，范围 0 到 255。
- `exact_fraction`：完全相同像素比例。
- `near_fraction`：最大通道差不超过阈值的比例。
- 可选放大差异图。

浏览器与 PowerPoint 的字体抗锯齿、渐变插值和阴影会带来非零误差。示例项目九页平均 MAE 约 9.07/255，版式和内容视觉上基本一致。不要把必须为零作为通用标准。

若 MAE 突然上升，查看 diff 和单页图，定位是整页偏移、字体替换、图片拉伸还是某一块背景变化。

## 6. 目检清单

每页看以下内容：

- 标题完整，不被校标或章号挤压。
- 所有文字在目标字号下可读，没有孤字换行。
- 论文图片清晰，无拉伸、无旧图注残留、无关键区域被裁。
- 图、表、标题和口播数字一致。
- 卡片和箭头流程完整。
- 表格高亮在正确单元格。
- 底部横条与页脚不重叠。
- 背景渐变方向正确。
- 页面边缘没有装饰点或其他对象越界。

九页一起看：

- 主色、标题位置、字体和边距一致。
- 相邻页有版式变化但没有风格跳变。
- 信息密度适合目标时长。
- 重点页有足够留白。

## 7. 备注验收

写入备注前后分别渲染同一批页，比较 PNG 哈希。如果全部相同，说明备注未改变投影画面。

读取备注文本确认九段与 `plan.md` 一致。备注是给讲者看的，不要把提示词、工具日志或内部推理写进去。

## 8. 文件保存后的变化

PowerPoint 另存或重新保存可能改变：

- 文件大小。
- ZIP 内部时间戳。
- SHA-256。
- 部分未使用媒体或关系。

判断当前文件是否仍可交付，应重新检查页数、对象、备注、表格和渲染，不要仅比较旧哈希。

## 9. 失败处理

按根因修复，不要隐藏错误。

1. 读取真实错误信息，确认是生成失败、审计失败、PowerPoint 打开失败还是渲染差异。
2. 检查运行的是否是最新文件。
3. 修正生成参数，重新生成和渲染。
4. 同一根因连续三次实质修复仍失败时停止，报告已尝试方案、证据和阻塞点。

最终报告必须区分：

- 已通过结构检查。
- 已通过 PowerPoint 真机渲染。
- 仅完成代码生成，尚未真机验收。
- 仍有具体视觉或内容限制。
