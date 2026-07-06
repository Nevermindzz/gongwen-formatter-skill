---
name: gongwen-formatter
description: |
  Format Word (.docx) documents according to Chinese government document (公文) standards.
  This skill should be used when the user asks to format a Word document as 公文/红头文件/政府文件,
  adjust margins/fonts/spacing to official standards, or convert a regular document into
  official Chinese document format. Trigger phrases include: 公文格式, 红头文件格式, 政府文件格式,
  公文排版, 套红头, 格式化公文, 按公文标准排版, 调整公文格式.
agent_created: true
---

# 公文格式 Skill

将 Word 文档格式化为中国公文标准格式（参照 GB/T 9704）。

## 使用流程

### 1. 确认文件

获取用户提供的 .docx 文件路径。如果用户未指定输出路径，默认覆盖原文件。

### 2. 运行格式化脚本

```bash
C:/Users/10421/.workbuddy/binaries/python/envs/default/Scripts/python.exe \
  <skill-base-dir>/scripts/format_gongwen.py <input.docx> [output.docx]
```

### 3. 报告结果

脚本会输出：
- 各段落类型统计（一级标题、二级标题、三级标题、正文、落款、空行）
- 应用的格式设置摘要

## 格式标准概要

详细的格式标准见 `references/standard.md`，核心要点：

- **页边距**：上3.7cm 下3.5cm 左2.8cm 右2.6cm
- **正文字体**：方正仿宋_GBK 三号(16pt)，西文 Times New Roman
- **一级标题**：方正小标宋_GBK 二号(22pt)，居中
- **二级标题**：方正黑体_GBK 三号(16pt)
- **三级标题**：方正楷体_GBK 三号(16pt) 加粗
- **行距**：固定值30磅，段前段后0
- **首行缩进**：2字符（一级标题/页码/落款除外）
- **对齐**：正文两端对齐，落款右对齐
- **页码**：页脚右下角，宋体四号(14pt)，— * — 格式
- **段内层次标记**："一是""二是"等加粗显示
- **文本清理**：自动将直双引号 " " 转换为弯引号，直单引号 ' ' 转换为弯单引号；引号使用中文字体渲染；自动清除残留的 Markdown 标记
- **落款**：与正文之间自动插入 3 个空行（回车符���，距右边距 4 个字符
- **文档属性**：自动将作者/最后修改者设置为"程天琦"

## 注意事项

1. **字体依赖**：脚本使用方正字体（方正小标宋_GBK、方正仿宋_GBK、方正黑体_GBK、方正楷体_GBK）。如果系统未安装这些字体，Word 会使用默认字体替代显示，但字体名称会正确写入文档。
2. **字体颜色**：所有文字强制设置为黑色，确保打印和显示一致性。
3. **引号处理**：直引号自动转换为中文引号，且引号字符强制使用中文字体，避免 Times New Roman 渲染。
4. **落款检测**：自动检测文档末尾75%之后的内容，根据日期格式和机关名称模式判断。如果检测不准确，可能需要手动微调。
5. **段内加粗**：由于 python-docx 限制，段内标记（一是/二是等）的自动加粗可能不完全精确，建议格式化后在 Word 中验证。
6. **页码位置**：奇数页右下角、偶数页左下角（奇偶页不同）。需在 Word 中确认"奇偶页不同"选项已启用。
7. **文档备份**：建议格式化前备份原始文件，或在运行脚本时指定不同的输出路径。
