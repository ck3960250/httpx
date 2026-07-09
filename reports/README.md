# 报告导出 / Report exports

从 `source.md`（科网泡沫风格切换复盘）生成的 Word 与 PDF 版本。

| 文件 | 说明 |
|---|---|
| `source.md` | 原始 Markdown 源文件 |
| `dotcom-style-rotation-1990-2002.docx` | Word 版本（python-docx 生成） |
| `dotcom-style-rotation-1990-2002.pdf` | PDF 版本（HTML → Chromium print-to-pdf） |
| `md2docx.py` | Markdown → .docx 转换脚本 |
| `md2html.py` | Markdown → 打印用 HTML 转换脚本 |

原文中的图表 (`assets/*.png`) 未随文件提供，故在导出中以虚线占位框标注（图表占位 / figure: …）。

## 复跑 / Regenerate

```bash
pip install python-docx markdown

# Word
python3 md2docx.py source.md dotcom-style-rotation-1990-2002.docx

# PDF (需要支持中文的字体，如 WenQuanYi Zen Hei，以及 Chromium)
python3 md2html.py source.md report.html
chromium --headless --no-pdf-header-footer \
  --print-to-pdf=dotcom-style-rotation-1990-2002.pdf report.html
```
