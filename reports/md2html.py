#!/usr/bin/env python3
"""Render the research-report markdown to a print-ready HTML file.

Front matter becomes a title block; ==highlight== becomes a <mark>; images
become labelled placeholders (the PNGs are not shipped). Chinese is bound to
WenQuanYi Zen Hei so Chromium's print-to-PDF renders it correctly.
"""
import re
import sys

import markdown

SRC, OUT = sys.argv[1], sys.argv[2]
raw = open(SRC, encoding="utf-8").read().split("\n")

# --- split front matter --------------------------------------------------
front, body = [], raw
if raw and raw[0].strip() == "---":
    end = next(i for i in range(1, len(raw)) if raw[i].strip() == "---")
    front, body = raw[1:end], raw[end + 1:]

meta, key = {}, None
for line in front:
    m = re.match(r"^(\w+):\s*(.*)$", line)
    if m:
        key = m.group(1)
        meta[key] = m.group(2).strip()
    elif line.strip().startswith("-") and key:
        meta.setdefault(key + "_list", []).append(line.strip()[1:].strip())

body_md = "\n".join(body)

# image -> placeholder before markdown runs
body_md = re.sub(
    r"^!\[\]?\(([^)]*)\)\s*$",
    r'<div class="figph">图表占位 / figure: \1</div>',
    body_md,
    flags=re.M,
)
# ==highlight== -> <mark> (protect against spanning newlines)
body_md = re.sub(r"==(.+?)==", r"<mark>\1</mark>", body_md)

html_body = markdown.markdown(
    body_md,
    extensions=["tables", "fenced_code", "sane_lists", "nl2br"],
)

title = meta.get("title", "Research Report").strip('"')
metaline = " · ".join(
    f"{k}: {meta[k]}" for k in ("date", "analyst", "type", "confidence") if meta.get(k)
)
sources = "".join(f"<li>{s.strip().strip(chr(34))}</li>" for s in meta.get("sources_list", []))

CSS = """
@page { size: A4; margin: 18mm 16mm; }
* { box-sizing: border-box; }
body { font-family: "WenQuanYi Zen Hei","Noto Sans CJK SC",sans-serif;
       font-size: 10.5pt; line-height: 1.62; color: #1c2433; margin: 0; }
h1,h2,h3,h4 { color: #16233c; line-height: 1.3; margin: 1.4em 0 .5em;
              page-break-after: avoid; }
h1 { font-size: 17pt; border-bottom: 2px solid #2f3b52; padding-bottom: .2em; }
h2 { font-size: 13.5pt; border-bottom: 1px solid #d5dae3; padding-bottom: .15em; }
h3 { font-size: 11.5pt; }
.titleblock { text-align:center; padding: 6px 0 14px; border-bottom: 3px solid #2f3b52; }
.titleblock .t { font-size: 18pt; font-weight: 700; color:#16233c; }
.titleblock .m { font-size: 9pt; color:#666; margin-top: 8px; }
.sources { font-size: 8.5pt; color:#555; background:#f6f7f9; border:1px solid #e2e5ea;
           border-radius: 6px; padding: 8px 14px; margin: 12px 0 4px; }
.sources ul { margin: 4px 0 0; padding-left: 18px; }
table { border-collapse: collapse; width: 100%; margin: 10px 0; font-size: 8.6pt;
        page-break-inside: avoid; }
th,td { border: 1px solid #c3cad6; padding: 4px 6px; text-align: left; vertical-align: top; }
th { background: #2f3b52; color: #fff; font-weight: 600; }
tr:nth-child(even) td { background: #f4f6f9; }
mark { background: #fbe6ea; color: #b00020; font-weight: 600; padding: 0 1px; }
blockquote { margin: 10px 0; padding: 6px 14px; border-left: 3px solid #8894a8;
             background: #f6f7f9; color:#4a5364; font-size: 9.6pt; }
code { font-family: Consolas,monospace; background:#eef0f3; padding: 0 3px;
       border-radius: 3px; font-size: 9pt; }
.figph { text-align:center; font-style: italic; font-size: 8.6pt; color:#1a5fb4;
         border: 1px dashed #aab2c0; border-radius: 6px; padding: 14px; margin: 10px 0;
         background: #fbfcfd; }
ul,ol { padding-left: 22px; }
hr { border: none; border-top: 1px solid #d5dae3; margin: 18px 0; }
"""

html = f"""<!doctype html><html lang="zh"><head><meta charset="utf-8">
<title>{title}</title><style>{CSS}</style></head><body>
<div class="titleblock"><div class="t">{title}</div><div class="m">{metaline}</div></div>
<div class="sources"><b>数据与信源 / Sources</b><ul>{sources}</ul></div>
{html_body}
</body></html>"""

open(OUT, "w", encoding="utf-8").write(html)
print("wrote", OUT)
