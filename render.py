"""Render a DOCX to SVG pages, a preview and character positions."""
import argparse
import html
import json
from pathlib import Path
import sys
import tempfile
import zipfile
from xml.etree.ElementTree import ParseError
from flow import render_docx


def gallery(layout, dest):
    images=[]
    for page in layout['pages']:
        label=f"第 {page['page']} 页"
        images.append(f'<figure><figcaption>{label}</figcaption><img src="{html.escape(page["image"])}" alt="{label}" style="width:{page["width"]}pt"></figure>')
    (dest/'index.html').write_text('<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>文档预览</title><style>body{background:#dedede;margin:0;font:14px system-ui}figure{margin:20px auto;text-align:center}img{max-width:100%;height:auto;background:white;box-shadow:0 1px 5px #999}figcaption{padding:5px;color:#444}@media print{body{background:white}figure{margin:0;break-after:page}figcaption{display:none}img{box-shadow:none}}</style>'+''.join(images)+'</html>',encoding='utf-8')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('engine', choices=['flow'])
    parser.add_argument('input', type=Path, help='source DOCX document')
    parser.add_argument('output', type=Path, help='new preview directory')
    args = parser.parse_args()
    src = args.input.resolve(strict=True)
    dest = args.output.resolve()
    if dest.exists():
        parser.error('Choose a new output directory.')
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
        stage = Path(tmp)/'output'
        stage.mkdir()
        layout = render_docx(src,stage)
        (stage/'layout.json').write_text(json.dumps(layout,ensure_ascii=False,separators=(',',':')),encoding='utf-8')
        gallery(layout,stage)
        stage.rename(dest)
    print(f"{len(layout['pages'])} pages → {dest}")


if __name__ == '__main__':
    try:
        main()
    except (ValueError, OSError, KeyError, ParseError, zipfile.BadZipFile) as exc:
        sys.exit(f'Render failed: {exc}')
