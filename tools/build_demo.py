#!/usr/bin/env python3
"""Package the board's demo mode into one HTML file that opens offline, with no sign-in.

    python3 tools/build_demo.py path/to/board-config.json RKMC-Shop-Board-demo.html

The layout file holds RK's floor plans, so the packaged file is for sharing with people you choose.
It is not committed here, and this repository stays free of RK data.
"""
import json, re, sys, pathlib

root = pathlib.Path(__file__).resolve().parent.parent
cfg_path, out_path = sys.argv[1], sys.argv[2]
cfg = json.loads(pathlib.Path(cfg_path).read_text(encoding='utf-8'))
if 'plans' not in cfg or 'layout' not in cfg:
    sys.exit('not a board layout file')

def js(name):
    return (root / name).read_text(encoding='utf-8').replace('</script', '<\\/script')

html = (root / 'index.html').read_text(encoding='utf-8')
html = re.sub(r'<title>(.*?)</title>', lambda m: '<title>RKMC Shop Board (demo)</title>', html, count=1)
for name in ('config.js', 'layers.js'):
    html = html.replace(f'<script src="{name}"></script>', f'<script>\n{js(name)}\n</script>')
data = json.dumps(cfg, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
boot = (f'<script type="application/json" id="demoConfig">{data}</script>\n'
        f'<script type="text/plain" id="appSrc">\n{js("app.js")}\n</script>\n'
        f'<script>\n{js("demo.js")}\n</script>')
html, n = re.subn(r'<!--BOOT-->.*?<!--/BOOT-->', lambda m: boot, html, flags=re.S)
if n != 1:
    sys.exit('boot marker not found in index.html')
pathlib.Path(out_path).write_text(html, encoding='utf-8')
print(f'wrote {out_path} ({len(html.encode()) // 1024} KB)')
