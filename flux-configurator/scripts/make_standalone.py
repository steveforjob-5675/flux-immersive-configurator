"""把 Vite 打包产物 dist/ 合成为单文件 HTML，可直接双击打开（file:// 协议）。

用法：npm run build 之后运行本脚本。
输出：FLUX配单系统_单文件版.html（与项目根目录同级）
"""
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DIST = ROOT / "dist"
OUT = ROOT.parent / "FLUX配单系统_单文件版.html"

html = (DIST / "index.html").read_text(encoding="utf-8")

# 内联 CSS
def inline_css(match):
    rel = match.group(1)
    css = (DIST / rel.lstrip("./")).read_text(encoding="utf-8")
    return f"<style>{css}</style>"

html = re.sub(r'<link[^>]*rel="stylesheet"[^>]*href="([^"]+)"[^>]*>', inline_css, html)

# 内联 JS：去掉 type="module" 和 crossorigin（file:// 下浏览器会拦截 module 脚本），
# 并把脚本移到 </body> 前，确保 DOM（#root）已解析完成再执行。
js_match = re.search(r'<script[^>]*src="([^"]+)"[^>]*></script>', html)
if not js_match:
    raise RuntimeError("dist/index.html 中未找到入口 script")
src = js_match.group(1)
js = (DIST / src.lstrip("./")).read_text(encoding="utf-8")
html = html[:js_match.start()] + html[js_match.end():]
html = html.replace("</body>", f"<script>{js}</script>\n  </body>")

OUT.write_text(html, encoding="utf-8")
print("written:", OUT)
print("size:", OUT.stat().st_size, "bytes")
