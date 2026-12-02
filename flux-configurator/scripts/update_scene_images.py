"""把 assets/scenes/ 下的场景示意图转成 base64，生成 src/data/sceneImages.ts。

换图方法：
  1. 替换 assets/scenes/ 下对应文件（proscenium.png / open-stage.jpg / commercial.jpg）
  2. 运行：python3 scripts/update_scene_images.py
  3. 重新构建：npm run build && python3 scripts/make_standalone.py

生成物 sceneImages.ts 会被打进 JS bundle，因此单文件 HTML 无需外部图片文件。
修改场景卡片的文字（图注/描述/标签）请编辑 src/config/sceneCards.ts，与本脚本无关。
"""
import base64
import mimetypes
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "assets" / "scenes"
OUT = ROOT / "src" / "data" / "sceneImages.ts"

# 配置键 -> 资源文件名；新增场景只需在这里加一行并在 sceneCards.ts 增加对应文案
IMAGES = {
    "proscenium": "proscenium.png",
    "open": "open-stage.jpg",
    "commercial": "commercial.jpg",
}

lines = [
    "// 本文件由 scripts/update_scene_images.py 自动生成，请勿手改。",
    "// 换图：替换 assets/scenes/ 下的图片后重新运行该脚本，再 npm run build。",
    "export const SCENE_IMAGES: Record<string, string> = {",
]
missing = []
for key, filename in IMAGES.items():
    path = SRC / filename
    if not path.exists():
        missing.append(filename)
        continue
    mime = mimetypes.guess_type(filename)[0] or "image/png"
    data = base64.b64encode(path.read_bytes()).decode("ascii")
    lines.append(f"  {key}: 'data:{mime};base64,{data}',")

lines.append("}")
if missing:
    raise SystemExit(f"缺少图片文件: {', '.join(missing)}")

OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
print("written:", OUT, f"({OUT.stat().st_size} bytes)")
