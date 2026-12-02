"""把配单 Excel 模板转成 base64，写入 src/data/exportTemplate.ts（生成物，禁止手改）。

模板来源：assets/export_template.xlsx（正式模板到位后替换该文件即可，
再按新模板占位符调整 src/export/templateMap.ts，无需改导出逻辑）。
"""
import base64
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "assets" / "export_template.xlsx"
OUT = ROOT / "src" / "data" / "exportTemplate.ts"

if not SRC.exists():
    raise SystemExit(f"模板不存在：{SRC}")

b64 = base64.b64encode(SRC.read_bytes()).decode("ascii")
OUT.write_text(
    "// 生成物，由 scripts/embed_template.py 从 assets/export_template.xlsx 生成，禁止手改。\n"
    f"export const EXPORT_TEMPLATE_BASE64 = '{b64}'\n",
    encoding="utf-8",
)
print(f"written: {OUT} ({len(b64)} base64 chars)")
