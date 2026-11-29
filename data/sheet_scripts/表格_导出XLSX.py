"""把整个工作簿导出为 XLSX，保存到 OUTPUT_DIR。"""
from pathlib import Path

def entry(ctx):
    name = ctx.wb.name or "工作簿"
    out = Path(OUTPUT_DIR) / f"{name}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    ctx.save(str(out))
    ctx.log(f"已导出 XLSX：{out.name}")
