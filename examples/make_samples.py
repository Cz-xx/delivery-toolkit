#!/usr/bin/env python3
"""Generate sample inputs for a smoke test / 生成实跑示例输入。"""
from pathlib import Path
from PIL import Image, ImageDraw
from openpyxl import Workbook

base = Path(__file__).parent
img_dir = base / "sample-images"; img_dir.mkdir(exist_ok=True)
for i, color in enumerate([(214, 96, 42), (34, 139, 90), (37, 99, 235)], 1):
    im = Image.new("RGB", (2400, 1600), color)
    d = ImageDraw.Draw(im); d.text((80, 80), f"sample {i}", fill=(255, 255, 255))
    im.save(img_dir / f"photo {i}.jpg", quality=95)
wb = Workbook(); ws = wb.active; ws.title = "orders"
ws.append(["产品", "数量", "单价"])
ws.append([" 收纳盒 ", 3, 29.9]); ws.append(["抹布", 10, 9.9])
ws.append(["收纳盒", 3, 29.9]); ws.append([None, None, None])
ws.append(["挂钩", 5, 12.5]); ws.append([" 抹布", 10, 9.9])
wb.save(base / "sample.xlsx")
print(f"samples -> {img_dir}, {base / 'sample.xlsx'}")
