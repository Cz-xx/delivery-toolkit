#!/usr/bin/env python3
"""Delivery toolkit: one-command client delivery packages.

接单交付一键脚本：图片批量压缩改名打包 / Excel 清洗汇总报告。
Local only. No uploading, posting, or messaging.
仅本地处理，不上传、不发帖、不私信。
"""
import argparse, csv, hashlib, json, sys, zipfile
from collections import Counter
from datetime import date
from pathlib import Path

IMG_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}

def sha256(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()

def write_note(out, title, lines):
    note = out / "交付说明.txt"
    note.write_text(title + "\n" + "=" * 40 + "\n" + "\n".join(lines) + "\n", encoding="utf-8")
    return note

def zip_dir(out, zip_path):
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(out.rglob("*")):
            if p.is_file() and p != zip_path:
                z.write(p, p.relative_to(out.parent))
    return zip_path

def cmd_images(args):
    from PIL import Image, ImageOps
    src = Path(args.dir)
    if not src.is_dir():
        print(f"error: not a directory: {src}", file=sys.stderr); return 2
    files = sorted(p for p in src.rglob("*") if p.is_file() and p.suffix.lower() in IMG_EXTS)
    if not files:
        print("error: no images found", file=sys.stderr); return 2
    out = Path(args.out or f"delivery-images-{date.today():%Y%m%d}")
    (out / "images").mkdir(parents=True, exist_ok=True)
    entries = []
    for i, p in enumerate(files, 1):
        with Image.open(p) as im:
            im = ImageOps.exif_transpose(im)
            orig = im.size
            if im.width > args.max_width:
                im = im.resize((args.max_width, round(im.height * args.max_width / im.width)))
            name = f"{args.prefix}-{i:03d}.jpg"
            dest = out / "images" / name
            im.convert("RGB").save(dest, "JPEG", quality=args.quality, optimize=True)
        entries.append({"source": p.name, "file": f"images/{name}", "original_size": list(orig),
                        "delivered_size": list(Image.open(dest).size), "bytes": dest.stat().st_size,
                        "sha256": sha256(dest)})
        print(f"{p.name} -> {dest} ({orig[0]}x{orig[1]} -> {entries[-1]['delivered_size']})")
    (out / "manifest.json").write_text(json.dumps(
        {"type": "images", "count": len(entries), "max_width": args.max_width,
         "quality": args.quality, "items": entries}, ensure_ascii=False, indent=2), encoding="utf-8")
    write_note(out, "图片交付说明 / Image Delivery Note", [
        f"交付日期 / Date: {date.today().isoformat()}",
        f"图片数量 / Count: {len(entries)}（images/ 文件夹，已按顺序改名）",
        f"处理 / Processing: 最长边宽不超过 {args.max_width}px，JPEG 质量 {args.quality}，已校正方向",
        "清单 / Manifest: manifest.json（含尺寸与 SHA-256）",
        "如需原图或不同尺寸，请回复说明。/ Reply if you need originals or other sizes."])
    zp = zip_dir(out, out.with_suffix(".zip"))
    print(f"Done: {len(entries)} images -> {out}  zip -> {zp}")
    return 0

def cmd_excel(args):
    from openpyxl import Workbook, load_workbook
    src = Path(args.file)
    if not src.is_file():
        print(f"error: file not found: {src}", file=sys.stderr); return 2
    wb = load_workbook(src, data_only=True)
    ws = wb.active
    rows = [[("" if c is None else (c.strip() if isinstance(c, str) else c)) for c in r]
            for r in ws.iter_rows(values_only=True)]
    total_in = len(rows)
    rows = [r for r in rows if any(v != "" for v in r)]          # drop empty rows
    header, body = (rows[0], rows[1:]) if rows else ([], [])
    seen, deduped, dupes = set(), [], 0
    for r in body:
        key = tuple(str(v) for v in r)
        if key in seen:
            dupes += 1
        else:
            seen.add(key); deduped.append(r)
    out = Path(args.out or f"delivery-excel-{date.today():%Y%m%d}")
    out.mkdir(parents=True, exist_ok=True)
    clean = Workbook(); cws = clean.active; cws.title = "cleaned"
    if header: cws.append(header)
    for r in deduped: cws.append(r)
    clean_path = out / f"{src.stem}-cleaned.xlsx"; clean.save(clean_path)
    # Numeric summary per column
    summary = []
    for ci, name in enumerate(header or []):
        vals = [r[ci] for r in deduped if ci < len(r) and isinstance(r[ci], (int, float))]
        if vals:
            summary.append({"column": str(name), "numeric_count": len(vals),
                            "sum": round(sum(vals), 4), "min": min(vals), "max": max(vals),
                            "avg": round(sum(vals) / len(vals), 4)})
    with open(out / "summary.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["column", "numeric_count", "sum", "min", "max", "avg"])
        w.writeheader(); w.writerows(summary)
    report = {"source": src.name, "sheet": ws.title, "rows_in": total_in,
              "rows_out": len(deduped) + (1 if header else 0), "data_rows_out": len(deduped),
              "empty_rows_removed": total_in - len(rows), "duplicate_rows_removed": dupes,
              "columns": [str(h) for h in header], "numeric_summary": summary}
    (out / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    lines = [f"交付日期 / Date: {date.today().isoformat()}", f"源文件 / Source: {src.name}",
             f"清洗后文件 / Cleaned: {clean_path.name}",
             f"行数 / Rows: 输入 {total_in} -> 输出 {report['rows_out']}（去空行 {report['empty_rows_removed']}，去重复 {dupes}，文本已去首尾空格）",
             f"列 / Columns: {', '.join(report['columns'])}", "数值汇总 / Numeric summary:"]
    lines += [f"  - {s['column']}: n={s['numeric_count']} sum={s['sum']} avg={s['avg']} min={s['min']} max={s['max']}"
              for s in summary] or ["  （无数值列）"]
    lines.append("明细见 summary.csv 与 report.json。/ See summary.csv and report.json.")
    write_note(out, "Excel 交付说明 / Excel Delivery Note", lines)
    zp = zip_dir(out, out.with_suffix(".zip"))
    print("\n".join(lines)); print(f"Done -> {out}  zip -> {zp}")
    return 0

def main(argv=None):
    ap = argparse.ArgumentParser(description="Client delivery packages / 接单交付打包")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("images", help="batch compress/rename/zip images / 图片批量压缩改名打包")
    a.add_argument("dir"); a.add_argument("--out"); a.add_argument("--max-width", type=int, default=1600)
    a.add_argument("--quality", type=int, default=85); a.add_argument("--prefix", default="delivery")
    a.set_defaults(fn=cmd_images)
    b = sub.add_parser("excel", help="clean + summarize an .xlsx / Excel 清洗汇总")
    b.add_argument("file"); b.add_argument("--out"); b.set_defaults(fn=cmd_excel)
    args = ap.parse_args(argv)
    return args.fn(args)

if __name__ == "__main__":
    sys.exit(main())
