#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把课件转成页面图，供思维导图节点挂载截图。

用法:
    # PPTX/PPT/PDF -> slides/p01.jpg, p02.jpg ...
    python pptx_to_images.py 课件.pptx --out slides --width 1080

    # 同一章的长截图 -> 自动切页
    python pptx_to_images.py 长截图.jpg --split --out slides

依赖:
    - PPTX -> PDF: LibreOffice (soffice)
    - PDF -> 图片: PyMuPDF (pip install pymupdf) 或 poppler 的 pdftoppm
    - 长截图切页: Pillow + numpy
退出码: 0 成功; 1 参数错误; 2 缺少依赖或转换失败。
"""
import argparse
import glob
import os
import shutil
import subprocess
import sys
import tempfile


def find_soffice():
    p = shutil.which("soffice") or shutil.which("libreoffice")
    if p:
        return p
    cands = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice", "/usr/local/bin/soffice",
    ]
    return next((c for c in cands if os.path.isfile(c)), None)


def office_to_pdf(src, out_dir):
    soffice = find_soffice()
    if not soffice:
        return None, "LibreOffice (soffice) not found; install it or export PDF manually"
    cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, src]
    try:
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=600)
    except (subprocess.SubprocessError, OSError) as e:
        return None, "soffice failed: %s" % e
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
    if not os.path.isfile(pdf):
        return None, "soffice did not produce %s" % pdf
    return pdf, ""


def pdf_to_images(pdf, out_dir, width):
    os.makedirs(out_dir, exist_ok=True)
    out_files = []
    # 1) PyMuPDF
    try:
        import fitz  # type: ignore
        doc = fitz.open(pdf)
        for i, page in enumerate(doc, 1):
            zoom = width / float(page.rect.width)
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            fn = os.path.join(out_dir, "p%02d.jpg" % i)
            pix.save(fn, jpg_quality=85)
            out_files.append(fn)
        doc.close()
        return out_files, ""
    except ImportError:
        pass
    except Exception as e:  # noqa: BLE001
        return [], "PyMuPDF failed: %s" % e
    # 2) poppler pdftoppm
    exe = shutil.which("pdftoppm")
    if exe:
        prefix = os.path.join(out_dir, "p")
        cmd = [exe, "-jpeg", "-jpegopt", "quality=85", "-scale-to-x", str(width), "-scale-to-y", "-1", pdf, prefix]
        try:
            subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=900)
        except (subprocess.SubprocessError, OSError) as e:
            return [], "pdftoppm failed: %s" % e
        for fn in sorted(glob.glob(prefix + "-*.jpg")):
            idx = int(os.path.splitext(fn)[0].rsplit("-", 1)[-1])
            dst = os.path.join(out_dir, "p%02d.jpg" % idx)
            os.replace(fn, dst)
            out_files.append(dst)
        return sorted(out_files), ""
    return [], "no PDF renderer: install PyMuPDF (pip install pymupdf) or poppler (pdftoppm)"


def split_long_image(src, out_dir, ratio="4:3", quality=88, debug=False):
    """Split a long screenshot into slide pages.

    Prefer separator bands (uniform bluish-gray rows); fall back to a fixed pitch.
    """
    try:
        from PIL import Image
        import numpy as np
    except ImportError as e:
        return [], "long-image split needs Pillow and numpy: %s" % e
    Image.MAX_IMAGE_PIXELS = None
    im = Image.open(src).convert("RGB")
    W, H = im.size
    arr = np.asarray(im).astype(np.float32)
    mean = arr.mean(axis=1)          # (H, 3)
    std = arr.std(axis=1).max(axis=1)  # (H,)
    sep = (std < 4) & (mean[:, 2] - mean[:, 0] >= 2.0) & (mean[:, 0] > 238) & (mean[:, 0] < 251)
    runs, s = [], None
    for y in range(H):
        if sep[y] and s is None:
            s = y
        elif not sep[y] and s is not None:
            runs.append((s, y))
            s = None
    if s is not None:
        runs.append((s, H))
    seps = [(a, b) for a, b in runs if 6 <= b - a <= 48]

    crops = []
    if len(seps) >= 3:
        prev, k = 0, 0
        for a, b in seps:
            if a - prev >= 120:
                crops.append((prev, a))
                k += 1
            prev = b
        if H - prev >= 120:
            crops.append((prev, H))
    # 去掉过短的段落（残余状态栏/水印条）
    min_h = int(W * 0.25)
    crops = [(a, b) for a, b in crops if b - a >= min_h]

    mode = "separator"
    if len(crops) < 2:
        mode = "pitch"
        h_ratio, w_ratio = (3, 4) if ratio == "4:3" else (9, 16)
        page_h = int(round(W * h_ratio / w_ratio))
        gap = max(4, int(round(W * 0.021)))
        pitch = page_h + gap
        # 起点：第一个位于前 40% 高度的分隔带
        top = 0
        for a, _ in seps[:5]:
            if a < H * 0.4:
                top = max(0, a - gap)
                break
        crops = []
        y = top
        while y + page_h * 0.55 <= H:
            crops.append((y, min(H, y + page_h)))
            y += pitch
    else:
        # 修复：分隔带漏检时会出现“多页连在一起”的超高段，按节距再切
        h_ratio, w_ratio = (3, 4) if ratio == "4:3" else (9, 16)
        page_h = int(round(W * h_ratio / w_ratio))
        gap = max(4, int(round(W * 0.021)))
        fixed = []
        for a, b in crops:
            if b - a <= page_h * 1.45:
                fixed.append((a, b))
                continue
            n = max(2, int(round((b - a + gap) / float(page_h + gap))))
            piece = int(round(((b - a) - (n - 1) * gap) / float(n)))
            for k in range(n):
                s = a + k * (piece + gap)
                e = min(b, s + piece)
                if e - s >= page_h * 0.4:
                    fixed.append((s, e))
        crops = fixed

    os.makedirs(out_dir, exist_ok=True)
    out = []
    for i, (a, b) in enumerate(crops, 1):
        fn = os.path.join(out_dir, "p%02d.jpg" % i)
        im.crop((0, a, W, b)).save(fn, quality=quality)
        out.append(fn)
    msg = "mode=%s, pages=%d%s" % (mode, len(out), " [debug]" if debug else "")
    return out, msg


def main(argv=None):
    ap = argparse.ArgumentParser(description="Render slides / split long screenshots into page images")
    ap.add_argument("input")
    ap.add_argument("--out", default="slides", help="output directory (default: slides)")
    ap.add_argument("--width", type=int, default=1080, help="page image width in px (default 1080)")
    ap.add_argument("--split", action="store_true", help="split a long screenshot image into pages")
    ap.add_argument("--ratio", choices=["4:3", "16:9"], default="4:3", help="pitch fallback ratio (default 4:3)")
    ap.add_argument("--debug", action="store_true")
    args = ap.parse_args(argv)

    src = args.input
    if not os.path.isfile(src):
        print("[error] file not found: %s" % src, file=sys.stderr)
        return 1
    ext = os.path.splitext(src)[1].lower()

    if ext in (".jpg", ".jpeg", ".png", ".webp", ".bmp"):
        if not args.split:
            try:
                from PIL import Image
                Image.MAX_IMAGE_PIXELS = None
                im = Image.open(src).convert("RGB")
                if im.width > args.width:
                    im = im.resize((args.width, round(im.height * args.width / im.width)))
                os.makedirs(args.out, exist_ok=True)
                fn = os.path.join(args.out, "p01.jpg")
                im.save(fn, quality=88)
                print("[ok] saved %s (%dx%d)" % (fn, im.width, im.height))
                return 0
            except ImportError as e:
                print("[error] Pillow required: %s" % e, file=sys.stderr)
                return 2
        files, msg = split_long_image(src, args.out, ratio=args.ratio, debug=args.debug)
        if not files:
            print("[error] %s" % msg, file=sys.stderr)
            return 2
        print("[ok] %s -> %d page(s) in %s (%s)" % (os.path.basename(src), len(files), args.out, msg))
        return 0

    if ext not in (".pptx", ".ppt", ".pdf"):
        print("[error] unsupported input type %s" % ext, file=sys.stderr)
        return 1

    tmp = tempfile.mkdtemp(prefix="o2x_")
    try:
        pdf = src if ext == ".pdf" else None
        if pdf is None:
            pdf, err = office_to_pdf(os.path.abspath(src), tmp)
            if not pdf:
                print("[error] %s" % err, file=sys.stderr)
                return 2
        files, err = pdf_to_images(pdf, args.out, args.width)
        if not files:
            print("[error] %s" % err, file=sys.stderr)
            return 2
        print("[ok] %s -> %d page(s) in %s (width=%d)" % (os.path.basename(src), len(files), args.out, args.width))
        return 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
