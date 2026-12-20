#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把整理好的 mind.json 构建为可直接打开的 .xmind（xmind-zen，单画布、内嵌图片）。

用法:
    python build_xmind.py mind.json --out-dir ./输出目录
    python build_xmind.py mind.json --out "D:/复习/自定义名称.xmind"

仅使用 Python 标准库。输入结构见 assets/mind-schema.json。
退出码: 0 成功; 1 参数/IO 错误; 2 输入数据不合法。
"""
import argparse
import json
import os
import re
import struct
import sys
import uuid
import zipfile

EMPH_COLOR = "#C0392B"
STRUCTURE = "org.xmind.ui.map.unbalanced"
ILLEGAL = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
MAX_NODES = 2000


def uid():
    return uuid.uuid4().hex


def clean_title(s):
    s = "" if s is None else str(s)
    s = s.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    s = re.sub(r"[ ]{2,}", " ", s).strip()
    return s


def safe_filename(name):
    name = clean_title(name)
    name = ILLEGAL.sub("", name).strip(" .")
    if len(name) > 80:
        name = name[:80].rstrip(" .")
    return name or "思维导图"


def image_size(data):
    """Return (width, height) for JPEG/PNG bytes; raise ValueError otherwise."""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return int(w), int(h)
    if data[:2] == b"\xff\xd8":
        i, n = 2, len(data)
        while i + 9 < n:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            i += 2
            if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7 or marker == 0x01:
                continue
            if i + 2 > n:
                break
            seg_len = struct.unpack(">H", data[i:i + 2])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7,
                          0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 3:i + 7])
                return int(w), int(h)
            i += seg_len
        raise ValueError("JPEG size not found (SOF marker missing)")
    raise ValueError("unsupported image format (only JPEG/PNG)")


class Builder:
    def __init__(self, base_dir):
        self.base = base_dir
        self.nodes = 0
        self.images = []
        self.res_map = {}
        self.warnings = []
        self.max_depth = 0

    def resource(self, rel):
        """Register an image file, return (resource_name, width, height)."""
        full = rel if os.path.isabs(rel) else os.path.normpath(os.path.join(self.base, rel))
        if full in self.res_map:
            return self.res_map[full]
        if not os.path.isfile(full):
            raise ValueError("image not found: %s" % rel)
        with open(full, "rb") as f:
            data = f.read()
        try:
            w, h = image_size(data)
        except ValueError as e:
            raise ValueError("%s: %s" % (rel, e))
        if w <= 0 or h <= 0:
            raise ValueError("bad image size in %s" % rel)
        ext = ".png" if data[:4] == b"\x89PNG" else ".jpg"
        name = "p%02d%s" % (len(self.images) + 1, ext)
        self.images.append((name, full))
        self.res_map[full] = (name, w, h)
        return self.res_map[full]

    def topic(self, node, depth):
        if not isinstance(node, dict):
            raise ValueError("each node must be an object, got %r" % type(node).__name__)
        title = clean_title(node.get("title"))
        if not title:
            raise ValueError("node title is required (depth %d)" % depth)
        if "\n" in title:
            raise ValueError("title must not contain newline: %r" % title)
        self.nodes += 1
        if self.nodes > MAX_NODES:
            raise ValueError("too many nodes (> %d)" % MAX_NODES)
        self.max_depth = max(self.max_depth, depth)
        t = {"id": uid(), "class": "topic", "title": title}
        note = clean_title_except_newlines(node.get("note"))
        if note:
            t["notes"] = {"plain": {"content": note}}
        if node.get("emphasis"):
            t["style"] = {"id": uid(), "properties": {"fo:font-weight": "bold", "fo:color": EMPH_COLOR}}
        if node.get("image"):
            name, w, h = self.resource(str(node["image"]))
            t["image"] = {"src": "xap:resources/" + name, "width": 640, "height": int(round(640.0 * h / w))}
        kids = node.get("children") or []
        if kids:
            if not isinstance(kids, list):
                raise ValueError("children of %r must be a list" % title)
            t["children"] = {"attached": [self.topic(c, depth + 1) for c in kids]}
        return t


def clean_title_except_newlines(s):
    if s is None:
        return ""
    s = str(s).replace("\r\n", "\n").replace("\r", "\n")
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s.strip()


def build(data, src_dir):
    if not isinstance(data, dict):
        raise ValueError("root must be an object")
    title = clean_title(data.get("title"))
    if not title:
        raise ValueError("title is required")
    branches = data.get("branches")
    if not isinstance(branches, list) or not branches:
        raise ValueError("branches must be a non-empty list")

    b = Builder(src_dir)
    root = {
        "id": uid(), "class": "topic", "title": title, "structureClass": STRUCTURE,
    }
    note = clean_title_except_newlines(data.get("note"))
    if note:
        root["notes"] = {"plain": {"content": note}}
    else:
        b.warnings.append("root note is empty; rules require a source/screenshot note")
    if data.get("emphasis"):
        root["style"] = {"id": uid(), "properties": {"fo:font-weight": "bold", "fo:color": EMPH_COLOR}}
    kids = [b.topic(x, 2) for x in branches]
    b.nodes += 1  # root
    root["children"] = {"attached": kids}
    b.max_depth = max(b.max_depth, 1)

    sheet_id = uid()
    sheet = {"id": sheet_id, "class": "sheet", "title": title, "rootTopic": root}
    meta = {"creator": {"name": "WorkBuddy", "version": "1.0.0"},
            "dataStructureVersion": "2", "activeSheetId": sheet_id}
    entries = {"content.json": {}, "metadata.json": {}}
    for name, _ in b.images:
        entries["resources/" + name] = {}
    manifest = {"file-entries": entries}

    if b.max_depth > 5:
        b.warnings.append("max depth is %d (> 5 recommended)" % b.max_depth)
    emph = count_emph(root)
    if emph < 5 or emph > 10:
        b.warnings.append("emphasis nodes = %d (recommended 5-10)" % emph)
    if len(b.images) > 12:
        b.warnings.append("images = %d (> 12 recommended)" % len(b.images))
    return {"sheet": sheet, "meta": meta, "manifest": manifest, "images": b.images,
            "nodes": b.nodes, "emphasis": emph, "max_depth": b.max_depth, "warnings": b.warnings}


def count_emph(t):
    n = 1 if "style" in t else 0
    for c in t.get("children", {}).get("attached", []):
        n += count_emph(c)
    return n


def write_xmind(out_path, built):
    tmp = out_path + ".part"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("content.json", json.dumps([built["sheet"]], ensure_ascii=False))
        z.writestr("metadata.json", json.dumps(built["meta"], ensure_ascii=False))
        z.writestr("manifest.json", json.dumps(built["manifest"], ensure_ascii=False))
        for name, full in built["images"]:
            z.write(full, "resources/" + name)
    os.replace(tmp, out_path)


def unique_path(path):
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while os.path.exists("%s (%d)%s" % (base, i, ext)):
        i += 1
    return "%s (%d)%s" % (base, i, ext)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Build .xmind from mind.json")
    ap.add_argument("mind_json")
    ap.add_argument("--out", default="", help="exact output .xmind path (overwrites only with --overwrite)")
    ap.add_argument("--out-dir", default=".", help="output directory when --out is not given")
    ap.add_argument("--overwrite", action="store_true", help="overwrite existing file instead of adding (2)")
    args = ap.parse_args(argv)

    if not os.path.isfile(args.mind_json):
        print("[error] mind.json not found: %s" % args.mind_json, file=sys.stderr)
        return 1
    try:
        with open(args.mind_json, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (ValueError, UnicodeDecodeError) as e:
        print("[error] invalid JSON in %s: %s" % (args.mind_json, e), file=sys.stderr)
        return 2
    try:
        built = build(data, os.path.dirname(os.path.abspath(args.mind_json)))
    except ValueError as e:
        print("[error] invalid mind.json: %s" % e, file=sys.stderr)
        return 2

    if args.out:
        out = args.out
        if not out.lower().endswith(".xmind"):
            out += ".xmind"
        d = os.path.dirname(os.path.abspath(out))
        if d and not os.path.isdir(d):
            print("[error] output directory does not exist: %s" % d, file=sys.stderr)
            return 1
        if os.path.exists(out) and not args.overwrite:
            out = unique_path(out)
    else:
        if not os.path.isdir(args.out_dir):
            print("[error] output directory does not exist: %s" % args.out_dir, file=sys.stderr)
            return 1
        fname = safe_filename(data.get("filename") or data.get("title"))
        if not fname.lower().endswith(".xmind"):
            fname += ".xmind"
        out = os.path.join(args.out_dir, fname)
        if os.path.exists(out) and not args.overwrite:
            out = unique_path(out)
    try:
        write_xmind(out, built)
    except OSError as e:
        print("[error] cannot write %s: %s" % (out, e), file=sys.stderr)
        return 1

    for w in built["warnings"]:
        print("[warn] " + w, file=sys.stderr)
    print(json.dumps({"ok": True, "output": os.path.abspath(out), "nodes": built["nodes"],
                      "branches": len(built["sheet"]["rootTopic"]["children"]["attached"]),
                      "emphasis": built["emphasis"], "images": len(built["images"]),
                      "depth": built["max_depth"], "warnings": built["warnings"]},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
