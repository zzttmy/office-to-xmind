#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""校验 .xmind（xmind-zen）文件的结构完整性并输出统计。

用法:
    python validate_xmind.py "第5章 煤粉燃烧理论基础及燃烧设备.xmind"
    python validate_xmind.py file.xmind --json

退出码: 0 通过; 1 未通过（打印所有 error）。
"""
import argparse
import json
import re
import sys
import zipfile

STRUCTURE = "org.xmind.ui.map.unbalanced"
REQUIRED = ("content.json", "metadata.json", "manifest.json")


def validate(path):
    errors, warnings = [], []
    stats = {}
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as e:
        return {"ok": False, "errors": ["not a readable zip: %s" % e], "warnings": [], "stats": {}}
    with z:
        names = set(z.namelist())
        for r in REQUIRED:
            if r not in names:
                errors.append("missing entry: %s" % r)
        if "content.json" not in names:
            return {"ok": False, "errors": errors, "warnings": warnings, "stats": stats}
        try:
            content = json.loads(z.read("content.json").decode("utf-8"))
        except Exception as e:  # noqa: BLE001
            return {"ok": False, "errors": errors + ["content.json is not valid UTF-8 JSON: %s" % e],
                    "warnings": warnings, "stats": stats}
        try:
            meta = json.loads(z.read("metadata.json").decode("utf-8")) if "metadata.json" in names else {}
            manifest = json.loads(z.read("manifest.json").decode("utf-8")) if "manifest.json" in names else {}
        except Exception as e:  # noqa: BLE001
            return {"ok": False, "errors": errors + ["metadata.json/manifest.json invalid: %s" % e],
                    "warnings": warnings, "stats": stats}

        if not isinstance(content, list) or len(content) != 1:
            errors.append("content.json must be a list with exactly 1 sheet (found %s)"
                          % (len(content) if isinstance(content, list) else type(content).__name__))
        sheet = content[0] if isinstance(content, list) and content else {}
        if not isinstance(sheet, dict):
            return {"ok": False, "errors": errors + ["sheet is not an object"], "warnings": warnings, "stats": stats}
        if sheet.get("class") != "sheet":
            errors.append("sheet.class must be 'sheet'")
        if not sheet.get("id"):
            errors.append("sheet.id missing")
        elif meta.get("activeSheetId") != sheet.get("id"):
            errors.append("metadata.activeSheetId != sheet.id")
        root = sheet.get("rootTopic") or {}
        if not root.get("title"):
            errors.append("rootTopic.title missing")
        if not (root.get("notes") or {}).get("plain", {}).get("content"):
            warnings.append("rootTopic has no notes (rules require a source/screenshot note)")
        if root.get("structureClass") != STRUCTURE:
            errors.append("rootTopic.structureClass must be %r" % STRUCTURE)

        ids, counts = set(), {"nodes": 0, "emphasis": 0, "images": 0, "notes": 0, "tables": 0}
        depth_max = 0
        branch_info = []
        image_refs = []
        empty_branch = []

        def walk(t, depth, top=None):
            nonlocal depth_max
            if not isinstance(t, dict):
                errors.append("topic is not an object at depth %d" % depth)
                return
            counts["nodes"] += 1
            depth_max = max(depth_max, depth)
            tid = t.get("id")
            if not tid:
                errors.append("topic without id: %r" % (t.get("title"),))
            elif tid in ids:
                errors.append("duplicate topic id: %s" % tid)
            else:
                ids.add(tid)
            if t.get("class") != "topic":
                errors.append("topic.class must be 'topic': %r" % (t.get("title"),))
            title = t.get("title")
            if not isinstance(title, str) or not title.strip():
                errors.append("empty title at depth %d" % depth)
            elif "\n" in title:
                errors.append("title contains newline: %r" % title[:30])
            if "style" in t:
                counts["emphasis"] += 1
                props = (t["style"] or {}).get("properties") or {}
                if not props.get("fo:font-weight") or not props.get("fo:color"):
                    warnings.append("style without bold/color on %r" % (title,))
            if "notes" in t:
                counts["notes"] += 1
                if not ((t["notes"] or {}).get("plain", {}).get("content") or "").strip():
                    errors.append("empty notes on %r" % (title,))
            if "image" in t:
                counts["images"] += 1
                img = t["image"] or {}
                src = img.get("src", "")
                if not src.startswith("xap:resources/"):
                    errors.append("image.src must start with xap:resources/: %r on %r" % (src, title))
                else:
                    rn = src[len("xap:"):]
                    image_refs.append(rn)
                    if rn not in names:
                        errors.append("image resource missing in package: %s (on %r)" % (rn, title))
                if not (isinstance(img.get("width"), (int, float)) and img.get("width") > 0
                        and isinstance(img.get("height"), (int, float)) and img.get("height") > 0):
                    errors.append("image width/height must be positive numbers on %r" % (title,))
            kids = (t.get("children") or {}).get("attached") or []
            if not isinstance(kids, list):
                errors.append("children.attached must be a list on %r" % (title,))
                kids = []
            for k in kids:
                walk(k, depth + 1, top if top is not None else (title, len(kids)))

        if root:
            walk(root, 1)
            for i, b in enumerate((root.get("children") or {}).get("attached") or []):
                sub = {"title": b.get("title"), "nodes": 0}

                def count(x):
                    sub["nodes"] += 1
                    for c in (x.get("children") or {}).get("attached") or []:
                        count(c)
                count(b)
                branch_info.append(sub)
                if sub["nodes"] == 1:
                    empty_branch.append(b.get("title"))

        # manifest 与实际条目一致性
        m_entries = set((manifest.get("file-entries") or {}).keys())
        actual = {n for n in names if n != "manifest.json" and not n.endswith("/")}
        for n in sorted(actual - m_entries):
            errors.append("manifest missing entry: %s" % n)
        for n in sorted(m_entries - actual):
            errors.append("manifest lists non-existent entry: %s" % n)

        stats = {"file": path, "title": root.get("title") or sheet.get("title"),
                 "nodes": counts["nodes"], "branches": len(branch_info),
                 "depth": depth_max, "emphasis": counts["emphasis"], "images": counts["images"],
                 "notes": counts["notes"], "resource_files": len(z.namelist()) and len([n for n in names if n.startswith("resources/")]),
                 "branch_nodes": branch_info}
        if counts["nodes"] < 10:
            warnings.append("very small map (%d nodes)" % counts["nodes"])
        if depth_max > 5:
            warnings.append("depth %d exceeds recommended 5" % depth_max)
        if not (5 <= counts["emphasis"] <= 10):
            warnings.append("emphasis nodes = %d (recommended 5-10)" % counts["emphasis"])
        if counts["images"] > 12:
            warnings.append("images = %d (recommended <= 12)" % counts["images"])
        for t in empty_branch:
            warnings.append("branch with single node: %r" % t)
        if not image_refs and counts["nodes"] >= 60:
            warnings.append("no screenshot attached; make sure no formula/figure page needed one")

    return {"ok": not errors, "errors": errors, "warnings": warnings, "stats": stats}


def main(argv=None):
    ap = argparse.ArgumentParser(description="Validate an .xmind (xmind-zen) file")
    ap.add_argument("xmind")
    ap.add_argument("--json", action="store_true", help="print result as JSON")
    args = ap.parse_args(argv)
    res = validate(args.xmind)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        s = res["stats"]
        if s:
            print("[%s] %s" % ("OK" if res["ok"] else "FAIL", s.get("title")))
            print("  nodes=%s branches=%s depth=%s emphasis=%s images=%s notes=%s"
                  % (s.get("nodes"), s.get("branches"), s.get("depth"), s.get("emphasis"),
                     s.get("images"), s.get("notes")))
            for b in s.get("branch_nodes", []):
                print("  - %s (%d nodes)" % (b["title"], b["nodes"]))
        for e in res["errors"]:
            print("[error] " + e, file=sys.stderr)
        for w in res["warnings"]:
            print("[warn] " + w, file=sys.stderr)
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
