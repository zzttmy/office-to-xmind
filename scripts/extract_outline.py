#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 .pptx / .docx 机械提取逐页提纲（不做删减与改写）。

用法:
    python extract_outline.py 课件.pptx --out outline.json --markdown outline.md
    python extract_outline.py 教案.docx --out outline.json

输出符合 assets/outline-schema.json。仅使用 Python 标准库。
退出码: 0 成功; 1 参数/IO 错误; 2 输入格式不支持或文件损坏/加密。
"""
import argparse
import datetime as _dt
import json
import os
import posixpath
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
A_T = "{%s}t" % NS["a"]

BULLET_RE = re.compile(r"^[\s\u3000]*([•·▪◦●○■□◆◇\-–—*]+)\s*")
PAGE_NO_RE = re.compile(r"^[\s\-–—]*\d{1,3}[\s\-–—]*$")
CN_NUM = "一二三四五六七八九十百"
CHAPTER_RE = re.compile(r"第\s*([0-9%s]+)\s*章\s*(.*)" % CN_NUM)
SECTION_RE = re.compile(r"^\s*(\d+(?:\.\d+)+)\s*(.+)$")
CN_SECTION_RE = re.compile(r"^\s*([%s]+)、\s*(.+)$" % CN_NUM)
SUB_RE = re.compile(r"^\s*[（(]([%s\d]+)[）)]\s*(.+)$" % CN_NUM)


class InputError(Exception):
    pass


def _clean(s):
    if not s:
        return ""
    s = s.replace("\u3000", " ").replace("\xa0", " ")
    s = "".join(ch for ch in s if ch == "\n" or ch >= " " or ch == "\t")
    return re.sub(r"[ \t]+", " ", s).strip()


def _join_paras(el, p_tag, t_tag):
    """把 a:p / w:p 段落拼成行列表。"""
    lines = []
    para_uri = t_tag[1:].split("}")[0] if "}" in t_tag else ""
    para_tag = "{%s}p" % para_uri if para_uri else p_tag
    for p in el.iter(para_tag):
        txt = "".join(t.text or "" for t in p.iter(t_tag))
        txt = _clean(txt)
        if txt:
            lines.append(txt)
    return lines


def _rels(z, part):
    """读取某 part 的 .rels，返回 {Id: (Type, Target)}。"""
    d, f = posixpath.split(part)
    rel_path = posixpath.join(d, "_rels", f + ".rels")
    root = _xml(z, rel_path)
    out = {}
    if root is None:
        return out
    for rel in root.findall("rel:Relationship", NS):
        out[rel.get("Id")] = (rel.get("Type", ""), rel.get("Target", ""))
    return out


def _xml(z, path):
    try:
        return ET.fromstring(z.read(path))
    except KeyError:
        return None


def _norm(base_dir, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(base_dir, target))


# ---------------------------------------------------------------- PPTX
def parse_pptx(z):
    pres = _xml(z, "ppt/presentation.xml")
    if pres is None:
        raise InputError("缺少 ppt/presentation.xml，可能不是有效的 .pptx")
    prels = _rels(z, "ppt/presentation.xml")
    order = []
    for sld in pres.findall(".//p:sldIdLst/p:sldId", NS):
        rid = sld.get(R_ID)
        if rid and rid in prels:
            order.append(_norm("ppt", prels[rid][1]))
    if not order:  # 兜底：按文件名排序
        names = [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
        order = sorted(names, key=lambda n: int(re.findall(r"\d+", n)[-1]))

    pages = []
    for i, path in enumerate(order, 1):
        root = _xml(z, path)
        if root is None:
            continue
        title, bodies, low_text = "", [], True
        for sp in root.findall(".//p:cSld/p:spTree//p:sp", NS):
            ph = sp.find("./p:nvSpPr/p:nvPr/p:ph", NS)
            phtype = ph.get("type") if ph is not None else None
            tx = sp.find("./p:txBody", NS)
            if tx is None:
                continue
            paras = [_clean("".join(t.text or "" for t in p.iter(A_T)))
                     for p in tx.findall("./a:p", NS)]
            paras = [p for p in paras if p]
            if not paras:
                continue
            low_text = False
            if phtype in ("title", "ctrTitle") and not title:
                title = paras[0]
                paras = paras[1:]
            bodies.extend(paras)
        # 表格
        tables = []
        for tbl in root.findall(".//a:tbl", NS):
            rows = []
            for tr in tbl.findall("./a:tr", NS):
                cells = []
                for tc in tr.findall("./a:tc", NS):
                    txt = " ".join(_clean("".join(t.text or "" for t in p.iter(A_T)))
                                   for p in tc.findall(".//a:p", NS))
                    cells.append(_clean(txt))
                if any(cells):
                    rows.append(" | ".join(cells))
            if rows:
                tables.append(rows)
                low_text = False
        # 没有标题占位符时，用第一条正文当作标题（若像标题）
        if not title and bodies:
            first = bodies[0]
            if len(first) <= 40 and not first.endswith(("。", "；", "，", ";", ",")):
                title = first
                bodies = bodies[1:]
        # 备注
        d, f = posixpath.split(path)
        srels = _rels(z, path)
        notes = ""
        media = 0
        for typ, tgt in srels.values():
            if typ.endswith("/notesSlide"):
                nroot = _xml(z, _norm(d, tgt))
                if nroot is not None:
                    notes = "\n".join(_join_paras(nroot, "a:p", A_T))
            if typ.endswith("/image"):
                media += 1
        bullets = []
        for b in bodies:
            b = BULLET_RE.sub("", b).strip()
            if b and not PAGE_NO_RE.match(b):
                bullets.append(b)
        pages.append({
            "index": i, "title": title, "role": "content",
            "bullets": bullets, "tables": tables, "notes": notes,
            "low_text": bool(low_text and not bullets and not tables),
            "media": media,
        })
    return pages


# ---------------------------------------------------------------- DOCX
def _docx_para(p):
    ppr = p.find("./w:pPr", NS)
    style, lvl = "", None
    if ppr is not None:
        ps = ppr.find("./w:pStyle", NS)
        if ps is not None:
            style = (ps.get("{%s}val" % NS["w"]) or "").strip()
        ol = ppr.find("./w:outlineLvl", NS)
        if ol is not None:
            try:
                lvl = int(ol.get("{%s}val" % NS["w"])) + 1
            except (TypeError, ValueError):
                lvl = None
    txt = _clean("".join(t.text or "" for t in p.iter("{%s}t" % NS["w"])))
    return style, lvl, txt


def _heading_level(style, lvl, txt):
    if lvl:
        return max(1, min(lvl, 6))
    s = style.lower().replace(" ", "")
    m = re.search(r"(?:heading|标题)(\d)", s)
    if m:
        return max(1, min(int(m.group(1)), 6))
    if style in ("Title", "标题"):
        return 1
    if CHAPTER_RE.match(txt) or re.match(r"^[%s]+、" % CN_NUM, txt):
        return 1
    if re.match(r"^\d+\.\d+(?!\.)\s*\S", txt):
        return 2
    if re.match(r"^\d+\.\d+\.\d+\s*\S", txt):
        return 3
    if SUB_RE.match(txt) or re.match(r"^\d+[\.、]\s*\S", txt):
        return 3 if len(txt) <= 40 else 0
    return 0


def parse_docx(z):
    root = _xml(z, "word/document.xml")
    if root is None:
        raise InputError("缺少 word/document.xml，可能不是有效的 .docx")
    body = root.find("./w:body", NS)
    if body is None:
        raise InputError("word/document.xml 中没有 w:body")
    blocks = []
    cur = {"index": 1, "title": "", "role": "content", "bullets": [],
           "tables": [], "notes": "", "low_text": False, "media": 0, "level": 1}

    def flush():
        if cur["bullets"] or cur["tables"] or cur["title"]:
            blocks.append(dict(cur))

    for child in list(body):
        tag = child.tag.split("}")[-1]
        if tag == "p":
            style, lvl, txt = _docx_para(child)
            if not txt or PAGE_NO_RE.match(txt):
                continue
            hl = _heading_level(style, lvl, txt)
            if hl and len(txt) <= 60:
                flush()
                cur.clear()
                cur.update({"index": len(blocks) + 1, "title": txt, "role": "content",
                            "bullets": [], "tables": [], "notes": "", "low_text": False,
                            "media": 0, "level": hl})
            else:
                if not cur["title"] and not cur["bullets"] and len(txt) <= 40:
                    cur["title"] = txt
                else:
                    cur["bullets"].append(BULLET_RE.sub("", txt).strip())
        elif tag == "tbl":
            rows = []
            for tr in child.findall("./w:tr", NS):
                cells = []
                for tc in tr.findall("./w:tc", NS):
                    cells.append(_clean(" ".join(
                        "".join(t.text or "" for t in p.iter("{%s}t" % NS["w"]))
                        for p in tc.findall(".//w:p", NS))))
                if any(cells):
                    rows.append(" | ".join(cells))
            if rows:
                cur["tables"].append(rows)
    flush()
    for i, b in enumerate(blocks, 1):
        b["index"] = i
        b["low_text"] = not (b["bullets"] or b["tables"])
    return blocks


# ---------------------------------------------------------------- 公共判定
def detect_role(page, pos):
    t = (page.get("title") or "").strip()
    low = t.upper()
    head = " ".join([t] + page.get("bullets", [])[:2])
    n = len(page.get("bullets", []))
    if pos == 0 and (CHAPTER_RE.search(t) or (n <= 3 and len(t) >= 4)):
        return "cover"
    if any(k in t for k in ("目录", "主要内容", "内容提要", "知识结构", "知识框架", "本章结构")):
        return "toc"
    if any(k in t for k in ("重点与难点", "重点难点", "学习目标", "教学要求", "本章重点")):
        return "focus"
    if any(k in t for k in ("END", "谢谢", "感谢", "THANKS", "再见")) or low in ("END",):
        return "end"
    if any(k in t for k in ("作业", "思考题", "练习题", "习题")):
        return "homework"
    if "小结" in t or "总结" in t or "复习" in t:
        return "summary"
    if n == 0 and not page.get("tables") and (SECTION_RE.match(t) or CN_SECTION_RE.match(t)):
        return "transition"
    if pos == 0 and CHAPTER_RE.search(head):
        return "cover"
    return "content"


def _pick_title(pages, stem):
    for p in pages[:4]:
        m = CHAPTER_RE.search(p.get("title", ""))
        if m:
            name = (m.group(2) or "").strip()
            return ("第%s章 %s" % (m.group(1), name)).strip(), {"number": m.group(1), "title": ("第%s章 %s" % (m.group(1), name)).strip()}
    for p in pages[:4]:
        if p.get("title") and p.get("role") != "end" and len(p["title"]) <= 50:
            return p["title"], None
    return stem, None


def _sections(pages):
    out, seen = [], set()
    for p in pages:
        t = p.get("title", "")
        m = SECTION_RE.match(t)
        if m:
            depth = m.group(1).count(".") + 1
            if depth <= 2 and t not in seen:
                seen.add(t)
                out.append({"heading": t, "level": depth})
            continue
        m = CN_SECTION_RE.match(t)
        if m and t not in seen and p.get("level", 1) <= 2:
            seen.add(t)
            out.append({"heading": t, "level": 1})
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description="Extract outline from .pptx / .docx")
    ap.add_argument("input", help="path to .pptx or .docx")
    ap.add_argument("--out", default="outline.json", help="output JSON (default: outline.json)")
    ap.add_argument("--markdown", default="", help="optional human-readable outline Markdown path")
    args = ap.parse_args(argv)

    path = args.input
    if not os.path.isfile(path):
        print("[error] file not found: %s" % path, file=sys.stderr)
        return 1
    ext = os.path.splitext(path)[1].lower()
    if ext in (".ppt", ".doc"):
        print("[error] legacy format %s is not supported; convert to %s via LibreOffice first "
              "(soffice --headless --convert-to %s)" % (ext, "pptx" if ext == ".ppt" else "docx",
                                                         "pptx" if ext == ".ppt" else "docx"),
              file=sys.stderr)
        return 2
    if ext not in (".pptx", ".docx"):
        print("[error] unsupported extension %s (expected .pptx or .docx)" % ext, file=sys.stderr)
        return 2
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        print("[error] not a valid Office Open XML package (bad zip): %s" % path, file=sys.stderr)
        return 2
    with z:
        names = set(z.namelist())
        # 加密的 OOXML 是 OLE 复合文档，不会以 PK 开头；zipfile 已拦截。这里再判加密标记。
        if "EncryptedPackage" in names:
            print("[error] document is encrypted; ask the user to remove the password", file=sys.stderr)
            return 2
        kind = "pptx" if "ppt/presentation.xml" in names else ("docx" if "word/document.xml" in names else "")
        if not kind:
            print("[error] no ppt/presentation.xml or word/document.xml found; is this really a .%s?" % ext[1:],
                  file=sys.stderr)
            return 2
        try:
            pages = parse_pptx(z) if kind == "pptx" else parse_docx(z)
        except (KeyError, ET.ParseError) as e:
            print("[error] failed to parse %s: %s" % (path, e), file=sys.stderr)
            return 2

    stem = os.path.splitext(os.path.basename(path))[0]
    for i, p in enumerate(pages):
        p["role"] = detect_role(p, i)
    doc_title, chapter = _pick_title(pages, stem)
    secs = _sections(pages)
    outline = {
        "source": os.path.basename(path),
        "kind": kind,
        "generated_at": _dt.datetime.now().isoformat(timespec="seconds"),
        "document_title": doc_title,
        "chapter": chapter,
        "stats": {
            "units": len(pages), "sections": len(secs),
            "tables": sum(len(p["tables"]) for p in pages),
            "notes": sum(1 for p in pages if p["notes"]),
            "media": sum(p.get("media", 0) for p in pages),
            "low_text": sum(1 for p in pages if p["low_text"]),
        },
        "sections": secs,
        "pages": pages,
    }
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(outline, f, ensure_ascii=False, indent=2)

    if args.markdown:
        lines = ["# 提取概览：%s" % doc_title, "",
                 "- 源文件：`%s`（%s）" % (outline["source"], kind),
                 "- 单元数：%d；节数：%d；含表：%d；含备注：%d；图片：%d；低文本页：%d" % (
                     len(pages), len(secs), outline["stats"]["tables"], outline["stats"]["notes"],
                     outline["stats"]["media"], outline["stats"]["low_text"]), ""]
        for p in pages:
            lines.append("## %d. %s  `[%s]`%s" % (p["index"], p["title"] or "(无标题)", p["role"],
                                                  "  ← 低文本，候选截图页" if p["low_text"] else ""))
            for b in p["bullets"]:
                lines.append("- %s" % b)
            for tb in p["tables"]:
                lines.append("- [表 %d 行] %s" % (len(tb), " / ".join(tb[:2])[:120]))
            if p["notes"]:
                lines.append("- [备注] %s" % p["notes"].replace("\n", " ")[:160])
            lines.append("")
        with open(args.markdown, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))

    print("[ok] %s: %d unit(s), %d section(s), %d low-text page(s) -> %s" % (
        os.path.basename(path), len(pages), len(secs), outline["stats"]["low_text"], args.out))
    return 0


if __name__ == "__main__":
    sys.exit(main())
