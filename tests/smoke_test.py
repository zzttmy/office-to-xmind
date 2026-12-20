#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""冒烟测试：不依赖网络与第三方包，合成最小 pptx/docx 并跑通 提取 → 构建 → 校验。

运行: python tests/smoke_test.py   （在仓库根目录）
"""
import json
import os
import subprocess
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(ROOT, "scripts")
PY = sys.executable

PPTX = {
    "ppt/presentation.xml": (
        '<?xml version="1.0"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>'
        '<p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId1"/></p:sldIdLst></p:presentation>'),
    "ppt/_rels/presentation.xml.rels": (
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>'
        '</Relationships>'),
    # slide1 在放映顺序中排第二（rId1），slide2 是封面（rId2）
    "ppt/slides/slide1.xml": (
        '<?xml version="1.0"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>'
        '<p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>3.2 理论空气量与烟气量</a:t></a:r></a:p></p:txBody></p:sp>'
        '<p:sp><p:nvSpPr><p:nvPr/></p:nvSpPr><p:txBody><a:p><a:r><a:t>• 一、理论空气量</a:t></a:r></a:p>'
        '<a:p><a:r><a:t>二、理论烟气量</a:t></a:r></a:p></p:txBody></p:sp>'
        '<p:graphicFrame><p:graphic><a:graphic><a:graphicData><a:tbl>'
        '<a:tr><a:tc><a:txBody><a:p><a:r><a:t>煤种</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>V0</a:t></a:r></a:p></a:txBody></a:tc></a:tr>'
        '<a:tr><a:tc><a:txBody><a:p><a:r><a:t>烟煤</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>6.5</a:t></a:r></a:p></a:txBody></a:tc></a:tr>'
        '</a:tbl></a:graphicData></a:graphic></p:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>'),
    "ppt/slides/slide2.xml": (
        '<?xml version="1.0"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>'
        '<p:sp><p:nvSpPr><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>第3章 燃料燃烧计算</a:t></a:r></a:p></p:txBody></p:sp>'
        '</p:spTree></p:cSld></p:sld>'),
    "ppt/slides/_rels/slide1.xml.rels": (
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>'
        '</Relationships>'),
    "ppt/notesSlides/notesSlide1.xml": (
        '<?xml version="1.0"?><p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody>'
        '<a:p><a:r><a:t>备注：空气量按收到基计算</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>'),
}

DOCX = {
    "word/document.xml": (
        '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
        '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>第7章 烟气净化</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>7.1 除尘设备</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>• 电除尘器：利用高压电场使粉尘荷电并捕集</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>除尘效率</w:t></w:r></w:p>'
        '<w:p><w:r><w:t>η=(入口浓度−出口浓度)/入口浓度×100%</w:t></w:r></w:p>'
        '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>类型</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>效率</w:t></w:r></w:p></w:tc></w:tr>'
        '<w:tr><w:tc><w:p><w:r><w:t>电除尘</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>99%</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
        '</w:body></w:document>'),
}


def run(args, expect=0):
    r = subprocess.run([PY] + args, cwd=ROOT, capture_output=True, text=True)
    if r.returncode != expect:
        raise AssertionError("cmd failed (%d != %d): %s\n%s\n%s" % (r.returncode, expect, " ".join(args), r.stdout, r.stderr))
    return r


def make(path, files):
    with zipfile.ZipFile(path, "w") as z:
        for k, v in files.items():
            z.writestr(k, v)


def main():
    with tempfile.TemporaryDirectory() as td:
        # 1) PPTX 提取：放映顺序、表格、备注、图片计数、封面识别
        pp = os.path.join(td, "ch3.pptx")
        make(pp, PPTX)
        run([os.path.join(SCRIPTS, "extract_outline.py"), pp, "--out", pp + ".json", "--markdown", pp + ".md"])
        o = json.load(open(pp + ".json", encoding="utf-8"))
        assert o["kind"] == "pptx" and o["document_title"] == "第3章 燃料燃烧计算", o["document_title"]
        assert [p["role"] for p in o["pages"]] == ["cover", "content"], [p["role"] for p in o["pages"]]
        p2 = o["pages"][1]
        assert p2["title"] == "3.2 理论空气量与烟气量", p2["title"]
        assert p2["bullets"] == ["一、理论空气量", "二、理论烟气量"], p2["bullets"]
        assert p2["tables"] == [["煤种 | V0", "烟煤 | 6.5"]], p2["tables"]
        assert "空气量按收到基计算" in p2["notes"] and p2["media"] == 1, (p2["notes"], p2["media"])

        # 2) DOCX 提取：标题层级、正文、表格
        dd = os.path.join(td, "ch7.docx")
        make(dd, DOCX)
        run([os.path.join(SCRIPTS, "extract_outline.py"), dd, "--out", dd + ".json"])
        o = json.load(open(dd + ".json", encoding="utf-8"))
        assert o["kind"] == "docx" and o["document_title"] == "第7章 烟气净化", o["document_title"]
        assert [p["title"] for p in o["pages"]] == ["第7章 烟气净化", "7.1 除尘设备", "除尘效率"], [p["title"] for p in o["pages"]]
        assert o["pages"][2]["tables"] == [["类型 | 效率", "电除尘 | 99%"]], o["pages"][2]["tables"]

        # 3) 旧格式与非 Office 文件应返回 2
        legacy = os.path.join(td, "old.ppt")
        open(legacy, "wb").write(b"\xd0\xcf\x11\xe0")
        run([os.path.join(SCRIPTS, "extract_outline.py"), legacy, "--out", legacy + ".json"], expect=2)

        # 4) 样例构建 + 校验
        out_dir = os.path.join(td, "out")
        os.makedirs(out_dir)
        r = run([os.path.join(SCRIPTS, "build_xmind.py"), os.path.join(ROOT, "examples", "sample-mind.json"), "--out-dir", out_dir])
        info = json.loads(r.stdout.strip().splitlines()[-1])
        assert info["ok"] and info["nodes"] == 26 and info["emphasis"] == 5 and info["images"] == 0, info
        xm = info["output"]
        assert os.path.basename(xm) == "第3章 燃料燃烧计算.xmind", xm
        r = run([os.path.join(SCRIPTS, "validate_xmind.py"), xm, "--json"])
        res = json.loads(r.stdout)
        assert res["ok"] and res["stats"]["nodes"] == 26 and res["stats"]["branches"] == 3, res["stats"]

        # 5) 同名不覆盖
        r2 = run([os.path.join(SCRIPTS, "build_xmind.py"), os.path.join(ROOT, "examples", "sample-mind.json"), "--out-dir", out_dir])
        assert json.loads(r2.stdout.strip())["output"].endswith(" (2).xmind")

        # 6) 校验器应能发现坏文件
        bad = os.path.join(td, "bad.xmind")
        with zipfile.ZipFile(bad, "w") as z:
            z.writestr("content.json", "not json")
        run([os.path.join(SCRIPTS, "validate_xmind.py"), bad], expect=1)

    print("all smoke tests passed")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except AssertionError as e:
        print("[FAIL]", e, file=sys.stderr)
        sys.exit(1)
