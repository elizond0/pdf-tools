"""确定性单测：验证图片 ≤500KB、OOXML 主部件逐字节无损、去冗余与命名规则。"""
from __future__ import annotations

import io
import os
import posixpath
import random
import tempfile
import zipfile

from PIL import Image
from docx import Document

from compressor import (
    MAX_BATCH_UPLOAD,
    MAX_IMAGE_BYTES,
    CompressError,
    compress_image_bytes,
    compress_pdf_lossless,
    compress_pdf_lossless_info,
    _start_quality,
    normalize_docx_bytes,
    process_one,
    safe_out_name,
)


def _big_jpeg(seed: int = 7) -> bytes:
    random.seed(seed)
    w, h = 1200, 900
    im = Image.new("RGB", (w, h))
    px = im.load()
    for y in range(h):
        for x in range(w):
            px[x, y] = (
                (x * 7 + y * 3 + random.randint(0, 60)) % 256,
                (y * 5 + random.randint(0, 80)) % 256,
                (x * 3 + y * 11 + random.randint(0, 50)) % 256,
            )
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=95, subsampling=0)
    return buf.getvalue()


def _small_png() -> bytes:
    im = Image.new("RGBA", (64, 64), (30, 120, 200, 128))
    buf = io.BytesIO()
    im.save(buf, "PNG", optimize=True)
    return buf.getvalue()


def _make_docx(path: str, big: bytes, small: bytes) -> dict[str, bytes]:
    d = Document()
    d.add_heading("标题 · 格式无损验证", 0)
    d.add_paragraph("正文：加粗与颜色必须保持。")
    d.add_picture(io.BytesIO(big))
    d.add_picture(io.BytesIO(small))
    d.save(path)
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def test_compress_image_bytes():
    big = _big_jpeg()
    assert len(big) > MAX_IMAGE_BYTES
    out, name, resized, over = compress_image_bytes(big, "word/media/image1.jpeg")
    assert len(out) <= MAX_IMAGE_BYTES and not over and name == "word/media/image1.jpeg"
    small = _small_png()
    out2, name2, _, _ = compress_image_bytes(small, "word/media/image2.png")
    assert out2 == small and name2 == "word/media/image2.png"  # 小图原字节不动
    raw_emf = b"\x01\x00\x00\x00" + b"X" * (MAX_IMAGE_BYTES + 10)
    out3, name3, _, _ = compress_image_bytes(raw_emf, "word/media/image3.emf")
    assert out3 == raw_emf  # 矢量不动


def test_normalize_docx_bytes_lossless_text_and_media_limit():
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "源.docx")
        parts = _make_docx(src, _big_jpeg(), _small_png())
        # 注入未引用媒体与缩略图（python-docx 已自带 thumbnail 时不重复注入）
        with zipfile.ZipFile(src, "a", zipfile.ZIP_STORED) as z:
            z.writestr("word/media/orphan.png", b"\x89PNG\r\n\x1a\n" + os.urandom(80000))
            if not any(n.lower().startswith("docprops/thumbnail.") for n in z.namelist()):
                z.writestr("docProps/thumbnail.jpeg", os.urandom(30000))
        raw = open(src, "rb").read()
        packed, stats = normalize_docx_bytes(raw)
        with zipfile.ZipFile(io.BytesIO(packed)) as z:
            names = z.namelist()
            assert "word/document.xml" in names
            assert z.read("word/document.xml") == parts["word/document.xml"], "正文 XML 非逐字节一致"
            assert z.read("word/styles.xml") == parts["word/styles.xml"], "样式 XML 非逐字节一致"
            assert "word/media/orphan.png" not in names, "未引用媒体未清理"
            assert not any(n.lower().startswith("docprops/thumbnail.") for n in names)
            media = [n for n in names if n.startswith("word/media/")]
            assert len(media) == 2
            for n in media:
                assert len(z.read(n)) <= MAX_IMAGE_BYTES, f"{n} 超过 500KB"
            # 所有 rels Target 指向的 media 都存在
            for n in names:
                if n.endswith(".rels"):
                    import re
                    base = posixpath.dirname(posixpath.dirname(n))
                    for t in re.findall(rb'Target="([^"]+)"', z.read(n)):
                        s = t.decode()
                        if s.startswith("http"):
                            continue
                        p = posixpath.normpath(s.lstrip("/") if s.startswith("/") else posixpath.join(base, s))
                        if p.startswith("word/media/"):
                            assert p in names, f"悬空媒体引用 {p}"
        assert len(stats) == 2
        assert len(packed) < len(raw) * 0.5, "压缩率未达预期"


def test_process_one_and_invalid():
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "季度报告（终版）.docx")
        _make_docx(src, _big_jpeg(), _small_png())
        res = process_one(open(src, "rb").read(), "季度报告（终版）.docx")
        assert res.out_name == "季度报告（终版）.docx"
        assert res.normalized_from is None
        assert len(res.data) < res.orig_bytes
    try:
        process_one(b"not a zip", "坏文件.docx")
        raise AssertionError("应抛出 CompressError")
    except CompressError:
        pass
    assert safe_out_name("a/b/合同.doc") == "合同.docx"


def test_thumbnail_rel_cleanup():
    """删除 docProps/thumbnail 后必须同步清理 _rels/.rels，确保输出可正常打开。"""
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "含缩略图.docx")
        parts = _make_docx(src, _big_jpeg(), _small_png())
        assert "docProps/thumbnail.jpeg" in parts
        assert b"thumbnail.jpeg" in parts["_rels/.rels"]
        res = process_one(open(src, "rb").read(), "含缩略图.docx")
        d = Document(io.BytesIO(res.data))
        assert d.paragraphs[0].text == "标题 · 格式无损验证"
        z = zipfile.ZipFile(io.BytesIO(res.data))
        assert b"thumbnail.jpeg" not in z.read("_rels/.rels")


def test_compress_pdf_lossless():
    """qpdf 无损重构：未压缩对象流可安全变小，损坏文件原样返回或抛错。"""
    import subprocess
    from reportlab.pdfgen import canvas
    assert MAX_BATCH_UPLOAD == 300 * 1024 * 1024
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "a.pdf")
        fat = os.path.join(td, "fat.pdf")
        c = canvas.Canvas(src)
        c.drawString(72, 720, "Lossless PDF check 12345")
        c.showPage()
        c.save()
        subprocess.run(
            ["qpdf", "--stream-data=uncompress", "--object-streams=disable", src, fat],
            check=True, capture_output=True,
        )
        raw = open(fat, "rb").read()
        out, changed = compress_pdf_lossless(raw, "a.pdf")
        assert changed and len(out) < len(raw)
        assert out.startswith(b"%PDF-")
        # 已压缩的 PDF 压不动时原样返回，不改变内容
        out2, changed2 = compress_pdf_lossless(out, "a.pdf")
        assert out2 == out and not changed2
    try:
        compress_pdf_lossless(b"not a pdf", "bad.pdf")
        raise AssertionError("应抛出 CompressError")
    except CompressError:
        pass


def test_pdf_skipped_reason_and_quality_start():
    """BUG-6 / BUG-7：加密与无收益 PDF 有明确跳过原因；大图从低质量档起步仍达标。"""
    import subprocess
    from reportlab.pdfgen import canvas
    assert _start_quality(8 * 1024 * 1024) > _start_quality(600 * 1024)
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "a.pdf")
        enc = os.path.join(td, "enc.pdf")
        c = canvas.Canvas(src)
        c.drawString(72, 720, "skip reason check")
        c.showPage(); c.save()
        subprocess.run(["qpdf", "--encrypt", "u", "o", "256", "--", src, enc],
                       check=True, capture_output=True)
        out, changed, reason = compress_pdf_lossless_info(open(enc, "rb").read(), "enc.pdf")
        assert not changed and reason == "encrypted"
        assert out == open(enc, "rb").read()
        fat = os.path.join(td, "fat.pdf")
        subprocess.run(["qpdf", "--stream-data=uncompress", "--object-streams=disable", src, fat],
                       check=True, capture_output=True)
        out3, changed3, reason3 = compress_pdf_lossless_info(open(fat, "rb").read(), "fat.pdf")
        assert changed3 and reason3 is None and out3.startswith(b"%PDF-")
        # 已最优的 PDF 再压一次应标记 no_gain
        out4, changed4, reason4 = compress_pdf_lossless_info(out3, "opt.pdf")
        assert not changed4 and reason4 == "no_gain" and out4 == out3


def test_rels_preserves_same_basename_image():
    """COR-1：删除 docProps/thumbnail 时不得误删 media/thumbnail.jpeg 的合法关系。"""
    import io, zipfile
    from docx import Document
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "同名缩略图.docx")
        parts = _make_docx(src, _big_jpeg(), _small_png())
        # 额外塞入一张被正文引用的 word/media/thumbnail.jpeg，其关系指向它
        media_target = "word/media/thumbnail.jpeg"
        parts[media_target] = parts["word/media/image2.png"] if "word/media/image2.png" in parts else _small_png()
        rels_key = "word/_rels/document.xml.rels"
        r = parts[rels_key].decode("utf-8")
        r = r.replace("</Relationships>",
                      '<Relationship Id="rIdThumbImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/thumbnail.jpeg"/></Relationships>')
        parts[rels_key] = r.encode("utf-8")
        # 正文里引用 rIdThumbImg 确保属于被引用媒体
        doc_xml = parts["word/document.xml"].decode("utf-8")
        doc_xml = doc_xml.replace("</w:body>",
            '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            '<wp:extent cx="100000" cy="100000"/><wp:docPr id="99" name="t"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:nvPicPr><pic:cNvPr id="0" name="t"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdThumbImg" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
            '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body>')
        parts["word/document.xml"] = doc_xml.encode("utf-8")
        p2 = os.path.join(td, "in.docx")
        with zipfile.ZipFile(p2, "w", zipfile.ZIP_DEFLATED) as z:
            for k, v in parts.items():
                z.writestr(k, v)
        res = process_one(open(p2, "rb").read(), "同名缩略图.docx")
        z = zipfile.ZipFile(io.BytesIO(res.data))
        assert "word/media/thumbnail.jpeg" in z.namelist(), "正文引用的同名图片不应被删除"
        doc_rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
        assert 'Target="media/thumbnail.jpeg"' in doc_rels, "正文图片关系不应被误删"
        assert b"thumbnail.jpeg" not in z.read("_rels/.rels"), "缩略图关系必须清理"


def test_alpha_bmp_keeps_transparency():
    """COR-2：带透明通道图片压缩后保留透明（PNG 输出且透明像素仍为透明）。"""
    import numpy as np
    rng = np.random.default_rng(7)
    a = rng.integers(0, 256, (900, 900, 4), dtype=np.uint8)
    a[:, :450, 3] = 0
    im = Image.fromarray(a, "RGBA")
    buf = io.BytesIO()
    im.save(buf, "TIFF")
    raw = buf.getvalue()
    assert len(raw) > MAX_IMAGE_BYTES
    out, path, _, _ = compress_image_bytes(raw, "word/media/alpha.tiff")
    assert path.endswith(".png"), f"透明图不应转 JPEG，实际 {path}"
    o = Image.open(io.BytesIO(out))
    alpha = o.convert("RGBA").split()[3]
    assert alpha.getpixel((10, 10)) == 0, "透明像素必须保持 alpha=0"


if __name__ == "__main__":
    test_compress_image_bytes()
    test_normalize_docx_bytes_lossless_text_and_media_limit()
    test_process_one_and_invalid()
    test_thumbnail_rel_cleanup()
    test_compress_pdf_lossless()
    test_pdf_skipped_reason_and_quality_start()
    test_rels_preserves_same_basename_image()
    test_alpha_bmp_keeps_transparency()
    print("ALL PASS: 8/8")
