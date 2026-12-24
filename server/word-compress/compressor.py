"""Word 无损压缩核心：格式归一 + 图片 ≤500KB + OOXML 主部件逐字节保留。

纯函数与显式规则，便于确定性单测；不含任何运行时推断。
"""
from __future__ import annotations

import io
import os
import posixpath
import re
import subprocess
import tempfile
import zipfile
from dataclasses import dataclass, field
from urllib.parse import unquote

from PIL import Image

# ---------- 显式规则常量 ----------
MAX_IMAGE_BYTES = 500 * 1024          # 500 KB = 512000 B，严格小于该值
MAX_SINGLE_UPLOAD = 100 * 1024 * 1024  # 单文件 100 MB
MAX_BATCH_UPLOAD = 300 * 1024 * 1024   # 整批 300 MB（覆盖 250 MB 混合包）
IMAGE_QUALITY_STEPS = (82, 72, 62, 52, 42, 35)
IMAGE_SIDE_STEPS = (0, 1920, 1600, 1280, 1024)  # 0 = 保持原尺寸
VECTOR_EXTS = frozenset({".emf", ".wmf"})
ANIMATED_EXTS = frozenset({".gif"})
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
CONVERTIBLE_EXTS = frozenset({".doc", ".docx", ".wps", ".rtf", ".odt"})
SOFFICE_TIMEOUT = 120
QPDF_TIMEOUT = 120

DEFAULT_CONTENT_TYPES = {
    ".jpeg": "image/jpeg",
    ".jpg": "image/jpeg",
    ".png": "image/png",
    ".webp": "image/webp",
    ".bmp": "image/bmp",
    ".tiff": "image/tiff",
    ".gif": "image/gif",
}


class CompressError(Exception):
    """可呈现给用户的确定性错误。"""


@dataclass
class ImageStat:
    path: str
    orig_bytes: int
    new_bytes: int
    new_path: str
    resized: bool
    still_over: bool


@dataclass
class CompressResult:
    data: bytes
    out_name: str
    orig_bytes: int
    images: list[ImageStat] = field(default_factory=list)
    normalized_from: str | None = None


def _is_valid_image(data: bytes) -> bool:
    try:
        with Image.open(io.BytesIO(data)) as im:
            im.verify()
        return True
    except Exception:
        return False


def _encode_jpeg(im: Image.Image, max_side: int, quality: int) -> bytes:
    cur = im.copy()
    if max_side and max(cur.size) > max_side:
        cur.thumbnail((max_side, max_side), Image.LANCZOS)
    if cur.mode not in ("RGB", "L"):
        cur = cur.convert("RGB")
    buf = io.BytesIO()
    cur.save(buf, "JPEG", quality=quality, optimize=True, progressive=True)
    return buf.getvalue()


def _encode_png(im: Image.Image, max_side: int, colors: int | None) -> bytes:
    cur = im.copy()
    if max_side and max(cur.size) > max_side:
        cur.thumbnail((max_side, max_side), Image.LANCZOS)
    if colors is not None:
        if cur.mode not in ("RGB", "RGBA", "P"):
            cur = cur.convert("RGBA" if "A" in cur.getbands() else "RGB")
        cur = cur.quantize(colors=colors, method=Image.Quantize.FASTOCTREE)
    buf = io.BytesIO()
    cur.save(buf, "PNG", optimize=True)
    return buf.getvalue()


def _start_quality(raw_len: int) -> int:
    """按原图字节数估算起始质量档位，减少大图多轮无效编码（BUG-7）。"""
    ratio = MAX_IMAGE_BYTES / max(raw_len, 1)
    for threshold, q in ((0.55, 82), (0.30, 72), (0.16, 62), (0.08, 52)):
        if ratio >= threshold:
            return IMAGE_QUALITY_STEPS.index(q)
    return IMAGE_QUALITY_STEPS.index(42)


def _start_png_colors(raw_len: int) -> int:
    """按原图字节数估算 PNG 调色板起始档位。"""
    ratio = MAX_IMAGE_BYTES / max(raw_len, 1)
    if ratio >= 0.50:
        return 0
    if ratio >= 0.20:
        return 1
    return 2


def compress_image_bytes(raw: bytes, path: str) -> tuple[bytes, str, bool, bool]:
    """把单张图片压到 <= MAX_IMAGE_BYTES。

    返回 (新字节, 新路径, 是否做过缩放, 是否仍超限)。
    原图已 <= 500KB 时原字节返回，不做无谓重编码。
    """
    ext = posixpath.splitext(path)[1].lower()
    if len(raw) <= MAX_IMAGE_BYTES or ext in VECTOR_EXTS:
        return raw, path, False, False
    if not _is_valid_image(raw):
        # 非标准图片：保持原字节，不破坏文档
        return raw, path, False, len(raw) > MAX_IMAGE_BYTES

    with Image.open(io.BytesIO(raw)) as im:
        animated = getattr(im, "n_frames", 1) > 1 or ext in ANIMATED_EXTS
        has_alpha = ("A" in im.getbands()) or (im.mode == "P" and "transparency" in im.info)
        if animated:
            # 动图保原字节，避免破坏帧
            return raw, path, False, len(raw) > MAX_IMAGE_BYTES

        best: bytes | None = None
        best_resized = False
        best_path = path

        q_start = _start_quality(len(raw))
        c_start = _start_png_colors(len(raw))
        png_colors = (None, 256, 128, 64)

        # 策略 A：同格式压缩，优先保原尺寸与原扩展名（不改 rels）
        if ext in (".jpg", ".jpeg"):
            for side in IMAGE_SIDE_STEPS:
                for q in IMAGE_QUALITY_STEPS[q_start:]:
                    cand = _encode_jpeg(im, side, q)
                    if best is None or len(cand) < len(best):
                        best, best_resized, best_path = cand, side > 0, path
                    if len(cand) <= MAX_IMAGE_BYTES:
                        return cand, path, side > 0, False
        elif ext == ".png":
            for side in IMAGE_SIDE_STEPS:
                for colors in png_colors[c_start:]:
                    cand = _encode_png(im, side, colors)
                    if best is None or len(cand) < len(best):
                        best, best_resized, best_path = cand, side > 0, path
                    if len(cand) <= MAX_IMAGE_BYTES:
                        return cand, path, side > 0, False
        else:
            # .bmp/.tiff/.webp 等：先试同格式 PNG/JPEG 之外的保底，再统一转 JPEG
            pass

        # 策略 B：转为 JPEG（同步改扩展名，由上层改写 rels）
        new_path = posixpath.splitext(path)[0] + ".jpg"
        for side in IMAGE_SIDE_STEPS:
            for q in IMAGE_QUALITY_STEPS[q_start:]:
                cand = _encode_jpeg(im, side, q)
                if best is None or len(cand) < len(best):
                    best, best_resized, best_path = cand, side > 0, new_path
                if len(cand) <= MAX_IMAGE_BYTES:
                    return cand, new_path, side > 0, False

        assert best is not None
        return best, best_path, best_resized, len(best) > MAX_IMAGE_BYTES


def _rels_targets(rels_bytes: bytes) -> list[str]:
    return re.findall(rb'Target="([^"]+)"', rels_bytes)


def _resolve_rels_path(rels_path: str, rels_dir: str, target: str) -> str:
    t = unquote(target).split("#", 1)[0].split("?", 1)[0]
    if t.startswith("/"):
        return posixpath.normpath(t.lstrip("/"))
    return posixpath.normpath(posixpath.join(rels_dir, t))


def _referenced_media(zf: zipfile.ZipFile) -> set[str]:
    """解析全部 .rels，得到被引用的 word/media/* 路径集合。"""
    refs: set[str] = set()
    for name in zf.namelist():
        if not name.endswith(".rels"):
            continue
        base = posixpath.dirname(posixpath.dirname(name))  # word/_rels/x.rels -> word
        for raw_target in _rels_targets(zf.read(name)):
            target = raw_target.decode("utf-8", errors="replace")
            if target.lower().startswith(("http://", "https://", "mailto:")):
                continue
            resolved = _resolve_rels_path(name, base, target)
            if resolved.startswith("word/media/"):
                refs.add(resolved)
    return refs


def _rewrite_rels(rels_bytes: bytes, renames: dict[str, str], skip_targets: set[str] | None = None) -> bytes:
    """把 rels 中旧 media Target 替换为新路径，并移除指向已删除部件的关系。"""
    if skip_targets:
        for t in skip_targets:
            pat = rb'<Relationship\b[^>]*\bTarget="[^"]*' + re.escape(t.encode("utf-8")) + rb'"[^>]*/>'
            rels_bytes = re.sub(pat, b"", rels_bytes)
    if not renames:
        return rels_bytes

    def repl(m: re.Match[bytes]) -> bytes:
        raw = m.group(1).decode("utf-8", errors="replace")
        for old, new in renames.items():
            old_rel = "media/" + posixpath.basename(old)
            new_rel = "media/" + posixpath.basename(new)
            if old_rel in raw:
                raw = raw.replace(old_rel, new_rel)
                break
        return b'Target="' + raw.encode("utf-8") + b'"'

    return re.sub(rb'Target="([^"]+)"', repl, rels_bytes)


def _ensure_content_types(ct_bytes: bytes, new_exts: set[str], skip_parts: set[str] | None = None) -> bytes:
    """若改写了图片扩展名，补齐 [Content_Types].xml 的 Default 声明；移除已删除部件的 Override。"""
    text = ct_bytes.decode("utf-8", errors="replace")
    changed = False
    for part in sorted(skip_parts or ()):
        tag = f'<Override PartName="/{part}"'
        if tag in text:
            text = re.sub(r'<Override\b[^>]*\bPartName="/' + re.escape(part) + r'"[^>]*/>', "", text)
            changed = True
    missing = [e for e in sorted(new_exts) if e and f'Extension="{e.lstrip(".")}"' not in text]
    add = "".join(
        f'<Default Extension="{e.lstrip(".")}" ContentType="{DEFAULT_CONTENT_TYPES[e]}"/>'
        for e in missing if e in DEFAULT_CONTENT_TYPES
    )
    if add:
        text = text.replace("</Types>", add + "</Types>")
        changed = True
    return text.encode("utf-8") if changed else ct_bytes


def normalize_docx_bytes(src: bytes) -> tuple[bytes, list[ImageStat]]:
    """对规范 .docx 执行无损重打包 + 图片压缩。"""
    try:
        zin = zipfile.ZipFile(io.BytesIO(src))
    except zipfile.BadZipFile as e:
        raise CompressError("不是有效的 docx 文件（ZIP 结构损坏）") from e
    with zin:
        names = zin.namelist()
        if "word/document.xml" not in names:
            raise CompressError("不是有效的 docx 文件（缺少 word/document.xml）")
        refs = _referenced_media(zin)
        stats: list[ImageStat] = []
        replacements: dict[str, bytes] = {}
        renames: dict[str, str] = {}
        skip: set[str] = set()

        for name in names:
            low = name.lower()
            if low.startswith("docprops/thumbnail."):
                skip.add(name)
                continue
            if low.startswith("word/media/"):
                if name not in refs:
                    skip.add(name)  # 未引用媒体，清理
                    continue
                raw = zin.read(name)
                new_raw, new_name, resized, still_over = compress_image_bytes(raw, name)
                replacements[name] = new_raw
                if new_name != name:
                    renames[name] = new_name
                stats.append(ImageStat(name, len(raw), len(new_raw), new_name, resized, still_over))

        out = io.BytesIO()
        new_exts = {posixpath.splitext(v)[1].lower() for v in renames.values()}
        skip_targets = {posixpath.basename(s) for s in skip}
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
            for info in zin.infolist():
                name = info.filename
                if name in skip:
                    continue
                if name in replacements:
                    data = replacements[name]
                    out_name = renames.get(name, name)
                elif name.endswith(".rels"):
                    data, out_name = _rewrite_rels(zin.read(name), renames, skip_targets), name
                elif name == "[Content_Types].xml":
                    data, out_name = _ensure_content_types(zin.read(name), new_exts, skip), name
                else:
                    data, out_name = zin.read(name), name  # OOXML 主部件逐字节保留
                zi = zipfile.ZipInfo(out_name, date_time=info.date_time)
                zi.external_attr = info.external_attr
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, data)
        return out.getvalue(), stats


def normalize_to_docx(data: bytes, filename: str) -> tuple[bytes, str | None]:
    """把任意受支持的 Office 输入归一为 .docx；已是 docx 则直接返回。"""
    ext = posixpath.splitext(filename)[1].lower()
    if ext not in CONVERTIBLE_EXTS:
        raise CompressError(f"不支持的文件格式：{ext or '无扩展名'}（支持 doc/docx/wps/rtf/odt）")
    if len(data) > MAX_SINGLE_UPLOAD:
        raise CompressError("单文件超过 100 MB 上限")
    if ext == ".docx":
        return data, None
    with tempfile.TemporaryDirectory(prefix="wc_norm_") as td:
        inp = os.path.join(td, "input" + ext)
        with open(inp, "wb") as f:
            f.write(data)
        try:
            proc = subprocess.run(
                ["soffice", "--headless", "--norestore", "--nodefault", "--convert-to", "docx",
                 "--outdir", td, inp],
                capture_output=True, timeout=SOFFICE_TIMEOUT, check=False,
            )
        except FileNotFoundError as e:
            raise CompressError("服务端缺少 LibreOffice，无法把旧格式转换为 docx") from e
        except subprocess.TimeoutExpired as e:
            raise CompressError("旧格式转换超时（120 秒）") from e
        outp = os.path.join(td, "input.docx")
        if proc.returncode != 0 or not os.path.isfile(outp):
            msg = (proc.stderr or proc.stdout or b"").decode("utf-8", errors="replace").strip()[:200]
            raise CompressError(f"LibreOffice 转换失败：{msg or '未生成 docx'}")
        with open(outp, "rb") as f:
            return f.read(), ext


def safe_out_name(filename: str, new_ext: str = ".docx") -> str:
    """主名沿用，只替换后缀；去掉路径分隔符。"""
    base = posixpath.basename(filename.replace("\\", "/"))
    stem = posixpath.splitext(base)[0] or "未命名"
    return stem + new_ext


def process_one(data: bytes, filename: str) -> CompressResult:
    normalized, orig_ext = normalize_to_docx(data, filename)
    packed, stats = normalize_docx_bytes(normalized)
    return CompressResult(
        data=packed,
        out_name=safe_out_name(filename),
        orig_bytes=len(data),
        images=stats,
        normalized_from=orig_ext,
    )


def compress_pdf_lossless_info(data: bytes, filename: str = "") -> tuple[bytes, bool, str | None]:
    """qpdf 严格无损对象流重构：不降采样、不重编码图片。

    返回 (输出字节, 是否真正压缩, 跳过原因)。加密/损坏/压不动时原样返回 (data, False, reason)。
    """
    if len(data) > MAX_SINGLE_UPLOAD:
        raise CompressError("单文件超过 100 MB 上限")
    if not data.startswith(b"%PDF-"):
        raise CompressError("不是有效的 PDF 文件")
    with tempfile.TemporaryDirectory(prefix="wc_pdf_") as td:
        inp = os.path.join(td, "in.pdf")
        outp = os.path.join(td, "out.pdf")
        with open(inp, "wb") as f:
            f.write(data)
        try:
            proc = subprocess.run(
                ["qpdf", "--object-streams=generate", "--stream-data=compress", inp, outp],
                capture_output=True, timeout=QPDF_TIMEOUT, check=False,
            )
        except FileNotFoundError as e:
            raise CompressError("服务端缺少 qpdf，无法执行 PDF 无损压缩") from e
        except subprocess.TimeoutExpired as e:
            raise CompressError("PDF 无损压缩超时（120 秒）") from e
        if proc.returncode != 0 or not os.path.isfile(outp):
            err = (proc.stderr or b"").decode("utf-8", errors="replace").lower()
            reason = "encrypted" if ("password" in err or "encrypted" in err) else "invalid_or_unsupported"
            return data, False, reason
        with open(outp, "rb") as f:
            res = f.read()
        if len(res) >= len(data):
            return data, False, "no_gain"
        return res, True, None


def compress_pdf_lossless(data: bytes, filename: str = "") -> tuple[bytes, bool]:
    """兼容包装：返回 (输出字节, 是否真正压缩)。"""
    out, changed, _ = compress_pdf_lossless_info(data, filename)
    return out, changed
