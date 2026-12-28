"""Word 无损压缩服务（独立容器，:8091）。

CORS 由 Caddy 门禁统一发出，本服务不 print 任何 ACAO 头，避免双头（部署必读坑 2）。
"""
from __future__ import annotations

import io
import json
import os
import posixpath
import zipfile
from urllib.parse import quote

from fastapi import FastAPI, File, Form, UploadFile
from fastapi.responses import Response

from compressor import (
    MAX_BATCH_UPLOAD,
    MAX_SINGLE_UPLOAD,
    CompressError,
    compress_pdf_lossless_info,
    process_one,
    safe_out_name,
)

__version__ = "4.4.0"
CHUNK_SIZE = 1024 * 1024

app = FastAPI(title="Word Compress Service", version=__version__)

MIME_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def _content_disposition(name: str) -> str:
    ascii_name = "".join(c if 32 <= ord(c) < 127 and c not in '"\\' else "_" for c in name) or "output.docx"
    return f'attachment; filename="{ascii_name}"; filename*=UTF-8\'\'{quote(name, safe="")}'


def _json_error(exc: CompressError) -> Response:
    return Response(
        content=json.dumps({"error": str(exc)}, ensure_ascii=False).encode("utf-8"),
        status_code=400,
        media_type="application/json",
    )


async def _read_limited(uf: UploadFile, limit: int, label: str) -> bytes:
    """分块读取并实时限额，避免超大文件完整进入内存后才拦截。"""
    chunks: list[bytes] = []
    total = 0
    while True:
        chunk = await uf.read(CHUNK_SIZE)
        if not chunk:
            break
        total += len(chunk)
        if total > limit:
            raise CompressError(f"{label}超过 {limit // (1024 * 1024)} MB 上限")
        chunks.append(chunk)
    return b"".join(chunks)


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "UP", "version": os.environ.get("APP_VERSION", __version__)}


@app.post("/api/v1/word/compress")
async def compress_single(fileInput: UploadFile = File(...)) -> Response:
    try:
        raw = await _read_limited(fileInput, MAX_SINGLE_UPLOAD, "单文件")
    except CompressError as e:
        return _json_error(e)
    fname = fileInput.filename or "未命名.docx"
    # 单文件端点同样支持 PDF 严格无损压缩，与批量端点契约保持一致
    if posixpath.splitext(fname)[1].lower() == ".pdf" or raw.startswith(b"%PDF-"):
        try:
            out, changed, reason = compress_pdf_lossless_info(raw, fname)
        except CompressError as e:
            return _json_error(e)
        return Response(
            content=out,
            media_type="application/pdf",
            headers={
                "Content-Disposition": _content_disposition(safe_out_name(fname, ".pdf")),
                "X-Compress-Stats": json.dumps({
                    "origBytes": len(raw), "outBytes": len(out), "changed": changed,
                    "skippedReason": reason,
                }, ensure_ascii=False),
            },
        )
    try:
        res = process_one(raw, fname)
    except CompressError as e:
        return _json_error(e)
    # 统计响应头只放汇总，避免图片明细过多撑大 HTTP header
    stats = {
        "origBytes": res.orig_bytes,
        "outBytes": len(res.data),
        "imagesCount": len(res.images),
        "resizedCount": sum(1 for i in res.images if i.resized),
        "stillOverCount": sum(1 for i in res.images if i.still_over),
        "normalizedFrom": res.normalized_from,
    }
    return Response(
        content=res.data,
        media_type=MIME_DOCX,
        headers={
            "Content-Disposition": _content_disposition(res.out_name),
            "X-Compress-Stats": json.dumps(stats, ensure_ascii=False),
        },
    )


@app.post("/api/v1/word/compress-pdf-lossless")
async def compress_pdf(fileInput: UploadFile = File(...)) -> Response:
    try:
        raw = await _read_limited(fileInput, MAX_SINGLE_UPLOAD, "单文件")
        orig_name = fileInput.filename or "未命名.pdf"
        out, changed, reason = compress_pdf_lossless_info(raw, orig_name)
    except CompressError as e:
        return _json_error(e)
    return Response(
        content=out,
        media_type="application/pdf",
        headers={
            "Content-Disposition": _content_disposition(safe_out_name(orig_name, ".pdf")),
            "X-Compress-Stats": json.dumps({
                "origBytes": len(raw), "outBytes": len(out), "changed": changed,
                "skippedReason": reason,
            }, ensure_ascii=False),
        },
    )


@app.post("/api/v1/word/compress-batch")
async def compress_batch(
    fileInput: list[UploadFile] = File(...), names: str | None = Form(None)
) -> Response:
    orig_names: list[str] = []
    if names:
        try:
            parsed = json.loads(names)
            if isinstance(parsed, list):
                orig_names = [str(x) for x in parsed]
        except (ValueError, TypeError):
            orig_names = []

    report: list[dict] = []
    used: set[str] = set()
    total = 0

    # 边读边处理边写入 zip，及时释放原始字节与压缩结果，降低峰值内存
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for idx, uf in enumerate(fileInput):
            name = orig_names[idx] if idx < len(orig_names) else (uf.filename or "未命名.docx")
            remain = max(0, MAX_BATCH_UPLOAD - total)
            try:
                if remain == 0:
                    raise CompressError("整批超过 300 MB 上限")
                raw = await _read_limited(uf, remain, "本批累计")
                total += len(raw)
                ext = posixpath.splitext(name)[1].lower()
                if ext == ".pdf":
                    out, changed, reason = compress_pdf_lossless_info(raw, name)
                    out_name = safe_out_name(name, ".pdf")
                    out_bytes = len(out)
                    row = {
                        "in": name, "ok": True,
                        "origBytes": len(raw), "outBytes": out_bytes,
                        "images": 0, "normalizedFrom": None,
                        "pdfLosslessChanged": changed, "skippedReason": reason,
                    }
                else:
                    res = process_one(raw, name)
                    out = res.data
                    out_name = res.out_name
                    out_bytes = len(out)
                    row = {
                        "in": name, "ok": True,
                        "origBytes": res.orig_bytes, "outBytes": out_bytes,
                        "images": len(res.images), "normalizedFrom": res.normalized_from,
                    }
                # 去重：同名输出追加 _2/_3，同时保留子目录前缀（若有）
                base_dir = ""
                norm_name = name.replace("\\", "/")
                if "/" in norm_name:
                    base_dir = posixpath.dirname(norm_name) + "/"
                candidate = base_dir + out_name if not out_name.startswith(base_dir) else out_name
                if candidate in used:
                    stem, dot_ext = posixpath.splitext(candidate)
                    n = 2
                    while f"{stem}_{n}{dot_ext}" in used:
                        n += 1
                    candidate = f"{stem}_{n}{dot_ext}"
                used.add(candidate)
                row["out"] = candidate
                zout.writestr(candidate, out)
                report.append(row)
            except CompressError as e:
                report.append({"in": name, "ok": False, "error": str(e)})
            finally:
                raw = b""  # 及时释放原始字节引用
        zout.writestr(
            "report.json",
            json.dumps(report, ensure_ascii=False, indent=2).encode("utf-8"),
        )
    return Response(
        content=buf.getvalue(),
        media_type="application/zip",
        headers={"Content-Disposition": _content_disposition("Word压缩结果.zip")},
    )
