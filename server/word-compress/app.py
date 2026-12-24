"""Word 无损压缩服务（独立容器，:8091）。

CORS 由 Caddy 门禁统一发出，本服务不print任何 ACAO 头，避免双头（部署必读坑 2）。
"""
from __future__ import annotations

import io
import json
import posixpath
import zipfile
from urllib.parse import quote

from fastapi import FastAPI, File, Form, UploadFile
from fastapi.responses import Response

from compressor import (
    MAX_BATCH_UPLOAD,
    CompressError,
    compress_pdf_lossless_info,
    process_one,
    safe_out_name,
)

app = FastAPI(title="Word Compress Service", version="1.0.0")


def _content_disposition(name: str) -> str:
    ascii_name = "".join(c if 32 <= ord(c) < 127 and c not in '"\\' else "_" for c in name) or "output.docx"
    return f'attachment; filename="{ascii_name}"; filename*=UTF-8\'\'{quote(name, safe="")}'


@app.get("/health")
def health():
    return {"status": "UP", "version": "1.0.0"}


@app.post("/api/v1/word/compress")
async def compress_single(fileInput: UploadFile = File(...)):
    raw = await fileInput.read()
    try:
        res = process_one(raw, fileInput.filename or "未命名.docx")
    except CompressError as e:
        return Response(
            content=json.dumps({"error": str(e)}, ensure_ascii=False).encode("utf-8"),
            status_code=400,
            media_type="application/json",
        )
    return Response(
        content=res.data,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={
            "Content-Disposition": _content_disposition(res.out_name),
            "X-Compress-Stats": json.dumps({
                "origBytes": res.orig_bytes,
                "outBytes": len(res.data),
                "images": [
                    {"path": i.path, "origBytes": i.orig_bytes, "newBytes": i.new_bytes,
                     "newPath": i.new_path, "resized": i.resized, "stillOver": i.still_over}
                    for i in res.images
                ],
                "normalizedFrom": res.normalized_from,
            }, ensure_ascii=False),
        },
    )


@app.post("/api/v1/word/compress-pdf-lossless")
async def compress_pdf(fileInput: UploadFile = File(...)):
    raw = await fileInput.read()
    orig_name = fileInput.filename or "未命名.pdf"
    try:
        out, changed, reason = compress_pdf_lossless_info(raw, orig_name)
    except CompressError as e:
        return Response(
            content=json.dumps({"error": str(e)}, ensure_ascii=False).encode("utf-8"),
            status_code=400,
            media_type="application/json",
        )
    return Response(
        content=out,
        media_type="application/pdf",
        headers={
            "Content-Disposition": _content_disposition(safe_out_name(orig_name, ".pdf")),
            "X-Compress-Stats": json.dumps({
                "origBytes": len(raw), "outBytes": len(out), "changed": changed,
                "skippedReason": reason,
            }),
        },
    )


@app.post("/api/v1/word/compress-batch")
async def compress_batch(fileInput: list[UploadFile] = File(...), names: str | None = Form(None)):
    orig_names: list[str] = []
    if names:
        try:
            parsed = json.loads(names)
            if isinstance(parsed, list):
                orig_names = [str(x) for x in parsed]
        except (ValueError, TypeError):
            orig_names = []
    items = []
    total = 0
    for idx, uf in enumerate(fileInput):
        raw = await uf.read()
        total += len(raw)
        name = orig_names[idx] if idx < len(orig_names) else (uf.filename or "未命名.docx")
        try:
            if total > MAX_BATCH_UPLOAD:
                raise CompressError("整批超过 300 MB 上限")
            ext = posixpath.splitext(name)[1].lower()
            if ext == ".pdf":
                out, changed, reason = compress_pdf_lossless_info(raw, name)
                items.append({
                    "in": name, "out": safe_out_name(name, ".pdf"), "ok": True,
                    "origBytes": len(raw), "outBytes": len(out),
                    "images": 0, "normalizedFrom": None, "pdfLosslessChanged": changed,
                    "skippedReason": reason,
                    "_data": out,
                })
            else:
                res = process_one(raw, name)
                items.append({
                    "in": name, "out": res.out_name, "ok": True,
                    "origBytes": res.orig_bytes, "outBytes": len(res.data),
                    "images": len(res.images), "normalizedFrom": res.normalized_from,
                    "_data": res.data,
                })
        except CompressError as e:
            items.append({"in": name, "ok": False, "error": str(e)})

    buf = io.BytesIO()
    used: set[str] = set()
    report = []
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for it in items:
            row = {k: v for k, v in it.items() if k != "_data"}
            if it.get("ok"):
                out_name = it["out"]
                if out_name in used:
                    stem, ext = out_name.rsplit(".", 1)
                    n = 2
                    while f"{stem}_{n}.{ext}" in used:
                        n += 1
                    out_name = f"{stem}_{n}.{ext}"
                used.add(out_name)
                row["out"] = out_name
                zout.writestr(out_name, it["_data"])
            report.append(row)
        zout.writestr("report.json", json.dumps(report, ensure_ascii=False, indent=2).encode("utf-8"))
    return Response(
        content=buf.getvalue(),
        media_type="application/zip",
        headers={"Content-Disposition": _content_disposition("Word压缩结果.zip")},
    )
