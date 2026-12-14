"""MythFigai 本地服务：静态托管插件页面 + 公式图片 OCR 接口 + PPT 原生公式插入。

启动：  python server/app.py            （默认 http://127.0.0.1:8765）
依赖：  pip install -r server/requirements.txt
模型：  server/models/ 下的 4 个文件，缺失时运行 python server/download_models.py
"""

from __future__ import annotations

import base64
import os
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, Optional

import httpx
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from ocr_engine import LatexOCR
from ppt_insert import (
    insert_into_powerpoint,
    read_selected_ppt_equation,
    replace_selected_ppt_image,
    tag_selected_ppt_shape,
)

ROOT = Path(__file__).resolve().parent.parent
DIST = ROOT / "dist"
MODELS = Path(__file__).resolve().parent / "models"
HOST = os.environ.get("MYTHFIGAI_HOST") or os.environ.get("MYTHTYPE_HOST") or "127.0.0.1"
PORT = int(os.environ.get("MYTHFIGAI_PORT") or os.environ.get("MYTHTYPE_PORT") or "8765")

app = FastAPI(title="MythFigai", docs_url="/api/docs")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

_engine: Optional[LatexOCR] = None
_engine_error: Optional[str] = None
_lock = threading.Lock()

VISION_PROMPT = (
    "请把图片中的数学公式转换成 LaTeX 代码。"
    "只输出 LaTeX 源码本身，不要输出解释、不要输出 Markdown 代码块标记。"
    "多行公式用 \\begin{aligned} ... \\end{aligned} 包裹。"
)


class OcrRequest(BaseModel):
    image: str  # data URL 或纯 base64
    engine: str = "local"  # local | openai | mathpix
    openai: Optional[Dict[str, Any]] = None
    mathpix: Optional[Dict[str, Any]] = None


class PptInsertRequest(BaseModel):
    ommlInner: str
    display: bool = True
    fontSizePt: float = 28.0
    color: Optional[str] = None
    number: Optional[str] = None
    tex: str = ""
    replaceSelected: bool = False


class PptTagRequest(BaseModel):
    tex: str
    mode: str = "image"
    fontSizePt: float = 28.0
    color: Optional[str] = None


class PptReplaceImageRequest(BaseModel):
    base64Png: str
    widthPt: float
    heightPt: float
    tex: str = ""
    fontSizePt: float = 28.0
    color: Optional[str] = None


def get_engine() -> LatexOCR:
    global _engine, _engine_error
    if _engine is None:
        try:
            _engine = LatexOCR(MODELS)
            _engine_error = None
        except Exception as exc:  # noqa: BLE001
            _engine_error = str(exc)
            raise
    return _engine


def decode_image(data: str) -> bytes:
    if "," in data and data.strip().startswith("data:"):
        data = data.split(",", 1)[1]
    return base64.b64decode(data)


def ocr_local(image: bytes) -> Dict[str, Any]:
    engine = get_engine()
    with _lock:
        latex, elapsed = engine(image)
    return {"latex": latex, "elapsed": round(elapsed, 3)}


def ocr_openai(image: bytes, cfg: Dict[str, Any]) -> Dict[str, Any]:
    base_url = (cfg.get("baseUrl") or "").rstrip("/")
    api_key = cfg.get("apiKey") or ""
    model = cfg.get("model") or ""
    if not base_url or not api_key or not model:
        raise ValueError("视觉大模型配置不完整（需要 baseUrl / apiKey / model）")

    b64 = base64.b64encode(image).decode()
    payload = {
        "model": model,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": VISION_PROMPT},
                    {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                ],
            }
        ],
        "temperature": 0,
    }
    start = time.perf_counter()
    with httpx.Client(timeout=90) as client:
        resp = client.post(
            f"{base_url}/chat/completions",
            json=payload,
            headers={"Authorization": f"Bearer {api_key}"},
        )
    if resp.status_code >= 400:
        raise ValueError(f"视觉模型接口返回 {resp.status_code}：{resp.text[:300]}")
    data = resp.json()
    text = data["choices"][0]["message"]["content"]
    return {"latex": clean_latex(text), "elapsed": round(time.perf_counter() - start, 3)}


def ocr_mathpix(image: bytes, cfg: Dict[str, Any]) -> Dict[str, Any]:
    app_id = cfg.get("appId") or ""
    app_key = cfg.get("appKey") or ""
    if not app_id or not app_key:
        raise ValueError("Mathpix 配置不完整（需要 appId / appKey）")

    b64 = base64.b64encode(image).decode()
    start = time.perf_counter()
    with httpx.Client(timeout=90) as client:
        resp = client.post(
            "https://api.mathpix.com/v3/text",
            json={"src": f"data:image/png;base64,{b64}", "formats": ["latex"]},
            headers={"app_id": app_id, "app_key": app_key, "Content-type": "application/json"},
        )
    if resp.status_code >= 400:
        raise ValueError(f"Mathpix 返回 {resp.status_code}：{resp.text[:300]}")
    data = resp.json()
    return {"latex": clean_latex(data.get("latex", "")), "elapsed": round(time.perf_counter() - start, 3)}


def clean_latex(text: str) -> str:
    """去掉大模型常见的代码块包裹与多余空白。"""
    t = (text or "").strip()
    if t.startswith("```"):
        lines = [ln for ln in t.splitlines() if not ln.strip().startswith("```")]
        t = "\n".join(lines).strip()
    for prefix in ("latex:", "LaTeX:", "$$", "$"):
        if t.startswith(prefix) and prefix in ("latex:", "LaTeX:"):
            t = t[len(prefix) :].strip()
    if t.startswith("$$") and t.endswith("$$") and len(t) > 4:
        t = t[2:-2].strip()
    elif t.startswith("$") and t.endswith("$") and len(t) > 2:
        t = t[1:-1].strip()
    return t.strip()


@app.get("/api/health")
def health() -> Dict[str, Any]:
    local_ready = all(
        (MODELS / f).exists()
        for f in ("image_resizer.onnx", "encoder.onnx", "decoder.onnx", "tokenizer.json")
    )
    return {
        "ok": True,
        "localReady": local_ready,
        "localError": _engine_error,
        "engines": ["local", "openai", "mathpix"],
        "pptNative": sys.platform == "win32",
        "version": "0.2.0",
    }


@app.post("/api/ppt/insert")
def ppt_insert(req: PptInsertRequest):
    try:
        return insert_into_powerpoint(
            req.ommlInner,
            display=req.display,
            font_size_pt=req.fontSizePt,
            color=req.color,
            number=req.number,
            tex=req.tex,
            replace_selected=req.replaceSelected,
        )
    except ValueError as exc:
        return JSONResponse({"error": str(exc)}, status_code=400)
    except Exception as exc:  # noqa: BLE001
        return JSONResponse({"error": str(exc)}, status_code=500)


@app.get("/api/ppt/selected")
def ppt_selected():
    return read_selected_ppt_equation()


@app.post("/api/ppt/tag-selected")
def ppt_tag_selected(req: PptTagRequest):
    return tag_selected_ppt_shape(
        tex=req.tex,
        mode=req.mode,
        font_size_pt=req.fontSizePt,
        color=req.color,
    )


@app.post("/api/ppt/replace-image")
def ppt_replace_image(req: PptReplaceImageRequest):
    try:
        return replace_selected_ppt_image(
            base64_png=req.base64Png,
            width_pt=req.widthPt,
            height_pt=req.heightPt,
            tex=req.tex,
            font_size_pt=req.fontSizePt,
            color=req.color,
        )
    except Exception as exc:  # noqa: BLE001
        return JSONResponse({"error": str(exc)}, status_code=500)


@app.post("/api/ocr")
def ocr(req: OcrRequest):
    try:
        image = decode_image(req.image)
    except Exception as exc:  # noqa: BLE001
        return JSONResponse({"error": f"图片解析失败：{exc}"}, status_code=400)

    try:
        if req.engine == "local":
            result = ocr_local(image)
        elif req.engine == "openai":
            result = ocr_openai(image, req.openai or {})
        elif req.engine == "mathpix":
            result = ocr_mathpix(image, req.mathpix or {})
        else:
            return JSONResponse({"error": f"未知引擎：{req.engine}"}, status_code=400)
    except FileNotFoundError as exc:
        return JSONResponse({"error": str(exc)}, status_code=503)
    except ValueError as exc:
        return JSONResponse({"error": str(exc)}, status_code=400)
    except Exception as exc:  # noqa: BLE001
        return JSONResponse({"error": f"识别失败：{exc}"}, status_code=500)

    result["engine"] = req.engine
    return result


@app.get("/")
def index():
    target = DIST / "index.html"
    if not target.exists():
        return JSONResponse(
            {"error": "前端尚未构建，请先运行 npm install && npm run build"}, status_code=503
        )
    return FileResponse(target)


if DIST.exists():
    app.mount("/", StaticFiles(directory=str(DIST), html=True), name="static")


if __name__ == "__main__":
    import asyncio
    import ssl

    import uvicorn

    CERTS = Path.home() / ".office-addin-dev-certs"
    cert_file = CERTS / "localhost.crt"
    key_file = CERTS / "localhost.key"
    use_https = cert_file.exists() and key_file.exists()

    scheme = "https" if use_https else "http"
    print(f"MythFigai 服务启动：{scheme}://{HOST}:{PORT}")
    print(f"  插件页面：{scheme}://{HOST}:{PORT}/index.html")
    print(f"  OCR 接口：{scheme}://{HOST}:{PORT}/api/ocr")
    if not use_https:
        print("  [警告] 未找到开发证书，Word 可能拒绝加载插件。")
        print("         运行 npx office-addin-dev-certs install 生成证书。")

    async def serve() -> None:
        # Office 加载项要求 HTTPS；同时 Windows 上 localhost 优先解析成 IPv6 的 ::1，
        # 只监听 127.0.0.1 时 Word 内嵌的 WebView 可能连不上。两个回环地址都监听，仍只对本机开放。
        hosts = [HOST]
        if HOST == "127.0.0.1":
            hosts.append("::1")

        servers = []
        for h in hosts:
            cfg = uvicorn.Config(app, host=h, port=PORT, log_level="info")
            if use_https:
                cfg.ssl_certfile = str(cert_file)
                cfg.ssl_keyfile = str(key_file)
            servers.append(uvicorn.Server(cfg))
        await asyncio.gather(*(s.serve() for s in servers))

    asyncio.run(serve())
