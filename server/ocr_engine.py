"""本地公式 OCR 引擎（RapidLatexOCR 的 ONNX 模型，纯 CPU 推理）。

模型来源：ModelScope `Memect/rapid_latex_ocr`（RapidAI/RapidLaTeXOCR 的 ONNX 权重镜像）。
推理流程改写自 RapidLaTeXOCR 官方实现，去掉了在线下载与随机采样：
    图片 → 裁白边/反色/补齐 → image_resizer 预测宽度 → encoder → decoder 贪心解码 → tokenizer
"""

from __future__ import annotations

import re
import time
from io import BytesIO
from pathlib import Path
from typing import Tuple

import cv2
import numpy as np
import onnxruntime as ort
from PIL import Image
from tokenizers import Tokenizer

MAX_DIMS = (672, 192)  # (width, height)
MIN_DIMS = (32, 32)
BOS_TOKEN = 1
EOS_TOKEN = 2
MAX_SEQ_LEN = 512
MEAN = 0.7931
STD = 0.1738
DIVABLE = 32


def _session(path: Path) -> ort.InferenceSession:
    opts = ort.SessionOptions()
    opts.log_severity_level = 4
    opts.enable_cpu_mem_arena = False
    opts.graph_optimization_level = ort.GraphOptimizationLevel.ORT_ENABLE_ALL
    return ort.InferenceSession(str(path), sess_options=opts, providers=["CPUExecutionProvider"])


def _pad(img: Image.Image) -> Image.Image:
    """转灰度、按需反色、裁到墨迹外接矩形，再补齐到 32 的倍数。"""
    threshold = 128
    data = np.array(img.convert("LA"))
    if data[..., -1].var() == 0:
        data = (data[..., 0]).astype(np.uint8)
    else:
        data = (255 - data[..., -1]).astype(np.uint8)

    data = (data - data.min()) / max(data.max() - data.min(), 1) * 255
    if data.mean() > threshold:
        gray = 255 * (data < threshold).astype(np.uint8)
    else:
        gray = 255 * (data > threshold).astype(np.uint8)
        data = 255 - data

    coords = cv2.findNonZero(gray)
    if coords is None:
        return Image.new("L", (DIVABLE, DIVABLE), 255)
    x, y, w, h = cv2.boundingRect(coords)
    rect = data[y : y + h, x : x + w]
    im = Image.fromarray(rect).convert("L")

    dims = []
    for v in (w, h):
        div, mod = divmod(v, DIVABLE)
        dims.append(DIVABLE * (div + (1 if mod > 0 else 0)))

    padded = Image.new("L", tuple(dims), 255)
    padded.paste(im, (0, 0, im.size[0], im.size[1]))
    return padded


def _minmax_size(img: Image.Image) -> Image.Image:
    ratios = [a / b for a, b in zip(img.size, MAX_DIMS)]
    if any(r > 1 for r in ratios):
        size = np.array(img.size) // max(ratios)
        size = np.maximum(size, 1)
        img = img.resize(tuple(size.astype(int)), Image.BILINEAR)

    padded_size = [max(d, m) for d, m in zip(img.size, MIN_DIMS)]
    if tuple(padded_size) != img.size:
        out = Image.new("L", tuple(padded_size), 255)
        out.paste(img, img.getbbox())
        img = out
    return img


def _to_tensor(pad_img: Image.Image) -> np.ndarray:
    rgb = np.array(pad_img.convert("RGB"))
    gray = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY)
    gray = cv2.cvtColor(gray, cv2.COLOR_GRAY2RGB).astype(np.float32)
    gray = (gray - MEAN * 255.0) / (STD * 255.0)
    return gray.transpose(2, 0, 1)[:1][None, ...]


def post_process(s: str) -> str:
    """去掉 LaTeX 里多余的空白（与官方实现一致）。"""
    text_reg = r"(\\(operatorname|mathrm|text|mathbf)\s?\*? {.*?})"
    letter = "[a-zA-Z]"
    noletter = r"[\W_^\d]"
    names = [x[0].replace(" ", "") for x in re.findall(text_reg, s)]
    s = re.sub(text_reg, lambda _m: str(names.pop(0)), s)
    news = s
    while True:
        s = news
        news = re.sub(r"(?!\\ )(%s)\s+?(%s)" % (noletter, noletter), r"\1\2", s)
        news = re.sub(r"(?!\\ )(%s)\s+?(%s)" % (noletter, letter), r"\1\2", news)
        news = re.sub(r"(%s)\s+?(%s)" % (letter, noletter), r"\1\2", news)
        if news == s:
            break
    return s


class LatexOCR:
    """线程不安全但足够快；服务端用锁串行化推理。"""

    def __init__(self, model_dir: str | Path):
        d = Path(model_dir)
        missing = [
            f
            for f in ("image_resizer.onnx", "encoder.onnx", "decoder.onnx", "tokenizer.json")
            if not (d / f).exists()
        ]
        if missing:
            raise FileNotFoundError(f"模型文件缺失：{', '.join(missing)}（目录 {d}）")

        self.resizer = _session(d / "image_resizer.onnx")
        self.encoder = _session(d / "encoder.onnx")
        self.decoder = _session(d / "decoder.onnx")
        self.tokenizer = Tokenizer.from_file(str(d / "tokenizer.json"))

        self.resizer_in = self.resizer.get_inputs()[0].name
        self.encoder_in = self.encoder.get_inputs()[0].name
        self.decoder_ins = [i.name for i in self.decoder.get_inputs()]

    # ---------- 预处理 ----------

    def _loop_resize(self, img: Image.Image) -> np.ndarray:
        pad_img = _pad(img)
        input_image = _minmax_size(pad_img).convert("RGB")
        r, w, h = 1, input_image.size[0], input_image.size[1]
        final = None
        for _ in range(10):
            h = int(h * r)
            resize_func = Image.Resampling.BILINEAR if r > 1 else Image.Resampling.LANCZOS
            resized = input_image.resize((w, h), resize_func)
            cur_pad = _pad(_minmax_size(resized))
            final = _to_tensor(cur_pad)
            res = self.resizer.run(None, {self.resizer_in: final.astype(np.float32)})[0]
            argmax_idx = int(np.argmax(res, axis=-1).reshape(-1)[0])
            w = (argmax_idx + 1) * 32
            if w == cur_pad.size[0]:
                break
            r = w / cur_pad.size[0]
        return final

    # ---------- 解码 ----------

    def _decode(self, context: np.ndarray) -> list[int]:
        out = np.array([[BOS_TOKEN]], dtype=np.int64)
        mask = np.full_like(out, True, dtype=bool)
        tokens: list[int] = []
        for _ in range(MAX_SEQ_LEN):
            feed = dict(zip(self.decoder_ins, [out, mask, context]))
            logits = self.decoder.run(None, feed)[0][:, -1, :]
            nxt = int(np.argmax(logits, axis=-1)[0])
            if nxt == EOS_TOKEN:
                break
            tokens.append(nxt)
            out = np.concatenate([out, np.array([[nxt]], dtype=np.int64)], axis=-1)
            mask = np.pad(mask, [(0, 0), (0, 1)], "constant", constant_values=True)
        return tokens

    def __call__(self, image_bytes: bytes) -> Tuple[str, float]:
        start = time.perf_counter()
        img = Image.open(BytesIO(image_bytes))
        img.load()
        tensor = self._loop_resize(img)
        context = self.encoder.run(None, {self.encoder_in: tensor.astype(np.float32)})[0]
        tokens = self._decode(context)
        text = self.tokenizer.decode(tokens)
        text = (
            "".join(text.split(" "))
            .replace("\u0120", " ")
            .replace("[EOS]", "")
            .replace("[BOS]", "")
            .replace("[PAD]", "")
            .strip()
        )
        return post_process(text), time.perf_counter() - start
