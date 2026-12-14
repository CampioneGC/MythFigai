"""下载本地公式 OCR 模型（RapidLatexOCR 的 ONNX 权重）。

默认从 ModelScope 镜像下载（国内可直接访问），也可用环境变量 MYTHFIGAI_MODEL_BASE 覆盖。
用法：python server/download_models.py
"""

from __future__ import annotations

import os
import sys
import urllib.request
from pathlib import Path

BASE = (
    os.environ.get("MYTHFIGAI_MODEL_BASE")
    or os.environ.get("MYTHTYPE_MODEL_BASE")
    or "https://www.modelscope.cn/api/v1/models/Memect/rapid_latex_ocr/repo?Revision=master&FilePath="
)
FILES = ["image_resizer.onnx", "encoder.onnx", "decoder.onnx", "tokenizer.json"]
DEST = Path(__file__).resolve().parent / "models"


def main() -> int:
    DEST.mkdir(parents=True, exist_ok=True)
    for name in FILES:
        target = DEST / name
        if target.exists() and target.stat().st_size > 1024:
            print(f"[skip] {name} 已存在")
            continue
        url = f"{BASE}{name}"
        print(f"[get ] {name} <- {url}")
        try:
            with urllib.request.urlopen(url, timeout=600) as resp, open(target, "wb") as fh:
                total = int(resp.headers.get("content-length", 0))
                done = 0
                while True:
                    chunk = resp.read(1 << 20)
                    if not chunk:
                        break
                    fh.write(chunk)
                    done += len(chunk)
                    if total:
                        print(f"\r        {done / total * 100:5.1f}%", end="", flush=True)
                print()
        except Exception as exc:  # noqa: BLE001
            print(f"[fail] {name}: {exc}")
            if target.exists():
                target.unlink()
            return 1
    print(f"模型就绪：{DEST}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
