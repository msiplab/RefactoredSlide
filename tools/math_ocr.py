# SPDX-License-Identifier: MIT
# Copyright (c) 2026 Shogo Muramatsu
"""RefactoredSlide: 数式の絵を pix2tex (LaTeX-OCR、MIT) で読み、LaTeX にする (PC の中だけで動く。外には送らない)

  python math_ocr.py list.json out.json     (pptx_build.py が呼ぶ。数式 OCR 用の Python (rcs.mathOcrEnv) で)
  python math_ocr.py --warmup               (はじめての準備: 重みを落としておく)

list.json: [{"id": "m1", "png": "…/m1.png"}, …]   out.json: {"m1": "\\frac{1}{1+x^2}", …} (読めなかった絵は "")
"""
import json, sys


def main():
    import pix2tex.cli
    # pix2tex は読んだ式をクリップボードに写す。利用者のクリップボードを書き換え、Linux では
    # 残った xclip が出力のパイプを開いたままにして、呼んだ pptx_build.py が待ち続けた
    pix2tex.cli.clipboard.copy = lambda *a, **k: None
    model = pix2tex.cli.LatexOCR()
    if sys.argv[1] == "--warmup":
        print("ok")
        return
    from PIL import Image
    items = json.load(open(sys.argv[1], encoding="utf-8"))
    out = {}
    for it in items:
        try:
            img = Image.open(it["png"]).convert("RGB")
            out[it["id"]] = str(model(img)).strip()
        except Exception:
            out[it["id"]] = ""
    json.dump(out, open(sys.argv[2], "w", encoding="utf-8"), ensure_ascii=False)
    print(json.dumps(dict(read=sum(1 for v in out.values() if v), total=len(out))))


if __name__ == "__main__":
    main()
