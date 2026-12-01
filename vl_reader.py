"""Read the downloaded declaration forms with PaddleOCR-VL (local; Apache-2.0).

PaddleOCR-VL 1.6 is a 0.9B document model. It reads a whole page as a table and
writes it cell by cell, which handles merged headers and column order better than
word-by-word OCR. It runs on the CPU through PyTorch + transformers, in its own
environment (.venv-vl; PaddlePaddle has no Python 3.14 build):

    .venv-vl\\Scripts\\python vl_reader.py             # every downloaded form
    .venv-vl\\Scripts\\python vl_reader.py --forms 3 7  # only these form numbers

Nothing leaves the machine (the model is downloaded once from Hugging Face). Each
page's answer is saved as soon as it is read, in cache/declarations/<file>.vl.json
(gitignored), so a stopped run resumes where it left off. check_declarations.py
--reader vl then uses these answers. The console shows counts and timings only.
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

MODEL_ID = "PaddlePaddle/PaddleOCR-VL-1.6"
TABLE_PROMPT, TEXT_PROMPT = "Table Recognition:", "OCR:"
OK_DOWNLOAD = {"downloaded", "skipped_existing", "from_zip"}


def page_count(path: Path) -> int:
    if path.suffix.lower() != ".pdf":
        return 1
    import pypdfium2 as pdfium
    return len(pdfium.PdfDocument(str(path)))


def upright(img, rotation: int):
    return img.rotate(rotation, expand=True) if rotation else img


def shrink(img, max_pixels: int):
    w, h = img.size
    if w * h <= max_pixels:
        return img
    s = (max_pixels / (w * h)) ** 0.5
    return img.resize((max(28, int(w * s)), max(28, int(h * s))))


def rotations_from_cache(ccfg: dict, path: Path) -> list[int]:
    """Page rotations found by the RapidOCR pass (its cache), so pages go in upright."""
    try:
        import check_declarations as cd
        pages = cd.Reader(ccfg, ROOT / ccfg["cache_dir"]).pieces(path, True)
        return [r for r, _ in pages]
    except Exception:
        return []


class VL:
    def __init__(self, vcfg: dict):
        import torch
        from transformers import AutoModelForImageTextToText, AutoProcessor
        self.torch = torch
        if vcfg.get("threads"):
            torch.set_num_threads(int(vcfg["threads"]))
        self.proc = AutoProcessor.from_pretrained(MODEL_ID)
        # float32 is ~5x faster than bfloat16 on this CPU; use_cache is off by default
        # in this model's generation config and must be on (~50x faster per token).
        self.model = AutoModelForImageTextToText.from_pretrained(
            MODEL_ID, dtype=torch.float32).eval()
        self.max_new = int(vcfg["max_new_tokens"])

    def ask(self, img, prompt: str) -> tuple[str, int]:
        msgs = [{"role": "user", "content": [{"type": "image", "image": img},
                                             {"type": "text", "text": prompt}]}]
        inputs = self.proc.apply_chat_template(msgs, add_generation_prompt=True, tokenize=True,
                                               return_dict=True, return_tensors="pt")
        with self.torch.inference_mode():
            out = self.model.generate(**inputs, max_new_tokens=self.max_new, do_sample=False,
                                      use_cache=True, repetition_penalty=1.05)
        new = out[0][inputs["input_ids"].shape[-1]:]
        return self.proc.decode(new, skip_special_tokens=False).replace("</s>", "").strip(), len(new)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--config", type=Path, default=ROOT / "config.yaml")
    ap.add_argument("--forms", type=int, nargs="+", metavar="N", help="only these form numbers")
    ap.add_argument("--limit", type=int, metavar="N", help="at most N forms")
    args = ap.parse_args(argv)
    import yaml
    cfg = yaml.safe_load(args.config.read_text(encoding="utf-8"))
    dcfg, ccfg = cfg["declarations"], cfg["declaration_check"]
    vcfg = ccfg["vl"]
    from doc_extract import load_pages

    todo = []
    with open(ROOT / dcfg["mapping_csv"], newline="", encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            i = int(r["index"])
            path = ROOT / r["local_file"] if r["local_file"] else None
            if r["status"] in OK_DOWNLOAD and path and path.is_file() \
                    and (not args.forms or i in args.forms):
                todo.append((i, path))
    todo.sort()
    if args.limit is not None:
        todo = todo[:args.limit]
    cache_dir = ROOT / ccfg["cache_dir"]
    cache_dir.mkdir(parents=True, exist_ok=True)

    def cache_of(path):
        return cache_dir / f"{path.stem}.vl.json"

    plan = []
    for i, path in todo:
        c = cache_of(path)
        done = json.loads(c.read_text(encoding="utf-8")) if c.is_file() else {}
        n = page_count(path)
        plan.append((i, path, n, {p["page"] for p in done.get("pages", [])}))
    total = sum(n for _, _, n, _ in plan)
    already = sum(len(d) for _, _, _, d in plan)
    print(f"PaddleOCR-VL: {len(plan)} forms, {total} pages, {already} already done", flush=True)
    if already >= total:
        return 0
    t0 = time.time()
    vl = VL(vcfg)
    print(f"model loaded ({time.time() - t0:.0f}s)", flush=True)
    done_pages, spent = already, 0.0
    for k, (i, path, n, have) in enumerate(plan, start=1):
        if len(have) >= n:
            continue
        c = cache_of(path)
        data = json.loads(c.read_text(encoding="utf-8")) if c.is_file() else \
            {"model": MODEL_ID, "max_pixels": vcfg["max_pixels"], "pages": []}
        rots = rotations_from_cache(ccfg, path)
        try:
            images = load_pages(path, ccfg["ocr"]["render_dpi"])
        except Exception as exc:                          # never echo: may hold a path
            print(f"form {i}: could not open ({type(exc).__name__})", flush=True)
            continue
        for p, img in enumerate(images, start=1):
            if p in have:
                continue
            t = time.time()
            img = shrink(upright(img, rots[p - 1] if p - 1 < len(rots) else 0),
                         int(vcfg["max_pixels"]))
            text, ntok = vl.ask(img, TABLE_PROMPT)
            prompt = TABLE_PROMPT
            if "<fcel>" not in text and "<ecel>" not in text:
                text, ntok2 = vl.ask(img, TEXT_PROMPT)     # no table on this page: plain text
                prompt, ntok = TEXT_PROMPT, ntok + ntok2
            secs = time.time() - t
            data["pages"].append({"page": p, "prompt": prompt, "text": text,
                                  "tokens": ntok, "seconds": round(secs, 1),
                                  "hit_limit": ntok >= vl.max_new})
            tmp = c.with_suffix(".tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
            os.replace(tmp, c)
            done_pages += 1
            spent += secs
            new_done = done_pages - already
            eta = spent / new_done * (total - done_pages)
            print(f"[{done_pages}/{total} pages] form {i} ({k}/{len(plan)}) page {p}/{n}: "
                  f"{secs:.0f}s, {'table' if prompt == TABLE_PROMPT else 'text'}"
                  f"{' (hit length limit)' if ntok >= vl.max_new else ''} | about "
                  f"{eta / 3600:.1f} h left", flush=True)
    print(f"done: {done_pages}/{total} pages in {spent / 3600:.1f} h", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
