import json
import sys
from pathlib import Path

import fitz

# Same as the default "dict" flags, minus image blocks: only text spans are
# used to find the label, and skipping images avoids decoding every photo.
_LABEL_TEXT_FLAGS = fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES

RESULT_MARK = "@@IDX "


def stamp_index(pdf_path: str, prefix: str) -> None:
    """Prefix the bottom-most text span (the order-name label) on every page
    with `prefix`, then atomically replace the file.  Raises on failure."""
    pdf_path = Path(pdf_path)
    doc = None
    tmp_path = pdf_path.with_suffix(".idx.pdf")
    try:
        doc = fitz.open(str(pdf_path))
        for page in doc:
            # Find bottom-most text span (the order-name label)
            td = page.get_text("dict", flags=_LABEL_TEXT_FLAGS)
            best_span = None
            best_y = -1.0
            for blk in td.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for line in blk.get("lines", []):
                    for span in line.get("spans", []):
                        if span["text"].strip() and span["bbox"][3] > best_y:
                            best_y = span["bbox"][3]
                            best_span = span
            if not best_span:
                continue

            old_text = best_span["text"].strip()
            new_text = f"{prefix}{old_text}"
            fs = best_span["size"]
            bbox = fitz.Rect(best_span["bbox"])

            # white-out old label text
            page.draw_rect(bbox + (-2, -1, 2, 1),
                           color=None, fill=(1, 1, 1))

            # insert new centred text
            pw = page.rect.width
            tw = fitz.get_text_length(new_text, fontname="helv",
                                      fontsize=fs)
            x = (pw - tw) / 2
            page.insert_text((x, bbox.y1 - 1), new_text,
                             fontsize=fs, fontname="helv",
                             color=(0, 0, 0))

        doc.save(str(tmp_path), garbage=0, deflate=False)
        doc.close()
        doc = None
        tmp_path.replace(pdf_path)
    except Exception:
        if doc:
            try:
                doc.close()
            except Exception:
                pass
        try:
            tmp_path.unlink(missing_ok=True)
        except Exception:
            pass
        raise


def _worker_main() -> None:
    """Read one JSON job per line, stamp it, reply with one result line."""
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        job = json.loads(line)
        try:
            stamp_index(job["path"], job["prefix"])
            reply = {"i": job["i"], "ok": True}
        except Exception as exc:
            reply = {"i": job["i"], "ok": False, "error": str(exc)}
        sys.stdout.write(RESULT_MARK + json.dumps(reply) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    _worker_main()