import json

import os
import sys

import fitz

RESULT_MARK = "@@CMB "


def merge_files(src_paths: list[str], out_path: str, on_file=None) -> None:
    """Append every existing PDF in `src_paths` (in order) to a new document
    and save it to `out_path` exactly like the original combine loop."""
    combined_doc = fitz.open()
    try:
        for p in src_paths:
            if not os.path.exists(p):
                continue
            src_doc = fitz.open(p)
            combined_doc.insert_pdf(src_doc)
            src_doc.close()
            if on_file:
                on_file()
        combined_doc.save(out_path, deflate=False, garbage=0)
    finally:
        combined_doc.close()


def _worker_main() -> None:
    """Read one JSON job per line, merge it, reply with one result line."""
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        job = json.loads(line)
        try:
            merge_files(job["srcs"], job["out"])
            reply = {"i": job["i"], "ok": True}
        except Exception as exc:
            reply = {"i": job["i"], "ok": False, "error": str(exc)}
        sys.stdout.write(RESULT_MARK + json.dumps(reply) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    _worker_main()