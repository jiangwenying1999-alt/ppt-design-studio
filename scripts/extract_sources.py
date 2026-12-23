#!/usr/bin/env python3
"""
Stage-0 Multi-Format FACT_SOURCES Extractor (v1.0)
Ingests heterogeneous client documents (.pdf, .docx, .xlsx, .pptx, .md, .txt, .csv, .json, .html)
into a verified, structured FACT_SOURCES manifest JSON (+ optional Markdown digest)
for strict copy-fidelity PowerPoint authoring and qa_audit.py verification.
"""

from __future__ import annotations

import argparse
import csv
from datetime import datetime, timezone
import json
from pathlib import Path
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

SUPPORTED_EXTS = {
    ".pdf",
    ".docx",
    ".xlsx",
    ".xlsm",
    ".pptx",
    ".md",
    ".txt",
    ".csv",
    ".json",
    ".html",
    ".htm",
}

METRIC_RE = re.compile(
    r"(?:[$€£¥￥]\s?\d[\d,]*(?:\.\d+)?(?:\s?[KMBkmb万亿])?"
    r"|\b\d[\d,]*(?:\.\d+)?\s?(?:%|％|m²|㎡|sqm|km|kg|mm|cm|MW|GW|kW|GB|TB|Years?|years?|Months?|Days?|Hours?|万|亿|家|项|个|人|年|倍|次|\+))"
)

WHITESPACE_RE = re.compile(r"[ \t]+")


def _clean_line(text: str) -> str:
    return WHITESPACE_RE.sub(" ", text.replace("\u00a0", " ")).strip()


def _extract_metrics(texts: list[str], limit: int = 120) -> list[str]:
    seen: set[str] = set()
    out: list[str] = []
    for t in texts:
        for m in METRIC_RE.findall(t):
            tok = _clean_line(m)
            if tok and tok not in seen:
                seen.add(tok)
                out.append(tok)
                if len(out) >= limit:
                    return out
    return out


def _extract_pdf(path: Path) -> dict:
    try:
        import pymupdf as fitz  # type: ignore
    except ImportError:
        try:
            import fitz  # type: ignore
        except ImportError as exc:
            raise RuntimeError("PDF extraction requires pymupdf (`pip install pymupdf`).") from exc

    sections: list[dict] = []
    doc = fitz.open(str(path))
    try:
        for idx, page in enumerate(doc, 1):
            raw = page.get_text("text") or ""
            lines = [_clean_line(ln) for ln in raw.splitlines() if _clean_line(ln)]
            if lines:
                sections.append({"label": f"Page {idx}", "texts": lines, "tables": []})
    finally:
        doc.close()
    return {"type": "pdf", "title": path.stem, "sections": sections}


def _extract_docx(path: Path) -> dict:
    """Parse .docx paragraphs and tables via stdlib OOXML XML (zero external deps)."""
    W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    sections: list[dict] = []
    cur_label = "Document"
    cur_texts: list[str] = []
    cur_tables: list[list[list[str]]] = []

    def _flush() -> None:
        if cur_texts or cur_tables:
            sections.append(
                {
                    "label": cur_label,
                    "texts": list(cur_texts),
                    "tables": list(cur_tables),
                }
            )
            cur_texts.clear()
            cur_tables.clear()

    def _para_text(p_el: ET.Element) -> str:
        parts = [t.text for t in p_el.iter(f"{W_NS}t") if t.text]
        return _clean_line("".join(parts))

    def _is_heading(p_el: ET.Element) -> bool:
        pPr = p_el.find(f"{W_NS}pPr")
        if pPr is None:
            return False
        pStyle = pPr.find(f"{W_NS}pStyle")
        if pStyle is None:
            return False
        val = (pStyle.get(f"{W_NS}val") or "").lower()
        return val.startswith("heading") or val.startswith("title") or "标题" in val

    with zipfile.ZipFile(str(path), "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return {"type": "docx", "title": path.stem, "sections": []}
        root = ET.fromstring(zf.read("word/document.xml"))

    body = root.find(f"{W_NS}body")
    if body is not None:
        for child in body:
            tag = child.tag
            if tag == f"{W_NS}p":
                txt = _para_text(child)
                if not txt:
                    continue
                if _is_heading(child):
                    _flush()
                    cur_label = txt
                else:
                    cur_texts.append(txt)
            elif tag == f"{W_NS}tbl":
                rows: list[list[str]] = []
                for tr in child.findall(f"{W_NS}tr"):
                    row = []
                    for tc in tr.findall(f"{W_NS}tc"):
                        cell_parts = [_para_text(p) for p in tc.findall(f"{W_NS}p")]
                        row.append(" / ".join(x for x in cell_parts if x))
                    if any(row):
                        rows.append(row)
                if rows:
                    cur_tables.append(rows)
    _flush()
    return {"type": "docx", "title": path.stem, "sections": sections}


def _extract_xlsx(path: Path, max_rows: int = 200) -> dict:
    try:
        import openpyxl  # type: ignore
    except ImportError as exc:
        raise RuntimeError("XLSX extraction requires openpyxl (`pip install openpyxl`).") from exc

    sections: list[dict] = []
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows: list[list[str]] = []
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
                if r_idx > max_rows:
                    break
                vals = [_clean_line(str(v)) if v is not None else "" for v in row]
                while vals and vals[-1] == "":
                    vals.pop()
                if any(vals):
                    rows.append(vals)
            if rows:
                sections.append(
                    {
                        "label": f"Sheet: {sheet_name}",
                        "texts": [],
                        "tables": [rows],
                    }
                )
    finally:
        wb.close()
    return {"type": "xlsx", "title": path.stem, "sections": sections}


def _extract_pptx(path: Path) -> dict:
    try:
        from pptx import Presentation  # type: ignore
    except ImportError as exc:
        raise RuntimeError("PPTX extraction requires python-pptx (`pip install python-pptx`).") from exc

    prs = Presentation(str(path))
    sections: list[dict] = []
    qa_slides: list[dict] = []

    for s_idx, slide in enumerate(prs.slides, 1):
        texts: list[str] = []
        tables: list[list[list[str]]] = []
        for sh in slide.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    t = _clean_line(p.text)
                    if t:
                        texts.append(t)
            if sh.has_table:
                rows: list[list[str]] = []
                for row in sh.table.rows:
                    r_vals = [_clean_line(c.text) for c in row.cells]
                    if any(r_vals):
                        rows.append(r_vals)
                        texts.extend(x for x in r_vals if x)
                if rows:
                    tables.append(rows)
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = _clean_line(slide.notes_slide.notes_text_frame.text)
        sec: dict = {"label": f"Slide {s_idx}", "texts": texts, "tables": tables}
        if notes:
            sec["notes"] = notes
        sections.append(sec)
        qa_slides.append({"slide": s_idx, "texts": texts})

    return {"type": "pptx", "title": path.stem, "sections": sections, "qa_slides": qa_slides}


def _extract_md_or_txt(path: Path) -> dict:
    raw = path.read_text(encoding="utf-8", errors="replace")
    sections: list[dict] = []
    cur_label = path.stem
    cur_texts: list[str] = []

    for ln in raw.splitlines():
        s = _clean_line(ln)
        if not s:
            continue
        if path.suffix.lower() == ".md" and re.match(r"^#{1,4}\s+", s):
            if cur_texts:
                sections.append({"label": cur_label, "texts": list(cur_texts), "tables": []})
                cur_texts.clear()
            cur_label = re.sub(r"^#{1,4}\s+", "", s).strip()
        else:
            cur_texts.append(s)

    if cur_texts:
        sections.append({"label": cur_label, "texts": cur_texts, "tables": []})
    return {"type": path.suffix.lower().lstrip("."), "title": path.stem, "sections": sections}


def _extract_csv(path: Path, max_rows: int = 200) -> dict:
    rows: list[list[str]] = []
    with open(path, "r", encoding="utf-8-sig", errors="replace", newline="") as fh:
        reader = csv.reader(fh)
        for idx, row in enumerate(reader, 1):
            if idx > max_rows:
                break
            vals = [_clean_line(c) for c in row]
            if any(vals):
                rows.append(vals)
    sections = [{"label": path.stem, "texts": [], "tables": [rows]}] if rows else []
    return {"type": "csv", "title": path.stem, "sections": sections}


def _extract_json(path: Path) -> dict:
    data = json.loads(path.read_text(encoding="utf-8", errors="replace"))
    pretty = json.dumps(data, ensure_ascii=False, indent=2)
    lines = [_clean_line(ln) for ln in pretty.splitlines() if _clean_line(ln)]
    return {"type": "json", "title": path.stem, "sections": [{"label": path.stem, "texts": lines[:500], "tables": []}]}


def _extract_html(path: Path) -> dict:
    raw = path.read_text(encoding="utf-8", errors="replace")
    try:
        from bs4 import BeautifulSoup  # type: ignore

        soup = BeautifulSoup(raw, "html.parser")
        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()
        title = _clean_line(soup.title.string) if soup.title and soup.title.string else path.stem
        lines = [_clean_line(ln) for ln in soup.get_text("\n").splitlines() if _clean_line(ln)]
    except ImportError:
        title = path.stem
        stripped = re.sub(r"<[^>]+>", "\n", raw)
        lines = [_clean_line(ln) for ln in stripped.splitlines() if _clean_line(ln)]
    return {"type": "html", "title": title, "sections": [{"label": title, "texts": lines, "tables": []}]}


def extract_file(path: Path, max_rows: int = 200) -> dict:
    ext = path.suffix.lower()
    if ext == ".pdf":
        parsed = _extract_pdf(path)
    elif ext == ".docx":
        parsed = _extract_docx(path)
    elif ext in (".xlsx", ".xlsm"):
        parsed = _extract_xlsx(path, max_rows=max_rows)
    elif ext == ".pptx":
        parsed = _extract_pptx(path)
    elif ext in (".md", ".txt"):
        parsed = _extract_md_or_txt(path)
    elif ext == ".csv":
        parsed = _extract_csv(path, max_rows=max_rows)
    elif ext == ".json":
        parsed = _extract_json(path)
    elif ext in (".html", ".htm"):
        parsed = _extract_html(path)
    else:
        raise ValueError(f"Unsupported extension: {ext}")

    all_texts: list[str] = []
    for sec in parsed.get("sections", []):
        all_texts.extend(sec.get("texts", []))
        for tbl in sec.get("tables", []):
            for row in tbl:
                all_texts.extend(c for c in row if c)

    parsed["path"] = str(path.resolve())
    parsed["filename"] = path.name
    parsed["metrics"] = _extract_metrics(all_texts)
    parsed["char_count"] = sum(len(t) for t in all_texts)
    parsed["line_count"] = len(all_texts)
    return parsed


def collect_files(inputs: list[str], recursive: bool = False) -> list[Path]:
    files: list[Path] = []
    seen: set[Path] = set()
    for raw in inputs:
        p = Path(raw)
        if not p.exists():
            print(f"[WARN] Path not found, skipping: {raw}", file=sys.stderr)
            continue
        if p.is_file():
            if p.suffix.lower() in SUPPORTED_EXTS and p.resolve() not in seen:
                seen.add(p.resolve())
                files.append(p)
        elif p.is_dir():
            it = p.rglob("*") if recursive else p.glob("*")
            for child in sorted(it):
                if (
                    child.is_file()
                    and not child.name.startswith("~$")
                    and child.suffix.lower() in SUPPORTED_EXTS
                    and child.resolve() not in seen
                ):
                    seen.add(child.resolve())
                    files.append(child)
    return files


def render_markdown_digest(manifest: dict, max_table_rows: int = 20) -> str:
    out: list[str] = [
        "# Verified FACT_SOURCES Digest",
        "",
        f"- **Generated (UTC)**: `{manifest['generated_at']}`",
        f"- **Source Files**: `{manifest['source_count']}`",
        f"- **Total Verified Metrics**: `{len(manifest['global_metrics'])}`",
        "",
    ]
    if manifest["global_metrics"]:
        out.append("## Verified Metrics & Numbers (Zero-Fabrication Anchor)")
        out.append("")
        out.append(", ".join(f"`{m}`" for m in manifest["global_metrics"][:80]))
        out.append("")

    for idx, src in enumerate(manifest["sources"], 1):
        out.append(f"## {idx}. {src['filename']} (`{src['type']}`)")
        out.append(f"- Path: `{src['path']}` | Lines: `{src['line_count']}` | Chars: `{src['char_count']}`")
        if src.get("metrics"):
            out.append("- Key Metrics: " + ", ".join(f"`{m}`" for m in src["metrics"][:25]))
        out.append("")
        for sec in src.get("sections", []):
            out.append(f"### {sec['label']}")
            for t in sec.get("texts", []):
                out.append(f"- {t}")
            for tbl in sec.get("tables", []):
                if not tbl:
                    continue
                header = tbl[0]
                ncols = max(len(r) for r in tbl[:max_table_rows])
                pad = lambda r: [c.replace("|", "\\|") for c in (r + [""] * (ncols - len(r)))]
                out.append("")
                out.append("| " + " | ".join(pad(header)) + " |")
                out.append("| " + " | ".join(["---"] * ncols) + " |")
                for row in tbl[1:max_table_rows]:
                    out.append("| " + " | ".join(pad(row)) + " |")
                if len(tbl) > max_table_rows:
                    out.append(f"\n_... ({len(tbl) - max_table_rows} more rows in JSON manifest)_")
                out.append("")
            if sec.get("notes"):
                out.append(f"> Speaker Notes: {sec['notes']}")
            out.append("")
    return "\n".join(out)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Stage-0 multi-format FACT_SOURCES extractor for ppt-design-studio."
    )
    parser.add_argument(
        "--inputs",
        nargs="+",
        required=True,
        help="One or more input files or directories (.pdf, .docx, .xlsx, .pptx, .md, .txt, .csv, .json, .html)",
    )
    parser.add_argument("--recursive", action="store_true", help="Recursively scan input directories")
    parser.add_argument("--max-rows", type=int, default=200, help="Max rows per spreadsheet/CSV table (default: 200)")
    parser.add_argument("--out-json", required=True, help="Output path for structured FACT_SOURCES JSON manifest")
    parser.add_argument("--out-md", help="Optional output path for human/agent-readable Markdown digest")
    args = parser.parse_args()

    files = collect_files(args.inputs, recursive=args.recursive)
    if not files:
        print("[ERROR] No supported source files found.", file=sys.stderr)
        return 1

    sources: list[dict] = []
    errors: list[dict] = []
    global_metrics_seen: set[str] = set()
    global_metrics: list[str] = []
    qa_slides: list[dict] = []

    for f in files:
        try:
            item = extract_file(f, max_rows=args.max_rows)
            if "qa_slides" in item:
                qa_slides.extend(item.pop("qa_slides"))
            for m in item.get("metrics", []):
                if m not in global_metrics_seen:
                    global_metrics_seen.add(m)
                    global_metrics.append(m)
            sources.append(item)
        except Exception as exc:
            errors.append({"path": str(f), "error": str(exc)})
            print(f"[WARN] Failed to parse {f}: {exc}", file=sys.stderr)

    manifest = {
        "schema": "ppt-design-studio/fact-sources/v1",
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "source_count": len(sources),
        "errors": errors,
        "global_metrics": global_metrics,
        "sources": sources,
        "slides": qa_slides,
        "ignored_units": [],
        "allowed_extra_units": [],
    }

    out_json = Path(args.out_json)
    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.out_md:
        out_md = Path(args.out_md)
        out_md.parent.mkdir(parents=True, exist_ok=True)
        out_md.write_text(render_markdown_digest(manifest), encoding="utf-8")

    print(
        f"[OK] Extracted {len(sources)} source(s), {len(global_metrics)} unique metric(s) -> {out_json}"
        + (f" (+ {args.out_md})" if args.out_md else "")
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
