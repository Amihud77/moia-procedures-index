import gzip
import hashlib
import io
import json
import os
import re
import time
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from urllib.parse import urljoin

import fitz  # PyMuPDF
import requests

SPREADSHEET_ID = "1eHFPJi0Cpdrha1wUbJYGNvmffCMbiyH_salEpqkM7TE"
PROCEDURES_GID = "1280895678"
PROCEDURES_URL = (
    f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}"
    f"/gviz/tq?tqx=out:json&gid={PROCEDURES_GID}"
)

OUT_DIR = "docs"
INDEX_GZ_PATH = os.path.join(OUT_DIR, "procedures_index.json.gz")
META_PATH = os.path.join(OUT_DIR, "meta.json")
MAX_CHARS_PER_DOC = 180_000
DOCX_VIRTUAL_PAGE_CHARS = 3_500
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def create_session() -> requests.Session:
    s = requests.Session()
    s.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            ),
            "Accept": (
                "application/pdf,"
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document,"
                "text/html,application/xhtml+xml,*/*;q=0.8"
            ),
            "Accept-Language": "he-IL,he;q=0.9,en-US;q=0.8,en;q=0.7",
        }
    )
    return s


def extract_gviz_json(raw: str) -> dict:
    marker = "google.visualization.Query.setResponse("
    start = raw.find(marker)
    if start != -1:
        raw = raw[start + len(marker) :]
        end = raw.rfind(");")
        if end != -1:
            raw = raw[:end]
    return json.loads(raw)


def normalize_url(val: str | None) -> str | None:
    if not val:
        return None
    v = val.strip()
    if v.startswith("http://"):
        v = "https://" + v[len("http://") :]
    return v if v.startswith("https://") else None


def fetch_sheet_procedures(session: requests.Session) -> list[dict]:
    resp = session.get(PROCEDURES_URL, timeout=30)
    resp.raise_for_status()
    data = extract_gviz_json(resp.text)
    table = data["table"]
    headers = [c.get("label", "") for c in table.get("cols", [])]
    combined_idx = next((i for i, h in enumerate(headers) if h == "משולב"), -1)

    items = []
    for row in table.get("rows", []):
        cells = row.get("c") or []
        if combined_idx < 0 or combined_idx >= len(cells) or not cells[combined_idx]:
            continue
        combined = str(cells[combined_idx].get("v") or "").strip()
        if not combined:
            continue

        fields = {}
        for i in range(3, min(13, len(cells), len(headers))):
            key = headers[i].strip()
            cell = cells[i]
            if key and cell:
                val = str(cell.get("f") or cell.get("v") or "").strip()
                if val and val.lower() != "null":
                    fields[key] = val

        pdf_url = None
        if len(cells) > 13 and cells[13]:
            raw_url = str(cells[13].get("f") or cells[13].get("v") or "")
            pdf_url = normalize_url(raw_url)
        if not pdf_url:
            for k, v in fields.items():
                if "קישור" in k:
                    pdf_url = normalize_url(v)
                    if pdf_url:
                        break

        items.append({"combinedTitle": combined, "fields": fields, "pdfUrl": pdf_url})
    return items


def load_previous_index() -> dict[str, dict]:
    if not os.path.exists(INDEX_GZ_PATH):
        return {}
    try:
        with gzip.open(INDEX_GZ_PATH, "rt", encoding="utf-8") as f:
            prev = json.load(f)
        return {
            doc["combinedTitle"]: doc
            for doc in prev.get("procedures", [])
            if isinstance(doc, dict) and doc.get("combinedTitle")
        }
    except Exception:
        return {}


def fingerprint(item: dict) -> str:
    payload = json.dumps(
        {"pdfUrl": item.get("pdfUrl"), "fields": item.get("fields", {})},
        ensure_ascii=False,
        sort_keys=True,
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()[:16]


def is_pdf_bytes(content: bytes) -> bool:
    return content[:5] == b"%PDF-" or b"%PDF-" in content[:64]


def is_docx_bytes(content: bytes) -> bool:
    if not content.startswith(b"PK\x03\x04"):
        return False
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as zf:
            return "word/document.xml" in zf.namelist()
    except Exception:
        return False


def download_document_bytes(session: requests.Session, url: str) -> tuple[str, bytes] | None:
    resp = session.get(url, timeout=30, allow_redirects=True)
    resp.raise_for_status()
    content = resp.content
    if is_pdf_bytes(content):
        return ("pdf", content)
    if is_docx_bytes(content):
        return ("docx", content)

    # Fallback: if gov.il returned an HTML page linking to a PDF or DOCX
    html = resp.text
    matches = re.findall(
        r'https?://[^"\'\s<>]+\.(?:pdf|docx)(?:\?[^"\'\s<>]*)?', html, re.IGNORECASE
    )
    if not matches:
        rel = re.findall(
            r'href=["\']([^"\']+\.(?:pdf|docx)(?:\?[^"\']*)?)["\']', html, re.IGNORECASE
        )
        matches = [urljoin(resp.url, m) for m in rel]
    for candidate in matches[:3]:
        r2 = session.get(candidate, timeout=30, allow_redirects=True)
        if not r2.ok:
            continue
        if is_pdf_bytes(r2.content):
            return ("pdf", r2.content)
        if is_docx_bytes(r2.content):
            return ("docx", r2.content)
    return None


def extract_pages_from_pdf(pdf_bytes: bytes) -> list[dict]:
    pages = []
    total_chars = 0
    with fitz.open(stream=pdf_bytes, filetype="pdf") as doc:
        for idx, page in enumerate(doc, start=1):
            text = page.get_text("text") or ""
            text = re.sub(r"[ \t]+", " ", text)
            text = re.sub(r"\n{3,}", "\n\n", text).strip()
            if not text:
                continue
            remaining = MAX_CHARS_PER_DOC - total_chars
            if remaining <= 0:
                break
            if len(text) > remaining:
                text = text[:remaining]
            pages.append({"p": idx, "t": text})
            total_chars += len(text)
    return pages


def _extract_paragraph_text(p_elem: ET.Element) -> str:
    parts = []
    for elem in p_elem.iter():
        if elem.tag == f"{W_NS}t" and elem.text:
            parts.append(elem.text)
        elif elem.tag == f"{W_NS}tab":
            parts.append(" ")
        elif elem.tag == f"{W_NS}br":
            parts.append("\n")
    return re.sub(r"[ \t]+", " ", "".join(parts)).strip()


def extract_pages_from_docx(docx_bytes: bytes) -> list[dict]:
    lines = []
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    body = root.find(f"{W_NS}body")
    if body is None:
        return []

    for child in body:
        if child.tag == f"{W_NS}p":
            txt = _extract_paragraph_text(child)
            if txt:
                lines.append(txt)
        elif child.tag == f"{W_NS}tbl":
            for tr in child.findall(f"{W_NS}tr"):
                row_cells = []
                for tc in tr.findall(f"{W_NS}tc"):
                    cell_parts = [
                        _extract_paragraph_text(p)
                        for p in tc.findall(f"{W_NS}p")
                    ]
                    cell_text = " ".join(c for c in cell_parts if c).strip()
                    if cell_text:
                        row_cells.append(cell_text)
                if row_cells:
                    lines.append(" | ".join(row_cells))

    full_text = "\n".join(lines).strip()
    if not full_text:
        return []
    full_text = full_text[:MAX_CHARS_PER_DOC]

    # Split into clean virtual pages so the Android app handles DOCX identically to PDF
    pages = []
    chunk = []
    chunk_len = 0
    page_num = 1
    for line in full_text.split("\n"):
        if chunk and chunk_len + len(line) + 1 > DOCX_VIRTUAL_PAGE_CHARS:
            pages.append({"p": page_num, "t": "\n".join(chunk)})
            page_num += 1
            chunk = [line]
            chunk_len = len(line)
        else:
            chunk.append(line)
            chunk_len += len(line) + 1
    if chunk:
        pages.append({"p": page_num, "t": "\n".join(chunk)})
    return pages


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    session = create_session()
    procedures = fetch_sheet_procedures(session)
    previous = load_previous_index()

    output_docs = []
    reused = 0
    extracted = 0
    failed = []

    for item in procedures:
        title = item["combinedTitle"]
        pdf_url = item["pdfUrl"]
        fp = fingerprint(item)

        prev_doc = previous.get(title)
        if prev_doc and prev_doc.get("fp") == fp and prev_doc.get("pages"):
            output_docs.append(prev_doc)
            reused += 1
            continue

        pages = []
        status = "no_url"
        if pdf_url:
            try:
                downloaded = download_document_bytes(session, pdf_url)
                if downloaded:
                    doc_type, doc_bytes = downloaded
                    if doc_type == "pdf":
                        pages = extract_pages_from_pdf(doc_bytes)
                    else:
                        pages = extract_pages_from_docx(doc_bytes)
                    status = f"ok_{doc_type}" if pages else "scanned_or_empty"
                    if pages:
                        extracted += 1
                else:
                    status = "unsupported_file"
                    failed.append({"title": title, "url": pdf_url, "reason": status})
            except Exception as e:
                status = f"error: {type(e).__name__}"
                failed.append({"title": title, "url": pdf_url, "reason": str(e)[:120]})
            time.sleep(0.35)

        output_docs.append(
            {
                "combinedTitle": title,
                "fields": item["fields"],
                "pdfUrl": pdf_url,
                "fp": fp,
                "status": status,
                "pages": pages,
            }
        )

    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    index_payload = {
        "schemaVersion": 1,
        "updatedAt": now_iso,
        "count": len(output_docs),
        "procedures": output_docs,
    }

    raw_bytes = json.dumps(index_payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    with gzip.open(INDEX_GZ_PATH, "wb", compresslevel=9) as gz:
        gz.write(raw_bytes)

    with open(INDEX_GZ_PATH, "rb") as f:
        gz_sha256 = hashlib.sha256(f.read()).hexdigest()

    meta = {
        "schemaVersion": 1,
        "updatedAt": now_iso,
        "totalProcedures": len(output_docs),
        "withText": sum(1 for d in output_docs if d.get("pages")),
        "reusedFromPrev": reused,
        "newlyExtracted": extracted,
        "failedCount": len(failed),
        "gzipBytes": os.path.getsize(INDEX_GZ_PATH),
        "sha256": gz_sha256,
        "failedSample": failed[:15],
    }
    with open(META_PATH, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    print(json.dumps(meta, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
