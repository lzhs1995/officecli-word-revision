#!/usr/bin/env python3
r"""
Academic Clean DOCX/PDF & Code-to-Prose Delivery Gate Validator v2.1.
Closes CODEX_P5_V2_REVERIFY_AUDIT.md A4, P5 Phase 2 Blind Audit B7, V2-R1-A4, and D9 Code-to-Prose Gate:
  1. Scans word/document.xml AND all word/header*.xml and word/footer*.xml for CJK-adjacent engineering jargon
     ('Step 1模型', 'Batch 3'), AI translationese/pompous blacklist ('和谐化', '去同住化', '全维', '飙升', '锐减', etc.),
     en-dash '–', file://, and local /Users/... paths.
  2. Scans all word/_rels/*.rels for external file:// relationships.
  3. Inspects table borders (pure-black '000000'/'auto' only) AND table column widths (w:gridCol / w:tcW > 0,
     rejecting negative/zero widths like -816 dxa).
  4. Verifies embedded images IN EXACT DOCUMENT APPEARANCE ORDER against unique source PNG SHA256s.
  5. --checklist <json> enforces Code-to-Prose alignment (verifying code_locator, required disclosures, and
     absence of forbidden hallucinated misstatements).
  6. --check-pdf-sync requires an EMPTY output directory (refusing stale pre-existing PDFs) and validates
     freshly exported PDFs via both `pdfinfo` (rc==0, pages >= 1) and `pdftotext` (non-empty text).
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

BANNED_PATTERNS = [
    ("step_jargon", re.compile(r"Step\s*-?\s*[13](?![0-9])", re.IGNORECASE)),
    ("batch_jargon", re.compile(r"Batch\s*-?\s*[0-9]+", re.IGNORECASE)),
    ("ai_jargon_hexiehua", re.compile(r"和谐化")),
    ("ai_jargon_qutongzhuhua", re.compile(r"去同住化")),
    ("ai_jargon_quanwei", re.compile(r"全维")),
    ("ai_jargon_zhengjiaozhou", re.compile(r"正交轴")),
    ("ai_jargon_biaosheng", re.compile(r"飙升")),
    ("ai_jargon_mengzeng", re.compile(r"猛增")),
    ("ai_jargon_ruijian", re.compile(r"锐减")),
    ("ai_jargon_zhoujiang", re.compile(r"骤降")),
    ("third_person_self_cite", re.compile(r"(?:作者本人|笔者本人)博士论文")),
    ("en_dash", re.compile(r"–")),
    ("file_uri_leak", re.compile(r"file://", re.IGNORECASE)),
    ("local_abs_path", re.compile(r"/Users/[A-Za-z0-9._-]+/")),
]

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}

ALLOWED_BORDER_COLORS = {"000000", "auto", ""}


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    return sha256_bytes(path.read_bytes())


def evaluate_code_to_prose_checklist(full_text: str, checklist_path: Path) -> dict:
    doc = json.loads(checklist_path.read_text(encoding="utf-8"))
    if doc.get("schema") != "code-to-prose-checklist/v1":
        return {"pass": False, "violations": [f"Unsupported checklist schema: {doc.get('schema')}"]}
    checks = doc.get("checks")
    if not isinstance(checks, list) or not checks:
        return {"pass": False, "violations": ["Checklist 'checks' array must be non-empty"]}
    violations = []
    for idx, item in enumerate(checks, 1):
        cid = item.get("id") or f"check_{idx}"
        loc = (item.get("code_locator") or "").strip()
        if not loc:
            violations.append(f"[{cid}] Missing code_locator")
        req_any = item.get("required_phrases_any") or []
        if req_any and not any(ph in full_text for ph in req_any):
            violations.append(f"[{cid}] Missing required disclosure (need any of {req_any}; truth: {item.get('code_truth')})")
        for bad in (item.get("forbidden_phrases") or []):
            if bad and bad in full_text:
                violations.append(f"[{cid}] Forbidden misstatement found in prose: '{bad}' (code: {loc})")
    return {"pass": len(violations) == 0, "checked_items": len(checks), "violations": violations}


def inspect_docx(docx_path: Path, expected_pngs: list[Path] | None = None,
                 checklist_path: Path | None = None) -> dict:
    errors = []
    text_hits = []
    rel_leaks = []
    border_violations = []
    width_violations = []
    ordered_images = []
    all_body_texts = []

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = zf.namelist()
        doc_xml = zf.read("word/document.xml")
        rels_xml = zf.read("word/_rels/document.xml.rels")

        rels = {}
        rels_root = ET.fromstring(rels_xml)
        for rel in rels_root.findall("pr:Relationship", NS):
            rels[rel.attrib["Id"]] = rel.attrib["Target"]

        for rel_member in sorted(m for m in names if m.endswith(".rels")):
            rr = ET.fromstring(zf.read(rel_member))
            for rel in rr.findall("pr:Relationship", NS):
                tgt = rel.attrib.get("Target", "")
                if "file://" in tgt.lower():
                    rel_leaks.append({"part": rel_member, "id": rel.attrib.get("Id"), "target": tgt})

        xml_parts = ["word/document.xml"] + sorted(
            m for m in names if re.match(r"^word/(header|footer)[0-9]*\.xml$", m)
        )
        for part in xml_parts:
            p_root = ET.fromstring(zf.read(part))
            for p_idx, p in enumerate(p_root.findall(".//w:p", NS), 1):
                text = "".join(t.text or "" for t in p.findall(".//w:t", NS))
                if not text:
                    continue
                if part == "word/document.xml":
                    all_body_texts.append(text)
                for rule_name, pat in BANNED_PATTERNS:
                    for m in pat.finditer(text):
                        text_hits.append({
                            "part": part,
                            "paragraph_index": p_idx,
                            "rule": rule_name,
                            "match": m.group(0),
                            "snippet": text[max(0, m.start() - 12): min(len(text), m.end() + 12)],
                        })

        root = ET.fromstring(doc_xml)

        w_val = f"{{{NS['w']}}}val"
        w_color = f"{{{NS['w']}}}color"
        w_w = f"{{{NS['w']}}}w"
        for tbl_idx, tbl in enumerate(root.findall(".//w:tbl", NS), 1):
            for btag in ("top", "bottom", "left", "right", "insideH", "insideV"):
                for elem in tbl.findall(f".//w:tblBorders/w:{btag}", NS) + tbl.findall(f".//w:tcBorders/w:{btag}", NS):
                    bval = (elem.attrib.get(w_val) or "").lower()
                    if bval in ("none", "nil", ""):
                        continue
                    col = (elem.attrib.get(w_color) or "").lower()
                    if col not in ALLOWED_BORDER_COLORS:
                        border_violations.append({
                            "table_index": tbl_idx,
                            "edge": btag,
                            "val": bval,
                            "color": col,
                        })
            for gc_idx, gc in enumerate(tbl.findall("./w:tblGrid/w:gridCol", NS), 1):
                raw_w = gc.attrib.get(w_w)
                if raw_w is not None:
                    try:
                        if int(raw_w) <= 0:
                            width_violations.append({"table_index": tbl_idx, "kind": "gridCol", "col": gc_idx, "w": int(raw_w)})
                    except ValueError:
                        width_violations.append({"table_index": tbl_idx, "kind": "gridCol", "col": gc_idx, "w": raw_w})
            for tc_idx, tcW in enumerate(tbl.findall(".//w:tcPr/w:tcW", NS), 1):
                raw_w = tcW.attrib.get(w_w)
                if raw_w is not None:
                    try:
                        if int(raw_w) <= 0:
                            width_violations.append({"table_index": tbl_idx, "kind": "tcW", "cell": tc_idx, "w": int(raw_w)})
                    except ValueError:
                        width_violations.append({"table_index": tbl_idx, "kind": "tcW", "cell": tc_idx, "w": raw_w})

        embed_attr = f"{{{NS['r']}}}embed"
        for blip in root.findall(".//a:blip", NS):
            rid = blip.attrib.get(embed_attr)
            if not rid:
                continue
            target = rels.get(rid, "")
            zip_member = "word/" + target.lstrip("/") if not target.startswith("word/") else target
            if zip_member in names:
                img_sha = sha256_bytes(zf.read(zip_member))
            else:
                img_sha = None
                errors.append(f"Missing zip member for {rid}: {zip_member}")
            ordered_images.append({"rId": rid, "target": target, "sha256": img_sha})

    shas = [x["sha256"] for x in ordered_images if x["sha256"]]
    if len(shas) != len(set(shas)):
        errors.append(f"Duplicate embedded image SHA256 detected in document order: count={len(shas)}, unique={len(set(shas))}")

    if expected_pngs is not None:
        exp_shas = [sha256_file(p) for p in expected_pngs]
        if len(ordered_images) != len(exp_shas):
            errors.append(f"Image count mismatch: docx={len(ordered_images)} expected={len(exp_shas)}")
        else:
            for idx, (got, exp_sha, exp_p) in enumerate(zip(ordered_images, exp_shas, expected_pngs), 1):
                if got["sha256"] != exp_sha:
                    errors.append(f"Image #{idx} order/SHA mismatch: docx={got['sha256']} expected({exp_p.name})={exp_sha}")

    if text_hits:
        errors.append(f"Banned text/jargon hits: {len(text_hits)}")
    if rel_leaks:
        errors.append(f"External file:// relationship leaks: {len(rel_leaks)}")
    if border_violations:
        errors.append(f"Non-black table border violations: {len(border_violations)}")
    if width_violations:
        errors.append(f"Non-positive table column widths detected: {len(width_violations)}")

    result = {
        "docx": str(docx_path),
        "docx_sha256": sha256_file(docx_path),
        "pass": len(errors) == 0,
        "errors": errors,
        "text_hits": text_hits,
        "rel_leaks": rel_leaks,
        "border_violations": border_violations,
        "width_violations": width_violations,
        "ordered_images": ordered_images,
    }

    if checklist_path is not None:
        cl_res = evaluate_code_to_prose_checklist("\n".join(all_body_texts), checklist_path)
        result["code_to_prose"] = cl_res
        if not cl_res["pass"]:
            result["pass"] = False
            result["errors"].append(f"Code-to-prose checklist violations: {len(cl_res['violations'])}")

    return result


def verify_exported_pdf(pdf_path: Path) -> dict:
    if not pdf_path.exists():
        return {"pass": False, "reason": "PDF_MISSING", "pages": 0, "text_chars": 0}
    raw = pdf_path.read_bytes()
    if len(raw) < 100 or not raw.startswith(b"%PDF"):
        return {"pass": False, "reason": "PDF_HEADER_OR_SIZE_INVALID", "bytes": len(raw), "pages": 0, "text_chars": 0}

    if shutil.which("pdfinfo") and shutil.which("pdftotext"):
        pinfo = subprocess.run(["pdfinfo", str(pdf_path)], capture_output=True, text=True)
        if pinfo.returncode != 0:
            return {"pass": False, "reason": f"PDFINFO_FAILED_RC_{pinfo.returncode}", "bytes": len(raw),
                    "pdfinfo_rc": pinfo.returncode, "stderr": pinfo.stderr.strip()}
        m_pages = re.search(r"^Pages:\s+([0-9]+)", pinfo.stdout, re.MULTILINE)
        pages = int(m_pages.group(1)) if m_pages else 0
        if pages < 1:
            return {"pass": False, "reason": "PDF_ZERO_PAGES", "bytes": len(raw), "pdfinfo_rc": pinfo.returncode, "pages": pages}

        ptxt = subprocess.run(["pdftotext", str(pdf_path), "-"], capture_output=True, text=True)
        stripped = re.sub(r"\s+", "", ptxt.stdout)
        if ptxt.returncode != 0 or len(stripped) == 0:
            return {"pass": False, "reason": "PDFTOTEXT_EMPTY_OR_FAILED", "bytes": len(raw),
                    "pdfinfo_rc": pinfo.returncode, "pages": pages, "text_rc": ptxt.returncode, "text_chars": len(stripped)}
        backend = "poppler"
    else:
        try:
            import pdfplumber
        except ImportError:
            return {"pass": False, "reason": "PDFINFO_FAILED_NO_BACKEND", "bytes": len(raw), "pages": 0, "text_chars": 0}
        try:
            with pdfplumber.open(pdf_path) as pdf:
                pages = len(pdf.pages)
                if pages < 1:
                    return {"pass": False, "reason": "PDF_ZERO_PAGES", "bytes": len(raw), "pages": pages}
                extracted = "".join((page.extract_text() or "") for page in pdf.pages)
        except Exception as exc:
            return {"pass": False, "reason": f"PDFINFO_FAILED_PDFPLUMBER:{type(exc).__name__}", "bytes": len(raw),
                    "stderr": str(exc)}
        stripped = re.sub(r"\s+", "", extracted)
        if len(stripped) == 0:
            return {"pass": False, "reason": "PDFTOTEXT_EMPTY_OR_FAILED", "bytes": len(raw),
                    "pages": pages, "text_chars": 0}
        backend = "pdfplumber"

    return {
        "pass": True,
        "reason": "OK",
        "backend": backend,
        "bytes": len(raw),
        "pdf_sha256": sha256_bytes(raw),
        "pdfinfo_rc": 0,
        "pages": pages,
        "text_chars": len(stripped),
        "stripped_text_sha256": sha256_bytes(stripped.encode("utf-8")),
    }


def run_pdf_sync(docx_path: Path, out_dir: Path,
                 soffice_bin: str = "/Applications/LibreOffice.app/Contents/MacOS/soffice") -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / (docx_path.stem + ".pdf")
    if pdf_path.exists():
        return {
            "pass": False,
            "reason": "STALE_TARGET_PDF_EXISTS",
            "pdf_path": str(pdf_path),
            "note": "Refusing pre-existing target PDF; pass a clean empty output directory.",
        }
    with tempfile.TemporaryDirectory(prefix="lo_prof_") as lo_prof:
        env = dict(os.environ)
        env["HOME"] = lo_prof
        proc = subprocess.run(
            [soffice_bin, f"-env:UserInstallation=file://{lo_prof}", "--headless", "--convert-to", "pdf",
             "--outdir", str(out_dir), str(docx_path)],
            capture_output=True, text=True, env=env,
        )
    if proc.returncode != 0:
        return {
            "pass": False,
            "reason": f"SOFFICE_NONZERO_RC_{proc.returncode}",
            "returncode": proc.returncode,
            "pdf_path": str(pdf_path),
            "stderr": proc.stderr.strip(),
        }
    chk = verify_exported_pdf(pdf_path)
    chk["returncode"] = proc.returncode
    chk["pdf_path"] = str(pdf_path)
    return chk


def _make_minimal_docx(path: Path, paragraphs: list[str], images: list[tuple[str, bytes]],
                       header_text: str | None = None,
                       extra_rel_target: str | None = None,
                       table_top_color: str | None = None,
                       grid_col_w: int = 4000) -> None:
    rels_entries = []
    media_files = {}
    drawing_xml = []
    for i, (name, raw_bytes) in enumerate(images, 1):
        rid = f"rId{i}"
        rels_entries.append(
            f'<Relationship Id="{rid}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            f'Target="media/{name}"/>'
        )
        media_files[f"word/media/{name}"] = raw_bytes
        drawing_xml.append(
            f'<w:p><w:r><w:drawing><a:blip xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}" r:embed="{rid}"/></w:drawing></w:r></w:p>'
        )
    if extra_rel_target:
        rels_entries.append(
            f'<Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            f'Target="{extra_rel_target}" TargetMode="External"/>'
        )
    tbl_xml = ""
    if table_top_color is not None or grid_col_w <= 0:
        tcol = table_top_color or "000000"
        tbl_xml = (
            f'<w:tbl><w:tblPr><w:tblBorders>'
            f'<w:top w:val="single" w:sz="12" w:color="{tcol}"/>'
            f'<w:bottom w:val="single" w:sz="12" w:color="000000"/>'
            f'</w:tblBorders></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="{grid_col_w}"/></w:tblGrid>'
            f'<w:tr><w:tc><w:tcPr><w:tcW w:w="{grid_col_w}" w:type="dxa"/></w:tcPr>'
            f'<w:p><w:r><w:t>表头</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
        )
    para_xml = [f"<w:p><w:r><w:t>{p}</w:t></w:r></w:p>" for p in paragraphs]
    doc_xml = (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:document xmlns:w="{NS["w"]}" xmlns:r="{NS["r"]}">'
        f'<w:body>{"".join(para_xml)}{tbl_xml}{"".join(drawing_xml)}</w:body></w:document>'
    )
    rels_xml = (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<Relationships xmlns="{NS["pr"]}">{"".join(rels_entries)}</Relationships>'
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
        zf.writestr("word/_rels/document.xml.rels", rels_xml.encode("utf-8"))
        if header_text is not None:
            hdr_xml = (
                f'<?xml version="1.0" encoding="UTF-8"?>'
                f'<w:hdr xmlns:w="{NS["w"]}"><w:p><w:r><w:t>{header_text}</w:t></w:r></w:p></w:hdr>'
            )
            zf.writestr("word/header1.xml", hdr_xml.encode("utf-8"))
        for mpath, raw_bytes in media_files.items():
            zf.writestr(mpath, raw_bytes)


def run_self_test() -> int:
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        p1, p2 = tmp / "fig1.png", tmp / "fig2.png"
        p1.write_bytes(b"PNG_SYNTH_1")
        p2.write_bytes(b"PNG_SYNTH_2")

        good = tmp / "good.docx"
        _make_minimal_docx(good, ["本研究采用三步潜转变模型估计代际关系演变，按接触机会优先选取最多10个子女槽。"],
                           [("f1.png", p1.read_bytes()), ("f2.png", p2.read_bytes())],
                           header_text="跨库实证报告", table_top_color="000000")
        assert inspect_docx(good, [p1, p2])["pass"]

        bad_jargon = tmp / "bad_jargon.docx"
        _make_minimal_docx(bad_jargon, ["本文首先估计Step 1模型。"], [("f1.png", p1.read_bytes()), ("f2.png", p2.read_bytes())])
        assert not inspect_docx(bad_jargon, [p1, p2])["pass"]

        bad_dup = tmp / "bad_dup.docx"
        _make_minimal_docx(bad_dup, ["正常段落。"], [("f1.png", p1.read_bytes()), ("f2.png", p1.read_bytes())])
        assert not inspect_docx(bad_dup, [p1, p2])["pass"]

        bad_order = tmp / "bad_order.docx"
        _make_minimal_docx(bad_order, ["正常段落。"], [("f2.png", p2.read_bytes()), ("f1.png", p1.read_bytes())])
        assert not inspect_docx(bad_order, [p1, p2])["pass"]

        bad_hdr = tmp / "bad_hdr.docx"
        _make_minimal_docx(bad_hdr, ["正常段落。"], [("f1.png", p1.read_bytes()), ("f2.png", p2.read_bytes())], header_text="Step 1模型附录")
        r_hdr = inspect_docx(bad_hdr, [p1, p2])
        assert not r_hdr["pass"] and any(h["part"] == "word/header1.xml" for h in r_hdr["text_hits"])

        bad_tbl = tmp / "bad_tbl.docx"
        _make_minimal_docx(bad_tbl, ["正常段落。"], [("f1.png", p1.read_bytes()), ("f2.png", p2.read_bytes())], table_top_color="FF0000")
        r_tbl = inspect_docx(bad_tbl, [p1, p2])
        assert not r_tbl["pass"] and len(r_tbl["border_violations"]) == 1

        bad_rel = tmp / "bad_rel.docx"
        _make_minimal_docx(bad_rel, ["正常段落。"], [("f1.png", p1.read_bytes()), ("f2.png", p2.read_bytes())], extra_rel_target="file:///Users/example/a.png")
        r_rel = inspect_docx(bad_rel, [p1, p2])
        assert not r_rel["pass"] and len(r_rel["rel_leaks"]) == 1

        stale_dir = tmp / "stale_pdf_dir"
        stale_dir.mkdir()
        (stale_dir / "good.pdf").write_bytes(b"%PDF-1.4\n" + b" " * 1020)
        r_stale = run_pdf_sync(good, stale_dir, soffice_bin="/usr/bin/true")
        assert not r_stale["pass"] and r_stale["reason"] == "STALE_TARGET_PDF_EXISTS"

        stub_pdf = tmp / "stub.pdf"
        stub_pdf.write_bytes(b"%PDF-1.4\n" + b" " * 1019)
        r_stub = verify_exported_pdf(stub_pdf)
        assert not r_stub["pass"] and r_stub["reason"].startswith("PDFINFO_FAILED")

        # 10. Negative table column width (-816 dxa) caught
        bad_negw = tmp / "bad_negw.docx"
        _make_minimal_docx(bad_negw, ["正常段落。"], [("f1.png", p1.read_bytes()), ("f2.png", p2.read_bytes())], grid_col_w=-816)
        r_negw = inspect_docx(bad_negw, [p1, p2])
        assert not r_negw["pass"] and len(r_negw["width_violations"]) >= 1

        # 11. Code-to-prose checklist positive & negative
        cl = tmp / "checklist.json"
        cl.write_text(json.dumps({
            "schema": "code-to-prose-checklist/v1",
            "checks": [{
                "id": "slot_rule",
                "code_locator": "01_build.R:L94",
                "code_truth": "10 slots, contact priority",
                "required_phrases_any": ["接触机会"],
                "forbidden_phrases": ["最多5名子女", "情感最亲密优先"]
            }]
        }, ensure_ascii=False), encoding="utf-8")
        assert inspect_docx(good, [p1, p2], checklist_path=cl)["pass"]
        bad_prose = tmp / "bad_prose.docx"
        _make_minimal_docx(bad_prose, ["本研究按情感最亲密优先选取最多5名子女。"], [("f1.png", p1.read_bytes()), ("f2.png", p2.read_bytes())])
        r_prose = inspect_docx(bad_prose, [p1, p2], checklist_path=cl)
        assert not r_prose["pass"] and not r_prose["code_to_prose"]["pass"]

        print(json.dumps({
            "self_test": "PASS",
            "cases_verified": 11,
            "counterexamples_caught": [
                "Step 1模型_body", "duplicate_image", "swapped_image_order",
                "header_jargon", "red_table_top_border", "relationship_file_uri",
                "stale_preexisting_pdf", "truncated_1028b_pdf_stub",
                "negative_column_width_minus_816_dxa", "code_to_prose_misstatement"
            ]
        }, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx", type=Path)
    ap.add_argument("--expected-pngs", nargs="*", type=Path)
    ap.add_argument("--checklist", type=Path, help="Optional code-to-prose checklist JSON")
    ap.add_argument("--check-pdf-sync", type=Path, help="Empty output directory for fresh soffice .docx -> .pdf export & pdfinfo/pdftotext check")
    ap.add_argument("--self-test", action="store_true")
    args = ap.parse_args()

    if args.self_test:
        return run_self_test()
    if not args.docx:
        ap.error("--docx is required unless --self-test is set")

    res = inspect_docx(args.docx, args.expected_pngs, checklist_path=args.checklist)
    if args.check_pdf_sync:
        pdf_res = run_pdf_sync(args.docx, args.check_pdf_sync)
        res["pdf_sync"] = pdf_res
        if not pdf_res["pass"]:
            res["pass"] = False
            res["errors"].append(f"PDF sync failed: {pdf_res.get('reason')}")

    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["pass"] else 2


if __name__ == "__main__":
    sys.exit(main())
