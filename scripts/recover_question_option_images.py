import csv
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
NS = {"w": W_NS, "a": A_NS, "r": R_NS, "v": V_NS}
OPT_LETTERS = ["a", "b", "c", "d", "e"]


def rels_map(zf: zipfile.ZipFile) -> dict[str, str]:
    rels = {}
    root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
    for rel in root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            rels[rid] = target.replace("\\", "/")
    return rels


def paragraph_text_tokens(p: ET.Element) -> list[str]:
    return [t.text.strip() for t in p.findall(".//w:t", NS) if t.text and t.text.strip()]


def paragraph_image_rids(p: ET.Element) -> list[str]:
    rids = []
    for node in p.iter():
        if node.tag == f"{{{V_NS}}}imagedata":
            rid = node.attrib.get(f"{{{R_NS}}}id")
            if rid:
                rids.append(rid)
        elif node.tag == f"{{{A_NS}}}blip":
            rid = node.attrib.get(f"{{{R_NS}}}embed")
            if rid:
                rids.append(rid)
    return rids


def qnum_marker(tokens: list[str]):
    if not tokens:
        return None
    t = tokens[0].replace("\xa0", " ").strip()
    m = re.match(r"^(\d+)\.$", t)
    if m:
        return int(m.group(1))
    return None


def opt_marker(tokens: list[str]):
    if not tokens:
        return None
    t = tokens[0].replace("\xa0", " ").strip().lower()
    m = re.match(r"^([a-e])\.$", t)
    if m:
        return m.group(1)
    return None


def ext_of(target: str) -> str:
    e = Path(target).suffix.lower()
    if e in {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"}:
        return e
    return ".png"


def recover_images_for_chapter(root: Path, ch: int):
    tb = root / "TESTBANK"
    docx = next(tb.glob(f"CHAPTER_{ch}_*.docx"), None)
    csv_path = root / f"chapter{ch}_questions.csv"
    if not docx or not csv_path.exists():
        return 0

    with zipfile.ZipFile(docx) as zf:
        relmap = rels_map(zf)
        xml_root = ET.fromstring(zf.read("word/document.xml"))
        paras = xml_root.findall(".//w:p", NS)

        # locate Answer Key paragraph index
        answer_key_idx = None
        for i, p in enumerate(paras):
            txt = " ".join(paragraph_text_tokens(p)).strip().lower()
            if txt == "answer key":
                answer_key_idx = i
                break
        if answer_key_idx is None:
            return 0

        stem_images = {}
        opt_images = {}
        current_q = None
        current_opt = None
        expected_q = 1

        for p in paras[:answer_key_idx]:
            toks = paragraph_text_tokens(p)
            qn = qnum_marker(toks)
            om = opt_marker(toks)
            if qn is not None and qn == expected_q:
                current_q = qn
                current_opt = None
                expected_q += 1
            elif om is not None and current_q is not None:
                current_opt = om

            if current_q is None:
                continue
            rids = paragraph_image_rids(p)
            if not rids:
                continue

            if current_opt is None:
                stem_images.setdefault(current_q, []).extend(rids)
            else:
                opt_images.setdefault(current_q, {}).setdefault(current_opt, []).extend(rids)

        with csv_path.open(newline="", encoding="utf-8") as f:
            rows = list(csv.DictReader(f))

        img_dir = root / "static" / "images"
        img_dir.mkdir(parents=True, exist_ok=True)
        changed = 0

        for r in rows:
            qid = int(r.get("Question ID", "0") or 0)
            if qid <= 0:
                continue

            # Stem image -> CSV Image column
            if not (r.get("Image") or "").strip():
                rids = stem_images.get(qid, [])
                for idx, rid in enumerate(rids, start=1):
                    target = relmap.get(rid)
                    if not target:
                        continue
                    data = zf.read(f"word/{target}")
                    out_name = f"tb_question_ch{ch}_q{qid}_stem_{idx}{ext_of(target)}"
                    out_path = img_dir / out_name
                    out_path.write_bytes(data)
                    r["Image"] = f"/static/images/{out_name}"
                    changed += 1
                    break

            # Option images -> append path note to option text
            omap = opt_images.get(qid, {})
            for li, letter in enumerate(OPT_LETTERS, start=1):
                key = f"Option {li}"
                rids = omap.get(letter, [])
                if not rids:
                    continue
                existing = r.get(key, "") or ""
                if "/static/images/" in existing:
                    continue
                added = []
                for idx, rid in enumerate(rids, start=1):
                    target = relmap.get(rid)
                    if not target:
                        continue
                    data = zf.read(f"word/{target}")
                    out_name = f"tb_question_ch{ch}_q{qid}_opt_{letter}_{idx}{ext_of(target)}"
                    out_path = img_dir / out_name
                    out_path.write_bytes(data)
                    added.append(f"/static/images/{out_name}")
                if added:
                    suffix = " ".join(f"[Image: {p}]" for p in added)
                    r[key] = (existing + " " + suffix).strip()
                    changed += 1

        if changed:
            fieldnames = [
                "Question ID",
                "Question Text",
                "Question Type",
                "Option 1",
                "Option 2",
                "Option 3",
                "Option 4",
                "Option 5",
                "Correct Answer",
                "Image",
            ]
            with csv_path.open("w", newline="", encoding="utf-8") as f:
                w = csv.DictWriter(f, fieldnames=fieldnames)
                w.writeheader()
                w.writerows(rows)

        return changed


if __name__ == "__main__":
    root = Path(__file__).resolve().parents[1]
    total = 0
    for ch in range(1, 24):
        c = recover_images_for_chapter(root, ch)
        if c:
            print(f"Chapter {ch}: updated {c} fields")
        total += c
    print(f"Total fields updated: {total}")
