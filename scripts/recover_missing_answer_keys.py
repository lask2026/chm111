import csv
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
PKG_NS = {
    "w": W_NS,
    "a": A_NS,
    "r": R_NS,
    "v": V_NS,
}


def qnum_from_text(s: str):
    if not s:
        return None
    m = re.match(r"^\s*(\d+)\.\s*$", s.replace("\xa0", " ").strip())
    if m:
        return int(m.group(1))
    return None


def rels_map(zf: zipfile.ZipFile) -> dict[str, str]:
    rels = {}
    root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
    for rel in root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            rels[rid] = target.replace("\\", "/")
    return rels


def paragraph_segments(p: ET.Element):
    segs = []
    for node in p.iter():
        tag = node.tag
        if tag == f"{{{W_NS}}}t":
            txt = (node.text or "").strip()
            if txt:
                segs.append(("text", txt))
        elif tag == f"{{{V_NS}}}imagedata":
            rid = node.attrib.get(f"{{{R_NS}}}id")
            if rid:
                segs.append(("img", rid))
        elif tag == f"{{{A_NS}}}blip":
            rid = node.attrib.get(f"{{{R_NS}}}embed")
            if rid:
                segs.append(("img", rid))
    return segs


def parse_answer_key_segments(docx_path: Path) -> dict[int, list[tuple[str, str]]]:
    with zipfile.ZipFile(docx_path) as zf:
        xml = zf.read("word/document.xml")
    root = ET.fromstring(xml)
    paras = root.findall(".//w:p", PKG_NS)

    start = -1
    for i, p in enumerate(paras):
        text = " ".join(t.text.strip() for t in p.findall(".//w:t", PKG_NS) if t.text and t.text.strip())
        if text.lower() == "answer key":
            start = i
            break
    if start == -1:
        return {}

    answers: dict[int, list[tuple[str, str]]] = {}
    current_q = None
    for p in paras[start + 1 :]:
        segs = paragraph_segments(p)
        if not segs:
            continue

        text_only = [v for k, v in segs if k == "text"]
        first_q = qnum_from_text(text_only[0] if text_only else "")

        if first_q is not None:
            current_q = first_q
            if current_q not in answers:
                answers[current_q] = []
            # add non-qnum content from same paragraph
            dropped = False
            for kind, val in segs:
                if not dropped and kind == "text" and qnum_from_text(val) is not None:
                    dropped = True
                    continue
                answers[current_q].append((kind, val))
        elif current_q is not None:
            answers[current_q].extend(segs)
    return answers


def clean_text(parts: list[str]) -> str:
    s = " ".join(parts)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def ext_from_target(target: str) -> str:
    e = Path(target).suffix.lower()
    if e in {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"}:
        return e
    return ".png"


def recover_all(root: Path):
    tb = root / "TESTBANK"
    img_dir = root / "static" / "images"
    img_dir.mkdir(parents=True, exist_ok=True)

    recovered = []
    for ch in range(1, 24):
        docx = next(tb.glob(f"CHAPTER_{ch}_*.docx"), None)
        csv_path = root / f"chapter{ch}_questions.csv"
        if not docx or not csv_path.exists():
            continue

        with zipfile.ZipFile(docx) as zf:
            relmap = rels_map(zf)
            ans_map = parse_answer_key_segments(docx)

            with csv_path.open(newline="", encoding="utf-8") as f:
                rows = list(csv.DictReader(f))
                fields = f.readline()

            changed = 0
            for r in rows:
                if (r.get("Question Type", "").strip().lower() != "open ended") or (r.get("Correct Answer", "").strip()):
                    continue
                qid = int(r.get("Question ID", "0") or 0)
                segs = ans_map.get(qid, [])
                if not segs:
                    continue

                text_parts = [v for k, v in segs if k == "text" and qnum_from_text(v) is None]
                imgs = [v for k, v in segs if k == "img"]
                answer_chunks = []
                txt = clean_text(text_parts)
                if txt:
                    answer_chunks.append(txt)

                img_count = 0
                for rid in imgs:
                    target = relmap.get(rid)
                    if not target:
                        continue
                    media_path = f"word/{target}"
                    try:
                        data = zf.read(media_path)
                    except KeyError:
                        continue
                    img_count += 1
                    out_name = f"tb_answer_ch{ch}_q{qid}_{img_count}{ext_from_target(target)}"
                    out_path = img_dir / out_name
                    out_path.write_bytes(data)
                    answer_chunks.append(f"/static/images/{out_name}")

                if answer_chunks:
                    r["Correct Answer"] = " ; ".join(answer_chunks)
                    changed += 1
                    recovered.append((ch, qid, r["Correct Answer"]))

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

    return recovered


if __name__ == "__main__":
    root = Path(__file__).resolve().parents[1]
    recovered = recover_all(root)
    print(f"Recovered missing answers: {len(recovered)}")
    for ch, qid, ans in recovered:
        print(f"Chapter {ch} Q{qid}: {ans}")
