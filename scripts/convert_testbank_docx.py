import argparse
import csv
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
OPTION_LETTERS = ["a", "b", "c", "d", "e"]
PUNCT_NO_SPACE_BEFORE = {".", ",", ";", ":", "?", "!", ")", "]", "}", "%"}
NO_SPACE_AFTER = {"(", "[", "{", "$"}


def read_docx_text_tokens(docx_path: Path) -> list[str]:
    with zipfile.ZipFile(docx_path) as zf:
        xml_bytes = zf.read("word/document.xml")
    root = ET.fromstring(xml_bytes)
    return [n.text.strip() for n in root.findall(".//w:t", W_NS) if n.text and n.text.strip()]


def smart_join(parts: list[str]) -> str:
    out = ""
    for p in parts:
        p = p.strip()
        if not p:
            continue
        if not out:
            out = p
            continue
        if p in PUNCT_NO_SPACE_BEFORE:
            out += p
        elif out[-1] in NO_SPACE_AFTER:
            out += p
        else:
            out += " " + p
    out = re.sub(r"\s+", " ", out).strip()
    return out


def fix_mojibake(s: str) -> str:
    # Handles common UTF-8/CP1252 mangling patterns.
    replacements = {
        "Ã—": "×",
        "Â°": "°",
        "Â·": "·",
        "âˆ’": "−",
        "â€“": "–",
        "â€”": "—",
        "Î¼": "μ",
        "â†’": "→",
        "â‰¤": "≤",
        "â‰¥": "≥",
    }
    for bad, good in replacements.items():
        s = s.replace(bad, good)
    return s


def find_answer_key_start(tokens: list[str]) -> int:
    for i, tok in enumerate(tokens):
        if re.fullmatch(r"answer key", tok, flags=re.IGNORECASE):
            return i
    return -1


def parse_questions(tokens: list[str], stop_idx: int) -> list[dict]:
    questions = []
    expected_qnum = 1
    i = 0
    while i < stop_idx:
        tok = tokens[i]
        if not re.fullmatch(r"\d+\.", tok):
            i += 1
            continue

        qnum = int(tok[:-1])
        if qnum != expected_qnum:
            i += 1
            continue
        i += 1

        stem_parts = []
        while i < stop_idx:
            t = tokens[i]
            if re.fullmatch(r"\d+\.", t) or t.lower() in {f"{x}." for x in OPTION_LETTERS}:
                break
            stem_parts.append(t)
            i += 1
        stem = fix_mojibake(smart_join(stem_parts))

        options = {}
        while i < stop_idx and tokens[i].lower() in {f"{x}." for x in OPTION_LETTERS}:
            letter = tokens[i][0].lower()
            i += 1
            opt_parts = []
            while i < stop_idx:
                t = tokens[i]
                if re.fullmatch(r"\d+\.", t) or t.lower() in {f"{x}." for x in OPTION_LETTERS}:
                    break
                opt_parts.append(t)
                i += 1
            options[letter] = fix_mojibake(smart_join(opt_parts))

        if stem:
            questions.append({"qnum": qnum, "text": stem, "options": options})
            expected_qnum += 1

    return questions


def parse_answer_key(tokens: list[str], start_idx: int) -> dict[int, str]:
    key: dict[int, str] = {}
    i = start_idx + 1
    while i < len(tokens):
        if not re.fullmatch(r"\d+\.", tokens[i]):
            i += 1
            continue

        qnum = int(tokens[i][:-1])
        i += 1
        ans_parts = []
        while i < len(tokens) and not re.fullmatch(r"\d+\.", tokens[i]):
            ans_parts.append(tokens[i])
            i += 1
        ans_text = fix_mojibake(smart_join(ans_parts))
        if ans_text:
            key[qnum] = ans_text
    return key


def to_rows(questions: list[dict], answer_key: dict[int, str]) -> list[dict]:
    rows = []
    for q in questions:
        qnum = q["qnum"]
        opts = q["options"]
        answer_text = answer_key.get(qnum, "")

        if len(opts) >= 2:
            # MCQ rows: map letter answer in key to numeric option index.
            letter = answer_text.strip().lower()
            correct_num = ""
            if letter in OPTION_LETTERS:
                correct_num = str(OPTION_LETTERS.index(letter) + 1)
            rows.append(
                {
                    "Question ID": str(qnum),
                    "Question Text": q["text"],
                    "Question Type": "Multiple Choice",
                    "Option 1": opts.get("a", ""),
                    "Option 2": opts.get("b", ""),
                    "Option 3": opts.get("c", ""),
                    "Option 4": opts.get("d", ""),
                    "Option 5": opts.get("e", ""),
                    "Correct Answer": correct_num,
                    "Image": "",
                }
            )
        else:
            # Open-ended rows: store the reference answer in Correct Answer.
            rows.append(
                {
                    "Question ID": str(qnum),
                    "Question Text": q["text"],
                    "Question Type": "Open Ended",
                    "Option 1": "",
                    "Option 2": "",
                    "Option 3": "",
                    "Option 4": "",
                    "Option 5": "",
                    "Correct Answer": answer_text,
                    "Image": "",
                }
            )
    return rows


def write_csv(rows: list[dict], out_path: Path) -> None:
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
    with out_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert DOCX test bank into site CSV format.")
    parser.add_argument("input_docx", type=Path, help="Path to source .docx file")
    parser.add_argument("output_csv", type=Path, help="Path to output .csv file")
    args = parser.parse_args()

    tokens = read_docx_text_tokens(args.input_docx)
    key_start = find_answer_key_start(tokens)
    if key_start == -1:
        raise RuntimeError("Could not find 'Answer Key' in DOCX.")

    questions = parse_questions(tokens, key_start)
    answer_key = parse_answer_key(tokens, key_start)
    rows = to_rows(questions, answer_key)
    write_csv(rows, args.output_csv)

    print(f"Parsed questions: {len(questions)}")
    print(f"Answer key entries: {len(answer_key)}")
    print(f"Wrote CSV: {args.output_csv}")


if __name__ == "__main__":
    main()
