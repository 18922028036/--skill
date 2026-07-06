#!/usr/bin/env python3
from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from docx import Document


SOFFICE = Path("/Users/luhongzhen/.cache/codex-runtimes/codex-primary-runtime/dependencies/bin/soffice")


def convert_doc_to_docx(source_path: Path, out_dir: Path) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            str(SOFFICE),
            "--headless",
            "--convert-to",
            "docx",
            "--outdir",
            str(out_dir),
            str(source_path),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    result = out_dir / f"{source_path.stem}.docx"
    if not result.exists():
        raise FileNotFoundError(result)
    return result


def load_doc(path: Path) -> Document:
    if path.suffix.lower() == ".docx":
        return Document(str(path))
    if path.suffix.lower() == ".doc":
        temp_root = Path.cwd() / ".inspect-converted"
        converted = convert_doc_to_docx(path, temp_root)
        return Document(str(converted))
    raise ValueError(f"Unsupported file type: {path}")


def find_reflection_tables(doc: Document) -> list[int]:
    indices = []
    for idx, table in enumerate(doc.tables):
        text = "\n".join(" | ".join(cell.text.strip() for cell in row.cells) for row in table.rows)
        if (
            "课后反思" in text
            or ("教学效果" in text and "特色创新" in text and "诊断改进" in text)
            or ("学习效果" in text and "特色创新" in text and "反思改进" in text)
        ):
            indices.append(idx)
    return indices


def main() -> None:
    if len(sys.argv) != 2:
        print("Usage: inspect_reflection_tables.py /abs/path/to/file.docx", file=sys.stderr)
        raise SystemExit(1)

    path = Path(sys.argv[1]).expanduser().resolve()
    doc = load_doc(path)
    reflection_tables = find_reflection_tables(doc)
    payload: dict[str, object] = {
        "source": str(path),
        "table_count": len(doc.tables),
        "reflection_tables": [],
    }

    for index, table_idx in enumerate(reflection_tables, start=1):
        info_idx = max(0, table_idx - 2)
        info_table = doc.tables[info_idx]
        info_rows = []
        for row in info_table.rows:
            row_text = " | ".join(cell.text.strip().replace("\n", " / ") for cell in row.cells)
            if any(
                key in row_text
                for key in [
                    "教学内容",
                    "授课内容",
                    "本期授课内容起止章节",
                    "课程名称",
                    "所属课程",
                ]
            ):
                info_rows.append(row_text)
        payload["reflection_tables"].append(
            {
                "lesson_index": index,
                "reflection_table_index": table_idx,
                "candidate_info_table_index": info_idx,
                "info_rows": info_rows[:5],
            }
        )

    print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
