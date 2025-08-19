import argparse
import json
import sys
from pathlib import Path

from .mapper import map_docx_to_bboxes


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="docx-bbox",
        description="Map DOCX document nodes (page, paragraph, run, table cell) to bounding boxes via soffice-rendered PDF.",
    )
    parser.add_argument("input", help="Path to input .docx file")
    parser.add_argument("--out", "--output", dest="output", help="Path to output JSON file")
    parser.add_argument("--soffice", dest="soffice", default="soffice", help="Path to soffice executable")
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"Input DOCX not found: {input_path}", file=sys.stderr)
        return 2

    mapping = map_docx_to_bboxes(str(input_path), soffice_path=args.soffice)
    output_json = json.dumps(mapping, ensure_ascii=False, indent=2)

    if args.output:
        Path(args.output).write_text(output_json, encoding="utf-8")
    else:
        print(output_json)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

