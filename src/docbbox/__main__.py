import json
import sys
import typer

from .mapper import map_document_bboxes


app = typer.Typer(add_completion=False, no_args_is_help=True)


@app.command(name="map")
def cli_map(
    input: str = typer.Argument(..., help="Path to an input .docx file"),
    out: str = typer.Option("", "--out", help="Path to write JSON mapping. Defaults to stdout."),
    keep_pdf: bool = typer.Option(False, "--keep-pdf", help="Keep the intermediate PDF"),
    workdir: str = typer.Option("", "--workdir", help="Working directory for conversion / artifacts"),
    timeout: int = typer.Option(180, "--timeout", help="Timeout in seconds for soffice conversion"),
):
    mapping = map_document_bboxes(
        docx_path=input,
        soffice_timeout=timeout,
        keep_pdf=keep_pdf,
        workdir=workdir or None,
    )
    if out:
        with open(out, "w", encoding="utf-8") as f:
            json.dump(mapping, f, ensure_ascii=False, indent=2)
    else:
        json.dump(mapping, sys.stdout, ensure_ascii=False, indent=2)
        sys.stdout.write("\n")


def main():
    app()


if __name__ == "__main__":
    main()

