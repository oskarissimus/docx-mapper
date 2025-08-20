import os
import shutil
import subprocess
import tempfile
from typing import Optional, Tuple


def find_soffice_executable() -> str:
    """Locate the soffice / libreoffice executable.

    Respects the SOFFICE_PATH environment variable, otherwise searches PATH.
    """
    env_path = os.environ.get("SOFFICE_PATH")
    candidates = [
        env_path,
        "soffice",
        "libreoffice",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
        "/usr/bin/libreoffice",
        "/usr/local/bin/libreoffice",
    ]
    for candidate in candidates:
        if not candidate:
            continue
        if os.path.isabs(candidate):
            if os.path.exists(candidate) and os.access(candidate, os.X_OK):
                return candidate
        else:
            which = shutil.which(candidate)
            if which:
                return which
    raise FileNotFoundError(
        "Could not find 'soffice' executable. Set SOFFICE_PATH or install LibreOffice."
    )


def convert_to_pdf(
    input_path: str,
    output_dir: Optional[str] = None,
    timeout: int = 180,
) -> Tuple[str, Optional[str]]:
    """Convert the given DOCX to PDF using soffice.

    Returns:
        (pdf_path, temp_dir): The absolute PDF path and a temp dir path if created internally.
    """
    input_path = os.path.abspath(input_path)
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Input file does not exist: {input_path}")

    temp_dir_created = False
    if output_dir is None:
        output_dir = tempfile.mkdtemp(prefix="docbbox_")
        temp_dir_created = True
    else:
        os.makedirs(output_dir, exist_ok=True)

    soffice_bin = find_soffice_executable()

    cmd = [
        soffice_bin,
        "--headless",
        "--nologo",
        "--nodefault",
        "--nolockcheck",
        "--norestore",
        "--safe-mode",
        "--convert-to",
        "pdf:writer_pdf_Export",
        "--outdir",
        output_dir,
        input_path,
    ]

    proc = subprocess.run(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        timeout=timeout,
        check=False,
        text=True,
    )
    if proc.returncode != 0:
        raise RuntimeError(
            f"soffice conversion failed (exit {proc.returncode}).\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )

    expected_pdf = os.path.join(
        output_dir, os.path.splitext(os.path.basename(input_path))[0] + ".pdf"
    )
    if not os.path.exists(expected_pdf):
        raise FileNotFoundError(
            f"Expected PDF not found at {expected_pdf}.\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
        )

    return expected_pdf, (output_dir if temp_dir_created else None)

