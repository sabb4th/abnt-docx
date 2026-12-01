"""Headless LibreOffice PDF + pdftoppm PNG renderer for visual QA verification.

Stdlib-only. Uses isolated temporary HOME and LibreOffice UserInstallation
profile to avoid lock/permission collisions.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional


def _extract_page_num(path: Path) -> int:
    m = re.search(r"-(\d+)\.png$", path.name)
    return int(m.group(1)) if m else 0


def render_docx(
    input_docx: str | Path,
    output_dir: str | Path,
    dpi: int = 150,
    emit_pdf: bool = False,
) -> Dict[str, Any]:
    src = Path(input_docx).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"Input DOCX not found: {src}")

    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    soffice_bin = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice_bin:
        raise RuntimeError("LibreOffice (soffice) binary not found on PATH")
    pdftoppm_bin = shutil.which("pdftoppm")
    if not pdftoppm_bin:
        raise RuntimeError("pdftoppm binary not found on PATH")

    with tempfile.TemporaryDirectory(prefix="abnt_render_") as tmpdir:
        tmp_path = Path(tmpdir)
        tmp_home = tmp_path / "home"
        tmp_profile = tmp_path / "lo_profile"
        tmp_pdf_dir = tmp_path / "pdf"
        tmp_ppm_dir = tmp_path / "ppm"
        for d in (tmp_home, tmp_profile, tmp_pdf_dir, tmp_ppm_dir):
            d.mkdir(parents=True, exist_ok=True)

        env = os.environ.copy()
        env["HOME"] = str(tmp_home)
        env.setdefault("LC_ALL", "C.UTF-8")

        cmd_lo = [
            soffice_bin,
            "--headless",
            "--norestore",
            "--nolockcheck",
            f"-env:UserInstallation={tmp_profile.as_uri()}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_pdf_dir),
            str(src),
        ]
        proc_lo = subprocess.run(
            cmd_lo,
            env=env,
            capture_output=True,
            text=True,
            timeout=180,
        )
        if proc_lo.returncode != 0:
            raise RuntimeError(
                f"soffice failed (rc={proc_lo.returncode}): {proc_lo.stderr or proc_lo.stdout}"
            )

        pdf_files = sorted(tmp_pdf_dir.glob("*.pdf"))
        if not pdf_files:
            raise RuntimeError(
                f"soffice produced no PDF output. stdout={proc_lo.stdout!r} stderr={proc_lo.stderr!r}"
            )
        temp_pdf = pdf_files[0]

        ppm_prefix = tmp_ppm_dir / "render"
        cmd_ppm = [
            pdftoppm_bin,
            "-png",
            "-r",
            str(dpi),
            str(temp_pdf),
            str(ppm_prefix),
        ]
        proc_ppm = subprocess.run(
            cmd_ppm,
            env=env,
            capture_output=True,
            text=True,
            timeout=180,
        )
        if proc_ppm.returncode != 0:
            raise RuntimeError(
                f"pdftoppm failed (rc={proc_ppm.returncode}): {proc_ppm.stderr or proc_ppm.stdout}"
            )

        raw_pngs = sorted(tmp_ppm_dir.glob("render-*.png"), key=_extract_page_num)
        if not raw_pngs:
            raise RuntimeError("pdftoppm produced zero PNG pages")

        # Remove stale page-*.png in output_dir from previous runs
        for old in out_dir.glob("page-*.png"):
            old.unlink()

        png_paths: List[str] = []
        width_digits = max(2, len(str(len(raw_pngs))))
        for idx, png_src in enumerate(raw_pngs, start=1):
            dest = out_dir / f"page-{idx:0{width_digits}d}.png"
            shutil.copy2(png_src, dest)
            png_paths.append(str(dest))

        final_pdf_path: Optional[str] = None
        if emit_pdf:
            dest_pdf = out_dir / f"{src.stem}.pdf"
            shutil.copy2(temp_pdf, dest_pdf)
            final_pdf_path = str(dest_pdf)

    return {
        "input_docx": str(src),
        "output_dir": str(out_dir),
        "dpi": dpi,
        "page_count": len(png_paths),
        "pdf_path": final_pdf_path,
        "png_paths": png_paths,
    }


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input_docx", help="Arquivo .docx para renderização")
    parser.add_argument("--output-dir", required=True, help="Diretório de saída para PNGs (e PDF opcional)")
    parser.add_argument("--dpi", type=int, default=150, help="Resolução em DPI para pdftoppm (padrão: 150)")
    parser.add_argument("--emit-pdf", action="store_true", help="Manter também o PDF intermediário em --output-dir")
    args = parser.parse_args(argv)

    manifest = render_docx(
        args.input_docx,
        output_dir=args.output_dir,
        dpi=args.dpi,
        emit_pdf=args.emit_pdf,
    )
    print(json.dumps(manifest, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
