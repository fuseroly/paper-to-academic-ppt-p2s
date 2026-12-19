#!/usr/bin/env python3
"""p2s_render.py - render .pptx -> PDF -> per-slide PNG with graceful fallbacks.

Backends are probed at call time, so the same skill runs in a Linux container
(LibreOffice + poppler / PyMuPDF) and on Windows (PowerPoint COM):

  PPTX -> PDF    1. LibreOffice   ``soffice --headless --convert-to pdf``
                 2. PowerPoint COM automation (Windows, inline PowerShell)
  PDF  -> PNG    1. pypdfium2 (pure wheel)
                 2. ``pdftoppm`` (poppler-utils)
                 3. PyMuPDF (``fitz``)
                 4. Ghostscript
                 5. ``mutool``

Every function reports what it actually used; nothing is fabricated when no
renderer exists (the caller records the limitation in the manifest).
"""
from __future__ import annotations

import glob
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile

ENV_SOFFICE = "P2S_SOFFICE"


def _sha256(path: str) -> str:
    h = hashlib.sha256()
    try:
        with open(path, "rb") as fh:
            for chunk in iter(lambda: fh.read(1 << 20), b""):
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return ""


def _run(cmd, timeout: int = 300, cwd: str | None = None):
    try:
        p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                           timeout=timeout, cwd=cwd)
        out = (p.stdout or b"").decode("utf-8", "replace")
        err = (p.stderr or b"").decode("utf-8", "replace")
        return p.returncode, out, err
    except FileNotFoundError as exc:
        return 127, "", str(exc)
    except subprocess.TimeoutExpired:
        return 124, "", "timeout after %ss" % timeout
    except Exception as exc:  # noqa: BLE001
        return 1, "", str(exc)


# --------------------------------------------------------------------------
# Backend discovery
# --------------------------------------------------------------------------
def find_soffice() -> str | None:
    cands = []
    env = os.environ.get(ENV_SOFFICE)
    if env:
        cands.append(env)
    for name in ("soffice", "libreoffice", "soffice.bin"):
        w = shutil.which(name)
        if w:
            cands.append(w)
    cands += [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
        "/usr/lib/libreoffice/program/soffice",
        "/opt/libreoffice/program/soffice",
        "/snap/bin/libreoffice",
    ]
    for c in cands:
        if c and os.path.exists(c):
            return c
    return None


def find_powerpoint() -> str | None:
    if os.name != "nt":
        return None
    cands = [shutil.which("POWERPNT.EXE") or shutil.which("powerpnt")]
    for base in (os.environ.get("PROGRAMFILES", r"C:\Program Files"),
                 os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")):
        cands.append(os.path.join(base, "Microsoft Office", "root", "Office16", "POWERPNT.EXE"))
        cands.append(os.path.join(base, "Microsoft Office", "Office16", "POWERPNT.EXE"))
        cands.append(os.path.join(base, "Microsoft Office", "root", "Office15", "POWERPNT.EXE"))
    for c in cands:
        if c and os.path.exists(c):
            return c
    return None


def has_pypdfium2() -> bool:
    try:
        import pypdfium2  # noqa: F401
        return True
    except Exception:
        return False


def _fitz_module():
    try:
        import pymupdf
        return pymupdf
    except Exception:
        pass
    try:
        import fitz
        return fitz
    except Exception:
        return None


def has_fitz() -> bool:
    return _fitz_module() is not None


# --------------------------------------------------------------------------
# PPTX -> PDF
# --------------------------------------------------------------------------
def soffice_to_pdf(pptx_path: str, out_dir: str, timeout: int = 300) -> tuple[str | None, str]:
    """Convert with LibreOffice; returns (pdf_path | None, message)."""
    exe = find_soffice()
    if not exe:
        return None, "soffice not found"
    os.makedirs(out_dir, exist_ok=True)
    profile = tempfile.mkdtemp(prefix="p2s_lo_")
    try:
        cmd = [exe, "--headless", "--norestore", "--nologo", "--convert-to", "pdf",
               "--outdir", out_dir, "-env:UserInstallation=file:///" + profile.replace("\\", "/"),
               os.path.abspath(pptx_path)]
        rc, out, err = _run(cmd, timeout=timeout)
        pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
        if rc == 0 and os.path.exists(pdf) and os.path.getsize(pdf) > 0:
            return pdf, "libreoffice: " + (out.strip() or "ok")
        return None, "soffice rc=%s out=%s err=%s" % (rc, out.strip()[:200], err.strip()[:200])
    finally:
        shutil.rmtree(profile, ignore_errors=True)


def _ps_escape(s: str) -> str:
    return s.replace("'", "''")


def powerpoint_to_pdf(pptx_path: str, pdf_path: str, png_dir: str | None = None,
                      timeout: int = 300) -> tuple[bool, str]:
    """Export via PowerPoint COM on Windows (inline PowerShell, no script file)."""
    if os.name != "nt" or not find_powerpoint():
        return False, "PowerPoint not available"
    pptx_a = os.path.abspath(pptx_path)
    pdf_a = os.path.abspath(pdf_path)
    os.makedirs(os.path.dirname(pdf_a), exist_ok=True)
    extra = ""
    if png_dir:
        os.makedirs(png_dir, exist_ok=True)
        pa = os.path.join(os.path.abspath(png_dir), "slide-{0:00}.png")
        extra = ("$i=0; foreach ($s in $pres.Slides) { $i++; "
                 "$s.Export(('%s' -f $i), 'PNG', 1600, 900) }; " % _ps_escape(pa))
    ps = (
        "$ErrorActionPreference='Stop'; $pp = New-Object -ComObject PowerPoint.Application; "
        "try { $pres = $pp.Presentations.Open('%s', $true, $false, $false); "
        "$pres.SaveAs('%s', 32); %s $pres.Close(); Write-Output 'P2S_EXPORT_OK' } "
        "catch { Write-Output ('P2S_EXPORT_FAIL|' + $_.Exception.Message) } finally { $pp.Quit() }"
        % (_ps_escape(pptx_a), _ps_escape(pdf_a), extra)
    )
    try:
        p = subprocess.run(["powershell.exe", "-NoProfile", "-Command", ps],
                           stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout)
    except Exception as exc:  # noqa: BLE001
        return False, "powershell failed: %s" % exc
    raw = (p.stdout or b"") + (p.stderr or b"")
    try:
        out = raw.decode("gbk", "replace")
    except Exception:
        out = raw.decode("utf-8", "replace")
    ok = ("P2S_EXPORT_OK" in out) and os.path.exists(pdf_a) and os.path.getsize(pdf_a) > 0
    return ok, out.strip()[:300]


# --------------------------------------------------------------------------
# PDF -> PNG
# --------------------------------------------------------------------------
def pdf_pages_to_pngs(pdf_path: str, out_dir: str, prefix: str = "slide",
                      dpi: int = 110, first: int | None = None,
                      last: int | None = None) -> tuple[list[str], str]:
    """Rasterize PDF pages; returns (png paths sorted by page, backend name)."""
    os.makedirs(out_dir, exist_ok=True)
    pages = _pdf_pages_to_pngs_pypdfium2(pdf_path, out_dir, prefix, dpi, first, last)
    if pages:
        return pages, "pypdfium2"
    pages = _pdf_pages_to_pngs_poppler(pdf_path, out_dir, prefix, dpi, first, last)
    if pages:
        return pages, "pdftoppm"
    pages = _pdf_pages_to_pngs_fitz(pdf_path, out_dir, prefix, dpi, first, last)
    if pages:
        return pages, "pymupdf"
    pages = _pdf_pages_to_pngs_gs(pdf_path, out_dir, prefix, dpi, first, last)
    if pages:
        return pages, "ghostscript"
    return [], "none"


def _pdf_pages_to_pngs_pypdfium2(pdf_path, out_dir, prefix, dpi, first, last):
    try:
        import pypdfium2 as pdfium
    except Exception:
        return []
    try:
        doc = pdfium.PdfDocument(pdf_path)
        n = len(doc)
        lo = max(1, first or 1)
        hi = min(n, last or n)
        paths = []
        for i in range(lo, hi + 1):
            page = doc[i - 1]
            bitmap = page.render(scale=dpi / 72.0)
            pil = bitmap.to_pil()
            out = os.path.join(out_dir, "%s-%02d.png" % (prefix, i))
            pil.save(out)
            paths.append(out)
        return paths
    except Exception:
        return []


def _pdf_pages_to_pngs_poppler(pdf_path, out_dir, prefix, dpi, first, last):
    exe = shutil.which("pdftoppm")
    if not exe:
        return []
    out_prefix = os.path.join(out_dir, prefix)
    cmd = [exe, "-r", str(dpi), "-png"]
    if first:
        cmd += ["-f", str(first)]
    if last:
        cmd += ["-l", str(last)]
    cmd += [pdf_path, out_prefix]
    rc, out, err = _run(cmd, timeout=300)
    if rc != 0:
        return []
    found = sorted(glob.glob(out_prefix + "-*.png"))
    # normalize names to prefix-NN.png
    out_paths = []
    for i, f in enumerate(found, 1):
        tgt = os.path.join(out_dir, "%s-%02d.png" % (prefix, i))
        if os.path.abspath(f) != os.path.abspath(tgt):
            try:
                os.replace(f, tgt)
            except OSError:
                tgt = f
        out_paths.append(tgt)
    return out_paths


def _pdf_pages_to_pngs_fitz(pdf_path, out_dir, prefix, dpi, first, last):
    fitz = _fitz_module()
    if fitz is None:
        return []
    try:
        doc = fitz.open(pdf_path)
        n = doc.page_count
        lo = max(1, first or 1)
        hi = min(n, last or n)
        paths = []
        for i in range(lo, hi + 1):
            pix = doc[i - 1].get_pixmap(dpi=dpi)
            out = os.path.join(out_dir, "%s-%02d.png" % (prefix, i))
            pix.save(out)
            paths.append(out)
        return paths
    except Exception:
        return []


def _pdf_pages_to_pngs_gs(pdf_path, out_dir, prefix, dpi, first, last):
    exe = shutil.which("gs") or shutil.which("gswin64c") or shutil.which("gswin32c")
    if not exe:
        return []
    first = first or 1
    out_pat = os.path.join(out_dir, prefix + "-%02d.png")
    cmd = [exe, "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=png16m",
           "-r%d" % dpi, "-dFirstPage=%d" % first]
    if last:
        cmd.append("-dLastPage=%d" % last)
    cmd += ["-sOutputFile=" + out_pat, pdf_path]
    rc, out, err = _run(cmd, timeout=300)
    if rc != 0:
        return []
    return sorted(glob.glob(os.path.join(out_dir, prefix + "-*.png")))


# --------------------------------------------------------------------------
# High level: full deck render
# --------------------------------------------------------------------------
def render_deck(pptx_path: str, out_dir: str, previews_dir: str | None = None,
                dpi: int = 110, pdf_name: str | None = None) -> dict:
    """Render a deck to PDF + per-slide PNG previews.

    Returns a manifest dict:
      {ok, renderer, pdf, previews, previews_count, png_backend, pages, dpi,
       deck_sha256, pdf_sha256, errors}
    """
    os.makedirs(out_dir, exist_ok=True)
    previews_dir = previews_dir or os.path.join(out_dir, "previews")
    os.makedirs(previews_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(pptx_path))[0]
    pdf_name = pdf_name or (base + ".pdf")
    pdf_path = os.path.join(out_dir, pdf_name)
    manifest = {
        "ok": False, "renderer": None, "pdf": None, "previews": [],
        "png_backend": None, "pages": 0, "dpi": dpi, "errors": [],
        "deck_sha256": _sha256(pptx_path), "pdf_sha256": None, "previews_count": 0,
    }

    soffice = find_soffice()
    if soffice and not os.environ.get("P2S_FORCE_POWERPOINT"):
        tmpdir = tempfile.mkdtemp(prefix="p2s_pdf_")
        try:
            pdf, msg = soffice_to_pdf(pptx_path, tmpdir, timeout=300)
            if pdf:
                shutil.copyfile(pdf, pdf_path)
                manifest["renderer"] = "libreoffice"
                manifest["ok"] = True
            else:
                manifest["errors"].append(msg)
        finally:
            shutil.rmtree(tmpdir, ignore_errors=True)

    if not manifest["ok"] and find_powerpoint():
        ok, msg = powerpoint_to_pdf(pptx_path, pdf_path, png_dir=previews_dir)
        if ok:
            manifest["renderer"] = "powerpoint-com"
            manifest["ok"] = True
            manifest["pdf"] = os.path.relpath(pdf_path, out_dir).replace("\\", "/")
            pngs = sorted(glob.glob(os.path.join(previews_dir, "slide-*.png")))
            manifest["previews"] = [os.path.relpath(p, out_dir).replace("\\", "/") for p in pngs]
            manifest["png_backend"] = "powerpoint-com"
            manifest["pages"] = len(pngs)
            manifest["previews_count"] = len(pngs)
            manifest["pdf_sha256"] = _sha256(pdf_path)
            return manifest
        manifest["errors"].append(msg)

    if not manifest["ok"]:
        if not soffice and not find_powerpoint():
            manifest["errors"].append(
                "no office renderer found (need LibreOffice/soffice or PowerPoint); PDF/PNG previews unavailable")
        return manifest

    manifest["pdf"] = os.path.relpath(pdf_path, out_dir).replace("\\", "/")
    manifest["pdf_sha256"] = _sha256(pdf_path)
    pngs, backend = pdf_pages_to_pngs(pdf_path, previews_dir, prefix="slide", dpi=dpi)
    manifest["png_backend"] = backend
    manifest["previews"] = [os.path.relpath(p, out_dir).replace("\\", "/") for p in pngs]
    manifest["pages"] = len(pngs)
    manifest["previews_count"] = len(pngs)
    if not pngs:
        manifest["errors"].append("PDF produced but no PDF->PNG backend succeeded")
    return manifest


if __name__ == "__main__":
    import json

    if len(sys.argv) < 3:
        print("usage: p2s_render.py <deck.pptx> <out_dir> [dpi]")
        sys.exit(2)
    res = render_deck(sys.argv[1], sys.argv[2], dpi=int(sys.argv[3]) if len(sys.argv) > 3 else 110)
    print(json.dumps(res, indent=1))
