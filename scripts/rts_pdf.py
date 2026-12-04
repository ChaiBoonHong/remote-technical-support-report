"""DOCX -> PDF with LibreOffice (default) or the program registered as Word.Application.

LibreOffice is the default because it is scriptable without side effects and gives the same result on
every run. On some PCs "Word.Application" is served by WPS Office, not Microsoft Word; the word engine
reports which one it drove.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

WORD_PS1 = r"""
param([string]$In, [string]$Out)
$ErrorActionPreference = 'Stop'
$word = $null
$code = 0
try {
    $word = New-Object -ComObject Word.Application
    $server = (Get-ItemProperty 'Registry::HKEY_CLASSES_ROOT\CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32' -ErrorAction SilentlyContinue).'(default)'
    $engine = if ($server -match 'wps\.exe') { 'WPS Office' } else { 'Microsoft Word' }
    Write-Output ("ENGINE " + $engine + " " + $word.Build)
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($In, $false, $true, $false)
    $doc.ExportAsFixedFormat($Out, 17)
    $doc.Saved = $true
    $doc.Close()
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    $code = 1
} finally {
    if ($word) { try { $word.Quit() } catch { } }
}
exit $code
"""


class PdfError(Exception):
    pass


def _word(docx: Path, pdf: Path, timeout: int) -> str:
    shell = shutil.which("powershell") or shutil.which("pwsh")  # Windows PowerShell first: STA COM
    if not shell:
        raise PdfError("PowerShell not found")
    with tempfile.TemporaryDirectory() as tmp:
        script = Path(tmp) / "export.ps1"
        script.write_text(WORD_PS1, encoding="utf-8")
        env = dict(os.environ, NO_COLOR="1")
        try:
            res = subprocess.run([shell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File",
                                  str(script), "-In", str(docx.resolve()), "-Out", str(pdf.resolve())],
                                 capture_output=True, text=True, timeout=timeout, env=env)
        except subprocess.TimeoutExpired:
            raise PdfError(f"no result in {timeout}s (a dialog may be open in Word / WPS)") from None
        if res.returncode != 0 or not pdf.exists():
            raise PdfError((res.stderr or res.stdout).strip()[-600:] or "export failed")
        line = next((x for x in res.stdout.splitlines() if x.startswith("ENGINE ")), "ENGINE Word")
        return line[7:].strip()


def _soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("soffice.com")
    if found:
        return found
    roots = [os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"), r"D:\Program Files"]
    candidates = [Path(r) / "LibreOffice" / "program" / "soffice.exe" for r in roots if r]
    candidates += [Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"), Path("/usr/bin/soffice")]
    return next((str(c) for c in candidates if c.exists()), None)


def _libreoffice(docx: Path, pdf: Path, timeout: int) -> str:
    exe = _soffice()
    if not exe:
        raise PdfError("LibreOffice (soffice) not found")
    with tempfile.TemporaryDirectory() as tmp:
        profile = Path(tmp, "profile").resolve().as_uri()
        try:
            res = subprocess.run([exe, f"-env:UserInstallation={profile}", "--headless", "--convert-to", "pdf",
                                  "--outdir", tmp, str(docx.resolve())],
                                 capture_output=True, text=True, timeout=timeout)
        except subprocess.TimeoutExpired:
            raise PdfError(f"no result in {timeout}s") from None
        out = Path(tmp) / (docx.stem + ".pdf")
        if not out.exists():
            raise PdfError((res.stderr or res.stdout).strip()[-600:] or "export failed")
        shutil.move(str(out), str(pdf))
    return "LibreOffice"


def to_pdf(docx: Path, pdf: Path, engine: str = "auto", timeout: int = 180) -> str:
    """Convert; return a description of the engine used. engine: auto | libreoffice | word."""
    if pdf.exists():
        try:
            pdf.unlink()
        except PermissionError:
            raise PdfError(f"{pdf.name} is open in another program. Close it and run again.") from None
    order = {"auto": ["libreoffice", "word"] if sys.platform == "win32" else ["libreoffice"],
             "libreoffice": ["libreoffice"], "word": ["word"]}[engine]
    errors = []
    for name in order:
        try:
            return (_libreoffice if name == "libreoffice" else _word)(docx, pdf, timeout)
        except PdfError as e:
            errors.append(f"{name}: {e}")
    raise PdfError("; ".join(errors))
