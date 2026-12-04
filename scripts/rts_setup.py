"""Check and install what the report needs.

doctor  reports every requirement with its fix; installs nothing.
setup   installs what it can for the current user, without admin rights:
          - Python packages (pip, --user outside a virtual environment)
          - the Inter fonts bundled in assets/fonts/inter (SIL OFL 1.1), never overwriting a
            different version that is already installed
          - the nocoly-brand-design skill (git clone), linked into Claude Code and Antigravity
        System programs (Python itself, Git, LibreOffice) are reported with the command to run.
Only the standard library is imported at module level, so doctor works before anything is installed.
"""
from __future__ import annotations

import hashlib
import importlib
import importlib.util
import json
import os
import platform
import shutil
import site
import subprocess
import sys
from pathlib import Path

import rts_brand as B
import rts_pdf

PACKAGES = [("docx", "python-docx"), ("fitz", "pymupdf"), ("fontTools", "fonttools"), ("lxml", "lxml")]
BRAND_NAME = "nocoly-brand-design"
BRAND_REPO = "https://github.com/mingdaocom/mingdao-brand-skill.git"
FONT_DIR = B.skill_dir() / "assets" / "fonts" / "inter"

SYSTEM_FIX = {
    "python": {"win32": "winget install -e --id Python.Python.3.12",
               "darwin": "brew install python@3.12",
               "linux": "sudo apt install -y python3 python3-pip"},
    "git": {"win32": "winget install -e --id Git.Git",
            "darwin": "brew install git",
            "linux": "sudo apt install -y git"},
    "libreoffice": {"win32": "winget install -e --id TheDocumentFoundation.LibreOffice",
                    "darwin": "brew install --cask libreoffice",
                    "linux": "sudo apt install -y libreoffice-writer"},
}


def _platform_key() -> str:
    return "win32" if sys.platform == "win32" else "darwin" if sys.platform == "darwin" else "linux"


def _fix(kind: str) -> str:
    return SYSTEM_FIX[kind][_platform_key()]


def _item(name, ok, detail, fix="", by_setup=False):
    return {"name": name, "ok": bool(ok), "detail": detail, "fix": fix, "by_setup": by_setup}


def _missing_packages() -> list[str]:
    return [pip for module, pip in PACKAGES if importlib.util.find_spec(module) is None]


def _word_registered() -> bool:
    if sys.platform != "win32":
        return False
    import winreg
    try:
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID").Close()
        return True
    except OSError:
        return False


def _brand_dir() -> Path | None:
    try:
        return B.find_logo(dark=True).parents[4]   # <brand>/assets/common/logos/png/<file>
    except B.BrandError:
        return None


def check() -> list[dict]:
    items = [_item("Python 3.10+", sys.version_info >= (3, 10),
                   f"{platform.python_version()} ({sys.executable})", _fix("python"))]

    missing = _missing_packages()
    items.append(_item("Python packages", not missing,
                       "python-docx, pymupdf, fonttools, lxml" if not missing else "missing: " + ", ".join(missing),
                       "python scripts/rts.py setup", by_setup=True))

    if importlib.util.find_spec("fontTools") is None:
        items.append(_item("Inter fonts", False, "cannot check until fonttools is installed",
                           "python scripts/rts.py setup", by_setup=True))
    else:
        try:
            f = B.pick_fonts()
            items.append(_item("Inter fonts", True, f"{f['regular']} / {f['medium']} (static)"))
        except B.BrandError:
            items.append(_item("Inter fonts", False, "static Inter Regular, Medium and Bold are not installed",
                               "python scripts/rts.py setup (installs the bundled OFL fonts)", by_setup=True))

    brand = _brand_dir()
    items.append(_item("nocoly-brand-design skill", brand is not None,
                       str(brand) if brand else "not found (it supplies the logo and the design rules)",
                       "python scripts/rts.py setup (git clone)", by_setup=True))

    lo = rts_pdf._soffice()
    word = _word_registered()
    detail = f"LibreOffice ({lo})" if lo else "Word.Application (Microsoft Word or WPS Office)" if word else "none found"
    items.append(_item("PDF engine", bool(lo or word), detail, _fix("libreoffice")))

    git = shutil.which("git")
    items.append(_item("Git", bool(git), git or "not found (needed to install the brand skill and get updates)",
                       _fix("git")))
    return items


def _refresh_import_paths() -> None:
    """Make packages installed by pip into the user site visible to this running process."""
    user_site = site.getusersitepackages()
    if os.path.isdir(user_site) and user_site not in sys.path:
        site.addsitedir(user_site)
    importlib.invalidate_caches()


def install_packages(log) -> None:
    missing = _missing_packages()
    if not missing:
        return
    in_venv = sys.prefix != getattr(sys, "base_prefix", sys.prefix)
    if importlib.util.find_spec("pip") is None:
        log("pip is missing: running ensurepip")
        subprocess.run([sys.executable, "-m", "ensurepip", "--upgrade"] + ([] if in_venv else ["--user"]), check=False)
    cmd = [sys.executable, "-m", "pip", "install", "--disable-pip-version-check"] + ([] if in_venv else ["--user"])
    log("Installing Python packages: " + " ".join(missing))
    res = subprocess.run(cmd + missing)
    _refresh_import_paths()
    if res.returncode != 0:
        log("pip reported an error; see the output above.")


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _user_font_dir() -> Path:
    if sys.platform == "win32":
        return Path(os.environ["LOCALAPPDATA"]) / "Microsoft" / "Windows" / "Fonts"
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Fonts"
    return Path.home() / ".local" / "share" / "fonts" / "inter"


def install_fonts(log, target: Path | None = None, register: bool = True) -> list[Path]:
    """Copy the bundled, checksum-verified Inter faces into the user's font folder."""
    from fontTools.ttLib import TTFont

    source = json.loads((FONT_DIR / "SOURCE.json").read_text(encoding="utf-8"))
    target = target or _user_font_dir()
    target.mkdir(parents=True, exist_ok=True)
    installed = []
    for name, meta in source["files"].items():
        src = FONT_DIR / name
        if _sha256(src) != meta["sha256"]:
            raise RuntimeError(f"{name} does not match its checksum in SOURCE.json; not installing it.")
        dest = target / name
        if dest.exists():
            if _sha256(dest) != meta["sha256"]:
                log(f"{dest} exists with different contents; left as it is.")
                continue
        else:
            shutil.copy2(src, dest)
            log(f"Installed {dest}")
        installed.append(dest)
        if sys.platform == "win32" and register:
            import ctypes
            import winreg
            full = TTFont(str(dest), lazy=True)["name"].getDebugName(4)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER,
                                  r"Software\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
                winreg.SetValueEx(key, f"{full} (TrueType)", 0, winreg.REG_SZ, str(dest))
            ctypes.windll.gdi32.AddFontResourceW(str(dest))
    if sys.platform == "win32" and register and installed:
        import ctypes
        ctypes.windll.user32.SendMessageTimeoutW(0xFFFF, 0x001D, 0, 0, 0x0002, 1000, None)  # WM_FONTCHANGE
    elif sys.platform.startswith("linux") and shutil.which("fc-cache"):
        subprocess.run(["fc-cache", "-f", str(target)], check=False)
    return installed


def _link(link: Path, target: Path, log) -> None:
    if link.exists() or link.is_symlink():
        return
    link.parent.mkdir(parents=True, exist_ok=True)
    if sys.platform == "win32":
        subprocess.run(["cmd", "/c", "mklink", "/J", str(link), str(target)], check=True, capture_output=True)
    else:
        os.symlink(target, link, target_is_directory=True)
    log(f"Linked {link}")


def install_brand_skill(log) -> None:
    if _brand_dir() is not None:
        return
    git = shutil.which("git")
    if not git:
        log(f"Git is needed to install {BRAND_NAME}: {_fix('git')}")
        return
    dest = Path.home() / ".agents" / "skills" / BRAND_NAME
    if dest.exists():
        log(f"{dest} exists but has no Nocoly logo; check it by hand.")
        return
    log(f"Installing {BRAND_NAME} from {BRAND_REPO}")
    res = subprocess.run([git, "clone", "--quiet", BRAND_REPO, str(dest)])
    if res.returncode != 0:
        log("git clone failed; see the output above.")
        return
    # Codex reads ~/.agents/skills itself; Claude Code and Antigravity get a link when they are installed.
    for agent_home, skills in ((Path.home() / ".claude", "skills"), (Path.home() / ".gemini", "config/skills")):
        if agent_home.is_dir():
            _link(agent_home / skills / BRAND_NAME, dest, log)


def setup(log=print) -> list[dict]:
    install_packages(log)
    if importlib.util.find_spec("fontTools") is not None:
        try:
            B.pick_fonts()
        except B.BrandError:
            install_fonts(log)
    install_brand_skill(log)
    return check()


def report(items: list[dict], out=print) -> bool:
    ready = all(i["ok"] for i in items)
    for i in items:
        out(f"  {'OK     ' if i['ok'] else 'MISSING'}  {i['name']:<27} {i['detail']}")
    if ready:
        out("Ready: the skill has everything it needs.")
        return True
    out("To fix:")
    by_setup = [i["name"] for i in items if not i["ok"] and i["by_setup"]]
    if by_setup:
        out(f"  python scripts/rts.py setup     installs: {', '.join(by_setup)}")
    for i in items:
        if not i["ok"] and not i["by_setup"]:
            out(f"  {i['name']} (system program):  {i['fix']}")
    return False
