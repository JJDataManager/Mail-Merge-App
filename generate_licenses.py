"""Collects the licence texts of the third-party code bundled into the exe
and writes them to a single text file (default: THIRD_PARTY_LICENSES.txt).

Run by build_exe.bat after the build. Needs no extra packages.
Usage: python generate_licenses.py [output_path]
"""
import importlib.metadata as md
import os
import re
import sys

# Python packages that end up inside the exe (add more here if you add libraries later)
PACKAGES = ["pywin32", "pyinstaller"]

LICENSE_FILE = re.compile(r"(^|[\\/])(licen[sc]e|copying|notice)[^\\/]*$", re.IGNORECASE)
BAR = "=" * 78


def read_text(path):
    with open(path, "rb") as f:
        return f.read().decode("utf-8", errors="replace").strip()


def unique_texts(items):
    """items: list of (label, text). Drops entries with identical text."""
    seen, result = set(), []
    for label, text in items:
        key = re.sub(r"\s+", " ", text)
        if text and key not in seen:
            seen.add(key)
            result.append((label, text))
    return result


def package_section(name):
    """Returns (section_text, found_license_text)."""
    try:
        dist = md.distribution(name)
    except md.PackageNotFoundError:
        return f"{BAR}\n{name}\n{BAR}\nNOT INSTALLED - licence could not be collected.\n", False

    meta = dist.metadata
    lines = [BAR, f"{meta.get('Name', name)} {meta.get('Version', '')}".strip(), BAR]
    homepage = meta.get("Home-page")
    if not homepage:
        for url in meta.get_all("Project-URL") or []:
            homepage = url.split(",", 1)[-1].strip()
            break
    if homepage:
        lines.append(f"Homepage: {homepage}")
    declared = meta.get("License-Expression") or meta.get("License") or ""
    if declared and len(declared) < 100:
        lines.append(f"Declared licence: {declared.strip()}")
    lines.append("")

    items = []
    for f in dist.files or []:
        if LICENSE_FILE.search(str(f)):
            path = dist.locate_file(f)
            if os.path.isfile(path):
                items.append((str(f), read_text(path)))
    items = unique_texts(items)

    if not items:
        lines.append("NO LICENCE FILE FOUND in the installed package - add the licence text manually.")
        return "\n".join(lines) + "\n", False

    for label, text in items:
        lines.append(f"--- {label} ---")
        lines.append(text)
        lines.append("")
    return "\n".join(lines), True


def python_section():
    path = os.path.join(sys.base_prefix, "LICENSE.txt")
    header = [BAR, f"Python {sys.version.split()[0]} (and the tkinter module)", BAR,
              "Homepage: https://www.python.org", ""]
    if os.path.isfile(path):
        return "\n".join(header + [read_text(path), ""]), True
    return "\n".join(header + ["LICENSE.txt not found in the Python install - add the licence text manually.", ""]), False


def tcl_tk_section():
    """Tcl/Tk is bundled with tkinter; its licence ships in Python's tcl folder on Windows."""
    items = []
    tcl_dir = os.path.join(sys.base_prefix, "tcl")
    for folder, _dirs, files in os.walk(tcl_dir):
        for name in files:
            if name.lower() in ("license.terms", "license", "license.txt"):
                path = os.path.join(folder, name)
                items.append((os.path.relpath(path, sys.base_prefix), read_text(path)))
    items = unique_texts(items)
    header = [BAR, "Tcl/Tk (bundled with tkinter)", BAR, "Homepage: https://www.tcl-lang.org", ""]
    if not items:
        return "\n".join(header + ["Licence file not found - add the Tcl/Tk licence text manually.", ""]), False
    body = []
    for label, text in items:
        body += [f"--- {label} ---", text, ""]
    return "\n".join(header + body), True


def main(output_path="THIRD_PARTY_LICENSES.txt", packages=None):
    sections, problems = [], []

    for name in (packages or PACKAGES):
        text, ok = package_section(name)
        sections.append(text)
        if not ok:
            problems.append(name)

    for label, builder in (("Python", python_section), ("Tcl/Tk", tcl_tk_section)):
        text, ok = builder()
        sections.append(text)
        if not ok:
            problems.append(label)

    intro = (
        "THIRD-PARTY LICENCES\n"
        "This software includes the following third-party components.\n\n"
    )
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(intro + "\n".join(sections))

    print(f"Wrote {output_path}")
    if problems:
        print("WARNING: licence text missing for: " + ", ".join(problems))
        print("Check the output file and add those licences manually before shipping.")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1] if len(sys.argv) > 1 else "THIRD_PARTY_LICENSES.txt"))
