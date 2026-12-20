"""The version check: every tool here shows one version number, the same
in every place, and a pull request that changes a tool adds one to it.

    python .github/scripts/version_check.py [folder] [base]

A tool is a folder whose README.md has a line that says only "Version N"
in its first five lines. A folder with a .bas, .xlsx or .xlsm in it and
no such line fails, so a new tool can't skip it. For each tool:
- each .bas in the folder starts with the line "' Version N";
- each .xlsx and .xlsm in the folder holds the words "Version N", and no
  other version;
- the top README.md's table has a row that links to the folder, and its
  Version column says N on every such row. A row for a folder that
  isn't a tool leaves it empty.

With a base (a commit; a pull request passes the main branch it merges
into), a tool with any file other than its README.md added or changed
since the base must be one more than the base's number, or 1 if the
base's README had none. A deleted file doesn't need one: a tool with files
only deleted may keep the base's number or go up one. Keeping it means
its workbook isn't saved again just to show a new number. A tool with
nothing changed but its README keeps the base's number. A folder that
isn't in the base can start at any number.

Prints each problem; exit 1 on any.
"""
import pathlib
import re
import subprocess
import sys
import urllib.parse
import zipfile

VERSION_LINE = re.compile(r"^Version (\d+)\s*$")
CELL_TEXT = re.compile(r">\s*Version (\d+)\s*<")
WORKBOOKS = (".xlsx", ".xlsm")
TOOL_FILES = (".bas",) + WORKBOOKS


def readme_version(text):
    """The N in a "Version N" line in a README's first five lines, else None."""
    for line in text.splitlines()[:5]:
        m = VERSION_LINE.match(line.strip())
        if m:
            return int(m.group(1))
    return None


def workbook_versions(path):
    """Every N in a cell that says "Version N", in any tab of the workbook."""
    found = set()
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name == "xl/sharedStrings.xml" or (name.startswith("xl/worksheets/") and name.endswith(".xml")):
                found |= {int(n) for n in CELL_TEXT.findall(z.read(name).decode("utf-8", "replace"))}
    return found


def table_rows(text):
    """(folder, version cell) for each row of the top README's tool table."""
    rows, col = [], None
    for line in text.splitlines():
        if not line.startswith("|"):
            col = None
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if col is None:
            col = cells.index("Version") if "Version" in cells else -1
            continue
        if col < 0 or set(line) <= set("|-: "):
            continue
        link = re.search(r"\]\(([^)]+)/\)", line)
        if link:
            rows.append((urllib.parse.unquote(link.group(1)), cells[col] if col < len(cells) else ""))
    return rows, col


def git(root, *args):
    r = subprocess.run(["git", *args], cwd=root, capture_output=True, text=True, encoding="utf-8")
    return r.returncode, r.stdout


def main():
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    root = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else ".").resolve()
    base = sys.argv[2] if len(sys.argv) > 2 else None
    problems, tools = [], {}

    for folder in sorted(p for p in root.rglob("*") if p.is_dir() and ".git" not in p.relative_to(root).parts):
        rel = folder.relative_to(root).as_posix()
        files = sorted(p for p in folder.iterdir() if p.is_file())
        readme = folder / "README.md"
        n = readme_version(readme.read_text("utf-8", "replace")) if readme.is_file() else None
        if n is None:
            if any(p.suffix.lower() in TOOL_FILES for p in files):
                problems.append(f"{rel}: has a macro or workbook but its README.md has no Version line "
                                "(line 3, just \"Version 1\" for a new tool)")
            continue
        tools[rel] = n
        for p in files:
            if p.suffix.lower() == ".bas":
                first = p.read_text("utf-8", "replace").splitlines()[:1]
                if not first or first[0].strip() != f"' Version {n}":
                    problems.append(f"{rel}/{p.name}: first line should be ' Version {n}, "
                                    f"it is {first[0].strip() if first else 'empty'}")
            elif p.suffix.lower() in WORKBOOKS:
                try:
                    found = workbook_versions(p)
                except (zipfile.BadZipFile, OSError):
                    problems.append(f"{rel}/{p.name}: will not open, so its version can't be read")
                    continue
                if found != {n}:
                    said = ", ".join(f"Version {v}" for v in sorted(found)) or "no version"
                    problems.append(f"{rel}/{p.name}: should show Version {n} on a tab; it shows {said}")

    top = root / "README.md"
    rows, col = table_rows(top.read_text("utf-8", "replace")) if top.is_file() else ([], -1)
    if col is None or col < 0:
        problems.append("README.md: the tool table has no Version column")
    else:
        listed = set()
        for folder, cell in rows:
            listed.add(folder)
            want = str(tools[folder]) if folder in tools else ""
            if cell != want:
                problems.append(f"README.md: the row for {folder} says Version \"{cell}\", "
                                f"should be \"{want}\"")
        for folder in sorted(set(tools) - listed):
            problems.append(f"README.md: {folder} has a version but no row in the tool table")

    if base:
        code, _ = git(root, "rev-parse", "--verify", "--quiet", base + "^{commit}")
        if code:
            problems.append(f"the base {base} isn't a commit here, so changes can't be counted")
        else:
            for rel, n in tools.items():
                code, old = git(root, "show", f"{base}:{rel}/README.md")
                if code:
                    continue  # a new folder can start at any number
                was = readme_version(old)
                _, out = git(root, "diff", "--name-only", "--diff-filter=d", base, "--", rel + "/")
                changed = [f for f in out.splitlines() if f and f != rel + "/README.md"]
                _, out = git(root, "diff", "--name-only", "--diff-filter=D", base, "--", rel + "/")
                gone = [f for f in out.splitlines() if f]
                if changed:
                    want = (was or 0) + 1
                    if n != want:
                        problems.append(f"{rel}: {len(changed)} file(s) changed, so its version goes from "
                                        f"{was or 'none'} to {want}; it says {n}")
                elif was is not None and n != was and not (gone and n == was + 1):
                    problems.append(f"{rel}: no file added or changed, so it stays Version {was}"
                                    + (f" or goes to {was + 1}" if gone else "") + f"; it says {n}")

    for p in problems:
        print(p)
    print(f"{len(tools)} tools, {len(problems)} problem(s)")
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
