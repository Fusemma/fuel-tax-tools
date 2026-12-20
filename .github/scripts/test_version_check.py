"""Tests the version check on throwaway git folders, and on this repository.

    python .github/scripts/test_version_check.py

Prints PASS or FAIL for each test and a count at the end; exit 1 on any FAIL.
"""
import io
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(os.path.dirname(HERE))
CHECK = os.path.join(HERE, "version_check.py")
results = []

TABLE = ("# Tools\n\n| State | Tool | Version | What it does | Download |\n|---|---|---|---|---|\n"
         "| Ohio | [Recap](Ohio/Recap/) | {v} | Adds it up. | [Recap.xlsm](Ohio/Recap/Recap.xlsm) |\n"
         "| Texas | [Matcher](Texas/Credit%20matcher/) | {m} | Matches. | [M.bas](Texas/Credit%20matcher/M.bas) |\n"
         "| Federal | [Templates](Federal/Templates/) | {f} | Fill-ins. | [T.docx](Federal/Templates/T.docx) |\n"
         "| Indiana | [Freight note](Indiana/Freight/) |  | A note. | [note.docx](Indiana/Freight/note.docx) |\n")


def workbook(*texts):
    """A tiny workbook whose shared strings hold the texts; the same texts make the same bytes."""
    buf = io.BytesIO()
    stamp = (2026, 1, 1, 0, 0, 0)
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr(zipfile.ZipInfo("xl/sharedStrings.xml", stamp),
                   "<sst>%s</sst>" % "".join("<si><t>%s</t></si>" % t for t in texts))
        z.writestr(zipfile.ZipInfo("xl/worksheets/sheet1.xml", stamp), "<worksheet><c t=\"s\"><v>0</v></c></worksheet>")
    return buf.getvalue()


def readme(title, v):
    return ("# %s\n\n%s\n\nWhat it does: a thing.\n" % (title, "Version %s" % v if v else "")).encode()


def tool_files(v=1, m=1, f=1, bas_line=None, book=None, table=None):
    return {
        "README.md": (table or TABLE.format(v=v, m=m, f=f)).encode(),
        "Federal/Templates/README.md": readme("Templates", f),
        "Federal/Templates/T.docx": b"PK a template",
        "Ohio/Recap/README.md": readme("Recap", v),
        "Ohio/Recap/Recap.xlsm": book if book is not None else workbook("Paying", "Version %s" % v),
        "Texas/Credit matcher/README.md": readme("Matcher", m),
        "Texas/Credit matcher/M.bas": (bas_line or "' Version %s" % m).encode() + b"\r\nOption Explicit\r\n",
        "Indiana/Freight/README.md": b"# Freight note\n\nA note.\n",
        "Indiana/Freight/note.docx": b"PK not really",
    }


def write(folder, files):
    for path, data in files.items():
        full = os.path.join(folder, *path.split("/"))
        os.makedirs(os.path.dirname(full), exist_ok=True)
        with open(full, "wb") as f:
            f.write(data)


def git(folder, *args):
    subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@t", *args], cwd=folder,
                   capture_output=True, check=True)


def run(files, base_files=None):
    """Writes files to a new folder and runs the check. With base_files, those are
    committed first and the check counts changes from that commit."""
    folder = tempfile.mkdtemp(prefix="version-test-")
    try:
        args = [sys.executable, CHECK, folder]
        if base_files is not None:
            git(folder, "init", "-q")
            write(folder, base_files)
            git(folder, "add", "-A")
            git(folder, "commit", "-qm", "base")
            for name in os.listdir(folder):
                if name != ".git":
                    shutil.rmtree(os.path.join(folder, name)) if os.path.isdir(os.path.join(folder, name)) \
                        else os.remove(os.path.join(folder, name))
            args.append("HEAD")
        write(folder, files)
        if base_files is not None:
            git(folder, "add", "-A")  # a pull request's files are all in git, new ones too
        r = subprocess.run(args, capture_output=True)
        return r.returncode, r.stdout.decode("utf-8", "replace")
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def check(name, ok, out=""):
    results.append(ok)
    print(("PASS " if ok else "FAIL ") + name)
    if not ok and out:
        print("    " + out.strip().replace("\n", "\n    "))


def passes(name, files, base_files=None):
    code, out = run(files, base_files)
    check(name, code == 0, out)


def fails(name, files, why, base_files=None):
    code, out = run(files, base_files)
    check(name, code == 1 and why in out, out)


def main():
    passes("every place says Version 1", tool_files())
    fails("a macro with no version line", tool_files(bas_line="Option Explicit"),
          "M.bas: first line should be ' Version 1")
    fails("a macro on another version than its README", tool_files(bas_line="' Version 2"),
          "M.bas: first line should be ' Version 1")
    fails("a workbook with no version", tool_files(book=workbook("Paying")), "it shows no version")
    fails("a workbook on another version", tool_files(book=workbook("Version 2")), "it shows Version 2")
    fails("a workbook with two versions", tool_files(book=workbook("Version 1", "Version 2")),
          "it shows Version 1, Version 2")
    fails("the top table on another version", tool_files(table=TABLE.format(v=2, m=1, f=1)),
          "the row for Ohio/Recap says Version \"2\"")
    fails("a version in the top table for a folder that isn't a tool",
          tool_files(table=TABLE.format(v=1, m=1, f=1).replace("[Freight note](Indiana/Freight/) |  |",
                                                          "[Freight note](Indiana/Freight/) | 1 |")),
          "the row for Indiana/Freight says Version \"1\", should be \"\"")
    no_row = TABLE.format(v=1, m=1, f=1).splitlines()
    fails("a tool with no row in the top table",
          tool_files(table="\n".join(l for l in no_row if "Matcher" not in l) + "\n"),
          "Texas/Credit matcher has a version but no row")
    fails("no Version column in the top table",
          tool_files(table="| State | Tool |\n|---|---|\n| Ohio | [Recap](Ohio/Recap/) |\n"),
          "no Version column")
    new_tool = tool_files()
    new_tool["Ohio/New/N.bas"] = b"' Version 1\r\n"
    new_tool["Ohio/New/README.md"] = b"# New\n\nWhat it does.\n"
    fails("a folder with a macro and no Version line", new_tool, "Ohio/New: has a macro or workbook")

    old = tool_files()
    bumped = tool_files(m=2)
    bumped["Texas/Credit matcher/M.bas"] += b"' a fix\r\n"
    passes("a changed macro, one more than the base", bumped, old)
    same = tool_files()
    same["Texas/Credit matcher/M.bas"] += b"' a fix\r\n"
    fails("a changed macro, same version as the base", same, "Texas/Credit matcher: 1 file(s) changed", old)
    two = tool_files(m=3)
    two["Texas/Credit matcher/M.bas"] += b"' a fix\r\n"
    fails("a changed macro, two more than the base", two, "goes from 1 to 2; it says 3", old)
    fails("nothing changed but the version went up", tool_files(f=2),
          "Federal/Templates: no file added or changed, so it stays Version 1", old)
    reworded = tool_files()
    reworded["Texas/Credit matcher/README.md"] += b"One more line.\n"
    passes("only the README changed, same version", reworded, old)
    side = tool_files()
    side["Ohio/Recap/notes.txt"] = b"a side note\n"
    side["Ohio/Recap/preview/page.png"] = b"not really a picture"
    side["Ohio/Recap/README.md"] += b"- notes.txt: a side note.\n"
    passes("side files deleted beside a workbook, its README line too, same version", tool_files(), side)
    spare = tool_files()
    spare["Federal/Templates/old.docx"] = b"PK an old template"
    passes("a file deleted, one more as before", tool_files(f=2), spare)
    fails("a file deleted, two more", tool_files(f=3),
          "Federal/Templates: no file added or changed, so it stays Version 1 or goes to 2; it says 3", spare)
    down = tool_files(f=2)
    down["Federal/Templates/old.docx"] = b"PK an old template"
    fails("a file deleted, the version moved down", tool_files(), "stays Version 2 or goes to 3; it says 1", down)
    spare["Texas/Credit matcher/notes.txt"] = b"a side note\n"
    fixed = tool_files(m=2)
    fixed["Texas/Credit matcher/M.bas"] += b"' a fix\r\n"
    passes("a file deleted and the macro beside it changed, one more", fixed, spare)
    unfixed = tool_files()
    unfixed["Texas/Credit matcher/M.bas"] += b"' a fix\r\n"
    fails("a file deleted and the macro beside it changed, same version", unfixed,
          "Texas/Credit matcher: 1 file(s) changed", spare)
    added = tool_files()
    added["Ohio/Recap/notes.txt"] = b"a new note\n"
    fails("a file added, same version", added, "Ohio/Recap: 1 file(s) changed", old)
    unversioned = tool_files()
    unversioned["Texas/Credit matcher/README.md"] = b"# Matcher\n\nWhat it does: a thing.\n"
    unversioned["Texas/Credit matcher/M.bas"] = b"Option Explicit\r\n"
    passes("a base with no versions, every tool to Version 1", tool_files(), unversioned)
    fails("a base with no versions, a tool to Version 2", tool_files(m=2), "goes from none to 1; it says 2",
          unversioned)
    moved = tool_files()
    moved["Texas/Rebill/README.md"] = moved.pop("Texas/Credit matcher/README.md").replace(b"Version 1", b"Version 4")
    moved["Texas/Rebill/M.bas"] = b"' Version 4\r\nOption Explicit\r\n"
    del moved["Texas/Credit matcher/M.bas"]
    moved["README.md"] = TABLE.format(v=1, m=4, f=1).replace("Texas/Credit%20matcher/", "Texas/Rebill/").encode()
    passes("a folder that isn't in the base starts where it likes", moved, old)

    r = subprocess.run([sys.executable, CHECK, REPO], capture_output=True)
    check("this repository", r.returncode == 0, r.stdout.decode("utf-8", "replace"))

    print("%d passed, %d failed" % (results.count(True), results.count(False)))
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
