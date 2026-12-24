"""Holiday NAV's data files are UTF-8, and the pipeline says so every time it opens one.

Found Dec-2026: portfolios-nov.csv.gz was written on Windows, where Python's
text files default to the machine's code page (cp1252), not UTF-8. Four names
in it carried that code page's bytes -- a non-breaking space (0xA0) in "Veeva
Systems Inc.", "Rossell Techsys Ltd." and "Solstice Advanced Materials Inc",
and a curly apostrophe (0x92) in "O'Reilly Automotive Inc." -- and every
reader on Linux, where the nightly runs, died on the first of them with a
UnicodeDecodeError inside load_book: the bundle tests errored, and the night's
holiday NAV build would have too. On the machine that wrote it the file read
back fine, which is how it got committed.

Two checks, one for each way it can come back: a data file that is not UTF-8
(however it got here), and an open() or gzip.open() in text mode with no
encoding, which writes such a file the next time it runs on Windows.
"""
import ast
import gzip
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "datadump", "holiday-nav")
PIPELINE = os.path.join(ROOT, "pipeline")
TEXT = (".csv", ".csv.gz", ".txt", ".json")


def test_every_holiday_nav_data_file_is_utf8():
    bad = []
    for folder, _, files in os.walk(DATA):
        for f in files:
            if not f.endswith(TEXT):
                continue
            p = os.path.join(folder, f)
            with (gzip.open(p) if p.endswith(".gz") else open(p, "rb")) as fh:
                raw = fh.read()
            try:
                raw.decode("utf-8")
            except UnicodeDecodeError as e:
                bad.append(f"{os.path.relpath(p, ROOT)}: byte {raw[e.start]:#04x} at {e.start}, "
                           f"near {raw[max(0, e.start - 30):e.start + 10]!r}")
    assert not bad, "not UTF-8 (written on Windows without encoding='utf-8'?):\n" + "\n".join(bad)


def _opens_without_encoding(src):
    """(line, call) of each open() / gzip.open() in text mode that names no
    encoding. A mode the source does not spell out as a literal is skipped,
    as is gzip.open's own default, which is binary."""
    out = []
    for node in ast.walk(ast.parse(src)):
        if not isinstance(node, ast.Call):
            continue
        f = node.func
        if isinstance(f, ast.Name) and f.id == "open":
            gz = False
        elif isinstance(f, ast.Attribute) and f.attr == "open" and isinstance(f.value, ast.Name) \
                and f.value.id == "gzip":
            gz = True
        else:
            continue
        if any(k.arg == "encoding" for k in node.keywords):
            continue
        mode = node.args[1] if len(node.args) >= 2 else next((k.value for k in node.keywords if k.arg == "mode"),
                                                               None)
        if mode is None:
            if gz:
                continue
        elif not isinstance(mode, ast.Constant) or "b" in mode.value or (gz and "t" not in mode.value):
            continue
        out.append((node.lineno, ast.unparse(node)))
    return out


def test_the_pipeline_opens_every_text_file_as_utf8():
    missing = []
    for f in sorted(os.listdir(PIPELINE)):
        if f.startswith("holiday_nav") and f.endswith(".py"):
            with open(os.path.join(PIPELINE, f), encoding="utf-8") as fh:
                missing += [f"pipeline/{f}:{ln}: {call}" for ln, call in _opens_without_encoding(fh.read())]
    assert not missing, "add encoding='utf-8':\n" + "\n".join(missing)


def test_the_check_sees_what_it_is_meant_to():
    src = ('open(p)\nopen(p, "w", newline="")\ngzip.open(p, "rt")\n'
           'open(p, "rb")\ngzip.open(p)\ngzip.open(p, "wb")\nopen(p, encoding="utf-8")\nopen(p, mode)\n')
    assert [ln for ln, _ in _opens_without_encoding(src)] == [1, 2, 3]
