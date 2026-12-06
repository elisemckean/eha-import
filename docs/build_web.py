#!/usr/bin/env python
"""Build web/index.html: the template with the two synthetic example workbooks embedded (base64).

The examples come from make_examples.py (fixed random seeds, so every build embeds the same data).
Run from the package folder:  python web/build_web.py
"""
import base64
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
import make_examples  # noqa: E402


def main():
    with tempfile.TemporaryDirectory() as tmp:
        make_examples.main(tmp)
        wide = base64.b64encode((Path(tmp) / "example_wide_EHA.xlsx").read_bytes()).decode()
        stacked = base64.b64encode((Path(tmp) / "example_stacked_EHA.xlsx").read_bytes()).decode()
    html = (HERE / "template.html").read_text()
    assert html.count("__WIDE_B64__") == 1 and html.count("__STACKED_B64__") == 1
    html = html.replace("__WIDE_B64__", wide).replace("__STACKED_B64__", stacked)
    (HERE / "index.html").write_text(html)
    print(f"wrote {HERE / 'index.html'} ({len(html) // 1024} KB)")


if __name__ == "__main__":
    main()
