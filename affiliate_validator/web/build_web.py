"""Inline SheetJS into the template -> AffiliateValidator.html (one offline file).
usage: python build_web.py path/to/xlsx.full.min.js   (from: npm pack xlsx@0.18.5)"""
import sys
from pathlib import Path

here = Path(__file__).parent
lib = Path(sys.argv[1]).read_text(encoding="utf-8")
assert "</script" not in lib.lower(), "library contains a closing script tag"
html = (here / "validator.template.html").read_text(encoding="utf-8").replace("/*__SHEETJS__*/", lib, 1)
out = here / "AffiliateValidator.html"
out.write_text(html, encoding="utf-8")
print(out, f"{out.stat().st_size / 1e6:.2f} MB")
