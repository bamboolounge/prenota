"""Aggiorna le impronte degli script incorporati. Nessuna dipendenza esterna."""
from pathlib import Path
import base64
import hashlib
import re
import sys

ROOT = Path(__file__).resolve().parents[1]
META = '<meta http-equiv="Content-Security-Policy" content="'
CHARSET = '<meta charset="utf-8">'
changed = []
for page in sorted([*ROOT.glob("*.html"), *ROOT.glob("gestionale/*.html")]):
    html = page.read_text(encoding="utf-8")
    if CHARSET not in html:
        raise ValueError(f"{page.name} manca il charset UTF-8")
    source = re.sub(re.escape(META) + r'[^"]*">\n?', "", html)
    hashes = []
    for attrs, body in re.findall(r"<script\b([^>]*)>(.*?)</script>", source, re.S | re.I):
        if "src=" not in attrs and body:
            digest = hashlib.sha256(body.encode()).digest()
            hashes.append("'sha256-" + base64.b64encode(digest).decode() + "'")
    static = page.name in {"drink.html", "privacy.html", "404.html"}
    external = bool(re.search(r'<script\b[^>]*\bsrc=',source,re.I))
    scripts = (["'self'"] if external else []) + hashes
    allowed_scripts = " ".join(scripts) or "'none'"
    rules = [
        "default-src 'self'", "base-uri 'none'", "object-src 'none'",
        "script-src " + allowed_scripts, "worker-src 'none'",
        "script-src-attr 'none'", "style-src 'self' 'unsafe-inline'",
        "img-src 'self' data: blob:", "font-src 'self' data:", "media-src 'self'",
        "connect-src 'none'" if static else "connect-src 'self' https://script.google.com https://script.googleusercontent.com",
        "frame-src 'self'" if 'id="bookFrame"' in source else "frame-src 'none'",
        "form-action 'none'",
    ]
    meta = META + "; ".join(rules) + '">'
    updated = source.replace(CHARSET, CHARSET + "\n" + meta, 1)
    if updated != html:
        changed.append(page.name)
        if "--check" not in sys.argv:
            page.write_text(updated, encoding="utf-8")
if changed and "--check" in sys.argv:
    sys.exit("Aggiornare le impronte con python3 _tools/update_csp.py per " + ", ".join(changed))
