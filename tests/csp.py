"""Trägt die Prüfsummen von Skript und Stil in die Sicherheitsrichtlinie der HTML-Datei ein.
Nach jeder Änderung an rechnungsuebersicht.html ausführen: python tests/csp.py"""
import base64, hashlib, pathlib, re

datei = pathlib.Path(__file__).parent.parent / "rechnungsuebersicht.html"
html = datei.read_text(encoding="utf-8")
for tag in ("script", "style"):
    inhalt = re.search(rf"<{tag}>(.*?)</{tag}>", html, re.S).group(1)
    summe = base64.b64encode(hashlib.sha256(inhalt.encode()).digest()).decode()
    html = re.sub(rf"{tag}-src '[^']*'", f"{tag}-src 'sha256-{summe}'", html, count=1)
datei.write_text(html, encoding="utf-8", newline="\n")
