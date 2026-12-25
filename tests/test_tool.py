"""Prüft das Tool mit ausschließlich erfundenen Rechnungen.
Benötigt: pip install python-docx openpyxl playwright, dazu LibreOffice und Google Chrome."""
import pathlib, re, subprocess, tempfile, zipfile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook
from playwright.sync_api import sync_playwright

HTML = pathlib.Path(__file__).parent.parent / "rechnungsuebersicht.html"
DIAG = "Diagnosen: J06.9 Akute Infektion der oberen Atemwege, M54.5 Kreuzschmerz"

def tabelle(d, zeilen):
    t = d.add_table(rows=0, cols=len(zeilen[0]))
    for z in zeilen:
        for c, w in zip(t.add_row().cells, z):
            teile = w.split("\n"); c.text = teile[0]
            for x in teile[1:]: c.add_paragraph(x)

def a(p, name, datum, betrag, nr, extra=""):
    """Briefvorlage mit Patientenzeile"""
    d = Document(); d.sections[0].header.paragraphs[0].text = "Praxis Dr. med. Erika Beispiel\tHauptstraße 1, 10115 Berlin"
    for x in ["Frau", "Petra Versand", "Musterweg 5", "10115 Berlin", "", f"Rechnungsnummer: {nr}\tRechnungsdatum: {datum}",
              f"Patient: {name}, geb. 01.02.1980", DIAG, extra, "Sehr geehrte Damen und Herren,"]: d.add_paragraph(x)
    tabelle(d, [["Datum", "Ziffer", "Leistung", "Faktor", "Betrag"], ["02.01.2026", "1", "Beratung", "2,30", "10,72"],
                ["02.01.2026", "5", "Untersuchung", "2,30", "10,72"], ["", "", "Rechnungsbetrag", "", betrag]])
    d.add_paragraph("Bitte überweisen Sie bis zum 28.02.2027."); d.save(p)

def b(p, name, datum, betrag, nr):
    """Tabellenvorlage: Adresse links, Kopfdaten rechts, Werte unter der Beschriftung"""
    d = Document()
    tabelle(d, [[f"Herrn\n{name}\nAm Hang 7a\n20095 Hamburg", "Praxis am Hang\nTel. 040 123456"]])
    d.add_paragraph("RECHNUNG")
    tabelle(d, [["Rechnungs-Nr.", "Rechnungsdatum", "Fällig am"], [nr, datum, "30.12.2026"]])
    d.add_paragraph(DIAG)
    tabelle(d, [["Zwischensumme", "99,00 €"], ["Gesamtbetrag", betrag]]); d.save(p)

def c(p, vor, nach, datum, betrag):
    """Schlichte Vorlage: Ort und Datum, Summe mit Tabulator"""
    d = Document()
    for x in [f"Name: {nach}", f"Vorname: {vor}", "Geburtsdatum: 05.06.1971", f"München, den {datum}", DIAG, "Behandlung am 03.03.2026\t80,00 €", f"Summe:\t{betrag}"]: d.add_paragraph(x)
    d.save(p)

def datumsfeld(p):
    d = Document(); d.add_paragraph("Patientin: Frau Dr. Clara von der Heide"); q = d.add_paragraph("Rechnungsdatum: ")
    def r(kind=None, instr=None, text=None):
        run = q.add_run(text or "")
        if kind: e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind); run._r.append(e)
        if instr: e = OxmlElement("w:instrText"); e.text = instr; run._r.append(e)
    r("begin"); r(instr=' DATE \\@ "dd.MM.yyyy" '); r("separate"); r(text="11.11.2026"); r("end")
    d.add_paragraph("Rechnungsbetrag: 55,00 €"); d.save(p)

def excel(p):
    """Leistungstabelle als eingebettete Excel-Tabelle"""
    d = Document()
    for x in ["Behandelte Person: Vera Muster", "Rechnungsdatum: 20.01.2026", DIAG, "Bitte überweisen Sie den Rechnungsbetrag bis 04.02.2026"]: d.add_paragraph(x)
    d.save(p); w = Workbook(); x = p.with_suffix(".xlsx")
    for z in [["Datum", "Leistung", "Faktor", "Betrag"], [None, "Beratung", 2.3, 10.72], [None, None, "Rechnungsbetrag:", 571.57]]: w.active.append(z)
    w.save(x)
    with zipfile.ZipFile(p, "a") as f: f.write(x, "word/embeddings/tabelle.xlsx")
    x.unlink()

def erzeugen(o):
    alt = o / "alt"; alt.mkdir()
    a(o/"a1.docx", "Anna Müller", "15.01.2026", "1.234,56 €", "R-1")
    a(alt/"a2.docx", "Müller, Anna", "3. März 2026", "65,44 €", "R-2")
    a(o/"a3.docx", "Anna Müller", "15.01.2025", "500,00 €", "R-3")
    a(o/"a4_doppelt.docx", "Anna Müller", "15.01.2026", "1.234,56 €", "R-1")
    a(o/"a5_storno.docx", "Anna Müller", "20.01.2026", "10,00 €", "R-5", "Stornorechnung")
    b(o/"b1.docx", "Bernd Ärmel", "10.02.2026", "119,00 €", "2026/17")
    b(alt/"b2.docx", "Bernd Ärmel", "11.04.2026", "EUR 80,00", "2026/18")
    c(o/"c1.docx", "Zoe", "Zander", "31.12.2026", "80,00 €")
    c(alt/"c2.docx", "Zoe", "Zander", "01.01.2026", "20,50 €")
    datumsfeld(o/"d1.docx"); datumsfeld(alt/"d2.docx"); excel(o/"e1.docx")
    (o/"kaputt.doc").write_bytes(b"\xd0\xcf\x11\xe0 kein Word"); (o/"text.docx").write_text("kein Word")
    subprocess.run(["soffice", "--headless", "--convert-to", "doc:MS Word 97", "--outdir", o, *alt.glob("*.docx")], check=True, capture_output=True)
    return sorted(f for f in o.iterdir() if f.suffix in (".doc", ".docx"))

def main():
    with tempfile.TemporaryDirectory() as t, sync_playwright() as pw:
        o = pathlib.Path(t); dateien = erzeugen(o)
        br = pw.chromium.launch(channel="chrome"); s = br.new_page(accept_downloads=True, viewport={"width": 1180, "height": 1500})
        netz, fehler = [], []
        s.on("request", lambda r: netz.append(r.url)); s.on("pageerror", lambda e: fehler.append(str(e)))
        s.on("console", lambda m: m.type == "error" and fehler.append(m.text))
        s.goto(HTML.as_uri())
        s.set_input_files("#fDatei", dateien); s.get_by_text("Word-Dateien gelesen").wait_for()
        z = {}
        for tr in s.query_selector_all("#zeilen tr"):
            i = [x.input_value() for x in tr.query_selector_all("input")]
            z[tr.query_selector("td").inner_text()] = (i[0], i[2], i[3], tr.query_selector("td:nth-child(6)").inner_text())
        for k, v in sorted(z.items()): print(k, v)
        soll = {"a1.docx": ("Müller, Anna", "2026-01-15", "1.234,56", "Erkannt"), "a2.doc": ("Müller, Anna", "2026-03-03", "65,44", "Erkannt"),
                "a3.docx": ("Müller, Anna", "2025-01-15", "500,00", "Erkannt"),
                "b1.docx": ("Ärmel, Bernd", "2026-02-10", "119,00", "Erkannt"), "b2.doc": ("Ärmel, Bernd", "2026-04-11", "80,00", "Erkannt"),
                "c2.doc": ("Zander, Zoe", "2026-01-01", "20,50", "Erkannt"), "e1.docx": ("Muster, Vera", "2026-01-20", "571,57", "Erkannt")}
        for k, v in soll.items(): assert z[k] == v, (k, z[k])
        assert z["c1.docx"][:3] == ("Zander, Zoe", "2026-12-31", "80,00")
        for k, w in {"a4_doppelt.docx": "doppelt", "a5_storno.docx": "Storno", "d1.docx": "automatisches", "d2.doc": "automatisches", "kaputt.doc": "Fehlt", "text.docx": "Fehlt"}.items():
            assert w in z[k][3], (k, z[k])
        assert z["d1.docx"][0] == z["d2.doc"][0] == "von der Heide, Clara"
        assert s.is_disabled("#export")
        s.screenshot(path="/tmp/tool1.png", full_page=True)

        def zeile(n): return s.locator("#zeilen tr", has=s.get_by_text(n, exact=True))
        for n in ["a4_doppelt.docx", "a5_storno.docx", "kaputt.doc", "text.docx", "d1.docx"]: zeile(n).get_by_role("button", name="Ausschließen").click()
        # Datum ändern und direkt auf eine andere Schaltfläche klicken
        zeile("d2.doc").locator("input").nth(2).fill("2026-05-05")
        if zeile("c1.docx").get_by_role("button", name="Geprüft").is_visible(): zeile("c1.docx").get_by_role("button", name="Geprüft").click()
        s.locator("h1").click()
        assert s.is_enabled("#export"), s.inner_text("#sperre")
        s.screenshot(path="/tmp/tool2.png", full_page=True)
        with s.expect_download() as d: s.click("#export")
        ziel = pathlib.Path("/tmp") / d.value.suggested_filename; d.value.save_as(ziel)
        doc = Document(ziel); namen = [p.text for p in doc.paragraphs if p.style.name == "Heading 1"]
        assert namen == ["Ärmel, Bernd", "Müller, Anna", "Muster, Vera", "von der Heide, Clara", "Zander, Zoe"], namen
        summen = [t.rows[-1].cells[1].text for t in doc.tables]
        assert summen == ["199,00 €", "1.800,00 €", "571,57 €", "55,00 €", "100,50 €"], summen
        assert any("2.726,07 €" in p.text for p in doc.paragraphs)
        xml = subprocess.run(["unzip", "-p", ziel], capture_output=True, text=True).stdout
        for tabu in ["J06", "M54", "Infektion", "1980", "Musterweg", ".docx"]: assert tabu not in xml.replace("a4_doppelt", ""), tabu
        assert "J06" not in s.content() and "Infektion" not in s.content()
        with s.expect_download() as d: s.get_by_role("button", name="Nur diesen Patienten als Word").nth(1).click()
        d.value.save_as("/tmp/einzel.docx"); e = Document("/tmp/einzel.docx")
        assert [p.text for p in e.paragraphs if p.style.name == "Heading 1"] == ["Müller, Anna"]
        # Netzwerksperre
        assert s.evaluate("fetch('https://example.com').then(()=>'offen',()=>'gesperrt')") == "gesperrt"
        netz = [u for u in netz if not u.startswith(("file:", "blob:"))]
        assert not netz, netz
        assert not [f for f in fehler if "example.com" not in f and "Fetch API" not in f and "Failed to fetch" not in f], fehler
        print("Alle Prüfungen bestanden:", ziel); br.close()

main()
