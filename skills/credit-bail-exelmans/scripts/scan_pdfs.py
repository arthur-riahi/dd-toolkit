#!/usr/bin/env python3
"""
Scanne un dossier de contrats PDF (crédit-bail, LOA, LLD...) et produit :
  - texte/<pdf>.txt   : texte intégral, pages séparées par des marqueurs
  - fiches/<pdf>.md   : fiche de repérage par champ (lignes contenant les mots-clés)
  - inventaire.csv    : une ligne par PDF, avec indicateurs de risque

Usage : python scan_pdfs.py <dossier_pdf> <dossier_travail> [--ocr-dpi 200] [--workers 4]
"""
import argparse
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
KEYWORDS_FILE = HERE.parent / "references" / "mots_cles.json"
MAX_HITS_PER_FIELD = 6
MIN_CHARS_PER_PAGE = 80  # en dessous : page considérée comme scannée -> OCR

IMMAT_RE = re.compile(r"\b([A-HJ-NP-TV-Z]{2})[\s\-]?(\d{3})[\s\-]?([A-HJ-NP-TV-Z]{2})\b")
MONTANT_RE = re.compile(r"\d{1,3}(?:[ .\u00a0\u202f]\d{3})*(?:,\d{2})\s?(?:€|EUR|euros?)", re.I)
DATE_RE = re.compile(r"\b\d{1,2}[/.\-]\d{1,2}[/.\-]\d{2,4}\b")
CONTRAT_RE = re.compile(r"(?:contrat|dossier)\s*(?:n[°o]\.?|num[ée]ro)\s*:?\s*([A-Z0-9][A-Z0-9\-/]{3,})", re.I)
NON_CONTRAT = ["facture", "avis d'échéance", "avis d'echeance", "relevé", "releve", "échéancier", "echeancier"]


def norm(s: str) -> str:
    """Minuscules sans accents, pour une recherche tolérante."""
    s = unicodedata.normalize("NFD", s.lower())
    return "".join(c for c in s if unicodedata.category(c) != "Mn")


# ---------------------------------------------------------------- extraction
def pdftotext_pages(pdf: Path) -> list[str]:
    try:
        out = subprocess.run(["pdftotext", "-layout", str(pdf), "-"],
                             capture_output=True, text=True, timeout=120).stdout
    except Exception:
        return []
    pages = out.split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    return pages


def tessdata_dir() -> tuple[str | None, str]:
    """Retourne (TESSDATA_PREFIX à utiliser, langue). Tente d'ajouter le français."""
    try:
        langs = subprocess.run(["tesseract", "--list-langs"], capture_output=True, text=True).stdout
    except FileNotFoundError:
        return None, ""
    if "fra" in langs.split():
        return None, "fra"
    local = Path.home() / ".tessdata_cb"
    if (local / "fra.traineddata").exists():
        return str(local), "fra"
    # Tentative de téléchargement du modèle français (peut échouer selon le réseau)
    try:
        sys_dir = re.search(r'"(.+?)"', langs)
        local.mkdir(exist_ok=True)
        if sys_dir:
            for f in Path(sys_dir.group(1)).glob("*.traineddata"):
                shutil.copy(f, local / f.name)
        url = "https://raw.githubusercontent.com/tesseract-ocr/tessdata_fast/main/fra.traineddata"
        urllib.request.urlretrieve(url, local / "fra.traineddata")
        return str(local), "fra"
    except Exception:
        return None, "eng"


def redresser(img: Path, env: dict) -> int:
    """Détecte l'orientation d'une page scannée (tesseract OSD) et la redresse si besoin."""
    try:
        osd = subprocess.run(["tesseract", str(img), "-", "--psm", "0"],
                             capture_output=True, text=True, env=env, timeout=60).stdout
        rot = int(re.search(r"Rotate:\s*(\d+)", osd).group(1))
        conf = float(re.search(r"Orientation confidence:\s*([\d.]+)", osd).group(1))
    except Exception:
        return 0
    if rot and conf >= 1.5:
        from PIL import Image
        Image.open(img).rotate(-rot, expand=True).save(img)
        return rot
    return 0


def ocr_pages(pdf: Path, dpi: int, page_numbers: list[int]) -> dict[int, str]:
    prefix, lang = tessdata_dir()
    if not lang:
        return {}
    env = dict(os.environ)
    if prefix:
        env["TESSDATA_PREFIX"] = prefix
    res = {}
    with tempfile.TemporaryDirectory() as tmp:
        for p in page_numbers:
            base = Path(tmp) / f"p{p}"
            subprocess.run(["pdftoppm", "-r", str(dpi), "-f", str(p), "-l", str(p),
                            "-png", "-singlefile", str(pdf), str(base)],
                           capture_output=True, timeout=180)
            img = base.with_suffix(".png")
            if not img.exists():
                continue
            redresser(img, env)
            out = subprocess.run(["tesseract", str(img), "-", "-l", lang, "--psm", "6"],
                                 capture_output=True, text=True, env=env, timeout=300).stdout
            res[p] = out
    return res


def extract_text(pdf: Path, dpi: int) -> tuple[list[str], str]:
    pages = pdftotext_pages(pdf)
    if not pages:
        try:
            n = int(re.search(r"Pages:\s+(\d+)",
                              subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True).stdout).group(1))
        except Exception:
            n = 0
        pages = [""] * n
    weak = [i + 1 for i, t in enumerate(pages) if len(t.strip()) < MIN_CHARS_PER_PAGE]
    if not weak:
        return pages, "texte"
    ocr = ocr_pages(pdf, dpi, weak)
    for p, t in ocr.items():
        pages[p - 1] = t
    method = "ocr" if len(weak) == len(pages) else "mixte"
    return pages, method


# ---------------------------------------------------------------- repérage
def find_hits(pages: list[str], keywords: list[str]) -> list[tuple[int, str]]:
    kws = [norm(k) for k in keywords]
    hits, seen = [], set()
    for pno, page in enumerate(pages, start=1):
        lines = page.splitlines()
        for i, line in enumerate(lines):
            nl = norm(line)
            if not nl.strip():
                continue
            if any(re.search(r"(?<![a-z])" + re.escape(k) + r"(?![a-z])", nl) for k in kws):
                ctx = " ⏎ ".join(l.strip() for l in lines[max(0, i - 1): i + 2] if l.strip())
                key = norm(ctx)
                if key in seen:
                    continue
                seen.add(key)
                hits.append((pno, re.sub(r"\s{2,}", "  ", ctx)))
                if len(hits) >= MAX_HITS_PER_FIELD:
                    return hits
    return hits


def scan_one(pdf: Path, work: Path, keywords: dict, dpi: int) -> dict:
    pages, method = extract_text(pdf, dpi)
    stem = pdf.stem
    full = "\n".join(f"===== PAGE {i} =====\n{t}" for i, t in enumerate(pages, start=1))
    (work / "texte" / f"{stem}.txt").write_text(full, encoding="utf-8")

    alltext = "\n".join(pages)
    immats = sorted({"-".join(m) for m in IMMAT_RE.findall(alltext.upper())})
    contrats = sorted({m.upper() for m in CONTRAT_RE.findall(alltext)})
    montants = MONTANT_RE.findall(alltext)[:20]
    dates = DATE_RE.findall(alltext)[:20]

    md = [f"# Fiche de repérage — {pdf.name}",
          f"Pages : {len(pages)} · Méthode : {method} · Caractères : {len(alltext)}", ""]
    found = 0
    for field, kws in keywords.items():
        hits = find_hits(pages, kws)
        found += bool(hits)
        md.append(f"## {field}")
        if hits:
            md += [f"- p.{p} : {t}" for p, t in hits]
        else:
            md.append("- (aucune occurrence)")
        md.append("")
    md += ["## Motifs détectés",
           f"- Immatriculations : {', '.join(immats) or '—'}",
           f"- N° contrat/dossier : {', '.join(contrats) or '—'}",
           f"- Montants (20 premiers) : {' | '.join(montants) or '—'}",
           f"- Dates (20 premières) : {' | '.join(dates) or '—'}"]
    (work / "fiches" / f"{stem}.md").write_text("\n".join(md), encoding="utf-8")

    nt = norm(alltext[:3000])
    risques = []
    if len(alltext.strip()) < 200:
        risques.append("texte quasi vide (OCR à vérifier)")
    if len(immats) > 1:
        risques.append(f"{len(immats)} immatriculations : PDF multi-contrats ?")
    if len(contrats) > 1:
        risques.append(f"{len(contrats)} n° de contrat : PDF multi-contrats ?")
    if any(norm(k) in nt for k in NON_CONTRAT) and "contrat" not in nt:
        risques.append("document non contractuel ?")
    if found < len(keywords) // 2:
        risques.append("peu de mots-clés trouvés")
    return {"fichier": pdf.name, "pages": len(pages), "methode": method,
            "caracteres": len(alltext), "champs_reperes": f"{found}/{len(keywords)}",
            "immatriculations": " ".join(immats), "risques": " ; ".join(risques)}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("dossier_pdf")
    ap.add_argument("dossier_travail")
    ap.add_argument("--ocr-dpi", type=int, default=200)
    ap.add_argument("--workers", type=int, default=4)
    a = ap.parse_args()

    src, work = Path(a.dossier_pdf), Path(a.dossier_travail)
    (work / "texte").mkdir(parents=True, exist_ok=True)
    (work / "fiches").mkdir(parents=True, exist_ok=True)
    keywords = json.loads(KEYWORDS_FILE.read_text(encoding="utf-8"))

    pdfs = sorted(p for p in src.rglob("*") if p.suffix.lower() == ".pdf")
    if not pdfs:
        sys.exit(f"Aucun PDF trouvé dans {src}")
    import time
    from concurrent.futures import ThreadPoolExecutor
    t0 = time.time()
    tessdata_dir()  # prépare le modèle OCR français une seule fois avant le parallélisme

    def job(pdf):
        try:
            return scan_one(pdf, work, keywords, a.ocr_dpi)
        except Exception as e:
            return {"fichier": pdf.name, "pages": "", "methode": "erreur", "caracteres": 0,
                    "champs_reperes": "", "immatriculations": "", "risques": f"erreur : {e}"}

    with ThreadPoolExecutor(max_workers=a.workers) as ex:
        rows = list(ex.map(job, pdfs))
    for r in rows:
        print(f"{r['fichier']} — {r['methode']} {r['risques']}")

    # un seul fichier regroupant toutes les fiches : une lecture au lieu d'une par PDF
    with open(work / "fiches_toutes.md", "w", encoding="utf-8") as f:
        for pdf in pdfs:
            fp = work / "fiches" / f"{pdf.stem}.md"
            if fp.exists():
                f.write(fp.read_text(encoding="utf-8") + "\n\n---\n\n")
    print(f"Durée du scan : {time.time() - t0:.0f} s")

    with open(work / "inventaire.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()), delimiter=";")
        w.writeheader()
        w.writerows(rows)
    a_revoir = sum(1 for r in rows if r["risques"])
    print(f"\n{len(rows)} PDF scannés, {a_revoir} avec un risque signalé. Inventaire : {work/'inventaire.csv'}")


if __name__ == "__main__":
    main()
