#!/usr/bin/env python3
"""Welke verzekeraars noemen een term (standaard: ADHD) in hun polisvoorwaarden?

Leest output/*.md (resultaat van Convert-PdfToMd.ps1). Verzekeraar komt uit de bestandsnaam
(<id>__...), die Get-Polisvoorwaarden.py zo aanmaakt. Verzekeraars uit insurers.yaml zonder
enig document staan als 'geen data' in het rapport, NIET als 'noemt ADHD niet'.

  python Find-InPolissen.py                  # rapport in polissen/rapport-adhd.{md,csv}
  python Find-InPolissen.py --context 200 --md-dir output
"""
import argparse, csv, json, re, sys
from collections import defaultdict
from pathlib import Path
import yaml

ROOT = Path(__file__).resolve().parent
# (categorie, regex). ADD is hoofdlettergevoelig (anders matcht Engels 'add').
TERMS = [
    ("direct",  re.compile(r"\bADHD\b|\bADD\b|ADHD-|aandachtstekort(?:stoornis)?|hyperactiviteit", 0)),
    ("direct",  re.compile(r"aandachtstekort|hyperactiv", re.I)),
    ("verwant", re.compile(r"methylfenidaat|ritalin|concerta|dexamfetamine|atomoxetine|\bautisme\b|\bASS\b", re.I)),
]
CASE_SENSITIVE = re.compile(r"\bADHD\b|\bADD\b|ADHD-")


def scan(text: str, ctx: int):
    seen = set()
    for cat, rx in TERMS:
        for m in rx.finditer(text):
            # ADHD/ADD alleen als echte hoofdletters
            if m.group(0).lower() in ("adhd", "add") and not CASE_SENSITIVE.fullmatch(m.group(0).rstrip("-")):
                continue
            key = (m.start() // 50)
            if key in seen:
                continue
            seen.add(key)
            s = text[max(0, m.start() - ctx): m.end() + ctx]
            yield cat, m.group(0), " ".join(s.split())


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--md-dir", type=Path, default=ROOT / "output")
    ap.add_argument("--config", type=Path, default=ROOT / "insurers.yaml")
    ap.add_argument("--data", type=Path, default=ROOT / "polissen")
    ap.add_argument("--context", type=int, default=150)
    a = ap.parse_args()

    cfg = yaml.safe_load(a.config.read_text("utf-8"))
    labels = {i["id"]: i.get("label", i["id"]) for i in cfg["insurers"]}
    docs, hits = defaultdict(list), defaultdict(list)
    files = sorted(a.md_dir.glob("*.md"))
    if not files:
        print(f"Geen .md-bestanden in {a.md_dir}. Eerst downloaden en Convert-PdfToMd.ps1 draaien.", file=sys.stderr)
        return 2
    for f in files:
        ins = f.stem.split("__")[0]
        docs[ins].append(f.name)
        for cat, term, snip in scan(f.read_text("utf-8", errors="replace"), a.context):
            hits[ins].append((f.name, cat, term, snip))

    ac_path = a.data / "adhdcentraal.json"
    ac = json.loads(ac_path.read_text("utf-8"))["insurers"] if ac_path.exists() else {}
    a.data.mkdir(exist_ok=True)
    with (a.data / "rapport-adhd.csv").open("w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["verzekeraar", "bestand", "categorie", "term", "context"])
        for ins, rows in hits.items():
            for r in rows:
                w.writerow([labels.get(ins, ins), *r])

    out = ["# ADHD in polisvoorwaarden", "",
           "| Verzekeraar | Status | Direct | Verwant | Documenten | ADHD Centraal |", "|---|---|---|---|---|---|"]
    for ins in sorted(set(labels) | set(docs)):
        rows = hits.get(ins, [])
        d = sum(r[1] == "direct" for r in rows); v = len(rows) - d
        status = "geen data" if not docs.get(ins) else ("noemt ADHD" if d else "geen directe vermelding")
        out.append(f"| {labels.get(ins, ins)} | {status} | {d} | {v} | {len(docs.get(ins, []))} | {'genoemd' if ins in ac else '-'} |")
    out += ["", "## Vindplaatsen (direct)", ""]
    for ins, rows in sorted(hits.items()):
        direct = [r for r in rows if r[1] == "direct"]
        if direct:
            out.append(f"### {labels.get(ins, ins)}")
            out += [f"- `{r[0]}`: ...{r[3]}..." for r in direct[:10]]
            out.append("")
    if ac:
        out += ["## Volgens ADHD Centraal", "", "Let op: secundaire bron, controleer altijd tegen de polisvoorwaarden.", ""]
        for ins, d in sorted(ac.items()):
            out.append(f"### {labels.get(ins, ins)}")
            out += [f"- {t}" for t in d["snippets"][:8]]
            out += [f"- link: [{l['text'] or l['url']}]({l['url']})" for l in d["links"][:8]]
            out.append("")
    (a.data / "rapport-adhd.md").write_text("\n".join(out), "utf-8")
    print("\n".join(out[:4 + len(set(labels) | set(docs))]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
