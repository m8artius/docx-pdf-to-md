#!/usr/bin/env python3
"""Download zorgverzekering polisvoorwaarden (PDF) per verzekeraar.

PDFs land in input/ so Convert-PdfToMd.ps1 can pick them up directly.
A manifest (polissen/manifest.json) tracks URL, SHA256 and download date per file,
so reruns only fetch new or changed documents (change detection for the comparator).

Usage:
  python Get-Polisvoorwaarden.py                      # all insurers in insurers.yaml
  python Get-Polisvoorwaarden.py --year 2027 --only cz,vgz
  python Get-Polisvoorwaarden.py --dry-run            # list what would be downloaded
  python Get-Polisvoorwaarden.py --convert            # run Convert-PdfToMd.ps1 afterwards
  python Get-Polisvoorwaarden.py --all                # download + convert + ADHD-rapport (een commando)
"""
from __future__ import annotations

import argparse, hashlib, json, logging, re, shutil, subprocess, sys, time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urljoin, urlparse, unquote
from urllib.robotparser import RobotFileParser

import requests, yaml
from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parent
UA = "polis-vergelijker-bot/1.0 (+polisvoorwaarden download, contact: zie config)"
log = logging.getLogger("polis")


def slugify(text: str) -> str:
    text = unquote(text).lower()
    text = re.sub(r"\.pdf$", "", text)
    return re.sub(r"[^a-z0-9]+", "-", text).strip("-")[:80] or "document"


class Fetcher:
    def __init__(self, delay: float, contact: str):
        self.s = requests.Session()
        self.s.headers["User-Agent"] = UA.replace("zie config", contact or "n.v.t.")
        self.delay, self._last, self._robots = delay, 0.0, {}

    def allowed(self, url: str) -> bool:
        host = "{0.scheme}://{0.netloc}".format(urlparse(url))
        if host not in self._robots:
            rp = RobotFileParser(host + "/robots.txt")
            try:
                r = self.s.get(host + "/robots.txt", timeout=15)
                rp.parse(r.text.splitlines() if r.ok else [])
            except requests.RequestException:
                rp.parse([])
            self._robots[host] = rp
        return self._robots[host].can_fetch(self.s.headers["User-Agent"], url)

    def get(self, url: str, **kw) -> requests.Response:
        if not self.allowed(url):
            raise PermissionError(f"robots.txt verbiedt {url}")
        for attempt in range(1, 4):
            wait = self.delay - (time.monotonic() - self._last)
            if wait > 0:
                time.sleep(wait)
            self._last = time.monotonic()
            try:
                r = self.s.get(url, timeout=60, **kw)
                if r.status_code in (429, 500, 502, 503, 504):
                    raise requests.HTTPError(f"HTTP {r.status_code}")
                r.raise_for_status()
                return r
            except requests.RequestException as e:
                if attempt == 3:
                    raise
                log.warning("retry %d voor %s (%s)", attempt, url, e)
                time.sleep(2 ** attempt)
        raise RuntimeError("unreachable")


def discover(f: Fetcher, ins: dict, year: int) -> dict[str, dict]:
    """Return {pdf_url: {title, page}} for an insurer."""
    include = re.compile(ins.get("include", r"voorwaarden|polis|vergoeding"), re.I)
    exclude = re.compile(ins.get("exclude", r"^$"), re.I)
    found: dict[str, dict] = {}
    for url in ins.get("pdfs", []):
        found[url] = {"title": Path(urlparse(url).path).name, "page": "config"}
    for page in ins.get("pages", []):
        try:
            html = f.get(page).text
        except Exception as e:
            log.error("[%s] pagina niet bereikbaar: %s (%s)", ins["id"], page, e)
            continue
        for a in BeautifulSoup(html, "html.parser").find_all("a", href=True):
            href = urljoin(page, a["href"])
            title = " ".join(a.get_text(" ", strip=True).split())
            hay = f"{href} {title}"
            if ".pdf" not in href.lower().split("?")[0] and not ins.get("any_link"):
                continue
            if not include.search(hay) or exclude.search(hay):
                continue
            years = {int(y) for y in re.findall(r"(20\d\d)", hay)}
            if years and year not in years:  # expliciet ander jaar: overslaan
                continue
            found.setdefault(href, {"title": title, "page": page})
    return found


def insurer_names(ins: dict) -> list[str]:
    """Zoeknamen: aliases + label zonder haakjes, gesplitst op '/'. Moederconcern (haakjes) telt niet mee."""
    base = re.sub(r"\(.*?\)", "", ins.get("label", ins["id"]))
    names = [n.strip() for n in base.split("/") if n.strip()] + list(ins.get("aliases", []))
    return sorted({n for n in names if len(n) >= 2}, key=len, reverse=True)


def fetch_adhdcentraal(f: Fetcher, url: str, insurers: list[dict], data: Path, dry: bool) -> dict:
    """Lees de vergoedingspagina van ADHD Centraal: per verzekeraar de uitspraken en uitgaande links.
    Resultaat -> polissen/adhdcentraal.json (voor het rapport) en extra 'pages' voor de discovery."""
    try:
        html = f.get(url).text
    except Exception as e:
        log.error("ADHD Centraal niet bereikbaar: %s (%s)", url, e)
        return {}
    soup = BeautifulSoup(html, "html.parser")
    for t in soup(["script", "style", "nav", "footer"]):
        t.decompose()
    blocks = [b for b in soup.find_all(["p", "li", "tr", "h2", "h3", "h4", "dd", "div"])
              if not b.find(["p", "li", "tr", "div"])]  # alleen bladblokken
    result: dict[str, dict] = {}
    for ins in insurers:
        names = [re.compile(r"(?<!\w)" + re.escape(n) + r"(?!\w)", re.I) for n in insurer_names(ins)]
        snippets, links = [], {}
        for b in blocks:
            text = " ".join(b.get_text(" ", strip=True).split())
            if text and any(n.search(text) for n in names):
                if text not in snippets:
                    snippets.append(text[:600])
                for a in b.find_all("a", href=True):
                    links[urljoin(url, a["href"])] = " ".join(a.get_text(" ", strip=True).split())
        if snippets or links:
            result[ins["id"]] = {"snippets": snippets, "links": [{"url": u, "text": t} for u, t in links.items()]}
    log.info("ADHD Centraal: %d van %d verzekeraars genoemd", len(result), len(insurers))
    if not result:
        log.warning("ADHD Centraal: geen verzekeraars herkend; pagina JS-gerenderd of andere opbouw? Zie polissen/adhdcentraal.html")
    if not dry:
        data.mkdir(parents=True, exist_ok=True)
        (data / "adhdcentraal.html").write_text(html, "utf-8")
        (data / "adhdcentraal.json").write_text(json.dumps(
            {"source": url, "fetched": datetime.now(timezone.utc).isoformat(timespec="seconds"), "insurers": result},
            indent=2, ensure_ascii=False), "utf-8")
    return result


def load_manifest(path: Path) -> dict:
    return json.loads(path.read_text("utf-8")) if path.exists() else {}


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--config", default=ROOT / "insurers.yaml", type=Path)
    ap.add_argument("--year", type=int)
    ap.add_argument("--only", help="komma-gescheiden insurer ids")
    ap.add_argument("--out", type=Path, default=ROOT / "input")
    ap.add_argument("--data", type=Path, default=ROOT / "polissen", help="manifest + archief")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--convert", action="store_true", help="draai Convert-PdfToMd.ps1 na download")
    ap.add_argument("--scan", action="store_true", help="draai Find-InPolissen.py (ADHD-rapport) na conversie")
    ap.add_argument("--no-adhdcentraal", action="store_true", help="sla de ADHD Centraal-pagina over")
    ap.add_argument("--all", action="store_true", help="download + --convert + --scan in een run")
    ap.add_argument("-v", "--verbose", action="store_true")
    a = ap.parse_args()
    if a.all:
        a.convert = a.scan = True
    logging.basicConfig(level=logging.DEBUG if a.verbose else logging.INFO, format="%(levelname)s %(message)s")

    cfg = yaml.safe_load(a.config.read_text("utf-8"))
    year = a.year or cfg.get("year") or datetime.now().year + (1 if datetime.now().month >= 11 else 0)
    only = set(a.only.split(",")) if a.only else None
    f = Fetcher(cfg.get("delay_seconds", 2), cfg.get("contact", ""))
    mpath = a.data / "manifest.json"
    manifest = load_manifest(mpath)
    new = changed = failed = 0
    if not a.dry_run:
        a.out.mkdir(parents=True, exist_ok=True)
        a.data.mkdir(parents=True, exist_ok=True)

    adhd = {}
    if cfg.get("adhdcentraal_url") and not a.no_adhdcentraal:
        adhd = fetch_adhdcentraal(f, cfg["adhdcentraal_url"], cfg["insurers"], a.data, a.dry_run)

    for ins in cfg["insurers"]:
        if only and ins["id"] not in only:
            continue
        # Links die ADHD Centraal bij deze verzekeraar noemt: extra bronnen voor de discovery
        extra = [l["url"] for l in adhd.get(ins["id"], {}).get("links", []) if urlparse(l["url"]).scheme in ("http", "https")
                 and "adhdcentraal.nl" not in l["url"]]
        ins = {**ins, "pages": list(dict.fromkeys(ins.get("pages", []) + extra)), "pdfs": ins.get("pdfs", [])}
        docs = discover(f, ins, year)
        log.info("[%s] %d document(en) gevonden voor %d", ins["id"], len(docs), year)
        if not docs:
            failed += 1
            log.warning("[%s] niets gevonden: controleer pages/include in %s", ins["id"], a.config.name)
        for url, meta in docs.items():
            name = f"{ins['id']}__{slugify(Path(urlparse(url).path).name)}__{year}.pdf"
            if a.dry_run:
                log.info("  zou downloaden: %s -> %s", url, name)
                continue
            try:
                r = f.get(url)
            except Exception as e:
                failed += 1
                log.error("  mislukt: %s (%s)", url, e)
                continue
            if not r.content.startswith(b"%PDF"):
                failed += 1
                log.error("  geen PDF (content-type %s): %s", r.headers.get("content-type"), url)
                continue
            sha = hashlib.sha256(r.content).hexdigest()
            old = manifest.get(name)
            if old and old["sha256"] == sha:
                log.debug("  ongewijzigd: %s", name)
                continue
            target = a.out / name
            if old and target.exists():  # nieuwe versie: oude archiveren
                arch = a.data / "archief" / ins["id"]
                arch.mkdir(parents=True, exist_ok=True)
                shutil.move(target, arch / f"{target.stem}__{old['downloaded'][:10]}.pdf")
                changed += 1
                log.info("  GEWIJZIGD: %s", name)
            else:
                new += 1
                log.info("  nieuw: %s", name)
            target.write_bytes(r.content)
            manifest[name] = {
                "insurer": ins["id"], "label": ins.get("label", ins["id"]), "year": year,
                "title": meta["title"], "url": url, "source_page": meta["page"],
                "sha256": sha, "bytes": len(r.content),
                "downloaded": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            }
            mpath.write_text(json.dumps(manifest, indent=2, ensure_ascii=False), "utf-8")

    log.info("klaar: %d nieuw, %d gewijzigd, %d fouten/leeg", new, changed, failed)
    if a.convert and not a.dry_run and (new or changed):
        pwsh = shutil.which("pwsh")
        if not pwsh:
            log.error("pwsh niet gevonden; draai Convert-PdfToMd.ps1 handmatig")
            return 2
        subprocess.run([pwsh, "-NoProfile", "-File", str(ROOT / "Convert-PdfToMd.ps1")], check=False)
    if a.scan and not a.dry_run:
        r = subprocess.run([sys.executable, str(ROOT / "Find-InPolissen.py"),
                            "--config", str(a.config), "--data", str(a.data)], check=False)
        if r.returncode:
            log.error("scan mislukt (rc=%d); is output/*.md aanwezig?", r.returncode)
            return 2
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
