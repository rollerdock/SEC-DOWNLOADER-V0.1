"""
SEC EDGAR Downloader
=====================

Descarga documentos oficiales de la SEC (10-K, 10-Q, 8-K, DEF 14A) ticker a ticker.

Uso:
    python sec_downloader.py AAPL
    python sec_downloader.py AAPL --form 10-K --years 5
    python sec_downloader.py AAPL --form 10-Q --years 2
    python sec_downloader.py --batch tickers.txt

Requisitos:
    pip install requests

Nota:
    SEC exige un User-Agent con email de contacto real.
    Configura SEC_USER_AGENT abajo o exporta la variable de entorno.
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import time
from dataclasses import dataclass, asdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Iterable

import requests

# ============================================================
# CONFIGURACIÓN
# ============================================================

# ⚠️ IMPORTANTE: SEC exige User-Agent con email real.
# Formato: "Nombre Contacto email@dominio.com"
SEC_USER_AGENT = os.environ.get(
    "SEC_USER_AGENT",
    "InvestigadorFinanciero jaspl@example.com",
)

# Rate limit SEC: 10 req/seg. Ponemos 9 para ir seguros.
REQUESTS_PER_SECOND = 9
MIN_INTERVAL = 1.0 / REQUESTS_PER_SECOND

# Carpeta raíz de descargas (por defecto junto al script)
DEFAULT_OUTPUT = Path(__file__).parent / "sec_data"

# ============================================================
# MODELOS
# ============================================================


@dataclass
class Filing:
    ticker: str
    cik: str
    form: str
    filing_date: str
    report_date: str
    accession: str
    primary_doc: str
    local_path: str = ""


# ============================================================
# CLIENTE EDGAR
# ============================================================


class EdgarClient:
    """Cliente HTTP para SEC EDGAR con rate limiting."""

    BASE = "https://data.sec.gov"
    SUBMISSIONS = f"{BASE}/submissions/CIK{{cik}}.json"
    ARCHIVE = "https://www.sec.gov/Archives/edgar/data/{cik_int}/{accession_no_dash}/{primary_doc}"

    def __init__(self, user_agent: str = SEC_USER_AGENT):
        if not user_agent or "example.com" in user_agent or "@" not in user_agent:
            print(
                "⚠️  AVISO: Configura SEC_USER_AGENT con tu email real.\n"
                "   Ejemplo: export SEC_USER_AGENT='Tu Nombre tu@email.com'",
                file=sys.stderr,
            )
        self.session = requests.Session()
        self.session.headers.update(
            {
                "User-Agent": user_agent,
                "Accept-Encoding": "gzip, deflate",
                "Accept": "application/json, text/html, */*",
            }
        )
        self._last_request = 0.0

    def _throttle(self):
        elapsed = time.time() - self._last_request
        if elapsed < MIN_INTERVAL:
            time.sleep(MIN_INTERVAL - elapsed)
        self._last_request = time.time()

    def get(self, url: str) -> requests.Response:
        self._throttle()
        resp = self.session.get(url, timeout=30)
        if resp.status_code == 429 or resp.status_code == 403:
            # SEC rate limit o bloqueo
            wait = 10
            print(f"   ⏸  Rate limit ({resp.status_code}). Esperando {wait}s...")
            time.sleep(wait)
            resp = self.session.get(url, timeout=30)
        resp.raise_for_status()
        return resp

    # --- API pública ---

    def get_cik(self, ticker: str) -> str:
        """Devuelve el CIK de 10 dígitos para un ticker."""
        url = f"{self.BASE}/submissions/CIK{ticker.upper()}.json"
        # La API submissions no acepta tickers directamente, hay que usar el mapping
        url = f"https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK={ticker}&type=10-K&dateb=&owner=include&count=40"
        # Más limpio: usar el archivo de mapping
        mapping_url = f"{self.BASE}/submissions/CIK0000320193.json"  # Apple como referencia
        # Mejor: usar el endpoint de company tickers
        return self._resolve_cik_via_tickers_json(ticker)

    def _resolve_cik_via_tickers_json(self, ticker: str) -> str:
        """Resuelve ticker -> CIK usando company_tickers.json."""
        url = f"{self.BASE}/submissions/CIK0000320193.json"
        # Necesitamos un endpoint distinto. Usamos el oficial de company tickers.
        url = "https://www.sec.gov/files/company_tickers.json"
        resp = self.get(url)
        data = resp.json()
        t = ticker.upper()
        for entry in data.values():
            if entry.get("ticker", "").upper() == t:
                cik = str(entry["cik_str"]).zfill(10)
                return cik
        raise ValueError(f"Ticker '{ticker}' no encontrado en SEC.")

    def get_submissions(self, cik: str) -> dict:
        """Devuelve el JSON de submissions para un CIK."""
        url = f"{self.BASE}/submissions/CIK{cik}.json"
        resp = self.get(url)
        return resp.json()

    def list_filings(
        self,
        cik: str,
        forms: Iterable[str] | None = None,
        years_back: int = 5,
    ) -> list[Filing]:
        """Lista los filings de un CIK, opcionalmente filtrados por formulario y años."""
        sub = self.get_submissions(cik)
        recent = sub.get("filings", {}).get("recent", {})
        forms_list = recent.get("form", [])
        dates = recent.get("filingDate", [])
        report_dates = recent.get("reportDate", [])
        accessions = recent.get("accessionNumber", [])
        primary_docs = recent.get("primaryDocument", [])

        cutoff = datetime.now() - timedelta(days=365 * years_back)
        forms_filter = {f.upper() for f in forms} if forms else None
        cik_int = str(int(cik))  # sin ceros a la izquierda para URL

        results: list[Filing] = []
        for i, form in enumerate(forms_list):
            form_up = form.upper()
            if forms_filter and form_up not in forms_filter:
                continue
            try:
                fd = datetime.strptime(dates[i], "%Y-%m-%d")
            except (ValueError, IndexError):
                continue
            if fd < cutoff:
                continue
            accession = accessions[i]
            accession_no_dash = accession.replace("-", "")
            results.append(
                Filing(
                    ticker="",
                    cik=cik_int,
                    form=form_up,
                    filing_date=dates[i],
                    report_date=report_dates[i] if i < len(report_dates) else "",
                    accession=accession,
                    primary_doc=primary_docs[i] if i < len(primary_docs) else "",
                )
            )
        return results

    def download_filing(self, filing: Filing, out_path: Path) -> Path:
        """Descarga un filing a disco. Si ya existe, no re-descarga."""
        if out_path.exists() and out_path.stat().st_size > 0:
            return out_path
        url = f"https://www.sec.gov/Archives/edgar/data/{filing.cik}/{filing.accession.replace('-', '')}/{filing.primary_doc}"
        resp = self.get(url)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_bytes(resp.content)
        return out_path


# ============================================================
# DESCARGA
# ============================================================


def safe_name(s: str) -> str:
    return re.sub(r"[^\w\-.]", "_", s)


def download_for_ticker(
    client: EdgarClient,
    ticker: str,
    forms: list[str],
    years: int,
    out_root: Path,
) -> list[Filing]:
    """Descarga todos los filings solicitados para un ticker."""
    ticker = ticker.upper()
    print(f"\n{'='*60}")
    print(f"📊 {ticker}")
    print(f"{'='*60}")

    cik = client.get_cik(ticker)
    print(f"   CIK: {cik}")

    filings = client.list_filings(cik, forms=forms, years_back=years)
    if not filings:
        print("   ⚠️  No se encontraron filings en el rango.")
        return []

    print(f"   📄 {len(filings)} filings a descargar")

    ticker_dir = out_root / ticker
    index_path = ticker_dir / "index.csv"
    downloaded: list[Filing] = []

    # Cargar índice existente para no reprocesar
    existing: dict[str, str] = {}
    if index_path.exists():
        with index_path.open(encoding="utf-8") as f:
            for row in csv.DictReader(f):
                existing[row["accession"]] = row["local_path"]

    for i, f in enumerate(filings, 1):
        f.ticker = ticker
        # Nombre: TICKER_FORM_YYYY-MM-DD_ACC.htm
        date_tag = f.filing_date
        out_name = f"{ticker}_{f.form}_{date_tag}_{f.accession.replace('-', '')}.htm"
        out_path = ticker_dir / f.form / date_tag[:4] / out_name

        if f.accession in existing and Path(existing[f.accession]).exists():
            f.local_path = existing[f.accession]
            downloaded.append(f)
            print(f"   [{i}/{len(filings)}] ⏭  {f.form} {date_tag} (ya existe)")
            continue

        try:
            client.download_filing(f, out_path)
            f.local_path = str(out_path.relative_to(out_root))
            downloaded.append(f)
            size_kb = out_path.stat().st_size / 1024
            print(f"   [{i}/{len(filings)}] ✅ {f.form} {date_tag} ({size_kb:.0f} KB)")
        except Exception as e:
            print(f"   [{i}/{len(filings)}] ❌ {f.form} {date_tag}: {e}")

    # Escribir índice CSV
    ticker_dir.mkdir(parents=True, exist_ok=True)
    with index_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f, fieldnames=list(asdict(downloaded[0]).keys()) if downloaded else [
                "ticker", "cik", "form", "filing_date", "report_date",
                "accession", "primary_doc", "local_path"
            ]
        )
        writer.writeheader()
        for d in downloaded:
            writer.writerow(asdict(d))

    return downloaded


# ============================================================
# CLI
# ============================================================


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Descarga documentos oficiales de la SEC ticker a ticker.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    p.add_argument("ticker", nargs="?", help="Ticker a descargar (ej. AAPL)")
    p.add_argument(
        "--form", "-f", action="append", default=None,
        help="Formulario a descargar (10-K, 10-Q, 8-K, DEF 14A). "
             "Repetible. Si no se indica, se descargan 10-K y 10-Q.",
    )
    p.add_argument(
        "--years", "-y", type=int, default=5,
        help="Años de histórico (default: 5).",
    )
    p.add_argument(
        "--out", "-o", type=Path, default=DEFAULT_OUTPUT,
        help=f"Carpeta de salida (default: {DEFAULT_OUTPUT}).",
    )
    p.add_argument(
        "--batch", "-b", type=Path, default=None,
        help="Archivo .txt con un ticker por línea.",
    )
    p.add_argument(
        "--user-agent", default=None,
        help="User-Agent para SEC. Override de SEC_USER_AGENT.",
    )
    return p.parse_args()


def main() -> int:
    args = parse_args()

    if not args.ticker and not args.batch:
        print("❌ Indica un ticker o --batch archivo.txt")
        return 1

    user_agent = args.user_agent or SEC_USER_AGENT
    client = EdgarClient(user_agent=user_agent)

    forms = args.form or ["10-K", "10-Q"]
    forms = [f.upper() for f in forms]

    if args.batch:
        tickers = [
            line.strip().upper()
            for line in args.batch.read_text(encoding="utf-8").splitlines()
            if line.strip() and not line.startswith("#")
        ]
    else:
        tickers = [args.ticker.upper()]

    all_downloaded: list[Filing] = []
    for t in tickers:
        try:
            all_downloaded.extend(
                download_for_ticker(client, t, forms, args.years, args.out)
            )
        except Exception as e:
            print(f"\n❌ Error con {t}: {e}")
            continue

    print(f"\n{'='*60}")
    print(f"✅ Total descargado: {len(all_downloaded)} filings")
    print(f"📁 Carpeta: {args.out.resolve()}")
    print(f"{'='*60}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
