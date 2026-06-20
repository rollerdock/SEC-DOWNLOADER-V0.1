"""
SEC Filings Downloader - versión interactiva completa.

Uso:
    python sec.py
    python sec.py --ua "Tu Nombre tu@email.com"
    python sec.py --one-shot AAPL

Comandos en el prompt:
    SALIR / EXIT / Q     -> terminar
    CONFIG               -> entrar en modo configuración
    AYUDA                -> ver ayuda
"""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable

# ============================================================
# COMPROBACIÓN DE DEPENDENCIAS
# ============================================================


REQUIRED_PACKAGES = [
    ("requests", "Peticiones HTTP a SEC EDGAR"),
    ("openpyxl", "Generar el Excel .xlsx"),
]


def check_dependencies() -> tuple[bool, list[str]]:
    """
    Devuelve (ok, lista_de_faltantes).
    'ok' es True si todas las dependencias están instaladas.
    """
    missing = []
    for module, _ in REQUIRED_PACKAGES:
        try:
            __import__(module)
        except ImportError:
            missing.append(module)
    return (len(missing) == 0, missing)


def install_dependencies(packages: list[str]) -> bool:
    """Instala paquetes usando el pip del Python actual. Devuelve True si OK."""
    print()
    print("=" * 60)
    print("  INSTALANDO DEPENDENCIAS")
    print("=" * 60)
    print()
    print(f"  Python: {sys.executable}")
    print(f"  Paquetes a instalar: {', '.join(packages)}")
    print()
    try:
        result = subprocess.run(
            [sys.executable, "-m", "pip", "install"] + packages,
            capture_output=False,  # mostrar progreso en vivo
            timeout=300,
        )
        if result.returncode != 0:
            print()
            print(f"  ✗ pip terminó con código {result.returncode}")
            return False
    except subprocess.TimeoutExpired:
        print("  ✗ Tiempo agotado instalando dependencias")
        return False
    except Exception as e:
        print(f"  ✗ Error instalando: {e}")
        return False
    print()
    print("  ✓ Dependencias instaladas correctamente")
    return True


def ensure_dependencies_or_install() -> bool:
    """
    Si faltan dependencias, pregunta al usuario si quiere instalarlas.
    Si dice sí, las instala y reinicia el script.
    Si dice no, sale.
    """
    ok, missing = check_dependencies()
    if ok:
        return True

    print()
    print("=" * 60)
    print("  FALTAN DEPENDENCIAS")
    print("=" * 60)
    print()
    for mod, desc in REQUIRED_PACKAGES:
        mark = "✗ FALTA" if mod in missing else "✓ OK"
        print(f"  [{mark:8s}] {mod:12s} ({desc})")
    print()
    print(f"  Se necesitan {len(missing)} paquete(s): {', '.join(missing)}")
    print()

    # Intentar instalar automáticamente sin preguntar (modo no interactivo)
    # o preguntar en modo interactivo
    if not sys.stdin.isatty():
        # No hay TTY (ej. piped), instalar directamente
        print("  Modo no interactivo: instalando automáticamente...")
        if install_dependencies(missing):
            return _restart_script()
        return False

    try:
        resp = input("  ¿Quieres instalarlas ahora? [S/n]: ").strip().lower()
    except (EOFError, KeyboardInterrupt):
        resp = "n"

    if resp in ("", "s", "si", "y", "yes"):
        if install_dependencies(missing):
            return _restart_script()
        print()
        print("  No se pudieron instalar. Instálalas manualmente con:")
        print(f"    {sys.executable} -m pip install {' '.join(missing)}")
        return False
    else:
        print()
        print("  Cancelado. Instala las dependencias manualmente:")
        print(f"    {sys.executable} -m pip install {' '.join(missing)}")
        return False


def _restart_script() -> bool:
    """
    Lanza una nueva instancia del script actual y sale de la actual.
    En Windows, os.execv a veces no se ve desde el .bat, así que usamos
    subprocess + sys.exit.
    """
    print()
    print("  Reiniciando el script...")
    print()
    try:
        if sys.platform.startswith("win"):
            # En Windows, lanzar una nueva consola cmd y salir de esta
            # Usa el mismo Python que está corriendo ahora
            subprocess.Popen(
                [sys.executable] + sys.argv,
                creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0),
            )
        else:
            # En Linux/Mac, execv reemplaza el proceso (más limpio)
            os.execv(sys.executable, [sys.executable] + sys.argv)
            return True  # solo se llega si execv falla
    except Exception as e:
        print(f"  ✗ No se pudo reiniciar automáticamente: {e}")
        print("  Por favor, ejecuta de nuevo el script manualmente.")
        return False
    # Salir del proceso actual; el nuevo queda corriendo
    sys.exit(0)


# Si faltan dependencias, intentar instalar y reiniciar antes de nada más
if not ensure_dependencies_or_install():
    sys.exit(1)


# A partir de aquí, las dependencias están garantizadas
sys.path.insert(0, str(Path(__file__).parent))

from sec_downloader import EdgarClient  # noqa: E402

# ============================================================
# CONFIGURACIÓN PERSISTENTE
# ============================================================


CONFIG_FILE = Path(__file__).parent / ".sec_config.json"
DEFAULT_UA = "Investor jasplleida@gmail.com"
DEFAULT_OUT = Path(r"C:\Users\jaspl\Documents\INVERSIÓN\SCRIPT\sec_data")
HISTORY_FILE = Path(__file__).parent / ".sec_history"

# Regex para validar emails. Acepta:
#   usuario@dominio.com
#   usuario+tag@sub.dominio.co.uk
#   user_name@domain.io
EMAIL_RE = re.compile(
    r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$"
)

# Palabras que indican email claramente falso
BAD_EMAIL_TOKENS = [
    "example.com", "example.org", "example.net",
    "test.com", "tu@email", "tucorreo", "your-email",
    "email.com", "dominio.com", "tuemail",
]


def validate_email(raw: str) -> tuple[bool, str, str]:
    """
    Valida y normaliza un email.
    Devuelve (ok, email_normalizado, mensaje_error).
    El email se devuelve SIEMPRE en minúsculas.
    """
    if not raw or not raw.strip():
        return False, "", "El email está vacío"
    email = raw.strip().lower()  # forzamos minúsculas
    if not EMAIL_RE.match(email):
        return False, email, (
            f"Formato inválido: '{raw}'. "
            "Debe ser 'usuario@dominio.ext' (ej. juan@gmail.com)"
        )
    for bad in BAD_EMAIL_TOKENS:
        if bad in email:
            return False, email, (
                f"Email no apropiado: '{email}'. "
                "SEC exige un email real, no placeholders."
            )
    # Validar que tenga al menos un punto en el dominio
    if "." not in email.split("@")[1]:
        return False, email, f"Dominio sin TLD: '{email}'"
    return True, email, ""


@dataclass
class AppConfig:
    user_agent: str = DEFAULT_UA
    out_dir: Path = DEFAULT_OUT
    default_forms: list[str] = None
    default_years: int = 5

    def __post_init__(self):
        if self.default_forms is None:
            self.default_forms = ["10-K", "10-Q"]

    def to_dict(self) -> dict:
        return {
            "user_agent": self.user_agent,
            "out_dir": str(self.out_dir),
            "default_forms": self.default_forms,
            "default_years": self.default_years,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "AppConfig":
        return cls(
            user_agent=d.get("user_agent", DEFAULT_UA),
            out_dir=Path(d.get("out_dir", str(DEFAULT_OUT))),
            default_forms=d.get("default_forms", ["10-K", "10-Q"]),
            default_years=d.get("default_years", 5),
        )


def load_config() -> AppConfig:
    if not CONFIG_FILE.exists():
        return AppConfig()
    try:
        import json
        return AppConfig.from_dict(json.loads(CONFIG_FILE.read_text(encoding="utf-8")))
    except Exception:
        return AppConfig()


def save_config(cfg: AppConfig):
    import json
    CONFIG_FILE.write_text(
        json.dumps(cfg.to_dict(), indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


# ============================================================
# HISTORIAL
# ============================================================


def load_history() -> dict[str, list[str]]:
    if not HISTORY_FILE.exists():
        return {"tickers": []}
    try:
        import json
        return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {"tickers": []}


def save_history(hist: dict[str, list[str]]):
    import json
    HISTORY_FILE.write_text(
        json.dumps(hist, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


def add_to_history(ticker: str, hist: dict[str, list[str]]):
    t = ticker.upper()
    if t not in hist["tickers"]:
        hist["tickers"].insert(0, t)
        hist["tickers"] = hist["tickers"][:20]


# ============================================================
# DOCUMENTOS Y PERIODOS
# ============================================================


DOC_ALIASES = {
    "10-K": ["10-K", "10K", "10k", "annual", "anual"],
    "10-Q": ["10-Q", "10Q", "10q", "quarterly", "trimestral"],
    "8-K": ["8-K", "8K", "8k", "current"],
    "DEF 14A": ["DEF 14A", "DEF14A", "DEF", "proxy"],
}


def parse_documents(raw: str) -> list[str]:
    if not raw.strip():
        return []
    if raw.strip().lower() in ("all", "todos", "todo", "*"):
        return list(DOC_ALIASES.keys())
    tokens = [t.strip() for t in re.split(r"[,;\s]+", raw) if t.strip()]
    result: list[str] = []
    for tok in tokens:
        tok_up = tok.upper()
        for canon, aliases in DOC_ALIASES.items():
            if tok_up in [a.upper() for a in aliases]:
                if canon not in result:
                    result.append(canon)
                break
    return result


def parse_period(raw: str, default_year: int) -> tuple[int, int] | None:
    """
    Acepta:
      '2024'                  -> (2024, 2024)
      '2020 to 2024'          -> (2020, 2024)
      '2020-2024'             -> (2020, 2024)
      '5y' o '5a'             -> (default-5+1, default)    # 5 últimos años
      '2y' o '2a'             -> (default-2+1, default)
      '1q'                    -> (default, default)         # año en curso
    Devuelve None si no se entiende.
    """
    s = raw.strip().lower()
    if not s:
        return None
    # Atajos
    m = re.match(r"^(\d+)\s*y$", s) or re.match(r"^(\d+)\s*a$", s)
    if m:
        n = int(m.group(1))
        return (default_year - n + 1, default_year)
    m = re.match(r"^(\d+)\s*q$", s)
    if m:
        return (default_year, default_year)
    # Rango
    m = re.match(r"^\s*(\d{4})\s*(?:to|a|->?|-)\s*(\d{4})\s*$", s, re.IGNORECASE)
    if m:
        a, b = int(m.group(1)), int(m.group(2))
        if a > b:
            a, b = b, a
        return (a, b)
    # Año suelto
    m = re.match(r"^\s*(\d{4})\s*$", s)
    if m:
        y = int(m.group(1))
        return (y, y)
    return None


# ============================================================
# PROMPTS
# ============================================================


def prompt_ticker(hist: dict[str, list[str]]) -> str:
    recent = hist.get("tickers", [])[:5]
    print()
    if recent:
        print(f"  Recientes: {', '.join(recent)}")
    print("  Comandos: SALIR | CONFIG | AYUDA")
    raw = input("  Ticker: ").strip()
    upper = raw.upper()
    if upper in ("SALIR", "EXIT", "QUIT", "Q"):
        return "SALIR"
    if upper == "CONFIG":
        return "CONFIG"
    if upper == "AYUDA" or upper == "HELP" or upper == "?":
        return "AYUDA"
    if not raw:
        return ""
    # Ticker con clase: BRK.A, BF.B, RDS-A
    if re.match(r"^[A-Z][A-Z0-9\.\-]{0,5}$", upper):
        return upper
    return ""


def prompt_documents(cfg: AppConfig) -> list[str]:
    hint = ", ".join(DOC_ALIASES.keys())
    default = " ".join(cfg.default_forms)
    print(f"  Documentos disponibles: [{hint}]")
    print(f"  Atajos: 10k 10q 8k | todos | Enter para usar default ({default})")
    raw = input("  Documentos: ").strip()
    if not raw:
        return list(cfg.default_forms)
    docs = parse_documents(raw)
    if not docs:
        print(f"  ✗ No reconozco '{raw}'")
        return list(cfg.default_forms)
    return docs


def prompt_period(cfg: AppConfig) -> tuple[int, int] | None:
    current_year = datetime.now().year
    print(f"  Periodo. Ejemplos:")
    print(f"     {current_year}            (solo {current_year})")
    print(f"     2020 to 2024      (rango)")
    print(f"     2020-2024         (rango, otra forma)")
    print(f"     5y                (últimos 5 años: {current_year-4} a {current_year})")
    print(f"     1q                (año en curso)")
    print(f"     Enter             (default: últimos {cfg.default_years} años)")
    raw = input("  Periodo: ").strip()
    if not raw:
        return (current_year - cfg.default_years + 1, current_year)
    p = parse_period(raw, current_year)
    if p is None:
        print(f"  ✗ No entiendo '{raw}'")
        return None
    return p


# ============================================================
# VALIDACIÓN DE TICKER
# ============================================================


def ticker_exists(client: EdgarClient, ticker: str) -> tuple[bool, str]:
    """Devuelve (existe, cik) sin descargar filings."""
    try:
        cik = client.get_cik(ticker)
        return (True, cik)
    except Exception:
        return (False, "")


# ============================================================
# DESCARGA CON PROGRESO
# ============================================================


def format_size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


def format_duration(s: float) -> str:
    if s < 60:
        return f"{s:.0f}s"
    m, s = divmod(int(s), 60)
    if m < 60:
        return f"{m}m {s}s"
    h, m = divmod(m, 60)
    return f"{h}h {m}m"


def progress_bar(current: int, total: int, width: int = 30) -> str:
    if total == 0:
        return "[" + " " * width + "]"
    filled = int(width * current / total)
    return "[" + "█" * filled + "░" * (width - filled) + f"] {current}/{total}"


def download_ticker(
    client: EdgarClient,
    ticker: str,
    forms: list[str],
    year_from: int,
    year_to: int,
    out_root: Path,
) -> dict:
    """Descarga filings mostrando progreso."""
    cik = client.get_cik(ticker)
    current_year = datetime.now().year
    years_back = max(current_year - year_from + 1, 1)
    years_back = min(years_back, 30)

    all_filings = client.list_filings(cik, forms=forms, years_back=years_back)
    if not all_filings:
        return {"found": 0, "downloaded": 0, "skipped": 0, "errors": 0,
                "years_with_data": [], "size_total": 0, "elapsed": 0.0}

    # Filtrar por rango
    filtered = []
    for f in all_filings:
        try:
            fd = datetime.strptime(f.filing_date, "%Y-%m-%d")
        except ValueError:
            continue
        if year_from <= fd.year <= year_to:
            filtered.append(f)

    if not filtered:
        return {"found": 0, "downloaded": 0, "skipped": 0, "errors": 0,
                "years_with_data": [], "size_total": 0, "elapsed": 0.0}

    years_with_data = sorted({int(f.filing_date[:4]) for f in filtered})
    expected_years = set(range(year_from, year_to + 1))
    missing = sorted(expected_years - set(years_with_data))
    if missing:
        print(f"   ⚠  Años sin filings: {missing}")

    print(f"   📄 {len(filtered)} filings a descargar")
    print()

    ticker_dir = out_root / ticker
    downloaded = 0
    skipped = 0
    errors = 0
    size_total = 0
    t0 = time.time()

    for i, f in enumerate(filtered, 1):
        f.ticker = ticker
        out_name = f"{ticker}_{f.form}_{f.filing_date}_{f.accession.replace('-', '')}.htm"
        out_path = ticker_dir / f.form / f.filing_date[:4] / out_name

        # Ya existe -> saltar (también saltar extracción)
        if out_path.exists() and out_path.stat().st_size > 0:
            skipped += 1
            size_total += out_path.stat().st_size
            elapsed = time.time() - t0
            eta = (elapsed / i) * (len(filtered) - i) if i > 0 else 0
            print(f"   {progress_bar(i, len(filtered))} "
                  f"⏭  {f.form} {f.filing_date} (ya existe)  "
                  f"ETA: {format_duration(eta)}", flush=True)
            continue

        try:
            client.download_filing(f, out_path)
            downloaded += 1
            sz = out_path.stat().st_size
            size_total += sz
            elapsed = time.time() - t0
            eta = (elapsed / i) * (len(filtered) - i) if i > 0 else 0
            print(f"   {progress_bar(i, len(filtered))} "
                  f"✅ {f.form} {f.filing_date} ({format_size(sz)})  "
                  f"ETA: {format_duration(eta)}", flush=True)
        except Exception as e:
            errors += 1
            print(f"   {progress_bar(i, len(filtered))} "
                  f"❌ {f.form} {f.filing_date}: {e}", flush=True)

    return {
        "found": len(filtered),
        "downloaded": downloaded,
        "skipped": skipped,
        "errors": errors,
        "years_with_data": years_with_data,
        "size_total": size_total,
        "elapsed": time.time() - t0,
    }


# ============================================================
# EXTRACCIÓN (sin re-extraer)
# ============================================================


def extract_filings(ticker_dir: Path) -> list[dict]:
    """Extrae texto y métricas de cada filing, saltando los ya extraídos."""
    sys.path.insert(0, str(Path(__file__).parent))
    from extract_filings import extract_filing  # noqa

    import json
    extractions: list[dict] = []
    htms = sorted(ticker_dir.rglob("*.htm"), reverse=True)
    for htm in htms:
        json_path = htm.with_suffix(".json")
        if json_path.exists() and json_path.stat().st_size > 0:
            # Ya extraído: leer del json
            try:
                data = json.loads(json_path.read_text(encoding="utf-8"))
                extractions.append({
                    "form": htm.parent.parent.name,
                    "filing_date": htm.parent.name,
                    "source": str(htm.name),
                    "sections_found": data.get("sections_found", []),
                    "line_count": data.get("line_count", 0),
                    "key_metrics": data.get("key_metrics", {}),
                })
                continue
            except Exception:
                pass
        # Extraer
        try:
            result = extract_filing(htm)
            data = json.loads(json_path.read_text(encoding="utf-8"))
            extractions.append({
                "form": htm.parent.parent.name,
                "filing_date": htm.parent.name,
                "source": str(htm.name),
                "sections_found": data.get("sections_found", []),
                "line_count": data.get("line_count", 0),
                "key_metrics": data.get("key_metrics", {}),
            })
        except Exception as e:
            print(f"   ✗ Error extrayendo {htm.name}: {e}")
    return extractions


def write_summary(ticker: str, extractions: list[dict], out_root: Path) -> Path:
    import json
    extractions_sorted = sorted(extractions, key=lambda x: x.get("filing_date", ""), reverse=True)
    summary = {"ticker": ticker, "extractions": extractions_sorted}
    if extractions_sorted:
        latest = extractions_sorted[0]
        summary["latest"] = {
            "form": latest.get("form"),
            "filing_date": latest.get("filing_date"),
            "key_metrics": latest.get("key_metrics", {}),
        }
    out = out_root / ticker / "summary.json"
    out.write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    return out


# ============================================================
# EXCEL Y MARKDOWN
# ============================================================


def _fmt_money(v) -> str:
    """Formatea un valor monetario. Los valores vienen en MILLONES de la SEC."""
    if v is None:
        return "-"
    try:
        v = float(v)
    except (ValueError, TypeError):
        return str(v)
    # SEC reporta en MILLONES (a veces en miles, pero el caso más común es millones)
    # Heurística: si el valor absoluto es >= 1000, asumimos millones -> dividir entre 1000 para mostrar en B
    if abs(v) >= 1_000_000:
        # Está en unidades, no en millones
        return f"${v/1_000_000_000:.2f}B"
    if abs(v) >= 1_000:
        # Está en millones -> convertir a B para legibilidad
        return f"${v/1_000:.2f}B"
    if abs(v) >= 1:
        return f"${v:.2f}M"
    if abs(v) >= 0.001:
        return f"${v*1000:.2f}K"
    return f"${v:.4f}"


def export_excel(ticker: str, extractions: list[dict], out_root: Path) -> Path | None:
    """Exporta el summary a un .xlsx con una hoja por año."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        print("   ⚠  Falta 'openpyxl'. Instala con: .venv\\Scripts\\pip install openpyxl")
        return None

    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"

    # Cabecera
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="1F4E78")

    ws["A1"] = f"{ticker} - Resumen financiero"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:E1")
    ws["A2"] = f"Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["A2"].font = Font(italic=True, color="666666")

    # Tabla principal
    headers = ["Año fiscal", "Formulario", "Fecha filing", "Revenue", "Net Income", "Operating Income", "Total Assets", "Cash"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=col, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center")

    # Datos
    extractions_sorted = sorted(extractions, key=lambda x: x.get("filing_date", ""), reverse=True)
    row = 5
    seen_years = set()
    for ext in extractions_sorted:
        year = ext.get("filing_date", "")[:4]
        # 1 fila por año (último filing de cada año)
        if year in seen_years:
            continue
        seen_years.add(year)
        m = ext.get("key_metrics", {})
        ws.cell(row=row, column=1, value=year)
        ws.cell(row=row, column=2, value=ext.get("form", ""))
        ws.cell(row=row, column=3, value=ext.get("filing_date", ""))
        ws.cell(row=row, column=4, value=_fmt_money((m.get("total_revenue") or [None])[0]))
        ws.cell(row=row, column=5, value=_fmt_money((m.get("net_income") or [None])[0]))
        ws.cell(row=row, column=6, value=_fmt_money((m.get("operating_income") or [None])[0]))
        ws.cell(row=row, column=7, value=_fmt_money((m.get("total_assets") or [None])[0]))
        ws.cell(row=row, column=8, value=_fmt_money((m.get("cash") or [None])[0]))
        row += 1

    # Anchos de columna
    for col_letter, width in zip("ABCDEFGH", [12, 12, 14, 14, 14, 16, 14, 14]):
        ws.column_dimensions[col_letter].width = width

    out = out_root / ticker / f"{ticker}_resumen.xlsx"
    wb.save(out)
    return out


def export_markdown(ticker: str, extractions: list[dict], out_root: Path) -> Path:
    """Genera un .md visual y fácil de leer."""
    # Ordenar por fecha desc
    extractions_sorted = sorted(extractions, key=lambda x: x.get("filing_date", ""), reverse=True)
    # Para el histórico, 1 fila por año. Priorizar 10-K (anual) sobre 10-Q (trimestral).
    by_year: dict[str, dict] = {}
    for ext in extractions_sorted:
        year = ext.get("filing_date", "")[:4]
        existing = by_year.get(year)
        # Si no hay nada, o si el actual es 10-K y el existente no, lo reemplaza
        if not existing:
            by_year[year] = ext
        elif ext.get("form") == "10-K" and existing.get("form") != "10-K":
            by_year[year] = ext
    rows = sorted(by_year.values(), key=lambda x: x.get("filing_date", ""), reverse=True)

    # Para el "último año": preferir el 10-K más reciente
    ten_k = [e for e in extractions_sorted if e.get("form") == "10-K"]
    if ten_k:
        latest = ten_k[0]
    else:
        latest = rows[0] if rows else None

    # Para "año anterior": el 10-K previo
    if ten_k and len(ten_k) > 1:
        previous = ten_k[1]
    else:
        previous = rows[1] if len(rows) > 1 else None

    def m(ext, key):
        if not ext:
            return None
        v = ext.get("key_metrics", {}).get(key)
        if isinstance(v, list) and v:
            return v[0]
        return None

    def yoy(key):
        c = m(latest, key)
        p = m(previous, key)
        if c is None or p is None or p == 0:
            return ""
        try:
            return f"{(c - p) / abs(p) * 100:+.1f}%"
        except Exception:
            return ""

    md = []
    md.append(f"# {ticker} - Reporte financiero\n")
    md.append(f"_Generado: {datetime.now().strftime('%Y-%m-%d %H:%M')}_\n")
    md.append(f"_Filings analizados: {len(extractions)}_\n")
    md.append("")
    md.append("---")
    md.append("")

    if latest:
        rev = m(latest, "total_revenue")
        ni = m(latest, "net_income")
        op = m(latest, "operating_income")
        cash = m(latest, "cash")
        assets = m(latest, "total_assets")
        liab = m(latest, "total_liabilities")
        equity = m(latest, "total_equity")
        md.append(f"## Último año fiscal completo ({latest.get('form')})\n")
        md.append(f"**{latest.get('filing_date', '')[:4]}** "
                  f"(filing {latest.get('filing_date', '')})\n")
        md.append("")
        md.append("| Métrica | Valor | vs año anterior |")
        md.append("|---|---:|---:|")
        if rev is not None:
            md.append(f"| **Revenue** | **{_fmt_money(rev)}** | {yoy('total_revenue')} |")
        if ni is not None:
            md.append(f"| **Beneficio neto** | **{_fmt_money(ni)}** | {yoy('net_income')} |")
        if op is not None:
            md.append(f"| Operating income | {_fmt_money(op)} | {yoy('operating_income')} |")
        if cash is not None:
            md.append(f"| Caja | {_fmt_money(cash)} | {yoy('cash')} |")
        if assets is not None:
            md.append(f"| Activos totales | {_fmt_money(assets)} | {yoy('total_assets')} |")
        if liab is not None:
            md.append(f"| Pasivos totales | {_fmt_money(liab)} | {yoy('total_liabilities')} |")
        if equity is not None:
            md.append(f"| Patrimonio | {_fmt_money(equity)} | {yoy('total_equity')} |")
        md.append("")

        # Ratios
        ratios = []
        if assets and liab is not None and assets:
            try:
                dte = liab / assets * 100
                ratios.append(f"- **Deuda/Activos**: {dte:.1f}%")
            except Exception:
                pass
        if rev and ni is not None and rev:
            try:
                nm = ni / rev * 100
                ratios.append(f"- **Margen neto**: {nm:.2f}%")
            except Exception:
                pass
        if rev and op is not None and rev:
            try:
                om = op / rev * 100
                ratios.append(f"- **Margen operativo**: {om:.2f}%")
            except Exception:
                pass
        if rev and op is not None and op:
            try:
                cr = rev / op
                ratios.append(f"- **Activo/Operativo**: {cr:.2f}x")
            except Exception:
                pass
        if ratios:
            md.append("### Ratios clave\n")
            md.extend(ratios)
            md.append("")

    md.append("---")
    md.append("")
    md.append("## Histórico (último filing de cada año)\n")
    md.append("| Año | Form | Revenue | Net Income | Op. Income | Caja | Activos |")
    md.append("|---:|:--|---:|---:|---:|---:|---:|")
    for r in sorted(rows, key=lambda x: x.get("filing_date", "")):
        year = r.get("filing_date", "")[:4]
        form = r.get("form", "")
        rev = m(r, "total_revenue")
        ni = m(r, "net_income")
        op = m(r, "operating_income")
        cash = m(r, "cash")
        assets = m(r, "total_assets")
        md.append(
            f"| **{year}** | {form} | {_fmt_money(rev)} | "
            f"{_fmt_money(ni)} | {_fmt_money(op)} | "
            f"{_fmt_money(cash)} | {_fmt_money(assets)} |"
        )
    md.append("")

    md.append("---")
    md.append("")
    md.append("## Gráficos de tendencia\n")

    if rows:
        md.append("### Revenue\n")
        md.append("```")
        sorted_asc = sorted(rows, key=lambda x: x.get("filing_date", ""))
        max_rev = max((m(r, "total_revenue") or 0) for r in sorted_asc) or 1
        for r in sorted_asc:
            year = r.get("filing_date", "")[:4]
            rev = m(r, "total_revenue") or 0
            bar_len = int(40 * rev / max_rev) if max_rev else 0
            md.append(f"  {year}  {'█' * bar_len} {_fmt_money(rev)}")
        md.append("```")
        md.append("")

        md.append("### Net Income\n")
        md.append("```")
        max_ni = max((abs(m(r, "net_income") or 0)) for r in sorted_asc) or 1
        for r in sorted_asc:
            year = r.get("filing_date", "")[:4]
            ni_v = m(r, "net_income")
            ni_abs = abs(ni_v) if ni_v is not None else 0
            bar_len = int(40 * ni_abs / max_ni) if max_ni else 0
            sign = "+" if (ni_v or 0) >= 0 else "-"
            md.append(f"  {year}  {'█' * bar_len} {sign}{_fmt_money(ni_abs)}")
        md.append("```")
        md.append("")

        md.append("### Margen neto\n")
        md.append("```")
        for r in sorted_asc:
            year = r.get("filing_date", "")[:4]
            rev = m(r, "total_revenue")
            ni_v = m(r, "net_income")
            if rev and ni_v is not None and rev:
                try:
                    pct = ni_v / rev * 100
                    bar_len = int(40 * max(0, pct) / 50)  # 50% sería el "full bar"
                    md.append(f"  {year}  {'█' * bar_len} {pct:5.2f}%")
                except Exception:
                    md.append(f"  {year}  -")
            else:
                md.append(f"  {year}  -")
        md.append("```")
        md.append("")

    md.append("---")
    md.append("")
    md.append("## Filings descargados\n")
    for ext in extractions_sorted:
        md.append(f"- `{ext.get('filing_date', '')}` - {ext.get('form', '')} - `{ext.get('source', '')}`")
    md.append("")
    md.append("---")
    md.append("")
    md.append("_Datos extraídos de los filings oficiales de la SEC (EDGAR)._")
    md.append("_Este documento se generó automáticamente. Verifica los números con el original._")
    md.append("")

    out = out_root / ticker / f"{ticker}_reporte.md"
    out.write_text("\n".join(md), encoding="utf-8")
    return out


# ============================================================
# MODO CONFIGURACIÓN
# ============================================================


def show_config(cfg: AppConfig) -> str:
    out = []
    out.append("")
    out.append("┌─ Configuración actual " + "─" * 41)
    out.append(f"│ 1. User-Agent:    {cfg.user_agent}")
    out.append(f"│ 2. Carpeta datos: {cfg.out_dir.resolve()}")
    out.append(f"│ 3. Forms default: {', '.join(cfg.default_forms)}")
    out.append(f"│ 4. Años default:  {cfg.default_years}")
    out.append("│")
    out.append("│ Comandos: numero para editar | ENTER para volver")
    out.append("└" + "─" * 60)
    return "\n".join(out)


def edit_config(cfg: AppConfig) -> AppConfig:
    """Bucle de edición. Devuelve la config (posiblemente modificada)."""
    while True:
        print(show_config(cfg))
        raw = input("  Editar [1-4] o Enter para salir: ").strip()
        if not raw:
            return cfg
        if raw == "1":
            print("  Formato: 'Nombre Apellido email@dominio.com'")
            print("  (también válido: solo 'email@dominio.com')")
            print(f"  Actual: {cfg.user_agent}")
            new = input("  Nuevo User-Agent: ").strip()
            if not new:
                print("  (sin cambios)")
                continue
            # Detectar si es solo email o "Nombre email"
            m = re.match(r"^(.*?\s+)?(\S+@\S+\.\S+)\s*$", new)
            if not m:
                print("  ✗ Formato inválido. Use 'Nombre email@dominio.com'")
                continue
            name_part = (m.group(1) or "").strip()
            email_part = m.group(2)
            ok, email_norm, err = validate_email(email_part)
            if not ok:
                print(f"  ✗ {err}")
                continue
            # Si no hay nombre, usar el email solo
            if not name_part:
                cfg.user_agent = email_norm
                print(f"  ✓ User-Agent: {email_norm}")
            else:
                # El nombre se mantiene como el usuario lo escribió (puede tener mayúsculas intencionales)
                # pero el email siempre en minúsculas
                cfg.user_agent = f"{name_part} {email_norm}"
                print(f"  ✓ User-Agent: {name_part} {email_norm}")
        elif raw == "2":
            current_abs = cfg.out_dir.resolve()
            print(f"  Actual: {current_abs}")
            print("  Escribe una ruta absoluta o relativa.")
            print("  - Ruta absoluta: D:\\datos\\sec")
            print("  - Relativa: se resuelve desde la carpeta del script")
            print("  - '.' : vuelve a la carpeta por defecto")
            print("  - Enter : mantiene la actual")
            new = input(f"  Nueva carpeta: ").strip()
            if not new:
                print("  (sin cambios)")
                continue
            if new == ".":
                new = str(DEFAULT_OUT)
            p = Path(new).expanduser()
            if not p.is_absolute():
                # Resolver desde la carpeta del script, no desde cwd
                p = (Path(__file__).parent / p).resolve()
            else:
                p = p.resolve()
            try:
                p.mkdir(parents=True, exist_ok=True)
                cfg.out_dir = p
                print(f"  ✓ Carpeta: {p}")
            except Exception as e:
                print(f"  ✗ No se pudo crear: {e}")
        elif raw == "3":
            print(f"  Formularios disponibles: {', '.join(DOC_ALIASES.keys())}")
            print(f"  Actual: {', '.join(cfg.default_forms)}")
            new = input("  Nuevos forms (separados por coma): ").strip()
            if new:
                docs = parse_documents(new)
                if docs:
                    cfg.default_forms = docs
                    print(f"  ✓ Forms: {', '.join(docs)}")
                else:
                    print("  ✗ No reconozco esos formularios")
        elif raw == "4":
            new = input(f"  Años de histórico [{cfg.default_years}]: ").strip()
            try:
                cfg.default_years = max(1, int(new))
                print(f"  ✓ Años: {cfg.default_years}")
            except ValueError:
                print("  ✗ Número inválido")
        else:
            print("  ✗ Opción no reconocida")


# ============================================================
# AYUDA
# ============================================================


HELP_TEXT = r"""
  ┌──────────────────────────────────────────────────────────┐
  │  SEC Filings Downloader — Ayuda                          │
  └──────────────────────────────────────────────────────────┘

  COMANDOS ESPECIALES (en el prompt "Ticker")
  ───────────────────────────────────────────
    TICKER           -> descargar ese ticker
    SALIR / Q        -> terminar
    CONFIG           -> entrar en configuración
    AYUDA / ?        -> esta ayuda

  DOCUMENTOS (separar con coma o espacio)
  ────────────────────────────────────────
    10-K, 10-Q, 8-K, DEF 14A
    Alias: 10k 10q 8k | todos | all | *
    DEF 14A -> DEF | proxy

  PERIODO
  ───────
    2024                  un año
    2020 to 2024          rango (también 2020-2024)
    5y / 5a               últimos 5 años
    1q                    año en curso
    Enter                 default (5 últimos años)

  ATRIBUTOS DE ENTRADA
  ────────────────────
    Documentos:
      - 10-K y 10-Q por defecto
      - Enter vacío = usar default
      - "todos" o "all" = todos los formularios
      - Acepta mayúsculas y minúsculas

    Ticker:
      - Mayúsculas automáticas
      - Soporta clase: BRK.A, BF.B, RDS-A
      - Si escribes "tsla" -> "TSLA"

  SALIDA TRAS DESCARGA
  ────────────────────
    - Progreso con barra y ETA
    - Resumen inmediato: revenue, net income
    - Pregunta si exportar informe:
        e = Excel + Markdown
        m = solo Markdown
        n = no exportar

  REPORTES GENERADOS
  ──────────────────
    TICKER_resumen.xlsx    Tabla con métricas por año
    TICKER_reporte.md      Informe visual con gráficos
    summary.json           Datos en JSON

  COMPORTAMIENTO
  ──────────────
    - Si ya existe el filing, NO lo re-descarga
    - Si ya existe el .json, NO lo re-extrae
    - Si no hay datos para el periodo, avisa
    - Si el ticker no existe en SEC, lo valida

  CONFIGURACIÓN (comando CONFIG)
  ──────────────────────────────
    1. User-Agent     (formato: "Nombre email@dominio.com")
    2. Carpeta datos  (ruta absoluta; "." = default)
    3. Forms default  (lista por defecto)
    4. Años default   (para el Enter del periodo)

  VALIDACIÓN DE EMAIL
  ───────────────────
    - Siempre se guarda en minúsculas
    - Rechaza placeholders: example.com, tu@email.com
    - Formato: usuario@dominio.ext

  ATAJOS
  ──────
    Si ya estás en la carpeta del proyecto:
      .venv\Scripts\python sec.py AAPL
      .venv\Scripts\python sec.py AAPL MSFT NVDA
      .venv\Scripts\python sec.py --one-shot AAPL

  PROBLEMAS COMUNES
  ─────────────────
    403 Forbidden    -> User-Agent con email real
    "ruta no existe" -> Lanza desde C:\sec_script
    Emojis raros     -> Usa Windows Terminal
"""


# ============================================================
# CLI
# ============================================================


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="SEC Downloader interactivo.")
    p.add_argument("--ua", default=None, help="User-Agent")
    p.add_argument("--ua-from-env", action="store_true", help="UA desde SEC_USER_AGENT")
    p.add_argument("--out", type=Path, default=None, help="Carpeta de salida")
    p.add_argument("--one-shot", metavar="TICKER", help="Modo no interactivo")
    return p.parse_args()


def main() -> int:
    # Forzar UTF-8 en salida (cp1252 en cmd por defecto)
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

    args = parse_args()

    # Cargar config
    cfg = load_config()
    if args.ua:
        cfg.user_agent = args.ua
    if args.ua_from_env:
        ua = os.environ.get("SEC_USER_AGENT", "")
        if ua:
            cfg.user_agent = ua
    if args.out:
        cfg.out_dir = args.out
    cfg.out_dir.mkdir(parents=True, exist_ok=True)

    client = EdgarClient(user_agent=cfg.user_agent)
    hist = load_history()

    print()
    print("=" * 60)
    print("  SEC Filings Downloader - Modo interactivo")
    print("=" * 60)
    print(f"  UA: {cfg.user_agent}")
    print(f"  Out: {cfg.out_dir.resolve()}")
    print("  Escribe AYUDA para ver comandos.")

    # One-shot
    if args.one_shot:
        ticker = args.one_shot.upper()
        if not re.match(r"^[A-Z][A-Z0-9\.\-]{0,5}$", ticker):
            print(f"Ticker inválido: {ticker}")
            return 1
        ok, cik = ticker_exists(client, ticker)
        if not ok:
            print(f"❌ Ticker {ticker} no existe en SEC")
            return 1
        current_year = datetime.now().year
        result = download_ticker(client, ticker, cfg.default_forms,
                                 current_year, current_year, cfg.out_dir)
        add_to_history(ticker, hist)
        save_history(hist)
        return 0

    # Interactivo
    while True:
        try:
            print()
            print("─" * 60)
            ticker = prompt_ticker(hist)
            if ticker == "SALIR" or ticker == "":
                print("👋 Hasta luego")
                save_history(hist)
                save_config(cfg)
                return 0
            if ticker == "CONFIG":
                cfg = edit_config(cfg)
                save_config(cfg)
                # Recrear cliente si cambió el UA
                client = EdgarClient(user_agent=cfg.user_agent)
                print("  ✓ Configuración guardada")
                continue
            if ticker == "AYUDA":
                print(HELP_TEXT)
                continue
            if not ticker:
                print("  ✗ Ticker inválido")
                continue

            # Validar ticker
            print(f"  🔍 Validando {ticker}...", end=" ", flush=True)
            ok, cik = ticker_exists(client, ticker)
            if not ok:
                print("❌ no existe en SEC")
                continue
            print(f"✓ CIK {cik}")

            docs = prompt_documents(cfg)
            print(f"  → Documentos: {', '.join(docs)}")

            period = None
            while period is None:
                period = prompt_period(cfg)
            year_from, year_to = period
            if year_from == year_to:
                print(f"  → Periodo: {year_from}")
            else:
                print(f"  → Periodo: {year_from} a {year_to}")

            print()
            result = download_ticker(client, ticker, docs, year_from, year_to, cfg.out_dir)

            if result["found"] == 0:
                print(f"\n   ⚠️  No hay información para {ticker} en {year_from}-{year_to}.")
                continue

            print()
            print(f"   📊 Descargados: {result['downloaded']} | "
                  f"Ya existían: {result['skipped']} | "
                  f"Errores: {result['errors']}")
            print(f"   💾 Tamaño total: {format_size(result['size_total'])}")
            print(f"   ⏱  Tiempo: {format_duration(result['elapsed'])}")
            print(f"   📅 Años con datos: {', '.join(str(y) for y in result['years_with_data'])}")
            print(f"   📁 Carpeta: {cfg.out_dir.resolve()}")
            add_to_history(ticker, hist)

            # Extraer métricas
            print()
            print("   🔍 Extrayendo métricas...", end=" ", flush=True)
            ticker_dir = cfg.out_dir / ticker
            extractions = extract_filings(ticker_dir)
            write_summary(ticker, extractions, cfg.out_dir)
            print(f"✓ {len(extractions)} filings procesados")

            # Resumen inmediato
            if extractions:
                latest = sorted(extractions, key=lambda x: x.get("filing_date", ""), reverse=True)[0]
                m = latest.get("key_metrics", {})
                print()
                print("   💡 Último año fiscal:")
                rev = (m.get("total_revenue") or [None])[0]
                ni = (m.get("net_income") or [None])[0]
                if rev is not None:
                    print(f"      Revenue:     {_fmt_money(rev)}")
                if ni is not None:
                    print(f"      Net Income:  {_fmt_money(ni)}")

            # Preguntar por export
            print()
            print("   📤 Exportar informe? (e=Excel + Markdown, m=solo Markdown, n=no)")
            exp = input("   [e/m/n]: ").strip().lower()
            if exp in ("e", "m", "xlsx", "md", "excel", "markdown"):
                if exp in ("e", "xlsx", "excel"):
                    out = export_excel(ticker, extractions, cfg.out_dir)
                    if out:
                        print(f"   ✓ Excel:  {out}")
                md_out = export_markdown(ticker, extractions, cfg.out_dir)
                if exp in ("e", "m", "md", "markdown"):
                    print(f"   ✓ Markdown: {md_out}")
            print()
        except KeyboardInterrupt:
            print("\n👋 Cancelado")
            save_history(hist)
            save_config(cfg)
            return 0
        except Exception as e:
            print(f"\n   ❌ Error inesperado: {e}")
            import traceback
            traceback.print_exc()
            continue


if __name__ == "__main__":
    sys.exit(main())
