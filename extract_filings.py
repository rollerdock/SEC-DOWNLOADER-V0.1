"""
Extractor de texto y datos financieros desde filings HTML de la SEC.

Convierte los .htm enormes en:
  - .txt con el texto limpio
  - .json con los datos financieros principales extraídos del HTML

No usa XBRL completo (eso sería otra iteración con `arelle` o `xbrl`).
Aquí extraemos los números clave de los estados financieros tal y como
aparecen en el HTML, que es lo que cubre el 95% del análisis fundamental.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, asdict
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

# ============================================================
# EXTRACCIÓN DE TEXTO LIMPIO
# ============================================================


class _TextExtractor(HTMLParser):
    """Convierte HTML a texto plano preservando saltos entre bloques."""

    BLOCK_TAGS = {
        "p", "div", "tr", "br", "h1", "h2", "h3", "h4", "h5", "h6",
        "li", "td", "th", "table",
    }
    SKIP_TAGS = {"script", "style"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._skip_depth = 0

    def handle_starttag(self, tag, attrs):
        if tag in self.SKIP_TAGS:
            self._skip_depth += 1
            return
        if tag in self.BLOCK_TAGS:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in self.SKIP_TAGS and self._skip_depth > 0:
            self._skip_depth -= 1
            return
        if tag in {"tr", "table"}:
            self.parts.append("\n")
        elif tag in {"td", "th"}:
            self.parts.append("\t")

    def handle_data(self, data):
        if self._skip_depth == 0:
            self.parts.append(data)

    def get_text(self) -> str:
        text = "".join(self.parts)
        # Normalizar espacios: cada línea sin espacios al inicio/fin
        lines = [ln.strip() for ln in text.splitlines()]
        # Colapsar líneas vacías múltiples
        out: list[str] = []
        prev_blank = False
        for ln in lines:
            if not ln:
                if not prev_blank:
                    out.append("")
                prev_blank = True
            else:
                out.append(ln)
                prev_blank = False
        return "\n".join(out).strip()


def html_to_text(html: str) -> str:
    """Convierte HTML SEC a texto plano legible."""
    parser = _TextExtractor()
    try:
        parser.feed(html)
    except Exception:
        # Fallback: regex brutal
        text = re.sub(r"<[^>]+>", " ", html)
        return re.sub(r"\s+", " ", text).strip()
    return parser.get_text()


# ============================================================
# EXTRACCIÓN DE NÚMEROS FINANCIEROS
# ============================================================

# Patrones para localizar secciones de estados financieros.
# La SEC usa headings como "CONSOLIDATED BALANCE SHEETS", etc.
SECTION_PATTERNS = {
    "income_statement": [
        r"CONSOLIDATED\s+STATEMENTS?\s+OF\s+(OPERATIONS|INCOME|EARNINGS)",
        r"CONSOLIDATED\s+INCOME\s+STATEMENTS?",
        r"STATEMENTS?\s+OF\s+OPERATIONS",
    ],
    "balance_sheet": [
        r"CONSOLIDATED\s+BALANCE\s+SHEETS?",
        r"BALANCE\s+SHEETS?",
    ],
    "cash_flow": [
        r"CONSOLIDATED\s+STATEMENTS?\s+OF\s+CASH\s+FLOWS?",
        r"STATEMENTS?\s+OF\s+CASH\s+FLOWS?",
    ],
}


def find_sections(text: str) -> dict[str, tuple[int, int]]:
    """
    Devuelve rangos de inicio/fin de cada sección financiera.

    Truco: en 10-K, los headings como "CONSOLIDATED STATEMENTS OF INCOME"
    aparecen primero en:
      1) el índice de páginas (table of contents)
      2) el informe del auditor
      3) finalmente, los estados financieros reales.

    Estrategia: scoring por posición. La aparición correcta suele:
      - No estar rodeada de números de página cortos ("29", "30").
      - Tener "(In millions" o "(In thousands" justo después.
      - Tener un label de inicio de estado ("Net sales", "Total assets", etc.)
        en sus primeros 1500 caracteres.
    """
    section_signals = {
        "income_statement": [
            r"\(in millions",
            r"net sales",
            r"total revenues?",
            r"cost of (sales|revenues?)",
        ],
        "balance_sheet": [
            r"\(in millions",
            r"total assets",
            r"total liabilities",
        ],
        "cash_flow": [
            r"\(in millions",
            r"cash flows from operating",
            r"net cash",
        ],
    }

    def score_window(p: int) -> int:
        """Puntúa una posición: a más señales reales, más alta la puntuación."""
        window = text[p:p + 1500].lower()
        # Penalizar índice (números de página cortos)
        first_lines = [
            ln.strip() for ln in window.splitlines()[:6] if ln.strip()
        ]
        score = 0
        if any(re.fullmatch(r"\d{1,3}", ln) for ln in first_lines[:3]):
            score -= 10
        # Premiar señales de estado financiero real
        for pat in section_signals.get(name, []):
            if re.search(pat, window, re.IGNORECASE):
                score += 3
        return score

    sections: dict[str, tuple[int, int]] = {}
    for name, patterns in SECTION_PATTERNS.items():
        positions: list[int] = []
        for pat in patterns:
            for m in re.finditer(pat, text, re.IGNORECASE):
                positions.append(m.start())
        if not positions:
            continue
        # Puntuar cada posición
        scored = sorted(
            ((score_window(p), p) for p in positions),
            key=lambda x: (-x[0], x[1]),  # mejor score, luego más temprana
        )
        best_score, start = scored[0]
        if best_score < 0:
            # Todas estaban en índices; usar la última
            start = positions[-1]
        end_m = re.search(
            r"see\s+accompanying\s+notes|^\s*F-\d+",
            text[start:],
            re.IGNORECASE | re.MULTILINE,
        )
        end = start + end_m.start() if end_m else min(start + 30000, len(text))
        sections[name] = (start, end)
    return sections


# Regex para números tipo "$ 123,456" o "(123,456)" (paréntesis = negativo)
NUM_RE = re.compile(
    r"""
    (?P<sign>\()?                     # paréntesis abierto = negativo
    \$\s*
    (?P<num>[\d,]+(?:\.\d+)?)
    \s*\)?                             # paréntesis cerrado
    """,
    re.VERBOSE,
)


def parse_number(raw: str, negative: bool) -> float | None:
    try:
        n = float(raw.replace(",", ""))
    except ValueError:
        return None
    return -n if negative else n


# Regex de líneas de un estado financiero: label + secuencia de números.
# Capturamos: label hasta primer número, luego todos los números.
LINE_RE = re.compile(
    r"""
    ^(?P<label>[A-Za-z][\w\s,&\-\./\(\)\u2014\u2013']{2,80}?)  # texto del label
    \s+
    (?P<nums>(?:[\(\$]?[\d,]+(?:\.\d+)?[\)\s\$]*\s*){1,8})     # 1-8 números
    \s*$
    """,
    re.VERBOSE | re.MULTILINE,
)


@dataclass
class FinancialLine:
    label: str
    values: list[float]
    raw: str = ""


def extract_financial_lines(section_text: str, max_lines: int = 200) -> list[FinancialLine]:
    """
    Extrae líneas tipo label + números de un estado financiero.

    El HTML de la SEC suele poner cada celda en su propia línea, así que un
    label va seguido de N líneas con números (o no) hasta el próximo label.
    Reconstruimos cada fila agrupando: label + siguientes líneas hasta el
    siguiente label.
    """
    # 1) Tokenizar el texto: cada línea no vacía es un token.
    raw_lines = [ln.strip() for ln in section_text.splitlines() if ln.strip()]

    # 2) Clasificar cada línea: label (texto con letras) vs number vs dollar-only.
    NUMBER_RE = re.compile(r"^[\(\-]?\$?[\d,]+(?:\.\d+)?[\)]?$")
    DOLLAR_ONLY = re.compile(r"^\$+$")
    tokens: list[str] = []
    for ln in raw_lines:
        if DOLLAR_ONLY.match(ln):
            continue  # "$" suelto entre celdas: ignorar
        if NUMBER_RE.match(ln):
            tokens.append(ln)
        else:
            tokens.append("__LABEL__" + ln)

    # 3) Agrupar: cada bloque empieza con un LABEL y le siguen 1-8 números.
    out: list[FinancialLine] = []
    i = 0
    while i < len(tokens) and len(out) < max_lines:
        if not tokens[i].startswith("__LABEL__"):
            i += 1
            continue
        label = tokens[i].replace("__LABEL__", "").strip()
        i += 1
        # Consumir hasta 8 números consecutivos
        values: list[float] = []
        raw_pieces: list[str] = [label]
        while i < len(tokens) and len(values) < 8:
            if tokens[i].startswith("__LABEL__"):
                break
            m = NUMBER_RE.match(tokens[i])
            if m:
                val = parse_number(tokens[i], "(" in tokens[i])
                if val is not None:
                    values.append(val)
                    raw_pieces.append(tokens[i])
            i += 1
        if not values or len(label) < 3:
            continue
        out.append(
            FinancialLine(
                label=label,
                values=values,
                raw=" ".join(raw_pieces),
            )
        )
    return out


# Labels que nos interesan priorizar.
# Cada clave es un fragmento que debe aparecer (case-insensitive) en el label
# normalizado. El primer match gana, así que los más específicos van primero.
KEY_LABELS = {
    # --- Income statement ---
    "total revenues": "total_revenue",
    "total revenue": "total_revenue",
    "net revenues": "total_revenue",
    "net revenue": "total_revenue",
    "net sales": "total_revenue",
    "total net sales": "total_revenue",
    "revenue": "total_revenue",
    "sales": "total_revenue",
    "cost of revenue": "cost_of_revenue",
    "cost of revenues": "cost_of_revenue",
    "cost of sales": "cost_of_revenue",
    "cost of goods sold": "cost_of_revenue",
    "cost of products sold": "cost_of_revenue",
    "gross margin": "gross_profit",
    "gross profit": "gross_profit",
    "operating income": "operating_income",
    "income from operations": "operating_income",
    "operating loss": "operating_loss",
    "loss from operations": "operating_loss",
    "net income": "net_income",
    "net loss": "net_loss",
    "earnings per share": "eps_basic",
    "diluted earnings per share": "eps_diluted",
    "basic earnings per share": "eps_basic",
    # --- Balance sheet ---
    "total assets": "total_assets",
    "total liabilities": "total_liabilities",
    "total stockholders' equity": "total_equity",
    "total shareholders' equity": "total_equity",
    "total equity": "total_equity",
    "stockholders' equity": "total_equity",
    "shareholders' equity": "total_equity",
    "cash and cash equivalents": "cash",
    "long-term debt": "long_term_debt",
    "long term debt": "long_term_debt",
    "total debt": "total_debt",
    # --- Cash flow ---
    "cash flow from operations": "operating_cash_flow",
    "net cash provided by operating": "operating_cash_flow",
    "net cash from operating": "operating_cash_flow",
    "cash used in operating": "operating_cash_flow",
    "capital expenditures": "capex",
    "purchases of property": "capex",
    "purchases of equipment": "capex",
    "free cash flow": "free_cash_flow",
}


def _normalize_label(label: str) -> str:
    return re.sub(r"\s+", " ", label.lower().strip().rstrip(".,:;"))


def find_key_metrics(lines: list[FinancialLine]) -> dict[str, list[float]]:
    """
    Devuelve métricas clave -> lista de valores (por columna).

    Reglas para evitar falsos positivos:
      - El match debe ser al inicio del label, no en medio (evita que "sales"
        matchee dentro de "Sales of products" cuando ya hay otro más específico).
      - Algunos labels requieren valor no-cero y mínimo N valores (un label
        financiero suele tener 1-4 columnas).
    """
    metrics: dict[str, list[float]] = {}
    # Ordenar para que los matches más específicos se evalúen primero
    sorted_keys = sorted(KEY_LABELS.items(), key=lambda x: -len(x[0]))
    for line in lines:
        norm = _normalize_label(line.label)
        # Filtrar líneas que claramente no son labels financieros
        if len(norm) > 80 or len(line.values) > 8:
            continue
        for key_label, key_name in sorted_keys:
            if key_name in metrics:
                continue  # ya tenemos esta métrica
            if not norm.startswith(key_label) and key_label not in norm:
                continue
            # Verificar que no es un match espurio: el label debe ser razonable
            if len(line.values) == 0:
                continue
            # Para revenue, el primer valor debe ser "grande" (>100 millones)
            if key_name == "total_revenue" and abs(line.values[0]) < 100:
                continue
            metrics[key_name] = line.values
            break
    return metrics


# ============================================================
# API PRINCIPAL
# ============================================================


@dataclass
class ExtractedFiling:
    source_path: str
    text_path: str
    sections_found: list[str]
    key_metrics: dict[str, list[float]]
    raw_line_count: int


def extract_filing(htm_path: Path, out_dir: Path | None = None) -> ExtractedFiling:
    """
    Extrae texto y métricas de un filing HTML.
    Genera:
      <nombre>.txt   -> texto limpio
      <nombre>.json  -> métricas y secciones
    """
    out_dir = out_dir or htm_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    html = htm_path.read_text(encoding="utf-8", errors="ignore")
    text = html_to_text(html)

    txt_path = out_dir / (htm_path.stem + ".txt")
    txt_path.write_text(text, encoding="utf-8")

    sections = find_sections(text)
    all_lines: list[FinancialLine] = []
    for name, (start, end) in sections.items():
        section_text = text[start:end]
        all_lines.extend(extract_financial_lines(section_text))

    metrics = find_key_metrics(all_lines)

    json_path = out_dir / (htm_path.stem + ".json")
    payload = {
        "source": htm_path.name,
        "sections_found": list(sections.keys()),
        "line_count": len(all_lines),
        "key_metrics": metrics,
    }
    json_path.write_text(
        json.dumps(payload, indent=2, ensure_ascii=False),
        encoding="utf-8",
    )

    return ExtractedFiling(
        source_path=str(htm_path),
        text_path=str(txt_path),
        sections_found=list(sections.keys()),
        key_metrics=metrics,
        raw_line_count=len(all_lines),
    )


# ============================================================
# CLI
# ============================================================

if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Uso: python extract_filings.py <archivo.htm> [archivo2.htm ...]")
        sys.exit(1)

    for arg in sys.argv[1:]:
        path = Path(arg)
        if not path.exists():
            print(f"❌ No existe: {path}")
            continue
        print(f"🔍 Extrayendo {path.name}...")
        result = extract_filing(path)
        print(f"   📝 Texto: {result.text_path}")
        print(f"   📊 Secciones: {result.sections_found}")
        print(f"   🔢 Líneas: {result.raw_line_count}")
        print(f"   🎯 Métricas: {list(result.key_metrics.keys())}")
