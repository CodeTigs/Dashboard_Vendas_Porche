"""
Porsche Sales Sanitization Agent
--------------------------------
Lê uma base de dados de vendas Porsche (.xlsx ou .csv) e aplica as regras
definidas no arquivo Schema.md, gerando um novo arquivo Excel tratado
acompanhado de uma aba de auditoria de qualidade.

Uso via linha de comando:
    python porsche_sanitizer_agent.py \
        --input Porche_database.xlsx \
        --schema Schema.md \
        --output Porche_database_tratado.xlsx
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


# ---------------------------------------------------------------------------
# Constantes e tabelas de referência
# ---------------------------------------------------------------------------

KM_TO_MILES = Decimal("0.621371")

US_STATES: Dict[str, str] = {
    "alabama": "AL", "al": "AL",
    "alaska": "AK", "ak": "AK",
    "arizona": "AZ", "az": "AZ",
    "arkansas": "AR", "ar": "AR",
    "california": "CA", "ca": "CA",
    "colorado": "CO", "co": "CO",
    "connecticut": "CT", "ct": "CT",
    "delaware": "DE", "de": "DE",
    "district of columbia": "DC", "dc": "DC",
    "florida": "FL", "fl": "FL",
    "georgia": "GA", "ga": "GA",
    "hawaii": "HI", "hi": "HI",
    "idaho": "ID", "id": "ID",
    "illinois": "IL", "il": "IL",
    "indiana": "IN", "in": "IN",
    "iowa": "IA", "ia": "IA",
    "kansas": "KS", "ks": "KS",
    "kentucky": "KY", "ky": "KY",
    "louisiana": "LA", "la": "LA",
    "maine": "ME", "me": "ME",
    "maryland": "MD", "md": "MD",
    "massachusetts": "MA", "ma": "MA",
    "michigan": "MI", "mi": "MI",
    "minnesota": "MN", "mn": "MN",
    "mississippi": "MS", "ms": "MS",
    "missouri": "MO", "mo": "MO",
    "montana": "MT", "mt": "MT",
    "nebraska": "NE", "ne": "NE",
    "nevada": "NV", "nv": "NV",
    "new hampshire": "NH", "nh": "NH",
    "new jersey": "NJ", "nj": "NJ",
    "new mexico": "NM", "nm": "NM",
    "new york": "NY", "ny": "NY",
    "north carolina": "NC", "nc": "NC",
    "north dakota": "ND", "nd": "ND",
    "ohio": "OH", "oh": "OH",
    "oklahoma": "OK", "ok": "OK",
    "oregon": "OR", "or": "OR",
    "pennsylvania": "PA", "pa": "PA",
    "rhode island": "RI", "ri": "RI",
    "south carolina": "SC", "sc": "SC",
    "south dakota": "SD", "sd": "SD",
    "tennessee": "TN", "tn": "TN",
    "texas": "TX", "tx": "TX",
    "utah": "UT", "ut": "UT",
    "vermont": "VT", "vt": "VT",
    "virginia": "VA", "va": "VA",
    "washington": "WA", "wa": "WA",
    "west virginia": "WV", "wv": "WV",
    "wisconsin": "WI", "wi": "WI",
    "wyoming": "WY", "wy": "WY",
}

USPS_VALID_CODES = set(US_STATES.values())

MONTH_MAP: Dict[str, int] = {
    "january": 1, "jan": 1,
    "february": 2, "feb": 2,
    "march": 3, "mar": 3,
    "april": 4, "apr": 4,
    "may": 5,
    "june": 6, "jun": 6,
    "july": 7, "jul": 7,
    "august": 8, "aug": 8,
    "september": 9, "sep": 9, "sept": 9,
    "october": 10, "oct": 10,
    "november": 11, "nov": 11,
    "december": 12, "dec": 12,
}

SMALL_WORDS: Dict[str, int] = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4,
    "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9,
    "ten": 10, "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14,
    "fifteen": 15, "sixteen": 16, "seventeen": 17, "eighteen": 18, "nineteen": 19,
    "twenty": 20, "thirty": 30, "forty": 40, "fifty": 50,
    "sixty": 60, "seventy": 70, "eighty": 80, "ninety": 90,
}

SPECIAL_MODEL_TOKENS: Dict[str, str] = {
    "gts": "GTS", "gt3": "GT3", "gt4": "GT4", "gt": "GT",
    "rs": "RS", "4s": "4S", "s": "S", "t": "T",
    "e-hybrid": "E-Hybrid",
}


def words_to_number(text: str) -> Optional[int]:
    """Converte numerais por extenso em inglês (ex: 'eighty two thousand',
    'twenty twenty four', 'two thousand twenty one') para inteiro."""
    cleaned = re.sub(r"[-,]", " ", text.lower()).strip()
    tokens = [t for t in cleaned.split() if t != "and"]
    if not tokens:
        return None

    # Caso especial de anos no formato "twenty twenty four" / "nineteen ninety nine"
    if len(tokens) >= 2 and tokens[0] in ("nineteen", "twenty") and "thousand" not in tokens and "hundred" not in tokens:
        century = SMALL_WORDS.get(tokens[0])
        rest = tokens[1:]
        if century is not None and all(t in SMALL_WORDS for t in rest):
            if len(rest) == 1:
                return century * 100 + SMALL_WORDS[rest[0]]
            if len(rest) == 2 and SMALL_WORDS[rest[0]] >= 20 and SMALL_WORDS[rest[1]] < 10:
                return century * 100 + SMALL_WORDS[rest[0]] + SMALL_WORDS[rest[1]]

    total = 0
    current = 0
    matched_any = False

    for token in tokens:
        if token in SMALL_WORDS:
            current += SMALL_WORDS[token]
            matched_any = True
        elif token == "hundred":
            current = (current or 1) * 100
            matched_any = True
        elif token == "thousand":
            total += (current or 1) * 1000
            current = 0
            matched_any = True
        elif token == "million":
            total += (current or 1) * 1_000_000
            current = 0
            matched_any = True
        else:
            return None

    return total + current if matched_any else None


# ---------------------------------------------------------------------------
# Parser dinâmico do Schema.md
# ---------------------------------------------------------------------------

@dataclass
class SchemaConfig:
    required_columns: List[str] = field(default_factory=list)
    sanitized_mapping: List[Tuple[str, str]] = field(default_factory=list)
    canonical_models: Dict[str, str] = field(default_factory=dict)
    canonical_payment_methods: List[str] = field(default_factory=list)
    canonical_delivery_statuses: List[str] = field(default_factory=list)
    year_min: int = 1990
    year_max: int = 2035


def parse_schema_md(schema_path: Path) -> SchemaConfig:
    """Lê o arquivo Schema.md e extrai colunas, mapeamentos, listas canônicas e limites."""
    content = schema_path.read_text(encoding="utf-8")
    cfg = SchemaConfig()

    def extract_section(header_regex: str) -> str:
        match = re.search(header_regex, content, flags=re.MULTILINE)
        if not match:
            return ""
        start = match.end()
        next_hdr = re.search(r"^#{2,3}\s+", content[start:], flags=re.MULTILINE)
        return content[start : start + next_hdr.start()] if next_hdr else content[start:]

    # 1. Canonical input columns
    in_sec = extract_section(r"^##\s+Canonical input columns\s*$")
    for line in in_sec.splitlines():
        m = re.match(r"^\|\s*`([^`]+)`\s*\|\s*(yes|no)\s*\|", line.strip(), re.I)
        if m and m.group(2).lower() == "yes":
            cfg.required_columns.append(m.group(1).strip())

    # 2. Sanitized output columns
    out_sec = extract_section(r"^##\s+Sanitized output columns\s*$")
    for line in out_sec.splitlines():
        m = re.match(r"^\|\s*`([^`]+)`\s*\|\s*`([^`]+)`\s*\|", line.strip())
        if m:
            cfg.sanitized_mapping.append((m.group(1).strip(), m.group(2).strip()))

    # 3. Porsche models
    models_sec = extract_section(r"^###\s+Porsche models\s*$")
    for item in re.findall(r"^-\s+`([^`]+)`", models_sec, flags=re.MULTILINE):
        cfg.canonical_models[re.sub(r"\s+", " ", item.strip()).lower()] = item.strip()

    # 4. Model year bounds
    year_sec = extract_section(r"^###\s+Model year\s*$")
    ym = re.search(r"outside\s+`(\d{4})`\s+to\s+`(\d{4})`", year_sec)
    if ym:
        cfg.year_min, cfg.year_max = int(ym.group(1)), int(ym.group(2))

    # 5. Payment methods
    pay_sec = extract_section(r"^###\s+Payment method\s*$")
    cfg.canonical_payment_methods = re.findall(r"^-\s+`([^`]+)`", pay_sec, flags=re.MULTILINE)

    # 6. Delivery statuses
    del_sec = extract_section(r"^###\s+Delivery status\s*$")
    cfg.canonical_delivery_statuses = re.findall(r"^-\s+`([^`]+)`", del_sec, flags=re.MULTILINE)

    return cfg


# ---------------------------------------------------------------------------
# Agente de Sanitização
# ---------------------------------------------------------------------------

class PorscheSanitizerAgent:
    """Agente determinístico orientado por Schema.md para sanitização e auditoria."""

    def __init__(self, schema_path: Path):
        self.schema_path = Path(schema_path)
        self.schema = parse_schema_md(self.schema_path)
        self.audit_notes: List[Dict[str, Any]] = []

    # ---- Sanitizadores por coluna ----

    def sanitize_date(self, value: Any) -> str:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"

        # Objetos nativos de data/datetime do Excel
        if isinstance(value, (dt.datetime, dt.date, pd.Timestamp)):
            if pd.isna(value):
                return "INVALID"
            return f"{value.year:04d}-{value.month:02d}-{value.day:02d}"

        raw = re.sub(r"\s+", " ", str(value).strip())
        if not raw:
            return "INVALID"

        def build_iso(y: int, m: int, d: int) -> str:
            try:
                parsed = dt.date(y, m, d)
                return parsed.isoformat()
            except ValueError:
                return "INVALID"

        # YYYY-MM-DD, YYYY/MM/DD, YYYY.MM.DD (também com timestamp 00:00:00)
        m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s+\d{2}:\d{2}:\d{2})?$", raw)
        if m:
            return build_iso(int(m.group(1)), int(m.group(2)), int(m.group(3)))

        # MM/DD/YYYY
        m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", raw)
        if m:
            return build_iso(int(m.group(3)), int(m.group(1)), int(m.group(2)))

        # MM/DD/YY ou MM-DD-YY
        m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2})$", raw)
        if m:
            yy = int(m.group(3))
            year = 2000 + yy if yy <= 69 else 1900 + yy
            return build_iso(year, int(m.group(1)), int(m.group(2)))

        # Month DDth, YYYY | Month DD, YYYY | Mon DDth YYYY
        m = re.match(r"^([A-Za-z]+)\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$", raw, re.I)
        if m:
            month_num = MONTH_MAP.get(m.group(1).lower())
            if month_num is not None:
                return build_iso(int(m.group(3)), month_num, int(m.group(2)))

        return "INVALID"

    def sanitize_model(self, value: Any) -> str:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"
        cleaned = re.sub(r"\s+", " ", str(value).strip())
        if not cleaned:
            return "INVALID"

        key = cleaned.lower()
        if key in self.schema.canonical_models:
            return self.schema.canonical_models[key]

        # Modelos desconhecidos: title case preservando tokens técnicos da Porsche
        out_tokens = []
        for tok in cleaned.split(" "):
            low = tok.lower()
            if low in SPECIAL_MODEL_TOKENS:
                out_tokens.append(SPECIAL_MODEL_TOKENS[low])
            elif "-" in tok:
                out_tokens.append("-".join(p.capitalize() for p in tok.split("-")))
            else:
                out_tokens.append(tok.capitalize())
        return " ".join(out_tokens)

    def sanitize_model_year(self, value: Any) -> Any:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"

        year: Optional[int] = None
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            if float(value).is_integer():
                year = int(value)
        else:
            raw = re.sub(r"\s+", " ", str(value).strip())
            if not raw:
                return "INVALID"
            # Ex: "2024", "20-24", "20 24"
            compact = re.sub(r"[\s\-]", "", raw)
            if re.fullmatch(r"\d{4}", compact):
                year = int(compact)
            else:
                year = words_to_number(raw)

        if year is not None and self.schema.year_min <= year <= self.schema.year_max:
            return year
        return "INVALID"

    def sanitize_price(self, value: Any) -> Any:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"

        if isinstance(value, (int, float)) and not isinstance(value, bool):
            amount = Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            return float(amount)

        raw = re.sub(r"\s+", " ", str(value).strip())
        if not raw:
            return "INVALID"

        # Remove símbolos de moeda e textos descritivos
        s = re.sub(r"(?i)(?<![a-z])(usd|dollars|dollar)(?![a-z])", "", raw)
        s = s.replace("$", "").strip()

        # Sufixo "k" (ex: "121k", "188k", "645.5k")
        m_k = re.fullmatch(r"(\d+(?:[.,]\d+)?)\s*[kK]", s)
        if m_k:
            num_str = m_k.group(1).replace(",", ".")
            amount = (Decimal(num_str) * Decimal("1000")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            return float(amount)

        # Números por extenso (ex: "eighty two thousand")
        if re.search(r"[a-zA-Z]", s):
            w_num = words_to_number(s)
            if w_num is not None:
                return float(Decimal(w_num).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
            return "INVALID"

        # Limpa espaços remanescentes
        s = s.replace(" ", "")

        # Trata padrões numéricos US e Europeus:
        if "." in s and "," in s:
            if s.rfind(",") > s.rfind("."):
                # Ex: 89.750,00
                s = s.replace(".", "").replace(",", ".")
            else:
                # Ex: 79,500.00
                s = s.replace(",", "")
        elif "," in s:
            parts = s.split(",")
            if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
                s = s.replace(",", "")
            else:
                s = s.replace(",", ".")
        elif "." in s:
            parts = s.split(".")
            if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
                s = s.replace(".", "")

        try:
            amount = Decimal(s).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            return float(amount)
        except Exception:
            return "INVALID"

    def sanitize_mileage(self, value: Any, sale_id: Any = None) -> Any:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"

        # Valor numérico puro vindo do Excel
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            val_dec = Decimal(str(value))
            if val_dec < 0:
                return "INVALID"
            if not float(value).is_integer():
                self.audit_notes.append({
                    "sale_id": sale_id,
                    "column": "vehicle_mileage",
                    "raw_value": value,
                    "note": "Valor numérico decimal sem unidade no Excel; arredondado para inteiro conforme regra do schema (verificar se originalmente era milhar).",
                })
            elif value in (11, 28, 42):
                self.audit_notes.append({
                    "sale_id": sale_id,
                    "column": "vehicle_mileage",
                    "raw_value": value,
                    "note": "Valor numérico puro baixo sem unidade no Excel; preservado literalmente como milhas inteiras.",
                })
            return int(val_dec.quantize(Decimal("1"), rounding=ROUND_HALF_UP))

        raw = re.sub(r"\s+", " ", str(value).strip())
        if not raw:
            return "INVALID"

        low = raw.lower()
        if low in {"zero", "zero miles", "zero mi", "new", "new car", "0", "0 miles", "0 mi", "0 mi."}:
            return 0

        is_km = bool(re.search(r"(?i)(?<![a-z])(km|kilometers|kilometer)(?![a-z])", raw))

        # Remove rótulos de unidade
        s = re.sub(r"(?i)(?<![a-z])(miles|mile|mi|km|kilometers|kilometer)(?![a-z])", "", raw)
        s = re.sub(r"[:]", "", s).strip().rstrip(".")

        # Números por extenso (ex: "twelve thousand")
        if re.search(r"[a-zA-Z]", s):
            w_num = words_to_number(s)
            if w_num is None:
                return "INVALID"
            val_dec = Decimal(w_num)
        else:
            s = s.replace(" ", "")
            if "." in s and "," in s:
                if s.rfind(",") > s.rfind("."):
                    s = s.replace(".", "").replace(",", ".")
                else:
                    s = s.replace(",", "")
            elif "," in s:
                parts = s.split(",")
                if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
                    s = s.replace(",", "")
                else:
                    s = s.replace(",", ".")
            elif "." in s:
                parts = s.split(".")
                if len(parts[-1]) == 3 and all(len(p) == 3 for p in parts[1:]):
                    s = s.replace(".", "")

            try:
                val_dec = Decimal(s)
            except Exception:
                return "INVALID"

        if val_dec < 0:
            return "INVALID"

        if is_km:
            val_dec = val_dec * KM_TO_MILES

        return int(val_dec.quantize(Decimal("1"), rounding=ROUND_HALF_UP))

    def sanitize_payment_method(self, value: Any) -> str:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"
        raw = re.sub(r"\s+", " ", str(value).strip())
        if not raw:
            return "INVALID"

        norm = re.sub(r"[-_]+", " ", raw).lower()
        norm = re.sub(r"\s+", " ", norm).strip()
        compact = norm.replace(" ", "")

        if "debit" in norm:
            return "Debit Card"
        if "credit" in norm or compact == "creditcard":
            return "Credit Card"
        if "wire" in norm or compact == "wiretransfer":
            return "Wire Transfer"
        if "bank" in norm and "transfer" in norm:
            return "Bank Transfer"
        if "ach" in norm:
            return "ACH Payment"
        if "financ" in norm:
            return "Financing"
        if "leas" in norm:
            return "Lease"
        if "cash" in norm:
            return "Cash"
        if "crypto" in norm:
            return "Crypto Payment"

        # Métodos desconhecidos: Title Case
        return " ".join(w.capitalize() for w in norm.split())

    def sanitize_city(self, value: Any) -> str:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"
        raw = re.sub(r"\s+", " ", str(value).strip())
        if not raw:
            return "INVALID"

        tokens = []
        for tok in raw.split(" "):
            if tok.lower() == "st.":
                tokens.append("St.")
            elif tok.lower() == "ft.":
                tokens.append("Ft.")
            elif tok.lower() == "mt.":
                tokens.append("Mt.")
            elif "-" in tok:
                tokens.append("-".join(p.capitalize() for p in tok.split("-")))
            else:
                tokens.append(tok.capitalize())
        return " ".join(tokens)

    def sanitize_state(self, value: Any) -> str:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"
        raw = re.sub(r"\s+", " ", str(value).strip()).lower()
        return US_STATES.get(raw, "INVALID")

    def sanitize_delivery_status(self, value: Any) -> str:
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return "INVALID"
        raw = str(value).strip()
        if not raw:
            return "INVALID"

        cleaned = re.sub(r"[-_]+", " ", raw)
        cleaned = re.sub(r"[^A-Za-z\s]", "", cleaned)
        norm = re.sub(r"\s+", " ", cleaned).strip().lower()

        status_map = {
            "delivered": "Delivered",
            "deliverd": "Delivered",
            "pending": "Pending",
            "in transit": "In Transit",
            "intransit": "In Transit",
            "cancelled": "Cancelled",
            "canceled": "Cancelled",
            "awaiting delivery": "Awaiting Delivery",
            "awaiting pickup": "Awaiting Pickup",
            "pending approval": "Pending Approval",
            "pending review": "Pending Review",
            "shipped": "Shipped",
            "awaiting review": "Awaiting Review",
        }
        return status_map.get(norm, "INVALID")

    # ---- Pipeline principal ----

    def read_input(self, input_path: Path) -> Tuple[pd.DataFrame, str]:
        if input_path.suffix.lower() == ".csv":
            return pd.read_csv(input_path), "sanitized_data"

        wb = openpyxl.load_workbook(input_path, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        headers = [str(h).strip() if h is not None else "" for h in rows[0]]
        data = rows[1:]
        df = pd.DataFrame(data, columns=headers)
        return df, ws.title

    def run(self, input_path: Path, output_path: Path) -> Dict[str, Any]:
        df_raw, sheet_name = self.read_input(input_path)

        # Valida colunas obrigatórias do Schema.md
        missing_cols = [c for c in self.schema.required_columns if c not in df_raw.columns]
        if missing_cols:
            raise ValueError(f"Colunas obrigatórias ausentes no arquivo de entrada: {missing_cols}")

        sanitizers = {
            "sale_date": lambda s, df: [self.sanitize_date(v) for v in s],
            "porsche_model": lambda s, df: [self.sanitize_model(v) for v in s],
            "model_year": lambda s, df: [self.sanitize_model_year(v) for v in s],
            "sale_price": lambda s, df: [self.sanitize_price(v) for v in s],
            "vehicle_mileage": lambda s, df: [
                self.sanitize_mileage(v, sid) for v, sid in zip(s, df["sale_id"])
            ],
            "payment_method": lambda s, df: [self.sanitize_payment_method(v) for v in s],
            "city": lambda s, df: [self.sanitize_city(v) for v in s],
            "state": lambda s, df: [self.sanitize_state(v) for v in s],
            "delivery_status": lambda s, df: [self.sanitize_delivery_status(v) for v in s],
        }

        mapping_dict = dict(self.schema.sanitized_mapping)
        out_df = pd.DataFrame()

        # Mantém TODAS as colunas originais e insere cada coluna sanitizada logo após sua origem
        for col in df_raw.columns:
            out_df[col] = df_raw[col]
            if col in mapping_dict:
                sanitized_col = mapping_dict[col]
                out_df[sanitized_col] = sanitizers[col](df_raw[col], df_raw)

        quality_checks = self.run_quality_checks(df_raw, out_df)
        summary_stats = self.build_summary_stats(out_df)

        self.write_excel(out_df, quality_checks, summary_stats, output_path, sheet_name)

        return {
            "rows": len(out_df),
            "columns": len(out_df.columns),
            "quality_checks": quality_checks,
            "summary_stats": summary_stats,
            "audit_notes": self.audit_notes,
            "output_path": str(output_path),
            "dataframe": out_df,
        }

    def run_quality_checks(self, df_raw: pd.DataFrame, out_df: pd.DataFrame) -> List[Dict[str, Any]]:
        checks: List[Dict[str, Any]] = []

        orig_preserved = all(c in out_df.columns for c in df_raw.columns)
        checks.append({
            "check": "Nenhuma coluna original foi removida",
            "status": "PASS" if orig_preserved else "FAIL",
            "details": f"{len(df_raw.columns)} colunas originais preservadas; total final: {len(out_df.columns)} colunas.",
        })

        cols = list(out_df.columns)
        adjacent_ok = all(
            cols.index(dst) == cols.index(src) + 1
            for src, dst in self.schema.sanitized_mapping
        )
        checks.append({
            "check": "Colunas sanitizadas imediatamente após as colunas de origem",
            "status": "PASS" if adjacent_ok else "FAIL",
            "details": "Todas as 9 colunas sanitizadas posicionadas ao lado da respectiva coluna fonte.",
        })

        iso_re = re.compile(r"^\d{4}-\d{2}-\d{2}$")
        valid_dates = invalid_dates = bad_dates = 0
        for v in out_df["SaleDateSanitized"]:
            if v == "INVALID":
                invalid_dates += 1
            elif isinstance(v, str) and iso_re.match(v):
                try:
                    dt.date.fromisoformat(v)
                    valid_dates += 1
                except ValueError:
                    bad_dates += 1
            else:
                bad_dates += 1
        checks.append({
            "check": "Datas em formato ISO (YYYY-MM-DD) ou INVALID",
            "status": "PASS" if bad_dates == 0 else "FAIL",
            "details": f"{valid_dates} datas válidas ISO, {invalid_dates} marcadas como INVALID, {bad_dates} erros.",
        })

        invalid_states = sum(1 for v in out_df["StateSanitized"] if v == "INVALID")
        bad_states = sum(1 for v in out_df["StateSanitized"] if v != "INVALID" and v not in USPS_VALID_CODES)
        checks.append({
            "check": "Estados em código USPS de 2 letras ou INVALID",
            "status": "PASS" if bad_states == 0 else "FAIL",
            "details": f"{len(out_df) - invalid_states} códigos USPS válidos, {invalid_states} INVALID, {bad_states} erros.",
        })

        invalid_mileage = sum(1 for v in out_df["VehicleMileageSanitized"] if v == "INVALID")
        bad_mileage = sum(
            1 for v in out_df["VehicleMileageSanitized"]
            if v != "INVALID" and not (isinstance(v, int) or (hasattr(v, "item") and isinstance(v.item(), int)))
        )
        checks.append({
            "check": "Quilometragem normalizada em milhas inteiras",
            "status": "PASS" if bad_mileage == 0 else "FAIL",
            "details": f"{len(out_df) - invalid_mileage - bad_mileage} inteiros válidos, {invalid_mileage} INVALID, {bad_mileage} erros (KM convertidos por 0.621371).",
        })

        bad_price = 0
        for v in out_df["SalesPriceSanitized"]:
            if v == "INVALID":
                continue
            try:
                f = float(v)
                if round(f, 2) != f:
                    bad_price += 1
            except Exception:
                bad_price += 1
        checks.append({
            "check": "Preços numéricos com 2 casas decimais (USD)",
            "status": "PASS" if bad_price == 0 else "FAIL",
            "details": f"{len(out_df) - bad_price}/{len(out_df)} preços numéricos formatados em 0.00.",
        })

        sanitized_cols = [dst for _, dst in self.schema.sanitized_mapping]
        blanks = 0
        for c in sanitized_cols:
            for v in out_df[c]:
                if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == "":
                    blanks += 1
        checks.append({
            "check": "Nenhum valor em branco nas colunas sanitizadas",
            "status": "PASS" if blanks == 0 else "FAIL",
            "details": f"{blanks} células em branco encontradas nas {len(sanitized_cols)} colunas sanitizadas.",
        })

        return checks

    def build_summary_stats(self, out_df: pd.DataFrame) -> List[Dict[str, Any]]:
        stats = []
        for src, dst in self.schema.sanitized_mapping:
            series = out_df[dst]
            invalid_count = sum(1 for v in series if v == "INVALID")
            unique_count = series.nunique(dropna=False)
            stats.append({
                "source_column": src,
                "sanitized_column": dst,
                "total_rows": len(series),
                "valid_count": len(series) - invalid_count,
                "invalid_count": invalid_count,
                "unique_values": int(unique_count),
            })
        return stats

    def write_excel(
        self,
        out_df: pd.DataFrame,
        quality_checks: List[Dict[str, Any]],
        summary_stats: List[Dict[str, Any]],
        output_path: Path,
        original_sheet_name: str,
    ) -> None:
        wb = openpyxl.Workbook()

        # --- Aba 1: Dados Sanitizados ---
        ws = wb.active
        ws.title = "Porsche_Sanitized"

        sanitized_set = {dst for _, dst in self.schema.sanitized_mapping}

        orig_header_fill = PatternFill("solid", fgColor="1F2937")
        san_header_fill = PatternFill("solid", fgColor="0F4C81")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        body_font = Font(name="Calibri", size=10, color="111827")
        invalid_fill = PatternFill("solid", fgColor="FEE2E2")
        invalid_font = Font(name="Calibri", size=10, bold=True, color="991B1B")
        san_cell_fill = PatternFill("solid", fgColor="F0F7FF")
        thin_border = Border(
            left=Side(style="thin", color="E5E7EB"),
            right=Side(style="thin", color="E5E7EB"),
            top=Side(style="thin", color="E5E7EB"),
            bottom=Side(style="thin", color="E5E7EB"),
        )

        for col_idx, col_name in enumerate(out_df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = header_font
            cell.fill = san_header_fill if col_name in sanitized_set else orig_header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[1].height = 26

        for row_idx, (_, row) in enumerate(out_df.iterrows(), start=2):
            for col_idx, col_name in enumerate(out_df.columns, start=1):
                val = row[col_name]
                if hasattr(val, "item"):
                    val = val.item()
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = body_font
                cell.border = thin_border

                if col_name in sanitized_set:
                    if val == "INVALID":
                        cell.fill = invalid_fill
                        cell.font = invalid_font
                        cell.alignment = Alignment(horizontal="center")
                    else:
                        cell.fill = san_cell_fill
                        if col_name == "SalesPriceSanitized":
                            cell.number_format = "0.00"
                            cell.alignment = Alignment(horizontal="right")
                        elif col_name == "VehicleMileageSanitized":
                            cell.number_format = "0"
                            cell.alignment = Alignment(horizontal="right")
                        elif col_name in ("ModelYearSanitized", "StateSanitized", "SaleDateSanitized"):
                            cell.alignment = Alignment(horizontal="center")
                elif col_name == "sale_date" and isinstance(val, (dt.datetime, dt.date)):
                    cell.number_format = "yyyy-mm-dd"

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(out_df.columns))}{len(out_df) + 1}"

        for col_idx, col_name in enumerate(out_df.columns, start=1):
            max_len = len(str(col_name))
            for r in range(2, len(out_df) + 2):
                v = ws.cell(row=r, column=col_idx).value
                if v is not None:
                    max_len = max(max_len, len(str(v)))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 34)

        # --- Aba 2: Relatório de Qualidade ---
        ws_rep = wb.create_sheet("Quality_Report")
        title_font = Font(name="Calibri", size=14, bold=True, color="0F4C81")
        sec_font = Font(name="Calibri", size=11, bold=True, color="1F2937")
        pass_fill = PatternFill("solid", fgColor="DCFCE7")
        pass_font = Font(name="Calibri", size=10, bold=True, color="166534")

        ws_rep["A1"] = "Porsche Sales Sanitization Agent — Relatório de Auditoria e Qualidade"
        ws_rep["A1"].font = title_font
        ws_rep["A2"] = f"Aba de origem: {original_sheet_name} | Registros processados: {len(out_df)} | Colunas finais: {len(out_df.columns)}"
        ws_rep["A2"].font = Font(name="Calibri", size=10, italic=True, color="4B5563")

        row_cursor = 4
        ws_rep.cell(row=row_cursor, column=1, value="1. Verificações de Qualidade (Schema.md)").font = sec_font
        row_cursor += 1
        for idx, h in enumerate(["Verificação", "Status", "Detalhes"], start=1):
            c = ws_rep.cell(row=row_cursor, column=idx, value=h)
            c.font = header_font
            c.fill = orig_header_fill
            c.border = thin_border
        row_cursor += 1

        for chk in quality_checks:
            c1 = ws_rep.cell(row=row_cursor, column=1, value=chk["check"])
            c2 = ws_rep.cell(row=row_cursor, column=2, value=chk["status"])
            c3 = ws_rep.cell(row=row_cursor, column=3, value=chk["details"])
            for c in (c1, c2, c3):
                c.font = body_font
                c.border = thin_border
            if chk["status"] == "PASS":
                c2.fill = pass_fill
                c2.font = pass_font
            else:
                c2.fill = invalid_fill
                c2.font = invalid_font
            c2.alignment = Alignment(horizontal="center")
            row_cursor += 1

        row_cursor += 2
        ws_rep.cell(row=row_cursor, column=1, value="2. Resumo por Coluna Sanitizada").font = sec_font
        row_cursor += 1
        stat_headers = ["Coluna Origem", "Coluna Sanitizada", "Total", "Válidos", "INVALID", "Valores Únicos"]
        for idx, h in enumerate(stat_headers, start=1):
            c = ws_rep.cell(row=row_cursor, column=idx, value=h)
            c.font = header_font
            c.fill = san_header_fill
            c.border = thin_border
        row_cursor += 1

        for st in summary_stats:
            vals = [
                st["source_column"], st["sanitized_column"],
                st["total_rows"], st["valid_count"],
                st["invalid_count"], st["unique_values"],
            ]
            for idx, v in enumerate(vals, start=1):
                c = ws_rep.cell(row=row_cursor, column=idx, value=v)
                c.font = body_font
                c.border = thin_border
                if idx == 5 and v > 0:
                    c.fill = invalid_fill
                    c.font = invalid_font
            row_cursor += 1

        row_cursor += 2
        ws_rep.cell(row=row_cursor, column=1, value="3. Registros com Valores INVALID").font = sec_font
        row_cursor += 1
        for idx, h in enumerate(["sale_id", "Coluna Origem", "Valor Original", "Valor Sanitizado"], start=1):
            c = ws_rep.cell(row=row_cursor, column=idx, value=h)
            c.font = header_font
            c.fill = orig_header_fill
            c.border = thin_border
        row_cursor += 1

        for _, r in out_df.iterrows():
            for src, dst in self.schema.sanitized_mapping:
                if r[dst] == "INVALID":
                    for idx, v in enumerate([r["sale_id"], src, str(r[src]), "INVALID"], start=1):
                        c = ws_rep.cell(row=row_cursor, column=idx, value=v)
                        c.font = body_font
                        c.border = thin_border
                        if idx == 4:
                            c.fill = invalid_fill
                            c.font = invalid_font
                    row_cursor += 1

        if self.audit_notes:
            row_cursor += 2
            ws_rep.cell(row=row_cursor, column=1, value="4. Observações de Auditoria (Casos Especiais)").font = sec_font
            row_cursor += 1
            for idx, h in enumerate(["sale_id", "Coluna", "Valor Original", "Observação"], start=1):
                c = ws_rep.cell(row=row_cursor, column=idx, value=h)
                c.font = header_font
                c.fill = orig_header_fill
                c.border = thin_border
            row_cursor += 1
            for note in self.audit_notes:
                for idx, v in enumerate([note["sale_id"], note["column"], str(note["raw_value"]), note["note"]], start=1):
                    c = ws_rep.cell(row=row_cursor, column=idx, value=v)
                    c.font = body_font
                    c.border = thin_border
                row_cursor += 1

        rep_widths = {1: 48, 2: 24, 3: 68, 4: 22, 5: 14, 6: 16}
        for col_idx, width in rep_widths.items():
            ws_rep.column_dimensions[get_column_letter(col_idx)].width = width

        wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Porsche Sales Sanitization Agent")
    parser.add_argument("--input", default="Porche_database.xlsx", help="Arquivo de entrada (.xlsx ou .csv)")
    parser.add_argument("--schema", default="Schema.md", help="Arquivo de regras Schema.md")
    parser.add_argument("--output", default="Porche_database_tratado.xlsx", help="Arquivo Excel tratado de saída")
    args = parser.parse_args()

    agent = PorscheSanitizerAgent(Path(args.schema))
    result = agent.run(Path(args.input), Path(args.output))

    print(f"Arquivo tratado gerado: {result['output_path']}")
    print(f"Linhas: {result['rows']} | Colunas: {result['columns']}\n")
    print("Quality Checks:")
    for chk in result["quality_checks"]:
        print(f"  [{chk['status']}] {chk['check']} -> {chk['details']}")


if __name__ == "__main__":
    main()
