# Optimera fakturaparser og kategoriserer – Streamlit-versjon
# Samme logikk som den lokale Flask-appen, men med Streamlit som brukergrensesnitt.
# Kjør lokalt:  streamlit run OptimeraFaktura_streamlit.py

import re
import hashlib
import io
import tempfile
import traceback
from contextlib import redirect_stdout
import warnings
from collections import defaultdict
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import pdfplumber
from pypdf import PdfReader
import pandas as pd
from openpyxl import load_workbook

warnings.filterwarnings('ignore')


# ============================================================================
# DEL 1: PDF-FILTRERING (i minnet - ingen fil skrives)
# ============================================================================

def normalize_text_for_filter(text: str) -> str:
    """Normaliser tekst for side-filtrering."""
    if not text:
        return ""
    return " ".join(text.lower().replace("\xa0", " ").split())


def page_has_side_marker(text: str) -> bool:
    """Sjekk om siden inneholder 'side x av y' mønster."""
    pattern = re.compile(r"side\s*\d+\s*av\s*\d+", flags=re.IGNORECASE)
    return bool(pattern.search(normalize_text_for_filter(text)))


def get_filtered_pages_from_pdf(pdf_path: str) -> List[int]:
    """
    Returner liste over sidenummer (0-indeksert) som skal beholdes.
    Disse sidene har 'side x av y' tekst.
    """
    reader = PdfReader(str(pdf_path))
    filtered_page_indices = []

    for page_num, page in enumerate(reader.pages):
        text = page.extract_text() or ""
        if page_has_side_marker(text):
            filtered_page_indices.append(page_num)

    return filtered_page_indices


# ============================================================================
# DEL 2: FAKTURA-PARSING (fra InvoiceParser-klassen)
# ============================================================================

class InvoiceParser:
    """Parser for norske Optimera-fakturaer/kreditnotaer."""

    def __init__(self, debug: bool = False):
        self.debug = debug
        self.nobb_col_x: Optional[float] = None
        self.art_col_x: Optional[float] = None
        self.benevnelse_col_x: Optional[float] = None
        self.belop_col_x: Optional[float] = None

        self.units = {
            'STK', 'PAK', 'ESK', 'LM', 'M2', 'KG', 'M', 'M3', 'BK', 'L',
            'PAL', 'PLA', 'KRT', 'RUL', 'SPA', 'POS', 'BOX', 'BNT', 'BK'
        }

        self.charge_keywords = (
            'Frakt', 'Express', 'Tidsbestemt', 'Emballasje',
            'RV Frakt', 'Frakt fra leverandør', 'Frakt Rockwool',
            'Tidsvindus', 'Miljøgebyr', 'Miljogebyr', 'Sone', 'Toll', 'Gebyr'
        )

        self.invoice_meta = defaultdict(lambda: {
            'sum_ord': None,
            'fakturatotal': None,
            'charges_anywhere': []
        })

    def parse_pdf_filtered(self, pdf_path: str, page_indices: List[int]) -> List[Dict]:
        """
        Parse kun spesifikke sider fra PDF.
        page_indices: Liste over sidenummer (0-indeksert) som skal parses.
        """
        all_lines: List[Dict] = []

        try:
            with pdfplumber.open(pdf_path) as pdf:
                current_faktura: Optional[str] = None
                invoice_line_count = 0

                for page_index in page_indices:
                    if page_index >= len(pdf.pages):
                        continue

                    page = pdf.pages[page_index]
                    text = page.extract_text() or ""

                    # Finn fakturanummer
                    faktura_match = re.search(
                        r'(Faktura(?:nr|nummer)?\.?\s*:?\s*)(\d{5,})',
                        text,
                        flags=re.IGNORECASE
                    )
                    if faktura_match:
                        if self.debug and current_faktura and invoice_line_count > 0:
                            print(f" → Invoice {current_faktura}: {invoice_line_count} lines")
                        current_faktura = faktura_match.group(2)
                        invoice_line_count = 0
                        if self.debug:
                            print(f"[Page {page_index + 1}] Found Faktura {current_faktura}")

                    # Side X av Y
                    side_no, side_total = self._extract_page_no(text)
                    if self.debug and side_no is not None:
                        print(f"[Page {page_index + 1}] Side {side_no} av {side_total}")

                    # Oppdater totalsummer
                    if current_faktura:
                        self._update_invoice_totals(current_faktura, text)
                        self._harvest_charge_candidates(current_faktura, text)

                    # Hent linjer fra siden
                    page_lines = self._extract_lines_from_page(page, current_faktura, side_no=side_no)
                    invoice_line_count += len(page_lines)
                    all_lines.extend(page_lines)

                if self.debug and current_faktura and invoice_line_count > 0:
                    print(f" → Invoice {current_faktura}: {invoice_line_count} lines")

        except Exception as e:
            raise Exception(f"Error parsing PDF: {str(e)}")

        # Avstemming og recovery
        all_lines = self._reconcile_lines_with_totals(all_lines)
        return all_lines

    # [ALLE HJELPEMETODER FRA ORIGINAL INVOICEPARSER - kopieres direkte]
    def _extract_page_no(self, text: str) -> Tuple[Optional[int], Optional[int]]:
        m = re.search(r'Side\s+(\d+)\s+av\s+(\d+)', text, flags=re.IGNORECASE)
        if m:
            try:
                return int(m.group(1)), int(m.group(2))
            except:
                return None, None
        return None, None

    def _norm(self, s: str) -> str:
        if not s:
            return ''
        s = s.lower().strip()
        s = s.replace('ø', 'o').replace('å', 'a').replace('æ', 'ae')
        return re.sub(r'[^a-z0-9]', '', s)

    def _identify_columns(self, words: List[Dict]) -> None:
        self.nobb_col_x = self.art_col_x = self.benevnelse_col_x = self.belop_col_x = None

        def find_word_x(candidates: List[str]) -> Optional[float]:
            cand_norm = {self._norm(c) for c in candidates}
            for w in words:
                if self._norm(w['text']) in cand_norm:
                    return w['x0']
            return None

        self.belop_col_x = find_word_x(["Beløp", "Belop"])
        self.benevnelse_col_x = find_word_x(["Benevnelse", "Beskrivelse", "Varetekst", "Varenavn", "Tekst"])
        # "Aliasnummer" er nytt navn på Nobb-kolonnen i nyere Optimera-fakturaer (fra sept. 2025)
        self.nobb_col_x = find_word_x(["Nobb", "Nobb-nr", "Nobb nr.", "NOBB-nr", "NOBB", "Nobb nr", "Aliasnummer"])
        self.art_col_x = find_word_x(["Art-nr", "Art.nr", "Art.nr.", "Artnr", "Varenr", "Vare nr"])

        if not self.belop_col_x:
            xs = {}
            for w in words:
                if self._is_amount_like_token(w['text']):
                    x = round(w['x0'])
                    xs[x] = xs.get(x, 0) + 1
            if xs:
                self.belop_col_x = max(xs.items(), key=lambda kv: kv[1])[0]

        if not (self.nobb_col_x or self.art_col_x) and words:
            self.art_col_x = words[0]['x0']

    def _group_words_into_rows(self, words: List[Dict]) -> List[Dict]:
        if not words:
            return []
        rows: List[Dict] = []
        current_row = {'words': [words[0]], 'y0': words[0].get('top', words[0].get('y0', 0))}
        for word in words[1:]:
            y = word.get('top', word.get('y0', 0))
            if abs(y - current_row['y0']) < 3:
                current_row['words'].append(word)
            else:
                rows.append(current_row)
                current_row = {'words': [word], 'y0': y}
        if current_row['words']:
            rows.append(current_row)

        for row in rows:
            row['words'].sort(key=lambda w: w['x0'])
        return rows

    def _is_in_belop_column(self, word: Dict) -> bool:
        if not self.belop_col_x:
            return False
        return abs(word['x0'] - self.belop_col_x) < 35

    def _is_amount_like_token(self, text: str) -> bool:
        if not text:
            return False
        t = (text or '').replace('\xa0', ' ').strip()
        t = t.replace('−', '-')
        if t in {'-', '−'}:
            return True
        if t.lower() in {'kr', 'nok'}:
            return True
        if re.match(r'^\d{1,3}$', t):
            return True
        if re.match(r'^\d{1,3}(?:[ .]\d{3})+$', t):
            return True
        if re.match(r'^\d{1,3}[,.]\d{2}-?$', t):
            return True
        if re.match(r'^\d+[,.]\d{2}-?$', t):
            return True
        if re.match(r'^\*\d+$', t):
            return True
        return False

    def _is_amount(self, text: str) -> bool:
        if not text:
            return False
        t = (text or '').replace('\xa0', ' ').strip()
        t = t.replace('−', '-')
        pattern = r'^-?\(?\d{1,3}(?:[ .]\d{3})*\)?[,\.]\d{2}-?$|^-?\(?\d+[,\.]\d{2}\)?-?$'
        return bool(re.match(pattern, t))

    def _clean_amount_token(self, t: str) -> str:
        t = (t or '').replace('\xa0', ' ').strip()
        t = t.replace('−', '-')
        t = t.replace('(', '').replace(')', '')
        t = t.replace('kr', '').replace('KR', '').replace('Kr', '').strip()
        t = re.sub(r'\*\d+', '', t)
        return t

    def _join_amount_parts(self, parts: List[str]) -> Optional[str]:
        if not parts:
            return None
        cleaned = [self._clean_amount_token(p) for p in parts if p and p.strip()]
        candidate = ' '.join(cleaned).strip()
        if self._is_amount(candidate):
            return candidate
        candidate2 = candidate.replace(' ', '')
        if self._is_amount(candidate2):
            return candidate2
        candidate3 = candidate.replace(' ', '.')
        if self._is_amount(candidate3):
            return candidate3
        return None

    def _row_has_amount_in_belop_col(self, row: Dict) -> bool:
        belop_tokens = [w['text'] for w in row['words'] if self._is_in_belop_column(w)]
        if not belop_tokens:
            return False
        joined = self._join_amount_parts(belop_tokens)
        return bool(joined and self._is_amount(joined))

    def _is_skip_row(self, row: Dict) -> bool:
        row_text = ' '.join(w['text'] for w in row['words'])
        skip_keywords = [
            'Ordretotal', 'Fakturatotal', 'Sum ordrelinjer', 'Sum å betale',
            'Selger har', 'Leveringsmåte', 'Deres referanse', 'Vår referanse',
            'Ordrenummer', 'Utleveringssted', 'Kundens ordrenr', 'Leveringsinformasjon',
            'NB NB', 'OMSTILLINGSTILLEGG', 'MVA', 'Avrunding', 'Kid-nummer', 'KID-nummer',
            'Fakturabeløp'
        ]
        return any(keyword in row_text for keyword in skip_keywords)

    def _is_numeric_row(self, row: Dict) -> bool:
        texts = [w['text'] for w in row['words']]
        if not texts:
            return False
        numeric_count = sum(1 for t in texts if self._is_number(t) or t in self.units)
        return numeric_count / len(texts) > 0.6

    def _is_number(self, text: str) -> bool:
        cleaned = (text or '').replace('\xa0', ' ')
        cleaned = cleaned.replace('−', '-')
        cleaned = cleaned.replace(' ', '').replace('.', '').replace(',', '.')
        try:
            float(cleaned)
            return True
        except ValueError:
            return False

    def _is_art_candidate(self, text: str) -> bool:
        t = (text or '').strip()
        return (t.isdigit() and 6 <= len(t) <= 10) or bool(re.match(r'^[A-Za-z]\w{5,}$', t))

    def _find_charge_keyword_in_row(self, row: Dict) -> Optional[str]:
        row_text = ' '.join(w['text'] for w in row['words'])
        for k in self.charge_keywords:
            if re.search(rf'\b{re.escape(k)}\b', row_text, flags=re.IGNORECASE):
                return k
        return None

    def _find_amount_anywhere_in_row(self, row: Dict) -> Optional[str]:
        candidates = []
        prev_minus = False
        for w in row['words']:
            t_raw = w['text']
            t = self._clean_amount_token(t_raw)
            if t_raw in {'-', '−'}:
                prev_minus = True
                continue
            if self._is_amount(t):
                candidates.append((w.get('x0', 0.0), t))
                prev_minus = False
                continue
            if prev_minus and self._is_amount('-' + t):
                candidates.append((w.get('x0', 0.0), '-' + t))
            prev_minus = False

        if not candidates:
            row_text = ' '.join(w['text'] for w in row['words'])
            row_text = row_text.replace('\xa0', ' ').replace('−', '-')
            row_text = re.sub(r'\b[Kk][Rr]\b', '', row_text)
            m_all = re.findall(r'-?\(?\d{1,3}(?:[ .]\d{3})*\)?[,\.]\d{2}-?', row_text)
            if m_all:
                return m_all[-1]

        if candidates:
            if self.belop_col_x is not None:
                candidates.sort(key=lambda it: abs(it[0] - self.belop_col_x))
            else:
                candidates.sort(key=lambda it: it[0], reverse=True)
            return candidates[0][1]
        return None

    def _extract_lines_from_page(self, page, current_faktura: Optional[str], side_no: Optional[int]) -> List[Dict]:
        lines: List[Dict] = []
        words = page.extract_words() or []
        if not words or not current_faktura:
            return lines

        self._identify_columns(words)
        if self.debug:
            print(
                f"  Columns x: NOBB={self.nobb_col_x} | ART={self.art_col_x} | DESC={self.benevnelse_col_x} | BELØP={self.belop_col_x}")

        if not self.belop_col_x:
            return lines

        rows = self._group_words_into_rows(words)

        table_start_y = None
        table_end_y = None

        header_triggers = ("Benevnelse", "Beskrivelse", "Varetekst", "Varenavn", "Tekst")
        footer_triggers = (
            "Fakturatotal", "Sum ordrelinjer", "Sum å betale",
            "MVA %", "MVA", "Kid-nummer", "KID-nummer",
            "Fakturabeløp", "Avrunding", "Selger har salgspant"
        )

        for row in rows:
            row_text = ' '.join(w['text'] for w in row['words'])
            if any(h in row_text for h in header_triggers):
                table_start_y = row['y0']
                break

        if table_start_y is not None:
            for row in rows:
                if row['y0'] <= table_start_y:
                    continue
                row_text = ' '.join(w['text'] for w in row['words'])
                if any(k in row_text for k in footer_triggers):
                    table_end_y = row['y0']
                    break

        if table_start_y is None:
            if side_no is not None and side_no > 1:
                for row in rows:
                    if self._row_has_amount_in_belop_col(row) and not self._is_skip_row(row):
                        table_start_y = row['y0'] - 2
                        break
            if table_start_y is None:
                for row in rows:
                    if self._row_has_amount_in_belop_col(row) and not self._is_skip_row(row):
                        table_start_y = row['y0'] - 2
                        break

        if table_start_y is None:
            return lines
        if table_end_y is None:
            table_end_y = page.height

        table_rows = [r for r in rows if table_start_y < r['y0'] < table_end_y]

        if self.debug:
            print(f"  Table area rows: {len(table_rows)} (y:{table_start_y:.1f}→{table_end_y:.1f})")

        i = 0
        while i < len(table_rows):
            row = table_rows[i]
            has_belop = self._row_has_amount_in_belop_col(row)
            is_charge = self._find_charge_keyword_in_row(row) is not None

            if (has_belop or is_charge) and not self._is_skip_row(row):
                parsed, rows_consumed = self._parse_product_from_rows(table_rows, i, current_faktura)
                if parsed:
                    lines.append(parsed)
                    if self.debug:
                        print(
                            f"   Extracted: {parsed.get('Beskrivelse', '')[:80]}  | Artnr={parsed.get('Art-nr', '')} | Beløp={parsed.get('Beløp', '')}")
                i += rows_consumed
            else:
                i += 1

        return lines

    def _find_artnr_below(self, rows: List[Dict], start_idx: int) -> Optional[str]:
        cols_to_check: List[float] = []
        if self.art_col_x is not None:
            cols_to_check.append(self.art_col_x)
        leftmost_col_x = self.nobb_col_x if self.nobb_col_x is not None else self.art_col_x
        if leftmost_col_x is not None and (not cols_to_check or leftmost_col_x != cols_to_check[0]):
            cols_to_check.append(leftmost_col_x)

        for j in range(start_idx + 1, min(start_idx + 4, len(rows))):
            row = rows[j]
            for w in row['words']:
                for colx in cols_to_check:
                    if abs(w['x0'] - colx) < 20 and self._is_art_candidate(w['text']):
                        return w['text']
        return None

    def _row_contains_charge_keyword(self, row: Dict) -> bool:
        row_text = ' '.join(w['text'] for w in row['words'])
        return any(k in row_text for k in self.charge_keywords)

    def _parse_product_from_rows(self, rows: List[Dict], start_idx: int, faktura: str) -> Tuple[Optional[Dict], int]:
        nobb_nr = ''
        art_nr = ''
        beskrivelse_parts: List[str] = []
        belop = ''
        rows_consumed = 1

        leftmost_col_x = self.nobb_col_x if self.nobb_col_x is not None else self.art_col_x
        first_row = rows[start_idx]

        charge_kw = self._find_charge_keyword_in_row(first_row)

        belop_tokens = []
        for w in first_row['words']:
            if self._is_in_belop_column(w):
                belop_tokens.append(w['text'])
        belop_joined = self._join_amount_parts(belop_tokens)
        if belop_joined:
            belop = belop_joined

        if not belop and charge_kw:
            belop_any = self._find_amount_anywhere_in_row(first_row)
            if belop_any:
                belop = belop_any

        for w in first_row['words']:
            x0 = w['x0']
            text = w['text']

            if charge_kw and re.fullmatch(re.escape(charge_kw), text, flags=re.IGNORECASE):
                if charge_kw.lower() not in (bp.lower() for bp in beskrivelse_parts):
                    beskrivelse_parts.append(charge_kw)

            if leftmost_col_x is not None and abs(x0 - leftmost_col_x) < 15:
                if text.isdigit() and len(text) == 8:
                    nobb_nr = text
                    continue

            if self.art_col_x is not None and abs(x0 - self.art_col_x) < 20 and self._is_art_candidate(text):
                art_nr = text
                continue

            if self.benevnelse_col_x is not None and x0 >= self.benevnelse_col_x - 10:
                if not self._is_in_belop_column(w):
                    if (text in self.units or self._is_number(text)) and not self._row_contains_charge_keyword(
                            first_row):
                        continue
                    beskrivelse_parts.append(text)

        if charge_kw and not beskrivelse_parts:
            beskrivelse_parts = [charge_kw]

        if not belop:
            return None, 1

        if not art_nr:
            art_nr = self._find_artnr_below(rows, start_idx) or ''

        for i in range(start_idx + 1, len(rows)):
            row = rows[i]

            if self._row_has_amount_in_belop_col(row):
                break

            if not art_nr and self.art_col_x is not None:
                for w in row['words']:
                    if abs(w['x0'] - self.art_col_x) < 20 and self._is_art_candidate(w['text']):
                        art_nr = w['text']
                        break

            if not art_nr and leftmost_col_x is not None:
                for w in row['words']:
                    if abs(w['x0'] - leftmost_col_x) < 15 and self._is_art_candidate(w['text']):
                        art_nr = w['text']
                        break

            if self._is_skip_row(row):
                break

            rows_consumed += 1

            for w in row['words']:
                x0 = w['x0']
                text = w['text']

                if self._is_in_belop_column(w):
                    continue

                if (leftmost_col_x is not None and abs(x0 - leftmost_col_x) < 15) or \
                        (self.art_col_x is not None and abs(x0 - self.art_col_x) < 20 and self._is_art_candidate(text)):
                    continue

                if (text in self.units or self._is_number(text)) and not self._row_contains_charge_keyword(row):
                    continue

                if self.benevnelse_col_x is None or x0 >= self.benevnelse_col_x - 10:
                    beskrivelse_parts.append(text)

            if charge_kw and not belop:
                belop_any = self._find_amount_anywhere_in_row(row)
                if belop_any:
                    belop = belop_any

            if self._is_numeric_row(row):
                break
            if rows_consumed >= 8:
                break

        beskrivelse = ' '.join(beskrivelse_parts).strip()

        if belop and (beskrivelse or art_nr or nobb_nr):
            return {
                'Fakturanr': faktura,
                'Nobb-nr': nobb_nr,
                'Art-nr': art_nr,
                'Beskrivelse': beskrivelse,
                'Beløp': belop
            }, rows_consumed

        return None, rows_consumed

    def _parse_no_amount(self, s: str) -> Optional[float]:
        if not s:
            return None
        t = s.replace('\xa0', ' ').strip()
        t = t.replace('−', '-')
        t = t.replace('kr', '').replace('KR', '').replace('Kr', '').strip()
        t = t.replace(' ', '').replace('.', '')
        if t.endswith('-') and '-' not in t[:-1]:
            t = '-' + t[:-1]
        paren_neg = t.startswith('(') and t.endswith(')')
        t = t.replace('(', '').replace(')', '')
        t = t.replace(',', '.')
        try:
            val = float(t)
            if paren_neg and val > 0:
                val = -val
            return val
        except:
            return None

    def _update_invoice_totals(self, fakturanr: str, text: str) -> None:
        if not fakturanr or not text:
            return
        t = text.replace('\xa0', ' ').replace('−', '-')

        m1 = re.search(r'Sum\s+ordrelinjer\s*:?\s*(-?\(?\d{1,3}(?:[ .]\d{3})*\)?[,\.]\d{2})', t, flags=re.IGNORECASE)
        if m1:
            v = self._parse_no_amount(m1.group(1))
            if v is not None:
                self.invoice_meta[fakturanr]['sum_ord'] = v

        m2 = re.search(r'Fakturatotal\s*:?\s*(-?\(?\d{1,3}(?:[ .]\d{3})*\)?[,\.]\d{2})', t, flags=re.IGNORECASE)
        if m2:
            v = self._parse_no_amount(m2.group(1))
            if v is not None:
                self.invoice_meta[fakturanr]['fakturatotal'] = v

    def _harvest_charge_candidates(self, fakturanr: str, text: str) -> None:
        if not fakturanr or not text:
            return
        t = text.replace('\xa0', ' ').replace('−', '-')
        lines = [ln.strip() for ln in t.splitlines() if ln.strip()]
        kw_pattern = r'(Frakt|Express|Emballasje|Tidsbestemt|Tidsvindus|Miljøgebyr|Miljogebyr|Sone|Toll|Gebyr)'
        amt_pattern = r'-?\(?\d{1,3}(?:[ .]\d{3})*\)?[,\.]\d{2}-?'
        for ln in lines:
            if re.search(r'(Sum ordrelinjer|Fakturatotal|Fakturabeløp|MVA|Avrunding|KID-?nummer)', ln,
                         flags=re.IGNORECASE):
                continue
            m_kw = re.search(kw_pattern, ln, flags=re.IGNORECASE)
            m_amt = re.search(amt_pattern, ln)
            if m_kw and m_amt:
                desc = m_kw.group(1)
                belop = m_amt.group(0)
                self.invoice_meta[fakturanr]['charges_anywhere'].append({'desc': desc, 'belop': belop})

    def _reconcile_lines_with_totals(self, all_lines: List[Dict]) -> List[Dict]:
        if not all_lines:
            return all_lines

        by_inv: Dict[str, List[Dict]] = {}
        for d in all_lines:
            by_inv.setdefault(d.get('Fakturanr', ''), []).append(d)

        reconciled: List[Dict] = []
        for faktura, rows in by_inv.items():
            rows_out = list(rows)
            meta = self.invoice_meta.get(faktura, {})
            target = meta.get('sum_ord', None)
            if target is None:
                target = meta.get('fakturatotal', None)

            s = 0.0
            for r in rows_out:
                v = self._to_float_no(r.get('Beløp'))
                if v is not None:
                    s += v

            if target is None:
                reconciled.extend(rows_out)
                continue

            diff = round(target - s, 2)
            if abs(diff) <= 0.01:
                reconciled.extend(rows_out)
                continue

            candidates = meta.get('charges_anywhere', []) or []
            existing = {(r.get('Beskrivelse', '').lower(), round(self._to_float_no(r.get('Beløp')) or 0.0, 2)) for r in
                        rows_out}

            def norm(x: str) -> str:
                return (x or '').strip().lower()

            to_add = []
            for c in candidates:
                c_amt = self._parse_no_amount(c['belop'])
                if c_amt is None:
                    continue
                key_opts = [(norm(c['desc']), round(c_amt, 2)), ('frakt', round(c_amt, 2))]
                if any(k in existing for k in key_opts):
                    continue
                to_add.append({'Fakturanr': faktura,
                               'Nobb-nr': '',
                               'Art-nr': '',
                               'Beskrivelse': c['desc'],
                               'Beløp': c['belop']})

            for x in to_add:
                rows_out.append(x)
                s += self._to_float_no(x['Beløp']) or 0.0
                if abs(round(target - s, 2)) <= 0.01:
                    break
            reconciled.extend(rows_out)

            if self.debug:
                final_diff = round(target - s, 2)
                if abs(final_diff) > 0.01:
                    print(f"⚠ Avstemming mislyktes for faktura {faktura}: diff {final_diff} etter recovery")

        return reconciled

    def _to_float_no(self, belop_str: str) -> Optional[float]:
        if not belop_str or not isinstance(belop_str, str):
            return None
        raw = belop_str
        t = belop_str.replace('\xa0', ' ').strip()
        t = t.replace('−', '-')
        paren_neg = ('(' in raw and ')' in raw)

        t = t.replace('kr', '').replace('KR', '').replace('Kr', '').strip()
        t = t.replace(' ', '').replace('.', '')
        if t.endswith('-') and '-' not in t[:-1]:
            t = '-' + t[:-1]
        t = t.replace('(', '').replace(')', '')
        t = t.replace(',', '.')
        try:
            val = float(t)
            if paren_neg and val > 0:
                val = -val
            return val
        except ValueError:
            return None




# ============================================================================
# DEL 3: LOKAL APP, KATEGORISERING OG EXCEL-EKSPORT
# ============================================================================



# ============================================================================
# DEL 3: KATEGORISERING OG EXCEL-EKSPORT (uendret fra den lokale appen)
# ============================================================================

import atexit
import shutil
import streamlit as st
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def clean_text(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    if text.lower() in {"nan", "none", "nat"}:
        return ""
    if re.fullmatch(r"-?\d+\.0", text):
        text = text[:-2]
    return text


def norm_id(value: Any) -> str:
    return clean_text(value).replace(" ", "")


def norm_key(value: Any) -> str:
    return " ".join(clean_text(value).casefold().split())


def amount_to_float(value: Any) -> Optional[float]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    return InvoiceParser()._to_float_no(str(value))


def is_blank(value: Any) -> bool:
    return clean_text(value) == ""


def read_sheet(path: Path, name: str, required: bool = False) -> pd.DataFrame:
    try:
        df = pd.read_excel(path, sheet_name=name, engine="openpyxl", dtype=str)
    except ValueError:
        if required:
            raise ValueError(f"Kategoriseringsfilen mangler arket '{name}'.")
        return pd.DataFrame()
    df.columns = [clean_text(c) for c in df.columns]
    for column in df.columns:
        df[column] = df[column].map(clean_text)
    return df


def ensure_columns(df: pd.DataFrame, columns: List[str]) -> pd.DataFrame:
    result = df.copy()
    for column in columns:
        if column not in result.columns:
            result[column] = ""
    return result[columns]


DB_COLUMNS = [
    "Artnr", "Nobbnr", "Beskrivelse", "Varegruppenummer",
    "Varegruppenavn", "Spesifikasjon", "Frikode",
]


def load_database(path: Path) -> Dict[str, Any]:
    lines = ensure_columns(read_sheet(path, "Linjer", required=True), DB_COLUMNS)
    own = ensure_columns(read_sheet(path, "Egne"), DB_COLUMNS)
    variation = ensure_columns(
        read_sheet(path, "Variasjon"),
        ["Varegruppenavn", "Spesifikasjon", "Fag", "Område", "Frikode"],
    )
    codes = ensure_columns(read_sheet(path, "Koder"), ["Fag", "Område"])
    groups = read_sheet(path, "Varegrupper")
    if not own.empty:
        nonempty_mask = own.apply(lambda row: any(clean_text(v) for v in row), axis=1)
        own = own.loc[nonempty_mask].drop_duplicates().reset_index(drop=True)
    fag_to_area = {
        norm_id(row["Fag"]): clean_text(row["Område"])
        for _, row in codes.iterrows() if norm_id(row["Fag"])
    }
    if not fag_to_area:
        raise ValueError("Arket 'Koder' inneholder ingen gyldige koblinger mellom fag og område.")
    return {
        "Linjer": lines, "Egne": own, "Variasjon": variation,
        "Koder": codes, "Varegrupper": groups, "fag_to_area": fag_to_area,
    }


def first_match(df: pd.DataFrame, nobb: str, art: str, desc: str = "") -> Optional[pd.Series]:
    if df.empty:
        return None
    # Varer uten både Nobb-nr og Art-nr (f.eks. Frakt) kobles på beskrivelse
    if not nobb and not art:
        if desc and "Beskrivelse" in df.columns:
            blank_ids = (df["Nobbnr"].map(norm_id) == "") & (df["Artnr"].map(norm_id) == "")
            matches = df[blank_ids & (df["Beskrivelse"].map(norm_key) == norm_key(desc))]
            if not matches.empty:
                return matches.iloc[0]
        return None
    if nobb and "Nobbnr" in df.columns:
        matches = df[df["Nobbnr"].map(norm_id) == nobb]
        if not matches.empty:
            return matches.iloc[0]
    if art and "Artnr" in df.columns:
        matches = df[df["Artnr"].map(norm_id) == art]
        if not matches.empty:
            return matches.iloc[0]
    return None


def variation_match(df: pd.DataFrame, group_name: str, fag: str) -> Optional[pd.Series]:
    if df.empty or not group_name or not fag:
        return None
    matches = df[
        (df["Varegruppenavn"].map(norm_key) == norm_key(group_name)) &
        (df["Fag"].map(norm_id) == norm_id(fag))
    ]
    return None if matches.empty else matches.iloc[0]


def categorise_lines(lines: pd.DataFrame, database: Dict[str, Any]) -> pd.DataFrame:
    """Prioritet: Egne -> Variasjon (varegruppe + fag) -> Linjer."""
    result = lines.copy()
    for column in ["Spesifikasjon", "Frikode", "Varegruppenavn", "Kilde", "Fag", "Område"]:
        if column not in result.columns:
            result[column] = ""
    for idx, row in result.iterrows():
        nobb, art = norm_id(row.get("Nobbnr")), norm_id(row.get("Artnr"))
        fag = norm_id(row.get("Fag"))
        own = first_match(database["Egne"], nobb, art, clean_text(row.get("Beskrivelse")))
        base = first_match(database["Linjer"], nobb, art)
        if own is not None:
            chosen = own
            source = "Egne"
            group_name = clean_text(own.get("Varegruppenavn")) or (
                clean_text(base.get("Varegruppenavn")) if base is not None else ""
            )
        else:
            group_name = clean_text(base.get("Varegruppenavn")) if base is not None else ""
            varied = variation_match(database["Variasjon"], group_name, fag)
            if varied is not None:
                chosen, source = varied, "Variasjon"
            elif base is not None:
                chosen, source = base, "Linjer"
            else:
                chosen, source = None, "Ukjent"
        result.at[idx, "Varegruppenavn"] = group_name
        result.at[idx, "Spesifikasjon"] = clean_text(chosen.get("Spesifikasjon")) if chosen is not None else ""
        result.at[idx, "Frikode"] = clean_text(chosen.get("Frikode")) if chosen is not None else ""
        result.at[idx, "Kilde"] = source
        result.at[idx, "Område"] = database["fag_to_area"].get(fag, "")
    return result


def remove_zero_amounts(lines: pd.DataFrame) -> Tuple[pd.DataFrame, int]:
    """Fjern Beløp = 0. Ugyldige/tomme beløp beholdes for kontroll."""
    if "Beløp" not in lines.columns:
        return lines.copy(), 0
    numeric = lines["Beløp"].map(amount_to_float)
    zero_mask = numeric.notna() & numeric.abs().le(0.000001)
    result = lines.loc[~zero_mask].copy().reset_index(drop=True)
    result["Beløp"] = numeric.loc[~zero_mask].values
    return result, int(zero_mask.sum())


def build_specification_options(database: Dict[str, Any]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, str]] = []
    for sheet_name in ["Varegrupper", "Variasjon", "Linjer", "Egne"]:
        df = database.get(sheet_name, pd.DataFrame())
        if df.empty or "Spesifikasjon" not in df.columns:
            continue
        for _, row in df.iterrows():
            spec = clean_text(row.get("Spesifikasjon"))
            if spec:
                rows.append({"Spesifikasjon": spec, "Frikode": clean_text(row.get("Frikode")), "Kilde": sheet_name})
    counts: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for row in rows:
        key = (row["Spesifikasjon"], row["Frikode"])
        if key not in counts:
            counts[key] = {**row, "Antall": 0, "Kilder": set()}
        counts[key]["Antall"] += 1
        counts[key]["Kilder"].add(row["Kilde"])
    options = [{
        "Spesifikasjon": spec, "Frikode": frikode,
        "Antall": data["Antall"], "Kilder": ", ".join(sorted(data["Kilder"])),
    } for (spec, frikode), data in counts.items()]
    return sorted(options, key=lambda x: (x["Spesifikasjon"].casefold(), x["Frikode"].casefold()))


def unknown_products(lines: pd.DataFrame) -> List[Dict[str, Any]]:
    unknown = lines[lines["Spesifikasjon"].map(is_blank)].copy()
    grouped: Dict[str, Dict[str, Any]] = {}
    for _, row in unknown.iterrows():
        nobb, art, desc = norm_id(row.get("Nobbnr")), norm_id(row.get("Artnr")), clean_text(row.get("Beskrivelse"))
        raw_key = f"N:{nobb}" if nobb else (f"A:{art}" if art else f"D:{norm_key(desc)}")
        item_id = hashlib.sha1(raw_key.encode("utf-8")).hexdigest()[:16]
        amount = amount_to_float(row.get("Beløp")) or 0.0
        if item_id not in grouped:
            grouped[item_id] = {
                "id": item_id, "Artnr": art, "Nobbnr": nobb, "Beskrivelse": desc,
                "Varegruppenavn": clean_text(row.get("Varegruppenavn")),
                "Fakturaer": set(), "Beløp": 0.0, "Linjer": 0,
            }
        grouped[item_id]["Beløp"] += amount
        grouped[item_id]["Linjer"] += 1
        invoice = clean_text(row.get("Fakturanr"))
        if invoice:
            grouped[item_id]["Fakturaer"].add(invoice)
    products = []
    for item in grouped.values():
        item["Fakturaer"] = ", ".join(sorted(item["Fakturaer"]))
        products.append(item)
    return sorted(products, key=lambda x: (x["Beskrivelse"].casefold(), x["Nobbnr"], x["Artnr"]))


def upsert_own_product(database: Dict[str, Any], product: Dict[str, Any], spec: str, frikode: str) -> None:
    own = database["Egne"].copy()
    nobb, art = norm_id(product.get("Nobbnr")), norm_id(product.get("Artnr"))
    matches = pd.Series(False, index=own.index)
    if nobb:
        matches = own["Nobbnr"].map(norm_id) == nobb
    elif art:
        matches = own["Artnr"].map(norm_id) == art
    else:
        desc_key = norm_key(product.get("Beskrivelse"))
        matches = (
            (own["Nobbnr"].map(norm_id) == "") & (own["Artnr"].map(norm_id) == "")
            & (own["Beskrivelse"].map(norm_key) == desc_key)
        )
    row = {
        "Artnr": art, "Nobbnr": nobb, "Beskrivelse": clean_text(product.get("Beskrivelse")),
        "Varegruppenummer": "", "Varegruppenavn": clean_text(product.get("Varegruppenavn")),
        "Spesifikasjon": clean_text(spec), "Frikode": clean_text(frikode),
    }
    if matches.any():
        target = own.index[matches][0]
        for column, value in row.items():
            own.at[target, column] = value
    else:
        own = pd.concat([own, pd.DataFrame([row])], ignore_index=True)
    database["Egne"] = ensure_columns(own, DB_COLUMNS)


def format_amount(value: Any) -> str:
    number = amount_to_float(value)
    if number is None:
        return clean_text(value)
    return f"{number:,.2f}".replace(",", "X").replace(".", ",").replace("X", " ")


def output_workbook(lines: pd.DataFrame) -> io.BytesIO:
    safe, _ = remove_zero_amounts(lines.copy())
    needed = ["Fakturanr", "Artnr", "Nobbnr", "Beskrivelse", "Spesifikasjon", "Fag", "Område", "Frikode", "Beløp", "Kilde"]
    for column in needed:
        if column not in safe.columns:
            safe[column] = ""
    overview = safe[needed].copy()
    unknown = overview[overview["Spesifikasjon"].map(is_blank)][[
        "Fakturanr", "Artnr", "Nobbnr", "Beskrivelse", "Spesifikasjon", "Fag", "Område", "Frikode", "Beløp"
    ]].copy()
    variation = overview[overview["Kilde"] == "Variasjon"].copy()
    source = overview[~overview["Spesifikasjon"].map(is_blank)].copy()
    if source.empty:
        categorised = pd.DataFrame(columns=["Fakturanr", "Spesifikasjon", "Fag", "Område", "Frikode", "Summert Beløp"])
    else:
        categorised = source.groupby(
            ["Fakturanr", "Spesifikasjon", "Fag", "Område", "Frikode"], dropna=False, as_index=False
        )["Beløp"].sum().rename(columns={"Beløp": "Summert Beløp"})
    stream = io.BytesIO()
    with pd.ExcelWriter(stream, engine="openpyxl") as writer:
        categorised.to_excel(writer, sheet_name="Kategorisert", index=False)
        overview.to_excel(writer, sheet_name="Vareoversikt", index=False)
        unknown.to_excel(writer, sheet_name="Ukjente varer", index=False)
        variation.to_excel(writer, sheet_name="Varer med variasjon", index=False)
    stream.seek(0)
    wb = load_workbook(stream)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        for column_cells in ws.columns:
            width = min(max(len(clean_text(c.value)) for c in column_cells) + 2, 55)
            ws.column_dimensions[get_column_letter(column_cells[0].column)].width = max(width, 10)
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return out


def updated_category_workbook(category_path: Path, database: Dict[str, Any]) -> io.BytesIO:
    keep_vba = category_path.suffix.lower() == ".xlsm"
    wb = load_workbook(category_path, keep_vba=keep_vba)
    if "Egne" not in wb.sheetnames:
        ws = wb.create_sheet("Egne", 0)
    else:
        ws = wb["Egne"]
        if ws.max_row:
            ws.delete_rows(1, ws.max_row)
    own = ensure_columns(database["Egne"], DB_COLUMNS)
    for col_idx, header in enumerate(DB_COLUMNS, start=1):
        cell = ws.cell(1, col_idx, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for row_idx, (_, row) in enumerate(own.iterrows(), start=2):
        for col_idx, header in enumerate(DB_COLUMNS, start=1):
            ws.cell(row_idx, col_idx, clean_text(row.get(header)))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(DB_COLUMNS))}{max(ws.max_row, 1)}"
    for idx, header in enumerate(DB_COLUMNS, start=1):
        max_len = max([len(header)] + [len(clean_text(v)) for v in own[header].head(500)])
        ws.column_dimensions[get_column_letter(idx)].width = min(max(max_len + 2, 12), 55)
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return out


# ============================================================================
# DEL 4: STREAMLIT-APP (erstatter Flask-delen)
# ============================================================================

SPREADSHEET_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PAGES = ["Last opp", "Varelinjer og fag", "Administrer varer", "Last ned"]

# Nøkler i st.session_state som hører til en "behandling" og nullstilles ved ny opplasting
RESULT_KEYS = [
    "lines", "database", "zero_removed", "file_results", "temp_dir",
    "category_path", "category_name", "category_bytes", "unknown", "spec_options",
]

TEMP_DIRS: List[Path] = []


def cleanup_temp_dirs() -> None:
    for path in TEMP_DIRS:
        shutil.rmtree(path, ignore_errors=True)


atexit.register(cleanup_temp_dirs)


# ----------------------------------------------------------------------------
# Hjelpefunksjoner for Streamlit
# ----------------------------------------------------------------------------

def flash(message: str, category: str = "success") -> None:
    """Lagre en melding som vises øverst ved neste kjøring (som flash i Flask)."""
    st.session_state.setdefault("_flashes", []).append((category, message))


def show_flashes() -> None:
    for category, message in st.session_state.pop("_flashes", []):
        if category == "success":
            st.success(message)
        elif category == "warning":
            st.warning(message)
        elif category == "error":
            st.error(message)
        else:
            st.info(message)


def goto(page: str) -> None:
    """Bytt side (brukes i stedet for redirect i Flask)."""
    st.session_state["_goto"] = page
    st.rerun()


def require_ready() -> bool:
    if "lines" not in st.session_state or "database" not in st.session_state:
        flash("Last opp og les fakturaene først.", "warning")
        goto("Last opp")
    return True


def refresh_derived() -> None:
    """Beregn lister som brukes på flere sider. Kjøres etter hver endring av linjer/database."""
    st.session_state["unknown"] = unknown_products(st.session_state["lines"])
    st.session_state["spec_options"] = build_specification_options(st.session_state["database"])


def reset_selection(name: str) -> None:
    st.session_state[f"sel_{name}"] = set()
    st.session_state[f"ver_{name}"] = st.session_state.get(f"ver_{name}", 0) + 1


def filter_view(view: pd.DataFrame, query: str, skip_columns: List[str]) -> pd.DataFrame:
    """Fritekstsøk på tvers av alle synlige kolonner (som søkefeltet i den lokale appen)."""
    q = (query or "").strip().casefold()
    if not q or view.empty:
        return view
    columns = [c for c in view.columns if c not in skip_columns]
    haystack = view[columns].astype(str).agg(" ".join, axis=1).str.casefold()
    return view[haystack.str.contains(q, regex=False)]


def selection_table(view: pd.DataFrame, name: str, height: int = 600) -> set:
    """
    Tabell med avkrysningsbokser. 'view' må ha kolonnen '_id' (skjules).
    Valgene huskes i st.session_state selv om søket endres.
    Returnerer settet med valgte ID-er.
    """
    sel_key, ver_key = f"sel_{name}", f"ver_{name}"
    st.session_state.setdefault(sel_key, set())
    st.session_state.setdefault(ver_key, 0)

    ids = view["_id"].astype(str).tolist()
    n = len(ids)

    # Knapper for å velge/fjerne valg (utføres før tabellen bygges)
    c1, c2, c3, c4, c5, c6 = st.columns([1.3, 1.1, 1, 1, 1.3, 1.5], vertical_alignment="bottom")
    if c1.button("Velg synlige", key=f"{name}_all"):
        st.session_state[sel_key] = set(st.session_state[sel_key]) | set(ids)
        st.session_state[ver_key] += 1
    if c2.button("Fjern valg", key=f"{name}_none"):
        st.session_state[sel_key] = set(st.session_state[sel_key]) - set(ids)
        st.session_state[ver_key] += 1
    start = c3.number_input("Fra #", min_value=1, max_value=max(n, 1), value=1, step=1, key=f"{name}_from_{n}")
    end = c4.number_input("Til #", min_value=1, max_value=max(n, 1), value=max(n, 1), step=1, key=f"{name}_to_{n}")
    if c5.button("Velg område", key=f"{name}_range", disabled=(n == 0)):
        lo, hi = sorted((int(start), int(end)))
        st.session_state[sel_key] = set(st.session_state[sel_key]) | set(ids[lo - 1:hi])
        st.session_state[ver_key] += 1
    count_placeholder = c6.empty()

    selected = set(st.session_state[sel_key])
    table = view.drop(columns=["_id"]).copy()
    table.insert(0, "Velg", [i in selected for i in ids])
    table.insert(1, "#", list(range(1, n + 1)))

    # Nøkkelen endres når utvalget (søk) eller versjonen endres, slik at gamle redigeringer ikke henger igjen
    ids_hash = hashlib.sha1("|".join(ids).encode("utf-8")).hexdigest()[:10]
    editor_key = f"{name}_editor_{st.session_state[ver_key]}_{ids_hash}"

    edited = st.data_editor(
        table,
        key=editor_key,
        hide_index=True,
        width="stretch",
        height=height,
        disabled=[c for c in table.columns if c != "Velg"],
        column_config={
            "Velg": st.column_config.CheckboxColumn("Velg", width="small"),
            "#": st.column_config.NumberColumn("#", width="small"),
        },
    )

    checked = {i for i, flag in zip(ids, edited["Velg"].tolist()) if bool(flag)}
    selected = (selected - set(ids)) | checked
    st.session_state[sel_key] = selected
    count_placeholder.markdown(f"**{len(selected)} valgt**")
    return selected


SHIFT_TABLE_HTML = r'''<!doctype html>
<html>
<head>
<meta charset="utf-8">
<style>
  :root { --fg:#31333f; --sec:#f0f2f6; --primary:#ff4b4b; --border:rgba(49,51,63,.2); }
  html, body { margin:0; padding:0; background:transparent; color:var(--fg);
               font:14px "Source Sans Pro", "Segoe UI", Arial, sans-serif; }
  #wrap { overflow:auto; border:1px solid var(--border); border-radius:6px; }
  table { border-collapse:collapse; width:100%; user-select:none; -webkit-user-select:none; }
  th { position:sticky; top:0; z-index:1; background:var(--sec); text-align:left;
       padding:6px 8px; font-weight:600; white-space:nowrap; }
  td { padding:5px 8px; border-top:1px solid var(--border); vertical-align:top; }
  tbody tr { cursor:pointer; }
  tbody tr:hover { background:var(--sec); }
  tbody tr.sel, tbody tr.sel:hover { background:color-mix(in srgb, var(--primary) 18%, transparent); }
  .c0 { width:28px; text-align:center; }
  .box { display:inline-block; width:14px; height:14px; border:1.5px solid var(--fg);
         border-radius:3px; opacity:.6; position:relative; vertical-align:middle; }
  tr.sel .box { background:var(--primary); border-color:var(--primary); opacity:1; }
  tr.sel .box::after { content:""; position:absolute; left:3px; top:0px; width:4px; height:8px;
                       border:solid #fff; border-width:0 2px 2px 0; transform:rotate(45deg); }
  .empty { padding:14px; opacity:.7; }
</style>
</head>
<body>
<div id="wrap"></div>
<script>
(function () {
  var sel = new Set();
  var ids = [];
  var last = null;          // sist klikkede radindeks (anker for Shift-klikk)
  var lastVersion = null;
  var idsSignature = null;
  var maxHeight = 500;
  var wrap = document.getElementById("wrap");

  function post(type, data) {
    window.parent.postMessage(Object.assign({ isStreamlitMessage: true, type: type }, data), "*");
  }
  function sendValue() {
    var out = ids.filter(function (id) { return sel.has(id); });
    post("streamlit:setComponentValue", { value: out, dataType: "json" });
  }
  function setHeight() {
    var table = wrap.firstChild;
    var h = table ? table.offsetHeight : 40;
    var finalH = Math.min(maxHeight, h + 2);
    wrap.style.maxHeight = maxHeight + "px";
    post("streamlit:setFrameHeight", { height: finalH + 4 });
  }
  function paint() {
    var rows = wrap.querySelectorAll("tbody tr");
    for (var i = 0; i < rows.length; i++) {
      rows[i].classList.toggle("sel", sel.has(ids[i]));
    }
  }
  function onRowClick(index, ev) {
    var id = ids[index];
    var newState = !sel.has(id);
    if (ev.shiftKey && last !== null) {
      var a = Math.min(last, index), b = Math.max(last, index);
      for (var i = a; i <= b; i++) {
        if (newState) sel.add(ids[i]); else sel.delete(ids[i]);
      }
    } else {
      if (newState) sel.add(id); else sel.delete(id);
    }
    last = index;
    paint();
    sendValue();
  }
  function build(columns, rows) {
    wrap.innerHTML = "";
    if (!rows.length) {
      var d = document.createElement("div");
      d.className = "empty"; d.textContent = "Ingen rader å vise.";
      wrap.appendChild(d);
      return;
    }
    var table = document.createElement("table");
    var thead = document.createElement("thead");
    var hr = document.createElement("tr");
    var th0 = document.createElement("th"); th0.className = "c0"; hr.appendChild(th0);
    columns.forEach(function (c) {
      var th = document.createElement("th"); th.textContent = c; hr.appendChild(th);
    });
    thead.appendChild(hr); table.appendChild(thead);
    var tbody = document.createElement("tbody");
    rows.forEach(function (cells, index) {
      var tr = document.createElement("tr");
      var td0 = document.createElement("td"); td0.className = "c0";
      var box = document.createElement("span"); box.className = "box";
      td0.appendChild(box); tr.appendChild(td0);
      cells.forEach(function (text) {
        var td = document.createElement("td"); td.textContent = text; tr.appendChild(td);
      });
      tr.addEventListener("mousedown", function (ev) { if (ev.shiftKey) ev.preventDefault(); });
      tr.addEventListener("click", function (ev) { onRowClick(index, ev); });
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    wrap.appendChild(table);
  }
  function applyTheme(theme) {
    if (!theme) return;
    var root = document.documentElement.style;
    if (theme.textColor) root.setProperty("--fg", theme.textColor);
    if (theme.secondaryBackgroundColor) root.setProperty("--sec", theme.secondaryBackgroundColor);
    if (theme.primaryColor) root.setProperty("--primary", theme.primaryColor);
    root.setProperty("--border", theme.base === "dark" ? "rgba(250,250,250,.2)" : "rgba(49,51,63,.2)");
    if (theme.font) document.body.style.fontFamily = theme.font;
  }
  function render(args, theme) {
    applyTheme(theme);
    maxHeight = args.height || 500;
    var newIds = args.ids || [];
    var signature = JSON.stringify(newIds);
    if (signature !== idsSignature) {
      ids = newIds; idsSignature = signature; last = null;
      build(args.columns || [], args.rows || []);
      sel = new Set(args.selected || []);
      lastVersion = args.version;
    } else if (args.version !== lastVersion) {
      sel = new Set(args.selected || []);
      lastVersion = args.version;
      last = null;
    }
    paint();
    setHeight();
  }

  window.addEventListener("message", function (event) {
    if (event.data && event.data.type === "streamlit:render") {
      render(event.data.args || {}, event.data.theme);
    }
  });
  post("streamlit:componentReady", { apiVersion: 1 });
})();
</script>
</body>
</html>
'''


@st.cache_resource
def _shift_table_component():
    """Registrer tabellkomponenten (HTML skrives til en temp-mappe, så alt ligger i én .py-fil)."""
    import streamlit.components.v1 as components

    folder = Path(tempfile.gettempdir()) / "optimera_shift_table"
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "index.html").write_text(SHIFT_TABLE_HTML, encoding="utf-8")
    return components.declare_component("optimera_shift_table", path=str(folder))


def shift_select_table(view: pd.DataFrame, name: str, height: int = 520) -> set:
    """
    Tabell der man velger varer ved å klikke på dem; Shift-klikk velger alt mellom to klikk.
    'view' må ha kolonnen '_id' (skjules). Valgene huskes selv om søket endres.
    Returnerer settet med valgte ID-er.
    """
    sel_key, ver_key = f"sel_{name}", f"ver_{name}"
    st.session_state.setdefault(sel_key, set())
    st.session_state.setdefault(ver_key, 0)

    ids = view["_id"].astype(str).tolist()
    c1, c2, c3 = st.columns([1.3, 1.1, 4], vertical_alignment="center")
    if c1.button("Velg synlige", key=f"{name}_all"):
        st.session_state[sel_key] = set(st.session_state[sel_key]) | set(ids)
        st.session_state[ver_key] += 1
    if c2.button("Fjern valg", key=f"{name}_none"):
        st.session_state[sel_key] = set(st.session_state[sel_key]) - set(ids)
        st.session_state[ver_key] += 1
    count_placeholder = c3.empty()

    selected = set(st.session_state[sel_key])
    table = view.drop(columns=["_id"]).astype(str)
    ids_hash = hashlib.sha1("|".join(ids).encode("utf-8")).hexdigest()[:10]
    value = _shift_table_component()(
        columns=list(table.columns),
        rows=table.values.tolist(),
        ids=ids,
        selected=[i for i in ids if i in selected],
        version=st.session_state[ver_key],
        height=height,
        key=f"{name}_shift_{st.session_state[ver_key]}_{ids_hash}",
        default=None,
    )
    if value is not None:
        selected = (selected - set(ids)) | (set(map(str, value)) & set(ids))
    st.session_state[sel_key] = selected
    count_placeholder.markdown(f"**{len(selected)} valgt**")
    return selected


# ----------------------------------------------------------------------------
# Behandling av opplastede filer (samme logikk som /process i den lokale appen)
# ----------------------------------------------------------------------------

def process_files(
    pdf_files: List[Tuple[str, bytes]],
    category_name: str,
    category_bytes: bytes,
    progress: Optional[Callable[[int, int, str], None]] = None,
) -> Dict[str, Any]:
    suffix = Path(category_name).suffix.lower()
    temp_dir = Path(tempfile.mkdtemp(prefix="optimera_streamlit_"))
    TEMP_DIRS.append(temp_dir)
    try:
        category_path = temp_dir / f"kategorisering{suffix}"
        category_path.write_bytes(category_bytes)

        database = load_database(category_path)
        parser = InvoiceParser(debug=False)
        all_rows: List[Dict] = []
        file_results: List[Dict[str, Any]] = []

        total = len(pdf_files)
        for number, (filename, content) in enumerate(pdf_files, start=1):
            if not filename:
                continue
            if progress:
                progress(number - 1, total, filename)
            safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(filename).name)
            pdf_path = temp_dir / f"{number:03d}_{safe_name}"
            pdf_path.write_bytes(content)
            pages = get_filtered_pages_from_pdf(str(pdf_path))
            rows = parser.parse_pdf_filtered(str(pdf_path), pages) if pages else []
            all_rows.extend(rows)
            file_results.append({"Fil": filename, "Sider": len(pages), "Varelinjer": len(rows)})
            pdf_path.unlink(missing_ok=True)  # PDF-en trengs ikke etter parsing

        if not all_rows:
            raise ValueError("Ingen varelinjer ble funnet. Kontroller at PDF-ene inneholder 'Side X av Y'.")

        lines = pd.DataFrame(all_rows).rename(columns={"Nobb-nr": "Nobbnr", "Art-nr": "Artnr"})
        for col in ["Fakturanr", "Nobbnr", "Artnr", "Beskrivelse", "Beløp"]:
            if col not in lines.columns:
                lines[col] = ""
        lines, zero_removed = remove_zero_amounts(lines)
        if lines.empty:
            raise ValueError("Alle funne varelinjer hadde Beløp = 0.")
        lines.insert(0, "LinjeID", [str(i + 1) for i in range(len(lines))])
        lines["Fag"] = ""
        lines["Område"] = ""
        lines = categorise_lines(lines, database)
        if progress:
            progress(total, total, "")
    except Exception:
        shutil.rmtree(temp_dir, ignore_errors=True)
        raise

    return {
        "temp_dir": temp_dir,
        "category_path": category_path,
        "category_name": category_name,
        "category_bytes": category_bytes,
        "database": database,
        "lines": lines,
        "zero_removed": zero_removed,
        "file_results": file_results,
    }


# ----------------------------------------------------------------------------
# Sider
# ----------------------------------------------------------------------------

def page_upload() -> None:
    ss = st.session_state

    if "lines" in ss:
        st.subheader("Pågående behandling")
        m1, m2, m3 = st.columns(3)
        m1.metric("Varelinjer etter nullfilter", len(ss["lines"]))
        m2.metric("Nullbeløp fjernet", ss.get("zero_removed", 0))
        m3.metric("Varer uten spesifikasjon", len(ss["unknown"]))
        if ss.get("file_results"):
            with st.expander("Resultat per fil"):
                st.dataframe(pd.DataFrame(ss["file_results"]), hide_index=True, width="stretch")
        st.divider()

    st.header("Last opp filer")
    pdfs = st.file_uploader("PDF-fakturaer", type=["pdf"], accept_multiple_files=True, key="pdf_uploader")
    category = st.file_uploader("Kategoriseringsfil", type=["xlsx", "xlsm"], key="category_uploader")
    st.caption(
        "Alle varelinjer der Beløp er nøyaktig 0 fjernes før visning, administrasjon og eksport. "
        "Negative kredittrader beholdes."
    )

    if not st.button("Les fakturaer", type="primary"):
        return

    if not category or not pdfs:
        st.error("Velg både fakturaer og kategoriseringsfil.")
        return
    if Path(category.name).suffix.lower() not in {".xlsx", ".xlsm"}:
        st.error("Kategoriseringsfilen må være .xlsx eller .xlsm.")
        return

    bar = st.progress(0.0, text="Starter ...")

    def on_progress(done: int, total: int, filename: str) -> None:
        text = f"Leser {filename} ({done + 1} av {total}) ..." if filename else "Kategoriserer varelinjer ..."
        bar.progress(min(done / max(total, 1), 1.0), text=text)

    try:
        result = process_files(
            [(f.name, f.getvalue()) for f in pdfs],
            category.name,
            category.getvalue(),
            progress=on_progress,
        )
    except Exception as exc:
        bar.empty()
        st.error(f"Behandlingen stoppet: {exc}")
        return
    bar.empty()

    # Fjern forrige behandling (og tilhørende temp-mappe) og lagre den nye
    old_dir = ss.get("temp_dir")
    for key in RESULT_KEYS + [k for k in list(ss.keys()) if k.startswith(("sel_", "ver_"))]:
        ss.pop(key, None)
    if old_dir:
        shutil.rmtree(old_dir, ignore_errors=True)
    ss.update(result)
    refresh_derived()

    flash(
        f"Fant {len(ss['lines'])} varelinjer. "
        f"{ss['zero_removed']} varelinje(r) med Beløp = 0 ble fjernet.",
        "success",
    )
    goto("Varelinjer og fag")


def page_lines() -> None:
    ss = st.session_state
    if not require_ready():
        return
    lines: pd.DataFrame = ss["lines"]
    database = ss["database"]

    assigned = sum(not is_blank(v) for v in lines["Fag"])
    st.header("Varelinjer og fag")
    m1, m2, m3 = st.columns(3)
    m1.metric("Varelinjer", len(lines))
    m2.metric("Med fag", assigned)
    m3.metric("Nullbeløp fjernet", ss.get("zero_removed", 0))

    fag_to_area = database["fag_to_area"]
    c1, c2, c3 = st.columns([3, 3, 1], vertical_alignment="bottom")
    query = c1.text_input("Søk", key="line_search", placeholder="Faktura, varenummer, beskrivelse …")
    fag_choice = c2.selectbox(
        "Fag for valgte varer",
        [""] + list(fag_to_area.keys()),
        format_func=lambda f: "Velg fag" if not f else f"{f} — {fag_to_area[f]}",
        key="line_fag",
    )
    assign_clicked = c3.button("Tildel fag", type="primary", key="line_assign")

    view = pd.DataFrame({
        "_id": lines["LinjeID"].astype(str),
        "Fakturanr": lines["Fakturanr"].map(clean_text),
        "Artnr": lines["Artnr"].map(clean_text),
        "Nobbnr": lines["Nobbnr"].map(clean_text),
        "Beskrivelse": lines["Beskrivelse"].map(clean_text),
        "Beløp": lines["Beløp"].map(format_amount),
        "Fag": lines["Fag"].map(clean_text),
        "Område": lines["Område"].map(clean_text),
        "Spesifikasjon": lines["Spesifikasjon"].map(clean_text),
        "Frikode": lines["Frikode"].map(clean_text),
        "Kilde": lines["Kilde"].map(clean_text),
    })
    view = filter_view(view, query, skip_columns=["_id"])

    st.caption(
        "Kryss av linjene du vil gi fag. Bruk søk + «Velg synlige», eller «Fra # / Til #» + «Velg område» "
        "for å velge en rekke linjer. Du kan også klikke og dra nedover Velg-kolonnen."
    )
    selected = selection_table(view, "lines")

    if assign_clicked:
        fag = norm_id(fag_choice)
        if not selected or fag not in fag_to_area:
            flash("Velg minst én varelinje og et gyldig fag.", "warning")
        else:
            mask = ss["lines"]["LinjeID"].astype(str).isin(selected)
            ss["lines"].loc[mask, "Fag"] = fag
            with st.spinner("Oppdaterer kategorisering ..."):
                ss["lines"] = categorise_lines(ss["lines"], database)
                refresh_derived()
            flash(f"Fag {fag} ble tildelt {int(mask.sum())} varelinje(r).", "success")
            reset_selection("lines")
        st.rerun()


def page_admin() -> None:
    ss = st.session_state
    if not require_ready():
        return
    database = ss["database"]
    products: List[Dict[str, Any]] = ss["unknown"]
    specs: List[Dict[str, Any]] = ss["spec_options"]

    st.header("Administrer varer")
    st.write(
        "Alle fakturavarer uten spesifikasjon vises her. Velg flere varer og gi dem samme spesifikasjon."
    )
    m1, m2, m3 = st.columns(3)
    m1.metric("Varer uten spesifikasjon", len(products))
    m2.metric("Spesifikasjon/frikode-kombinasjoner", len(specs))
    m3.metric("Rader i Egne", len(database["Egne"]))

    st.subheader("Varer uten spesifikasjon")
    spec_lookup = {(x["Spesifikasjon"], x["Frikode"]): x for x in specs}

    c1, c2, c3 = st.columns([3, 3, 1], vertical_alignment="bottom")
    query = c1.text_input("Søk", key="admin_search", placeholder="Artnr, Nobbnr eller beskrivelse …")
    spec_choice = c2.selectbox(
        "Spesifikasjon for alle valgte",
        [None] + list(spec_lookup.keys()),
        format_func=lambda k: "Velg spesifikasjon" if k is None else f"{k[0]} — {k[1] or 'uten frikode'}",
        key="admin_spec",
    )
    assign_clicked = c3.button("Tildel valgte", type="primary", key="admin_assign", disabled=not products)

    selected: set = set()
    if products:
        view = pd.DataFrame({
            "_id": [p["id"] for p in products],
            "Artnr": [clean_text(p["Artnr"]) for p in products],
            "Nobbnr": [clean_text(p["Nobbnr"]) for p in products],
            "Beskrivelse": [clean_text(p["Beskrivelse"]) for p in products],
            "Varegruppe": [clean_text(p["Varegruppenavn"]) for p in products],
            "Fakturaer": [clean_text(p["Fakturaer"]) for p in products],
            "Linjer": [p["Linjer"] for p in products],
            "Summert beløp": [format_amount(p["Beløp"]) for p in products],
        })
        view = filter_view(view, query, skip_columns=["_id"])
        st.caption(
            "Klikk på en vare for å velge den. Klikk på en annen vare mens du holder inne Shift "
            "for å velge alle varene imellom. Valgene lagres i Egne, som alltid overstyrer "
            "Variasjon og Linjer."
        )
        selected = shift_select_table(view, "admin")
    else:
        st.info("Alle varer har spesifikasjon.")

    if assign_clicked:
        if not selected:
            flash("Velg minst én vare.", "warning")
        elif spec_choice is None or spec_choice not in spec_lookup:
            flash("Velg en gyldig spesifikasjon.", "warning")
        else:
            option = spec_lookup[spec_choice]
            by_id = {p["id"]: p for p in products}
            updated = 0
            for item_id in selected:
                product = by_id.get(item_id)
                if product:
                    upsert_own_product(database, product, option["Spesifikasjon"], option["Frikode"])
                    updated += 1
            with st.spinner("Oppdaterer kategorisering ..."):
                ss["lines"] = categorise_lines(ss["lines"], database)
                refresh_derived()
            flash(
                f"{updated} vare(r) fikk spesifikasjon {option['Spesifikasjon']} og ble lagret i Egne.",
                "success",
            )
            reset_selection("admin")
        st.rerun()

    st.subheader("Oversikt over alle spesifikasjoner")
    spec_query = st.text_input("Søk etter spesifikasjon eller frikode …", key="spec_search")
    spec_view = pd.DataFrame({
        "Spesifikasjon": [x["Spesifikasjon"] for x in specs],
        "Frikode": [x["Frikode"] for x in specs],
        "Forekomster": [x["Antall"] for x in specs],
        "Kilder": [x["Kilder"] for x in specs],
    })
    spec_view = filter_view(spec_view, spec_query, skip_columns=[])
    st.dataframe(spec_view, hide_index=True, width="stretch", height=400)


def page_download() -> None:
    ss = st.session_state
    if not require_ready():
        return
    lines: pd.DataFrame = ss["lines"]

    unassigned = int(lines["Fag"].map(is_blank).sum())
    st.header("Last ned")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Varelinjer", len(lines))
    m2.metric("Linjer uten fag", unassigned)
    m3.metric("Varer uten spesifikasjon", len(ss["unknown"]))
    m4.metric("Nullbeløp fjernet", ss.get("zero_removed", 0))

    st.subheader("Resultat fra fakturasplittingen")
    st.write("Inneholder Kategorisert, Vareoversikt, Ukjente varer og Varer med variasjon. Nullbeløp er fjernet.")
    st.download_button(
        "Last ned resultatfil",
        data=output_workbook(lines).getvalue(),
        file_name="Optimera_fakturaresultat.xlsx",
        mime=SPREADSHEET_MIME,
        type="primary",
    )

    st.subheader("Oppdatert kategoriseringsfil")
    st.write("Originalfilens ark beholdes, og Egne oppdateres med tildelingene.")
    category_path: Path = ss["category_path"]
    if not category_path.exists():  # temp-filen kan være ryddet bort – skriv den på nytt
        category_path.parent.mkdir(parents=True, exist_ok=True)
        category_path.write_bytes(ss["category_bytes"])
    stem = Path(ss.get("category_name", "Kategoriseringsfil.xlsx")).stem
    st.download_button(
        "Last ned kategoriseringsfil",
        data=updated_category_workbook(category_path, ss["database"]).getvalue(),
        file_name=f"{stem}_oppdatert{category_path.suffix}",
        mime=SPREADSHEET_MIME,
    )


# ----------------------------------------------------------------------------
# Oppstart
# ----------------------------------------------------------------------------

def main() -> None:
    st.set_page_config(page_title="Optimera fakturabehandling", page_icon="🧾", layout="wide")
    st.title("Optimera fakturabehandling")

    if "_goto" in st.session_state:
        st.session_state["page"] = st.session_state.pop("_goto")
    page = st.radio("Meny", PAGES, key="page", horizontal=True, label_visibility="collapsed")
    st.divider()
    show_flashes()

    if page == "Last opp":
        page_upload()
    elif page == "Varelinjer og fag":
        page_lines()
    elif page == "Administrer varer":
        page_admin()
    elif page == "Last ned":
        page_download()


if __name__ == "__main__":
    main()
