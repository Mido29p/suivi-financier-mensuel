import argparse
import csv
import re
import sys
import tempfile
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pdfplumber

DATE_RE = re.compile(r'^\d{2}/\d{2}/\d{4}$')
AMOUNT_RE = re.compile(r'^(?:\d{1,3}(?:[ .]\d{3})*|\d+)[,.]\d{2}$')
PERIOD_RE = re.compile(r'du\s+(\d{2}/\d{2}/\d{4})\s+au\s+(\d{2}/\d{2}/\d{4})', re.IGNORECASE)
FOOTER_WORDS = [
    'suite', 'solde', 'totaux', 'totals', 'nouveau solde', 'societe', 'rcs', 'siege', 'page',
    'banque', 'releve', 'compte de particulier', 'envoi', 'garantie', 'frais',
    'convention', 'contact', 'reclamation', 'mediateur', 'capital', 's.a.',
]


@dataclass
class Operation:
    date: str
    valeur: str
    libelle: str
    debit: float
    credit: float
    source: str
    chemin: str
    page: int


def normalize(text):
    return unicodedata.normalize('NFKD', text).encode('ascii', 'ignore').decode().lower()


def parse_amount(text):
    cleaned = text.replace(' ', '').replace('\u202f', '').replace('\xa0', '')
    if ',' in cleaned and '.' in cleaned:
        cleaned = cleaned.replace('.', '').replace(',', '.')
    elif ',' in cleaned:
        cleaned = cleaned.replace(',', '.')
    return float(cleaned)


def format_amount(value):
    if value is None:
        return ''
    return f'{value:.2f}'


def iso_date(value):
    return datetime.strptime(value, '%d/%m/%Y').date().isoformat()


def clean_field(value):
    return str(value).replace('\t', ' ').replace('\r', ' ').replace('\n', ' ').strip()


def group_lines(words, tolerance=3):
    lines = []
    for word in sorted(words, key=lambda item: (item['top'], item['x0'])):
        if not lines or abs(word['top'] - lines[-1]['top']) > tolerance:
            lines.append({'top': word['top'], 'words': [word]})
        else:
            lines[-1]['words'].append(word)
    for line in lines:
        line['words'].sort(key=lambda item: item['x0'])
    return lines


def line_text(line):
    return ' '.join(word['text'] for word in line['words'])


def center(word):
    return (word['x0'] + word['x1']) / 2


def header_positions(line):
    texts = [normalize(word['text']) for word in line['words']]
    joined = ' '.join(texts)
    if 'date' not in joined or 'valeur' not in joined or 'nature' not in joined:
        return None
    if 'debit' not in joined or 'credit' not in joined:
        return None
    positions = {}
    for word in line['words']:
        text = normalize(word['text'])
        if text == 'date':
            positions['date'] = center(word)
        elif text == 'valeur':
            positions['valeur'] = center(word)
        elif text.startswith('nature'):
            positions['nature'] = center(word)
        elif text == 'debit':
            positions['debit'] = center(word)
        elif text == 'credit':
            positions['credit'] = center(word)
    if all(key in positions for key in ['nature', 'debit', 'credit']):
        return positions
    return None


def amount_column(word, header_x, page_width):
    position = center(word)
    if header_x and all(key in header_x for key in ['nature', 'debit', 'credit']):
        distances = {
            'nature': abs(position - header_x['nature']),
            'debit': abs(position - header_x['debit']),
            'credit': abs(position - header_x['credit']),
        }
        nearest = min(distances, key=distances.get)
        if nearest in ['debit', 'credit']:
            return nearest
        return None
    if position > page_width * 0.85:
        return 'credit'
    if position > page_width * 0.65:
        return 'debit'
    return None


def is_footer(text):
    normalized = normalize(text)
    return any(word in normalized for word in FOOTER_WORDS)


def parse_operation(line, header_x, page_width, source, chemin, page_number):
    words = line['words']
    if not words or not DATE_RE.match(words[0]['text']):
        return None
    date_fr = words[0]['text']
    index = 1
    valeur_fr = date_fr
    if len(words) > 1 and DATE_RE.match(words[1]['text']):
        valeur_fr = words[1]['text']
        index = 2
    assignments = []
    for word in words[index:]:
        column = amount_column(word, header_x, page_width)
        if column in ['debit', 'credit'] and AMOUNT_RE.match(word['text']):
            assignments.append((word, column))
    if not assignments:
        return None
    first_amount = min(assignments, key=lambda item: item[0]['x0'])[0]
    libelle_words = [word for word in words[index:] if word['x0'] < first_amount['x0']]
    libelle = ' '.join(word['text'] for word in libelle_words).strip()
    debit = 0.0
    credit = 0.0
    for word, column in assignments:
        value = parse_amount(word['text'])
        if column == 'debit':
            debit += value
        else:
            credit += value
    return Operation(
        date=iso_date(date_fr),
        valeur=iso_date(valeur_fr),
        libelle=libelle,
        debit=debit,
        credit=credit,
        source=source,
        chemin=chemin,
        page=page_number,
    )


def parse_totals(line, header_x, page_width):
    text = normalize(line_text(line))
    if 'totaux des mouvements' not in text and 'totals des mouvements' not in text:
        return None
    debit = 0.0
    credit = 0.0
    found = False
    for word in line['words']:
        if not AMOUNT_RE.match(word['text']):
            continue
        column = amount_column(word, header_x, page_width)
        if column == 'debit':
            debit += parse_amount(word['text'])
            found = True
        elif column == 'credit':
            credit += parse_amount(word['text'])
            found = True
    if not found:
        return None
    return debit, credit


def process_pdf(path):
    operations = []
    seen = set()
    period_start = ''
    period_end = ''
    total_debits_pdf = None
    total_credits_pdf = None
    header_x = None
    with pdfplumber.open(path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            previous_operation = None
            previous_top = None
            lines = group_lines(page.extract_words(x_tolerance=1, y_tolerance=3))
            for line in lines:
                positions = header_positions(line)
                if positions:
                    header_x = positions
                    previous_operation = None
                    previous_top = None
                    continue
                text = line_text(line)
                normalized = normalize(text)
                period_match = PERIOD_RE.search(text)
                if period_match:
                    period_start = period_match.group(1)
                    period_end = period_match.group(2).replace(',', '')
                totals = parse_totals(line, header_x, page.width)
                if totals:
                    total_debits_pdf, total_credits_pdf = totals
                words = line['words']
                if words and DATE_RE.match(words[0]['text']):
                    operation = parse_operation(line, header_x, page.width, path.name, str(path.resolve()), page_number)
                    if operation:
                        key = (operation.date, operation.valeur, operation.libelle, operation.debit, operation.credit)
                        if key not in seen:
                            operations.append(operation)
                            seen.add(key)
                        previous_operation = operation
                        previous_top = line['top']
                    else:
                        previous_operation = None
                        previous_top = None
                elif previous_operation and previous_top is not None and line['top'] - previous_top <= 30:
                    if not is_footer(text):
                        previous_operation.libelle = f'{previous_operation.libelle} {text}'.strip()
                        previous_top = line['top']
            text = page.extract_text() or ''
            period_match = PERIOD_RE.search(text)
            if period_match:
                period_start = period_match.group(1)
                period_end = period_match.group(2).replace(',', '')
    total_debits = sum(operation.debit for operation in operations)
    total_credits = sum(operation.credit for operation in operations)
    return {
        'operations': operations,
        'period_start': iso_date(period_start) if period_start else '',
        'period_end': iso_date(period_end) if period_end else '',
        'total_debits': total_debits,
        'total_credits': total_credits,
        'total_debits_pdf': total_debits_pdf,
        'total_credits_pdf': total_credits_pdf,
    }


def write_csv(path, header, rows):
    with path.open('w', encoding='utf-8-sig', newline='') as handle:
        writer = csv.writer(handle, delimiter='\t')
        writer.writerow(header)
        writer.writerows(rows)


def main():
    parser = argparse.ArgumentParser(description='Extrait les opérations des PDF vers des fichiers CSV.')
    parser.add_argument('--dossier', help='Dossier contenant les PDF.')
    parser.add_argument('--fichiers', nargs='*', help='Fichiers PDF à traiter.')
    parser.add_argument('--sortie', default=str(Path(tempfile.gettempdir()) / 'suivi_financier_import'))
    args = parser.parse_args()
    if not args.dossier and not args.fichiers:
        parser.error('Indiquez --dossier ou --fichiers.')
    if args.dossier:
        pdf_files = sorted(Path(args.dossier).expanduser().resolve().rglob('*.pdf'))
    else:
        pdf_files = [Path(item).expanduser().resolve() for item in args.fichiers]
    output = Path(args.sortie).expanduser().resolve()
    output.mkdir(parents=True, exist_ok=True)
    operation_rows = []
    journal_rows = []
    errors = []
    for pdf_path in pdf_files:
        try:
            result = process_pdf(pdf_path)
        except Exception as exc:
            errors.append(f'{pdf_path}: {exc}')
            continue
        for operation in result['operations']:
            operation_rows.append([
                operation.date,
                operation.valeur,
                clean_field(operation.libelle),
                format_amount(operation.debit),
                format_amount(operation.credit),
                clean_field(operation.source),
                clean_field(operation.chemin),
                operation.page,
            ])
        journal_rows.append([
            clean_field(pdf_path.name),
            result['period_start'],
            result['period_end'],
            len(result['operations']),
            format_amount(result['total_debits']),
            format_amount(result['total_credits']),
            format_amount(result['total_debits_pdf']),
            format_amount(result['total_credits_pdf']),
        ])
    write_csv(output / 'operations.csv', ['date', 'valeur', 'libelle', 'debit', 'credit', 'source', 'chemin', 'page'], operation_rows)
    write_csv(output / 'journal.csv', ['fichier', 'debut', 'fin', 'operations', 'total_debits', 'total_credits', 'total_debits_pdf', 'total_credits_pdf'], journal_rows)
    if errors:
        (output / 'erreurs.txt').write_text('\n'.join(errors), encoding='utf-8')
    print(f'{len(pdf_files)} PDF trouvé(s), {len(operation_rows)} opération(s) extraite(s).')
    print(f'Fichiers CSV écrits dans {output}')
    if errors:
        print('Erreurs :', file=sys.stderr)
        for error in errors:
            print(error, file=sys.stderr)


if __name__ == '__main__':
    main()
