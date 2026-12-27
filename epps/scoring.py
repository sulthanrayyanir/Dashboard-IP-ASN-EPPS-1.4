"""Aturan dari EPPS Skoring Poltek.xlsx. Tidak memuat respons atau identitas acuan."""
from datetime import datetime, date
from io import BytesIO
import json
from pathlib import Path
import re

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
RULES = json.loads((BASE / 'poltek.json').read_text(encoding='utf-8'))
SEX = {'L': 'Laki-laki', 'P': 'Perempuan'}
VERSION = 'Poltek-1.3'
MODES = {'matrix': '225 nomor unik', 'prpn': 'Rumus PRPN asli'}


def calculate(answers, sex, mode):
    """Gunakan nomor sel jawaban dari acuan dan tabel kategori untuk Sum 0..28."""
    if mode not in MODES or sex not in SEX:
        raise ValueError('Pilih acuan dan jenis kelamin yang sah.')
    if len(answers) != 225 or any(v not in (1, 2) for v in answers):
        raise ValueError('Lengkapi 225 jawaban dengan pilihan 1 atau 2.')
    grid = [[answers[n-1] for n in line] for line in RULES[mode]]
    scales, matches = [], []
    for i, code in enumerate(RULES['names']):
        # COUNTIF untuk "a" sepanjang baris, "b" sepanjang kolom, kecuali diagonal.
        r = sum(grid[i][j] == 1 for j in range(15) if j != i)
        c = sum(grid[j][i] == 2 for j in range(15) if j != i)
        total = r + c
        inter = RULES['norms'][sex + '_inter'][i][total]
        intra = RULES['norms'][sex + '_intra'][i][total]
        scales.append(dict(Skala=code, r=r, c=c, Sum=total, Inter=inter, Intra=intra))
        # Pasangan B25..AD25 pada lembar Poltek.
        matches.append(int(grid[i][i] == grid[i + 10 if i < 5 else (i - 5) % 5][i]))
    assert sum(t['Sum'] for t in scales) == 210
    return dict(scales=scales, grid=grid, matches=matches, con=sum(matches),
                mode=mode, version=VERSION, sex=sex)


def literal(cell, value):
    cell.value = str(value)
    cell.data_type = 's'


def export(record, mode):
    """Salinan hasil saja. Templat kosong memuat gaya dan label A1:AN25."""
    if record.get('conflict'):
        raise ValueError('Selesaikan konflik jawaban terlebih dahulu.')
    result = calculate(record['answers'], record['sex'], mode)
    ts = datetime.fromisoformat(record['stamp'])
    book = load_workbook(BASE / 'lembar.xlsx')
    sheet = book.active
    literal(sheet['C4'], record['name'])
    literal(sheet['AF3'], record['name'])
    literal(sheet['D5'], record['education'])
    sheet['AE3'] = record['sex']
    sheet['M4'] = SEX[record['sex']]
    if record['birth']:
        b = date.fromisoformat(record['birth'])
        sheet['S4'] = ts.year-b.year-((ts.month, ts.day) < (b.month, b.day))
        sheet['AF1'] = 'Tanggal lahir  ' + b.strftime('%d/%m/%Y')
    sheet['A24'] = f"Acuan  {MODES[mode]}     /     Norma  {SEX[record['sex']]}     /     Waktu tes  {ts:%d/%m/%Y %H:%M:%S}"
    sheet['Y4'] = ts.date()
    sheet['Y4'].number_format = 'dd/mm/yyyy'
    if record.get('number'):
        literal(sheet['Y5'], record['number'])
    for i, row in enumerate(RULES['rows']):
        for j, answer in enumerate(result['grid'][i]):
            sheet.cell(row, 2*j+2, 'a' if answer == 1 else 'b')
        for col, key in zip(('AH','AJ','AL','AM','AN'), ('r','c','Sum','Inter','Intra')):
            sheet[f'{col}{row}'] = result['scales'][i][key]
        sheet.cell(25, 2*i+2, result['matches'][i])
    sheet['AH25'] = result['con']
    sheet['AL25'] = sum(t['Sum'] for t in result['scales'])
    book.properties.title = 'Skoring EPPS'
    book.properties.description = f"{VERSION} | {MODES[mode]} | {record['stamp']}"
    buf = BytesIO()
    book.save(buf)
    name = re.sub(r'[^\w.-]+', '_', record['name'], flags=re.UNICODE).strip('_.')[:85] or 'Peserta'
    return f"EPPS_{name}_{ts:%Y%m%d_%H%M%S}.xlsx", buf.getvalue()
