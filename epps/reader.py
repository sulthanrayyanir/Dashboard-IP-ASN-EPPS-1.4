"""Pemetaan kolom Google Forms berdasarkan judul, bukan urutan kolom."""
from collections import defaultdict
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel, WINDOWS_EPOCH

LABELS = {
    'name': ('nama lengkap', 'nama', 'nama peserta', 'nama lengkap peserta'),
    'stamp': ('timestamp', 'stempel waktu', 'cap waktu', 'waktu pengiriman', 'waktu submit'),
    'birth': ('tanggal lahir', 'tgl lahir', 'tanggal kelahiran', 'date of birth'),
    'sex': ('jenis kelamin', 'gender', 'jk', 'jenis kelamin l p'),
    'education': ('pendidikan terakhir', 'pendidikan', 'tingkat pendidikan', 'jenjang pendidikan terakhir'),
    'number': ('no tes','nomor tes','nomor peserta','no peserta'),
}
COLUMNS = {name: key for key, names in LABELS.items() for name in names}


def clean(v):
    return '' if v is None else ' '.join(str(v).split())


def key(v):
    return re.sub(r'[^a-z0-9]+', ' ', clean(v).casefold()).strip()


def sex_code(v):
    v = key(v)
    if v in ('l', 'laki laki', 'laki laki l', 'l laki laki', 'pria', 'lelaki', 'male', 'lakilaki'):
        return 'L'
    if v in ('p', 'perempuan', 'perempuan p', 'p perempuan', 'wanita', 'female'):
        return 'P'
    return ''


def get_date(v, epoch):
    if isinstance(v, datetime):
        return v.replace(tzinfo=None)
    if isinstance(v, date):
        return datetime.combine(v, datetime.min.time())
    if isinstance(v, (float,int)) and 1 <= v < 2958466:
        return from_excel(v, epoch=epoch)
    t = clean(v)
    if not t:
        return None
    try:
        return datetime.fromisoformat(t).replace(tzinfo=None)
    except ValueError:
        pass
    t = re.sub(r'(\d{1,2})[.](\d\d)[.](\d\d)$',r'\1:\2:\3', t.replace(', ', ' '))
    for fmt in ('%d/%m/%Y','%d-%m-%Y','%Y/%m/%d','%d.%m.%Y','%m/%d/%Y'):
        for clock in (' %H:%M:%S', ' %H:%M', '', ' %I:%M:%S %p'):
            try:
                return datetime.strptime(t, fmt+clock)
            except ValueError:
                continue
    return None


def open_data(content, name, sheet=None):
    """Kembalikan daftar lembar, atau tuple (baris, kalender) untuk satu lembar."""
    if Path(name).suffix.lower()=='.xls':
        import xlrd
        wb=xlrd.open_workbook(file_contents=content,on_demand=True)
        try:
            if sheet is None:
                return wb.sheet_names()
            ws=wb.sheet_by_name(sheet)
            return [ws.row_values(i) for i in range(ws.nrows)], (datetime(1904,1,1) if wb.datemode else WINDOWS_EPOCH)
        finally:
            wb.release_resources()
    with ZipFile(BytesIO(content)) as z:
        if sum(i.file_size for i in z.infolist()) > 180*1024*1024:
            raise ValueError('Berkas terlalu besar. Simpan lembar respons saja lalu unggah kembali.')
    wb=load_workbook(BytesIO(content), read_only=True, data_only=True, keep_links=False)
    try:
        if sheet is None:
            return [s.title for s in wb.worksheets]
        ws=wb[sheet]
        ws.reset_dimensions()
        return list(ws.values),wb.epoch
    finally:
        wb.close()


def header(rows):
    for n,row in enumerate(rows[:25]):
        fields,items={},defaultdict(list)
        duplicates=[]
        for j,v in enumerate(row):
            t=key(v)
            if t in COLUMNS:
                if COLUMNS[t] in fields:
                    duplicates.append(clean(v))
                fields[COLUMNS[t]]=j
            m=re.match(r'^(?:soal|pertanyaan|item)\s*(\d{1,3})(?:\s|$)',t) or re.fullmatch(r'(\d{1,3})',t)
            if m:
                items[int(m[1])].append(j)
        if 'stamp' in fields and 'name' in fields:
            if duplicates:
                raise ValueError('Kolom identitas ganda. Periksa '+', '.join(duplicates)+'.')
            missing=sorted(set(range(1,226))-items.keys())
            if missing:
                raise ValueError('Nomor soal tidak ditemukan: '+', '.join(map(str,missing[:20]))+(' …' if len(missing)>20 else '')+'. Pilih lembar respons lengkap.')
            if set(items)-set(range(1,226)):
                raise ValueError('Ada nomor soal di luar 1–225. Periksa judul kolom.')
            return n,fields,dict(items)
    raise ValueError('Pilih lembar respons Google Forms dengan kolom Timestamp, Nama Lengkap, dan Soal 1–225.')


def answer(v):
    return 1 if v in (1,'1') else 2 if v in (2,'2') else 0 if v in ('',None) else -1


def parse(rows,epoch,source,sheet,choices=None):
    h,fields,items=header(rows)
    column=[]
    for q in range(1,226):
        options=items[q]
        j=(choices or {}).get(q) if len(options)>1 else options[0]
        if j not in options:
            raise ValueError(f"Soal {q} memiliki beberapa kolom. Pilih satu kolom terlebih dahulu.")
        column.append(j)
    records,issues=[],[]
    for line,row in enumerate(rows[h+1:],h+2):
        def get(k):
            j=fields.get(k)
            return row[j] if j is not None and j<len(row) else None
        name=clean(get('name'))
        when=get('stamp')
        values=[row[j].strip() if j<len(row) and isinstance(row[j],str) else row[j] if j<len(row) else None for j in column]
        if not name and not clean(when):
            if not any(clean(v) for v in values) or all(v in (i,str(i)) for i,v in enumerate(values,1)):
                continue
        stamp=get_date(when,epoch)
        birth=get_date(get('birth'),epoch)
        reason=None
        if not name:
            reason='Nama Lengkap kosong'
        elif not stamp:
            reason='Timestamp kosong atau tidak sah'
        elif clean(get('birth')) and (not birth or birth.date()>stamp.date()):
            reason='Tanggal Lahir tidak sah'
        if reason:
            issues.append({'Baris':line, 'Masalah':reason})
            continue
        sex=sex_code(get('sex'))
        if clean(get('sex')) and not sex:
            issues.append({'Baris':line,'Masalah':'Jenis kelamin tidak dikenal. Pilih L atau P pada detail.'})
        rec=dict(name=name,stamp=stamp.isoformat(timespec='milliseconds'),birth=birth.date().isoformat() if birth else '',
                 sex=sex,manual=not sex,education=clean(get('education')),number=clean(get('number')),
                 answers=[answer(v) for v in values],source=source,sheet=sheet,line=line)
        for i,v in enumerate(rec['answers']):
            if v not in (1,2):
                issues.append({'Baris':line,'Masalah':f"Soal {i+1} ({get_column_letter(column[i]+1)}{line}) "+('kosong' if v==0 else 'bukan 1 atau 2')})
        records.append(rec)
    return records,issues
