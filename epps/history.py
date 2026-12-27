"""Riwayat di perangkat operator, terpisah dari berkas proyek dan data IP ASN."""
import hashlib
import json
import os
from pathlib import Path
import sqlite3
from contextlib import closing
from collections import defaultdict
from datetime import datetime
from .scoring import calculate


def location():
    return Path(os.environ.get('EPPS_DATA_DIR',Path.home()/'.dashboard_ip_asn'))/'epps.sqlite3'


def connect():
    path=location()
    path.parent.mkdir(parents=True,exist_ok=True)
    db=sqlite3.connect(path,timeout=10)
    db.execute('CREATE TABLE IF NOT EXISTS tests (id TEXT PRIMARY KEY, record TEXT NOT NULL)')
    db.execute('CREATE TABLE IF NOT EXISTS prefs (k TEXT PRIMARY KEY, v TEXT)')
    return db


def preference(mode=None):
    with closing(connect()) as db, db:
        if mode is not None:
            db.execute("INSERT OR REPLACE INTO prefs VALUES ('mode',?)",(mode,))
        row=db.execute("SELECT v FROM prefs WHERE k='mode'").fetchone()
        return row[0] if row else 'matrix'


def code(parts):
    return hashlib.sha256(json.dumps(parts,ensure_ascii=False).encode()).hexdigest()


def identity(r):
    fields=(r['name'].casefold(),r['birth'],r['sex'],r['education'].casefold())
    return fields if all(fields) else None


def valid(r):
    return len(r['answers'])==225 and all(x in (1,2) for x in r['answers'])


def status(r):
    if r.get('conflict'):
        return 'Konflik jawaban'
    if not valid(r):
        return 'Belum lengkap'
    return 'Siap ekspor' if r['sex'] else 'Pilih jenis kelamin'


def save(db,r):
    db.execute('INSERT INTO tests VALUES (?,?) ON CONFLICT(id) DO UPDATE SET record=excluded.record',(r['id'],json.dumps(r,ensure_ascii=False)))


def refresh(r,mode):
    r['result']=calculate(r['answers'],r['sex'],mode) if valid(r) and r['sex'] else None
    if r['result']:
        del r['result']['grid']


def ingest(records,mode):
    added=0
    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        for raw in records:
            r=raw.copy()
            # Tanpa identitas lengkap, gunakan rujukan baris, bukan tebakan nama.
            base=identity(r) or (r['source'],r['sheet'],r['line'],r['name'],r['birth'],r['sex'],r['education'])
            token=code([base,r['stamp'],r['answers']])
            if db.execute('SELECT 1 FROM tests WHERE id=?',(token,)).fetchone():
                continue
            r.update(id=token,imported=datetime.now().isoformat(timespec='seconds'))
            refresh(r,mode)
            save(db,r)
            added+=1
    return added


def change_sex(token,sex,mode):
    if sex not in ('L','P',''):
        raise ValueError('Pilih jenis kelamin.')
    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        row=db.execute('SELECT record FROM tests WHERE id=?',(token,)).fetchone()
        if not row:
            return
        r=json.loads(row[0])
        # Keep the original value for display. Never change the user's workbook.
        r.setdefault('form_sex', '' if r['manual'] else r['sex'])
        r['sex']=sex
        refresh(r,mode)
        save(db,r)


def group(r):
    return identity(r) or (r['source'],r['sheet'],r['line'],r['name'],r['birth'],r['education'],r['stamp'])


def latest():
    groups=defaultdict(list)
    with closing(connect()) as db:
        for row in db.execute('SELECT record FROM tests ORDER BY rowid'):
            r=json.loads(row[0])
            groups[group(r)].append(r)
    visible=[]
    for tests in groups.values():
        newest=max(r['stamp'] for r in tests)
        current=[r for r in tests if r['stamp']==newest and not r.get('superseded')]
        if not current:
            continue
        unique={tuple(t['answers']):t for t in current}
        r=next(reversed(unique.values())).copy()
        if len(unique)>1:
            r['conflict']=list(unique.values())
        visible.append(r)
    return sorted(visible,key=lambda r:r['stamp'],reverse=True)


def resolve(rec,token):
    """Pertahankan versi lain di arsip, jangan gabungkan jawaban."""
    with closing(connect()) as db, db:
        db.execute('BEGIN IMMEDIATE')
        for id_,data in db.execute('SELECT id,record FROM tests').fetchall():
            r=json.loads(data)
            if group(r)==group(rec) and r['stamp']==rec['stamp']:
                r['superseded']=id_!=token
                save(db,r)


def remove_all():
    with closing(connect()) as db, db:
        db.execute('DELETE FROM tests')
