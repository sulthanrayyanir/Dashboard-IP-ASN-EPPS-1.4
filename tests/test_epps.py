"""Run: python -m unittest discover -s tests -v"""
from io import BytesIO
from pathlib import Path
import json
import os
import random
import tempfile
import unittest
from unittest.mock import patch
from openpyxl import load_workbook
from epps import history, reader, scoring

HERE = Path(__file__).parent
DATA = HERE / 'Contoh_Anonim.xlsx'


def read(which='Respons baru'):
    return reader.open_data(DATA.read_bytes(), DATA.name, which)


class EPPS(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        env = patch.dict(os.environ, EPPS_DATA_DIR=folder.name)
        env.start()
        self.addCleanup(env.stop)
        self.records, self.issues = reader.parse(*read(), DATA.name, 'Respons baru')

    def test_reference(self):
        # Values from recalculated anonymous copies of both Poltek mappings.
        comparisons = json.loads((HERE/'pembanding.json').read_text())
        self.assertEqual(len(comparisons), 56)
        for name, expected in comparisons.items():
            mode, n, sex = name.split('_')
            i = int(n)
            rng = random.Random(i)
            answers = [1 if i==0 else 2 if i==1 else rng.choice((1,2)) for _ in range(225)]
            out = scoring.calculate(answers, sex, 'matrix' if mode=='urut' else 'prpn')
            self.assertEqual([list(row.values())[1:] for row in out['scales']]+[out['con']],expected,name)

    def test_latest_incomplete(self):
        self.assertEqual(len(self.issues),1)
        self.assertEqual(history.ingest(self.records[::-1],'matrix'),4)
        self.assertEqual(history.ingest(self.records,'matrix'),0)
        current = history.latest()
        self.assertEqual(len(current),3)
        self.assertEqual(current[0]['name'],'Simulasi Dua')
        self.assertEqual(history.status(current[0]),'Belum lengkap')
        with self.assertRaises(ValueError):
            scoring.export(current[0],'matrix')

    def test_identity_and_conflict(self):
        r = self.records[0]
        variants = [dict(r,**{k:v}) for k,v in [('name','Nama B'),('sex','P'),('birth','1990-05-05'),('education','D3')]]
        history.ingest([r]+variants,'matrix')
        self.assertEqual(len(history.latest()),5)
        conflict = dict(r,answers=[1]*225)
        history.ingest([conflict],'matrix')
        c = next(t for t in history.latest() if 'conflict' in t)
        with self.assertRaises(ValueError):
            scoring.export(c,'matrix')
        history.resolve(c,c['conflict'][-1]['id'])
        self.assertFalse(any('conflict' in t for t in history.latest()))

    def test_old(self):
        old,_ = reader.parse(*read('Respons lama'),DATA.name,'Respons lama')
        history.ingest(old+[dict(old[0],line=100)],'matrix')
        self.assertEqual(len(history.latest()),2)
        token = history.latest()[0]['id']
        for sex in ['L','P']:
            history.change_sex(token,sex,'matrix')
            a,b=history.latest()
            self.assertEqual((a['sex'],b['sex']),(sex,''))
            sheet=load_workbook(BytesIO(scoring.export(a,'matrix')[1])).active
            self.assertEqual(sheet['M4'].value,scoring.SEX[sex])
            self.assertIsNone(sheet['S4'].value)
            self.assertIsNone(sheet['D5'].value)

    def test_export(self):
        self.assertEqual(history.preference(),'matrix')
        history.preference('prpn')
        self.assertEqual(history.preference(),'prpn')
        for mode in scoring.MODES:
            r=dict(self.records[0],name='=1+1')
            fn,payload = scoring.export(r,mode)
            out=load_workbook(BytesIO(payload))
            self.assertEqual(out.sheetnames,['EPPS'])
            s = out.active
            self.assertEqual(s['C4'].value,'=1+1')
            self.assertEqual(s['C4'].data_type,'s')
            self.assertIn(scoring.MODES[mode],s['A24'].value)
            self.assertEqual(s['AL25'].value,210)
            self.assertEqual(s['S4'].value,35)
            self.assertEqual(s['D5'].value,'S1')
            self.assertEqual(s['V13'].value,'ab'[r['answers'][125 if mode=='matrix' else 145]-1])
            self.assertTrue(fn.endswith('.xlsx'))

    def test_header(self):
        rows,epoch=read()
        rows=[tuple(reversed(r)) for r in rows]
        parsed,_=reader.parse(rows,epoch,'r','a')
        self.assertEqual(parsed[0]['answers'],self.records[0]['answers'])
        duplicate=[r+('Soal 75' if i==0 else 1,) for i,r in enumerate(rows)]
        with self.assertRaises(ValueError):
            reader.parse(duplicate,epoch,'r','a')
        parsed,_=reader.parse(duplicate,epoch,'r','a',{75:len(rows[0])})
        self.assertEqual(parsed[0]['answers'][74],1)
        with self.assertRaises(ValueError):
            reader.parse([r[1:] for r in rows],epoch,'r','a')

if __name__=='__main__':
    unittest.main()
