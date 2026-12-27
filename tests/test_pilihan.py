"""Regression tests for the operator's participant and sex controls."""
import os
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook
from streamlit.testing.v1 import AppTest
from streamlit.runtime.memory_media_file_storage import MemoryMediaFileStorage

from epps import history, reader, scoring

ROOT = Path(__file__).resolve().parents[1]
SAMPLE = ROOT / 'tests' / 'Contoh_Anonim.xlsx'


class PilihanNorma(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        env = patch.dict(os.environ, EPPS_DATA_DIR=folder.name)
        env.start()
        self.addCleanup(env.stop)
        self.downloads = {}
        original = MemoryMediaFileStorage.load_and_get_id

        def capture(storage, path_or_data, mimetype, kind, filename=None):
            key = original(storage, path_or_data, mimetype, kind, filename)
            if filename and filename.endswith('.xlsx'):
                self.downloads[key] = path_or_data
            return key

        spy = patch.object(MemoryMediaFileStorage, 'load_and_get_id', capture)
        spy.start()
        self.addCleanup(spy.stop)
        self.app = AppTest.from_file(str(ROOT/'app.py'), default_timeout=45)

    def open_menu(self):
        self.app.run()
        self.app.radio(key='main_menu').set_value('🧮 Skoring Tes EPPS').run()
        self.ok()

    def ok(self):
        self.assertFalse(self.app.exception)
        self.assertFalse(self.app.error)

    def check_excel(self, token, sex):
        a = self.app
        a.radio(key='ep_sex_'+token).set_value(sex).run()
        self.ok()
        self.assertEqual(a.selectbox(key='ep_picker').value,token)
        self.assertEqual(a.radio(key='ep_sex_'+token).value,sex)
        self.assertEqual(len(a.download_button),1)
        self.assertEqual(a.download_button[0].label,'Ekspor Excel')
        download = a.download_button[0]
        data = next(data for key,data in self.downloads.items() if key in download.proto.url)
        sheet = load_workbook(BytesIO(data),data_only=True).active
        record = next(t for t in history.latest() if t['id']==token)
        self.assertEqual(record['sex'],sex)
        self.assertEqual(sheet['M4'].value,scoring.SEX[sex])
        self.assertEqual(sheet['C4'].value,record['name'])
        result = scoring.calculate(record['answers'],sex,history.preference())
        frame = next(d.value for d in a.dataframe if 'Skala' in d.value.columns)
        self.assertEqual(len(frame),15)
        for i,r in enumerate(scoring.RULES['rows']):
            for k,col in [('Sum','AL'),('Inter','AM'),('Intra','AN')]:
                self.assertEqual(sheet[f'{col}{r}'].value,result['scales'][i][k])
                self.assertEqual(str(frame.iloc[i][k]),str(result['scales'][i][k]))
        download.click().run()
        self.ok()

    def test_multi_legacy(self):
        records,_=reader.parse(*reader.open_data(SAMPLE.read_bytes(), SAMPLE.name,'Respons lama'),
                               SAMPLE.name,'Respons lama')
        history.ingest([dict(records[0],name='Peserta '+str(i),line=i+2) for i in range(4)],'matrix')
        self.open_menu()
        a=self.app
        ids=[r['id'] for r in history.latest()]
        self.assertEqual(a.selectbox(key='ep_picker').value,ids[0])
        self.assertIsNone(a.radio(key='ep_sex_'+ids[0]).value)
        self.assertFalse(a.download_button)
        a.selectbox(key='ep_filter').set_value('Pilih jenis kelamin').run()
        a.selectbox(key='ep_picker').set_value(ids[2]).run()
        self.check_excel(ids[2],'L')
        self.assertEqual(a.selectbox(key='ep_filter').value,'Semua status')
        self.check_excel(ids[2],'P')
        a.selectbox(key='ep_picker').set_value(ids[1]).run()
        self.assertIsNone(a.radio(key='ep_sex_'+ids[1]).value)
        self.assertFalse(a.download_button)
        a.text_input(key='ep_search').set_value('Peserta 2').run()
        self.assertEqual(a.radio(key='ep_sex_'+ids[2]).value,'P')
        self.assertEqual(sum(bool(t['sex']) for t in history.latest()),1)

    def test_form_and_incomplete(self):
        records,_=reader.parse(*reader.open_data(SAMPLE.read_bytes(), SAMPLE.name,'Respons baru'),
                               SAMPLE.name,'Respons baru')
        history.ingest(records,'matrix')
        self.open_menu()
        a=self.app
        a.text_input(key='ep_search').set_value('Simulasi Satu').run()
        token=a.selectbox(key='ep_picker').value
        self.assertEqual(a.radio(key='ep_sex_'+token).value,'L')
        self.check_excel(token,'P')
        a.radio(key='ep_mode').set_value('prpn').run()
        self.check_excel(token,'L')
        a.text_input(key='ep_search').set_value('Simulasi Dua').run()
        token=a.selectbox(key='ep_picker').value
        a.radio(key='ep_sex_'+token).set_value('L').run()
        self.ok()
        self.assertFalse(a.download_button)
        self.assertTrue(any('Soal 3 belum dijawab' in w.value for w in a.warning))
