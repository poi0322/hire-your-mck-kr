"""Run with python -m unittest -v test_kr. Only synthetic documents are used."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from docx import Document
from openpyxl import Workbook, load_workbook
from pptx import Presentation

from company_docs import HERE, private_path, search
from mck_kr import validate
from renderer.korean import font


class TestKR(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.work = Path(tmp.name)
        self.spec = json.loads((HERE / 'example-kr.json').read_text(encoding='utf-8'))

    def check(self):
        src = self.work / 'test.json'
        src.write_text(json.dumps(self.spec, ensure_ascii=False), encoding='utf-8')
        return subprocess.run([sys.executable, '-X', 'utf8', str(HERE/'tools/spec/check.py'), str(src)],
                              text=True, encoding='utf-8', capture_output=True)

    def test_currency(self):
        self.spec['data_points'][0]['excerpt'] = '2022년 온라인 매출 60,000만 원'
        result = self.check()
        self.assertEqual(result.returncode, 0, result.stdout)
        self.spec['data_points'][0]['excerpt'] = '2022년 온라인 매출 6만 원'
        result = self.check()
        self.assertEqual(result.returncode, 1)
        self.assertIn('V-01', result.stdout)

    def test_long_title(self):
        self.spec['slides'][0]['lead_message']['text'] = '한글 제목이 너무 깁니다 ' * 15
        result = self.check()
        self.assertIn('A-03', result.stdout)
        self.assertEqual(result.returncode, 1)

    def test_internal_evidence(self):
        validate(self.spec)
        self.spec['sources'][0]['url'] = 'https://example.com'
        with self.assertRaises(ValueError):
            validate(self.spec)
        self.spec['sources'][0].pop('url')
        self.spec['data_points'][0].pop('locator')
        with self.assertRaises(ValueError):
            validate(self.spec)

    def test_paths(self):
        with self.assertRaises(ValueError):
            private_path(HERE/'internal')
        (self.work/'output').mkdir()
        (self.work/'output'/'result.txt').write_text('기밀', encoding='utf-8')
        (self.work/'.hidden.md').write_text('기밀', encoding='utf-8')
        try:
            (self.work/'alias.txt').symlink_to(self.work/'.hidden.md')
        except OSError:
            pass
        self.assertFalse(list(search(self.work, '기밀')))

    def test_lookup(self):
        w = Workbook()
        w.active.title = '월별'
        w.active.append(['매출', 0])
        w.save(self.work/'ledger.xlsx')
        doc = Document()
        doc.add_paragraph('매출 자료')
        doc.save(self.work/'note.docx')
        (self.work/'note.csv').write_text('매출,123', encoding='cp949')
        with ZipFile(self.work/'note.hwpx', 'w') as z:
            z.writestr('Contents/section0.xml', '<p xmlns="urn:example"><t>매출액</t></p>')
        hits = list(search(self.work, '매출'))
        self.assertEqual(len(hits), 4)
        self.assertIn('월별!1행', [hit['locator'] for hit in hits])
        self.assertEqual(len(list(search(self.work, '매출', limit=1))), 1)

    def test_office(self):
        out = self.work/'output'
        cmd = [sys.executable, str(HERE/'mck_kr.py'), str(HERE/'example-kr.json'), '--out', str(out)]
        subprocess.run(cmd, check=True, capture_output=True)
        self.assertNotEqual(subprocess.run(cmd, capture_output=True).returncode, 0)
        ppt = out/'example-kr.pptx'
        slide = Presentation(ppt).slides[0]
        self.assertTrue(any(s.has_chart for s in slide.shapes))
        self.assertIn(font(), slide._element.xml)
        self.assertIn('a:ea', slide._element.xml)
        self.assertIn('ko-KR', slide._element.xml)
        self.assertTrue(list(search(out, '온라인')))
        wb = load_workbook(out/'example-kr-sources.xlsx')
        self.assertEqual(wb['계산식']['C7'].value, '=C5+C6')
        self.assertEqual(wb['출처']['B2'].value, '가상 매출원장')
        self.assertIn('온라인', (out/'example-kr.md').read_text(encoding='utf-8'))


if __name__ == '__main__':
    unittest.main()
