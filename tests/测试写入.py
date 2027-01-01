import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from tests.样本 import 请求
from tests.测试规划 import 规划, 公式请求
from scripts import 查账表格导出 as m


def 生成(q):
    path = Path(q['target'])
    m.写入工作簿(规划(q), path)
    with ZipFile(path) as z:
        if z.testzip():
            raise ValueError('压缩包损坏')
        return {k: ET.fromstring(z.read(k)) for k in z.namelist()}


class 写入测试(unittest.TestCase):
    def setUp(self):
        self.assertTrue(hasattr(m, '写入工作簿'), '缺少 OOXML 写入')

    def test_双字体数字和冻结(self):
        files = 生成(请求())
        s = files['xl/worksheets/sheet1.xml']
        self.assertEqual(s.find('.//{*}pane').get('ySplit'), '2')
        self.assertEqual(s.find('.//{*}sheetView').get('showGridLines'), '0')
        self.assertEqual(s.find('{*}autoFilter').get('ref'), 'A2:C3')
        cell = s.find(".//{*}c[@r='B3']")
        self.assertEqual({x.get('val') for x in cell.findall('.//{*}rFont')}, {'微软雅黑','Times New Roman'})
        self.assertEqual(''.join(cell.itertext()),'甲公司 ABC 001号')
        self.assertEqual(s.find(".//{*}c[@r='C3']/{*}v").text, '-4.1250')
        theme = files['xl/theme/theme1.xml']
        self.assertEqual(theme.find('.//{*}minorFont/{*}latin').get('typeface'),'Times New Roman')
        styles = files['xl/styles.xml']
        colors = {x.get('rgb') for x in styles.iter()}
        for color in ('FF1F4E79','FFD6E4F0','FF163A5E','FF000000','FFD9D9D9'):
            self.assertIn(color,colors)

    def test_长表切换(self):
        q = 请求()
        q['sources'][0]['rows'] *= 10001
        s = 生成(q)['xl/worksheets/sheet1.xml']
        self.assertIsNone(s.find('.//{*}rFont'))
        self.assertEqual(''.join(s.find(".//{*}c[@r='B10003']").itertext()),'甲公司 ABC 001号')

    def test_重名不覆盖(self):
        q = 请求()
        path = Path(q['target'])
        p = 规划(q)
        with path.open('xb') as f:
            f.write(b'original')
        with self.assertRaises(FileExistsError):
            m.写入工作簿(p, path)
        self.assertEqual(path.read_bytes(),b'original')

    def test_特殊文本与超限(self):
        q = 请求()
        q['sources'][0]['rows'] = [['001','=1+2 & <甲>\n "_x000A_" ','1234567890123456']]
        s = 生成(q)['xl/worksheets/sheet1.xml']
        self.assertIsNone(s.find('.//{*}f'))
        self.assertEqual(''.join(s.find(".//{*}c[@r='C3']").itertext()),'1234567890123456')
        self.assertIn('_x005F_', ''.join(s.itertext()))

    def test_打印与公式缓存(self):
        q = 公式请求()
        q['sheets'][0].update(title='汇总',subtitle='核对',notes=['注释'])
        files = 生成(q)
        s = files['xl/worksheets/sheet1.xml']
        self.assertEqual(s.find('{*}autoFilter').get('ref'), 'A4:C7')
        self.assertEqual(s.find(".//{*}c[@r='B11']/{*}f").text,'SUM(C5:C7)')
        self.assertEqual(s.find(".//{*}c[@r='B11']/{*}v").text,'200')
        book = files['xl/workbook.xml']
        self.assertEqual(book.find('{*}calcPr').get('fullCalcOnLoad'),'1')
        self.assertEqual({n.get('name') for n in book.findall('.//{*}definedName')},
                         {'_xlnm.Print_Area','_xlnm.Print_Titles','_xlnm._FilterDatabase'})
        self.assertIsNotNone(s.find('{*}pageSetup'))

    def test_超长拒绝不截断(self):
        q = 请求()
        q['sources'][0]['rows'][0][1] = '长'*32768
        with self.assertRaisesRegex(ValueError, 'B3'):
            生成(q)
        self.assertFalse(Path(q['target']).exists())
