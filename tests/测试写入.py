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


def 格式(files, cell):
    styles = files['xl/styles.xml']
    xf = styles.find('{*}cellXfs')[int(cell.get('s'))]
    return styles.find(f".//{{*}}numFmt[@numFmtId='{xf.get('numFmtId')}']").get('formatCode')


class 写入测试(unittest.TestCase):
    def setUp(self):
        self.assertTrue(hasattr(m, '写入工作簿'), '缺少 OOXML 写入')

    def test_日期序号与格式(self):
        q = 请求()
        dates = [('2026-06-30',46203),('2026/6/5',46178),('20260630',46203),
                 ('2026-6-5',46178),('2026/06/05',46178),('2024-2-29',45351),
                 ('1900-01-01',1),('1900-02-28',59),('1900-03-01',61)]
        q['sources'][0].update(columns=[dict(key='d',label='日期',type='date')],
                               rows=[[s] for s,_ in dates])
        files = 生成(q)
        sheet = files['xl/worksheets/sheet1.xml']
        for i,(s,n) in enumerate(dates,3):
            cell = sheet.find(f".//{{*}}c[@r='A{i}']")
            self.assertEqual((cell.get('t','n'),cell.findtext('{*}v')),('n',str(n)),s)
            self.assertEqual(格式(files,cell),'yyyy-mm-dd')
            xf = files['xl/styles.xml'].find('{*}cellXfs')[int(cell.get('s'))]
            self.assertEqual((xf.get('fontId'),xf.get('borderId')),('0','1'))

    def test_期间非法日期与空白(self):
        q = 请求()
        texts = ['202606','2026年调整期','1899-12-31','2026-02-30','1900-02-29',
                 '2026-6/5','2026-W23-5','20260630 ','=1+2']
        q['sources'][0].update(columns=[dict(key='d',label='日期',type='date')],
                               rows=[[s] for s in texts+[None,'']])
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        with ZipFile(out['file']) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        cells = sheet.findall('.//{*}c')[2:]
        for cell,s in zip(cells[:-2],texts,strict=True):
            self.assertEqual((cell.get('t'),''.join(cell.itertext())),('inlineStr',s))
        for cell in cells[-2:]:
            self.assertEqual(len(cell),0)

    def test_整数数量排除超限文本且其他列格式独立(self):
        q = 请求()
        types = ['quantity','price','ratio','amount','code','text']
        q['sources'][0].update(columns=[dict(key=t,label=t,type=t) for t in types],
            rows=[[n,5,'0.125','1.2345','0012','=1+2'] for n in
                  (0,5,1234,-50,'5.00',None,'','1234567890123456.25')])
        files = 生成(q)
        sheet = files['xl/worksheets/sheet1.xml']
        for i in range(3,8):
            self.assertEqual(格式(files,sheet.find(f".//{{*}}c[@r='A{i}']")),'#,##0')
        self.assertEqual([格式(files,sheet.find(f".//{{*}}c[@r='{c}3']")) for c in 'BCD'],
                         ['#,##0.00#############','0.00%','#,##0.0000'])
        for addr,s in [('E3','0012'),('F3','=1+2'),('A10','1234567890123456.25')]:
            cell = sheet.find(f".//{{*}}c[@r='{addr}']")
            self.assertEqual((cell.get('t'),''.join(cell.itertext())),('inlineStr',s))

    def test_末行小数影响整列数量(self):
        q = 请求()
        q['sources'][0].update(columns=[dict(key='qty',label='数量',type='quantity')],
                               rows=[[5],['5.00'],['5.25123']])
        files = 生成(q)
        sheet = files['xl/worksheets/sheet1.xml']
        for i in range(3,6):
            cell = sheet.find(f".//{{*}}c[@r='A{i}']")
            self.assertEqual(格式(files,cell),'#,##0.00#############')
        self.assertEqual(cell.findtext('{*}v'),'5.25123')

    def test_数量合计沿用数量格式(self):
        for n,total,fmt in [('5.00','11.00','#,##0'),('5.125','11.125','#,##0.00#############')]:
            with self.subTest(n=n):
                q = 请求()
                q['sources'][0].update(columns=[dict(key='n',label='数量',type='quantity')],
                                       rows=[[n],[6]])
                q['sheets'][0]['calculations'] = [dict(id='sum',label='合计',op='total',
                                                       inputs=[dict(source='a',key='n')])]
                files = 生成(q)
                cell = files['xl/worksheets/sheet1.xml'].find(".//{*}c[@r='B6']")
                self.assertEqual((cell.findtext('{*}v'),格式(files,cell)),(total,fmt))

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
