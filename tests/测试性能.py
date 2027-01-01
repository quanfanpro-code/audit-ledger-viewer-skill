import unittest
from tests.基准验收 import 判定耗时, 构造样本, 公式样本
from scripts import 查账表格导出 as m


class 性能测试(unittest.TestCase):
    def test_五秒目标和八秒上限(self):
        for n,ms,want in [(1000,200,'达标'),(1000,201,'超时'),(10000,1000,'达标'),
                          (10000,1001,'超时'),(100000,5000,'达标'),(100000,8000,'上限内'),
                          (100000,8001,'超时')]:
            self.assertEqual(判定耗时(n,ms),want)

    def test_基准明细与精度(self):
        q = 构造样本(1000)
        src = q['sources'][0]
        self.assertEqual((len(src['rows']),len(src['columns'])),(1000,10))
        self.assertEqual(src['rows'][-1][8],'0.0001')
        self.assertTrue(m.执行导出(q)['verified'])

    def test_真实联动样本(self):
        q = 公式样本()
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        self.assertEqual(q['sources'][0]['rows'][1][2],'60')


    def test_Excel筛选名称只覆盖明细(self):
        from xml.etree import ElementTree as ET
        from zipfile import ZipFile
        q = 公式样本()
        out = m.执行导出(q)
        with ZipFile(out['file']) as z:
            book = ET.fromstring(z.read('xl/workbook.xml'))
            name = book.find(".//{*}definedName[@name='_xlnm._FilterDatabase']")
            self.assertIsNotNone(name)
            self.assertEqual(name.text, "'明细'!$A$2:$C$5")
            self.assertEqual(name.get('hidden'), '1')


    def test_筛选与合计有空行分隔(self):
        from xml.etree import ElementTree as ET
        from zipfile import ZipFile
        out = m.执行导出(公式样本())
        with ZipFile(out['file']) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        self.assertIsNone(sheet.find(".//{*}row[@r='6']/{*}c"))
        self.assertEqual(sheet.findtext(".//{*}c[@r='B7']/{*}f"),'SUM(C3:C4)')
