import json
import re
import subprocess
import sys
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile
from tests.样本 import 请求
from tests.测试规划 import 公式请求
from scripts import 查账表格导出 as m


def 执行(q):
    p = subprocess.run([sys.executable,'-B','-S','-X','utf8','scripts/查账表格导出.py'],
                       input=json.dumps(q,ensure_ascii=False).encode(),capture_output=True)
    return p.returncode, json.loads(p.stdout)


class 回读测试(unittest.TestCase):
    def setUp(self):
        self.assertTrue(hasattr(m,'只读核验'), '缺少独立回读核验')

    def test_日期序号与样式篡改(self):
        q = 请求()
        q['sources'][0].update(columns=[dict(key='d',label='日期',type='date')],
                               rows=[['2026/6/5'],['1900-02-28'],['202606']])
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        path = Path(q['target'])
        m.写入工作簿(plan,path)
        m.只读核验(path,records,plan)
        with ZipFile(path) as z:
            parts = {k:z.read(k) for k in z.namelist()}
        sheet = 'xl/worksheets/sheet1.xml'
        style = re.search(b'<c r="A3" s="[0-9]+"',parts[sheet])[0]
        for part,old,new in [(sheet,b'<v>46178</v>',b'<v>46179</v>'),
                             (sheet,b'<v>59</v>',b'<v>60</v>'),
                             (sheet,style,b'<c r="A3" s="0"'),
                             ('xl/styles.xml',b'yyyy-mm-dd',b'General'),
                             ('xl/workbook.xml',b'<sheets>',b'<workbookPr date1904="1"/><sheets>'),
                             (sheet,b'202606',b'202607')]:
            with self.subTest(new=new):
                self.assertIn(old,parts[part])
                bad = Path(请求()['target'])
                with ZipFile(bad,'x') as z:
                    for name,data in parts.items():
                        z.writestr(name,data.replace(old,new,1) if name==part else data)
                with self.assertRaises(ValueError):
                    m.只读核验(bad,records,plan)

    def test_账龄按两个日期相减(self):
        from xml.etree import ElementTree as ET
        q = 请求()
        q['sources'][0].update(columns=[dict(key=k,label=k,type='date') for k in ('起始','截止')],
                               rows=[['2026/6/5','20260630']])
        q['sheets'][0]['calculations'] = [dict(id='days',label='账龄天数',op='difference',
            inputs=[dict(source='a',key=k) for k in ('截止','起始')])]
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        with ZipFile(out['file']) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        cell = sheet.find(".//{*}c[@r='B5']")
        self.assertEqual((cell.findtext('{*}f'),cell.findtext('{*}v')),('B3-A3','25'))
        q['target'] = 请求()['target']
        q['sources'][0]['rows'][0][0] = '202606'
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        with ZipFile(out['file']) as z:
            self.assertNotIn(b'<f>',z.read('xl/worksheets/sheet1.xml'))

    def test_直传真实文件及独立来源(self):
        q = 请求()
        with patch('subprocess.run',side_effect=AssertionError('纯直传不得查账')):
            result = m.执行导出(q)
        self.assertEqual((result['status'],result['verified']),('ok',True))
        path = Path(result['file'])
        before = path.read_bytes()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        m.只读核验(path,records,plan)
        q['sources'][0]['rows'][0][2] = '9.99'
        with self.assertRaisesRegex(ValueError,'C3'):
            m.只读核验(path,[m.规范直传(q['sources'][0])],plan)
        self.assertEqual(before,path.read_bytes())

    def test_管道返回与退出码(self):
        q = 请求()
        code, out = 执行(q)
        self.assertEqual((code,out['status'],out['file']),(0,'ok',q['target']))
        self.assertEqual(set(out), {'status','file','items','verified','timingMs'})
        self.assertEqual(out['timingMs']['fetch'],0)
        self.assertEqual(out['timingMs']['csvRead'],0)
        before = Path(out['file']).read_bytes()
        code, bad = 执行(q)
        self.assertEqual((code,bad['file'],bad['verified']),(1,None,False))
        self.assertEqual(before,Path(out['file']).read_bytes())

    def test_空失败与行数不符(self):
        for fields,want in [({'rows':[]},'empty'),({'expected':2},'error'),
                            (dict(status='failed',rows=[],reason='失败'),'error')]:
            q = 请求()
            q['sources'][0].update(fields)
            code,out = 执行(q)
            self.assertEqual((code,out['status'],out['file'],out['verified']),
                             (0 if want=='empty' else 1,want,None,False))
            self.assertFalse(Path(q['target']).exists())

    def test_部分完成与说明页(self):
        q = 请求()
        a = q['sources'][0]
        q['sources'] += [a|dict(id='b',rows=[]),a|dict(id='c',rows=[],status='failed',reason='占用')]
        q['sheets'][0]['sources'] += ['b','c']
        code,out = 执行(q)
        self.assertEqual((code,out['status'],out['verified']),(2,'partial',True))
        self.assertEqual([i['written'] for i in out['items']],[1,0,0])
        with ZipFile(out['file']) as z:
            data = z.read('xl/worksheets/sheet1.xml').decode()
            for word in ('占用','empty','部分完成'):
                self.assertIn(word,data)

    def test_文本空值零和超限回读(self):
        q = 请求()
        q['sources'][0]['rows'] = [['012', ' 甲 & <乙>\r\n_x000A_ =1+1 ',None],
            ['013','\x01','0'],['014','','1234567890123456'],['015','甲A','']]
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out['items'])

    def test_失败不宣告成功(self):
        for func,ex in [('写入工作簿',OSError('空间不足')),('只读核验',ValueError('核验不符'))]:
            q = 请求()
            with patch.object(m,func,side_effect=ex):
                out = m.执行导出(q)
            self.assertEqual((out['status'],out['file'],out['verified']),('error',None,False))

    def test_错误样本必须检出(self):
        q = 公式请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        path = Path(q['target'])
        m.写入工作簿(plan,path)
        m.只读核验(path,records,plan)
        with ZipFile(path) as z:
            parts = {k:z.read(k) for k in z.namelist()}
        sheet = 'xl/worksheets/sheet1.xml'
        rel = 'xl/_rels/workbook.xml.rels'
        data = parts[sheet]
        i = data.index(b'<row r="3"')
        j = data.index(b'</row>',i)+6
        k = data.index(b'</row>',j)+6
        cases = [(sheet,data[i:j],b''),(sheet,data[i:k],data[j:k]+data[i:j]),
                 (sheet,b'<v>40</v>',b'<v>41</v>'),(sheet,b'SUM(C3:C5)',b'SUM(C3:C4)'),
                 (sheet,b'<v>200</v>',b'<v>201</v>'),(sheet,b'<worksheet ',b'<worksheet x:y="1" '),
                 (sheet,b'<c r="A3" s="',b'<c r="A3" s="999'),
                 (rel,b'worksheets/sheet1.xml',b'wrong.xml'),(rel,b'<Relationship ',b'<Relationship TargetMode="External" ')]
        for part,old,new in cases:
            with self.subTest(old=old[:40]):
                self.assertIn(old,parts[part])
                bad = Path(请求()['target'])
                with ZipFile(bad,'x') as z:
                    for name,content in parts.items():
                        z.writestr(name,content.replace(old,new,1) if name==part else content)
                with self.assertRaises(ValueError):
                    m.只读核验(bad,records,plan)

    def test_未适配来源和非法请求不得误报(self):
        q = 请求()
        q.update(exe=r'D:\工具\超级小账套.exe')
        q['sources'] = [dict(id='a',type='cli',book=r'D:\甲.auditbook',
            steps=[dict(op='query',a=dict(q=dict(page='序时账')))],scope='filtered',basis='原值',unit='元')]
        for obj in (q,{},dict(q,version=3)):
            code,out = 执行(obj)
            self.assertEqual((code,out['status'],out['file']),(1,'error',None))


    def test_循环小数仍为联动公式(self):
        q = 公式请求()
        q['sources'][0]['rows'][1][2] = '80'
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        from xml.etree import ElementTree as ET
        with ZipFile(out['file']) as z:
            p = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        self.assertIn('B7/B9',p.findtext(".//{*}c[@r='B12']/{*}f",default=''))

    def test_不得按行数误判来源(self):
        q = 请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        path = Path(q['target'])
        m.写入工作簿(plan,path)
        records[0]['rows'].append(('2','漏行',None))
        records[0].update(expected=2,read=2)
        with self.assertRaises(ValueError):
            m.只读核验(path,records,plan)

    def test_对照原始汇总口径(self):
        q = 请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        path = Path(q['target'])
        m.写入工作簿(plan,path)
        records[0]['meta']['period'] = '202612'
        with self.assertRaises(ValueError):
            m.只读核验(path,records,plan)

    def test_交付失败不虚报写入数(self):
        q = 请求()
        with patch.object(m,'写入工作簿',side_effect=OSError('空间不足')):
            out = m.执行导出(q)
        self.assertFalse(out['items'][0]['written'])

    def test_无关字段或脚本错误不穿透管道(self):
        q = 请求()
        q['sheets'][0]['title'] = 123
        code,out = 执行(q)
        self.assertEqual((code,out['status'],out['file']),(1,'error',None))
        self.assertFalse(Path(q['target']).exists())


    def test_不同级次不可全列求和(self):
        q = 公式请求()
        a = q['sources'][0]
        a['columns'][0] = dict(key='level',label='科目级次',type='code')
        a['meta']['basis'] = '科目余额'
        a['rows'] = [['1','父','100'],['2','子','40'],['2','子','60']]
        q['sheets'][0]['calculations'] = [q['sheets'][0]['calculations'][2]]
        result = m.执行导出(q)
        self.assertEqual((result['status'],result['file']), ('error',None))

    def test_横向跨账明细保持原值(self):
        q = 请求()
        a = q['sources'][0]
        a['rows'] = [['1','甲',100],['2','甲',1]]
        b = a | dict(id='b',meta=a['meta']|dict(org='乙'),rows=[['2','乙',7],['1','乙',-80]])
        q['mode'] = 'compare'
        q['sources'].append(b)
        q['sheets'][0].update(kind='comparison',sources=['a','b'],matchKeys=['code'])
        records = [m.规范直传(s) for s in q['sources']]
        plan = m.规划工作簿(q,records)
        target = Path(q['target'])
        m.写入工作簿(plan,target)
        m.只读核验(target,records,plan)
        records[1]['rows'].append(('3','丙',None))
        with self.assertRaises(ValueError):
            m.只读核验(target,records,plan)

    def test_全部超限静态合计不丢小数(self):
        q = 公式请求()
        q['sources'][0]['rows'][0][2] = '1234567890123456.0001'
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        with ZipFile(out['file']) as z:
            self.assertIn(b'1234567890123616.0001',z.read('xl/worksheets/sheet1.xml'))

    def test_缺组不当作零值(self):
        q = 公式请求()
        q['sheets'][0]['calculations'][0]['inputs'][0]['group'] = {'memo':'未命中'}
        q['sheets'][0]['calculations'][0]['inputs'].append(dict(source='a',key='amt',group={'memo':'乙'}))
        p = m.规划工作簿(q, [m.规范直传(q['sources'][0])])
        self.assertFalse(p['sheets'][0]['formulas'][0]['expr'])

    def test_缺少重算标记(self):
        q = 公式请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        target = Path(q['target'])
        m.写入工作簿(plan,target)
        bad = Path(请求()['target'])
        with ZipFile(target) as z, ZipFile(bad,'x') as out:
            for key in z.namelist():
                out.writestr(key,z.read(key).replace(b'fullCalcOnLoad="1"',b'fullCalcOnLoad="0"'))
        with self.assertRaises(ValueError):
            m.只读核验(bad,records,plan)
