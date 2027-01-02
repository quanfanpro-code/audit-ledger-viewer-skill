import json
import unittest
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch
from tests.样本 import 请求


class 契约(unittest.TestCase):
    def test_联调_真实程序只读回归(self):
        import os
        from hashlib import file_digest
        from scripts import 查账表格导出 as m
        if not os.getenv('AUDIT_CLI') or not os.getenv('AUDIT_BOOK'):
            self.skipTest('需指定 AUDIT_CLI 和含原表、辅助、序时账的只读副本 AUDIT_BOOK')
        exe,book = Path(os.environ['AUDIT_CLI']),Path(os.environ['AUDIT_BOOK'])
        def digest():
            with book.open('rb') as f:
                return file_digest(f,'sha256').digest()
        self.addCleanup(self.assertEqualDigest,book,digest())
        help_data = m.检查程序(exe)
        self.assertEqual(set(help_data['agingFields']),m.账龄字段)
        self.assertEqual(set(help_data['agingTrialFields']),m.账龄试算字段)
        self.assertEqual(set(help_data['agingViews']),m.账龄视图|{'status'})
        def read(*steps):
            return m._取数(exe,str(book),list(steps))
        def query(page,**kw):
            return dict(op='query',a=dict(q=dict(page=page,**kw)))
        page = dict(op='page',a=dict(index=0))
        info,dims,original,journal,entries = read(dict(op='info'),dict(op='multiDimAccounts'),
                dict(op='originalList'),query('序时账'),page)
        self.assertTrue(info['hasSources'] and dims and original)
        self.assertEqual(len(entries['rows']),min(512,journal['count']))
        voucher = next(r['voucherKey'] for r in entries['rows'] if r.get('voucherKey'))
        steps = []
        for title in ['余额','明细','辅助余额','辅助明细','体检','凭证']:
            filters = dict(voucher=voucher) if title=='凭证' else {}
            steps.extend([query(title,**filters),page])
        for i,part in enumerate(read(*steps)):
            if i%2==0:
                count = part['count']
                self.assertGreater(count,0)
            else:
                self.assertEqual(len(part['rows']),min(512,count))
        year = info['end']//100
        orig,report,audit = read(dict(op='originalRows',a=dict(id=int(original[0][0]),offset=0)),
            dict(op='reports',a={'from':year*100+1,'to':info['end'],'reclass':False}),dict(op='auditOverview'))
        self.assertTrue(orig['rows'] and report['balance'] and report['income'] and 'groups' in audit)
        q = 请求()
        src = dict(id='a',type='cli',book=str(book),scope='result',basis='明确临时试算',unit='元',
            steps=[dict(op='agingTrial',a=dict(startDate=f"{info['start']//100}-01-01",
                cutoffDate=f"{year}-12-31",includeBills=False,limitsDays=[365,730,1095,1460,1825])),
                dict(op='aging',a=dict(view='reconcile',source='trial',all=True))])
        out = m.执行导出(q | dict(exe=str(exe),sources=[src]))
        self.assertEqual((out['status'],out['verified']),('ok',True))

    def assertEqualDigest(self,book,before):
        from hashlib import file_digest
        with book.open('rb') as f:
            self.assertEqual(before,file_digest(f,'sha256').digest())


    def test_联调_原账核对附表回读与空值(self):
        from scripts import 查账表格导出 as m
        from tests.样本 import 原账响应,帮助
        from tests.测试取数 import 混合,账龄来源
        from zipfile import ZipFile
        import xml.etree.ElementTree as ET
        q = 混合() | dict(sources=[账龄来源(view='reconcile')],sheets=[dict(name='原账',kind='detail',sources=['g'])])
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=原账响应):
            out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        with ZipFile(out['file']) as z:
            names = [s.get('name') for s in ET.fromstring(z.read('xl/workbook.xml')).findall('.//{*}sheet')]
            self.assertIn('跨年分户核对',names)
            sheet = ET.fromstring(z.read(f"xl/worksheets/sheet{names.index('跨年分户核对')+1}.xml"))
            self.assertIsNone(sheet.find(".//{*}c[@r='E3']/{*}v"))
            self.assertEqual(Decimal(sheet.findtext(".//{*}c[@r='E4']/{*}v")),0)
            content = ''.join(''.join(ET.fromstring(z.read(f)).itertext()) for f in z.namelist() if f.startswith('xl/worksheets/sheet'))
            for word in ('22410401','滚算','112301','起算依据','截止依据','分户断档','缺少依据','当前范围','预览标记：是'):
                self.assertIn(word,content)


    def test_直传无需程序且保留编号金额(self):
        self.assertTrue(Path("scripts/查账表格导出.py").is_file(), "缺少查账表格导出入口")
        from scripts import 查账表格导出 as 引擎
        self.assertTrue(hasattr(引擎, '解析请求'), "缺少请求解析")
        with patch("subprocess.run", side_effect=AssertionError("禁止启动主程序")):
            q = 引擎.解析请求(json.dumps(请求()).encode())
            a = 引擎.规范直传(q['sources'][0])
        self.assertEqual((a['state'], a['expected'], a['read']), ('ok', 1, 1))
        self.assertEqual(tuple(a['rows'][0]), ('0012', '甲公司 ABC 001号', Decimal('-4.1250')))


    def test_混合必须有程序且不接受写操作(self):
        from scripts import 查账表格导出 as m
        q = 请求()
        b = dict(id='b', type='cli', book=r'D:\甲.auditbook', scope='filtered',
                 steps=[dict(op='query', a=dict(q=dict(page='序时账')))], basis='明细', unit='元')
        q['sources'].append(b)
        q['sheets'].append(dict(kind='detail', name='乙', sources=['b']))
        self.assertTrue(hasattr(m, '校验请求'), '缺少混合请求校验')
        with self.assertRaisesRegex(ValueError, 'exe'):
            m.校验请求(q)
        q['exe'] = r'D:\工具\超级小账套.exe'
        m.校验请求(q)
        for extra in (dict(steps=[dict(op='export')]), dict(rows=[]), dict(id='a'),
                      dict(scope='selection', rects=[[-1, 1, 1, 2]])):
            q['sources'][1] = b | extra
            with self.assertRaises(ValueError):
                m.校验请求(q)

    def test_拒绝重复键与非有限数(self):
        from scripts import 查账表格导出 as m
        for raw in (b'{"version":1,"version":1}', b'{"v":NaN}'):
            with self.assertRaises(ValueError):
                m.解析请求(raw)

    def test_保留空串空值与零(self):
        from scripts import 查账表格导出 as m
        s = 请求()['sources'][0]
        s['rows'] = [['000', '=1+2', v] for v in (None, '', 0)]
        self.assertEqual([row[2] for row in m.规范直传(s)['rows']], [None, '', Decimal(0)])

    def test_非法字段类型和引用(self):
        from scripts import 查账表格导出 as m
        q = 请求()
        a = q['sources'][0]
        for extra in (dict(rows=[[1]]), dict(columns=a['columns']*2), dict(meta={}),
                      dict(status='empty'), dict(status='failed', rows=[]), dict(expected=-1),
                      dict(steps=[]), dict(unexpected=1), dict(status='partial'),
                      *(dict(rows=[['1','说明',x]]) for x in (True, {}, 'inf','NaN','1_2'))):
            with self.subTest(extra=extra), self.assertRaises(ValueError):
                m.解析请求(json.dumps(q | dict(sources=[a | extra])).encode())
        for extra in (dict(sheets=[]), dict(mode='batch'), dict(target='文件.xlsx'),
                      dict(sheets=[dict(name='一', kind='detail', sources=['z'])])):
            with self.assertRaises(ValueError):
                m.解析请求(json.dumps(q | extra).encode())

    def test_空与失败及行数不符(self):
        from scripts import 查账表格导出 as m
        s = 请求()['sources'][0]
        self.assertEqual(m.规范直传(s | dict(rows=[]))['state'], 'empty')
        for st in ('failed', 'missing', 'skipped'):
            rec = m.规范直传(s | dict(status=st, reason='缺资料', rows=[]))
            self.assertEqual((rec['state'], rec['expected']), (st, None))
        bad = m.规范直传(s | dict(expected=2))
        self.assertEqual((bad['state'], bad['read'], bad['rows']), ('failed', 1, []))

    def test_多账键必须登记且明确授权(self):
        from scripts import 查账表格导出 as m
        q = 请求()
        a = q['sources'][0]
        a['columns'][0].update(key='bookKey', type='text')
        a['meta'] = dict(filter='全部', unit='元', basis='对比', books=[
            dict(key='甲', org='甲', book='总账', period='2026', basis='原表')])
        for mode in ('single','compare'):
            with self.assertRaises(ValueError):
                m.解析请求(json.dumps(q | dict(mode=mode)).encode())
        a['rows'][0][0] = '甲'
        m.解析请求(json.dumps(q | dict(mode='compare')).encode())

    def test_账龄步骤只读且拒绝写标志(self):
        from scripts import 查账表格导出 as m
        q = 请求()
        q['exe'] = r'D:\工具\超级小账套.exe'
        g = dict(id='g', type='cli', book=r'D:\甲.auditbook', scope='result',
                 steps=[dict(op='aging', a=dict(view='parties', resultId='R1', cutoffDate='2026-12-31'))],
                 basis='账龄结果', unit='元')
        q['sources'].append(g)
        q['sheets'].append(dict(name='账龄', kind='detail', sources=['g']))
        m.校验请求(q)
        q['sources'][1]['steps'] = [
            dict(op='agingTrial', a=dict(startDate='2025-01-01', cutoffDate='2026-12-31')),
            dict(op='aging', a=dict(source='trial', view='parties', all=True))]
        m.校验请求(q)
        for steps in ([dict(op='export', a=dict(path='D:/x.xlsx'))],
                      [dict(op='exportOriginal')],
                      [dict(op='aging', a=dict(view='parties', save=True))],
                      [dict(op='aging', a=dict(view='parties', resultId='R1', cutoffDate='2026-12-31')),
                       dict(op='pack')]):
            q['sources'][1]['steps'] = steps
            with self.assertRaises(ValueError):
                m.校验请求(q)
