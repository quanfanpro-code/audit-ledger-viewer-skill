import json
import unittest
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch
from tests.样本 import 请求


class 契约(unittest.TestCase):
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
