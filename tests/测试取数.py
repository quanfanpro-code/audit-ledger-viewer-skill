import unittest
from pathlib import Path
from unittest.mock import patch
from scripts import 查账表格导出 as m
from tests.样本 import 请求, 帮助, 响应


def 来源():
    return dict(id='b', type='cli', book=r'D:\核对\甲.auditbook',
                steps=[dict(op='query', a=dict(q=dict(page='序时账')))],
                scope='filtered', basis='命中分录', unit='元')


def 混合():
    q = 请求()
    q['exe'] = r'D:\工具\超级小账套.exe'
    q['sources'].append(来源())
    q['sheets'].append(dict(name='原始明细', kind='detail', sources=['b']))
    return q


class 取数测试(unittest.TestCase):
    def test_分页临界(self):
        self.assertTrue(hasattr(m, '分页偏移'), '缺少分页偏移')
        for n,want in [(0,[]),(511,[0]),(512,[0]),(513,[0,512]),(848,[0,512])]:
            self.assertEqual(m.分页偏移(n), want)
        with self.assertRaises(ValueError):
            m.分页偏移(-1)

    def test_混合部分完成(self):
        self.assertTrue(hasattr(m, '读取来源'), '缺少主程序取数')
        with patch.object(m,'检查程序',return_value={'version':'2.2.0'}), \
             patch.object(m,'读取来源',side_effect=OSError('账套占用')) as read:
            out = m.执行导出(混合())
        self.assertEqual(read.call_count,1)
        self.assertEqual((out['status'],out['verified']),('partial',True))
        self.assertEqual([i['state'] for i in out['items']],['ok','failed'])


    def test_完整分页与零命中(self):
        for n in (0,511,512,513,848,10001):
            calls = []
            def call(exe,payload):
                calls.append(payload['steps'])
                return 响应(payload,n)
            with patch.object(m,'调用主程序',side_effect=call):
                rec = m.读取来源(Path('程序'),来源(),帮助)
            self.assertEqual(rec['read'],n)
            self.assertEqual(len(calls),2 if n else 1)
            self.assertEqual([s['a']['index'] for s in calls[-1][2:]],list(range(0,n,512)))
            if n:
                self.assertEqual(rec['rows'][0][0],'0001')
                self.assertEqual(rec['rowIds'][-1],str(n-1))
                self.assertEqual(rec['vouchers'][0],'凭证1')

    def test_不一致不能交付(self):
        for kind in ('总数','列序','缺页','重行','借贷','失败','退出','步骤','主体'):
            def call(exe,p):
                rc,obj = 响应(p)
                steps = obj['books'][0]['results']
                if len(steps)>2:
                    last = steps[-1]['data']
                    if kind=='总数': steps[1]['data']['count'] += 1
                    if kind=='列序': last['colKeys'] = ['memo','code','dr','cr']
                    if kind=='缺页': steps.pop()
                    if kind=='重行': last['rows'][0]['rowId']='0'
                    if kind=='借贷': last['rows'][0]['cells'][2]='8'
                    if kind=='失败': obj['ok']=False
                    if kind=='退出': rc=1
                    if kind=='步骤': steps[-1]['ok']=False
                    if kind=='主体': steps[0]['data']['org']='其他'
                return rc,obj
            with self.subTest(kind=kind), patch.object(m,'调用主程序',side_effect=call), self.assertRaises(ValueError):
                m.读取来源(Path('程序'),来源(),帮助)

    def test_选区完整凭证与报表(self):
        with patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,3)):
            read = lambda s:m.读取来源(Path('程序'),s,帮助)
            rec = read(来源()|dict(scope='selection',rects=[[1,0,2,1]]))
            self.assertEqual((rec['read'],len(rec['columns'])),(2,2))
            with self.assertRaises(ValueError):
                read(来源()|dict(scope='voucher'))
            step = dict(op='query',a=dict(q=dict(page='凭证',voucher='凭证1')))
            self.assertEqual(read(来源()|dict(scope='voucher',steps=[step]))['read'],3)
            for op in ('reports','finance','pairs'):
                self.assertEqual(read(来源()|dict(scope='result',steps=[dict(op=op,a={'from':202601,'to':202606})]))['read'],1)

    def test_混合双入口同账核对(self):
        for ok in (True, False):
            q = 混合()
            if not ok:
                q['sources'][0]['meta']['book'] = '不同账簿'
            with patch.object(m,'检查程序',return_value=帮助), patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,3)):
                result = m.执行导出(q)
                self.assertEqual(result['status'],'ok' if ok else 'error')

    def test_不支持的程序和错误协议(self):
        with patch('subprocess.run',side_effect=AssertionError('不能启动')):
            with self.assertRaises((OSError,ValueError)):
                m.检查程序(Path(r'D:\不存在.exe'))
        with patch('subprocess.run') as proc:
            proc.return_value.stdout = b'bad'
            with self.assertRaises(ValueError):
                m.调用主程序(Path('程序'),{})

    def test_CSV引号换行和精度(self):
        from io import StringIO
        from decimal import Decimal
        cols = 请求()['sources'][0]['columns']
        text = '编号,摘要,金额\r\n0001,"a,""b""\nx",-0.0001\r\n'
        self.assertEqual(list(m.读取筛选CSV(StringIO(text,newline=''),cols)),[('0001','a,"b"\nx',Decimal('-0.0001'))])
        with self.assertRaises(ValueError):
            list(m.读取筛选CSV(StringIO('错列\n'),cols))

    def test_合规中转中断与清理(self):
        from io import StringIO
        for mode in ('成功','取消','失配','清理失败'):
            events=[]
            def opened():
                return StringIO('编号,摘要,金额\n0001,行,0\n'), 'id'
            def close(token):
                events.append(token)
                if mode=='清理失败':
                    raise OSError('占用')
            def export():
                if mode=='取消':
                    raise KeyboardInterrupt()
            def read():
                return m.受控中转(opened, export, close, 请求()['sources'][0]['columns'], 2 if mode=='失配' else 1)
            if mode=='成功':
                self.assertEqual(len(read()),1)
            else:
                with self.assertRaises({'取消':KeyboardInterrupt,'失配':ValueError,'清理失败':OSError}[mode]):
                    read()
            self.assertEqual(events,['id'])


    def test_多选区分表不带未选列(self):
        from zipfile import ZipFile
        q = 混合()
        q['sources'][1].update(scope='selection',rects=[[0,0,0,0],[2,2,2,2]])
        with patch.object(m,'检查程序',return_value=帮助), patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,3)):
            result = m.执行导出(q)
        self.assertTrue(result['verified'],result)
        with ZipFile(result['file']) as z:
            self.assertIn('xl/worksheets/sheet4.xml',z.namelist())
            for i in (3,4):
                self.assertNotIn('重复内容',z.read(f'xl/worksheets/sheet{i}.xml').decode())

    def test_不可把未完整分页报告当已取全(self):
        def call(exe,p):
            c,obj = 响应(p,3)
            obj['books'][0]['results'][-1]['data']['hasMore'] = True
            return c,obj
        with patch.object(m,'调用主程序',side_effect=call), self.assertRaises(ValueError):
            m.读取来源(Path('程序'),来源()|dict(scope='result',steps=[dict(op='reports')]),帮助)

    def test_空条件不能伪造整期(self):
        def call(exe,p):
            rc,obj = 响应(p,3)
            obj['books'][0]['results'][0]['data'].pop('start')
            return rc,obj
        with patch.object(m,'调用主程序',side_effect=call), self.assertRaises(ValueError):
            m.读取来源(Path('程序'),来源(),帮助)
