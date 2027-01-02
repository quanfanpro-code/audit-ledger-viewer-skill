import unittest
from decimal import Decimal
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


def 账龄来源(**kw):
    a = dict(view='parties', resultId='R1', cutoffDate='2026-12-31')
    a.update(kw)
    return dict(id='g', type='cli', book=r'D:\核对\甲.auditbook',
                steps=[dict(op='aging', a=a)], scope='result',
                basis='账龄单位明细', unit='元')


def 试算来源(steps=None):
    steps = steps or [dict(op='agingTrial', a=dict(startDate='2025-01-01', cutoffDate='2026-06-30',
                                                   limitsDays=[365, 730, 1095, 1460, 1825])),
                      dict(op='aging', a=dict(source='trial', view='parties', all=True))]
    return dict(id='t', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                steps=steps, basis='临时试算', unit='元')


class 账龄取数测试(unittest.TestCase):
    def test_联调_已保存核实期初的标记和失效历史(self):
        for view in ('reviews','opening'):
            def call(exe,p):
                rc,obj = 响应(p,1)
                obj['books'][0]['results'][-1]['data'].update(view=view,preview=True)
                return rc,obj
            with patch.object(m,'调用主程序',side_effect=call):
                rec = m.读取来源(Path('程序'),账龄来源(view=view),帮助)
            self.assertIn('试算标记：否',rec['check'])
            self.assertIn('预览标记：是',rec['check'])
        def history(exe,p):
            rc,obj = 响应(p,0)
            obj['books'][0]['results'][-1]['data'].update(view='reviews',staleResult=True,resultId=None)
            return rc,obj
        with patch.object(m,'调用主程序',side_effect=history),self.assertRaisesRegex(ValueError,'已失效'):
            m.读取来源(Path('程序'),账龄来源(view='reviews',resultId='R1'),帮助)

    def test_联调_旧程序无账龄仍可普通查账(self):
        old = 帮助 | dict(version='2.2.0',ops=['info','query','page'])
        with patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,1)) as call:
            self.assertEqual(m.读取来源(Path('程序'),来源(),old)['read'],1)
            call.reset_mock()
            with self.assertRaisesRegex(ValueError,'2.3.0'):
                m.读取来源(Path('程序'),账龄来源(),old)
            call.assert_not_called()


    def test_联调_版本过期不泄露正文或自动试算(self):
        def old(exe,p):
            self.assertEqual([s['op'] for s in p['steps']],['info','aging'])
            rc,obj = 响应(p,1)
            obj['books'][0]['results'][1].update(ok=False,error='账龄计算结果版本已过期（结果版本 2.2.0-1，敏感内容）')
            return 1,obj
        with patch.object(m,'调用主程序',side_effect=old) as call, self.assertRaisesRegex(ValueError,'版本已失效') as error:
            m.读取来源(Path('程序'),账龄来源(),帮助)
        self.assertNotIn('敏感内容',str(error.exception))
        self.assertEqual(call.call_count,1)

    def test_联调_分页核对原账依据与分档(self):
        from tests.样本 import 原账响应
        for key in ('yearBridges','subjectCutoff','cutoffDetails','limitsDays','total'):
            def changed(exe,p):
                rc,obj = 原账响应(exe,p)
                if len(p['steps']) > 2:
                    obj['books'][0]['results'][-1]['data'][key] = 512 if key=='total' else []
                return rc,obj
            with self.subTest(key=key),patch.object(m,'调用主程序',side_effect=changed),self.assertRaises(ValueError):
                m.读取来源(Path('程序'),账龄来源(view='reconcile'),帮助)

    def test_联调_试算摘要与明细标记不可冲突(self):
        for delta in [dict(trial=False),dict(preview=True),dict(limitsDays=[30]),dict(cutoffDate='2024-12-31')]:
            def changed(exe,p):
                rc,obj = 响应(p,1)
                obj['books'][0]['results'][1]['data'].update(delta)
                return rc,obj
            with self.subTest(delta=delta),patch.object(m,'调用主程序',side_effect=changed),self.assertRaises(ValueError):
                m.读取来源(Path('程序'),试算来源(),帮助)

    def test_联调_同条件多表复用一次试算(self):
        a,b = 试算来源(),试算来源()
        b['id']='u'
        b['steps'][-1]['a']['view']='subjects'
        q = 混合() | dict(sources=[a,b],sheets=[dict(name=k,kind='detail',sources=[k]) for k in ('t','u')])
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=lambda exe,p: 响应(p,1)) as call:
            out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        self.assertEqual(call.call_count,1)
        self.assertEqual([s['op'] for s in call.call_args.args[1]['steps']],['info','agingTrial','aging','aging'])


    def test_已保存结果按页取全(self):
        for n in (0, 1, 512, 513, 1025):
            calls = []
            def call(exe, p):
                calls.append([s['a'].get('index', 0) for s in p['steps'] if s['op'] == 'aging'])
                return 响应(p, n)
            with patch.object(m, '调用主程序', side_effect=call):
                rec = m.读取来源(Path('程序'), 账龄来源(), 帮助)
            self.assertEqual((rec['state'], rec['read']), ('ok' if n else 'empty', n), n)
            self.assertEqual(calls[0], [0])
            if n:
                self.assertEqual(calls[1], list(range(0, n, 512)))
                self.assertEqual(rec['rowIds'][-1], str(n - 1))
                self.assertEqual(rec['columns'][2]['type'], 'amount')
                self.assertEqual(rec['rows'][0][2], Decimal('1.0000'))
                self.assertIn('R1', rec['check'])

    def test_分页中断串号与列型拒绝(self):
        for kind in ('编号', '列序', '缺页', '重行', '合计', '列型'):
            def call(exe, p):
                rc, obj = 响应(p, 600)
                agings = [s for s in obj['books'][0]['results'] if s['op'] == 'aging']
                if len(agings) > 1:
                    last = agings[-1]['data']
                    if kind == '编号': last['resultId'] = 'R2'
                    if kind == '列序': last['colKeys'] = ['party', 'balance', 'x']
                    if kind == '缺页': last['rows'] = last['rows'][:10]
                    if kind == '重行': last['rows'][0]['rowId'] = '0'
                    if kind == '合计': last['totals'] = dict(balance='600.0000', over1095='1')
                    if kind == '列型': last['colTypes'] = dict(party='text', balance='amount')
                return rc, obj
            with self.subTest(kind=kind), patch.object(m, '调用主程序', side_effect=call), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 账龄来源(), 帮助)

    def test_总额核验与列型必填(self):
        for kind in ('缺列型', '总额错'):
            def call(exe, p):
                rc, obj = 响应(p, 2)
                for s in obj['books'][0]['results']:
                    if s['op'] == 'aging':
                        if kind == '缺列型': s['data'].pop('colTypes')
                        if kind == '总额错': s['data']['totals'] = dict(balance='9', over1095='9')
                return rc, obj
            with self.subTest(kind=kind), patch.object(m, '调用主程序', side_effect=call), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 账龄来源(), 帮助)

    def test_未计算与旧编号失败不回显细节(self):
        # 主程序错误正文按脱敏约定不转述，脚本只报步骤名；区分靠重查 status 视图。
        def call(exe, p):
            rc, obj = 响应(p, 2)
            s = obj['books'][0]['results'][-1]
            if p['steps'][-1].get('a', {}).get('view') != 'status':
                s['ok'] = False
                s['error'] = '账龄结果不存在或已失效，模拟敏感信息'
            return rc, obj
        with patch.object(m, '调用主程序', side_effect=call), \
             self.assertRaisesRegex(ValueError, 'aging 步骤失败'):
            m.读取来源(Path('程序'), 账龄来源(), 帮助)

    def test_参数视图与范围校验(self):
        bad = (dict(view='status'), dict(view='bogus'), dict(view='parties', index=512),
               dict(view='parties', all=True), dict(view='parties', save=True),
               dict(view='parties', **{'from': 202601}), dict(resultId=None),
               dict(cutoffDate=None), dict(source='trial'))
        for extra in bad:
            with self.subTest(extra=extra), self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 账龄来源(**extra), 帮助)
        with self.assertRaises(ValueError):
            m.读取来源(Path('程序'), 账龄来源() | dict(scope='filtered'), 帮助)

    def test_试算单次同进程取全(self):
        calls = []
        def call(exe, p):
            calls.append([s['op'] for s in p['steps']])
            return 响应(p, 1000)
        with patch.object(m, '调用主程序', side_effect=call):
            rec = m.读取来源(Path('程序'), 试算来源(), 帮助)
        self.assertEqual(calls, [['info', 'agingTrial', 'aging']])
        self.assertEqual((rec['state'], rec['read']), ('ok', 1000))
        self.assertEqual(rec['stage'], 'agingTrial')
        self.assertIn('未写回', rec['check'])
        self.assertEqual(rec['columns'][2]['type'], 'amount')

    def test_试算步骤与标记校验(self):
        t = dict(startDate='2025-01-01', cutoffDate='2026-06-30')
        bad = [
            [dict(op='agingTrial', a=dict(t)), dict(op='agingTrial', a=dict(t)),
             dict(op='aging', a=dict(source='trial', view='parties', all=True))],
            [dict(op='agingTrial', a=dict(t)), dict(op='aging', a=dict(source='trial', view='parties'))],
            [dict(op='aging', a=dict(source='trial', view='parties', all=True)),
             dict(op='agingTrial', a=dict(t)),
             dict(op='aging', a=dict(source='trial', view='parties', all=True))],
            [dict(op='agingTrial', a=dict(t))],
            [dict(op='agingTrial', a=dict(cutoffDate='2026-06-30')),
             dict(op='aging', a=dict(source='trial', view='parties', all=True))],
        ]
        for steps in bad:
            with self.subTest(steps=len(steps)), self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 试算来源(steps), 帮助)
        for kind in ('试算标识', '分组'):
            def call(exe, p):
                rc, obj = 响应(p, 1000)
                data = obj['books'][0]['results'][-1]['data']
                if kind == '试算标识': data['trial'] = False
                if kind == '分组': data['pages'][-1]['returned'] += 1
                return rc, obj
            with self.subTest(kind=kind), patch.object(m, '调用主程序', side_effect=call), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 试算来源(), 帮助)

    def test_请求结果编号与截止日必须与返回相同(self):
        for kind in ('编号', '截止日'):
            def call(exe, p):
                rc, obj = 响应(p, 2)
                data = obj['books'][0]['results'][-1]['data']
                if kind == '编号': data['resultId'] = 'R9'
                if kind == '截止日': data['cutoffDate'] = '2026-12-30'
                return rc, obj
            with self.subTest(kind=kind), patch.object(m, '调用主程序', side_effect=call), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 账龄来源(), 帮助)

    def test_请求起算日核对与不用截止日冒充起算日(self):
        def mismatch(exe, p):
            rc, obj = 响应(p, 2)
            data = obj['books'][0]['results'][-1]['data']
            data['startDate'] = '2025-02-01'
            return rc, obj
        with patch.object(m, '调用主程序', side_effect=mismatch), self.assertRaises(ValueError):
            m.读取来源(Path('程序'), 账龄来源(startDate='2025-01-01'), 帮助)
        with patch.object(m, '调用主程序', side_effect=lambda exe, p: 响应(p, 2)):
            rec = m.读取来源(Path('程序'), 账龄来源(), 帮助)
        self.assertEqual(rec['meta']['period'], '2025-01-01—2026-12-31')
        def no_start(exe, p):
            rc, obj = 响应(p, 2)
            obj['books'][0]['results'][-1]['data'].pop('startDate')
            return rc, obj
        with patch.object(m, '调用主程序', side_effect=no_start):
            rec = m.读取来源(Path('程序'), 账龄来源(), 帮助)
        self.assertEqual(rec['meta']['period'], '截止日 2026-12-31')
        self.assertNotIn('2026-12-31—2026-12-31', rec['meta']['period'])

    def test_所有页元数据与标记一致(self):
        def change(field, value):
            def mutate(d):
                if callable(value): value(d)
                else: d[field] = value
            return mutate
        cases = {
            '列名': change('cols', lambda d: d['cols'].__setitem__(0, '其他单位')),
            '总数': change('count', 599),
            '列键': change('colKeys', lambda d: d['colKeys'].__setitem__(0, 'unit')),
            '列型': change('colTypes', lambda d: d['colTypes'].__setitem__('balance', 'text')),
            '合计': change('totals', lambda d: d['totals'].__setitem__('balance', '1.0000')),
            '起算日': change('startDate', '2025-01-02'),
            '截止日': change('cutoffDate', '2026-12-30'),
            '预览': change('preview', True),
            '试算': change('trial', True),
            '起始位置': change('index', lambda d: d.pop('index')),
            '翻页标记': change('hasMore', True),
        }
        for kind, mutate in cases.items():
            def call(exe, p):
                rc, obj = 响应(p, 600)
                agings = [s for s in obj['books'][0]['results'] if s['op'] == 'aging']
                if len(agings) > 1: mutate(agings[-1]['data'])
                return rc, obj
            with self.subTest(kind=kind), patch.object(m, '调用主程序', side_effect=call), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 账龄来源(), 帮助)

    def test_试算标记与预览独立(self):
        with patch.object(m, '调用主程序', side_effect=lambda exe, p: 响应(p, 1000)):
            rec = m.读取来源(Path('程序'), 试算来源(), 帮助)
        self.assertEqual((rec['stage'], rec['state']), ('agingTrial', 'ok'))
        self.assertIn('未写回', rec['check'])
        self.assertIn('试算标记：是', rec['check'])
        self.assertIn('预览标记：否', rec['check'])
        for preview, trial, ok in ((True, True, True), (True, False, False),
                                   (False, False, False)):
            def call(exe, p):
                rc, obj = 响应(p, 1000)
                d = obj['books'][0]['results'][-1]['data']
                d['preview'], d['trial'] = preview, trial
                return rc, obj
            with self.subTest(preview=preview, trial=trial):
                if ok:
                    with patch.object(m, '调用主程序', side_effect=call):
                        self.assertEqual(m.读取来源(Path('程序'), 试算来源(), 帮助)['stage'], 'agingTrial')
                else:
                    with patch.object(m, '调用主程序', side_effect=call), self.assertRaises(ValueError):
                        m.读取来源(Path('程序'), 试算来源(), 帮助)
        def saved_call(trial, preview):
            def call(exe, p):
                rc, obj = 响应(p, 2)
                d = obj['books'][0]['results'][-1]['data']
                d['trial'], d['preview'] = trial, preview
                return rc, obj
            return call
        with patch.object(m, '调用主程序', side_effect=saved_call(False, True)):
            rec = m.读取来源(Path('程序'), 账龄来源(), 帮助)
        self.assertEqual(rec['stage'], 'aging')
        self.assertIn('试算标记：否', rec['check'])
        self.assertIn('预览标记：是', rec['check'])
        with patch.object(m, '调用主程序', side_effect=saved_call(True, False)), self.assertRaises(ValueError):
            m.读取来源(Path('程序'), 账龄来源(), 帮助)

    def test_普通查不能夹带账龄步骤(self):
        q = dict(op='query', a=dict(q=dict(page='序时账')))
        t = dict(op='agingTrial', a=dict(startDate='2025-01-01', cutoffDate='2026-06-30'))
        saved = dict(op='aging', a=dict(view='parties', resultId='R1', cutoffDate='2026-12-31'))
        trial_read = dict(op='aging', a=dict(source='trial', view='parties', all=True))
        for steps in ([t, q], [q, t], [t, saved], [q, saved], [saved, q], [saved, t],
                      [t, trial_read, saved], [t, trial_read, t, trial_read]):
            src = 来源() | dict(steps=steps, scope='result')
            with self.subTest(steps=[s['op'] for s in steps]), \
                 patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')):
                with self.assertRaises(ValueError):
                    m.读取来源(Path('程序'), src, 帮助)

    def test_帮助字段白名单覆盖实际参数并传递过滤(self):
        a = dict(view='parties', resultId='R1', cutoffDate='2026-12-31', startDate='2025-01-01',
                 code='1122', party='甲', partyName='甲', codeName='应收账款', direction='借',
                 side='借', olderThanDays=1095, band=-1, search='甲', includeBills=True,
                 subjectScope=['1122'], limitsDays=[365, 730], index=0, source='saved')
        calls = []
        def call(exe, p):
            calls.append(p['steps'])
            return 响应(p, 3)
        with patch.object(m, '调用主程序', side_effect=call):
            rec = m.读取来源(Path('程序'), 账龄来源(**a), 帮助)
        self.assertEqual((rec['state'], rec['read']), ('ok', 3))
        self.assertGreaterEqual(len(calls), 1)
        for steps in calls:
            for step in steps:
                if step['op'] == 'aging':
                    for key, value in a.items():
                        self.assertEqual(step['a'].get(key), value, key)
        self.assertIn('1122', rec['meta']['filter'])
        trial_steps = [dict(op='agingTrial', a=dict(startDate='2025-01-01', cutoffDate='2026-06-30',
                                                   limitsDays=[365, 730], includeBills=True,
                                                   subjectScope=['1122'])),
                       dict(op='aging', a=dict(source='trial', view='parties', all=True,
                                               code='1122', direction='借', olderThanDays=1095))]
        with patch.object(m, '调用主程序', side_effect=lambda exe, p: 响应(p, 3)):
            rec = m.读取来源(Path('程序'), 试算来源(trial_steps), 帮助)
        self.assertEqual(rec['stage'], 'agingTrial')
        narrow = dict(帮助, agingFields=['view', 'source', 'resultId', 'cutoffDate', 'olderThanDays',
                                       'index', 'all', 'limitsDays'],
                      agingTrialFields=['startDate', 'cutoffDate'])
        with patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')):
            with self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 账龄来源(code='1122'), narrow)
            with self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 试算来源([
                    dict(op='agingTrial', a=dict(startDate='2025-01-01', cutoffDate='2026-06-30',
                                                 limitsDays=[365, 730])),
                    dict(op='aging', a=dict(source='trial', view='parties', all=True))]), narrow)

    def test_非法参数组合与取值拒绝(self):
        bad_saved = (dict(full=True), dict(cutoffDates=['2026-12-31']),
                     dict(direction='bogus'), dict(side='bogus'), dict(band=-3),
                     dict(olderThanDays=-1), dict(olderThanDays=True),
                     dict(startDate='2025-13-01'), dict(cutoffDate='2026/12/31'),
                     dict(source='bogus'), dict(view='missing'), dict(index=512))
        for extra in bad_saved:
            with self.subTest(saved=extra), \
                 patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')):
                with self.assertRaises(ValueError):
                    m.读取来源(Path('程序'), 账龄来源(**extra), 帮助)
        bad_trial_extra = (dict(resultId='R1'), dict(all=False), dict(index=512),
                           dict(limitDays=[365]))
        for extra in bad_trial_extra:
            steps = [dict(op='agingTrial', a=dict(startDate='2025-01-01', cutoffDate='2026-06-30')),
                     dict(op='aging', a=dict(source='trial', view='parties', all=True) | extra)]
            with self.subTest(trial_read=extra), \
                 patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')):
                with self.assertRaises(ValueError):
                    m.读取来源(Path('程序'), 试算来源(steps), 帮助)
        bad_trial = (dict(limitsDays=[365, 365]), dict(includeBills='yes'),
                     dict(startDate='2025-01-01', cutoffDate='2024-12-31'),
                     dict(startDate='2025-13-01', cutoffDate='2026-06-30'))
        for extra in bad_trial:
            args = dict(startDate='2025-01-01', cutoffDate='2026-06-30') | extra
            steps = [dict(op='agingTrial', a=args),
                     dict(op='aging', a=dict(source='trial', view='parties', all=True))]
            with self.subTest(trial=extra), \
                 patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')):
                with self.assertRaises(ValueError):
                    m.读取来源(Path('程序'), 试算来源(steps), 帮助)

    def test_列键总额与行结构校验(self):
        def mutate_first(fn):
            def call(exe, p):
                rc, obj = 响应(p, 2)
                d = obj['books'][0]['results'][-1]['data']
                fn(d)
                return rc, obj
            return call
        cases = {
            '缺列键': lambda d: d.pop('colKeys'),
            '列键重复': lambda d: d['colKeys'].__setitem__(2, 'balance'),
            '缺列型': lambda d: d.pop('colTypes'),
            '多列型': lambda d: d['colTypes'].__setitem__('extra', 'text'),
            '缺总额': lambda d: d['totals'].pop('over1095'),
            '总额非文本': lambda d: d['totals'].__setitem__('balance', 2),
            '行缺标识': lambda d: d['rows'][0].pop('rowId'),
            '行标识空': lambda d: d['rows'][0].__setitem__('rowId', ''),
            '行非对象': lambda d: d['rows'].__setitem__(0, ['单位1', '1.0000', '1.0000']),
            '单元格数': lambda d: d['rows'][0].__setitem__('cells', ['单位1']),
        }
        for kind, fn in cases.items():
            with self.subTest(kind=kind), patch.object(m, '调用主程序', side_effect=mutate_first(fn)), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), 账龄来源(), 帮助)

    def test_试算分组必须按512行(self):
        def call(exe, p):
            rc, obj = 响应(p, 1000)
            obj['books'][0]['results'][-1]['data']['pages'] = [dict(index=0, returned=500),
                                                               dict(index=500, returned=500)]
            return rc, obj
        with patch.object(m, '调用主程序', side_effect=call), self.assertRaises(ValueError):
            m.读取来源(Path('程序'), 试算来源(), 帮助)

    def test_核实记录和期初视图不依赖已保存结果(self):
        # 尚未计算的账套：reviews 可独立读取，不要求 resultId 或 cutoffDate。
        def reviews_call(exe, p):
            result = []
            for s in p['steps']:
                if s['op'] == 'info':
                    data = dict(org='甲公司', book='总账', start=202601, end=202612)
                else:
                    a = s['a']
                    data = dict(resultId='', count=1, index=a.get('index', 0), hasMore=False,
                                cols=['记录类型', '事项编号', '金额'], colKeys=['kind', 'id', 'amount'],
                                colTypes={'kind': 'text', 'id': 'text', 'amount': 'amount'},
                                totals={'amount': '10.0000'}, view='reviews',
                                rows=[dict(rowId='reviews:0:R:r1', rowKind='判断记录',
                                           cells=['判断记录', 'r1', '10.0000'])])
                result.append(dict(op=s['op'], ok=True, data=data))
            return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=result)])
        with patch.object(m, '调用主程序', side_effect=reviews_call):
            rec = m.读取来源(Path('程序'), dict(id='g', type='cli', book=r'D:\核对\甲.auditbook',
                steps=[dict(op='aging', a=dict(view='reviews'))], scope='result',
                basis='核实记录', unit='元'), 帮助)
        self.assertEqual((rec['state'], rec['read']), ('ok', 1))
        self.assertEqual(rec['meta']['period'], '202601—202612')
        self.assertEqual(rec['rowKinds'], ['判断记录'])
        self.assertIn('尚未计算', rec['check'])

        # 期初视图可指定起算日，不要求截止日；返回起算日与请求必须一致。
        def opening_call(exe, p):
            result = []
            for s in p['steps']:
                if s['op'] == 'info':
                    data = dict(org='甲公司', book='总账', start=202601, end=202612)
                else:
                    a = s['a']
                    data = dict(resultId='R1', count=1, index=a.get('index', 0), hasMore=False,
                                cols=['科目编码', '余额'], colKeys=['code', 'balance'],
                                colTypes={'code': 'code', 'balance': 'amount'},
                                totals={'balance': '100.0000'}, view='opening',
                                startDate=a.get('startDate', '2026-01-01'),
                                rows=[dict(rowId='opening:0:1122:甲:借', cells=['1122', '100.0000'])])
                result.append(dict(op=s['op'], ok=True, data=data))
            return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=result)])
        with patch.object(m, '调用主程序', side_effect=opening_call):
            rec = m.读取来源(Path('程序'), dict(id='g', type='cli', book=r'D:\核对\甲.auditbook',
                steps=[dict(op='aging', a=dict(view='opening', startDate='2026-03-01'))],
                scope='result', basis='期初', unit='元'), 帮助)
        self.assertEqual(rec['meta']['period'], '起算日 2026-03-01')
        self.assertEqual(rec['rows'][0][0], '1122')
        with patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')), \
             self.assertRaises(ValueError):
            m.读取来源(Path('程序'), dict(id='g', type='cli', book=r'D:\核对\甲.auditbook',
                steps=[dict(op='aging', a=dict(view='opening', startDate='2026-13-01'))],
                scope='result', basis='期初', unit='元'), 帮助)

    def test_试算多截止日与选择(self):
        trial_step = dict(op='agingTrial', a=dict(startDate='2025-01-01',
            cutoffDates=['2026-06-30', '2026-12-31'], limitsDays=[180, 365]))
        read = lambda **kw: dict(op='aging', a=dict(source='trial', view='parties', all=True) | kw)
        for a in (read(), read(cutoffDate='2026-09-30'), read(resultId='R1')):
            steps = [trial_step, a]
            src = dict(id='t', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                       steps=steps, basis='临时试算', unit='元')
            with patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), src, 帮助)

        def multi_call(exe, p):
            result = []
            for s in p['steps']:
                if s['op'] == 'info':
                    data = dict(org='甲公司', book='总账', start=202601, end=202612)
                elif s['op'] == 'agingTrial':
                    data = dict(resultId='T9', startDate='2025-01-01',
                                cutoffDates=['2026-06-30', '2026-12-31'])
                else:
                    a = s['a']
                    if a['view'] == 'opening':
                        data = dict(resultId='T9', count=1, index=0, hasMore=False, trial=True,
                                    preview=False, startDate='2025-01-01', cols=['科目编码', '余额'],
                                    colKeys=['code', 'balance'],
                                    colTypes={'code': 'code', 'balance': 'amount'},
                                    totals={'balance': '100.0000'}, view='opening',
                                    pages=[dict(index=0, returned=1)],
                                    rows=[dict(rowId='opening:0:1122:甲:借', cells=['1122', '100.0000'])])
                    else:
                        data = dict(resultId='T9', count=1, index=0, hasMore=False, trial=True,
                                    preview=False, startDate='2025-01-01',
                                    cutoffDate=a.get('cutoffDate'),
                                    cols=['往来单位', '期末余额'], colKeys=['party', 'balance'],
                                    colTypes={'party': 'text', 'balance': 'amount'},
                                    totals={'balance': '100.0000'}, view='parties',
                                    pages=[dict(index=0, returned=1)],
                                    rows=[dict(rowId='甲|借', cells=['甲', '100.0000'])])
                result.append(dict(op=s['op'], ok=True, data=data))
            return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=result)])
        with patch.object(m, '调用主程序', side_effect=multi_call):
            rec = m.读取来源(Path('程序'), dict(id='t', type='cli', book=r'D:\核对\甲.auditbook',
                scope='result', steps=[trial_step, read(cutoffDate='2026-12-31')],
                basis='临时试算', unit='元'), 帮助)
        self.assertEqual(rec['meta']['period'], '2025-01-01—2026-12-31')
        self.assertEqual(rec['stage'], 'agingTrial')
        # 多截止日试算的 opening 视图不要求选择截止日。
        with patch.object(m, '调用主程序', side_effect=multi_call):
            rec = m.读取来源(Path('程序'), dict(id='t', type='cli', book=r'D:\核对\甲.auditbook',
                scope='result', steps=[trial_step, dict(op='aging', a=dict(
                    source='trial', view='opening', all=True))], basis='临时试算', unit='元'), 帮助)
        self.assertEqual(rec['meta']['period'], '起算日 2025-01-01')
        self.assertEqual(rec['stage'], 'agingTrial')

        def bad_summary(exe, p):
            rc, obj = multi_call(exe, p)
            if p['steps'][1]['op'] == 'agingTrial':
                obj['books'][0]['results'][1]['data']['resultId'] = 'T8'
            return rc, obj
        with patch.object(m, '调用主程序', side_effect=bad_summary), self.assertRaises(ValueError):
            m.读取来源(Path('程序'), dict(id='t', type='cli', book=r'D:\核对\甲.auditbook',
                scope='result', steps=[trial_step, read(cutoffDate='2026-12-31')],
                basis='临时试算', unit='元'), 帮助)

    def test_账套名称未填保留口径说明(self):
        def call(exe, p):
            result = []
            for s in p['steps']:
                if s['op'] == 'info':
                    data = dict(org='', book='', start=202601, end=202601, path=p['book'])
                else:
                    a = s['a']
                    data = dict(resultId='R1', count=1, index=a.get('index', 0), hasMore=False,
                                cols=['科目编码', '余额'], colKeys=['code', 'balance'],
                                colTypes={'code': 'code', 'balance': 'amount'},
                                totals={'balance': '100.0000'}, view='opening',
                                startDate='2026-01-01',
                                rows=[dict(rowId='opening:0:1122:甲:借', cells=['1122', '100.0000'])])
                result.append(dict(op=s['op'], ok=True, data=data))
            return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=result)])
        with patch.object(m, '调用主程序', side_effect=call):
            rec = m.读取来源(Path('程序'), dict(id='g', type='cli', book=r'D:\核对\未命名.auditbook',
                steps=[dict(op='aging', a=dict(view='opening'))], scope='result',
                basis='期初', unit='元'), 帮助)
        self.assertEqual((rec['meta']['org'], rec['meta']['book']), ('未填写单位', '未填写账簿'))

    def test_试算日期分档边界(self):
        base = dict(startDate='2025-01-01', cutoffDates=['2026-06-30', '2026-06-30'])
        bad = (
            dict(base, cutoffDate='2026-06-30'),
            dict(startDate='2025-01-01'),
            dict(startDate='2025-01-01', cutoffDates=[]),
            base,
            dict(startDate='2025-01-01', cutoffDates=['2026-02-30']),
            dict(startDate='2027-01-01', cutoffDates=['2026-06-30']),
            dict(startDate='2025-01-01', cutoffDate='2026-06-30', limitsDays=[0]),
            dict(startDate='2025-01-01', cutoffDate='2026-06-30', limitsDays=[365, 730.5]),
            dict(startDate='2025-01-01', cutoffDate='2026-06-30', limitsDays=True),
        )
        for args in bad:
            steps = [dict(op='agingTrial', a=args),
                     dict(op='aging', a=dict(source='trial', view='parties', all=True))]
            src = dict(id='t', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                       steps=steps, basis='临时试算', unit='元')
            with self.subTest(args=args), \
                 patch.object(m, '调用主程序', side_effect=AssertionError('不应调用主程序')), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), src, 帮助)

    def test_来源表保留凭证唯一键与开口档混合天数(self):
        source_table = dict(
            view='sources', resultId='R1', startDate='2026-01-01', cutoffDate='2026-12-31',
            preview=False, trial=False, count=3, index=0, hasMore=False,
            cols=['往来单位', '科目编码', '科目名称', '计龄起点', '凭证', '摘要', '剩余金额',
                  '天数', '账龄', '说明'],
            colKeys=['unit', 'code', 'codeName', 'from', 'voucher', 'memo', 'amount',
                     'days', 'band', 'note'],
            colTypes=dict(unit='text', code='code', codeName='text', **{'from': 'date'},
                          voucher='text', memo='text', amount='amount', days='text',
                          band='text', note='text'),
            totals={'amount': '111.0000'},
            rows=[
                dict(rowId='1122|客户甲|0|296', voucherKey='[202603,"记","3"]',
                     cells=['客户甲', '1122', '应收账款', '2026-03-10', '记-3', '赊销货款',
                            '100.0000', '296', '181–365天', '正常发生']),
                dict(rowId='1122|客户甲|1|11', voucherKey='[202612,"记","3"]',
                     cells=['客户甲', '1122', '应收账款', '2026-12-20', '记-3', '赊销货款',
                            '10.0000', '11', '0–180天', '正常发生']),
                dict(rowId='1122|客户甲|2|91', voucherKey='',
                     cells=['客户甲', '1122', '应收账款', '2026-01-01', '期初',
                            '期初余额(61天以上)', '1.0000', '91天以上', '61天以上',
                            '期初带入 · 按期初档推移 · 实际账龄可能更长']),
            ])

        def call(mutate=None):
            def inner(exe, p):
                data = {k: (v[:] if isinstance(v, list) else
                            (dict(v) if isinstance(v, dict) else v))
                        for k, v in source_table.items()}
                data['rows'] = [r | dict(cells=r['cells'][:]) for r in source_table['rows']]
                data['index'] = p['steps'][-1]['a'].get('index', 0)
                if mutate:
                    mutate(data)
                results = []
                for s in p['steps']:
                    if s['op'] == 'info':
                        d = dict(org='甲公司', book='总账', start=202601, end=202612)
                    else:
                        d = data
                    results.append(dict(op=s['op'], ok=True, data=d))
                return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=results)])
            return inner
        args = dict(view='sources', resultId='R1', cutoffDate='2026-12-31', code='1122',
                    party='客户甲')
        src = dict(id='g', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                   steps=[dict(op='aging', a=args)], basis='余额来源', unit='元')
        with patch.object(m, '调用主程序', side_effect=call()):
            rec = m.读取来源(Path('程序'), src, 帮助)
        keys = [c['key'] for c in rec['columns']]
        self.assertEqual(keys, source_table['colKeys'] + ['voucherKey'])
        self.assertEqual((rec['columns'][-1]['label'], rec['columns'][-1]['type']),
                         ('凭证唯一键', 'code'))
        self.assertEqual(rec['columns'][7]['type'], 'text')
        self.assertEqual([r[7] for r in rec['rows']], ['296', '11', '91天以上'])
        self.assertEqual([r[-1] for r in rec['rows']],
                         ['[202603,"记","3"]', '[202612,"记","3"]', ''])
        self.assertEqual(rec['vouchers'], ['[202603,"记","3"]', '[202612,"记","3"]', ''])
        self.assertEqual(rec['rowIds'], [r['rowId'] for r in source_table['rows']])
        self.assertEqual(rec['totals'], ['剩余金额=111.0000'])
        # 定制导出与独立回读：表头、日期、混合天数文本和空凭证键逐格一致。
        q = dict(version=1, mode='single', target=请求()['target'], exe=r'D:\工具\超级小账套.exe',
                 sources=[src], sheets=[dict(name='余额来源', kind='detail', sources=['g'])])
        with patch.object(m, '检查程序', return_value=帮助), \
             patch.object(m, '调用主程序', side_effect=call()):
            out = m.执行导出(q)
        self.assertTrue(out['verified'], out)
        self.assertEqual((out['status'], out['items'][0]['written']), ('ok', 3))
        from xml.etree import ElementTree as ET
        from zipfile import ZipFile
        with ZipFile(out['file']) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        cells = {c.get('r'): ''.join(c.itertext()) for c in sheet.iter() if c.tag.endswith('}c')}
        self.assertEqual(cells['K2'], '凭证唯一键')
        self.assertEqual([cells[k] for k in ('H3', 'H4', 'H5')], ['296', '11', '91天以上'])
        self.assertEqual([cells[k] for k in ('K3', 'K4', 'K5')],
                         ['[202603,"记","3"]', '[202612,"记","3"]', ''])
        self.assertIn('202603', cells['K3'])
        # 列型由主程序声明为 text 才允许开口档文本；金额/数量列混入天数文本仍拒绝。
        bad_cases = (
            ('天数按数值列', lambda d: d['colTypes'].__setitem__('days', 'quantity')),
            ('金额混入天数文本', lambda d: d['rows'][0]['cells'].__setitem__(6, '91天以上')),
            ('来源缺凭证唯一键', lambda d: d['rows'][0].pop('voucherKey')),
            ('来源凭证键非文本', lambda d: d['rows'][0].__setitem__('voucherKey', 1)),
        )
        for label, mutate in bad_cases:
            with self.subTest(label=label), \
                 patch.object(m, '调用主程序', side_effect=call(mutate)), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), src, 帮助)

    def test_期初独立预览不挂结果编号且核实不标已计算(self):
        def make(book, view, response_id='absent', start='2026-01-01', trial=None):
            def call(exe, p):
                result = []
                for s in p['steps']:
                    if s['op'] == 'info':
                        d = dict(org='甲公司', book='总账', start=202601, end=202612)
                    elif view == 'reviews':
                        d = dict(view='reviews', count=1, index=0, hasMore=False,
                                 cols=['记录类型', '金额'], colKeys=['kind', 'amount'],
                                 colTypes={'kind': 'text', 'amount': 'amount'},
                                 totals={'amount': '10.0000'},
                                 rows=[dict(rowId='reviews:0:R:r1', rowKind='判断记录',
                                            cells=['判断记录', '10.0000'])])
                    else:
                        d = dict(view='opening', count=1, index=s['a'].get('index', 0),
                                 hasMore=False, cols=['科目编码', '余额'], colKeys=['code', 'balance'],
                                 colTypes={'code': 'code', 'balance': 'amount'},
                                 totals={'balance': '100.0000'}, startDate=start,
                                 rows=[dict(rowId='opening:0:1122:甲:借',
                                            cells=['1122', '100.0000'])])
                    if response_id != 'absent':
                        d['resultId'] = response_id
                    if trial is not None and view == 'opening':
                        d['trial'] = trial
                    result.append(dict(op=s['op'], ok=True, data=d))
                return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=result)])
            return call
        def read(view, call_fn, **extra):
            src = dict(id='g', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                       basis='期初预览' if view != 'reviews' else '核实记录', unit='元',
                       steps=[dict(op='aging', a=dict(view=view) | extra)])
            with patch.object(m, '调用主程序', side_effect=call_fn):
                return m.读取来源(Path('程序'), src, 帮助)
        # 未指定编号的期初预览：即使旧返回夹带当前结果编号，也不得挂到本表说明。
        rec = read('opening', make('甲', 'opening', 'R1', start='2026-07-01'),
                   startDate='2026-07-01')
        self.assertEqual(rec['meta']['period'], '起算日 2026-07-01')
        self.assertNotIn('R1', rec['check'])
        self.assertNotIn('已计算', rec['check'])
        self.assertIn('不引用已存结果编号', rec['check'])
        rec = read('opening', make('甲', 'opening', 'absent', start='2026-02-01'),
                   startDate='2026-02-01')
        self.assertNotIn('已计算', rec['check'])
        self.assertNotIn('尚未计算', rec['check'])
        # 显式指定结果编号时须与返回一致，起算日须与返回相同。
        rec = read('opening', make('甲', 'opening', 'R1'), resultId='R1', startDate='2026-01-01')
        self.assertIn('结果编号 R1', rec['check'])
        for label, call_fn, extra in (
            ('显式编号不符', make('甲', 'opening', 'R1'), dict(resultId='R2')),
            ('显式编号缺失', make('甲', 'opening', 'absent'), dict(resultId='R1')),
            ('起算日不符', make('甲', 'opening', 'R1', start='2026-01-01'),
             dict(resultId='R1', startDate='2026-07-01')),
            ('缺返回起算日', make('甲', 'opening', 'absent', start=None), {}),
            ('未计算不挂编号', make('甲', 'opening', '', start='2026-02-01'),
             dict(resultId='R1', startDate='2026-02-01')),
        ):
            with self.subTest(label=label), self.assertRaises(ValueError):
                # start=None 需真正省略 startDate 字段
                fn = call_fn
                if label == '缺返回起算日':
                    def fn(exe, p):
                        rc, obj = call_fn(exe, p)
                        obj['books'][0]['results'][-1]['data'].pop('startDate', None)
                        return rc, obj
                read('opening', fn, **extra)
        # 尚未计算的账套：核实记录可独立读，标为尚未计算而不得标成已计算。
        rec = read('reviews', make('甲', 'reviews', ''))
        self.assertEqual(rec['meta']['period'], '202601—202612')
        self.assertIn('尚未计算', rec['check'])
        self.assertNotIn('已计算', rec['check'])
        rec = read('reviews', make('甲', 'reviews', 'absent'))
        self.assertIn('尚未计算', rec['check'])
        self.assertNotIn('已计算', rec['check'])
        with self.subTest(label='核实显式编号不符'), self.assertRaises(ValueError):
            read('reviews', make('甲', 'reviews', ''), resultId='R1')

    def test_试算期初绑定同次口径(self):
        trial_step = dict(op='agingTrial', a=dict(startDate='2025-01-01', cutoffDate='2026-06-30'))
        opening_step = dict(op='aging', a=dict(source='trial', view='opening', all=True))

        def make(opening_id='T9', start='2025-01-01', trial=True, summary_id='T9',
                 preview=False, include_preview=True):
            def call(exe, p):
                out = []
                for s in p['steps']:
                    if s['op'] == 'info':
                        d = dict(org='甲公司', book='总账', start=202601, end=202612)
                    elif s['op'] == 'agingTrial':
                        d = dict(resultId=summary_id, startDate='2025-01-01', cutoffDate='2026-06-30')
                    else:
                        d = dict(resultId=opening_id, view='opening', startDate=start,
                                 count=1, index=0, hasMore=False, pages=[dict(index=0, returned=1)],
                                 cols=['科目编码', '余额'], colKeys=['code', 'balance'],
                                 colTypes={'code': 'code', 'balance': 'amount'},
                                 totals={'balance': '100.0000'},
                                 rows=[dict(rowId='opening:0:1122:甲:借', cells=['1122', '100.0000'])])
                        if trial is not None:
                            d['trial'] = trial
                        if include_preview:
                            d['preview'] = preview
                    out.append(dict(op=s['op'], ok=True, data=d))
                return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=out)])
            return call
        src = dict(id='t', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                   steps=[trial_step, opening_step], basis='临时试算', unit='元')
        with patch.object(m, '调用主程序', side_effect=make()):
            rec = m.读取来源(Path('程序'), src, 帮助)
        self.assertEqual((rec['stage'], rec['meta']['period']), ('agingTrial', '起算日 2025-01-01'))
        self.assertIn('试算编号 T9', rec['check'])
        self.assertIn('试算标记：是', rec['check'])
        self.assertIn('预览标记：否', rec['check'])
        for label, kwargs in (
            ('编号非当次', dict(opening_id='T8')),
            ('起算日非当次', dict(start='2025-02-01')),
            ('非试算标记', dict(trial=None)),
            ('试算标记为否', dict(trial=False)),
            ('缺试算编号', dict(opening_id='')),
            ('缺预览标记', dict(include_preview=False)),
            ('预览标记非布尔', dict(preview=1)),
        ):
            with self.subTest(label=label), \
                 patch.object(m, '调用主程序', side_effect=make(**kwargs)), \
                 self.assertRaises(ValueError):
                m.读取来源(Path('程序'), src, 帮助)

    def test_试算核实与期初两标记校验及真实导出(self):
        trial_step = dict(op='agingTrial', a=dict(startDate='2025-01-01',
            cutoffDates=['2026-06-30', '2026-12-31'], limitsDays=[365, 730]))
        def source(view, **kw):
            step = dict(op='aging', a=dict(source='trial', view=view, all=True))
            return dict(id='t', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                        steps=[trial_step, step], basis='临时试算', unit='元')
        def call(view, preview=True, trial=True, include_preview=True,
                 include_start=True, data_id='T9', summary_id='T9', start='2025-01-01'):
            def inner(exe, p):
                out = []
                for s in p['steps']:
                    if s['op'] == 'info':
                        d = dict(org='甲公司', book='总账', start=202601, end=202612)
                    elif s['op'] == 'agingTrial':
                        d = dict(resultId=summary_id, startDate='2025-01-01',
                                 cutoffDates=['2026-06-30', '2026-12-31'])
                    elif view == 'opening':
                        d = dict(view='opening', resultId=data_id, count=1, index=0,
                                 hasMore=False, pages=[dict(index=0, returned=1)],
                                 cols=['科目编码', '余额'], colKeys=['code', 'balance'],
                                 colTypes={'code': 'code', 'balance': 'amount'},
                                 totals={'balance': '100.0000'},
                                 rows=[dict(rowId='opening:0:1122:甲:借',
                                            cells=['1122', '100.0000'])])
                    else:
                        d = dict(view='reviews', resultId=data_id, count=1, index=0,
                                 hasMore=False, pages=[dict(index=0, returned=1)],
                                 cols=['记录类型', '金额'], colKeys=['kind', 'amount'],
                                 colTypes={'kind': 'text', 'amount': 'amount'},
                                 totals={'amount': '10.0000'},
                                 rows=[dict(rowId='reviews:0:R:r1', rowKind='判断记录',
                                            cells=['判断记录', '10.0000'])])
                    if view in ('opening', 'reviews'):
                        if include_start:
                            d['startDate'] = start
                        if trial is not None:
                            d['trial'] = trial
                        if include_preview:
                            d['preview'] = preview
                    out.append(dict(op=s['op'], ok=True, data=d))
                return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=out)])
            return inner
        for view in ('opening', 'reviews'):
            for preview in (True, False):
                with patch.object(m, '调用主程序',
                                  side_effect=call(view, preview=preview)):
                    rec = m.读取来源(Path('程序'), source(view), 帮助)
                self.assertEqual(rec['stage'], 'agingTrial')
                self.assertIn('试算编号 T9', rec['check'])
                self.assertIn('试算标记：是', rec['check'])
                self.assertIn(f"预览标记：{'是' if preview else '否'}", rec['check'])
                # 真实导出工作簿：说明文本须写入两种标记，并核验成品。
                q = dict(version=1, mode='single', target=请求()['target'],
                         exe=r'D:\工具\超级小账套.exe', sources=[source(view)],
                         sheets=[dict(name='试算'+view, kind='detail', sources=['t'])])
                with patch.object(m, '检查程序', return_value=帮助), \
                     patch.object(m, '调用主程序', side_effect=call(view, preview=preview)):
                    out = m.执行导出(q)
                self.assertTrue(out['verified'], out)
                self.assertEqual((out['status'], out['items'][0]['written']), ('ok', 1))
                from xml.etree import ElementTree as ET
                from zipfile import ZipFile
                with ZipFile(out['file']) as z:
                    parts = []
                    for n in z.namelist():
                        if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
                            root = ET.fromstring(z.read(n))
                            for c in root.iter():
                                if c.tag.endswith('}c'):
                                    parts.append(''.join(t.text or '' for t in c.iter()
                                                         if t.tag.endswith('}t')))
                xml = '\n'.join(parts)
                self.assertIn('试算编号 T9', xml)
                self.assertIn('试算标记：是', xml)
                self.assertIn(f"预览标记：{'是' if preview else '否'}", xml)
            for label, kwargs in (
                ('缺试算标记', dict(trial=None)),
                ('试算标记为否', dict(trial=False)),
                ('缺预览标记', dict(include_preview=False)),
                ('预览标记非布尔', dict(preview=1)),
                ('起点不符', dict(start='2025-02-01')),
                ('缺起点', dict(include_start=False)),
                ('编号与当前试算不符', dict(data_id='T8')),
                ('缺结果编号', dict(data_id='')),
            ):
                with self.subTest(view=view, label=label), \
                     patch.object(m, '调用主程序', side_effect=call(view, **kwargs)), \
                     self.assertRaises(ValueError):
                    m.读取来源(Path('程序'), source(view), 帮助)

    def test_已保存核实期初分页标记前后一致(self):
        def make(view, mutate):
            def call(exe, p):
                out = []
                n = 600
                for s in p['steps']:
                    if s['op'] == 'info':
                        d = dict(org='甲公司', book='总账', start=202601, end=202612)
                    else:
                        a = s['a']
                        start = a.get('index', 0)
                        rows = [dict(rowId=f'{view}:{i}:{i}',
                                     cells=['判断记录', '1.0000'] if view == 'reviews'
                                     else ['1122', '1.0000'])
                                for i in range(start, min(start + 512, n))]
                        if view == 'reviews':
                            rows = [r | dict(rowKind='判断记录') for r in rows]
                        d = dict(view=view, resultId='R1', count=n, index=start,
                                 hasMore=start + len(rows) < n,
                                 cols=['记录类型', '金额'] if view == 'reviews'
                                 else ['科目编码', '余额'],
                                 colKeys=['kind', 'amount'] if view == 'reviews'
                                 else ['code', 'balance'],
                                 colTypes={'kind': 'text', 'amount': 'amount'} if view == 'reviews'
                                 else {'code': 'code', 'balance': 'amount'},
                                 totals={'amount': '600.0000'} if view == 'reviews'
                                 else {'balance': '600.0000'},
                                 rows=rows)
                        if view == 'opening':
                            d['startDate'] = '2026-01-01'
                        if start:
                            mutate(d)
                    out.append(dict(op=s['op'], ok=True, data=d))
                return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=out)])
            return call
        for view in ('opening', 'reviews'):
            for label, mutate in (
                ('编号', lambda d: d.__setitem__('resultId', 'R2')),
                ('预览标记', lambda d: d.__setitem__('preview', True)),
                ('试算标记', lambda d: d.__setitem__('trial', True)),
            ):
                args = dict(view=view, resultId='R1')
                if view == 'opening':
                    args['startDate'] = '2026-01-01'
                source = dict(id='g', type='cli', book=r'D:\核对\甲.auditbook', scope='result',
                              steps=[dict(op='aging', a=args)],
                              basis='核实记录' if view == 'reviews' else '期初预览', unit='元')
                with self.subTest(view=view, label=label), \
                     patch.object(m, '调用主程序', side_effect=make(view, mutate)), \
                     self.assertRaises(ValueError):
                    m.读取来源(Path('程序'), source, 帮助)

class 五丙(unittest.TestCase):
    def test_m6_核实金额不混算(self):
        t=dict(view='reviews',cols=['金额'],colKeys=['amount'],colTypes={'amount':'amount'},
               totals={},count=2,pendingAmount='10.0000')
        cols,count=m._账龄表头(t,'reviews')
        rec=dict(columns=cols,rows=[[Decimal(10)],[Decimal(20)]])
        self.assertEqual(count,2)
        self.assertEqual(m._账龄合计(rec,t['colKeys'],t),[])
        with self.assertRaises(ValueError):
            m._账龄表头(t,'opening')
        with self.assertRaises(ValueError):
            m._账龄表头(t | dict(totals={'未知列':'2'}),'reviews')
        t['totals']={'amount':'30.0000'}
        self.assertEqual(m._账龄合计(rec,t['colKeys'],t),[])
        t['totals']={'amount':'31.0000'}
        with self.assertRaises(ValueError):
            m._账龄合计(rec,t['colKeys'],t)

    def test_核实记录表注只列待核实金额(self):
        from zipfile import ZipFile
        from xml.etree import ElementTree as ET

        for pending in ('0.0000', '7.1250'):
            with self.subTest(pending=pending):
                q = 请求()
                q['exe'] = r'D:\工具\超级小账套.exe'
                q['sources'] = [dict(来源(), id='a', scope='result', basis='核实记录',
                                    steps=[dict(op='aging', a=dict(view='reviews'))])]
                table = dict(view='reviews', count=1, index=0, hasMore=False,
                             cols=['记录类型', '金额'], colKeys=['kind', 'amount'],
                             colTypes={'kind':'text', 'amount':'amount'}, totals={},
                             pendingAmount=pending, rows=[dict(rowId='R1', rowKind='判断记录',
                                                               cells=['判断记录', '20.0000'])])
                info = dict(org='甲公司', book='总账', start=202601, end=202612)
                def call(exe, p):
                    results = [dict(op=x['op'], ok=True, data=info if x['op']=='info' else table)
                               for x in p['steps']]
                    return 0, dict(ok=True, books=[dict(book=p['book'], ok=True, results=results)])
                with patch.object(m, '检查程序', return_value=帮助), patch.object(m, '调用主程序', side_effect=call):
                    out = m.执行导出(q)
                self.assertTrue(out['verified'], out)
                with ZipFile(out['file']) as z:
                    sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
                note = ''.join(sheet.findall('.//{*}row')[-1].itertext())
                self.assertIn(f'待核实金额 {pending} 元', note)
                self.assertNotIn('20.0000', note)

    def test_m9_上限和预览稿说明(self):
        for v in ([],[1,36500],[365,730,1095,1460,1825]):
            m._校验账龄上限(v)
        for v in ([0],[36501],[True],[1,1],[3,2]):
            with self.assertRaises(ValueError):
                m._校验账龄上限(v)
        doc=(Path(m.__file__).parents[1]/'references'/'操作说明.md').read_text(encoding='utf-8-sig')
        self.assertIn('exportable',doc)
        self.assertIn('预览稿',doc)
        self.assertIn('正式可交付结果',doc)
