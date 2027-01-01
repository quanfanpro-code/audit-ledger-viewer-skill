"""阶段五独立验收，全部使用合成资料。"""
import json
import subprocess
import unittest
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from scripts import 查账表格导出 as m
from tests.样本 import 请求, 帮助, 响应
from tests.测试规划 import 公式请求, 规划
from tests.测试取数 import 混合


def 对比():
    q = 请求()
    a = q['sources'][0]
    a['rows'] = [['001','甲',100]]
    q['sources'].append(a | dict(id='b',meta=a['meta'] | dict(org='乙公司'),rows=[['001','乙',-80]]))
    q['mode'] = 'compare'
    q['sheets'][0].update(kind='comparison',sources=['a','b'],matchKeys=['code'])
    return q


class 验收(unittest.TestCase):
    def test_分页返回日期列保留原值并按日期导出(self):
        def 取数(exe,payload):
            code,data = 响应(payload,1)
            for result in data['books'][0]['results']:
                part = result['data']
                if 'colKeys' in part:
                    part['colKeys'] = ['code','date','dr','cr']
                if 'cols' in part:
                    part['cols'][1] = '日期'
                if 'rows' in part:
                    part['rows'][0]['cells'][1] = '20260630'
            return code,data
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',取数):
            out = m.执行导出(混合())
        self.assertTrue(out['verified'],out)
        with ZipFile(out['file']) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet3.xml'))
        self.assertEqual(sheet.findtext(".//{*}c[@r='B3']/{*}v"),'46203')

    def test_隐藏级次也不能重复加总(self):
        q = 公式请求()
        s,sh = q['sources'][0],q['sheets'][0]
        s['columns'][0].update(key='level',label='科目级次')
        s['rows'] = [['1','父',100],['2','子',40],['2','子',60]]
        sh.update(columns=s['columns'][1:],calculations=sh['calculations'][2:3])
        self.assertEqual(m.执行导出(q)['status'],'error')

    def test_横向对比不得漏列却报告写入(self):
        q = 对比()
        q['sheets'][0]['columns'] = [q['sources'][0]['columns'][2] | dict(source='a')]
        self.assertEqual(m.执行导出(q)['status'],'error')

    def test_摘要有可核金额和差异(self):
        q = 对比()
        out = m.执行导出(q)
        self.assertTrue(out['verified'])
        with ZipFile(out['file']) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        text = ''.join(sheet.itertext())
        for word in ('金额','差异','100','-80'):
            self.assertIn(word,text)

    def test_超限静态合计保留全部小数(self):
        q = 公式请求()
        q['sources'][0]['rows'][0][2] = '1e50'
        q['sources'][0]['rows'][1][2] = '0.0001'
        f = 规划(q)['sheets'][0]['formulas'][0]
        self.assertEqual(f['value'],Decimal('1'+'0'*50+'.0001'))
        self.assertFalse(f['expr'])

    def test_精度超出显示范围有提示(self):
        q = 请求()
        q['sources'][0]['rows'][0][2] = '0.00001'
        self.assertTrue(any('四位' in x for x in 规划(q)['sheets'][0]['notes']))

    def test_重复展示仍能核验合计(self):
        q = 公式请求()
        q['sheets'].insert(0,dict(name='原始行',kind='detail',sources=['a']))
        out = m.执行导出(q)
        self.assertTrue(out['verified'],out)
        self.assertEqual(out['items'][0]['written'],3)

    def test_回读不信任规划中差额的错误引用(self):
        q = 公式请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        plan['sheets'][0]['formulas'][3]['expr'] = 'B7-B7'
        target = Path(q['target'])
        m.写入工作簿(plan,target)
        with self.assertRaises(ValueError):
            m.只读核验(target,records,plan)

    def test_回读校验关系类型及工作簿兼容前缀(self):
        q = 请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        target = Path(q['target'])
        m.写入工作簿(plan,target)
        for key,old,new in [
            ('xl/_rels/workbook.xml.rels',b'/worksheet"',b'/invalid"'),
            ('xl/workbook.xml',b'<workbook ',b'<workbook xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14" ')]:
            bad = Path(请求()['target'])
            with ZipFile(target) as z, ZipFile(bad,'x') as w:
                self.assertIn(old,z.read(key))
                for n in z.namelist():
                    data = z.read(n)
                    w.writestr(n,data.replace(old,new,1) if n==key else data)
            with self.subTest(key=key), self.assertRaises(ValueError):
                m.只读核验(bad,records,plan)

    def test_超时保留独立直传并脱敏(self):
        with patch.object(m,'检查程序',return_value=帮助),patch('subprocess.run',side_effect=subprocess.TimeoutExpired('敏感信息',1)):
            try:
                out = m.执行导出(混合())
            except subprocess.TimeoutExpired:
                self.fail('超时异常未转为部分完成')
        self.assertEqual((out['status'],out['verified']),('partial',True))
        self.assertNotIn('敏感信息',str(out))
        self.assertIn('超时',out['items'][1]['reason'])

    def test_无效期间不回显原始内容(self):
        def run(exe,p):
            code,obj = 响应(p,3)
            obj['books'][0]['results'][0]['data']['start'] = '敏感信息'
            return code,obj
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=run):
            out = m.执行导出(混合())
        self.assertEqual(out['status'],'partial')
        self.assertNotIn('敏感信息',json.dumps(out,ensure_ascii=False))

    def test_无效选区不得扩成全部明细(self):
        q = 混合()
        q['sources'][1]['rects'] = [[0,0,0,0]]
        with self.assertRaises(ValueError):
            m.校验请求(q)

    def test_独占创建瞬间发生重名(self):
        q = 请求()
        target = Path(q['target'])
        original = Path.open
        def raced(path,mode='r',*args,**kwargs):
            if path == target and mode=='xb':
                with original(path,'xb') as f:
                    f.write(b'keep')
            return original(path,mode,*args,**kwargs)
        with patch.object(Path,'open',raced):
            out = m.执行导出(q)
        self.assertEqual(out['status'],'error')
        self.assertEqual(target.read_bytes(),b'keep')

    def test_写盘中断报告已出现的目标(self):
        q = 请求()
        def broken(src,dst,length):
            dst.write(b'partial')
            raise OSError('模拟空间不足')
        with patch.object(m,'copyfileobj',broken):
            out = m.执行导出(q)
        self.assertEqual((out['status'],out['file']),('error',None))
        self.assertIn(q['target'],out['items'][-1]['reason'])

    def test_直连明细保留行和凭证标识(self):
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,3)):
            out = m.执行导出(混合())
        self.assertTrue(out['verified'])
        with ZipFile(out['file']) as z:
            sheet = ET.fromstring(z.read('xl/worksheets/sheet3.xml'))
        text = ''.join(sheet.itertext())
        self.assertIn('凭证1',text)
        self.assertIn('行标识',text)

    def test_摘要不照抄错误计划(self):
        q = 对比()
        records = [m.规范直传(s) for s in q['sources']]
        plan = m.规划工作簿(q,records)
        rows = plan['sheets'][0]['rows']
        rows[0] = rows[0][:2]+('failed',)+rows[0][3:]
        target = Path(q['target'])
        m.写入工作簿(plan,target)
        with self.assertRaises(ValueError):
            m.只读核验(target,records,plan)

    def test_多账金额须有归属且不可混加(self):
        for omit in (True,False):
            q = 请求()
            q['mode'] = 'compare'
            a = q['sources'][0]
            a['meta'] = dict(books=[dict(key=k,org=k,book='账',period='202606',basis='余额') for k in '甲乙'],
                             basis='余额',filter='全部',unit='元')
            a['columns'][2]['bookKey'] = '甲'
            a['columns'].append(dict(key='b',label='余额',type='amount'))
            a['rows'][0].append(80)
            if not omit:
                a['columns'][-1]['bookKey'] = '乙'
                q['sheets'][0]['calculations'] = [dict(id='sum',op='total',label='合计',
                    inputs=[dict(source='a',key=k) for k in ('amt','b')])]
            with self.subTest(omit=omit):
                self.assertEqual(m.执行导出(q)['status'],'error')

    def test_15位和结果进位(self):
        q = 公式请求()
        q['sources'][0]['rows'][0][2] = '999999999999999'
        out = m.执行导出(q)
        self.assertTrue(out['verified'])
        with ZipFile(out['file']) as z:
            p = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        self.assertEqual(p.findtext(".//{*}c[@r='C3']/{*}v"),'999999999999999')
        self.assertIsNone(p.find(".//{*}c[@r='B7']/{*}f"))
        self.assertEqual(''.join(p.find(".//{*}c[@r='B7']").itertext()),'1000000000000059')

    def test_实际期间不容越界(self):
        q = 混合()
        q['sources'][1]['steps'][0]['a']['q'].update({'from':202701,'to':202701})
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,3)):
            out = m.执行导出(q)
        self.assertEqual(out['status'],'partial')

    def test_无效公式先于查账拒绝(self):
        q = 混合()
        q['sheets'][0]['calculations'] = [dict(id='x',label='差额',op='difference',inputs=[dict(calc='x')]*2)]
        with self.assertRaises(ValueError):
            m.校验请求(q)

    def test_缺项失败不声称实取零行(self):
        a = 请求()['sources'][0]
        self.assertIsNone(m.规范直传(a | dict(rows=[],status='missing',reason='缺表'))['read'])

    def test_错误跨账范围与选择键保护(self):
        q = 对比()
        q['sources'][1]['meta']['filter'] = '仅红字'
        self.assertEqual(len(规划(q)['sheets']),3)

    def test_一致行数下核验横向来源定位(self):
        q = 对比()
        records = [m.规范直传(s) for s in q['sources']]
        plan = m.规划工作簿(q,records)
        page = plan['sheets'][1]
        page['columns'][-1]['label'] = '误归甲公司'
        target = Path(q['target'])
        m.写入工作簿(plan,target)
        with self.assertRaises(ValueError):
            m.只读核验(target,records,plan)

    def test_超限字面原值保留(self):
        q = 请求()
        q['sources'][0]['rows'][0][2] = '+001234567890123456.00'
        out = m.执行导出(q)
        self.assertTrue(out['verified'])
        with ZipFile(out['file']) as z:
            p = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        self.assertEqual(''.join(p.find(".//{*}c[@r='C3']").itertext()),'+001234567890123456.00')

    def test_借贷核对不能隐藏不同明细类型(self):
        q = 混合()
        q['sheets'][1]['calculations'] = [dict(id='a',op='total',label='合计',inputs=[dict(source='b',key='dr')])]
        def run(exe,p):
            rc,obj = 响应(p,3)
            for step in obj['books'][0]['results']:
                if step['op']=='page':
                    step['data']['rows'][0]['rowKind'] = 'subtotal'
            return rc,obj
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=run):
            out = m.执行导出(q)
        self.assertNotEqual(out['status'],'ok')

    def test_期间缺失不能按请求伪造(self):
        q = 混合()
        q['sources'][1]['steps'][0]['a']['q'].update({'from':202601,'to':202606})
        def run(exe,p):
            rc,obj = 响应(p,3)
            obj['books'][0]['results'][0]['data'].pop('start')
            return rc,obj
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=run):
            out = m.执行导出(q)
        self.assertEqual(out['status'],'partial')

    def test_零分母后再引用不静默归零(self):
        q = 公式请求()
        q['sources'][0]['rows'][2][2] = '0'
        f = 规划(q)['sheets'][0]['formulas'][4]
        self.assertEqual(f['value'],'无法计算')
        self.assertIn('COUNT(',f['expr'])

    def test_文件有效前缀的作用域(self):
        q = 请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        path,bad = Path(q['target']),Path(请求()['target'])
        m.写入工作簿(plan,path)
        with ZipFile(path) as z, ZipFile(bad,'x') as w:
            for n in z.namelist():
                data = z.read(n)
                if n=='xl/worksheets/sheet1.xml':
                    data = data.replace(b'<sheetPr>',b'<sheetPr xmlns:test="urn:example">')
                    data = data.replace(b'<sheetData>',b'<sheetData xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="test">')
                w.writestr(n,data)
        with self.assertRaises(ValueError):
            m.只读核验(bad,records,plan)

    def test_页失败指出具体步骤(self):
        def run(exe,p):
            rc,obj = 响应(p,3)
            for step in obj['books'][0]['results']:
                if step['op']=='page':
                    step.update(ok=False,error='模拟敏感信息')
            return rc,obj
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=run):
            out = m.执行导出(混合())
        self.assertEqual(out['items'][1]['stage'],'page')
        self.assertNotIn('模拟敏感信息',str(out))

    def test_子进程都有超时上限(self):
        with patch('subprocess.run',return_value=subprocess.CompletedProcess([],0,b'{}')) as run:
            m.调用主程序(Path('测试程序'),{})
        self.assertGreater(run.call_args.kwargs.get('timeout',0),0)

    def test_压缩失败有结构化状态(self):
        from zipfile import LargeZipFile
        with patch.object(m,'写入工作簿',side_effect=LargeZipFile('模拟容量不足')):
            try:
                out = m.执行导出(请求())
            except LargeZipFile:
                self.fail('大文件异常穿透管道')
        self.assertEqual((out['status'],out['file']),('error',None))

    def test_格式化错误不泄漏(self):
        with patch.object(m,'只读核验',side_effect=ValueError('敏感原值')):
            out = m.执行导出(请求())
        self.assertNotIn('敏感原值',str(out))

    def test_同一金额列与数量列不得混加(self):
        q = 公式请求()
        a,sh = q['sources'][0],q['sheets'][0]
        a['columns'].append(dict(key='qty',type='quantity',label='数量'))
        for row in a['rows']:
            row.append('1')
        sh['calculations'] = [dict(id='a',op='total',label='合计',inputs=[dict(source='a',key=k) for k in ('amt','qty')])]
        self.assertEqual(m.执行导出(q)['status'],'error')

    def test_分组引用不能跨账套被误算(self):
        q = 公式请求()
        a = q['sources'][0]
        a['columns'][0].update(type='text',key='bookKey')
        a['meta'] = dict(books=[dict(key=k,org=k,book='账',period='202606',basis='余额') for k in '甲乙'],
                         basis='余额',filter='全部',unit='元')
        q['mode'] = 'compare'
        a['rows'] = [['甲','项目',100],['乙','项目',-80]]
        q['sheets'][0]['calculations'] = [dict(id='a',op='total',label='合计',
                                                inputs=[dict(source='a',key='amt',group={'bookKey':'甲'})])]
        f = 规划(q)['sheets'][-1]['formulas'][0]
        self.assertEqual(f['value'],100)

    def test_回读核对内容类型(self):
        q = 请求()
        records = [m.规范直传(q['sources'][0])]
        plan = m.规划工作簿(q,records)
        path,bad = Path(q['target']),Path(请求()['target'])
        m.写入工作簿(plan,path)
        with ZipFile(path) as z, ZipFile(bad,'x') as w:
            for n in z.namelist():
                data = z.read(n)
                if n=='[Content_Types].xml':
                    self.assertIn(b'spreadsheetml.worksheet+xml',data)
                    data = data.replace(b'spreadsheetml.worksheet+xml',b'unknown+xml')
                w.writestr(n,data)
        with self.assertRaises(ValueError):
            m.只读核验(bad,records,plan)

    def test_原始数值超限后占比静态结果(self):
        q = 公式请求()
        q['sources'][0]['rows'][0][2] = '1234567890123456'
        f = 规划(q)['sheets'][0]['formulas']
        self.assertFalse(f[5]['expr'])
        self.assertNotEqual(f[5]['value'],1)

    def test_单次跨页选区保留列限制(self):
        q = 混合()
        q['sources'][1].update(scope='selection',rects=[[511,0,512,0]])
        with patch.object(m,'检查程序',return_value=帮助),patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,848)):
            out = m.执行导出(q)
        self.assertTrue(out['verified'])
        self.assertEqual(out['items'][1]['written'],2)
        with ZipFile(out['file']) as z:
            p = ET.fromstring(z.read('xl/worksheets/sheet3.xml'))
        self.assertEqual(p.find('{*}autoFilter').get('ref'),'A2:A4')
        self.assertNotIn('重复内容',''.join(p.itertext()))

    def test_无效数值范围和显示尾零(self):
        self.assertFalse(m.超限(Decimal('1.00000000000000000000e-8')))
        self.assertTrue(m.超限(Decimal('1e-308')))
