import unittest
from decimal import Decimal
from scripts import 查账表格导出 as m
from tests.样本 import 请求


def 规划(q):
    return m.规划工作簿(q, [m.规范直传(s) for s in q['sources']])


def 公式请求():
    q = 请求()
    s = q['sources'][0]
    s['rows'] = [['1','甲','40'], ['2','甲','60'], ['3','乙','100']]
    def 值(组):
        return dict(source='a', key='amt', group={'memo':组} if 组 else {})
    def 算(id, op, *inputs):
        return dict(id=id, label=id, op=op, inputs=list(inputs))
    first, base, total = (dict(calc=k) for k in ('甲','乙','总计'))
    q['sheets'][0]['calculations'] = [
        算('甲','subtotal',值('甲')), 算('乙','subtotal',值('乙')),
        算('总计','total',值('')), 算('差额','difference',first,base),
        算('变动率','changeRate',first,base), 算('占比','share',first,total)]
    return q


class 规划测试(unittest.TestCase):
    def setUp(self):
        self.assertTrue(hasattr(m, '规划工作簿'), '缺少工作簿规划')

    def test_末行决定整列精度(self):
        q = 请求()
        s = q['sources'][0]
        for n, v in [(2,'1200.5000'),(3,'-4.1250'),(4,'0.0001')]:
            s['rows'].append(['001','=1+2',v])
            s['rows'][0][2] = None
            p = 规划(q)['sheets'][0]
            self.assertEqual((p['headerRow'], p['decimals']['amt']), (2,n))

    def test_分表预留(self):
        for n, tail, want in [(1048574,0,[1048574]), (1048575,0,[1048574,1]),
                              (1048574,1,[1048573,1]),(0,0,[])]:
            self.assertEqual(m.分段行数(n,2,tail),want)
        with self.assertRaises(ValueError):
            m.分段行数(1,1048576,0)

    def test_字体阈值和标题(self):
        q = 请求()
        q['sheets'][0].update(title='分析',subtitle='按原值')
        for n in (9999,10000,10001):
            q['sources'][0]['rows'] = [['1','甲A',1]] * n
            p = 规划(q)['sheets'][0]
            self.assertEqual((p['rich'], p['headerRow']), (n <= 10000,4))

    def test_分组合计只用明细(self):
        p = 规划(公式请求())['sheets'][0]
        f = p['formulas']
        self.assertEqual([v['value'] for v in f], [100,100,200,0,0,Decimal('0.5')])
        self.assertEqual(f[0]['expr'], 'SUM(C3:C4)')
        self.assertEqual(f[2]['expr'], 'SUM(C3:C5)')
        self.assertIn('IF(',f[4]['expr'])

    def test_零分母和循环(self):
        q = 公式请求()
        q['sources'][0]['rows'][2][2] = '0'
        self.assertIn('无法',规划(q)['sheets'][0]['formulas'][4]['value'])
        q['sheets'][0]['calculations'][0]['inputs'] = [dict(calc='甲')]
        with self.assertRaises(ValueError):
            规划(q)

    def test_超限值不被漏算(self):
        q = 公式请求()
        q['sources'][0]['rows'][0][2] = '1234567890123456'
        p = 规划(q)['sheets'][0]
        self.assertTrue(any('15' in note for note in p['notes']))
        self.assertEqual(p['formulas'][2]['value'],Decimal('1234567890123616'))
        self.assertFalse(p['formulas'][2]['expr'])
        self.assertFalse(p['formulas'][3]['expr'])

    def test_不可相加(self):
        for typ in ('price','ratio'):
            q = 公式请求()
            q['sources'][0]['columns'][2]['type'] = typ
            with self.assertRaises(ValueError):
                规划(q)
        q = 公式请求()
        calc = q['sheets'][0]['calculations'][2]
        calc['inputs'].append(dict(calc='甲'))
        with self.assertRaises(ValueError):
            规划(q)

    def test_部分完成和全空(self):
        q = 请求()
        a = q['sources'][0]
        a['rows'][0][2] = '0'
        q['sources'] += [a|dict(id='b',rows=[]), a|dict(id='c',rows=[],status='failed',reason='占用')]
        q['sheets'][0]['sources'] += ['b','c']
        p = 规划(q)
        self.assertEqual((p['status'],p['sheets'][0]['name']),('partial','查询说明与核对摘要'))
        self.assertEqual([i['state'] for i in p['items']],['ok','empty','failed'])
        a['rows'] = []
        self.assertEqual(规划(q)['status'],'error')
        self.assertEqual(规划(请求() | dict(sources=[a]))['status'],'empty')

    def test_跨账按键并列不按行拼接(self):
        q = 请求()
        a = q['sources'][0]
        a['rows'] = [['1','甲',100],['2','甲',1]]
        b = a | dict(id='b',meta=a['meta']|dict(org='乙'),rows=[['2','乙',7],['1','乙',-80]])
        q['mode'] = 'compare'
        q['sources'].append(b)
        q['sheets'][0].update(kind='comparison',sources=['a','b'],matchKeys=['code'])
        p = 规划(q)
        self.assertEqual(len(p['sheets']),2)
        self.assertEqual([x for x in p['sheets'][1]['rows'][0] if isinstance(x,Decimal)], [100,-80])
        b['rows'][0][0] = '1'
        self.assertEqual(len(规划(q)['sheets']),3)

    def test_重名及跨级原值(self):
        q = 请求()
        a = q['sources'][0]
        a['rows'] = [['1','父',100],['11','子',40],['12','子',60]]
        q['sheets'] = [q['sheets'][0]|dict(name='同/名'*14) for _ in range(2)]
        pages = 规划(q)['sheets']
        self.assertEqual(len(set(p['name'] for p in pages)), len(pages))
        for p in pages:
            self.assertTrue(len(p['name']) <= 31 and '/' not in p['name'])
            self.assertFalse(p['formulas'])
