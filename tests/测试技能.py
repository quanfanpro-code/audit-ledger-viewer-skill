import json
import re
import unittest
from pathlib import Path
from unittest.mock import patch

from scripts import 查账表格导出 as m
from tests.样本 import 请求, 帮助, 响应


class 技能测试(unittest.TestCase):
    def test_联调_查账路由与版本边界(self):
        cases = {x['id']:x for x in json.loads(Path('test-prompts.json').read_text('utf8'))}
        triggers = {x['query']:x['should_trigger'] for x in json.loads(Path('trigger-tests.json').read_text('utf8'))}
        for key,words in [('aging-gap',['yearBridges','yearObservations','滚算','不填零']),
                          ('aging-stale',['版本已失效','不自动试算']),
                          ('aging-export',['preview','trial','全部截止日','当前范围'])]:
            self.assertIn(key,cases)
            self.assertTrue(triggers[cases[key]['prompt']])
            for word in words:
                self.assertIn(word,' '.join(cases[key]['checks']))
        self.assertFalse(triggers['用原始 Excel 明细表算账龄并核对跨年分户。'])
        self.assertFalse(triggers['把超级小账套里的转户判断改成已确认并保存。'])
        for file in ['README.md','SKILL.md','references/操作说明.md']:
            text = Path(file).read_text('utf-8-sig')
            for word in ('2.2.0','2.3.0','财务分析 → 账龄分析','原账核对','核销','临时试算','已失效'):
                self.assertIn(word,text,file)
            self.assertNotIn('报表与分析 → 账龄分析',text)


    def test_题库及正反例(self):
        cases = json.loads(Path('test-prompts.json').read_text(encoding='utf-8'))
        ids = [r['id'] for r in cases]
        self.assertEqual(len(set(ids)),len(ids))
        self.assertTrue({'dev-1','dev-2','hold-1','hold-2','excel-inline','excel-cli',
                         'excel-mixed','excel-empty','excel-original'} <= set(ids))
        for item in cases:
            self.assertTrue(item['prompt'] and item['checks'])
        questions = json.loads(Path('trigger-tests.json').read_text(encoding='utf-8'))
        mapping = {r['query']:r['should_trigger'] for r in questions}
        self.assertEqual(len(mapping),len(questions))
        self.assertTrue(mapping['超级小账套的分录已核清，整理异常底稿并出 Excel。'])
        self.assertTrue(mapping['查超级小账套并横向对比各账簿的余额。'])
        self.assertTrue(mapping['查一下超级小账套已算好的三年以上应收账款。'])
        self.assertTrue(mapping['用超级小账套按今年六月底试算账龄，不要保存。'])
        self.assertFalse(mapping['美化普通 Excel 文件。'])
        self.assertFalse(mapping['请批量导入建账。'])
        self.assertFalse(mapping['根据原始明细表出一份账龄分析表。'])

    def test_技能入口与示例实跑(self):
        skill = Path('SKILL.md').read_text(encoding='utf-8')
        for key in ('查账表格导出.py','inline','cli','exportOriginal','pack'):
            self.assertIn(key,skill)
        doc = Path('references/操作说明.md').read_text(encoding='utf-8-sig')
        examples = [json.loads(s) for s in re.findall(r'\x60{3}json\n(.*?)\x60{3}',doc,re.S)]
        requests = [q for q in examples if q.get('version') == 1]
        self.assertEqual([{s['type'] for s in q['sources']} for q in requests],
                         [{'inline'},{'cli'},{'inline','cli'},{'cli'}])
        for q in requests:
            # 文档中的虚构路径仅用于示意，测试只写独立的合成样本。
            q['target'] = 请求()['target']
            q = m.解析请求(json.dumps(q).encode())
            with patch.object(m,'检查程序',return_value=帮助) as check, \
                 patch.object(m,'调用主程序',side_effect=lambda exe,p:响应(p,848)) as call:
                out = m.执行导出(q)
            self.assertEqual((out['status'],out['verified']),('ok',True),out)
            direct = all(s['type']=='inline' for s in q['sources'])
            self.assertEqual(check.call_count,0 if direct else 1)
            self.assertEqual(call.call_count,0 if direct else 2)
            if not direct:
                self.assertIn(848,[i['written'] for i in out['items']])

    def test_原始导出和写账不能从新入口调用(self):
        from tests.测试取数 import 混合
        for op in ('export','exportOriginal','pack','import','saveMapping'):
            q = 混合()
            q['sources'][1]['steps'] = [dict(op=op)]
            with patch('subprocess.run',side_effect=AssertionError('不允许启动')):
                out = m.执行导出(q)
            self.assertEqual(out['status'],'error')
            self.assertFalse(Path(q['target']).exists())
