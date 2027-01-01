import json
import re
import unittest
from pathlib import Path
from unittest.mock import patch

from scripts import 查账表格导出 as m
from tests.样本 import 请求, 帮助, 响应


class 技能测试(unittest.TestCase):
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
        self.assertFalse(mapping['美化普通 Excel 文件。'])
        self.assertFalse(mapping['请批量导入建账。'])

    def test_技能入口与示例实跑(self):
        skill = Path('SKILL.md').read_text(encoding='utf-8')
        for key in ('查账表格导出.py','inline','cli','exportOriginal','pack'):
            self.assertIn(key,skill)
        doc = Path('references/操作说明.md').read_text(encoding='utf-8-sig')
        examples = [json.loads(s) for s in re.findall(r'\x60{3}json\n(.*?)\x60{3}',doc,re.S)]
        requests = [q for q in examples if q.get('version') == 1]
        self.assertEqual([{s['type'] for s in q['sources']} for q in requests],
                         [{'inline'},{'cli'},{'inline','cli'}])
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
