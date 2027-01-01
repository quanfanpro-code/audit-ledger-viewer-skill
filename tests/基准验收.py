"""只用合成数据实写工作簿，逐个回读后输出计时记录。"""
import json
import platform
import statistics
import sys
from pathlib import Path
from tempfile import gettempdir
from uuid import uuid4
from unittest.mock import patch
from xml.parsers import expat
from zipfile import ZipFile

from scripts import 查账表格导出 as m
from tests.样本 import 请求
from tests.测试规划 import 公式请求


def 判定耗时(n: int, ms: float) -> str:
    if n == 100000 and 5000 < ms <= 8000:
        return '上限内'
    limit = 200 if 0<n<=1000 else {10000:1000,100000:5000}[n]
    return '达标' if ms <= limit else '超时'


def 构造样本(n: int) -> dict:
    q = 请求()
    src = q['sources'][0]
    labels = '行标识 日期 凭证号 科目代码 科目名称 摘要 辅助对象 部门 借方 贷方'.split()
    types = 'code date code code text text text text amount amount'.split()
    src['columns'] = [dict(key=str(i),label=k,type=t) for i,(k,t) in enumerate(zip(labels,types))]
    src['rows'] = [[str(i+1),f'2026-06-{i%28+1:02}',f'{i//2+1:07}','0012','银行存款',
                    f'退款 AB{i+1}号',f'甲公司 A{i%1000:03}号','财务部',
                    '-1234.125' if i%7==0 else ('0' if i%2 else '1234.50'),
                    None if i%2==0 else '120.00'] for i in range(n)]
    src['rows'][-1][8] = '0.0001'
    return q


def 公式样本():
    q = 公式请求()
    q['sources'][0]['columns'][0].update(type='text',label='混合文本')
    q['sources'][0]['rows'][0][0] = '甲公司 ABC 001号'
    return q


def 核对序号(path,n):
    count = 0
    counts = []
    with ZipFile(path) as z:
        for name in z.namelist():
            if not name.startswith('xl/worksheets/'):
                continue
            before = count
            chars = []
            def start(tag,attrs):
                if tag=='c':
                    chars.clear()
            def end(tag):
                nonlocal count
                if tag=='c' and ''.join(chars).isdigit():
                    count += 1
                    if int(''.join(chars))!=count:
                        raise ValueError('序号缺失或重复')
            p = expat.ParserCreate()
            p.StartElementHandler = start
            p.CharacterDataHandler = chars.append
            p.EndElementHandler = end
            with z.open(name) as stream:
                p.ParseFile(stream)
            counts.append(count-before)
    if count!=n or counts!=[1048574]+([1] if n==1048575 else []):
        raise ValueError(counts)
    return counts


def 峰值内存():
    import ctypes as ct
    # Windows PROCESS_MEMORY_COUNTERS 的两个 DWORD 后依次为八个指针宽度计数器。
    class Counters(ct.Structure):
        _fields_ = [('cb',ct.c_uint32),('faults',ct.c_uint32),('values',ct.c_size_t*8)]
    c = Counters()
    if not ct.windll.psapi.GetProcessMemoryInfo(ct.c_void_p(-1),ct.byref(c),ct.sizeof(c)):
        raise OSError('无法取得峰值工作集')
    return round(c.values[0]/1048576,1)


def 运行基准():
    root = Path(gettempdir())/('查账验收_'+uuid4().hex[:10])
    root.mkdir()
    print(root,flush=True)
    facts = []
    def run(q,label,n):
        path = root/(label+'.xlsx')
        q['target'] = str(path)
        result = m.执行导出(q)
        if not result['verified'] or result['status']!='ok':
            raise ValueError(result)
        row = dict(sample=label,rows=n,**result['timingMs'],bytes=path.stat().st_size,
                   peakMiB=峰值内存(),verified=True)
        facts.append(row)
        print(json.dumps(row,ensure_ascii=False),flush=True)
        return row

    passed = True
    for n in (1000,10000,100000):
        q = 构造样本(n)
        run(q,f'预热{n}',n)
        times = [run(q,f'正式{n}_{i}',n)['write'] for i in range(1,6)]
        passed &= all(判定耗时(n,t)!='超时' for t in times)
        print(n,statistics.median(times),max(times),sum(t<=5000 for t in times),flush=True)
    run(公式样本(),'联动样本',3)
    q = 公式样本()
    q['sources'][0]['rows'][0][2] = '1234567890123456.0001'
    q['sources'][0]['rows'][2][2] = '0'
    run(q,'保真样本',3)
    for n in (999,1000,9999,10000,10001,50000,100000):
        q = 构造样本(n)
        if n in (9999,10000,10001):
            run(q,f'默认{n}',n)
            with ZipFile(q['target']) as z:
                with z.open('xl/worksheets/sheet1.xml') as stream:
                    if (b'<rFont' in stream.read(64000)) != (n<=10000):
                        raise ValueError('分段切换错误')
        plan = m.规划工作簿
        for flag in (True,False):
            def 对照(req, records):
                obj = plan(req,records)
                for p in obj['sheets']:
                    p['rich'] = flag
                return obj
            with patch.object(m,'规划工作簿',对照):
                run(q,('分段' if flag else '主题')+str(n),n)
    for n in (1048574,1048575):
        q = 请求()
        src = q['sources'][0]
        src['columns'] = [dict(key='id',label='序号',type='code')]
        src['rows'] = [[str(i+1)] for i in range(n)]
        run(q,f'续表{n}',n)
        print('明细分界',核对序号(q['target'],n),flush=True)
    q = 请求()
    src = q['sources'][0]
    src['columns'] = [src['columns'][0],src['columns'][2]]
    src['rows'] = [['常规','0']] * 1048575
    src['rows'][0] = ['跨页','40']
    src['rows'][-1] = ['跨页','60']
    q['sheets'][0].update(title='跨页核对',notes=['核对分段'],calculations=[
        dict(id='part',op='subtotal',label='跨页小计',inputs=[dict(source='a',key='amt',group={'code':'跨页'})]),
        dict(id='total',op='total',label='合计',inputs=[dict(calc='part')])])
    run(q,'跨页合计',1048575)
    with ZipFile(q['target']) as z:
        tail = z.read('xl/worksheets/sheet2.xml')
        if tail.count(b'<v>100</v>') != 2 or b'!B4' not in tail:
            raise ValueError('跨页小计或合计不符')
    with (root/'实测.json').open('x',encoding='utf-8') as f:
        json.dump(dict(python=sys.version,system=platform.platform(),samples=facts),f,ensure_ascii=False,indent=2)
    if not passed:
        raise SystemExit('超时')


if __name__=='__main__':
    运行基准()
