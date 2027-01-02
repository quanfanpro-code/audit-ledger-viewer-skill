from pathlib import Path
from tempfile import gettempdir
from uuid import uuid4

def 请求() -> dict:
    meta = dict(org="甲公司", book="总账", period="202606",
                filter="全部", basis="异常清单", unit="元")
    cols = [dict(key="code", label="编号", type="code"),
            dict(key="memo", label="摘要", type="text"),
            dict(key="amt", label="金额", type="amount")]
    src = dict(id="a", type="inline", meta=meta, columns=cols,
               rows=[["0012", "甲公司 ABC 001号", "-4.1250"]])
    target = Path(gettempdir()) / ("查账合成_" + uuid4().hex + ".xlsx")
    return dict(version=1, mode="single", target=str(target), sources=[src],
                sheets=[dict(name="明细", kind="detail", sources=["a"])])


帮助 = dict(version='2.3.0',
          ops=['info', 'query', 'page', 'reports', 'finance', 'pairs', 'aging', 'agingTrial'],
          pages=['序时账', '凭证'], queryFields=['page', 'code', 'from', 'to', 'voucher', 'redOnly'])


def 响应(payload, n=848):
    results = []
    keys = ['code', 'memo', 'dr', 'cr']
    trial_args = next((s.get('a', {}) for s in payload['steps'] if s.get('op') == 'agingTrial'), {})
    for step in payload['steps']:
        op = step['op']
        a = step.get('a', {})
        if op == 'info':
            data = dict(org='甲公司', book='总账', start=202601, end=202612, periods=['202612'])
        elif op == 'agingTrial':
            data = dict(started=a.get('startDate'), cutoff=a.get('cutoffDate'), saved=False,
                        resultId='R1', startDate=a.get('startDate'))
        elif op == 'aging':
            start = a.get('index', 0)
            stop = n if a.get('all') else min(start + 512, n)
            trial = a.get('source') == 'trial'
            data = dict(resultId=a.get('resultId') or 'R1', count=n, index=start, hasMore=not a.get('all') and start + 512 < n,
                        cols=['单位', '期末余额', '三年以上'], colKeys=['party', 'balance', 'over1095'],
                        colTypes=dict(party='text', balance='amount', over1095='amount'),
                        totals=dict(balance=f'{n}.0000', over1095=f'{n}.0000'),
                        startDate=a.get('startDate') or trial_args.get('startDate') or '2025-01-01',
                        cutoffDate=a.get('cutoffDate') or trial_args.get('cutoffDate') or '2026-12-31',
                        preview=False, trial=trial,
                        rows=[dict(rowId=str(i), rowKind='aging', cells=[f'单位{i+1}', '1.0000', '1.0000'])
                              for i in range(start, stop)])
            if a.get('all'):
                data['pages'] = [dict(index=i, returned=min(512, n - i)) for i in range(0, n, 512)]
        elif op == 'query':
            data = dict(count=n,cols=['编码','摘要','借方金额','贷方金额'],colKeys=keys,
                        debit=str(n),credit='0',lines=True)
        elif op == 'page':
            start = a['index']
            data = dict(colKeys=keys,rows=[dict(rowId=str(i),rowKind='entry',voucherKey='凭证1',
                cells=['0001','重复内容','1.0000','0']) for i in range(start,min(start+512,n))])
        else:
            data = dict(cols=['项目','金额'],colKeys=['name','dr'],rows=[['收入','120.0001']])
        results.append(dict(op=op,ok=True,data=data))
    return 0,dict(ok=True,books=[dict(book=payload['book'],ok=True,results=results)])

def 原账响应(exe,payload):
    rc,obj = 响应(payload,513)
    for item in obj['books'][0]['results']:
        if item['op'] == 'aging':
            item['data'].update(view='reconcile',preview=True,
                subjectCutoff=[dict(raw='22410401',code='2241',basis='滚算',top=False,
                    control='1.0000',parts='1.0000',gap='0.0000')],
                yearBridges=[dict(raw='112301',unit='甲',year=2026,previous='1.0000',
                    opening=None,gap=None,status='缺行',blocking=True)],
                yearObservations=[dict(raw='112302',unit='乙',year=2025,previous=None,
                    opening='0.0000',gap=None,status='缺行',blocking=False)],
                startDetails=['起算依据'],cutoffDetails=['截止依据'],blockers=['分户断档'],
                startGaps=[dict(code='1123',unknown=True,gap='0.0000')])
    return rc,obj
