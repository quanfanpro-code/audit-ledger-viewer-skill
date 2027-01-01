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


帮助 = dict(version='2.2.0', ops=['info','query','page','reports','finance','pairs'],
          pages=['序时账','凭证'], queryFields=['page','code','from','to','voucher','redOnly'])


def 响应(payload, n=848):
    results = []
    keys = ['code','memo','dr','cr']
    for step in payload['steps']:
        op = step['op']
        if op == 'info':
            data = dict(org='甲公司',book='总账',start=202601,end=202606,periods=['202606'])
        elif op == 'query':
            data = dict(count=n,cols=['编码','摘要','借方金额','贷方金额'],colKeys=keys,
                        debit=str(n),credit='0',lines=True)
        elif op == 'page':
            start = step['a']['index']
            data = dict(colKeys=keys,rows=[dict(rowId=str(i),rowKind='entry',voucherKey='凭证1',
                cells=['0001','重复内容','1.0000','0']) for i in range(start,min(start+512,n))])
        else:
            data = dict(cols=['项目','金额'],colKeys=['name','dr'],rows=[['收入','120.0001']])
        results.append(dict(op=op,ok=True,data=data))
    return 0,dict(ok=True,books=[dict(book=payload['book'],ok=True,results=results)])
