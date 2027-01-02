"""将只读查账结果导出为 Excel。"""
import csv
import subprocess
from typing import TextIO
from collections.abc import Iterator
import json
import re
import sys
from datetime import date
from decimal import Decimal, localcontext
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from shutil import copyfileobj
from time import perf_counter_ns
from xml.etree import ElementTree as ET
from xml.parsers import expat
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZIP_DEFLATED, BadZipFile, LargeZipFile, ZipFile

文本类型 = {'code', 'text', 'date'}
数字类型 = {'amount', 'quantity', 'price', 'ratio'}
日期格式, 整数格式 = 169, 170
十进制 = re.compile(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?')
只读操作 = set('query aging agingTrial reports reportsMultiYear previewMapping finance explain pairs pairGroups '
             'auditOverview auditPage auditMembers originalRows source benford months '
             'partyCrossSummary balanceAuxChildren auxDirectory voucherAt voucherNav candidates '
             'voucherCatalog original history accountNames multiDimAccounts'.split())
账龄视图 = set('subjects parties sources reconcile reviews opening'.split())
账龄结果视图 = set('subjects parties sources reconcile'.split())
账龄字段 = set('view source resultId startDate cutoffDate limitsDays includeBills subjectScope '
             'code party partyName codeName band direction side olderThanDays search index all full'.split())
账龄试算字段 = set('startDate cutoffDate cutoffDates limitsDays includeBills subjectScope'.split())


class 核对错误(ValueError):
    """仅包含可对外显示的核对提示。"""
    def __init__(self, message, stage='cli'):
        super().__init__(message)
        self.stage = stage


def 要求(ok, msg):
    if not ok:
        raise 核对错误(msg)


class 保真金额(Decimal):
    """保留超限十进制字符串中的正号、前导零和指数写法。"""
    def __new__(cls, raw):
        value = super().__new__(cls, raw)
        value.raw = raw
        return value

    def __str__(self):
        return self.raw


def 字段(obj, required, optional=''):
    keys = set(required.split())
    要求(isinstance(obj, dict) and keys <= obj.keys() <= keys.union(optional.split()),
       f'请核对字段 {required}')


def 非空(v):
    return isinstance(v, str) and bool(v.strip())


def 唯一对象(pairs):
    obj = dict(pairs)
    要求(len(obj) == len(pairs), '请求字段重复')
    return obj


def _解码(data: bytes) -> dict:
    return json.loads(data.decode('utf-8-sig'), parse_float=Decimal, object_pairs_hook=唯一对象,
                      parse_constant=lambda _: 要求(False, '不接受非有限数'))


def 解析请求(data: bytes) -> dict:
    req = _解码(data)
    校验请求(req)
    return req


def 列定义(cols, extra):
    要求(isinstance(cols, list) and 0 < len(cols) <= 16384, '列数无效')
    for col in cols:
        字段(col, 'key label type', extra)
        要求(非空(col['key']) and 非空(col['label']) and col['type'] in 文本类型 | 数字类型, '列定义无效')


def 规范直传(src: dict) -> dict:
    字段(src, 'type id meta columns rows', 'status reason expected')
    meta, cols, raw = src['meta'], src['columns'], src['rows']
    multi = 'books' in meta
    字段(meta, 'filter basis unit ' + ('books' if multi else 'org book period'), 'trace')
    要求(all(非空(v) for k, v in meta.items() if k != 'books'), '口径信息不全')
    列定义(cols, 'bookKey')
    keys = [c['key'] for c in cols]
    要求(len(set(keys)) == len(keys) and isinstance(raw, list), '列键重复或行数组无效')
    books = {}
    if multi:
        for b in meta['books']:
            字段(b, 'key org book period basis')
            要求(all(map(非空, b.values())) and b['key'] not in books, '账簿键无效')
            books[b['key']] = b
        要求(books and ('bookKey' in keys) != any('bookKey' in c for c in cols), '跨账归属不清')
    for col in cols:
        if multi and 'bookKey' not in keys and col['type'] in 数字类型:
            要求('bookKey' in col, '跨账数字列缺少归属')
        要求('bookKey' not in col or col['bookKey'] in books, '未登记列来源')
    n = len(raw)
    state = src.get('status', 'ok' if n else 'empty')
    reason = src.get('reason', '')
    要求(state in ('ok','empty','failed','missing','skipped') and (state == 'ok') == bool(n), '状态与行数冲突')
    known = state in ('ok','empty')
    要求(isinstance(reason, str) and (known or 非空(reason)), '缺少原因')
    expected = src.get('expected', n if known else None)
    要求('expected' not in src or type(expected) is int and expected >= 0, '预计行数无效')
    numeric = [c['type'] in 数字类型 for c in cols]
    index = keys.index('bookKey') if multi and 'bookKey' in keys else None
    rows = []
    for row in raw:
        要求(isinstance(row, list) and len(row) == len(cols), '明细行宽不符')
        if index is not None:
            要求(row[index] in books and cols[index]['type'] == 'text', '未登记行来源')
        values = []
        for num, v in zip(numeric, row):
            if num and v is not None and v != '':
                要求(type(v) in (int, Decimal) or isinstance(v, str) and 十进制.fullmatch(v), '数字格式错误')
                original = v
                v = Decimal(v)
                要求(v.is_finite(), '非有限数')
                if isinstance(original,str) and str(v)!=original and 超限(v):
                    v = 保真金额(original)
            else:
                要求(v is None or isinstance(v, str), '文本必须是字符串')
            values.append(v)
        rows.append(tuple(values))
    if known and n != expected:
        state, reason, rows = 'failed', '提交行数与预计不符', []
    return dict(id=src['id'], type='inline', meta=meta, columns=cols, rows=rows, state=state,
                expected=expected, read=n if known else None, reason=reason, stage='inline',
                check='按提交行数核对' if 'expected' not in src and known else '')


def 校验请求(req: dict) -> None:
    _检查并收集(req)


def _检查并收集(req):
    records = {}
    字段(req, 'version target mode sources sheets', 'exe')
    要求(type(req['version']) is int and req['version'] == 1 and req['mode'] in ('single','compare'), '版本或模式不符')
    target = Path(req['target'])
    要求(target.is_absolute() and len(target.drive) == 2 and target.suffix.lower() == '.xlsx', '目标须为本地 xlsx 绝对路径')
    ids, books, paths, used = set(), set(), set(), set()
    要求(isinstance(req['sources'],list) and isinstance(req['sheets'],list),'来源与表格须为数组')
    for s in req['sources']:
        sid = s.get('id')
        要求(非空(sid) and sid not in ids, '来源标识重复或为空')
        ids.add(sid)
        if s.get('type') == 'inline':
            records[sid] = 规范直传(s)
            meta = s['meta']
            if 'books' in meta:
                要求(req['mode'] == 'compare', '未授权跨账')
            else:
                books.add((meta['org'], meta['book']))
        else:
            字段(s, 'id type book steps scope basis unit', 'rects')
            要求(s['type'] == 'cli' and Path(s['book']).is_absolute() and 非空(s['basis']) and 非空(s['unit']), 'cli 来源无效')
            要求(非空(req.get('exe')) and Path(req['exe']).is_absolute(), '需要 exe 绝对路径')
            paths.add(Path(s['book']))
            要求(s['scope'] in ('filtered','selection','voucher','result') and s['steps'], '取数范围无效')
            for step in s['steps']:
                字段(step, 'op', 'a')
                要求(step['op'] in 只读操作 and isinstance(step.get('a', {}), dict), '只允许查账步骤')
                if step['op'] in ('aging', 'agingTrial'):
                    allowed = 账龄字段 if step['op'] == 'aging' else 账龄试算字段
                    要求(set(step.get('a', {})) <= allowed, '账龄参数不支持')
            if s['scope'] == 'selection':
                要求(isinstance(s.get('rects'),list) and s['rects'], '缺少选区')
            else:
                要求('rects' not in s, '选区与取数范围冲突')
            for rect in s.get('rects', []):
                要求(len(rect) == 4 and all(type(i) is int and i >= 0 for i in rect)
                   and rect[0] <= rect[2] and rect[1] <= rect[3], '选区无效')
    要求(req['mode'] == 'compare' or max(len(books), len(paths)) <= 1, '未授权跨账')
    for sh in req['sheets']:
        字段(sh, 'name kind sources', 'title subtitle notes columns calculations matchKeys')
        要求(all(非空(sh[k]) for k in ('title','subtitle') if k in sh), '标题必须为文本')
        要求(isinstance(sh.get('notes', []), list) and all(map(非空, sh.get('notes', []))), '注释必须为文本数组')
        refs = sh['sources']
        要求(非空(sh['name']) and sh['kind'] in ('detail','summary','comparison'), '表名或用途无效')
        要求(isinstance(refs, list) and refs and len(refs) == len(set(refs)), '表来源无效')
        used.update(refs)
        if 'columns' in sh:
            列定义(sh['columns'], 'source')
            pairs = [(c.get('source'),c['key']) for c in sh['columns']]
            要求(len(pairs)==len(set(pairs)) and all(sid is None or sid in refs for sid,k in pairs),'列引用重复或无效')
            if len(refs)>1:
                keys = sh.get('matchKeys',[])
                owners = [sid for sid,k in pairs if k not in keys]
                要求(set(owners)==set(refs),'比较列未覆盖全部来源')
        if 'matchKeys' in sh:
            keys = sh['matchKeys']
            要求(isinstance(keys,list) and keys and all(map(非空,keys)) and len(set(keys))==len(keys),'对齐键无效')
        seen = set()
        要求(isinstance(sh.get('calculations',[]),list),'计算项必须为数组')
        for calc in sh.get('calculations',[]):
            字段(calc,'id op inputs label')
            args = calc['inputs']
            要求(非空(calc['id']) and calc['id'] not in seen and 非空(calc['label']) and
               isinstance(args,list) and args,'计算定义不完整')
            要求(calc['op'] in ('subtotal','total') or
               calc['op'] in ('difference','changeRate','share') and len(args)==2,'计算类型或参数个数错误')
            for arg in args:
                if 'calc' in arg:
                    字段(arg,'calc')
                    要求(arg['calc'] in seen,'计算引用缺失或循环')
                else:
                    字段(arg,'source key','group')
                    要求(arg['source'] in refs and 非空(arg['key']) and isinstance(arg.get('group',{}),dict),'计算来源无效')
            seen.add(calc['id'])
    要求(ids and ids == used, '来源引用不完整')
    return records


def 分段行数(n: int, head: int, tail: int) -> list[int]:
    cap = 1048576 - head
    要求(n >= 0 and head >= 0 and 0 <= tail < cap, '固定内容超过工作表容量')
    parts = []
    while n > cap - tail:
        size = min(cap, n - 1)
        parts.append(size)
        n -= size
    return parts + ([n] if n else [])


@lru_cache(16384)
def 列名(i):
    s = ''
    while i:
        i, d = divmod(i-1, 26)
        s = chr(65+d) + s
    return s


def 引用表(name):
    return "'" + name.replace("'", "''") + "'!"


def 超限(v):
    if not isinstance(v, Decimal) or not v:
        return False
    t = Decimal.__str__(v).lstrip('-')
    if 'E' in t:
        mantissa = t.partition('E')[0].replace('.','').rstrip('0')
        return not -307 <= v.adjusted() <= 14 or len(mantissa)>15
    if '.' in t:
        t = t.rstrip('0').replace('.', '')
    return len(t.lstrip('0')) > 15


def _公历日期(s):
    if not s or not 8 <= len(s) <= 10 or not s.isascii():
        return None
    try:
        if len(s)==8 and s.isdigit():
            d = date.fromisoformat(s)
        elif s[4] in '-/':
            year,month,day = s.split(s[4])
            if not (len(month)<=2 and len(day)<=2 and year.isdigit() and month.isdigit() and day.isdigit()):
                return None
            d = date(int(year),int(month),int(day))
        else:
            return None
    except ValueError:
        return None
    return d if d.year>=1900 else None


@lru_cache(512)
def _日期数(s):
    d = _公历日期(s)
    if d is None:
        return None
    # Excel 为不存在的 1900-02-29 留了序号 60。
    base = date(1899,12,30) if d>=date(1900,3,1) else date(1899,12,31)
    return Decimal((d-base).days)


def _说明(meta):
    return '｜'.join(meta.get(k, '跨账') for k in ('org','book','period','filter','basis','unit'))


def _表名(name, taken):
    base = re.sub(r"[\[\]:*?/\\]", '_', name).strip(" '") or '明细'
    i = 1
    while True:
        suffix = '' if i == 1 else f'_{i}'
        value = base[:31-len(suffix)].rstrip("'") + suffix
        if value.casefold() not in taken:
            taken.add(value.casefold())
            return value
        i += 1


def _单表(record, selected):
    cols = record['columns']
    keys = [c['key'] for c in cols]
    positions = [keys.index(c['key']) for c in selected] if selected else list(range(len(cols)))
    if selected:
        要求(all(c.get('source',record['id']) == record['id'] and c['type'] == cols[i]['type']
               for c,i in zip(selected, positions)), '列来源或类型不一致')
    rows = record['rows']
    if positions != list(range(len(cols))):
        rows = [tuple(row[i] for i in positions) for row in rows]
    out = [cols[i] | c for i,c in zip(positions,selected or cols)]
    books = {b['key']: b for b in record['meta'].get('books', [])}
    if books:
        if 'bookKey' in keys:
            要求(keys.index('bookKey') in positions, '不能隐藏账簿标识')
            j = positions.index(keys.index('bookKey'))
            rows = [row[:j] + (row[j]+'｜'+_归属(books[row[j]]),) + row[j+1:] for row in rows]
        else:
            for c in out:
                if 'bookKey' in c:
                    c['label'] += '｜' + _归属(books[c['bookKey']])
    return out, rows


def _归属(meta):
    return '｜'.join(meta[k] for k in ('org','book','period','basis'))


def _并列(records, sh):
    match = sh.get('matchKeys')
    if not match or any('books' in s['meta'] for s in records) or len({
        tuple(s['meta'][k] for k in ('basis','unit','period','filter')) for s in records
    }) != 1:
        return None
    order, data, defs = {}, {}, {}
    for s in records:
        bykey = {c['key']:c for c in s['columns']}
        要求(set(match) <= bykey.keys(), '对齐键不存在')
        indexes = [list(bykey).index(k) for k in match]
        mapping = {}
        for row in s['rows']:
            key = tuple(row[i] for i in indexes)
            if key in mapping or None in key or '' in key:
                return None
            mapping[key] = row
            order[key] = None
        data[s['id']] = mapping
        defs[s['id']] = bykey
    first = records[0]['id']
    要求(all(d[k]['type']==defs[first][k]['type'] for d in defs.values() for k in match),'对齐键类型不一致')
    out = [defs[first][k] for k in match]
    picks = []
    labels = {s['id']:_归属(s['meta']) for s in records}
    for c in sh.get('columns') or [c | dict(source=s['id']) for s in records for c in s['columns']]:
        if c['key'] in match:
            continue
        sid, key = c['source'], c['key']
        要求(c['type'] == defs[sid][key]['type'], '对比列类型不一致')
        out.append(c | dict(key=sid+'.'+key, label=labels[sid]+'｜'+c['label']))
        picks.append((data[sid], list(defs[sid]).index(key)))
    要求(len({c['key'] for c in out})==len(out),'并列列键冲突')
    return out, [k + tuple(d[k][j] if k in d else None for d,j in picks) for k in order]


def _连续引用(pages, idx, col):
    # 将连续明细压缩为区域引用，跨表边界必须重新起算。
    areas = []
    for p in pages:
        offset = p['start']
        prefix = '' if p is pages[-1] else 引用表(p['name'])
        start = end = None
        for i in idx:
            if offset <= i < offset+p['count']:
                r = p['headerRow']+1+i-offset
                if start is not None and r != end+1:
                    areas.append((prefix,start,end))
                    start = None
                if start is None:
                    start = r
                end = r
        if start is not None:
            areas.append((prefix,start,end))
    return [prefix+col+str(a)+(f':{col}{b}' if a!=b else '') for prefix,a,b in areas]


def _计算(calcs, pages, record):
    out, prior = [], {}
    p = pages[-1]
    keys = [c['key'] for c in p['columns']]
    row0 = p['headerRow'] + p['count'] + 1
    boundaries = [j for j,c in enumerate(record['columns'])
                  if c['key'] in ('level','accountLevel','bookKey','basis','scope','unit','rowKind','period')
                  or c['label'] in ('科目级次','科目层级','口径','金额单位','账簿')]
    for calc in calcs:
        字段(calc, 'id op inputs label')
        name, op = calc['id'], calc['op']
        要求(非空(name) and 非空(calc['label']) and name not in prior and calc['inputs'], '计算定义不完整')
        adding = op in ('subtotal','total')
        要求(adding or op in ('difference','changeRate','share') and len(calc['inputs']) == 2, '计算类型或参数个数错误')
        refs, vals, seen = [], [], set()
        date_inputs = 0
        static = False
        for inp in calc['inputs']:
            if 'calc' in inp:
                字段(inp,'calc')
                要求(inp['calc'] in prior, '计算引用缺失或循环')
                other, ids = prior[inp['calc']]
                要求(not adding or other['op'] in ('subtotal','total'), '不能累加比率或差额')
                static |= not other['expr']
                refs.append(other['cell'])
                vals.append(other['value'])
            else:
                字段(inp,'source key','group')
                要求(inp['source'] == record['id'] and inp['key'] in keys, '不混合不同来源')
                j = keys.index(inp['key'])
                typ = p['columns'][j]['type']
                if typ=='date' and op=='difference':
                    date_inputs += 1
                else:
                    要求(typ in (('amount','quantity') if adding else 数字类型), '该字段不可加总')
                original = [c['key'] for c in record['columns']]
                group = [(original.index(k),v) for k,v in inp.get('group',{}).items()]
                idx = [i for i,row in enumerate(record['原行']) if all(row[k] == v for k,v in group)]
                要求(adding or len(idx) <= 1, '计算输入须为单值')
                ids = {(i,j) for i in idx}
                refs.extend(_连续引用(pages, idx, 列名(j+1)))
                if not idx:
                    vals.append(None)
                vals.extend(record['rows'][i][j] for i in idx)
            要求(not adding or seen.isdisjoint(ids), '计算范围重叠')
            seen.update(ids)
        if date_inputs:
            要求(date_inputs==2,'日期只能与日期相减')
            vals = [_日期数(v) for v in vals]
        if adding:
            input_cols = [p['columns'][j] for j in {j for _,j in seen}]
            要求(len({c.get('bookKey') for c in input_cols})<=1,'不可混加不同账簿列')
            要求(len({c['type'] for c in input_cols})<=1,'不可混加数量与金额')
            if record.get('rowKinds'):
                要求(len({record['rowKinds'][i] for i,_ in seen})<=1,'不可混加不同类型的明细与汇总')
            for k in boundaries:
                要求(len({record['原行'][i][k] for i,_ in seen}) <= 1, '不可跨级次、账簿或口径直接加总')
        static |= any(超限(v) for v in vals)
        expr = ''
        if not vals or any(not isinstance(v,Decimal) for v in vals):
            value = '依据不足，无法计算'
        elif adding:
            value = sum(vals, Decimal(0))
            expr = 'SUM('+','.join(refs)+')'
        else:
            a,b = vals
            x,y = refs
            if op == 'difference':
                expr, value = f'{x}-{y}', a-b
            else:
                num = f'({x}-{y})' if op == 'changeRate' else x
                expr = f'IF(OR(COUNT({x},{y})<2,{y}=0),"无法计算",{num}/{y})'
                # 比例只限定缓存的有效位，保留精确来源及联动公式。
                with localcontext() as ratio:
                    ratio.prec = 15
                    value = ((a-b if op=='changeRate' else a)/b) if b else '无法计算'
        if static or 超限(value) or len(expr)>8192 or len(refs)>255:
            expr = ''
        f = dict(label=calc['label'], op=op, value=value, expr=expr, cell='B'+str(row0+len(out)+1))
        if date_inputs:
            f['numFmt'] = 整数格式
        elif adding and input_cols and input_cols[0]['type']=='quantity':
            f['numFmt'] = 168 if any(p['decimals'][c['key']] for c in input_cols) else 整数格式
        prior[name] = f, seen
        out.append(f)
    return out


def _运算精度(rows):
    # 取全部输入的最大整数位和最大小数位，分别覆盖跨数量级抵销及累计进位。
    whole = scale = 0
    for row in rows:
        for v in row:
            if isinstance(v,Decimal) and v:
                whole = max(whole,v.adjusted()+1)
                scale = max(scale,-v.as_tuple().exponent)
    要求(whole+scale<=32767,'精确结果超过单元格容量')
    return max(50,whole+scale+len(str(len(rows)))+2)


def _布局(sh, cols, rows, caption, notes, taken, source=None):
    要求(0 < len(cols) <= 16384, '工作表列数越界')
    heads = [x for x in (sh.get('title'), sh.get('subtitle'), caption) if x]
    h = len(heads)+1
    calcs = sh.get('calculations', [])
    decimals = {}
    notes = list(notes) + list(sh.get('notes', []))
    for j,c in enumerate(cols):
        if c['type'] not in 数字类型:
            continue
        integer = c['type']=='quantity'
        places, count, first = 2, 0, None
        for i,row in enumerate(rows):
            v = row[j]
            if isinstance(v, Decimal):
                if 超限(v):
                    count += 1
                    first = first or i+1
                elif integer and v != v.to_integral_value():
                    integer = False
                if places <= 4 and v and v.as_tuple().exponent < -places:
                    places = max(places,-v.normalize().as_tuple().exponent)
        if places>4 and c['type']=='amount':
            notes.append(c['label']+'含超过四位小数的金额，显示四位，原值保留')
        decimals[c['key']] = 0 if integer else min(4,places)
        if count:
            notes.append(f"{c['label']}有{count}项超过15位有效数字或数值范围，首项明细序号{first}，以文本保真，勿直接求和")
    pages = []
    start = 0
    for n in 分段行数(len(rows), h, len(notes)+len(calcs)+bool(calcs)+bool(notes or calcs)):
        pages.append(dict(name=_表名(sh['name'],taken), headerRow=h, heads=heads, columns=cols,
                          rows=rows, start=start, count=n, rich=len(rows)<=10000, decimals=decimals,
                          notes=[], formulas=[]))
        start += n
    if calcs:
        with localcontext() as ctx:
            ctx.prec = _运算精度(rows)
            formulas = _计算(calcs,pages,source | dict(原行=source['rows'],rows=rows))
        pages[-1]['formulas'] = formulas
        if any(not f['expr'] for f in formulas):
            notes.append('无公式项为静态核对值或依据不足，不随编辑更新')
    pages[-1]['notes'] = notes
    return pages


def _核对行(s, names):
    meta = s['meta']
    amounts = s.get('totals',[])
    if s['state']=='ok' and s['read']==1 and not amounts and not s.get('核实记录'):
        amounts = [c['label']+'='+str(v) for c,v in zip(s['columns'],s['rows'][0])
                   if c['type']=='amount' and isinstance(v,Decimal)]
    known = s['expected'] is not None and s['read'] is not None
    diff = s['read']-s['expected'] if known else '未知'
    reason = s['reason'] or s.get('check','')
    if s['state']=='empty':
        reason = '无匹配行，未执行后续取数和导出'
    if s['state']=='failed':
        reason += '，后续处理未执行'
    row = (s['id'],_说明(meta),s['state'],s['expected'],s['read'],s['read'] if names else 0,
           s['stage'],reason,'、'.join(names),diff,'，'.join(amounts) or '无独立可加依据',
           '与查询汇总一致' if s.get('totals') else '无独立汇总可比',meta.get('trace',''))
    return tuple(str(v) if v is not None else '未知' for v in row)


def 规划工作簿(req: dict, records: list[dict]) -> dict:
    good = {s['id']:s for s in records if s['state']=='ok'}
    items = [{k:s[k] for k in ('id','state','expected','read','reason','stage')} |
             dict(written=s['read'] if s['id'] in good else 0) for s in records]
    status = 'ok' if len(good)==len(records) else 'partial'
    if not good:
        status = 'empty' if all(s['state']=='empty' for s in records) else 'error'
        return dict(status=status, sheets=[], items=items)
    summary = status == 'partial' or req['mode'] == 'compare' or len(req['sheets']) > 1 or len(good) > 1
    title = '查询说明与核对摘要'
    taken = {title.casefold()} if summary else set()
    pages, links = [], {s['id']:[] for s in records}
    for sh in req['sheets']:
        sources = [good[k] for k in sh['sources'] if k in good]
        if not sources:
            continue
        merged = _并列(sources, sh) if len(sources)>1 else None
        for s in (sources[:1] if merged else sources):
            selected = sh.get('columns')
            if len(sh['sources'])>1 and selected:
                selected = [c for c in selected if c.get('source',s['id'])==s['id']]
            cols,rows = merged or _单表(s, selected)
            meta = s['meta']
            caption = _说明(meta)
            notes = [meta['trace']] if meta.get('trace') else []
            part = sh
            if len(sh['sources'])>1:
                if merged:
                    caption = _说明(meta | dict(org='跨账',book='见列名',filter='见说明页'))
                else:
                    notes.append('来源缺失、键不唯一或口径不同，分开列示')
                if sh.get('calculations'):
                    notes.append('多来源未证明计算范围互斥，不混合计算')
                    part = sh | dict(calculations=[])
            batch = _布局(part,cols,rows,caption,notes,taken,s)
            for page in batch:
                page['members'] = [item['id'] for item in (sources if merged else [s])]
                page['request'] = part
            for member in (sources if merged else [s]):
                links[member['id']].extend(p['name'] for p in batch)
            pages.extend(batch)
    if summary:
        labels = ['来源','口径','结果','预计','实取','写入','步骤','说明','工作表','行数差异','可核金额','金额差异','定位依据']
        cols = [dict(key=str(i),label=k,type='text') for i,k in enumerate(labels)]
        rows = [_核对行(s,links[s['id']]) for s in records]
        head = '部分完成' if status=='partial' else '核对摘要'
        pages = _布局(dict(name=title),cols,rows,head+'｜单位、账簿、期间、筛选、口径、金额单位见各来源',[],set())+pages
    return dict(status=status, sheets=pages, items=items)


主域 = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
文档域 = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
关系域 = 'http://schemas.openxmlformats.org/package/2006/relationships'
类型域 = 'http://schemas.openxmlformats.org/package/2006/content-types'
绘图域 = 'http://schemas.openxmlformats.org/drawingml/2006/main'
类型前缀 = 'application/vnd.openxmlformats-officedocument.'
转义序列 = re.compile(r'_(?=[xX][0-9a-fA-F]{4}_)')
控制字符 = re.compile(r'[\x00-\x08\x0b-\x0d\x0e-\x1f\ufffe\uffff]')
分字 = re.compile(r'[\x00-\x7f]+|[^\x00-\x7f]+')
样式号 = {}
批量 = 256 * 1024


def _主题():
    colors = zip('dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split(),
                 '000000 FFFFFF 163A5E D6E4F0 1F4E79 548235 7030A0 C55A11 4472C4 808080 0563C1 954F72'.split())
    palette = ''.join(f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>' for k,v in colors)
    fonts = ''.join(f'<a:{role}Font><a:latin typeface="Times New Roman"/><a:ea typeface="微软雅黑"/>'
                    f'<a:cs typeface="Times New Roman"/><a:font script="Hans" typeface="微软雅黑"/></a:{role}Font>'
                    for role in ('major','minor'))
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    lines = ''.join(f'<a:ln w="{n}">{fill}</a:ln>' for n in (6350,12700,19050))
    effects = '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3
    return (f'<a:theme xmlns:a="{绘图域}" name="深海蓝"><a:themeElements>'
            f'<a:clrScheme name="深海蓝">{palette}</a:clrScheme><a:fontScheme name="双字体">{fonts}</a:fontScheme>'
            f'<a:fmtScheme name="深海蓝"><a:fillStyleLst>{fill*3}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst>'
            f'<a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{fill*3}</a:bgFillStyleLst>'
            '</a:fmtScheme></a:themeElements></a:theme>')


def _样式():
    formats = {164:'#,##0.00',165:'#,##0.000',166:'#,##0.0000',167:'0.00%',168:'#,##0.00#############',
               日期格式:'yyyy-mm-dd',整数格式:'#,##0'}
    fmt = ''.join(f'<numFmt numFmtId="{i}" formatCode="{s}"/>' for i,s in formats.items())
    fonts = []
    for i,color in enumerate(('000000','FFFFFF','163A5E','000000','1F4E79','9C0006')):
        bold = '<b/>' if i in (1,3,4,5) else ''
        fonts.append(f'<font><name val="Times New Roman"/>{bold}<color rgb="FF{color}"/>'
                     f'<sz val="{14 if i==4 else 11}"/><scheme val="minor"/></font>')
    fills = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    for c in ('1F4E79','D6E4F0','FFF2CC'):
        fills += f'<fill><patternFill patternType="solid"><fgColor rgb="FF{c}"/><bgColor indexed="64"/></patternFill></fill>'
    border = ''.join(f'<{k} style="thin"><color rgb="FFD9D9D9"/></{k}>' for k in ('left','right','top','bottom'))
    base = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
    xfs = [base]

    def 增加(key, font, fill, align, number=0):
        样式号[key] = len(xfs)
        wrap = int(align != 'right')
        xfs.append(f'<xf numFmtId="{number}" fontId="{font}" fillId="{fill}" borderId="1" xfId="0" '
                   'applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
                   f'<alignment horizontal="{align}" vertical="center" wrapText="{wrap}"/></xf>')
    for key,font,fill,align in [('文',0,0,'left'),('标题',4,0,'center'),('表头',1,2,'center'),
                               ('说明',0,3,'left'),('合计',3,3,'left'),('警示',5,4,'left')]:
        增加(key,font,fill,align)
    for num in formats:
        font = 0 if num==日期格式 else 2
        增加(('数',num),font,0,'right',num)
        增加(('式',num),3,3,'right',num)
        增加(('异常',num),font,4,'right',num)
    return (f'<styleSheet xmlns="{主域}"><numFmts count="{len(formats)}">{fmt}</numFmts>'
            f'<fonts count="6">{"".join(fonts)}</fonts><fills count="5">{fills}</fills>'
            f'<borders count="2"><border/><border>{border}</border></borders>'
            f'<cellStyleXfs count="1">{base}</cellStyleXfs><cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


样式表 = _样式()
主题 = _主题()


def _文本(s, rich, key):
    if '_' in s:
        s = 转义序列.sub('_x005F_',s)
    s = 控制字符.sub(lambda m: f'_x{ord(m[0]):04X}_',s)
    if rich and not s.isascii():
        parts = 分字.findall(s)
        if len(parts)>1:
            bold = '<b/>' if key in ('表头','合计','标题','警示') else ''
            color = {'表头':'FFFFFF','标题':'1F4E79','警示':'9C0006'}.get(key,'000000')
            size = 14 if key=='标题' else 11
            runs = []
            for part in parts:
                font = 'Times New Roman' if part.isascii() else '微软雅黑'
                runs.append(f'<r><rPr><rFont val="{font}"/>{bold}<color rgb="FF{color}"/><sz val="{size}"/></rPr>'
                            f'<t xml:space="preserve">{escape(part)}</t></r>')
            return ''.join(runs)
    return '<t xml:space="preserve">'+escape(s)+'</t>'


def _文字内容(addr, value, rich, key):
    if len(value) > 16383:
        要求(len(value.encode('utf-16-le')) <= 65534, f'{addr} 超出单元格长度')
    return f's="{样式号[key]}" t="inlineStr"><is>{_文本(value,rich,key)}</is></c>'


def _文字格(addr, value, rich, key):
    return f'<c r="{addr}" ' + _文字内容(addr,value,rich,key)


def _宽度(v):
    if v is None:
        return 0
    if isinstance(v,Decimal):
        return max(len(str(v)),v.adjusted()+1+(max(0,v.adjusted())//3)+6+int(v.is_signed()))
    return len(v) if v.isascii() else (len(v.encode('utf-8'))+len(v))//2


def _写表(p, stream):
    cols, rows = p['columns'],p['rows']
    rich, h, start = p['rich'],p['headerRow'],p['start']
    end = start+p['count']
    last = h+p['count']
    width = max(len(cols), 2 if p['formulas'] else 1)
    right = 列名(width)
    separator = last + int(bool(p['formulas'] or p['notes']))
    total = separator+len(p['formulas'])+len(p['notes'])
    widths = [max(10,_宽度(c['label'])+2) for c in cols]
    formats = []
    for j,c in enumerate(cols):
        typ = c['type']
        if typ=='date':
            num = 日期格式
            widths[j] = max(widths[j],12)
        elif typ=='quantity' and p['decimals'][c['key']]==0:
            num = 整数格式
        elif typ=='amount':
            num = 162+p['decimals'][c['key']]
        else:
            num = 167 if typ=='ratio' else 168
        formats.append((列名(j+1),样式号['数',num],样式号['异常',num],typ=='date'))
        for row in rows:
            widths[j] = max(widths[j],_宽度(row[j])+2)
            if widths[j]>=52 and typ in 文本类型:
                break
        if typ in 文本类型:
            widths[j] = min(widths[j],52)
    if p['formulas']:
        widths[0] = max(widths[0],20)
        if width>len(cols):
            widths.append(24)
        widths[1] = max(widths[1],24)
    xmlcols = ''.join(f'<col min="{j}" max="{j}" width="{min(255,w)}" customWidth="1"/>' for j,w in enumerate(widths,1))
    buffer = bytearray()
    put = buffer.extend
    put((f'<worksheet xmlns="{主域}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
         f'<dimension ref="A1:{right}{total}"/><sheetViews><sheetView workbookViewId="0" showGridLines="0">'
         f'<pane ySplit="{h}" topLeftCell="A{h+1}" activePane="bottomLeft" state="frozen"/>'
         f'<selection pane="bottomLeft" activeCell="A{h+1}" sqref="A{h+1}"/></sheetView></sheetViews>'
         f'<sheetFormatPr defaultRowHeight="18"/><cols>{xmlcols}</cols><sheetData>').encode())
    merges = []

    def 横行(i, value, key):
        cell = _文字格('A'+str(i),value,rich,key)
        height = min(405,22*max(1,(_宽度(value)//max(1,sum(widths)))+1))
        put(f'<row r="{i}" ht="{height}" customHeight="1">{cell}</row>'.encode())
        if width>1:
            merges.append(f'<mergeCell ref="A{i}:{right}{i}"/>')

    for i,text in enumerate(p['heads'],1):
        横行(i,text,'标题' if i==1 and h>2 else '说明')
    headers = ''.join(_文字格(fmt[0]+str(h),c['label'],rich,'表头') for fmt,c in zip(formats,cols))
    put(f'<row r="{h}" ht="30" customHeight="1">{headers}</row>'.encode())
    alerts = [j for j,c in enumerate(cols) if c['key'] in ('issue','异常原因')]
    cache = {}
    for index in range(start,end):
        row = rows[index]
        number = str(h+1+index-start)
        alert = alerts and any(row[j] for j in alerts)
        cells = []
        for (letter,style,warn,is_date),v in zip(formats,row):
            addr = letter+number
            if v is None or (is_date and v==''):
                cell = f'<c r="{addr}" s="{样式号["警示" if alert else "文"]}"/>'
            elif is_date and (serial := _日期数(v)) is not None:
                cell = f'<c r="{addr}" s="{warn if alert else style}"><v>{serial}</v></c>'
            elif isinstance(v,Decimal) and not 超限(v):
                cell = f'<c r="{addr}" s="{warn if alert else style}"><v>{v}</v></c>'
            else:
                key = '警示' if alert or isinstance(v,Decimal) else '文'
                value = str(v)
                pair = (key,value)
                body = cache.get(pair)
                if body is None:
                    body = _文字内容(addr,value,rich,key)
                    if len(cache)<4096 and len(value)<256:
                        cache[pair] = body
                cell = f'<c r="{addr}" ' + body
            cells.append(cell)
        put((f'<row r="{number}">'+''.join(cells)+'</row>').encode())
        if len(buffer)>=批量:
            stream.write(buffer)
            buffer.clear()
    if separator > last:
        put(f'<row r="{separator}" ht="4" customHeight="1"/>'.encode())
    for i,f in enumerate(p['formulas'],separator+1):
        label = _文字格('A'+str(i),f['label'],rich,'合计')
        value, expr = f['value'], f['expr']
        if expr:
            if f['op'] in ('changeRate','share'):
                fmt = 167
            else:
                places = max(p['decimals'].values(),default=2) or 2
                fmt = f.get('numFmt',162+places)
            kind = 'str' if isinstance(value,str) else 'n'
            result = (f'<c r="B{i}" s="{样式号["式",fmt]}" t="{kind}"><f>{escape(expr)}</f>'
                      f'<v>{escape(str(value))}</v></c>')
        else:
            result = _文字格('B'+str(i),str(value),rich,'警示')
        put(f'<row r="{i}">{label}{result}</row>'.encode())
    for i,note in enumerate(p['notes'],separator+len(p['formulas'])+1):
        横行(i,note,'警示')
    put(f'</sheetData><autoFilter ref="A{h}:{列名(len(cols))}{last}"/>'.encode())
    if merges:
        put(f'<mergeCells count="{len(merges)}">{"".join(merges)}</mergeCells>'.encode())
    orient = 'landscape' if sum(widths)>90 else 'portrait'
    put(('<pageMargins left="0.3" right="0.3" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>'
         f'<pageSetup paperSize="9" orientation="{orient}" fitToWidth="1" fitToHeight="0"/></worksheet>').encode())
    stream.write(buffer)
    return right,total


def _关系(pairs):
    links = ''.join(f'<Relationship Id="rId{i}" Type="{文档域}/{kind}" Target="{path}"/>'
                    for i,(kind,path) in enumerate(pairs,1))
    return f'<Relationships xmlns="{关系域}">{links}</Relationships>'


def 写入工作簿(plan: dict, target: Path) -> None:
    要求(plan['sheets'], '无有效明细')
    if target.exists():
        raise FileExistsError(target)
    sheets, names, rels = [], [], []
    types = {'workbook.xml':'spreadsheetml.sheet.main', 'styles.xml':'spreadsheetml.styles',
             'theme/theme1.xml':'theme'}
    with BytesIO() as data:
        with ZipFile(data,'w',ZIP_DEFLATED,compresslevel=1) as z:
            z.writestr('_rels/.rels',_关系([('officeDocument','xl/workbook.xml')]))
            z.writestr('xl/styles.xml',样式表)
            z.writestr('xl/theme/theme1.xml',主题)
            for i,p in enumerate(plan['sheets'],1):
                path = f'worksheets/sheet{i}.xml'
                rels.append(('worksheet',path))
                types[path] = 'spreadsheetml.worksheet'
                sheets.append(f'<sheet name={quoteattr(p["name"])} sheetId="{i}" r:id="rId{i}"/>')
                with z.open('xl/'+path,'w',force_zip64=p['count']*len(p['columns'])>8_000_000) as stream:
                    right,total = _写表(p,stream)
                ref = escape(引用表(p['name']))
                h = p['headerRow']
                # 防止 Excel 将相邻的合计及备注行也纳入筛选。
                area = f'$A${h}:${列名(len(p["columns"]))}${h+p["count"]}'
                names.append(f'<definedName name="_xlnm._FilterDatabase" hidden="1" localSheetId="{i-1}">{ref}{area}</definedName>')
                for kind,area in [('Area',f'$A$1:${right}${total}'),('Titles',f'${h-1}:${h}')]:
                    names.append(f'<definedName name="_xlnm.Print_{kind}" localSheetId="{i-1}">{ref}{area}</definedName>')
            rels.extend([('styles','styles.xml'),('theme','theme/theme1.xml')])
            z.writestr('xl/_rels/workbook.xml.rels',_关系(rels))
            z.writestr('xl/workbook.xml',f'<workbook xmlns="{主域}" xmlns:r="{文档域}"><sheets>{"".join(sheets)}</sheets>'
                      f'<definedNames>{"".join(names)}</definedNames>'
                      '<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>')
            declarations = ''.join(f'<Override PartName="/xl/{path}" ContentType="{类型前缀}{kind}+xml"/>'
                                   for path,kind in types.items())
            z.writestr('[Content_Types].xml', f'<Types xmlns="{类型域}">'
                       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                       f'<Default Extension="xml" ContentType="application/xml"/>{declarations}</Types>')
        data.seek(0)
        out = target.open('xb')
        try:
            with out:
                copyfileobj(data,out,length=批量)
        except (OSError,KeyboardInterrupt) as exc:
            raise 核对错误('写入中断，未通过核验的目标 '+str(target)) from exc


# 回读独立解析文件，不使用写入端的 XML 拼装函数。
还原转义 = re.compile(r'_[xX]([0-9a-fA-F]{4})_')
范围格式 = re.compile(r"(?:(?:'((?:[^']|'')+)')!)?([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?")


@lru_cache(512)
def _核日期数(s):
    d = _公历日期(s)
    if d is None:
        return None
    # 从公历日序独立核算，1900 年 2 月末之后多计 Excel 保留的一天。
    return Decimal(d.toordinal()-date(1900,1,1).toordinal()+1+(d>date(1900,2,28)))


def _核计算(p, pages, origin, source):
    # 从来源和分组条件重建参与计算的单元格，不调用公式生成器。
    history = {}
    expected = []
    keys = [c['key'] for c in p['columns']]
    for f, spec in zip(p['formulas'], p['request'].get('calculations', []), strict=True):
        refs, values = [], []
        op = spec['op']
        for arg in spec['inputs']:
            if 'calc' in arg:
                addr, v = history[arg['calc']]
                refs.append((p['name'],addr))
                values.append(v)
                continue
            j = keys.index(arg['key'])
            positions = {c['key']:i for i,c in enumerate(source['columns'])}
            group = arg.get('group', {})
            before = len(values)
            for part in pages:
                for i in range(part['count']):
                    row = origin[part['start']+i]
                    raw = source['rows'][part['start']+i]
                    if all(raw[positions[k]] == val for k,val in group.items()):
                        addr = 列名(j+1)+str(part['headerRow']+1+i)
                        refs.append((part['name'],addr))
                        values.append(_核日期数(row[j]) if p['columns'][j]['type']=='date' else row[j])
            if len(values) == before:
                values.append(None)
        expr = f['expr']
        err = f"{p['name']} {f['cell']} 计算范围或结果不符"
        if not values or any(not isinstance(v,Decimal) for v in values):
            result = '依据不足，无法计算'
            要求(not expr,err)
        elif op in ('subtotal','total'):
            result = sum(values, Decimal(0))
            if expr:
                actual = []
                要求(expr.startswith('SUM(') and expr.endswith(')'),err)
                pos = 4
                while pos < len(expr)-1:
                    match = 范围格式.match(expr,pos)
                    要求(match and expr[match.end()] in ',)',err)
                    pos = match.end()+1
                    name,col,first,lastcol,last = match.groups()
                    要求(lastcol in (None,col) and int(last or first)<=1048576,err)
                    name = name.replace("''","'") if name else p['name']
                    actual.extend((name,col+str(i)) for i in range(int(first),int(last or first)+1))
                要求(pos==len(expr) and actual==refs and len(set(actual))==len(actual),err)
        else:
            a,b = values
            if expr:
                x,y = [addr if tab==p['name'] else 引用表(tab)+addr for tab,addr in refs]
                num = f'({x}-{y})' if op=='changeRate' else x
                want = f'{x}-{y}' if op=='difference' else f'IF(OR(COUNT({x},{y})<2,{y}=0),"无法计算",{num}/{y})'
                要求(expr==want,err)
            if op=='difference':
                result = a-b
            elif not b:
                result = '无法计算'
            else:
                with localcontext() as ratio:
                    ratio.prec = 15
                    result = (a-b)/b if op=='changeRate' else a/b
        要求(result == f['value'],err)
        history[spec['id']] = f['cell'],result
        expected.append((spec['label'],result,expr))
    return expected


def _预期行(p, records, pages):
    for text in p['heads']:
        yield (text,), ''
    yield tuple(c['label'] for c in p['columns']), ''
    rows = p['rows']
    if 'members' in p:
        sources = [records[sid] for sid in p['members']]
        sh = p['request']
        if len(sources)==1:
            src = sources[0]
            要求(p['heads'][-1] == _说明(src['meta']),p['name']+' 口径不符')
            if not sh.get('columns') and 'books' not in src['meta']:
                rows = src['rows']
            else:
                _, rows = _单表(src,p['columns'])
        else:
            cols,rows = _并列(sources,sh)
            要求(cols==p['columns'],p['name']+' 对比列归属不符')
            要求(sum(part['count'] for part in pages if part.get('request') is sh)==len(rows),
               p['name']+' 对比明细范围不符')
    else:
        rows = [_核对行(src,[part['name'] for part in pages if sid in part.get('members',[])])
                for sid,src in records.items()]
        要求(len(rows)==sum(part['count'] for part in pages if 'members' not in part),'说明页来源数量不符')
    for i in range(p['start'],p['start']+p['count']):
        yield rows[i], ''
    if p['formulas'] or p['notes']:
        yield (), ''
    if p['formulas']:
        parts = [part for part in pages if part.get('request') is p['request'] and part['members']==p['members']]
        with localcontext() as ctx:
            ctx.prec = _运算精度(rows)
            for label,val,expr in _核计算(p, parts, rows, src):
                yield (label,val if expr else str(val)),expr
    for note in p['notes']:
        yield (note,), ''


def _核工作表(stream,p,records,pages,style_formats):
    parser = expat.ParserCreate(namespace_separator='}')
    expected = iter(_预期行(p,records,pages))
    prefix = 主域+'}'
    number = col = 0
    row = None
    cell = None
    style = None
    date_cols = {i for i,c in enumerate(p['columns']) if c['type']=='date'}
    first, last = p['headerRow']+1, p['headerRow']+p['count']
    reading = None
    texts, values, formulas = [], [], []
    namespaces = {}
    def 声明(name, uri):
        namespaces[name] = namespaces.get(name,0)+1

    def 结束声明(name):
        namespaces[name] -= 1
    location = p['name']
    checked = 0

    def 禁用(*args):
        raise ValueError(f'{location} 禁止外部实体或文档类型')

    def 开始(tag,attrs):
        nonlocal number,col,row,cell,reading,location,style
        if tag==prefix+'row':
            number += 1
            location = f"{p['name']} 第{number}行"
            row = next(expected,None)
            要求(row is not None and attrs.get('r')==str(number),location+' 缺行或行序错误')
            col = 0
        elif tag==prefix+'c':
            location = f"{p['name']} {列名(col+1)}{number}"
            要求(row and col<len(row[0]) and attrs.get('r') == 列名(col+1)+str(number), location+' 坐标不符')
            style = int(attrs.get('s','-1'))
            要求(0 <= style < len(style_formats), location+' 样式无效')
            cell = attrs.get('t','n')
            texts.clear()
            values.clear()
            formulas.clear()
        elif tag==prefix+'t':
            reading = texts
        elif tag==prefix+'v':
            reading = values
        elif tag==prefix+'f':
            reading = formulas
        if 兼容前缀 in attrs:
            要求(all(namespaces.get(n) for n in attrs[兼容前缀].split()),location+' 未声明扩展前缀')

    def 字符(s):
        if reading is not None:
            reading.append(s)

    def 结束(tag):
        nonlocal col,reading,checked
        if tag==prefix+'row':
            要求(col == len(row[0]),location+' 列数不符')
        elif tag in (prefix+'t',prefix+'v',prefix+'f'):
            reading = None
        elif tag==prefix+'c':
            wanted = row[0][col]
            expr = row[1] if col==1 else ''
            is_date = col in date_cols and first<=number<=last
            要求(''.join(formulas)==expr,location+' 公式引用错误')
            if expr:
                ok = cell == ('str' if isinstance(wanted,str) else 'n') and ''.join(values)==str(wanted)
            elif wanted is None or (is_date and wanted==''):
                ok = cell=='n' and not values and not texts
            elif is_date and (serial := _核日期数(wanted)) is not None:
                要求(style_formats[style]=='yyyy-mm-dd',location+' 日期格式不符')
                ok = cell=='n' and not texts and ''.join(values)==str(serial)
            elif isinstance(wanted,Decimal) and not 超限(wanted):
                ok = cell=='n' and ''.join(values)==str(wanted)
            else:
                actual = 还原转义.sub(lambda m: chr(int(m[1],16)),''.join(texts))
                ok = cell=='inlineStr' and actual==str(wanted)
            要求(ok,location+' 与来源不一致')
            col += 1
            checked += 1

    parser.StartDoctypeDeclHandler = 禁用
    parser.ExternalEntityRefHandler = 禁用
    parser.StartNamespaceDeclHandler = 声明
    parser.EndNamespaceDeclHandler = 结束声明
    parser.StartElementHandler = 开始
    parser.EndElementHandler = 结束
    parser.CharacterDataHandler = 字符
    try:
        parser.ParseFile(stream)
    except expat.ExpatError as exc:
        raise 核对错误(f"{p['name']} XML 结构异常，第{exc.lineno}行") from exc
    要求(checked and next(expected,None) is None,location+' 内容未取全')


兼容前缀 = 'http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'


def _核前缀(data,path):
    declared = []
    for event,obj in ET.iterparse(BytesIO(data),events=('start-ns','end-ns','start')):
        if event=='start-ns':
            declared.append(obj[0])
        elif event=='end-ns':
            declared.pop()
        else:
            要求(all(k in declared for k in obj.get('{'+兼容前缀,'').split()),path+' 未声明扩展前缀')


def 只读核验(target: Path, records: list[dict], plan: dict) -> None:
    pages = plan['sheets']
    byid = {s['id']:s for s in records}
    要求(len(byid) == len(plan['items']), '来源数量不符')
    for item in plan['items']:
        src = byid[item['id']]
        要求(all(item[k] == src[k] for k in ('state','expected','read','stage','reason')), '来源核对状态不符')
        if src['state'] == 'ok':
            要求(len(src['rows']) == src['read'] == item['written'], '明细总数不符')
    offsets = {}
    for p in pages:
        if 'members' not in p:
            continue
        group = (id(p['request']),tuple(p['members']))
        要求(p['start'] == offsets.get(group,0),p['name']+' 分界不连续')
        offsets[group] = p['start']+p['count']
    for (_,members),count in offsets.items():
        if len(members)==1:
            要求(count==byid[members[0]]['read'],'工作表明细总数与来源不符')
    要求({sid for _,members in offsets for sid in members}==
       {sid for sid,src in byid.items() if src['state']=='ok'},'有效来源缺失')
    with ZipFile(target,'r') as z:
        files = set(z.namelist())
        要求(len(files)==len(z.namelist()),'重复部件')
        parts = ['xl/workbook.xml','xl/styles.xml','xl/theme/theme1.xml']
        paths = [f'xl/worksheets/sheet{i}.xml' for i in range(1,len(pages)+1)]
        required = set(parts+paths+['_rels/.rels','xl/_rels/workbook.xml.rels','[Content_Types].xml'])
        要求(files==required,'工作簿部件缺失或多余')
        xml = {}
        for path in files.difference(paths):
            data = z.read(path)
            要求(b'<!DOCTYPE' not in data,path+' 文档类型无效')
            try:
                xml[path] = ET.fromstring(data)
                if b'Ignorable' in data:
                    _核前缀(data,path)
            except ET.ParseError as exc:
                raise 核对错误(path+' 结构无效') from exc
        types = xml['[Content_Types].xml']
        want = dict(zip(parts,['spreadsheetml.sheet.main','spreadsheetml.styles','theme']))
        want.update(dict.fromkeys(paths,'spreadsheetml.worksheet'))
        要求(types.tag=='{'+类型域+'}Types' and len(types)==len(want)+2 and
           {a.get('PartName'):a.get('ContentType') for a in types if a.get('PartName')}==
           {'/'+k:类型前缀+v+'+xml' for k,v in want.items()},'内容类型缺失或不符')
        for path,targets in [('_rels/.rels',parts[:1]), ('xl/_rels/workbook.xml.rels',
                             [f[3:] for f in paths+parts[1:]])]:
            links = xml[path]
            要求(len(links)==len(targets),path+' 关系数量错误')
            for i,(link,dest) in enumerate(zip(links,targets),1):
                kind = 'officeDocument' if path=='_rels/.rels' else 'worksheet' if dest.startswith('worksheets/') else 'styles' if dest=='styles.xml' else 'theme'
                要求(link.tag=='{'+关系域+'}Relationship' and link.get('Type')==文档域+'/'+kind and
                   link.get('Target')==dest and link.get('Id')==f'rId{i}' and
                   link.get('TargetMode','Internal')=='Internal',path+' 外部或断开关系')
        book = xml[parts[0]]
        props = book.find('{*}workbookPr')
        要求(props is None or props.get('date1904','0') in ('0','false'),'工作簿日期系统不符')
        calc = book.find('{*}calcPr')
        要求(calc is not None and calc.get('calcMode') == 'auto' and calc.get('fullCalcOnLoad') == '1'
           and calc.get('forceFullCalc') == '1', '工作簿缺少自动重算设置')
        sheets = book.findall('{*}sheets/{*}sheet')
        要求(len(sheets)==len(pages),'工作表数量不符')
        styles = xml[parts[1]].find('{*}cellXfs')
        要求(styles is not None and len(styles)==int(styles.get('count')),'样式数量不符')
        formats = {f.get('numFmtId'):f.get('formatCode') for f in xml[parts[1]].findall('{*}numFmts/{*}numFmt')}
        style_formats = [formats.get(x.get('numFmtId')) if x.get('applyNumberFormat') in ('1','true')
                         else None for x in styles]
        for i,(sheet,p,path) in enumerate(zip(sheets,pages,paths),1):
            要求(sheet.get('sheetId')==str(i) and sheet.get('name')==p['name'] and sheet.get('{'+文档域+'}id')==f'rId{i}',path+' 表名或关系不符')
            with z.open(path) as stream:
                _核工作表(stream,p,byid,pages,style_formats)


def 分页偏移(n: int) -> list[int]:
    要求(type(n) is int and n >= 0, '总行数无效')
    return list(range(0, n, 512))


def _文件版本(exe):
    # 先读取文件版本资源，旧版或身份不符时不能启动。
    import ctypes as ct
    要求(exe.is_file() and exe.suffix.lower()=='.exe', '找不到主程序')
    api = ct.WinDLL('version')
    size = api.GetFileVersionInfoSizeW(str(exe), None)
    要求(size > 0, '程序无版本信息')
    buf = ct.create_string_buffer(size)
    要求(api.GetFileVersionInfoW(str(exe),0,size,buf), '无法读取版本')

    def 资源(key):
        ptr, length = ct.c_void_p(), ct.c_uint()
        要求(api.VerQueryValueW(buf,key,ct.byref(ptr),ct.byref(length)), '程序版本资源不完整')
        return ptr.value
    info = ct.cast(资源('\\'),ct.POINTER(ct.c_uint32))
    trans = ct.cast(资源('\\VarFileInfo\\Translation'),ct.POINTER(ct.c_uint16))
    product = ct.wstring_at(资源(f'\\StringFileInfo\\{trans[0]:04x}{trans[1]:04x}\\ProductName'))
    要求(product=='超级小账套','程序名称不符')
    return info[2]>>16, info[2]&65535, info[3]>>16


def _管道(args, data=b''):
    try:
        p = subprocess.run(args,input=data,capture_output=True,creationflags=subprocess.CREATE_NO_WINDOW,
                           timeout=30 if '--help' in args else 600)
    except subprocess.TimeoutExpired as exc:
        raise 核对错误('主程序响应超时') from exc
    obj = _解码(p.stdout)
    要求(isinstance(obj,dict), '主程序返回格式错误')
    return p.returncode,obj


def 检查程序(exe: Path) -> dict:
    version = _文件版本(exe)
    要求(version >= (2,2,0), '主程序版本过低')
    rc,obj = _管道([str(exe),'--cli','--help'])
    要求(rc==0 and obj.get('ok') is True, '读取帮助失败')
    data = obj['data']
    要求(tuple(map(int,data['version'].split('.')[:3]))==version and
       {'info','query','page'} <= set(data['ops']), '主程序协议不符')
    return data


def 调用主程序(exe: Path, payload: dict) -> tuple[int,dict]:
    return _管道([str(exe),'--cli'],json.dumps(payload,ensure_ascii=False).encode())


def _取数(exe, book, steps):
    code,obj = 调用主程序(exe,dict(book=book,steps=steps))
    books = obj.get('books',[])
    要求(len(books)==1 and Path(books[0]['book'])==Path(book),'账套响应不符')
    result = books[0]
    for step,item in zip(steps,result.get('results',[])):
        if item.get('op')!=step['op'] or item.get('ok') is not True:
            reason = step['op']+' 步骤失败'
            if step['op']=='aging' and item.get('op')=='aging':
                err = str(item.get('error',''))
                if '版本已过期' in err:
                    reason += '，账龄结果版本已失效，请在桌面重新计算'
                elif '尚未计算' in err:
                    reason += '，当前账套尚未计算账龄'
                elif '已失效' in err or '结果编号' in err:
                    reason += '，结果已失效或编号不符，请重新查询状态'
            raise 核对错误(reason,step['op'])
    要求(not code and obj.get('ok') is True and result.get('ok') is True,'账套查询未成功')
    要求(len(result['results'])==len(steps),'步骤缺失')
    return [item['data'] for item in result['results']]


def 读取筛选CSV(stream: TextIO, columns: list[dict]) -> Iterator[tuple]:
    reader = csv.reader(stream,strict=True)
    要求(next(reader,None)==[c['label'] for c in columns],'CSV 表头或列序不一致')
    for row in reader:
        要求(len(row)==len(columns),'CSV 行宽错误')
        yield tuple(Decimal(v) if v and c['type'] in 数字类型 else v for c,v in zip(columns,row))


def 受控中转(opened, export, close, columns, expected):
    # 只接受能验证身份且拥有清理责任的临时资源。本机无合规落盘提供方。
    stream,token = opened()
    try:
        export()
        rows = list(读取筛选CSV(stream,columns))
        要求(len(rows)==expected,'中转行数不符')
        stream.seek(0)
        for before,after in zip(rows,读取筛选CSV(stream,columns),strict=True):
            要求(before==after,'中转内容变化')
        return rows
    finally:
        try:
            stream.close()
        finally:
            close(token)


金额列 = set('dr cr opening closing running refDr refCr bookDr bookCr drDelta crDelta debit credit'.split())


def _结果列(table):
    labels = table.get('cols') or table.get('headers')
    keys = table.get('colKeys') or labels
    要求(isinstance(labels,list) and labels and len(keys)==len(labels),'未知表结构，请核实后直传')
    cols = []
    for k,label in zip(keys,labels):
        typ = 'amount' if k in 金额列 else {'code':'code','date':'date','qty':'quantity','price':'price'}.get(k,'text')
        cols.append(dict(key=k,label=label,type=typ))
    return cols


原账附项 = ('subjectStart','subjectCutoff','partyCutoff','yearBridges','yearObservations',
          'startGaps','startDetails','cutoffDetails','blockers','notes','accounts','offsets','reclass')


def _原账附表(table):
    # 只整理主程序给出的明细。缺行保留空值，明确的零按金额写入。
    for key in 原账附项:
        要求(table.get(key) is None or isinstance(table[key],list),'原账核对明细格式错误')
    def 明细(key):
        return table.get(key) or []
    def 标记(v):
        要求(type(v) is bool,'原账依据标记无效')
        return '是' if v else '否'
    controls = [[label,x['raw'],x['code'],x['basis'],标记(x['top']),x['control'],x['parts'],x['gap']]
                for k,label in [('subjectStart','起算日'),('subjectCutoff','截止日')] for x in 明细(k)]
    years = [[x['raw'],x['unit'],str(x['year']),x['previous'],x['opening'],x['gap'],x['status'],标记(x['blocking'])]
             for k in ('yearBridges','yearObservations') for x in 明细(k)]
    remarks = [[label,'',s,None] for k,label in [('startDetails','起算日明细'),('cutoffDetails','截止日明细'),
               ('blockers','阻断原因'),('notes','核对说明')] for s in 明细(k)]
    remarks.extend(['起算日缺口',x['code'],'缺少依据' if x['unknown'] else '',None if x['unknown'] else x['gap']]
                   for x in 明细('startGaps'))
    yield '原账科目核对','时点 原科目编码 归集科目编码 依据 顶级控制 控制数 分户合计 差额',controls
    yield '跨年分户核对','原科目编码 往来单位 年度 上年末 本年初 差额 状态 是否阻断',years
    yield '原账核对说明','类别 科目编码 内容 差额',remarks
    yield '原账分户缺口','原科目编码 归集科目编码 往来单位 截止日日末账面 截止日账龄结果 差额',[
        [x[k] for k in ('raw','code','unit','eod','aged','gap')] for x in 明细('partyCutoff')]
    yield '原账勾稽','科目编码 科目名称 往来单位 方向 期初余额 借方合计 贷方合计 验证期末 引擎期末 相符',[
        [x[k] for k in ('code','name','unit','dir','opening','debit','credit','expect','closing')]+[标记(x['ok'])]
        for x in 明细('accounts')]
    # 两组底层记录按万分之一元返回，转为元展示。
    for key,title,labels,names,amounts in [
        ('offsets','对抵记录','往来组合 单位 资产侧余额 负债侧余额 对抵金额 净额',('pair','unit'),('asset','liability','offset','net')),
        ('reclass','重分类记录','单位 原科目 转入科目 原余额 金额',('unit','from_subject','to_subject'),('from_balance','amount'))]:
        yield title,labels,[[x[k] for k in names]+[Decimal(x[k]).scaleb(-4) for k in amounts] for x in 明细(key)]


def _账龄列(table):
    # 分档列名是动态的，静态金额列清单覆盖不到，必须由返回结果声明列型。
    labels = table.get('cols')
    keys = table.get('colKeys')
    要求(isinstance(labels,list) and 0 < len(labels) <= 16384 and
       all(非空(x) for x in labels),'账龄列名缺失或无效')
    要求(isinstance(keys,list) and len(keys)==len(labels) and
       all(非空(k) for k in keys) and len(set(keys))==len(keys),
       '账龄列键缺失、重复或与列名不符')
    types = table.get('colTypes')
    要求(isinstance(types,dict) and set(types)==set(keys) and
       all(t in 文本类型 | 数字类型 for t in types.values()),'账龄表须声明受支持的列类型')
    return [dict(key=k,label=l,type=types[k]) for k,l in zip(keys,labels)]


def _账龄表头(table, view):
    cols = _账龄列(table)
    keys = table['colKeys']
    types = table['colTypes']
    totals = table.get('totals')
    要求(isinstance(totals,dict) and set(totals) <= set(keys),'合计列不属于本表')
    for k,v in totals.items():
        要求(types[k]=='amount','只有金额列可核对合计')
        要求(v is None or isinstance(v,str) and 十进制.fullmatch(v),'账龄合计格式无效')
    amount = {k for k in keys if types[k]=='amount'}
    if view=='reconcile':
        amount.discard('control')
    if view == 'reviews':
        要求(not totals or amount == set(totals),'核实记录旧版合计列不完整')
        if 'pendingAmount' in table:
            v = table['pendingAmount']
            要求(isinstance(v,str) and 十进制.fullmatch(v),'待核实金额格式无效')
    else:
        要求(amount <= set(totals),'账龄金额列缺少合计')
    count = table.get('count')
    要求(type(count) is int and count >= 0,'账龄总数无效')
    return cols,count


def _账龄合计(rec,colKeys,table):
    totals = table.get('totals')
    要求(isinstance(totals,dict) and set(totals) <= set(colKeys),'合计列不属于本表')
    out = []
    for k,v in totals.items():
        j = colKeys.index(k)
        col = rec['columns'][j]
        要求(col['type']=='amount','只有金额列可核对合计')
        if v is None:
            out.append(col['label']+'=未知')
            continue
        with localcontext() as ctx:
            ctx.prec = _运算精度(rec['rows'])
            total = sum((r[j] for r in rec['rows'] if r[j] not in ('',None)),Decimal(0))
        要求(total==Decimal(str(v)),'账龄合计与主程序不符')
        out.append(col['label']+'='+str(total))
    # 旧版有合计时仍逐列核验，但待核实与判断记录不能混算。
    return [] if table.get('view') == 'reviews' else out


def _账龄行(table, width):
    raw = table.get('rows')
    要求(isinstance(raw,list),'账龄结果缺少行数组')
    rows,ids,vouchers,kinds,seen = [],[],[],[],set()
    for row in raw:
        要求(isinstance(row,dict),'账龄明细行须为对象')
        rid = row.get('rowId')
        要求(非空(rid) and rid not in seen,'行标识缺失或重复')
        seen.add(rid)
        cells = row.get('cells')
        要求(isinstance(cells,list) and len(cells)==width,'返回明细列数不符')
        for v in cells:
            要求(v is None or isinstance(v,str) or type(v) in (int,Decimal),'明细单元格类型不符')
        kind = row.get('rowKind')
        要求(kind is None or 非空(kind),'行类型无效')
        voucher = row.get('voucherKey')
        要求(voucher is None or isinstance(voucher,str),'凭证标识无效')
        rows.append(list(cells)); ids.append(rid); vouchers.append(voucher); kinds.append(kind)
    return rows,ids,vouchers,kinds


def _账龄记录(src,info,meta,table,cols,rows,ids,vouchers,kinds,stage):
    for row in rows:
        要求(len(row)==len(cols),'返回明细列数不符')
        for j,v in enumerate(row):
            if cols[j]['type'] in ('text','date') and type(v) in (int,Decimal):
                row[j] = str(v)
    if table.get('view') == 'sources':
        # 主程序仅在行对象上给出凭证唯一键；来源表必须逐行原样保留，跨月重号不合并。
        要求('voucherKey' not in {c['key'] for c in cols},'来源表列键重复')
        要求(len(vouchers) == len(rows) and all(isinstance(v,str) for v in vouchers),
             '余额来源缺少凭证唯一键')
        cols.append(dict(key='voucherKey',label='凭证唯一键',type='code'))
        rows = [row + [v] for row,v in zip(rows,vouchers,strict=True)]
    meta['trace'] += '，仅导出当前范围'
    if table.get('view') == 'reviews' and 'pendingAmount' in table:
        meta['trace'] += f"，待核实金额 {table['pendingAmount']} 元"
    if table.get('staleResult') is True:
        meta['trace'] += '，旧结果已失效，仅列历史记录'
    rec = 规范直传(dict(id=src['id'],type='inline',meta=meta,columns=cols,rows=rows))
    if table.get('view')=='reconcile':
        rec['附表'] = list(_原账附表(table))
    if table.get('view') == 'reviews':
        rec['核实记录'] = True
        if 'pendingAmount' in table:
            rec['pendingAmount'] = table['pendingAmount']
    rec['totals'] = _账龄合计(rec,table['colKeys'],table)
    rec.update(type='cli',stage=stage,rowIds=ids,vouchers=vouchers,rowKinds=kinds,check=meta['trace'])
    return rec


def _有效日期(v):
    if not isinstance(v,str) or not re.fullmatch(r'\d{4}-\d{2}-\d{2}',v):
        return None
    try:
        return date.fromisoformat(v)
    except ValueError:
        return None


def _校验账龄上限(v, name='limitsDays'):
    要求(isinstance(v,list), f'{name} 必须为天数数组')
    prev = 0
    for day in v:
        要求(type(day) is int and 1 <= day <= 36500, f'{name} 上限须为 1 到 36500 的整数天数')
        要求(day > prev, f'{name} 上限必须严格递增且不重复')
        prev = day


def _校验账龄读取类型(args):
    要求(args.get('view') in 账龄视图,'账龄视图不支持')
    if 'source' in args:
        要求(args['source'] in ('saved','trial'),'账龄来源 source 只能为 saved 或 trial')
    if 'resultId' in args:
        要求(非空(args['resultId']),'结果编号 resultId 不得为空')
    for key in ('startDate','cutoffDate'):
        if key in args:
            要求(_有效日期(args[key]),f'{key} 须为有效 YYYY-MM-DD 日期')
    if 'startDate' in args and 'cutoffDate' in args:
        要求(_有效日期(args['startDate']) <= _有效日期(args['cutoffDate']),'起算日不能晚于截止日')
    if 'limitsDays' in args:
        _校验账龄上限(args['limitsDays'])
    if 'includeBills' in args:
        要求(type(args['includeBills']) is bool,'票据开关 includeBills 必须为布尔值')
    if 'subjectScope' in args:
        要求(isinstance(args['subjectScope'],list),'subjectScope 必须为数组')
    for key in ('code','party','partyName','codeName','search'):
        if key in args:
            要求(isinstance(args[key],str),f'{key} 必须为字符串')
    if 'band' in args:
        要求(type(args['band']) is int and args['band'] >= -2,'档位 band 必须为 -2、-1 或非负整数')
    if 'direction' in args:
        要求(isinstance(args['direction'],str) and args['direction'] in ('','借','贷','debit','credit'),
             '方向 direction 只能为空、借、贷、debit 或 credit')
    if 'side' in args:
        要求(isinstance(args['side'],str) and args['side'] in ('','借','贷'),'方向 side 只能为空、借或贷')
    if 'olderThanDays' in args:
        要求(type(args['olderThanDays']) is int and args['olderThanDays'] >= 0,
             '账龄筛选 olderThanDays 必须为非负整数天数')
    if 'index' in args:
        要求(type(args['index']) is int and args['index'] >= 0,'分页起始位置 index 必须为非负整数')
    if 'all' in args:
        要求(type(args['all']) is bool,'取全标记 all 必须为布尔值')
    if 'full' in args:
        要求(type(args['full']) is bool,'取全标记 full 必须为布尔值')


def _校验试算步骤参数(args):
    start = _有效日期(args.get('startDate'))
    要求(start is not None,'临时试算须提供有效的 startDate（YYYY-MM-DD）')
    single,listed = 'cutoffDate' in args,'cutoffDates' in args
    要求(single != listed,'cutoffDate 与 cutoffDates 只能二选一')
    if single:
        要求(_有效日期(args['cutoffDate']),'cutoffDate 须为有效 YYYY-MM-DD 日期')
        cutoffs = [args['cutoffDate']]
    else:
        raw = args['cutoffDates']
        要求(isinstance(raw,list) and raw,'cutoffDates 必须为非空日期数组')
        for d in raw:
            要求(_有效日期(d),'cutoffDates 须为有效 YYYY-MM-DD 日期')
        要求(len(set(raw))==len(raw),'cutoffDates 不得重复')
        cutoffs = list(raw)
    for d in cutoffs:
        要求(start <= _有效日期(d),'起算日不能晚于截止日')
    if 'limitsDays' in args:
        _校验账龄上限(args['limitsDays'])
    if 'includeBills' in args:
        要求(type(args['includeBills']) is bool,'票据开关 includeBills 必须为布尔值')
    if 'subjectScope' in args:
        要求(isinstance(args['subjectScope'],list),'subjectScope 必须为数组')


def _校验已保存读取参数(args):
    要求('all' not in args and 'full' not in args,'已保存结果由脚本逐页核对取全')
    要求(args.get('index',0)==0,'起始页须为 0，由脚本负责翻页')
    if args.get('view') in 账龄结果视图:
        要求(非空(args.get('resultId')) and 非空(args.get('cutoffDate')),
             '须提供结果编号和截止日，程序复核后再给数')


def _校验试算读取参数(args,trial):
    要求(args.get('source')=='trial','试算读取须引用 source=trial')
    要求('resultId' not in args,'试算读取不指定结果编号 resultId')
    要求('full' not in args,'试算取全请使用 all')
    要求(args.get('all') is True,'试算取全须在同一请求内一次完成，避免重复试算')
    要求(args.get('index',0)==0,'试算取全不指定分页起点')
    if 'startDate' in args:
        要求(args['startDate']==trial['startDate'],'试算读取起算日与试算请求不一致')
    cutoffs = list(trial['cutoffDates']) if 'cutoffDates' in trial else [trial['cutoffDate']]
    if args.get('view') in 账龄结果视图 and len(cutoffs) > 1:
        要求(非空(args.get('cutoffDate')),'本次试算包含多个截止日，读取时须指定 cutoffDate')
    if 'cutoffDate' in args:
        要求(args['cutoffDate'] in cutoffs,'读取截止日不在本次试算范围')


def _试算截止日(args,trial):
    cutoffs = list(trial['cutoffDates']) if 'cutoffDates' in trial else [trial['cutoffDate']]
    return args.get('cutoffDate') or (cutoffs[0] if len(cutoffs)==1 else None)


def _账龄元数据(table, view, trial_mode, args, trial):
    要求(isinstance(table,dict),'账龄返回结构不符')
    if 'view' in table:
        要求(table['view']==view,'账龄返回视图与请求不符')
    cols,count = _账龄表头(table,view)
    rid = table.get('resultId')
    if table.get('staleResult') is True:
        要求(view=='reviews' and not trial_mode and not args.get('resultId') and not rid and count>0,
           '旧账龄结果已失效，请在桌面重新计算，不能作为零条待核实')
    if view in 账龄结果视图 or trial_mode:
        要求(非空(rid),'缺少结果编号')
    else:
        要求(rid is None or isinstance(rid,str),'结果编号格式无效')
    start = None
    if trial_mode:
        sv = trial['startDate']
        if view in 账龄结果视图:
            要求(table.get('trial') is True,'试算结果缺少试算标记')
            要求(type(table.get('preview')) is bool,'试算结果缺少预览标记')
            要求(table.get('startDate')==sv,'返回起算日与试算请求不符')
            要求(table.get('cutoffDate')==_试算截止日(args,trial),'返回截止日与试算请求不符')
            start = sv
        elif view in ('opening','reviews'):
            label = '试算期初结果' if view=='opening' else '试算核实结果'
            要求(table.get('trial') is True,f'{label}缺少试算标记')
            要求(type(table.get('preview')) is bool,f'{label}缺少预览标记')
            要求(table.get('startDate')==sv,'返回起算日与试算请求不符')
            start = sv
    else:
        if view in 账龄结果视图:
            要求(table.get('trial') is False,'已保存结果不得带试算标记')
            要求(type(table.get('preview')) is bool,'缺少预览标记')
            要求(table.get('cutoffDate')==args.get('cutoffDate'),'返回截止日与请求不一致')
            要求(rid==args.get('resultId'),'返回结果编号与请求不一致')
            if 'startDate' in args:
                要求(table.get('startDate')==args['startDate'],'返回起算日与请求不一致')
                start = args['startDate']
            elif 'startDate' in table:
                要求(_有效日期(table.get('startDate')),'返回起算日格式无效')
                start = table['startDate']
        else:
            if 'trial' in table:
                要求(table['trial'] is False,'已保存结果不得带试算标记')
            if 'preview' in table:
                要求(type(table['preview']) is bool,'预览标记格式无效')
            if 非空(args.get('resultId')):
                要求(rid==args['resultId'],'返回结果编号与请求不一致')
            elif view=='opening':
                # 未显式指定编号的期初预览不挂已存结果编号，避免归到不同口径的结果。
                rid = None
            elif not 非空(rid):
                rid = None
            if view=='opening':
                if 'startDate' in args:
                    要求(table.get('startDate')==args['startDate'],'返回起算日与请求不一致')
                    start = args['startDate']
                else:
                    要求(_有效日期(table.get('startDate')),'返回起算日格式无效')
                    start = table['startDate']
    if 'total' in table:
        要求(type(table['total']) is int and table['total']==count,'账龄总数不一致')
    sig = (table.get('cols'),table.get('colKeys'),table.get('colTypes'),table.get('totals'),
           table.get('count'),table.get('resultId'),table.get('startDate'),table.get('cutoffDate'),
           table.get('preview'),table.get('trial'),table.get('limitsDays'),table.get('bandLabels'),
           table.get('staleResult'),table.get('controls'),table.get('gaps'),table.get('pendingAmount'),
           *(table.get(k) for k in 原账附项))
    return dict(cols=cols,count=count,resultId=rid,start=start,preview=table.get('preview'),sig=sig)


def _账龄页面一致(page, first, view, trial_mode, args, trial, meta_t):
    meta_p = _账龄元数据(page,view,trial_mode,args,trial)
    要求(meta_p['sig']==meta_t['sig'],'分页列名、列键、列型、合计、编号、日期或标记变化')
    return meta_p


def _账龄口径(info):
    org = info.get('org') if isinstance(info.get('org'),str) else ''
    name = info.get('book') if isinstance(info.get('book'),str) else ''
    return org.strip() or '未填写单位',name.strip() or '未填写账簿'


def _读取账龄(exe: Path, src: dict, trial) -> dict:
    要求(src['scope']=='result','账龄取数范围与操作不符')
    book,steps = src['book'],src['steps']
    args = dict(steps[-1].get('a',{}))
    if args.get('source')=='trial':
        return _读取账龄试算(exe,src,trial,args)
    view = args['view']
    要求(view!='status','账龄状态无明细可导出')
    base = [dict(op='info'),*steps]
    first = _取数(exe,book,base)
    info,table = first[0],first[-1]
    meta_t = _账龄元数据(table,view,False,args,None)
    cols,resultId,count = meta_t['cols'],meta_t['resultId'],meta_t['count']
    offsets = 分页偏移(count)
    rows,ids,vouchers,kinds = [],[],[],[]
    if offsets:
        pages = [steps[-1] | dict(a=args | dict(index=i)) for i in offsets]
        data = _取数(exe,book,[dict(op='info'),*steps[:-1],*pages])
        要求(data[0]==info and data[len(steps)]==table,'两次查询结果或口径发生变化')
        for pos,page in zip(offsets,data[len(steps):],strict=True):
            meta_p = _账龄页面一致(page,meta_t,view,False,args,None,meta_t)
            idx = page.get('index')
            要求(type(idx) is int and idx==pos,'分页起始位置不符')
            page_rows = page.get('rows')
            要求(isinstance(page_rows,list) and len(page_rows)==min(512,count-pos),'分页行数不符')
            if 'returned' in page:
                要求(type(page['returned']) is int and page['returned']==len(page_rows),'分页返回数不符')
            要求(page.get('hasMore') is (pos+len(page_rows)<count),'翻页标记不符')
        rows,ids,vouchers,kinds = _账龄行(dict(rows=[r for p in data[len(steps):] for r in p['rows']]),len(cols))
    else:
        要求(isinstance(table.get('rows'),list) and not table['rows'],'零行结果存在多余明细')
        要求(table.get('index')==0 and table.get('hasMore') is False,'零行分页标记不符')
    start = meta_t['start']
    if view in 账龄结果视图:
        cutoff = args['cutoffDate']
        period = f"{start}—{cutoff}" if start else f"截止日 {cutoff}"
        flags = f"试算标记：否，预览标记：{'是' if meta_t['preview'] else '否'}"
        label = f"结果编号 {resultId}"
    elif view=='opening':
        period = f"起算日 {start}"
        flags = ''
        label = (f"结果编号 {resultId}" if 非空(args.get('resultId'))
                 else '期初预览，不引用已存结果编号')
    else:
        s0,e0 = info.get('start'),info.get('end')
        period = f"{s0}—{e0}" if s0 not in (None,'') and e0 not in (None,'') else '全部期间'
        flags = ''
        label = f"结果编号 {resultId}" if resultId else (
            '独立核实记录' if table.get('staleResult') else '独立核实记录，结果编号 尚未计算')
    tail = f"，{flags}" if flags else ''
    if not flags and resultId and table.get('trial') is False and type(meta_t['preview']) is bool:
        tail = f"，试算标记：否，预览标记：{'是' if meta_t['preview'] else '否'}"
    org,book_name = _账龄口径(info)
    meta = dict(org=org,book=book_name,period=period,
                unit=src['unit'],basis=src['basis'],
                filter=json.dumps(args,ensure_ascii=False,separators=(',',':')))
    meta['trace'] = f"账龄{view}，{label}，共 {count} 行，核对 {len(offsets)} 页{tail}"
    return _账龄记录(src,info,meta,table,cols,rows,ids,vouchers,kinds,'aging')


def _读取账龄试算(exe: Path, src: dict, trial, args: dict) -> dict:
    要求(trial is not None,'试算来源须先在同一组步骤中执行 agingTrial')
    要求(src['scope']=='result','账龄取数范围与操作不符')
    view = args['view']
    要求(view!='status','账龄状态无明细可导出')
    data = _取数(exe,src['book'],[dict(op='info'),*src['steps']])
    要求(len(data)>=3 and isinstance(data[1],dict),'试算步骤返回结构不符')
    info,summary,table = data[0],data[1],data[-1]
    return _核对试算表(src,trial,info,summary,table)


def _核对试算表(src,trial,info,summary,table):
    args = src['steps'][-1]['a']
    view = args['view']
    meta_t = _账龄元数据(table,view,True,args,trial)
    cols,resultId,count = meta_t['cols'],meta_t['resultId'],meta_t['count']
    要求(非空(summary.get('resultId')),'试算摘要缺少结果编号')
    要求(resultId==summary['resultId'],'试算结果编号与试算步骤不一致')
    要求(summary.get('startDate')==trial['startDate'],'试算摘要起算日不符')
    if 'trial' in summary:
        要求(summary['trial'] is True,'试算摘要标记不符')
    for key in ('limitsDays','includeBills','subjectScope'):
        if key in trial and key in summary:
            要求(summary[key]==trial[key],'试算摘要规则不符')
    if 'limitsDays' in table and 'limitsDays' in summary:
        要求(table['limitsDays']==summary['limitsDays'],'试算分档与摘要不一致')
    dates = trial.get('cutoffDates') or [trial['cutoffDate']]
    if 'cutoffDates' in summary or 'cutoffDate' in summary:
        要求((summary.get('cutoffDates') or [summary.get('cutoffDate')])==dates,'试算截止日与摘要不符')
    flag = summary
    if len(dates)>1 and args.get('cutoffDate') and 'sections' in summary:
        flag = next((s for s in summary['sections'] if s.get('cutoffDate')==args['cutoffDate']),{})
        要求('preview' in flag,'试算分段缺少预览标记')
    if 'preview' in flag:
        要求(flag['preview'] is meta_t['preview'],'试算预览与所选截止日不一致')
    idx = table.get('index')
    要求(type(idx) is int and idx==0,'试算取全起始位置不符')
    要求(table.get('hasMore') is False,'试算取全翻页标记不符')
    rows,ids,vouchers,kinds = _账龄行(table,len(cols))
    要求(len(rows)==count,'试算返回行数与总数不符')
    pages = table.get('pages')
    要求(isinstance(pages,list),'试算取全缺少 512 行分组信息')
    pos = 0
    for p in pages:
        要求(isinstance(p,dict) and p.get('index')==pos and type(p.get('returned')) is int
           and p['returned']==min(512,count-pos) and p['returned']>0,'试算 512 行分组不符')
        pos += p['returned']
    要求(pos==count,'试算分组总数不符')
    if 'returned' in table:
        要求(type(table['returned']) is int and table['returned']==len(rows),'试算返回数不符')
    start = trial['startDate']
    if view in 账龄结果视图:
        selected = _试算截止日(args,trial)
        period = f"{start}—{selected}"
    elif view=='opening':
        period = f"起算日 {start}"
    else:
        s0,e0 = info.get('start'),info.get('end')
        period = f"{s0}—{e0}" if s0 not in (None,'') and e0 not in (None,'') else '全部期间'
    if view in 账龄结果视图 or view in ('opening','reviews'):
        flags = f"试算标记：是，预览标记：{'是' if meta_t['preview'] else '否'}"
    else:
        flags = ''
    tail = f"，{flags}" if flags else ''
    org,book_name = _账龄口径(info)
    meta = dict(org=org,book=book_name,period=period,
                unit=src['unit'],basis=src['basis'],
                filter=json.dumps(args,ensure_ascii=False,separators=(',',':')))
    meta['trace'] = f"账龄{view}临时试算，未写回，试算编号 {resultId}，共 {count} 行{tail}"
    return _账龄记录(src,info,meta,table,cols,rows,ids,vouchers,kinds,'agingTrial')


def _检查取数步骤(src,help_data):
    steps,scope,book = src['steps'],src['scope'],src['book']
    trial = None
    agingFields = set(help_data.get('agingFields') or 账龄字段)
    trialFields = set(help_data.get('agingTrialFields') or 账龄试算字段)
    for step in steps:
        op = step['op']
        # 逐项核对当前版本帮助，禁止调用方自行追加导出步骤。
        if op in ('aging','agingTrial'):
            要求(op in help_data['ops'],'当前程序未提供账龄功能，请使用超级小账套 2.3.0 及以上版本')
        要求(op in 只读操作 and op in help_data['ops'],'主程序不支持该操作')
        if op=='query':
            query = step['a']['q']
            要求(query['page'] in help_data['pages'] and query.keys() <= set(help_data['queryFields']),
               '查询页面或条件不支持')
            if query['page']=='凭证' or scope=='voucher':
                要求(query['page']=='凭证' and 非空(query.get('voucher')),'须提供完整凭证唯一标识')
        elif op in ('aging','agingTrial'):
            args = step.get('a',{})
            allowed = trialFields if op=='agingTrial' else agingFields
            要求(isinstance(args,dict) and args.keys() <= allowed,'账龄参数不支持')
            要求(not {'from','to'} & args.keys(),'账龄按日传参，不使用年月字段')
            if op=='agingTrial':
                _校验试算步骤参数(args)
                要求(trial is None,'试算只能执行一次')
                trial = args
            else:
                _校验账龄读取类型(args)
                if args.get('source')=='trial':
                    要求(trial is not None,'试算来源须先在同一组步骤中执行 agingTrial')
    op = steps[-1]['op']
    if op=='aging':
        args = steps[-1].get('a',{})
        if args.get('source')=='trial':
            要求(len(steps)==2 and steps[0]['op']=='agingTrial',
               '试算来源须在同一组步骤内先执行一次 agingTrial 再读取')
            _校验试算读取参数(args,trial)
        else:
            要求(len(steps)==1,'普通查账不得夹带账龄试算或多余账龄步骤')
            _校验已保存读取参数(args)
        要求(scope=='result','账龄取数范围与操作不符')
        return trial
    要求(op!='agingTrial','试算结果须用账龄视图读取')
    要求(not any(s['op'] in ('aging','agingTrial') for s in steps),'普通查账不得夹带账龄步骤')
    要求(op=='query' or scope=='result','取数范围与操作不符')

def 读取来源(exe: Path, src: dict, help_data: dict) -> dict:
    trial = _检查取数步骤(src,help_data)
    steps,scope,book = src['steps'],src['scope'],src['book']
    op = steps[-1]['op']
    if op=='aging':
        return _读取账龄(exe,src,trial)
    args = steps[-1].get('a',{})
    filters = args['q'] if op=='query' else args
    prefix = [dict(op='info'),*steps]
    first = _取数(exe,book,prefix)
    info,table = first[0],first[-1]
    start,end = filters.get('from',info.get('start')),filters.get('to',info.get('end'))
    要求(start and end and info.get('start') and info.get('end') and
       int(info['start'])<=int(start)<=int(end)<=int(info['end']),'账簿期间缺失或越界')
    period = f'{start}—{end}'
    meta = dict(org=info['org'],book=info['book'],period=period,unit=src['unit'],basis=src['basis'],
                filter=json.dumps(filters,ensure_ascii=False,default=str,separators=(',',':')) or '全部')
    rows,ids,vouchers,kinds = [],[],[],[]
    cols = _结果列(table)
    if op=='query':
        count = table['count']
        offsets = 分页偏移(count)
        if offsets:
            # 仅在相同请求内重放筛选并取全，绝不向主程序申请更宽的整表范围。
            pages = [dict(op='page',a=dict(index=i)) for i in offsets]
            data = _取数(exe,book,prefix+pages)
            要求(data[0]==info and data[len(prefix)-1]==table,'两次查询范围或汇总发生变化')
            seen = set()
            for pos,page in zip(offsets,data[len(prefix):],strict=True):
                要求(page['colKeys']==table['colKeys'] and page.get('index',pos)==pos and
                   len(page['rows'])==min(512,count-pos),'分页不完整或列序变化')
                for row in page['rows']:
                    rid = row['rowId']
                    要求(rid not in ('',None) and rid not in seen,'行标识缺失或重复')
                    seen.add(rid)
                    voucher = row.get('voucherKey')
                    if scope=='voucher':
                        要求(voucher==filters['voucher'],'完整凭证标识不一致')
                    kinds.append(row.get('rowKind'))
                    ids.append(rid)
                    vouchers.append(voucher)
                    rows.append(row['cells'])
        meta['trace'] = f"{filters['page']}，命中 {count} 行，核对 {len(offsets)} 页"
    else:
        要求(not table.get('hasMore'),'结果尚未取全')
        rows = [r['cells'] if isinstance(r,dict) else r for r in table['rows']]
        要求(len(rows)==table.get('count',len(rows)), '返回行数不符')
        meta['trace'] = op+' 结构化返回'
    for row in rows:
        要求(len(row)==len(cols),'返回明细列数不符')
        for j,v in enumerate(row):
            if cols[j]['type'] in ('text','date') and type(v) in (int,Decimal):
                row[j] = str(v)
    rec = 规范直传(dict(id=src['id'],type='inline',meta=meta,columns=cols,rows=rows))
    if op=='query' and rows:
        totals = []
        for j,col in enumerate(cols):
            field = {'dr':'debit','cr':'credit'}.get(col['key'])
            if field and table.get(field) is not None:
                with localcontext() as ctx:
                    if not totals:
                        precision = _运算精度(rec['rows'])
                    ctx.prec = precision
                    total = sum((r[j] for r in rec['rows'] if r[j] not in ('',None)),Decimal(0))
                要求(total==Decimal(str(table[field])), '借贷金额与主程序不符')
                totals.append(col['label']+'='+str(total))
        if scope=='selection':
            selected = []
            for a,b,c,d in src['rects']:
                要求(c<len(rows) and d<len(cols),'选区越界')
                selected.append((a,b,c,d))
            parts = []
            for i,(a,b,c,d) in enumerate(selected,1):
                part = rec | dict(type='cli',stage=op,columns=cols[b:d+1],
                    rows=[row[b:d+1] for row in rec['rows'][a:c+1]],expected=c-a+1,read=c-a+1,
                    rowIds=ids[a:c+1],vouchers=vouchers[a:c+1],rowKinds=kinds[a:c+1],
                    meta=meta | dict(trace=meta['trace']+f'，选区 {i}，行 {a+1} 至 {c+1}，列 {b+1} 至 {d+1}'))
                parts.append(part)
            return parts[0] if len(parts)==1 else dict(parts=parts,id=src['id'],state='ok',meta=meta)
        rec['totals'] = totals
        for key,label,values in [('rowId','行标识',ids),('voucherKey','凭证标识',vouchers)]:
            if key not in table['colKeys'] and any(v is not None for v in values):
                cols.append(dict(key=key,label=label,type='code'))
                rec['rows'] = [row+(str(v) if v is not None else None,) for row,v in zip(rec['rows'],values,strict=True)]
    rec.update(type='cli',stage=op,rowIds=ids,vouchers=vouchers,rowKinds=kinds,check=meta['trace'])
    return rec

def _收集(req, direct):
    records = []
    help_data = None
    failure = None
    # 同一账套同一组条件只试算一次，六种视图共用同一个结果编号。
    groups,cache = {},{}
    for src in req['sources']:
        if src['type']=='cli' and src['steps'][0]['op']=='agingTrial':
            key = (src['book'],json.dumps(src['steps'][0],sort_keys=True,default=str))
            groups.setdefault(key,[]).append(src)
    by_id = {s['id']:group for group in groups.values() if len(group)>1 for s in group}
    for src in req['sources']:
        if src['type']=='inline':
            records.append(direct[src['id']])
            continue
        exe = Path(req['exe'])
        try:
            if failure:
                raise 核对错误(failure)
            if help_data is None:
                help_data = 检查程序(exe)
            group = by_id.get(src['id'])
            if not group:
                rec = 读取来源(exe,src,help_data)
            else:
                if src['id'] not in cache:
                    try:
                        for item in group:
                            _检查取数步骤(item,help_data)
                        steps = [dict(op='info'),src['steps'][0],*(s['steps'][-1] for s in group)]
                        info,summary,*tables = _取数(exe,src['book'],steps)
                        for item,table in zip(group,tables,strict=True):
                            cache[item['id']] = (info,summary,table)
                    except (ValueError,OSError,KeyError,TypeError,IndexError,ArithmeticError,AttributeError) as exc:
                        cache.update({s['id']:exc for s in group})
                data = cache[src['id']]
                if isinstance(data,Exception):
                    raise data
                rec = _核对试算表(src,src['steps'][0]['a'],*data)
        except (ValueError, OSError, KeyError, TypeError, IndexError, ArithmeticError, AttributeError) as exc:
            reason = str(exc) if isinstance(exc,核对错误) else '程序不可用或返回结构不符'
            if help_data is None:
                failure = reason
            rec = dict(id=src['id'],type='cli',meta=dict(basis=src['basis'],unit=src['unit'],filter='未取数'),
                       state='failed',expected=None,read=None,stage=getattr(exc,'stage','cli'),reason=reason)
        records.append(rec)
    if req['mode']=='single':
        要求(len({(r['meta']['org'],r['meta']['book']) for r in records if r['state']=='ok'})<=1,'混合来源账簿不一致')
    return records


def _展开选区(req, records):
    # 共享一次查账结果，分表后只向写入器传选区内的行列。
    if not any('parts' in r for r in records):
        return req,records
    expanded, sheets = [], []
    ids = {r['id'] for r in records}
    for r in records:
        if 'parts' not in r:
            expanded.append(r)
            continue
        for i,part in enumerate(r['parts'],1):
            key = f"{r['id']}#选区{i}"
            要求(key not in ids,'选区编号冲突')
            expanded.append(part | dict(id=key))
    for sh in req['sheets']:
        groups = [r for r in records if 'parts' in r and r['id'] in sh['sources']]
        if not groups:
            sheets.append(sh)
            continue
        要求(len(sh['sources'])==1 and not sh.get('calculations'),'多选区请单独分表核对')
        for i,part in enumerate(groups[0]['parts'],1):
            sheets.append(sh | dict(name=f"{sh['name']}_选区{i}",sources=[f"{part['id']}#选区{i}"]))
    return req | dict(sheets=sheets),expanded


def _返回():
    return dict(status='error',file=None,verified=False,items=[],
                timingMs=dict.fromkeys(('fetch','csvRead','write','verify','cleanup','total'),0))


def _耗时(start):
    return round((perf_counter_ns()-start)/1_000_000,3)


def 执行导出(req: dict) -> dict:
    result = _返回()
    start = perf_counter_ns()
    timing = result['timingMs']
    target = None
    stage = 'input'
    try:
        direct = _检查并收集(req)
        target = Path(req['target'])
        tick = perf_counter_ns()
        records = _收集(req,direct)
        if len(direct) != len(records):
            timing['fetch'] = _耗时(tick)
        stage = 'write'
        tick = perf_counter_ns()
        req,records = _展开选区(req,records)
        extra = []
        sheets = list(req['sheets'])
        for rec in records:
            for name,labels,rows in rec.get('附表',[]):
                if not rows:
                    continue
                sid = rec['id']+'#'+name
                要求(all(s['id']!=sid for s in records),'核对附表编号冲突')
                cols = [dict(key=k,label=k,type='code' if '编码' in k else 'text' if k in
                    '时点 依据 顶级控制 往来单位 年度 状态 是否阻断 类别 内容 科目名称 方向 相符 往来组合 单位 原科目 转入科目'.split()
                    else 'amount') for k in labels.split()]
                part = 规范直传(dict(id=sid,type='inline',meta=rec['meta'],columns=cols,rows=rows))
                extra.append(part | dict(type='cli',stage=rec['stage'],check=rec['check']))
                sheets.append(dict(name=name,kind='detail',sources=[sid]))
        records = records + extra
        req = req | dict(sheets=sheets)
        plan = 规划工作簿(req,records)
        result['items'] = plan['items']
        if plan['sheets']:
            写入工作簿(plan,target)
            timing['write'] = _耗时(tick)
            stage = 'verify'
            tick = perf_counter_ns()
            只读核验(target,records,plan)
            timing['verify'] = _耗时(tick)
            result.update(verified=True,file=str(target))
        result['status'] = plan['status']
    except (ValueError,TypeError,KeyError,AttributeError,IndexError,OSError,ArithmeticError,
            BadZipFile,LargeZipFile,MemoryError,KeyboardInterrupt) as exc:
        if stage=='write':
            for item in result['items']:
                item['written'] = 0
        if isinstance(exc,FileExistsError):
            reason = '目标重名，未覆盖'
        elif isinstance(exc,核对错误):
            reason = str(exc)
        else:
            reason = {'input':'请求格式或字段不符','write':'工作簿规划或写入失败','verify':'成品核验失败'}[stage]
        if stage=='verify':
            reason += f'，未通过核验的目标 {target}'
        result['items'].append(dict(id='',state='failed',expected=None,read=None,written=None,stage=stage,reason=reason))
    timing['total'] = _耗时(start)
    return result


def 主入口() -> int:
    start = perf_counter_ns()
    try:
        req = _解码(sys.stdin.buffer.read())
        result = 执行导出(req)
    except (ValueError,ArithmeticError,RecursionError):
        result = _返回()
        result['items'].append(dict(id='',state='failed',expected=None,read=None,written=None,
                                    stage='input',reason='请求不是有效 UTF-8 JSON'))
    result['timingMs']['total'] = _耗时(start)
    sys.stdout.buffer.write(json.dumps(result, ensure_ascii=False).encode('utf-8'))
    return {'ok':0,'empty':0,'partial':2,'error':1}[result['status']]


if __name__ == '__main__':
    sys.exit(主入口())
