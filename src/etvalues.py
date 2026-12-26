"""Value-only working copies of ET files. Never recalculate or edit the source."""
from math import isfinite
from xml.etree import ElementTree as ET
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

GUIDE = ('ET 公式按上次保存的结果读取，合并副本不保留公式，也不会重新计算。'
         '结果为空、未保存或出错的公式按空白处理，不补 0。'
         '请核对“ET公式取值”页，粘回原表时只选反馈列，使用“选择性粘贴 → 数值”。')
HINT = 'ET 按保存值合并，不重算。粘回原表时请只粘贴反馈列的数值。'

def snapshot(sheet, refs):
    """Flatten cached results. Retain a bounded diagnostics sample per sheet."""
    count = blank = error = 0
    empty_examples, bad_examples, cols = [], [], set()
    for ref in refs:
        c = sheet[ref] if isinstance(ref, str) else sheet.cell(*ref)
        count += 1
        cols.add(c.column)
        value = c.value
        if c.data_type == 'e' or (isinstance(value,float) and not isfinite(value)):
            error += 1
            if len(bad_examples) < 12:
                bad_examples.append(c.coordinate + ' ' + str(value)[:24])
            c.value = None
        elif value is None or value == '':
            blank += 1
            if len(empty_examples) < 12:
                empty_examples.append(c.coordinate)
            if value is not None:c.value = None
        elif isinstance(value,str):
            # A string result starting with '=' must remain literal after saving.
            c.data_type = 's'
    if not count:return None
    columns = '、'.join(get_column_letter(c) for c in sorted(cols)[:60])
    if len(cols) > 60:columns += ' 等%d列' % len(cols)
    return (sheet.title, count, count-blank-error, blank, error, columns,
            '、'.join(empty_examples), '、'.join(bad_examples))

def from_legacy(book):
    rows = []
    for ws in book.worksheets:
        row = snapshot(ws, getattr(ws, '_et_refs', ()))
        if row:rows.append(row)
    return tuple(rows)

def _references(stream):
    from openpyxl.utils import coordinate_to_tuple
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    # Track implicit coordinates as well as explicit references.
    row = col = 0
    formula = False
    parser=ET.iterparse(stream,events=('start','end'))
    root=next(parser)[1]
    for event,node in parser:
        if event=='start':
            if node.tag==ns+'row':
                row=int(node.get('r',row+1));col=0
            elif node.tag==ns+'c':
                formula=False
                if node.get('r'):row,col=coordinate_to_tuple(node.get('r'))
                else:col+=1
            elif node.tag==ns+'f':formula=True
        else:
            if node.tag==ns+'c' and formula:yield (row,col)
            if node.tag==ns+'row':root.clear()
            node.clear()

def from_zip(path):
    """Only resave a ZIP-based ET when it actually contains cell formulas."""
    from contextlib import closing
    from zipfile import ZipFile
    rows=[]
    cached=None
    try:
        with closing(load_workbook(str(path),read_only=True,data_only=True,keep_links=False)) as meta:
            sheets=[(w.title,w._worksheet_path) for w in meta.worksheets]
        with ZipFile(str(path)) as z:
            for name,part in sheets:
                with z.open(part) as src:
                    refs=_references(src)
                    first=next(refs,None)
                    if first is None:continue
                    if cached is None:
                        cached=load_workbook(str(path),data_only=True,keep_links=False)
                    from itertools import chain
                    rows.append(snapshot(cached[name],chain([first],refs)))
        if cached is not None:
            temp=path.with_name('values.xlsx')
            cached.save(str(temp))
            temp.replace(path)
    finally:
        if cached is not None:cached.close()
    return tuple(rows)

def summary(rows):
    n=sum(r[1] for r in rows)
    empty=sum(r[3] for r in rows)
    err=sum(r[4] for r in rows)
    return 'ET 公式 %d 格，取值 %d 格，空结果或缺缓存 %d 格，错误 %d 格。%s' % (n,n-empty-err,empty,err,HINT)

def report(tabs, counts, book, path, role):
    data=getattr(book,'_et_results',())
    if not data:return
    rows=tabs.setdefault('ET公式取值',[['文件类型','来源路径','工作表','公式格数','已取值','空结果或无缓存','计算错误','含公式的列','空白示例（前12格）','错误示例（前12格）','处理说明']])
    for row in data:
        rows.append([role,str(path)]+list(row)+['采用上次保存值，空结果及错误留空。仅粘回反馈列，避开公式列。'])
        counts['ET公式格']+=row[1]
        if row[3]+row[4]:counts['其中空或错误']+=row[3]+row[4]

def xml_cached_book(text):
    """SpreadsheetML ET: read ss:Data and never evaluate ss:Formula."""
    import datetime as dt
    from openpyxl import Workbook
    from xlcompat import _sxml_attr as attr, _NS_SS
    q='{'+_NS_SS+'}'
    book=Workbook()
    book.remove(book.active)
    root=ET.fromstring(text)
    for part in root.iter(q+'Worksheet'):
        ws=book.create_sheet(attr(part,'Name') or None)
        ws._et_refs=[]
        table=part.find(q+'Table')
        if table is None:continue
        y=0
        for line in table.findall(q+'Row'):
            pos=int(attr(line,'Index') or y+1)
            if pos<=y:raise ValueError('表内行号顺序异常，请核对')
            y,x=pos,0
            for cell in line.findall(q+'Cell'):
                pos=int(attr(cell,'Index') or x+1)
                if pos<=x:raise ValueError('表内列号顺序异常，请核对')
                x=pos
                end=x+int(attr(cell,'MergeAcross') or 0)
                if end>16384 or int(attr(cell,'MergeDown') or 0):
                    raise ValueError('XML 表存在跨行或超宽区域，请先另存 XLSX')
                if attr(cell,'Formula'):ws._et_refs.append((y,x))
                data=cell.find(q+'Data')
                if data is not None:
                    kind=attr(data,'Type')
                    v=''.join(data.itertext())
                    if v:
                        c=ws.cell(y,x)
                        if kind=='Number':c.value=float(v)
                        elif kind=='Boolean':c.value=v.lower() in ('true','1')
                        elif kind=='DateTime':c.value=dt.datetime.fromisoformat(v.rstrip('Z'))
                        else:
                            c.value=v
                            c.data_type='e' if kind=='Error' else 's'
                if end>x:ws.merge_cells(start_row=y,end_row=y,start_column=x,end_column=end)
                x=end
    if not book.worksheets:raise ValueError('未识别出工作表')
    return book
