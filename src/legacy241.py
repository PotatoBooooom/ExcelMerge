"""Old spreadsheets are converted in memory to a value copy."""
from openpyxl import Workbook,load_workbook
import xlcompat,re

def getbook(p):
    from pathlib import Path
    p=Path(p)
    if p.suffix.lower()!='.et':return read_values(p)
    real=xlcompat.read_path(p)
    book=read_values(Path(real))
    book._et_results=xlcompat.et_info(real)
    return book

def read_values(p):
    kind=xlcompat.sniff(str(p))
    if kind=='zip':
        with p.open('rb') as src:
            return load_workbook(src,keep_links=False)
    if p.suffix.lower() not in ('.xls','.et'):raise ValueError('无法读取此格式，请另存为 xlsx')
    obj=Workbook();obj.remove(obj.active)
    if kind in ('xml','html'):
        text=xlcompat._read_text(str(p))
        if kind=='xml' and p.suffix.lower()=='.et' and re.search(r'(?i)\bformula\s*=',text):
            from etvalues import xml_cached_book
            return xml_cached_book(text)
        if kind=='html' and len(re.findall(r'<table\b',text,re.I))!=1:raise ValueError('多表网页请先另存 xlsx')
        if re.search(r'(?i)\bformula\s*=|\browspan\s*=|\bmergedown\s*=|<[^>]*row\s[^>]*:index=',text):
            raise ValueError('含公式或跨行结构的网页/XML 表请先另存 xlsx')
        for title,rows,_ in xlcompat.read_foreign(str(p)):
            s=obj.create_sheet(title)
            for r,row in enumerate(rows,1):
                for c,v in enumerate(row,1):
                    if v:s.cell(r,c,v).data_type='s'
    else:
        import xlrd
        b=xlrd.open_workbook(str(p),formatting_info=True,on_demand=True)
        try:
            for t in b.sheets():
                s=obj.create_sheet(t.name)
                if t.visibility:s.sheet_state='hidden'
                if getattr(t,'_protected241',False):s.protection.sheet=True
                for r in range(t.nrows):
                    for c in range(t.row_len(r)):
                        v=t.cell_value(r,c);k=t.cell_type(r,c)
                        if k in (0,6):continue
                        if k==3:v=xlrd.xldate_as_datetime(v,b.datemode)
                        if k==4:v=bool(v)
                        if k==5:v=xlrd.error_text_from_code.get(v,'#N/A')
                        cell=s.cell(r+1,c+1,v)
                        if k==1:cell.data_type='s'
                        if k==5:cell.data_type='e'
                        xf=b.xf_list[t.cell_xf_index(r,c)]
                        fmt=b.format_map.get(xf.format_key)
                        if fmt and fmt.format_str:cell.number_format=fmt.format_str
                if getattr(t,'_formula241',False):
                    if p.suffix.lower()=='.et':s._et_refs=t._et_refs
                    else:s._legacy_formula=True
                for a,z,x,y in t.merged_cells:
                    s.merge_cells(start_row=a+1,end_row=z,start_column=x+1,end_column=y)
        finally:b.release_resources()
    if not obj.worksheets:raise ValueError('未识别出工作表')
    return obj
