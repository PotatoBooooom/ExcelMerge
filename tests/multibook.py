"""Several workbooks, missing pages, mixed files and detached unsafe updates."""
from pathlib import Path
import sys,os,random,tempfile,hashlib
base=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else Path(__file__).resolve().parents[1]/'src'
sys.path[:0]=[str(base),str(base/'Lib/site-packages')]
os.environ['OPENPYXL_LXML']='False'
from openpyxl import Workbook,load_workbook
import excel_join,merge_core,smart

HEAD=['记录编号','企业名称','业务期间','进度','反馈备注','锁定']
PAGES=['订单甲','订单乙','订单丙','订单丁']
def records(page,i):
    return ['S%d-%03d'%(page,i),'示例%d公司'%(i//2),'2026-08','待办',None,'只读%d'%i]
def answer(page,i):
    note=['=1+2','联络\n复核','00123','复核（第二轮）'][i%4]
    return records(page,i)[:3]+[0 if i%5==0 else '更新%d-%d'%(page,i),note,'只读%d'%i]
def make(root,seed,k,auto):
    rng=random.Random(44000+seed*31+k)
    book=Workbook()
    book.remove(book.active)
    pages=list(range(4))
    if k>=0:rng.shuffle(pages)
    for page in pages:
        if k==page:continue
        name=PAGES[page]
        if k>=0 and auto and (k+page+seed)%2:name+=' 已处理'
        tab=book.create_sheet(name)
        order=list(range(37))
        cols=list(range(6))
        if k>=0:rng.shuffle(order);rng.shuffle(cols)
        tab.append([HEAD[c] for c in cols])
        for i in order:
            row=records(page,i)
            # Six groups. A missing page never holds this group's assigned replies.
            owner=(page+1+i%5)%6
            if k==owner:row=answer(page,i)
            if k>=0:row[5]='不能写入'
            if k==6:
                row[1 if i%2 else 2]='其他公司' if i%2 else '2025-08'
                row[3:5]=['错选','非本次反馈']
            tab.append([row[c] for c in cols])
            if row[4]=='=1+2':tab.cell(tab.max_row,cols.index(4)+1).data_type='s'
    book.create_sheet('说明')['A1']='示例模板'
    p=root/('原表.xlsx' if k<0 else '分组%d/回收/工作簿.xlsx'%k)
    p.parent.mkdir(exist_ok=True,parents=True)
    book.save(str(p));book.close()
    return p

def check(root,seed,auto):
    os.environ['EMS_STATE_DIR']=str(root/'state')
    m=make(root,seed,-1,auto)
    files=[make(root,seed,k,auto) for k in range(7)]
    if seed%2:files.reverse()
    before={p:hashlib.sha256(p.read_bytes()).digest() for p in files+[m]}
    if auto:
        folder,stats,plan,_=excel_join.analyze(m,[root],root/'out',zones={s:{'cols':'F'} for s in PAGES})
        assert not stats['冲突格'],stats
        smart.generate(plan,folder)
        dest=folder/'汇总主表'/m.name
    else:
        a=merge_core.analyze(str(m),[str(p) for p in files],sheets=PAGES,key_cols=[0],protect_cols=[5])
        assert a.ok,len(a.hard_conflicts)
        dest=merge_core.commit(a,out_dir=str(root/'out'))
    assert all(hashlib.sha256(p.read_bytes()).digest()==v for p,v in before.items())
    result=load_workbook(str(dest),data_only=False)
    try:
        assert result['说明']['A1'].value=='示例模板'
        assert result.sheetnames==PAGES+['说明']+([] if auto else ['合并报告'])
        for page,name in enumerate(PAGES):
            sheet=result[name]
            assert sheet.max_column==6 and sheet.max_row==38
            assert list(next(sheet.values))==HEAD
            for i,row in enumerate(sheet.iter_rows(min_row=2)):
                values=[cell.value for cell in row]
                assert values==answer(page,i),(seed,auto,name,i,values,answer(page,i))
                if i%4==0:assert row[4].data_type=='s'
    finally:result.close()

if __name__=='__main__':
    n=int(sys.argv[2]) if len(sys.argv)>2 else 12
    for i in range(n):
        for auto in (False,True):
            with tempfile.TemporaryDirectory() as tmp:check(Path(tmp),i,auto)
    print('Multi-workbook pass',n,'x 2 modes x 4 sheets x 37 rows')
