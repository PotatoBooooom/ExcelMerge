
"""Seeded cross-check for both merge modes. Uses synthetic data only."""
import gc, os, sys, hashlib, tempfile, json, math
from pathlib import Path
base=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else Path(__file__).resolve().parents[1]/'src'
sys.path[:0]=[str(base),str(base/'Lib'/'site-packages')]
os.environ['OPENPYXL_LXML']='False'
os.environ['PYTHONDONTWRITEBYTECODE']='1'
from openpyxl import Workbook,load_workbook
import excel_join,smart,merge_core

H=['记录编号','企业名称','业务期间','处理结果','反馈备注','锁定']
S='明细'
def check(ok,info):
    if not ok:raise AssertionError(info)
def sha(p):
    return hashlib.sha256(p.read_bytes()).digest()
def make(seed):
    state=seed
    def rnd():
        nonlocal state
        state=(1664525*state+1013904223)&0xffffffff
        return state
    def shuffled(n):
        a=list(range(n))
        for j in range(n-1,0,-1):
            i=rnd()%(j+1)
            a[j],a[i]=a[i],a[j]
        return a
    count=24+rnd()%57
    actors=4+rnd()%5
    src=[['ID'+str(10000+i),'示例%d公司'%(1000+i),'2026-0%d'%(1+i%9),None,None,'保留%d'%i] for i in range(count)]
    files=[]
    for k in range(actors):
        order=shuffled(count)
        cols=shuffled(6)
        grid=[]
        for i in order:
            a=src[i][:]
            if i%actors==k:
                a[3]='完成%d'%i if i%3 else 0
                a[4]='备注%d'%i
            if k in (1,2) and i%actors==0:a[3]='误选%d'%k
            if k==actors-1 and i%actors==0:a[4]='备注%d'%i
            a[5]='越界%d'%k
            grid.append([a[c] for c in cols])
        files.append((cols,grid))
    gold=[a[:3]+[None if i%actors==0 else ('完成%d'%i if i%3 else 0),'备注%d'%i,a[5]] for i,a in enumerate(src)]
    conflicts=set(i+2 for i in range(0,count,actors))
    return src,files,gold,conflicts
def write(p,title,cols,grid,extra=False):
    p.parent.mkdir(parents=True,exist_ok=True)
    book=Workbook()
    tab=book.active
    tab.title=title
    tab.append([H[c] for c in cols])
    for row in grid:tab.append(row)
    if extra:
        note=book.create_sheet('说明')
        note['A1']='必须保留'
        note['A2']='=1+2'
        note.sheet_state='hidden'
    book.save(str(p))
    book.close()
def verify(p,gold,mode,seed):
    book=load_workbook(str(p),data_only=False)
    try:
        check(book.sheetnames==[S,'说明']+(['合并报告'] if mode=='manual' else []),(mode,seed,book.sheetnames))
        check(book['说明']['A2'].value=='=1+2' and book['说明'].sheet_state=='hidden',(mode,seed,'hidden'))
        tab=book[S]
        check(tab.max_row==len(gold)+1 and tab.max_column==len(H),(mode,seed,'extent',tab.dimensions))
        for j,row in enumerate([H]+gold,1):
            for c,v in enumerate(row,1):
                cell=tab.cell(j,c)
                check(cell.value==v and type(cell.value)==type(v),(mode,seed,cell.coordinate,repr(cell.value),repr(v)))
    finally:book.close()
def run(root,seed):
    os.environ['EMS_STATE_DIR']=str(root/'state')
    src,files,gold,conflicts=make(seed)
    m=root/'原表.xlsx'
    write(m,S,list(range(6)),src,True)
    original=sha(m)
    paths=[]
    for k,(cols,grid) in enumerate(files):
        p=root/('小组 %02d'%k)/'第二轮'/'反馈.xlsx'
        write(p,'改名%d'%k if k%2 else S,cols,grid)
        paths.append(p)
    old={p:sha(p) for p in paths}
    bad=root/'空文件.xlsx'
    bad.write_bytes(b'')
    wrong=root/'其他项目.xlsx'
    write(wrong,S,list(range(6)),[['ZZ'+str(i),'另一%d公司'%i,'2024-08','不应写入','其他数据','锁定'] for i in range(len(src))])
    zone={S:{'cols':'F'}}
    for k,order in enumerate((paths,paths[::-1])):
        out=root/('自动%d'%k)
        out.mkdir()
        folder,stats,plan,_=excel_join.analyze(m,order+[wrong,bad],out,zones=zone)
        check(int(stats['冲突格'])==len(conflicts),(seed,k,stats))
        smart.generate(plan,folder)
        folder=Path(folder)
        verify(folder/'汇总主表'/m.name,gold,'auto',seed)
        book=load_workbook(str(folder/'匹配核查报告.xlsx'),read_only=True,data_only=True)
        try:
            entries=list(book['冲突清单'].iter_rows(min_row=2,values_only=True))
            cells={str(x[4]) for x in entries if x[4] is not None}
            check(cells=={'D%d'%r for r in conflicts},(seed,'report',cells))
        finally:book.close()
    # The manual workflow selects a sheet explicitly.
    for p,digest in old.items():check(sha(p)==digest,(seed,p.name,'input changed'))
    manual=[]
    for k,(cols,grid) in enumerate(files):
        p=root/'手工'/str(k)/'反馈.xlsx'
        write(p,S,cols,grid)
        manual.append(str(p))
    def scan(names):
        return merge_core.analyze(str(m),names,base_sheet=S,key_cols=[0],protect_cols=[5])
    for order in (manual,manual[::-1]):
        a=scan(order)
        check(not a.ok and {c.row+1 for c in a.hard_conflicts}==conflicts,(seed,'manual conflict coordinates'))
    # Remove exactly the mistaken entries and recheck every output cell.
    clean=[r[:] for r in gold]
    for r in conflicts:
        i=r-2
        clean[i][3]='完成%d'%i if i%3 else 0
    for k in (1,2):
        cols,grid=files[k]
        for row in grid:
            if row[cols.index(3)]=='误选%d'%k:row[cols.index(3)]=None
        write(Path(manual[k]),S,cols,grid)
    a=scan(manual)
    check(a.ok,(seed,'manual corrected'))
    out=root/'已修正'
    out.mkdir()
    dest=merge_core.commit(a,out_dir=str(out))
    verify(dest,clean,'manual',seed)
    check(sha(m)==original,(seed,'master changed'))
    return len(paths),len(src)*len(paths),len(conflicts)
if __name__=='__main__':
    totals=[0,0,0]
    n=int(sys.argv[2]) if len(sys.argv)>2 else 64
    for seed in range(1,n+1):
        with tempfile.TemporaryDirectory() as tmp:
            result=run(Path(tmp),seed)
            totals=[a+b for a,b in zip(totals,result)]
            gc.collect()
        if seed%8==0:print('seeds',seed,totals,flush=True)
    if n==64:check(totals==[381,20069,623],totals)
    print(json.dumps(dict(seeds=n,files=totals[0],rows=totals[1],conflicts=totals[2])))
