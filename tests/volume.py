"""End-to-end volume test with a known value for each output coordinate."""
import os, sys, random, tempfile, hashlib
from pathlib import Path
base=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else Path(__file__).resolve().parents[1]/'src'
sys.path[:0]=[str(base),str(base/'Lib/site-packages')]
os.environ['OPENPYXL_LXML']='False'
from openpyxl import Workbook,load_workbook
import excel_join,merge_core,smart

def write(p,rows):
    p.parent.mkdir(parents=True,exist_ok=True)
    w=Workbook(write_only=True)
    ws=w.create_sheet('明细')
    for row in rows:ws.append(row)
    w.save(str(p));w.close()

def run(d,size=5000):
    os.environ['EMS_STATE_DIR']=str(d/'state')
    m=d/'原始.xlsx'
    fields=['记录编号','企业名称','业务期间','进度','备注','锁定']
    def master(i):return ['P%07d'%i,'企业%d'%(i//3),'2026-05','未登记',None,'保留']
    write(m,[fields]+[master(i) for i in range(size)])
    files=[];rng=random.Random(75111)
    for k in range(16):
        order=list(range(k,size,16));rng.shuffle(order)
        cols=list(range(7));rng.shuffle(cols)
        def reorder(row):return [row[i] for i in cols]
        rows=[reorder(fields+['反馈人'])]
        for i in order:
            row=master(i)[:3]+['状态%d'%i,'备注%d'%i,'误填','组%d'%k]
            rows.append(reorder(row))
        f=d/str(k)/'返回'/'进度.xlsx'
        write(f,rows);files.append(f)
    # Nonmatching sheet with two valid IDs but no other shared field.
    wrong=d/'别的任务.xlsx'
    write(wrong,[['记录编号','成本'],['P0000001',1000],['P0000002',2000]])
    files.append(wrong)
    spoiler=d/'误操作.xlsx'
    conflicts=set(range(0,size,101))
    write(spoiler,[fields]+[master(i)[:3]+['错误值',None,None] for i in sorted(conflicts)])
    def fingerprint(p):return hashlib.sha256(p.read_bytes()).digest()
    signatures={p:fingerprint(p) for p in [m,spoiler]+files}
    def verify(p,bad):
        w=load_workbook(str(p),read_only=True)
        sheet=w['明细']
        rows=iter(sheet.values)
        assert list(next(rows))==fields+['反馈人']
        n=0
        for i,row in enumerate(rows):
            exp=master(i)[:3]+['未登记' if i in bad else '状态%d'%i,'备注%d'%i,'保留','组%d'%(i%16)]
            assert list(row)==exp,(i,row,exp)
            n+=1
        assert n==size
        w.close()
    folder,stats,plan,_=excel_join.analyze(m,[spoiler]+files,d/'auto',zones={'明细':{'cols':'F'}})
    assert stats['冲突格']==len(conflicts),stats
    smart.generate(plan,folder)
    verify(folder/'汇总主表'/m.name,conflicts)
    print('AUTO OK',size,len(conflicts),flush=True)
    def manual(paths):return merge_core.analyze(str(m),list(map(str,paths)),key_cols=[0],protect_cols=[5])
    analysis=manual(files+[spoiler])
    assert not analysis.ok and {c.row-1 for c in analysis.hard_conflicts}==conflicts
    try:merge_core.commit(analysis,out_dir=str(d/'block'))
    except merge_core.XlsxError:pass
    else:raise AssertionError('blocked output created')
    del analysis
    analysis=manual(files[::-1])
    assert analysis.ok
    verify(merge_core.commit(analysis,out_dir=str(d/'manual')),set())
    assert all(fingerprint(p)==h for p,h in signatures.items())
    print('MANUAL blocked then clean OK',size,len(conflicts),flush=True)
if __name__=='__main__':
    with tempfile.TemporaryDirectory() as tmp:run(Path(tmp),int(sys.argv[2]) if len(sys.argv)>2 else 5000)
