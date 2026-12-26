"""Offline regression tests for a staged application or the source tree."""
from pathlib import Path
import sys, os, tempfile, shutil, random, zipfile, hashlib, json
base=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else Path(__file__).resolve().parents[1]/'src'
sys.path[:0]=[str(base),str(base/'Lib/site-packages')]
os.environ['OPENPYXL_LXML']='False'
from openpyxl import Workbook,load_workbook
import excel_join,smart,merge_core,merge_web,process21,gather,append_core,split_core,collection22,help_text

def create(f,rows,sheet='明细',notes=False):
    f.parent.mkdir(parents=True,exist_ok=True)
    w=Workbook()
    w.active.title=sheet
    for row in rows:w.active.append(row)
    if notes:w.create_sheet('说明')['A1']='原文'
    w.save(str(f));w.close()

def read(f):
    w=load_workbook(str(f))
    try:return list(w.active.values)
    finally:w.close()

def digest(f):return hashlib.sha256(f.read_bytes()).hexdigest()

def test(tmp):
    os.environ['EMS_STATE_DIR']=str(tmp/'config')
    data=base/'samples'
    if not data.is_dir():data=base.parent/'试用样表'
    initial={p:digest(p) for p in data.glob('*.xlsx')}
    assert len(initial)==7 and len(help_text.sections())==15
    a=data/'A_下发.xlsx'
    b=data/'B_反馈.xlsx'
    folder,stats,plan,_=excel_join.analyze(a,[b],tmp/'demo')
    smart.generate(plan,folder)
    demo=load_workbook(str(folder/'汇总主表'/a.name))
    try:
        w=demo.active
        assert w['C2'].value=='已完成' and w['C2'].font.color.rgb=='FFFF0000'
        assert w['C3'].value=='进行中' and w['E2'].value=='甲组' and w['E1'].value=='联系人'
        assert '说明' in demo.sheetnames
    finally:demo.close()
    print('Demo OK',flush=True)
    H=['记录编号','项目名称','进度','备注']
    m=tmp/'下发'/'工作计划.xlsx'
    f=tmp/'反馈'/'一组'/m.name
    create(m,[H,['P001','甲项目','待核实',None],['P002','乙项目',None,None]])
    create(f,[H,['P002','乙项目','进行中',None],['P001','甲项目','完成','备注 A']])
    files={e:digest(e) for e in (m,f)}
    manual=merge_core.analyze(str(m),[str(f)],base_sheet='明细',key_cols=[0],mark_font=True)
    dest=merge_core.commit(manual,out_dir=str(tmp/'manual'))
    assert read(dest)[1][2]=='完成'
    print('Manual OK',flush=True)
    refs,items=gather.scan(m.parent,[f.parent.parent])
    assert len(items)==1 and items[0].status=='可归集',items
    copy,totals=gather.collect(refs,items,tmp/'copies')
    assert [digest(x) for x in copy.rglob('*.xlsx')]==[digest(f)]
    print('Collection OK',flush=True)
    shadow=m.parent/'仅原件.xlsx'
    shutil.copyfile(m,shadow)
    folder,stats,plan=smart.analyze(m.parent,items,tmp/'bulk')
    smart.generate(plan,folder)
    assert read(folder/'汇总主表'/m.name)[2][2]=='进行中'
    assert digest(folder/'汇总主表'/shadow.name)==digest(shadow)
    summary=collection22.scan(m.parent,f.parent.parent)
    for key in ('','记录编号'):
        target,ok,bad,clash=collection22.export(summary,tmp/('模板'+key),key)
        assert ok and not bad and not clash,(ok,bad,clash)
    print('Bulk, template OK',flush=True)
    result=split_core.do_split(str(m),by_col='项目名称',out_dir=str(tmp/'拆分'))
    assert result['count']==2
    result=append_core.do_append(str(m),[str(f)],base_sheet='明细',out_dir=str(tmp/'追加'))
    assert len(read(result['out_path']))==5
    for i in range(5):
        out=tmp/('处理'+str(i))
        process21.job([str(m),str(f)] if i==0 else [str(m)],i,out,key='A',keyb='A')
        assert any(x.suffix in ('.xlsx','.csv') for x in out.rglob('*')),i
    print('Split, append and 5 data tasks OK',flush=True)
    title=tmp/'浏览器.xlsx'
    create(title,[['测试标题'],H,['100','甲','进行中','在途']])
    desc=merge_web.api_inspect([('base',title.name,title.read_bytes())],{'auto_header':'1'})
    assert desc.get('ok') and desc.get('header_row')==2,desc
    assert read(m)[1][2]=='待核实' and all(digest(e)==v for e,v in {**files,**initial}.items())
    print('Browser header OK',flush=True)
    # A conflict must not overwrite the existing value.
    g=tmp/'另一组.xlsx'
    create(g,[H,['P001','甲项目','未完成',None]])
    folder,stats,plan,_=excel_join.analyze(m,[f,g],tmp/'冲突')
    smart.generate(plan,folder)
    assert read(folder/'汇总主表'/m.name)[1][2]=='待核实',stats
    folder,stats,plan,_=excel_join.analyze(m,[f],tmp/'只填空',overwrite=False)
    smart.generate(plan,folder)
    assert read(folder/'汇总主表'/m.name)[1][2]=='待核实'
    assert read(folder/'汇总主表'/m.name)[2][2]=='进行中'
    print('Conflicts and fill-only OK',flush=True)
    rng=random.Random(712)
    for t in range(12):
        root=tmp/('乱序'+str(t))
        master=root/'主表.xlsx';feedback=root/'两层'/'返回'/('表.et' if t%2 else '表.xlsx')
        rows=[['P%03d'%j,'任务%d'%j,'待处理',None,'=1+2'] for j in range(1,46)]
        create(master,[H+['合计']]+rows,notes=True)
        columns=['记录编号','联系人','项目名称','进度','备注','合计']
        rng.shuffle(columns)
        src=[columns]
        order=list(range(1,46));rng.shuffle(order)
        for j in order:
            v=dict(zip(['记录编号','联系人','项目名称','进度','备注','合计'],['P%03d'%j,'组%d'%j,'任务%d'%j,'反馈%d'%j,None,'=3+4']))
            src.append([v[c] for c in columns])
        create(feedback,src,'反馈明细' if t%3 else '明细')
        shutil.copyfile(master,root/'主表副本.xlsx')
        folder,stats,plan,_=excel_join.analyze(master,[root],tmp/'output')
        smart.generate(plan,folder)
        w=load_workbook(str(folder/'汇总主表'/master.name))
        assert w['说明']['A1'].value=='原文'
        assert w.active['F1'].value=='联系人',(t,stats)
        for j,row in enumerate(list(w.active.values)[1:],1):
            assert row==('P%03d'%j,'任务%d'%j,'反馈%d'%j,None,'=1+2','组%d'%j),(t,j,row)
        w.close()
    print('12 x 45 randomized rows, reordered columns, ET, missing sheet, renamed sheet and formulas OK',flush=True)
    check=tmp/'交叉检查'
    m=check/'下发'/'任务.xlsx'
    f=check/'反馈'/'甲'/m.name
    g=check/'反馈'/'乙'/m.name
    other=check/'反馈'/'丙'/m.name
    h=['记录编号','企业名称','业务期间','进度','备注']
    a=['P1','甲公司','2026-04','待核实',None]
    b=['P2','乙公司','2026-04',None,None]
    create(m,[h,a,b])
    create(f,[h,a[:3]+['完成','补充'],b[:3]+['进行中',None]])
    create(g,[h,a[:3]+['误选',None],['P2','别人公司','2026-04','不应写入',None]])
    create(other,[[h[0],'其他业务'],['P1','不应写入']])
    _,items=gather.scan(m.parent,[f.parent.parent])
    assert len(items)==3
    for skip in (False, True):
        exclusion={(str(g),'明细',2)} if skip else set()
        folder,stats,plan=smart.analyze(m.parent,items,check/'结果',excluded=exclusion)
        assert stats['冲突格']==(0 if skip else 1),stats
        smart.generate(plan,folder)
        out=read(folder/'汇总主表'/m.name)
        assert out[1]==tuple(a[:3]+['完成' if skip else '待核实','补充']),out
        assert out[2]==tuple(b[:3]+['进行中',None]),out
    print('Batch mixed returns, conflicting answer, row exclusion and independent cells OK',flush=True)
    print('REGRESSION PASS',flush=True)
if __name__=='__main__':
    with tempfile.TemporaryDirectory() as p:test(Path(p))
