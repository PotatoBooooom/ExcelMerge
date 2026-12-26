"""Reproducible dirty-return tests. No user files are read or edited."""
from pathlib import Path
import sys, os, tempfile, random, hashlib, json, traceback
from concurrent.futures import ProcessPoolExecutor
from collections import Counter
base=Path(sys.argv[1]).resolve() if len(sys.argv)>1 else Path(__file__).resolve().parents[1]/'src'
sys.path[:0]=[str(base),str(base/'Lib/site-packages')]
os.environ['OPENPYXL_LXML']='False'
from openpyxl import Workbook,load_workbook
import excel_join,merge_core,smart
from xlsxrw import XlsxError

H=['记录编号','企业名称','业务期间','进度','备注']
A=['001','星光公司','2026-04','旧',None]
B=['002','朝阳公司','2026-04',None,None]
T='明细'
def put(path,pages):
    w=Workbook()
    w.remove(w.active)
    for title,rows in pages.items():
        ws=w.create_sheet(title)
        for r in rows:ws.append(r)
    w.save(str(path));w.close()
def change(path,fn):
    w=load_workbook(str(path))
    fn(w.active)
    w.save(str(path));w.close()
def digest(f):return hashlib.sha256(f.read_bytes()).digest()

def cases():
    return ['同格异值','多人乱序','同格同值','仅一人改动','异列互补','原值全空','只修正普通字段',
          '错表仅编号相同','错表编号全异','同编号不同企业','同编号跨期','身份对调','漏编号','删除编号列',
          '全错混入','分组改列','误带合计','重复表头行','重名列混入','重名列换序','单位不同','表头必填标记',
          '换页重名','同名异表','缺少一页','多页改名','同页复制','额外说明','额外空页','隐藏反馈','受保护页',
          '损坏混入','公式无缓存','反馈为错误值','原公式改常数','保护列','保护区域','保护新增列',
          '跨行合并','横向合并','跨列保护','改动合并区','无标题越界','无标题定位','有意追加','新行互补','新增冲突',
          '重复键单一反馈','一表两答','一表重复相同','联合主键','前导零','超长数字','长文本编号','零值','字面公式',
          '标识含换行','同名不同目录','临时锁文件','分析后改原表','分析后改反馈','孤立误填边界','只填保护外',
          '近似列名','主键顺序丢失','空行夹层','新列间隙','手动放行','空白覆盖','金额当编号','高位主键错位',
          '只有同名人','错页同模板编号','丢失目标页','只剩编号和备注','仅一列无标题','保护新增表头','反馈被调换主键',
          '全组重复且乱序','八人抢同格','首尾冲突','报告追踪','主键带空格','登记号作文本','金额不同跨单位',
          '特殊标点及换行','错页混入','标题空行与备注','复核副本','隐藏行','金额与负号','空白与零冲突',
          '旧公式被反馈改写','编号列被公式改写','超长数字作值','空行在前','全角标点','部分来源丢失主键','新增列冲突',
          '错误前后相邻','不同结果同名副本','新增关键列禁止','有合计时禁追加','日期错期','金额与编号重复','破损旁有错表',
          '姓名录入空格','两个地址只认对应列','冲突附非冲突行','前导零有同名组','隐藏原页','原页受保护',
          '改名页报告','新增行溯源','隔离记录留痕','指定跨表取列','多空反馈不清除','改名与调列组合','重复项旁正常行','全部来源重复提交']

def sample(name,auto,root):
    m=root/'下发.xlsx'
    h,a,b=H[:],A[:],B[:]
    original={T:[h,a,b]}
    one=a[:3]+['完成',None];two=b[:3]+['收到',None]
    alt=a[:3]+['错误',None]
    def tab(*rows):return {T:[h]+list(rows)}
    ret=[tab(one)]
    want={};opts={};mutate=[];target=None
    mode='normal'
    def ok():want['D2']='完成'
    def clash():
        nonlocal mode
        mode='conflict'
    if name=='同格异值':ret+=[tab(alt)];clash()
    elif name=='多人乱序':
        ret=[tab(two,alt),tab(one),tab(one),tab(a)];clash();want['D3']='收到'
    elif name=='同格同值':ret+=[tab(one)];ok()
    elif name=='仅一人改动':ret+=[tab(a,b)];ok()
    elif name=='异列互补':ret+=[tab(a[:4]+['附言'])];ok();want['E2']='附言'
    elif name=='原值全空':a[3]=None;ok()
    elif name=='只修正普通字段':h[3]='负责人';ok()
    elif name=='错表仅编号相同':ret=[{T:[[h[0],'餐费','车费'],['001',200,900],['002',180,300]]}]
    elif name=='错表编号全异':ret=[tab(['XYZ','外来公司','2023-01','污染',None])]
    elif name=='同编号不同企业':one[1]='陌生公司'
    elif name=='同编号跨期':one[2]='2025-04'
    elif name=='身份对调':one[1]=b[1];two[1]=a[1];ret=[tab(one,two)]
    elif name=='漏编号':one[0]=None
    elif name=='删除编号列':ret=[{T:[h[1:],one[1:]]}]
    elif name=='全错混入':ret+=[tab(['001','陌生公司','2025-04','污染',None])];ok()
    elif name=='分组改列':ret=[{T:[['通知'],[],['进度','记录编号','新列','企业名称'],['完成','001','新','星光公司']]}];ok();want.update(F1='新列',F2='新')
    elif name in ('误带合计','重复表头行'):
        ret=[tab(one,h if name=='重复表头行' else ['合计',None,None,777,None])];ok()
    elif name.startswith('重名列'):
        ret=[{T:[h+['进度'],alt+['另一个值']]}]
        if name.endswith('混入'):ret.append(tab(one));ok()
    elif name=='单位不同':
        h[3]='金额（元）';ret=[{T:[h[:3]+['金额（万元）','备注'],one]}];opts['append']=False
    elif name=='表头必填标记':ret=[{T:[h[:3]+['进度 （必填）','备注'],one]}];ok()
    elif name in ('换页重名','同名异表','缺少一页','多页改名'):
        other=['001','晨风公司','2026-05','保持',None]
        original['另页']=[h,other]
        if name=='换页重名':ret=[{T:[h,other[:3]+['污染',None]],'另页':[h,one]}]
        if name=='同名异表':ret=[tab(other[:3]+['污染',None])]
        if name in ('换页重名','同名异表'):mode='no-cross'
        if name=='缺少一页':ok()
        if name=='多页改名':
            original['另页'][1][0]='817';ret=[{'改名':[h,one]}]
            if auto:ok()
    elif name=='同页复制':
        ret=[{T:[h,one],'复印':[h,alt]}]
        if not auto:ok()
    elif name.startswith('额外'):
        ret[0]['附件']=[['填表说明']] if name=='额外说明' else [];ok()
    elif name in ('隐藏反馈','受保护页'):
        ret[0]['附件']=[['说明']]
        if name=='隐藏反馈':mutate=[lambda w:setattr(w,'sheet_state','hidden')]
        else:mutate=[lambda w:setattr(w.protection,'sheet',True)]
    elif name=='损坏混入':ret.insert(0,None);ok()
    elif name in ('公式无缓存','反馈为错误值'):
        one[3]='=1+2' if name=='公式无缓存' else '#REF!'
        one[4]='保留';want['E2']='保留'
    elif name=='原公式改常数':a[3]='=7+1'
    elif name in ('保护列','保护区域','只填保护外'):
        opts['protect']='D' if name=='保护列' else 'D2:D2'
        if name=='只填保护外':ret=[tab(one,two)];want['D3']='收到'
    elif name=='保护新增列':
        ret=[{T:[h+['新列'],one+['禁止']]}];opts['protect']='F';ok()
    elif name in ('跨行合并','横向合并','跨列保护','改动合并区'):
        target=lambda w:w.merge_cells('D2:D3' if name=='跨行合并' else 'D2:E2')
        if name=='横向合并':ok()
        if name=='跨列保护':opts['protect']='E'
        if name=='改动合并区':one[3]=None;one[4]='完成';ok()
    elif name=='无标题越界':h[4]=None;ret=[{T:[h[:4]+['插入',None],one[:4]+[None,'不能串列']]}];ok();opts['append']=False
    elif name=='无标题定位':h[4]=None;b[4]='留';one[4]='备注内容';ok();want['E2']='备注内容'
    elif name in ('有意追加','新行互补','新增冲突'):
        x=['003','清河公司','2026-04','收到',None]
        ret=[tab(one,x)];opts['new']=True;ok()
        if name=='新增冲突':ret.append(tab(b,x[:3]+['冲突',None]));clash()
        else:
            want.update(A4='003',B4='清河公司',C4='2026-04',D4='收到')
            if name=='新行互补':ret.append(tab(b,x[:3]+[None,'补充']));want['E4']='补充'
    elif name=='重复键单一反馈':b[:]=a[:]
    elif name=='一表两答':ret=[tab(one,alt)];mode='ambiguous'
    elif name=='一表重复相同':ret=[tab(one,one)];ok()
    elif name=='联合主键':
        b[0]=a[0];b[1]=a[1];b[2]='2026-05';two[:3]=b[:3];ret=[tab(two,one)];opts['keys']=[0,2];ok();want['D3']='收到'
    elif name=='前导零':one[0]=1
    elif name=='超长数字':a[0]=one[0]=123456789012345678
    elif name=='长文本编号':a[0]=one[0]='01234567890123456789';ok()
    elif name=='零值':one[3]=0;want['D2']=0
    elif name=='字面公式':
        one[3]='=1+2';want['D2']=one[3]
        mutate=[lambda w:setattr(w['D2'],'data_type','s')]
    elif name=='标识含换行':one[0]='\n001 ';ok()
    elif name=='同名不同目录':ret+=[tab(alt)];clash()
    elif name=='临时锁文件':ret+=[tab(alt)];ok()
    elif name.startswith('分析后'):mode='stale'
    elif name=='孤立误填边界':ok() # With no assignments, a single valid edit carries no evidence of authorship.
    elif name=='近似列名':
        ret=[{T:[h+['进度（选填）'],one+['污染']]}];opts['append']=False;mode='ambiguous'
    elif name=='主键顺序丢失':one[0]='002'
    elif name=='空行夹层':ret=[tab([],one,[],two)];ok();want['D3']='收到'
    elif name=='新列间隙':
        ret=[{T:[h+['说明A','说明B'],one+[None,'新']]}];ok()
        mode='new-gap'
    elif name=='手动放行':ret+=[tab(alt)];clash();opts['allow']=not auto
    elif name=='空白覆盖':one[3]='   ';one[4]='有效';want['E2']='有效'
    elif name=='金额当编号':h[0]='金额';one[1]=None;one[2]=None;opts['manual_amount']=True
    elif name=='高位主键错位':one[0]='00I'
    elif name=='只有同名人':ret=[{T:[['企业名称','备注'],[a[1],'错填']]}]
    elif name=='错页同模板编号':
        original['乙页']=[h,['001','朝阳公司','2026-06',None,None]]
        ret=[{'未知页':[h,one]}]
    elif name=='丢失目标页':ret=[{'封面':[['说明']], '附件':[['图片']]}]
    elif name=='只剩编号和备注':ret=[{T:[[h[0],h[4]],['002','单独返回']]}];want['E3']='单独返回'
    elif name=='仅一列无标题':
        h[4]=None;one[4]='未命名';b[4]='测试';opts['untitled']=False;ok()
    elif name=='保护新增表头':opts['protect']='F1:F1';ret=[{T:[h+['附加'],one+['错填']]}];ok()
    elif name=='反馈被调换主键':one[0]=b[0];two[0]=a[0];ret=[tab(two,one)]
    elif name=='全组重复且乱序':
        b[:]=a[:];two[:]=one[:];two[3]='另一条';ret=[tab(two,one)];mode='ambiguous'
    elif name=='八人抢同格':ret=[tab(a[:3]+['答%d'%(i%3),None]) for i in range(8)];clash()
    elif name=='首尾冲突':
        ret=[tab(one),tab(alt),tab(a[:4]+['补充'])];clash();want['E2']='补充'
    elif name=='报告追踪':ret=[tab(one),tab(alt)];clash()
    elif name=='主键带空格':one[0]='  001\u3000';ok()
    elif name=='登记号作文本':a[0]=123;one[0]='123';ok()
    elif name=='金额不同跨单位':h[3]='金额(元)';ret=[{T:[h[:3]+['金额(千元)','备注'],one]}];want.update(F1='金额(千元)',F2='完成')
    elif name=='特殊标点及换行':one[3]='甲 & 乙 <核对>\n“已收”';ok();want['D2']=one[3]
    elif name=='错页混入':
        ret=[{T:[h,one],'陌生':[h,['001','其他公司','2026-04','污染',None]]}];ok()
    elif name=='标题空行与备注':
        ret=[{T:[['项目填写通知'],['请填写后交回'],[],h,one]}];ok()
    elif name=='复核副本':
        ret=[tab(a,b),tab(one)];ok()
    elif name=='隐藏行':mutate=[lambda w:setattr(w.row_dimensions[2],'hidden',True)];ok()
    elif name=='金额与负号':one[3]=-768.21;want['D2']=one[3]
    elif name=='空白与零冲突':one[3]=0;alt[3]=None;ret=[tab(one),tab(alt)];want['D2']=0
    elif name=='旧公式被反馈改写':a[3]='=1+1';one[3]='=9+9';one[4]='已核验';want['E2']='已核验'
    elif name=='编号列被公式改写':one[0]='="001"'
    elif name=='超长数字作值':one[3]=123456789012345678;one[4]='确认';want['E2']='确认'
    elif name=='空行在前':
        ret=[{T:[[],[],h,one]}];ok()
    elif name=='全角标点':h[3]='进度：';ret=[{T:[H,one]}];ok()
    elif name=='部分来源丢失主键':ret.append({T:[h[1:],alt[1:]]});ok()
    elif name=='新增列冲突':
        ret=[{T:[h+['新'],one+['A']]},{T:[h+['新'],one+['B']]}];clash();ok()
    elif name=='错误前后相邻':
        ret=[tab(['001','朝阳公司','2026-04','出错',None],two)];want['D3']='收到'
    elif name=='不同结果同名副本':
        ret=[tab(alt),tab(one)];clash()
    elif name=='新增关键列禁止':ret=[{T:[h+['新增编号'],one+['X']]}];ok();opts['append']=False
    elif name=='有合计时禁追加':
        original[T].append(['合计',None,None,100,None])
        ret=[tab(one,['003','三公司','2026-05','污染',None])];ok();opts['new']=True
    elif name=='日期错期':
        h[2]='业务日期';a[2]='2026-04-01';one[2]='2026-04-02'
    elif name=='金额与编号重复':
        h[2]='订单金额';a[2]=1200;b[:]=a[:];b[2]=1250;one[:3]=b[:3];opts['keys']=[0,2];want['D3']='完成'
    elif name=='破损旁有错表':
        ret=[None,tab(one),{T:[[h[0],'其他列'],['001',200]]}];ok()
    elif name=='姓名录入空格':
        one[1]='星光公司  ';ok()
    elif name=='两个地址只认对应列':
        h[3:]=['地址（甲）','地址（乙）']
        ret=[{T:[h[:3]+h[3:][::-1],a[:3]+['乙值','甲值']]}]
        want.update(D2='甲值',E2='乙值')
    elif name=='冲突附非冲突行':
        ret=[tab(one,two),tab(alt)];clash();want['D3']='收到'
    elif name=='前导零有同名组':
        a[0]='0001';b[0]='1';one[0]='0001';two[0]=1;ret=[tab(two,one)];ok();want['D3']='收到'
    elif name=='隐藏原页':original['正常']=[['说明']];target=lambda w:setattr(w,'sheet_state','hidden')
    elif name=='原页受保护':target=lambda w:setattr(w.protection,'sheet',True)
    elif name=='改名页报告':ret=[{'回传版':[h,one]}];ok()
    elif name=='新增行溯源':
        x=['003','清河公司','2026-04','收到',None]
        y=x[:3]+[None,'另一人补填']
        ret=[tab(one,x),{'补交':[h,b,y]}];opts['new']=True;ok()
        want.update(A4='003',B4='清河公司',C4='2026-04',D4='收到',E4='另一人补填')
    elif name=='隔离记录留痕':
        one[1]='其他公司';ret=[tab(one,two)];want['D3']='收到'
    elif name=='指定跨表取列':
        ret=[{T:[[h[0],'联系方式','其他'],['001','123','忽略']]}]
        if not auto:opts['pick']=['联系方式'];want.update(F1='联系方式',F2='123')
    elif name=='多空反馈不清除':
        ret=[tab(a[:3]+[' ',None]),tab(a[:3]+[None,None]),tab(a[:3]+['\u3000',None])]
    elif name=='改名与调列组合':
        ret=[{'提交版':[['备注','进度','记录编号','企业名称'],['测试','完成','001',a[1]]]}];ok();want['E2']='测试'
    elif name=='重复项旁正常行':
        original[T].append(a[:]);ret=[tab(one,two)];want['D3']='收到'
    elif name=='全部来源重复提交':ret=[tab(one,two)]*5;ok();want['D3']='收到'
    else:raise AssertionError(name)
    put(m,original)
    if target:change(m,target)
    inputs=[]
    for i,group in enumerate(ret):
        path=root/str(i)/('~$反馈.xlsx' if i and name=='临时锁文件' else '反馈.xlsx')
        path.parent.mkdir()
        if group is None:path.write_bytes(b'broken')
        else:put(path,group)
        if i<len(mutate):change(path,mutate[i])
        inputs.append(path)
    return m,inputs,want,opts,mode

def randomized(seed,auto,root):
    rng=random.Random(2137000+seed)
    m=root/'下发.xlsx'
    size=12+seed%25
    data=[[str(7000+j),'单位%d'%j,'2026-05','旧',None] for j in range(size)]
    put(m,{T:[H]+data})
    items=[];want={};opts={};mode='normal'
    kind=seed%8
    if kind==1:opts['protect']='E'
    for k in range(2+(kind==4)):
        rows=[['提示']]*(seed%3)
        fields=H[:]
        if kind in (0,3,7):fields.insert(2,'跟进人')
        if kind==2:fields.remove('备注')
        rng.shuffle(fields)
        rows.append(fields)
        indices=list(range(size));rng.shuffle(indices)
        for j in indices:
            if k!=j%2 and (kind not in (4,5) or j!=0):continue
            v=dict(zip(H,data[j]))
            v['进度']='确认%d'%j;v['备注']='回复%d'%j
            if kind==4 and j==0:
                v['进度']='候选%d'%k;mode='conflict'
            elif kind==5 and j==0:v['进度']='确认0'
            if kind==6 and j%4==0:
                v['企业名称']='错误%d'%j
            else:
                if kind!=4 or j!=0:want['D%d'%(j+2)]=v['进度']
                if kind not in (1,2):want['E%d'%(j+2)]=v['备注']
                if '跟进人' in fields:
                    v['跟进人']='经办%d'%j;want['F1']='跟进人';want['F%d'%(j+2)]=v['跟进人']
            if rng.randrange(6)==0:rows.append([])
            rows.append([v[c] for c in fields])
        f=root/('组%d'%k)/'返回'/('反馈.et' if kind==3 else '反馈.xlsx')
        f.parent.mkdir(parents=True)
        put(f,{T if seed%3==0 else '改名'+str(k):rows})
        items.append(f)
    if kind==7:
        f=root/'错表.xlsx';put(f,{T:[H,['7000','完全不同','2025-11','错误',None]]});items.append(f)
    rng.shuffle(items)
    return m,items,want,opts,mode

def grid(w):
    return {(s.title,c.coordinate):c.value for s in w.worksheets for c in s._cells.values() if c.value is not None}
def verify(name,auto,root):
    m,items,want,opt,mode=(sample if isinstance(name,str) else randomized)(name,auto,root)
    state={p:digest(p) for p in [m]+items}
    original=load_workbook(str(m));before=grid(original)
    sheets=original.sheetnames
    merges={s.title:set(map(str,s.merged_cells.ranges)) for s in original};original.close()
    def test():
        out=root/'out'
        protection=opt.get('protect','')
        new=opt.get('new',False)
        append=opt.get('append',True)
        if auto:
            cfg={'rect' if ':' in protection else 'cols':protection}
            dest,stats,plan,_=excel_join.analyze(m,items,out,zones={T:cfg},new_rows=new,append=append,untitled=opt.get('untitled',True))
            if mode=='conflict':
                assert stats['冲突格']==1,stats
                rep=load_workbook(str(dest/'匹配核查报告.xlsx'))
                cells=list(rep['冲突清单'].values)[1:]
                assert len(cells)>=2 and len({r[0] for r in cells})>=2
                rep.close()
            if name in ('改名页报告','新增行溯源','隔离记录留痕'):
                r=load_workbook(str(dest/'匹配核查报告.xlsx'))
                details=list(r['写入明细'].values)[1:]
                if name=='改名页报告':assert any(row[1]=='回传版' and row[2]=='D2' and row[4]=='D2' for row in details)
                if name=='新增行溯源':assert any(row[1]=='补交' and row[2]=='E3' and row[4]=='E4' for row in details)
                if name=='隔离记录留痕':assert len(list(r['未处理'].values))>=2
                r.close()
            def save():
                smart.generate(plan,dest)
                return dest/'汇总主表'/m.name
        else:
            kw={'protect_cols':[ord(protection)-65]} if len(protection)==1 else {'protect_rects':[(1,3,1,3)]} if protection else {}
            if new:kw['append_new_keys']=True
            if protection=='F1:F1':kw['protect_rects']=[(0,5,0,5)]
            if 'pick' in opt:kw['pick_cols']=opt['pick']
            if 'untitled' in opt:kw['fill_untitled']=opt['untitled']
            a=merge_core.analyze(str(m),list(map(str,items)),base_sheet=T,sheets=sheets,
                key_cols=opt.get('keys',[0]),mark_font=True,append_cols=append,
                conflict_policy='allow' if opt.get('allow') else 'block',**kw)
            def save():return merge_core.commit(a,out_dir=str(out))
            if opt.get('manual_amount'):want['D2']='完成' # explicitly chosen manual key
            if mode=='conflict':
                assert a.hard_conflicts,'missing conflict'
                if name=='报告追踪':assert a.hard_conflicts[0].a[0]!=a.hard_conflicts[0].b[0]
                if opt.get('allow'):want['D2']='完成'
            if not a.ok:
                assert mode in ('conflict','ambiguous'),str(a.hard_conflicts[0])
                try:save()
                except XlsxError:
                    assert not out.exists() or not list(out.glob('*.xlsx'))
                    return 0
                raise AssertionError('conflict written')
            assert mode!='conflict' or opt.get('allow')
        if mode=='stale':
            change(m if name.endswith('原表') else items[0],lambda w:w.__setitem__('B2','事后改名'))
            try:save()
            except (XlsxError,ValueError) as e:
                assert '变化' in str(e) or '变更' in str(e),str(e)
                return 0
            raise AssertionError('stale output')
        w=load_workbook(str(save()))
        try:
            assert all(title in w.sheetnames for title in sheets)
            for s in sheets:assert set(map(str,w[s].merged_cells.ranges))==merges[s]
            if mode=='new-gap':
                headers=[c.value for c in w[T][1]]
                assert '说明B' in headers and w[T].cell(2,headers.index('说明B')+1).value=='新'
                for c in w[T][1][5:]:want[c.coordinate]=c.value
                want[w[T].cell(2,headers.index('说明B')+1).coordinate]='新'
            if not auto:
                rows=list(w['合并报告'].values)[1:]
                if name=='改名页报告':assert any(row[8]=='回传版' and row[9]=='D2' for row in rows)
                if name=='新增行溯源':assert any(row[8]=='补交' and row[9]=='E3' and row[6]=='另一人补填' for row in rows)
                if name=='隔离记录留痕':assert any('疑似错行' in str(row[-1]) for row in rows)
                if name=='手动放行':assert any('错误' in str(row[-1]) for row in rows)
            if name=='字面公式':assert w[T]['D2'].data_type=='s'
            expect=dict(before)
            expect.update({(T,k):v for k,v in want.items() if v is not None})
            actual={k:v for k,v in grid(w).items() if k[0] in sheets}
            if mode=='no-cross':
                for k,v in [((T,'D2'),'完成'),(('另页','D2'),'污染')]:
                    if actual.get(k)==v:expect[k]=v
            if mode=='ambiguous' and name=='近似列名' and actual.get((T,'D2'))=='完成':expect[T,'D2']='完成'
            diff=[(k,expect.get(k),actual.get(k)) for k in sorted(set(actual)|set(expect)) if expect.get(k)!=actual.get(k)]
            assert not diff,diff[:3]
            return len(expect)
        finally:w.close()
    try:return test()
    finally:
        if mode!='stale':assert all(digest(p)==v for p,v in state.items()),'input changed'
def run(name):
    results=[]
    for auto in [True,False]:
        with tempfile.TemporaryDirectory() as tmp:
            os.environ['EMS_STATE_DIR']=str(Path(tmp)/'state')
            try:results.append([verify(name,auto,Path(tmp)),''])
            except Exception as exc:
                frame=traceback.extract_tb(exc.__traceback__)[-1]
                results.append([0,'%s %s:%d %s'%(type(exc).__name__,Path(frame.filename).name,frame.lineno,str(exc).replace(tmp,'...')[:160])])
    return name,results
def main():
    count=int(sys.argv[2]) if len(sys.argv)>2 else 240
    workers=int(sys.argv[3]) if len(sys.argv)>3 else 4
    tasks=cases()+list(range(count))
    errors=[];counts=[0,0]
    with ProcessPoolExecutor(max_workers=workers) as pool:
        for name,results in pool.map(run,tasks,chunksize=4):
            for i,(cells,err) in enumerate(results):
                counts[i]+=cells
                if err:errors.append((['auto','manual'][i],name,err))
    seen=Counter()
    for x,name,err in errors:
        key=(x,name%8 if isinstance(name,int) else name)
        if not seen[key]:print(x,name,err)
        seen[key]+=1
    print('fixed=%d randomized=%d each. failures=%d %s, nonempty cells verified=%s'%(len(cases()),count,len(errors),dict(Counter(i[0] for i in errors)),counts),flush=True)
    if len(sys.argv)>4:Path(sys.argv[4]).write_text(json.dumps(errors,ensure_ascii=False),encoding='utf8')
    if errors:sys.exit(1)
if __name__=='__main__':main()
