"""Conservative sheet-by-sheet matching. Python 3.7+."""
import re, tempfile, itertools, os, time
from pathlib import Path
from collections import Counter,defaultdict
import gather, xlsxrw, rules26
from openpyxl import load_workbook,Workbook
from openpyxl.utils import get_column_letter as col
from openpyxl.styles import Font, PatternFill

# Ordered header hints. Validate candidate values against both sheets before writing.
fields=['车架号码|车架号|车辆识别代号|流水号|记录编号|业务编号|发票号码|唯一标识',
        '主体识别号|统一社会信用代码|社会信用代码|税号|纳税人(?:识别[号码]|编码|ID)|证件号码|登记序号|企业编号',
        '任务编号|项目编号|指标编号|任务ID|合同编号|单据编号|订单号|编号$|代码$|(?:^|[^A-Z])ID$',
        '所属期|期间|年度|月份|业务日期|开票日期|账期|属期',
        '企业名称|纳税人名称|单位名称|公司名称|企业全称|纳税人全称|^名称$|^企业$|^姓名$',
        '税种|税目|事项名称|项目名称|任务名称|问题名称|品目|类别名称|产品名称']
from functools import lru_cache
@lru_cache(maxsize=4096)
def rank(s):
    return next((i for i,p in enumerate(fields) if re.search(p,s)),99)
@lru_cache(maxsize=4096)
def edit(s):
    if rank(s)<99:return False
    return re.search('核查|反馈|备注|说明|意见|是否|填报|整改|结论|处置|处理结果|处理情况|回复|原因|调查情况|核实|结果|补交|补缴|确认情况',s)
def norm(v):return re.sub(r'\s+','',str(v or '')).upper()
def typed(c):
    v=c.value
    if v is None or v=='':return None
    return (c.data_type,v if isinstance(v,(int,float,str)) else str(v))
def grid(ws):
    return {rc:typed(c) for rc,c in ws._cells.items() if c.value is not None and c.value!=''}
def header(a):
    rows=defaultdict(dict)
    for (r,c),v in a.items():
        if r<=60 and v[0]=='s':rows[r][c]=norm(v[1])
    def score(r):
        vals=rows[r].values()
        return (sum(rank(s)<99 for s in vals),sum(bool(edit(s)) for s in vals),len(vals),-r)
    if rows:
        h=max(rows,key=score)
        if (score(h)[0] or score(h)[1]) and len(rows[h])>=2:return h,rows[h]
    return 0,{}
def index_rows(a,h):
    out=defaultdict(dict)
    for (r,c),v in a.items():
        if r>h:out[r][c]=v
    return {r:d for r,d in out.items() if any(v[0]!='f' for v in d.values())}
def usable(v):
    return v and v[0] in ('s','n','d') and str(v[1]).strip() not in ('','-','/','无','合计','总计','小计') and not (v[0]=='n' and abs(v[1])>=10**15)
from decimal import Decimal
import unicodedata
from functools import lru_cache
@lru_cache(maxsize=4096)
def money(s):
    return bool(re.search('金额|价税合计|税额|销售额|收入额|不含税价|含税价|开票额|余额|应纳税款|总价|单价|合计额',s)) and not re.search('号码|代码|编号|税号|识别号',s)
def canon(v,s):
    if not v:return None
    t,x=v
    if t not in ('s','n'):return v
    if t=='s':
        x=x.strip(' \t\n\r\u3000\u00a0\ufeff\u200b')
        if not x:return None
    if money(s):
        a=unicodedata.normalize('NFKC',str(x)).strip().replace('−','-')
        if re.fullmatch(r'[+-]?(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?',a) or t=='n':
            return ('money',Decimal(a.replace(',','')))
    if rank(s)<=2 and t=='n' and abs(x)<10**15 and int(x)==x:return ('s',str(int(x)))
    return t,x
def sample_kind(v):
    if not usable(v):return ''
    t,x=v
    if t=='d':return '所属期'
    s=norm(x)
    if re.fullmatch(r'(?:[12]\d{3}[-/.年]\d{1,2}(?:[-/.月]\d{1,2}日?)?|20\d{2}(?:0[1-9]|1[012]))',s):return '所属期'
    if re.fullmatch(r'(?:[0-9]{13,15}[X]?|[0-9A-Z]{18})',s) and re.search(r'\d',s):return '主体识别号'
    if re.search(r'公司|企业|工厂|商店|中心|合作社|商行|事务所|工作室|经营部|专营店|有限合伙|分店|饭店|超市|商贸|个体工商户',s):return '企业名称'
    if canon(v,'金额') and canon(v,'金额')[0]=='money' and (t=='n' or re.search('[.,，．]',s)):return '金额'
    return ''

def infer(a,h,L):
    # Distinguish a single banner from an actual field header and keep
    # the first record on sheets where the data begins at row 1.
    rows=defaultdict(dict)
    for (r,c),v in a.items():
        if r<=80:rows[r][c]=v
    first=None
    for r in sorted(rows):
        kinds={sample_kind(v) for v in rows[r].values()}
        if ('主体识别号' in kinds and len(rows[r])>=2) or ('企业名称' in kinds and kinds.intersection(('金额','所属期'))):
            first=r;break
    if first is not None and (not h or h>=first):
        h=first-1;L={}
    if not L and first is None:return None,{},set()
    data=defaultdict(list)
    for r,x in rows.items():
        if r>h:
            for c,v in x.items():data[c].append(sample_kind(v))
    inferred=set()
    for c,types in data.items():
        if L.get(c):continue
        k,n=Counter(types).most_common(1)[0]
        if k and n>=len(types)*0.6:
            if k=='金额' and c==1 and all(isinstance(x[c][1],int) for r,x in rows.items() if r>h and c in x):continue
            L[c]='推断'+k
            inferred.add(c)
    return h,L,inferred

def expanded(ws,rows,L):
    result={r:dict(x) for r,x in rows.items()}
    for z in ws.merged_cells.ranges:
        if z.min_col!=z.max_col or z.min_row==z.max_row:continue
        c=z.min_col
        if c not in L or edit(L[c]):continue
        v=rows.get(z.min_row,{}).get(c)
        if v:
            for r in range(z.min_row+1,z.max_row+1):
                if r in result:result[r].setdefault(c,v)
    return result

def destinations_for(ws):
    cache={}
    def dest(i,c):
        if (i,c) in cache:return cache[i,c]
        if type(ws._cells.get((i,c))).__name__=='MergedCell':
            for z in ws.merged_cells.ranges:
                if z.min_row<=i<=z.max_row and z.min_col<=c<=z.max_col:
                    cache[i,c]=(z.min_row,z.min_col)
                    return cache[i,c]
        return i,c
    return dest

def findkey(A,B,L,diag,dup,ordered):
    # Build indexes for all stable fields. Narrow each row by the most
    # discriminating available evidence, requiring uniqueness on both sides.
    from collections import defaultdict
    idx={};used=Counter();match={};why={}
    def label(k):return ' + '.join('%s(%s)'%(L[c],col(c)) for c in k)
    for c,s in sorted(L.items(),key=lambda z:(rank(z[1]),not money(z[1]),z[0])):
        if not s or edit(s) or re.search(r'^(序号|序|NO\.?|行号|行次|排序|顺序号|序列号)$|管员|管理员|负责人|填列|填写|复核|审核意见|经办人|核对情况|更正后|核查结果|反馈|备注|整改',s):continue
        both=[]
        for table in (A,B):
            f=defaultdict(set)
            for r,row in table.items():
                v=row.get(c)
                if usable(v):
                    u=canon(v,s)
                    if u and (not money(s) or u[0]=='money'):f[u].add(r)
            both.append(f)
        x,y=both
        if not x:continue
        idx[c]=both
        diag.append([label([c]),len(A),sum(len(v)==1 for v in x.values()),len(B),sum(len(v)==1 and len(x.get(k,()))==1 for k,v in y.items()),'单列统计，非最终回填数'])
    # A repeated vector belongs to a group, not to the other workbook.
    def groups(table):
        out=defaultdict(list)
        for r,row in sorted(table.items()):
            vector=tuple(canon(row.get(c),L[c]) for c in idx)
            out[vector].append(r)
        return out
    ag,bg=groups(A),groups(B)
    handled=set();by_order=set()
    aligned_sheet=ordered and A.keys()==B.keys() and all(canon(A[r].get(c),L[c])==canon(B[r].get(c),L[c]) for r in A for c in idx)
    for fp,src in bg.items():
        dest=ag.get(fp,[])
        nonempty=[c for c,v in zip(idx,fp) if v and usable(B[src[0]].get(c))]
        if not nonempty:
            for j in src:why[j]='无可比较的候选值，请检查列名或数据';handled.add(j)
            continue
        if len(src)==len(dest)==1:continue
        if len(src)<2 and len(dest)<2:continue
        cols=label(nonempty)
        # If non-key values are unchanged, duplicates need no decision.
        stable=(len(src)==len(dest) and all(A[i]==B[j] for i,j in zip(dest,src)))
        aligned=(aligned_sheet and src==dest and
                 any(rank(L[c])<=2 or rank(L[c])==4 for c in nonempty))
        uniform=(src==dest and any(rank(L[c]) in (0,1,2,4) for c in nonempty)
                 and all(A[r]==A[src[0]] and B[r]==B[src[0]] for r in src))
        decision='未改动，跳过' if stable else '同组同值，按原坐标，改动标浅蓝' if uniform else '已确认原序，改动标浅蓝' if aligned else '对应不唯一，保留原值'
        def nums(rs):return '、'.join(map(str,rs)) or '无'
        dup.append([nums(dest),nums(src),cols,decision,' | '.join(col(c)+'='+str(B[src[0]][c][1]) for c in nonempty)])
        handled.update(src)
        if stable or aligned or uniform:
            for i,j in zip(dest,src):match[j]=(i,tuple(nonempty))
            if (aligned or uniform) and not stable:by_order.update(src)
        else:
            msg='候选值相同，原表行 '+nums(dest)[:100]+'，反馈行 '+nums(src)[:100]+'，见重复定位'
            for j in src:why[j]=msg
    for j,row in B.items():
        if j in handled:continue
        options=[]
        for c,(x,y) in idx.items():
            v=canon(row.get(c),L[c])
            if v in x and v in y:options.append(c)
        anchor=[c for c in options if rank(L[c])<=2 or rank(L[c])==4]
        if not anchor:
            anchor=[c for c in options if not money(L[c]) and rank(L[c])!=3 and row[c][0]=='s' and not str(row[c][1]).isdigit()]
        if not anchor:
            why[j]='缺少可核对的标识字段，金额不能单独定位';continue
        key=[];left=right=None
        # Prefer a business identifier; try a combination before falling back
        # to a genuinely unique but less familiar field.
        def buckets(c):
            v=canon(row.get(c),L[c]);return idx[c][0][v],idx[c][1][v]
        first=min(anchor,key=lambda c:(max(map(len,buckets(c)))>1, rank(L[c]),max(map(len,buckets(c)))))
        options.remove(first)
        options.sort(key=lambda c:(max(map(len,buckets(c))),rank(L[c]),not money(L[c])))
        for c in [first]+options:
            x,y=buckets(c)
            if left is not None:
                x=left & x;y=right & y
                if x==left and y==right and (len(key)>1 or rank(L[first])!=99):continue
            left,right=x,y;key.append(c)
            if not left:break
            if len(left)==len(right)==1 and (rank(L[first])!=99 or len(key)>1):break
        if not left:why[j]='候选字段指向不同原行'
        elif len(left)!=1 or len(right)!=1:why[j]='组合后仍重复，原表 %d 行，反馈 %d 行'%(len(left),len(right))
        elif rank(L[first])==99 and len(key)<2:why[j]='仅有一个未识别字段，缺少第二项佐证'
        else:match[j]=(next(iter(left)),tuple(key))
    # A changed field may be corrected, but competing unique identifiers
    # are evidence of a partial sort, not permission to cross records.
    for j,(i,k) in list(match.items()):
        for c,(x,y) in idx.items():
            if rank(L[c]) not in (0,1,2,4):continue
            v=canon(B[j].get(c),L[c])
            if v in x and i not in x[v] and len(x[v])==1:
                match.pop(j);why[j]=col(c)+'列标识指向其他原行，需核对';break
    counts=Counter(i for i,k in match.values());m={}
    for j,(i,k) in match.items():
        if counts[i]!=1:why[j]='多条反馈指向同一原行，暂停'
        else:m[j]=i;used[k]+=1
    for k,n in used.items():diag.append([label(k),len(A),'',len(B),n,'实际定位，仍须原字段核对'])
    return '；'.join(label(k)+' ×'+str(n) for k,n in used.items()),m,why,by_order

def diff(ws,fb,diag,dup=None,ordered=False,layout=None,logs=None,overwrite=True,append=True,untitled=True,mark=None):
    if dup is None:dup=[]
    if getattr(ws,'_legacy_formula',False) or getattr(fb,'_legacy_formula',False):return '旧 XLS 页含公式，先另存 xlsx 核查','',0,[],[]
    a,b=grid(ws),grid(fb)
    if a==b:return '未变化','',0,[],[]
    if not b:return '反馈整页为空，保留原页','',0,[],[]
    if any(tab.sheet_state!='visible' or tab.protection.sheet for tab in (ws,fb)):return '隐藏或受保护，人工核查','',0,[],[]
    h,L,inferred=infer(a,*header(a))
    if h is None:return '无法识别表头或编号、名称等数据特征','',0,[],[]
    import excel_join
    mark=rules26.options(mark)
    if layout is None:layout={}
    if logs is None:logs=[]
    notes=[]
    named={c:excel_join.field(n) for c,n in L.items() if c not in inferred and n}
    bh=h
    if named:
        def head_at(r):
            return {c:excel_join.field(v[1]) for (y,c),v in b.items() if y==r and v[0]=='s' and norm(v[1])}
        source=head_at(h)
        if not set(named.values()).intersection(source.values()):
            bh,_,_=infer(b,*header(b))
            if not bh:return '未找到可核对的反馈表头','',0,[],[]
            source=head_at(bh)
        shared=set(named.values()).intersection(source.values())
        if not shared:return '无共同表头','',0,[],[]
        if len(shared)==1 and min(len(named),len(source))>1 and excel_join.identity(next(iter(shared))):
            return '只有标识列同名，疑似错表','',0,[],[]
        if any(excel_join.strong(n) for n in named.values()) and not any(excel_join.strong(n) for n in shared):
            return '反馈缺少原表编号，未按名称猜测','',0,[],[]
    else:
        source={}
        bh2,h2,_=infer(b,*header(b))
        if bh2!=h or any(h2.get(c)!=L[c] for c in inferred):
            return '无表头且关键列位置变化，请核查','',0,[],[]
    A,Y=index_rows(a,h),index_rows(b,bh)
    width=max([c for r,c in a]+[z.max_col for z in ws.merged_cells.ranges])
    sw=max(c for r,c in b)
    layout.setdefault('right',width)
    added=layout.setdefault('new',{})
    used={v[0] for v in added.values()}
    dests={};fields={}
    ambiguous={n for d in (named,source) for n,k in Counter(d.values()).items() if k>1}
    heads={n:c for c,n in named.items() if n not in ambiguous}
    gaps=rules26.blanks(named,source,width,sw)
    if not named:
        # A trailing note can increase max_column without moving any detected field.
        # All previously inferred positions have already been cross-checked above.
        if not inferred:return '无可核对的字段位置','',0,[],[]
        gaps={c:c for c in range(1,sw+1)}
    for sc in sorted({c for r,c in b if r>bh}|{c for c,n in source.items() if n in heads}):
        title=source.get(sc,'')
        dc=heads.get(title)
        reason=''
        if title in ambiguous:reason='重名列，不猜测位置'
        elif not title:
            dc=gaps.get(sc)
            if not untitled and sc not in inferred:reason='未启用无标题列'
            elif not dc or dc in used:reason='无标题列位置不确定'
            elif dc>layout['right']:layout['right']=dc
        elif not dc:
            if not append:reason='未启用追加新列'
            else:
                if title not in added:
                    if layout['right']>=16384:reason='列数超过上限'
                    else:
                        layout['right']+=1
                        added[title]=(layout['right'],b[bh,sc],h)
                if not reason:dc=added[title][0]
        if reason:
            notes.append(('',col(sc),reason,title))
            logs.append([col(sc),title,'',reason]);continue
        if dc in dests:
            return '多列指向同一个原表字段，待核查','',0,notes,[]
        dests[dc]=sc
        if dc in L:fields[dc]=L[dc]
        if title and title not in heads:logs.append([col(sc),title,col(dc),'新增字段，拟放到原表右侧'])
        elif sc!=dc:logs.append([col(sc),title,col(dc),'按表头重新对齐' if title else '核对相邻表头后对齐'])
    def project(rows):
        rev={v:k for k,v in dests.items()}
        return {r:{rev[c]:v for c,v in row.items() if c in rev} for r,row in rows.items()}
    B=project(Y)
    L=fields
    if not B:return '反馈无数据行','',0,[],[]
    if not A:return '原表无数据行','',0,[],[]
    if inferred:diag.append(['、'.join(col(c)+L[c] for c in sorted(inferred) if c in L),len(A),'',len(B),'','按原表数据推断，起始行 '+str(h+1)])
    aa=expanded(ws,A,L)
    bb=project(expanded(fb,Y,{dests[c]:n for c,n in L.items()}))
    label,m,reasons,by_order=findkey(aa,bb,L,diag,dup,ordered)
    errors=notes;changes=[];good=0
    if any(a.get(rc)!=b.get(rc) for rc in a.keys()|b.keys() if rc[0]<h):errors.append(('','','表头上方有改动，保留原文'))
    for r in sorted(A.keys()-set(m.values())):errors.append((r,'','未收到或未唯一匹配，见重复定位或反馈行'))
    dest=destinations_for(ws)
    vertical={(area.min_row,area.min_col) for area in ws.merged_cells.ranges if area.max_row>area.min_row}
    crosscheck=[(c,excel_join.field(n)) for c,n in L.items()
                if excel_join.identity(excel_join.field(n)) or excel_join.period(excel_join.field(n))]
    for j,y in B.items():
        if j not in m:errors.append(('',j,reasons[j]));continue
        i=m[j];x=A[i]
        mismatch=[]
        for c,n in crosscheck:
            left=aa[i].get(c);right=bb[j].get(c)
            if not left or not right:continue
            if excel_join.canon(left,n)==excel_join.canon(right,n):continue
            if not excel_join.strong(n) and excel_join.clean(left[1])==excel_join.clean(right[1]):continue
            mismatch.append(n)
        if mismatch:
            errors.append((i,j,'编号、名称或期间不一致，核对是否错表或错行','、'.join(mismatch)))
            continue
        delta=sorted(c for c in x.keys()|y.keys() if c in dests and canon(x.get(c),L.get(c,''))!=canon(y.get(c),L.get(c,'')))
        if not delta:good+=1;continue
        if any(norm(v[1]) in ('合计','小计','总计','汇总') for v in x.values()):
            errors.append((i,j,'合计行，人工核查'));continue
        if any(L.get(c) in ('序号','行号','NO','序') for c in delta):
            errors.append((i,j,'序号变化，请核实是否局部排序'));continue
        # Route only real, nonempty feedback to the destination anchor.
        good+=1
        for c in delta:
            v=y.get(c);row,cc=dest(i,c);old=a.get((row,cc))
            title=L.get(c) or source.get(dests[c]) or col(c)+'列（无表头）'
            loc=col(cc)+str(row);origin=col(dests[c])+str(j)
            if row<=h:why='合并区跨入表头'
            elif row!=i or (row,cc) in vertical:why='跨行合并，需核对'
            elif cc!=c and (named!=source or rank(L.get(cc,'')) in (0,1,2,4)):why='合并区域位置变化或涉及标识列'
            elif not untitled and not source.get(dests[c]):why='未启用无标题列'
            elif not v:why='原表有值，反馈为空'
            elif old and not overwrite:why='关闭了覆盖已有值'
            elif v[0]=='f' or old and old[0]=='f':why='公式改动'
            elif v[0] not in ('s','n') or v[0]=='n' and abs(v[1])>=10**15:why='类型或精度需核查'
            elif v[0]=='s' and not v[1].strip():why='空白文本'
            elif canon(v,L.get(cc,''))==canon(old,L.get(cc,'')):continue
            else:
                notes=[]
                if old:notes.append(rules26.describe(mark))
                if not source.get(dests[c]):notes.append('按列位置')
                elif c>width:notes.append('新增列')
                elif dests[c]!=c:notes.append('表头对齐')
                if (row,cc)!=(i,c):notes.append('写入合并区左上角')
                if j in by_order:notes.append('重复行按次序，浅蓝底')
                changes.append((row,cc,j,old,v,origin,'、'.join(notes) or '拟回填'))
                continue
            errors.append((loc,origin,why,title,old[1] if old else '',v[1] if v else '（空白）','忽略此项，不清空原格'))
    return ('已分析' if m else '未定位，见主键诊断及异常'),label,good,errors,changes

from legacy241 import getbook as workbook
import shutil
def analyze(base,items,out,note=lambda t:None,ordered=False,excluded=(),review=None,overwrite=True,append=True,untitled=True,mark=None):
    mark=rules26.options(mark)
    base=Path(base).resolve();out=Path(out).resolve()
    if base==out or base in out.parents:raise ValueError('请选择原件目录以外的输出位置')
    out.mkdir(parents=True,exist_ok=True)
    folder=Path(tempfile.mkdtemp(prefix='智能回填_'+time.strftime('%Y%m%d_%H%M%S')+'_',dir=str(out)))
    (folder/gather.MARK).touch()
    tabs={'分析概览':[['原表','反馈来源路径','工作表','判断','自动主键','核对通过行数','候选格数','异常数']],
          '回填明细':[['原表','工作表','目标格','原值','反馈值','来源路径','反馈行','决定','来源格']],
          '冲突清单':[['原表','工作表','目标格','原值','反馈值','来源路径','反馈行','类型','来源格']],
          '异常清单':[['原表','来源路径','工作表','原行或格','反馈行或格','原因','字段','原值','反馈值','处理方式','级别']]}
    summary,detail,conflict,issues=tabs.values()
    repeats=tabs['重复定位']=[['原表','反馈路径','工作表','原表行号','反馈行号','参与比较的列','决定','相同的候选值']]
    collog=tabs['列对照']=[['原表','反馈来源路径','工作表','来源列','字段','目标列','处理']]
    groups=defaultdict(list);patches=rules26.Edits({},mark);digests={};counts=Counter()
    diag=tabs['主键诊断']=[['原表','反馈路径','工作表','字段组合','原表行数','原表唯一行','反馈行数','可定位行','口径']]
    skipped=tabs['误填排除']=[tabs['冲突清单'][0][:]]
    excluded={(str(Path(path).resolve()),sheet,int(row)) for path,sheet,row in excluded}
    overview=tabs['主表处理总览']=[['下发原表','参与反馈数','拟回填格','拟处理方式','输出相对路径']]
    err=[]
    refs=[p.relative_to(base) for p in gather.walk(base,set(),err) if p.suffix.lower() in gather.EXT]
    if err:raise ValueError('原件目录读取失败 '+str(err[0]))
    if not refs:raise ValueError('下发目录没有表格')
    for ref in refs:digests[base/ref]=gather.digest(base/ref)
    for e in items:
        if e.status=='可归集':groups[e.target].append(e)
        else:issues.append([str(e.target or ''),str(e.path),'','','',e.status+' '+e.reason])
    for n,(target,files) in enumerate(groups.items(),1):
        path=base/target;t=str(target)
        note('分析 %s/%s  %s'%(n,len(groups),t))
        proposals=defaultdict(list);layout=defaultdict(dict)
        try:
            if target not in refs:raise ValueError('原表不在下发目录')
            import etvalues
            orig=workbook(path)
            etvalues.report(tabs,counts,orig,path,'原表')
            if path.suffix.lower()=='.xls':issues.append([t,'','','','','旧 XLS 如回填将另存值表，公式只留缓存，格式可能变化，原件另保留'])
        except Exception as ex:issues.append([t,'','','','','原件 '+str(ex)]);continue
        for e in files:
            p=str(e.path)
            try:
                digests[e.path]=gather.digest(e.path);fb=workbook(e.path)
            except Exception as ex:issues.append([t,p,'','','',str(ex)]);continue
            etvalues.report(tabs,counts,fb,e.path,'反馈表')
            for name in dict.fromkeys(orig.sheetnames+fb.sheetnames):
                if name not in orig or name not in fb:
                    issues.append([t,p,name,'','','新增工作表' if name not in orig else '未返回工作表']);continue
                try:
                    logs=[];dups=[]
                    shifts=[]
                    status,key,rows,err,changes=diff(orig[name],fb[name],logs,dups,ordered,layout[name],shifts,overwrite,append,untitled,mark)
                    collog.extend([[t,p,name]+r for r in shifts])
                    repeats.extend([[t,p,name]+x for x in dups])
                    diag.extend([[t,p,name]+r for r in logs])

                except Exception as ex:issues.append([t,p,name,'','',str(ex)]);continue
                summary.append([t,p,name,status,key,rows,len(changes),len(err)])
                if status=='未变化':counts['未变化页次']+=1
                elif not key and not err:issues.append([t,p,name,'','',status])
                for issue in err:issues.append([t,p,name]+list(issue))
                for i,c,j,old,v,src,action in changes:proposals[name,i,c].append((p,j,old,v,src,action))
            fb.close()
        orig.close()
        for (name,i,c),offers in proposals.items():
            raw=offers
            offers=[o for o in raw if (o[0],name,o[1]) not in excluded]
            mixed=len({o[3] for o in raw})>1
            for p,j,old,v,src,action in raw:
                if review is not None:review.append((p,name,j,t,col(c)+str(i),src,str(v[1]),mixed))
                if (p,name,j) in excluded:
                    skipped.append([t,name,col(c)+str(i),old[1] if old else '',v[1],p,j,'手动排除来源行',src])
                    counts['排除候选格次']+=1
            if not offers:continue
            clash=len({v for p,j,old,v,src,action in offers})>1
            for p,j,old,v,src,action in offers:
                line=[t,name,col(c)+str(i),old[1] if old else '',v[1],p,j]
                if clash:conflict.append(line+['同一目标收到不同值，保留原值',src])
                else:detail.append(line+[action+('，同值写一次' if len(offers)>1 else ''),src])
            if clash:counts['冲突格']+=1
            else:
                blue=any('重复行按次序' in o[-1] for o in offers)
                if blue:counts['其中重复定位浅蓝']+=1
                patches.setdefault(target,{}).setdefault(name,{})[i,c]=(v,old is not None,blue)
                if old:counts["其中覆盖已有值"]+=1
                counts['拟回填格']+=1
        for name,d in layout.items():
            sheet=patches.get(target,{}).get(name,{})
            written={c for r,c in sheet}
            for c,v,h in d.get('new',{}).values():
                if c in written:
                    sheet[h,c]=(v,False,False)
                    counts['新增列']+=1
    for line in issues[1:]:
        line.extend(['']*(10-len(line)))
        if not line[9]:line[9]='参见主表处理总览' if line[5].startswith('旧 XLS 如') else '本项不回填'
        line.append('提示' if any(k in line[5] for k in ('已忽略','已排除','反馈缺行','原表有值','旧 XLS 如','未返回')) else '重点核查' if '不一致' in line[5] or '重复' in line[5] or '暂停' in line[5] else '需核查')
    names={str(p).casefold() for p in refs};destinations={}
    for ref in refs:
        dest=ref
        if ref in patches and ref.suffix.lower() in ('.xls','.et'):
            dest=ref.with_suffix('.xlsx')
            while str(dest).casefold() in names:dest=dest.with_name(dest.stem+'（回填）.xlsx')
            names.add(str(dest).casefold())
        destinations[ref]=dest
        num=sum(map(len,patches.get(ref,{}).values()))
        txt=('另存 XLSX，保留原件' if ref!=dest else '回填') if num else ('无可写项，原样复制' if groups.get(ref) else '未参与或未收到，原样复制')
        overview.append([str(ref),len(groups.get(ref,[])),num,txt,str(dest)])
    counts['异常及提示']=len(issues)-1;counts['回填文件']=len(patches);counts['原样复制']=len(refs)-len(patches)
    book=Workbook();book.remove(book.active)
    for title,lines in tabs.items():
        sh=book.create_sheet(title);sh.freeze_panes='B2'
        for idx,row in enumerate(lines,1):
            sh.append([re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',str(x)) for x in row])
            for c in range(1,len(row)+1):sh.cell(idx,c).data_type='s'
        sh.auto_filter.ref=sh.dimensions
        for cell in sh[1]:
            cell.font=Font(color='FFFFFF',bold=True);cell.fill=PatternFill('solid',fgColor='185C69')
            sh.column_dimensions[cell.column_letter].width=42 if cell.value in ('原表','来源路径','反馈来源路径','原因','自动主键','参与比较的列','相同的候选值','决定','原表行号','反馈行号','含公式的列','空白示例（前12格）','错误示例（前12格）','处理说明') else 20
    book.move_sheet(book['主表处理总览'],offset=1-len(tabs))
    book.active=0
    book.save(str(folder/'回填核查报告.xlsx'))
    return folder,counts,(base,patches,digests,destinations)
def date_value(text):
    from datetime import datetime,time
    if len(text)>=10 and text[4]=='-':return datetime.fromisoformat(text)
    return time.fromisoformat(text)

def generate(plan,folder,note=lambda t:None):
    base,patches,digests,destinations=plan
    mark=getattr(patches,"mark",rules26.options())
    for p,d in digests.items():
        if gather.digest(p)!=d:raise ValueError('文件发生变化，请重新分析 '+str(p))
    stage=Path(tempfile.mkdtemp(prefix='.stage_',dir=str(folder)))
    try:
        for target,rel in destinations.items():
            note('生成 '+str(target))
            dest=stage/rel;dest.parent.mkdir(parents=True,exist_ok=True)
            if target not in patches:
                shutil.copyfile(str(base/target),str(dest))
                if gather.digest(dest)!=digests[base/target]:raise ValueError('原件校验失败 '+str(target))
                continue
            sheets=patches[target]
            if rel!=target:
                backup=folder/('ET原件备份' if target.suffix.lower()=='.et' else 'XLS原件备份')/target
                backup.parent.mkdir(parents=True,exist_ok=True)
                shutil.copyfile(str(base/target),str(backup))
            if rel!=target and target.suffix.lower()=='.xls':
                x=workbook(base/target)
                for name,m in sheets.items():
                    for rc,(v,red,blue) in m.items():
                        cell=x[name].cell(*rc);cell.value=date_value(v[1]) if v[0]=='d' else v[1];cell.data_type=v[0]
                        red,rgb=rules26.style(mark,red,blue)
                        if rgb:cell.fill=PatternFill('solid',fgColor=rgb)
                        if red:
                            from copy import copy
                            ft=copy(cell.font);ft.color='FFFF0000';cell.font=ft
                x.save(str(dest));x.close()
            else:
                writes={s:{(rc[0]-1,rc[1]-1):(date_value(v[1]) if v[0]=='d' else str(v[1]),v[0]=='n',*rules26.style(mark,red,blue),v[0]) for rc,(v,red,blue) in m.items()} for s,m in sheets.items()}
                xlsxrw.write_patched(str(base/target),str(dest),writes)
            check=workbook(dest)
            for s,m in sheets.items():
                for rc,(v,red,blue) in m.items():
                    red,rgb=rules26.style(mark,red,blue)
                    if rgb and check[s].cell(*rc).fill.fgColor.rgb!=rgb:
                        raise ValueError('底色校验失败 '+str(target)+s+str(rc))
                    if red and getattr(check[s].cell(*rc).font.color,'rgb',None)!='FFFF0000':
                        raise ValueError('红字校验失败 '+str(target)+s+str(rc))
                    if typed(check[s].cell(*rc))!=v:raise ValueError('写入校验失败 '+str(target)+s+str(rc))
            check.close()
        stage.rename(folder/'汇总主表')
    finally:
        if stage.exists():shutil.rmtree(stage)
