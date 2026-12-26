"""Ordinary workbook joins for UOS. Keep source identities and target cell decisions separate."""
import re, tempfile, unicodedata
from pathlib import Path
from collections import Counter,defaultdict
from functools import lru_cache
from datetime import datetime
import smart, gather, merge_core
from smart import workbook,grid,rank,usable,expanded,index_rows,col
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill

import rules26
EXT={'.xls','.xlsx','.xlsm','.et'}
INVISIBLE=re.compile('[\u200b-\u200d\ufeff\u2060]')
def clean(x):
    return smart.norm(INVISIBLE.sub('',unicodedata.normalize('NFKC',str(x))))

def field(x):
    x=merge_core.head_norm(clean(x)).strip('*')
    x=re.sub(r'(?:[（(【\[]?(?:必填|选填|可选|必选)[）)】\]]?)$','',x).rstrip(':*')
    return {'税号':'主体识别号','纳税人识别号':'主体识别号','纳税人识别码':'主体识别号','统一社会信用代码':'主体识别号',
            '纳税人名称':'企业名称','公司名称':'企业名称','税款所属期':'所属期','属期':'所属期'}.get(x,x)

@lru_cache(4096)
def identity(x):
    if not x or len(x)>42 or re.search('请|填写|核查|备注|是否|反馈|更正后|补充说明',x):return ''
    if rank(x) in (0,1,2,4):return x
    if re.search('工号$|学号$|客户号$|编码$|单号$|编号$|合同号$|账号$|证件号$|身份证号$|ID$|订单号$|产品型号$|货号$|条码$|条形码$|物料号$|货品码$|档案号$|^SKU$|CODE$|^员工号$|^卡号$|^物料号$|^档案号$|^登记号$|^单据号$|^手机号$|^车牌号$',x):return x+'编号'
    if x.endswith('名称') or x in ('NAME','员工姓名','客户姓名'):return x+'企业名称'
    return ''

def strong(n):
    return rank(identity(n))<=2
def period(n):
    return rank(n)==3 or n in ('所属期起','所属期止','期间','年月','起始日期','截止日期','税期')
def auxiliary(n):
    return period(n) or rank(n)==5 or n in ('规格','型号','批次','批号','税率','开具日期','开票时间','日期') or (smart.money(n) and not smart.edit(n))
@lru_cache(65536)
def canon(v,n):
    if v and v[0]=='s':
        x=INVISIBLE.sub('',v[1]).strip()
        if strong(n):
            x=unicodedata.normalize('NFKC',x)
            if '主体识别号' in n or '信用代码' in n or '税号' in n:x=clean(x)
        v=('s',x)
    if v and period(n):
        x=clean(v[1]).replace('年','-').replace('月','-').replace('日','').strip('-')
        x=re.sub('00:00:00$','',x)
        for fmt in ('%Y-%m-%d','%Y/%m/%d','%Y.%m.%d','%Y%m%d','%Y-%m','%Y/%m','%Y%m'):
            if fmt=='%Y%m%d' and len(x)!=8:continue
            if fmt=='%Y%m' and len(x)!=6:continue
            try:return ('s',datetime.strptime(x,fmt).strftime('%Y-%m-%d' if '%d' in fmt else '%Y-%m'))
            except ValueError:pass
    return smart.canon(v,identity(n) or n)
def keyval(v,n):
    if not usable(v):return None
    if smart.money(n) and not identity(n):return v
    return canon(v,n)

def protection(cfg):
    def indices(s,maximum):
        if len(str(s))>5000 or any(int(v)>maximum for v in re.findall('[0-9]+',str(s))):raise ValueError('保护范围超出工作表限制')
        a=merge_core.parse_int_list(s)
        if any(not isinstance(i,int) or not 0<=i<maximum for i in a):raise ValueError('保护行或列设置无效')
        return a
    rect=merge_core.parse_rects(cfg.get('rect',''))
    if any(r<0 or c<0 or r2>=1048576 or c2>=16384 for r,c,r2,c2 in rect):raise ValueError('保护区域超出表格范围')
    rows=cfg.get('rows','')
    if re.search('[A-Za-z]',str(rows)):raise ValueError('保护行请填行号')
    return merge_core.ProtectZone(indices(rows,1048576),indices(cfg.get('cols',''),16384),rect)

class Table:
    def __init__(self,ws,cfg=None):
        self.name=ws.title
        self.ws=ws
        self.h=0
        self.fields={}
        self.rows={}
        self.cache={}
        self.new={}
        self.ambiguous={}
        self.pending={}
        self.anchor=smart.destinations_for(ws)
        self.error=''
        self.inferred=False
        self.exclude=(cfg or {}).get('skip',False)
        self.zone=protection(cfg or {})
        if ws.sheet_state!='visible' or ws.protection.sheet:self.error='隐藏或保护页，跳过'
        elif getattr(ws,'_legacy_formula',False):self.error='旧 XLS 含公式，请先另存 xlsx'
        if self.error:return
        self.raw=grid(ws)
        if not self.raw:self.error='空页';return
        lines=defaultdict(dict)
        for (i,j),v in self.raw.items():
            if i<=80 and v[0]=='s' and field(v[1]):lines[i][j]=field(v[1])
        choices=[]
        first,inferred,_=smart.infer(self.raw,None,{})
        for i,row in sorted(lines.items()):
            if first is not None and i>first:break
            keys=sum(bool(identity(n)) for n in row.values())
            if len(row)<2 and not (keys and all(len(n)<=18 for n in row.values())):continue
            hints=sum(bool(smart.edit(n) or smart.money(n) or rank(n)<99) for n in row.values())
            choices.append(((bool(keys),len(row)>1,min(2,keys),min(3,hints),-i),i))
        if choices:
            self.h=max(choices)[1]
            head=lines[self.h]
        elif first is not None and any('主体识别号' in n for n in inferred.values()):
            self.h=first
            self.inferred=True
            self.signature=dict(inferred)
            head={c:n+str(c) for c,n in inferred.items() if '金额' not in n}
        else:self.error='表头或标识列无法确认';return
        repeats=[n for n,c in Counter(head.values()).items() if c>1]
        for alias in repeats:
            # Keep separately labelled IDs separate when a sheet carries both.
            full={c:merge_core.head_norm(clean(self.raw[self.h,c][1])).strip('*') for c,n in head.items() if n==alias}
            if alias not in ('主体识别号','企业名称') or len(set(full.values()))!=len(full):
                self.ambiguous[alias]=list(full)
                for c in full:del head[c]
                continue
            for c,name in full.items():head[c]=alias+'·'+name
        if not head:self.error='无可区分的表头，重名列请先核对';return
        self.fields={v:c for c,v in head.items()}
        self.rows=expanded(ws,index_rows(self.raw,self.h),head)
        self.skip={}
        for r,row in list(self.rows.items()):
            if any(clean(v[1]) in ('合计','总计','小计','汇总','本页小计','本页合计','累计') for c,v in row.items() if c<=2 or c in head and identity(head[c])):
                self.skip[r]='合计行'
            elif any(identity(n) and c in row and field(row[c][1])==n.split('·')[0] for c,n in head.items()):
                self.skip[r]='表内重复表头'
            if r in self.skip:del self.rows[r]
        self.spans={(z.min_row,z.min_col):(z.max_row,z.max_col) for z in ws.merged_cells.ranges if z.max_row>self.h}
        self.width=max([j for i,j in self.raw]+[z.max_col for z in ws.merged_cells.ranges])
        self.nextcol=self.width+1
        self.nextrow=max([i for i,j in self.raw]+[z.max_row for z in ws.merged_cells.ranges])+1
    def val(self,r,n):
        return keyval(self.rows[r].get(self.fields[n]),n)
    def values(self,n):
        if n not in self.cache:self.cache[n]=Counter(filter(None,(self.val(r,n) for r in self.rows)))
        return self.cache[n]

def route(t,masters,new_rows=False):
    if t.error:return None,t.error
    candidates=[];moved=False
    for m in masters:
        if m.error or m.inferred!=t.inferred:continue
        if not t.rows:continue
        if m.inferred and any(t.signature.get(c)!=role for c,role in m.signature.items()):
            moved=True;continue
        common=m.fields.keys() & t.fields.keys()
        keys=[n for n in common if identity(n)]
        if not keys:continue
        # A matching number alone does not license importing an unrelated template.
        if not m.inferred and len(common)==1 and len(m.fields)>1 and len(t.fields)>1:continue
        if any(strong(n) for n in m.fields) and not any(strong(n) for n in keys):continue
        if any(any(x.startswith('主体识别号·') for x in tab.fields) for tab in (m,t)) and not any(x.startswith('主体识别号·') for x in keys):continue
        same=clean(m.name)==clean(t.name)
        exact=m.fields.keys()==t.fields.keys()
        ids=[n for n in keys if strong(n)]
        hits=max(len(m.values(n).keys() & t.values(n).keys()) for n in (ids or keys))
        if not hits and not (new_rows and exact and same and ids):continue
        if same and not exact and len(common)==1 and keys[0] in ('编号','ID','姓名','名称') and hits<2:continue
        if not same and not exact and (len(common)<2 or len(common)*2<min(len(m.fields),len(t.fields))):
            if not ids or hits<2:continue
        if t.inferred and not same and hits<2:continue
        score=(bool(hits),same,exact,len(common))
        candidates.append((score,m))
    if not candidates:return None,'无表头且关键列位置变化，请核查' if moved else '无可靠共同标识、编号无交集或页结构不符'
    candidates.sort(key=lambda p:p[0],reverse=True)
    score,m=candidates[0]
    if len(candidates)>1 and (candidates[1][0]==score or (not score[2] and not score[1] and candidates[1][0][0])):
        return None,'多个原表页均可匹配 '+'、'.join(v.name for s,v in candidates)
    return m,('按位置推断无表头' if t.inferred else '同名并核对表头' if score[1] else '改名，表头一致' if score[2] else '改名，共同表头及标识值')+'（%d列）'%score[3]

def match_rows(m,t):
    shared=[n for n in m.fields if n in t.fields]
    keys=[n for n in shared if identity(n)]
    fixed=[n for n in keys if strong(n)]
    locked=fixed or keys
    fields=[n for n in shared if n in keys or auxiliary(n)]
    labels={m.fields[n]:identity(n) or n for n in fields}
    def project(tab):
        return {i:{m.fields[n]:tab.val(i,n) for n in fields if tab.val(i,n)} for i in tab.rows}
    a,b=project(m),project(t)
    # Deduplicate only when a stable ID resolves to one original row and the entire input is identical.
    duplicates={};seen={}
    for j,row in t.rows.items():
        if not any(m.values(n)[t.val(j,n)]==1 for n in fixed):continue
        payload=tuple(sorted(row.items()))
        if payload in seen:
            duplicates[j]='与来源第%d行完全相同，合并一次'%seen[payload]
            del b[j]
        else:seen[payload]=j
    for row in b.values():row[-1]=('s','source')
    desc,matches,why,order=smart.findkey(a,b,labels,[],[],False)
    why.update(duplicates)
    for n in keys:desc=desc.replace(labels[m.fields[n]]+'(',n+'(')
    for j,i in list(matches.items()):
        def equal(n):
            return bool(t.val(j,n)) and m.val(i,n)==t.val(j,n)
        reason=''
        if j in order:reason='重复无法唯一确定，未按行号猜测'
        elif not any(equal(n) for n in locked):reason='缺少编号，不能仅凭名称定位'
        elif any((m.val(i,n) or t.val(j,n)) and not equal(n) for n in fixed):reason='编号缺失或不一致'
        elif any(period(n) and m.val(i,n) and t.val(j,n) and not equal(n) for n in shared):reason='业务期间或日期不一致，防止跨期'
        elif any(m.val(i,n) and t.val(j,n) and not equal(n)
                 and clean(m.val(i,n)[1])!=clean(t.val(j,n)[1]) for n in keys):
            reason='编号相同但名称等标识不一致，核对是否错表或错行'
        elif any(period(n) and m.val(i,n) and not t.val(j,n) for n in shared) and not any(m.values(n)[m.val(i,n)]==1 for n in fixed):reason='重复记录缺少期间'
        if not reason and any(not usable(t.rows[j].get(t.fields[n])) and t.rows[j].get(t.fields[n]) for n in fixed):
            reason='关键标识过长、为公式或不可用'
        if reason:del matches[j];why[j]=reason
    if len(matches)!=len(b) and desc:desc='候选 '+desc+'，复核后采用%d行'%len(matches)
    return matches,why,set(keys),desc or '无唯一匹配'

def add_records(m,t,matches,why):
    # Only a complete, unambiguous business key can create an original row.
    added=set()
    fixed=[n for n in m.fields if strong(n)]
    if (not fixed or m.inferred or m.skip or m.ws.tables or m.ws.merged_cells.ranges or not all(n in t.fields for n in fixed)
        or any(v[0]=='f' for v in m.raw.values()) or m.nextrow>1048576):return added
    if not matches and (m.fields.keys()!=t.fields.keys() or clean(m.name)!=clean(t.name)):return added
    key=min(fixed,key=lambda n:rank(identity(n)))
    if len(m.values(key))!=len(m.rows):return added
    names=[n for n in m.fields if identity(n) and not strong(n) and n in t.fields]
    for j in t.rows:
        if j in matches:continue
        token=t.val(j,key)
        if not token or token in m.values(key) or t.values(key)[token]!=1:continue
        if any(not t.val(j,n) or t.val(j,n) in m.values(n) for n in fixed+names):continue
        if any(v[0] not in ('s','n','b','d') or v[0]=='n' and abs(v[1])>=10**15 for v in t.rows[j].values()):continue
        if any(t.raw.get((j,t.fields[n])) is None for n in fixed):continue
        i=m.pending.get(token,m.nextrow)
        if i>1048576 or any(m.zone.protected(i-1,m.fields[n]-1) for n in fixed):continue
        if token not in m.pending:m.pending[token]=i;m.nextrow+=1
        matches[j]=i;added.add(j)
    return added

def collect_page(m,t,p,proposals,overview,issues,overwrite,append,new_rows,untitled,reason,log):
    matches,why,keys,desc=match_rows(m,t)
    added=add_records(m,t,matches,why) if new_rows else set()
    if added:desc+='，追加候选%d行'%len(added)
    overview.append([str(p),t.name,m.name,reason,t.h if not t.inferred else '推断',m.h if not m.inferred else '推断',len(matches)-len(added),desc])
    def issue(rc,msg):issues.append([str(p),t.name,rc,msg])
    for r,msg in t.skip.items():issue(r,msg)
    for j in t.rows:
        if j not in matches:issue(j,why.get(j,'未匹配，未追加').replace('，见重复定位',''))
    if not matches:return
    main={c:n for n,c in m.fields.items()}
    cols={c:n for n,c in t.fields.items()}
    aligned=main==cols
    ambiguous=set(t.ambiguous)|set(m.ambiguous)
    blocked={c for cs in t.ambiguous.values() for c in cs}
    for n in sorted(ambiguous):
        issue('、'.join(col(c) for c in t.ambiguous.get(n,[])),'重名列 '+n+'，仅跳过该字段，未按位置猜测')
    gaps=rules26.blanks(main,cols,m.width,t.width) if not ambiguous else {}
    data_cols=sorted({c for r,c in t.raw if r in matches})
    if untitled:
        m.nextcol=max([m.nextcol]+[gaps[c]+1 for c in data_cols if c in gaps])
    def logcol(c,n,k,why):
        log.append([str(p),t.name,col(c),n,m.name,col(k) if k else '',why])
    for c in data_cols:
        n=cols.get(c,'')
        if c in blocked or n in ambiguous:continue
        positional=not n
        if positional:
            dest=gaps.get(c)
            if not untitled or not dest or dest in {v[0] for v in m.new.values()}:
                issue(col(c),'无标题列未开启' if not untitled else '无标题列前后结构变化，无法确定位置')
                logcol(c,'无标题',None,'跳过，核对位置或开关');continue
            if dest>=m.nextcol:m.nextcol=dest+1
            n='无标题'+col(c)
            logcol(c,n,dest,'核对列位置')
        else:
            dest=m.fields.get(n)
            if not dest and (not append or m.inferred):
                issue(col(c),'新增列未启用或表头为推断')
                logcol(c,n,None,'不追加，原有字段继续匹配');continue
            if dest and c!=dest:logcol(c,n,dest,'按表头重新对齐')
        for j,i in matches.items():
            if j not in added and (n in keys or n in ('序号','行号','NO','NO.') or m.inferred and c==1 and not n in m.fields):continue
            v=t.raw.get((j,c))
            if not v or not str(v[1]).strip():continue
            src=col(c)+str(j)
            if v[0]=='d' and not re.fullmatch(r'(?:[0-9]{4}-[0-9]{2}-[0-9]{2} )?[0-9]{2}:[0-9]{2}:[0-9]{2}(?:[.][0-9]+)?',str(v[1])):
                issue(src,'非常规日期或时长，未写入');continue
            if not dest:
                if n not in m.new:
                    if m.nextcol>16384:issue(src,'原表无可用空列');continue
                    if m.zone.protected(m.h-1,m.nextcol-1):
                        issue(src,'新列表头受保护');continue
                    m.new[n]=(m.nextcol,t.raw[t.h,c]);m.nextcol+=1
                dest=m.new[n][0]
                logcol(c,n,dest,'新增字段，拟放到原表右侧')
            r,k=m.anchor(i,dest)
            if (r,k)!=(i,dest) and (r!=i or k in [m.fields[l] for l in keys] or not aligned):
                issue(src,'跨行合并或覆盖标识列，保留原格');continue
            if (r,k) in m.spans:
                bottom,right=m.spans[r,k]
                if bottom>r or any(m.zone.protected(r-1,cc-1) for cc in range(k,right+1)):
                    issue(src,'保护范围或跨行合并格，保留原值');continue
            if m.zone.protected(i-1,dest-1) or m.zone.protected(r-1,k-1):
                issue(src,'原表保护范围');continue
            old=m.raw.get((r,k))
            if canon(old,n)==canon(v,n):continue
            if v[0] not in ('s','n','d','b') or (v[0]=='n' and abs(v[1])>=10**15):
                issue(src,'公式、错误值或超长数字，未写入');continue
            if old and (not overwrite or old[0]=='f'):
                issue(src,'保留已有内容或公式');continue
            flag='追加行' if j in added else '合并区左上角' if (r,k)!=(i,dest) else '按列位置' if positional else ''
            proposals[m.name,r,k].append((str(p),t.name,src,old,v,n,flag))

def analyze(master,inputs,out,overwrite=True,append=True,note=lambda t:None,new_rows=False,untitled=True,zones=None,mark=None):
    mark=rules26.options(mark)
    base=Path(master).resolve()
    if not base.is_file() or base.suffix.lower() not in EXT:raise ValueError('请选择 Excel 原表')
    output=Path(out).resolve()
    output.mkdir(parents=True,exist_ok=True)
    tabs={'工作表匹配':[['来源','来源页','原表页','判断','来源表头行','原表表头行','匹配行数','定位依据']],
          '写入明细':[['来源','来源页','来源格','原表页','目标格','字段','原值','新值','处理']],
          '冲突清单':[['来源','来源页','来源格','原表页','目标格','字段','原值','候选值','处理']],
          '未处理':[['来源','工作表','行或格','原因']]}
    overview,details,clashes,issues=tabs.values()
    log=tabs['列对照']=[['来源','来源页','来源列','字段','原表页','目标列','处理']]
    digests={base:gather.digest(base)}
    seen={base};sources=[];errors=[]
    for path in inputs:
        path=Path(path).resolve()
        for p in gather.walk(path,set(),errors) if path.is_dir() else [path]:
            if p.suffix.lower() not in EXT or p.name.startswith(('~$','.')):continue
            p=p.resolve()
            if p in seen:continue
            seen.add(p)
            try:
                digest=gather.digest(p)
                if digest==digests[base]:issues.append([str(p),'','','与原表相同，已排除']);continue
                digests[p]=digest;sources.append(p)
            except Exception as e:issues.append([str(p),'','',str(e)])
    issues.extend([[p,'','',err] for p,err in errors])
    if not sources:raise ValueError('排除原表后未找到可读取的 Excel 文件。请检查来源。')
    import etvalues
    stats=Counter()
    orig=workbook(base)
    etvalues.report(tabs,stats,orig,base,'原表')
    if zones and set(zones)-set(orig.sheetnames):raise ValueError('保护范围与当前原表页名不符，请重新设置')
    masters=[Table(s,(zones or {}).get(s.title)) for s in orig.worksheets]
    for m in masters:
        if m.error:issues.append([str(base),m.name,'',m.error])
    proposals=defaultdict(list)
    for idx,p in enumerate(sources,1):
        note('分析 %d / %d  %s'%(idx,len(sources),p.name))
        try:book=workbook(p)
        except Exception as e:
            issues.append([str(p),'','',str(e)])
            overview.append([str(p),'','','无法读取，'+str(e)])
            continue
        etvalues.report(tabs,stats,book,p,'被合并表')
        routed=[]
        for ws in book.worksheets:
            try:
                t=Table(ws)
                m,reason=route(t,masters,new_rows)
                if m is None:overview.append([str(p),t.name,'',reason,t.h or ''])
                else:routed.append((t,m,reason))
            except Exception as exc:overview.append([str(p),ws.title,'','无法分析 '+str(exc)])
        counts=Counter(m.name for t,m,why in routed)
        eligible=defaultdict(list)
        if not new_rows:
            for t,m,why in routed:
                if not m.exclude and counts[m.name]>1 and match_rows(m,t)[0]:
                    eligible[m.name].append(t)
        for t,m,why in routed:
            if m.exclude:
                overview.append([str(p),t.name,m.name,'原表页已排除']);continue
            if counts[m.name]>1 and eligible[m.name]!=[t]:
                message='同一文件中另有可定位的反馈页，本页没有可核对的记录' if len(eligible[m.name])==1 else '多页指向同一原表页，未写入'
                overview.append([str(p),t.name,m.name,message]);continue
            collect_page(m,t,p,proposals,overview,issues,overwrite,append,new_rows,untitled,why,log)
        book.close()
    orig.close()
    writes=defaultdict(dict)
    pending={(m.name,i) for m in masters for i in m.pending.values()}
    conflicts={rc for rc,offers in proposals.items() if len({canon(o[4],o[5]) for o in offers})>1}
    blocked={(name,i) for name,i,c in conflicts if (name,i) in pending}
    for (name,i,c),offers in proposals.items():
        conflict=(name,i,c) in conflicts
        skip=(name,i) in blocked
        for path,title,src,old,v,n,flag in offers:
            row=[path,title,src,name,col(c)+str(i),n,old[1] if old else '',v[1]]
            action='新记录有冲突，整行不追加' if skip else '不同值，保留原格' if conflict else (rules26.describe(mark) if old else '写入')+('，'+flag if flag else '')
            (clashes if conflict or skip else details).append(row+[action])
        if conflict:stats['冲突格']+=1
        if conflict or skip:continue
        writes[name][i,c]=(v,bool(old),flag=='追加行')
        stats['拟写入格']+=1
        if old:stats['覆盖已有值']+=1
    if pending:stats['追加行']=len(pending-blocked)
    for m in masters:
        used={c for i,c in writes.get(m.name,{})}
        for c,title in m.new.values():
            if c in used:writes[m.name][m.h,c]=(title,False,False);stats['新增列']+=1
    stats['来源文件']=len(sources)
    stats['未处理记录']=len(issues)-1
    stats['匹配页次']=sum(len(r)>7 and (r[6]>0 or '追加候选' in r[7]) for r in overview[1:])
    stats['未匹配页次']=len(overview)-1-stats['匹配页次']
    stats['冲突格']+=0;stats['拟写入格']+=0
    folder=Path(tempfile.mkdtemp(prefix='智能匹配合并_',dir=str(output)))
    (folder/gather.MARK).touch()
    report=Workbook();report.remove(report.active)
    for name,rows in tabs.items():
        sh=report.create_sheet(name)
        for index,row in enumerate(rows,1):
            sh.append([str(v) for v in row])
            for c in range(1,len(row)+1):sh.cell(index,c).data_type="s"
        sh.freeze_panes='B2';sh.auto_filter.ref=sh.dimensions
        for cell in sh[1]:
            cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='155968')
            sh.column_dimensions[cell.column_letter].width=46 if cell.value in ('来源','判断','定位依据','原因','来源路径','含公式的列','空白示例（前12格）','错误示例（前12格）','处理说明') else 20
    report.save(folder/'匹配核查报告.xlsx')
    rel=Path(base.name)
    dest=rel.with_suffix('.xlsx') if base.suffix.lower() in ('.xls','.et') and writes else rel
    return folder,stats,(base.parent,rules26.Edits({rel:dict(writes)} if writes else {},mark),digests,{rel:dest}),[r+[""]*(8-len(r)) for r in overview[1:]]
