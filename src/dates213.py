"""Explicit, range-checked date repair. Inputs are never evaluated."""
import datetime as dt
import re
from openpyxl.utils.datetime import from_excel, WINDOWS_EPOCH, MAC_EPOCH
from openpyxl.utils import get_column_letter

FORMATS=['yyyy-mm-dd','yyyy/mm/dd','yyyy"年"mm"月"dd"日"','yyyymmdd','yyyy-mm-dd hh:mm:ss']
SYSTEMS=['自动','1900','1904']
IDENT=re.compile(r'号码|代码|识别号|税号|身份证|账号|帐号|编号|电话|手机号|邮编|银行卡|发票号|单据号')
MONEY=re.compile(r'(?:金额|税额|价税合计|数量|单价|余额|销售额|合计金额|应纳税额|收入额|成本额)(?:[（(]元[)）])?$')
DATE=re.compile(r'日期|年月日|开票时间|申报时间|登记时间|入库时间|所属期[起止]|出生年月日|时间戳日期')
def suggest(headers):
    dates=[];nums=[]
    for i,h in enumerate(headers):
        label=re.sub(r'\s','',h)
        if IDENT.search(label):continue
        if DATE.search(label):dates.append(i)
        elif MONEY.search(label):nums.append(i)
    return dates,nums

def parse(value,epoch,lo,hi):
    if isinstance(value,dt.datetime):stamp=value
    elif isinstance(value,dt.date):stamp=dt.datetime.combine(value,dt.time())
    else:
        s=str(value).strip()
        if s.startswith("'"):s=s[1:].strip()
        if len(s)>48:raise ValueError('内容过长')
        if re.fullmatch(r'[0-9]{8}(?:[0-9]{6})?(?:\.0+)?',s):
            s=s.split('.')[0]
            stamp=dt.datetime(int(s[:4]),int(s[4:6]),int(s[6:8]),*(int(s[j:j+2]) for j in range(8,len(s),2)))
        elif re.fullmatch(r'(?:0|[1-9][0-9]{0,6})(?:\.[0-9]+)?',s):
            n=float(s)
            if epoch==WINDOWS_EPOCH and (n<1 or 60<=n<61):raise ValueError('1900 日期系统无此日期')
            if n<1:stamp=epoch+dt.timedelta(milliseconds=round(n*86400000))
            else:stamp=from_excel(n,epoch)
        else:
            s=re.sub(r'^([0-9]{4})年([0-9]{1,2})月([0-9]{1,2})日',r'\1-\2-\3',s)
            hit=re.fullmatch(r'([0-9]{4})([-/.])([0-9]{1,2})\2([0-9]{1,2})(?:[ T]([0-9]{1,2}):([0-9]{2})(?::([0-9]{2})(?:\.([0-9]{1,3}))?)?)?',s)
            if not hit:raise ValueError('格式无法确认')
            y,_,m,d,h,mi,sec,ms=hit.groups()
            stamp=dt.datetime(int(y),int(m),int(d),int(h or 0),int(mi or 0),int(sec or 0),int((ms or '').ljust(6,'0')))
    if not lo<=stamp.year<=hi:raise ValueError('超出指定年份范围')
    return stamp

class Repair:
    def __init__(self,h,ids,opts,source_epoch):
        self.ids=ids
        self.fmt=opts.get('fmt',FORMATS[0])
        self.split=opts.get('split',False)
        self.lo=int(opts.get('year1',1990));self.hi=int(opts.get('year2',2100))
        if not 1900<=self.lo<=self.hi<=9999:raise ValueError('日期范围请填 1900 至 9999 之间的起止年份。')
        if self.fmt not in FORMATS:raise ValueError('请选择日期格式')
        self.epoch=dict(zip(SYSTEMS,[source_epoch,WINDOWS_EPOCH,MAC_EPOCH]))[opts.get('system','自动')]
        self.headers=h[:];self.styles={};self.ok=self.bad=0
        for c in ids:
            if IDENT.search(h[c]) or MONEY.search(h[c]):raise ValueError('请从日期列移除编号或金额字段：'+h[c])
            self.styles[c]=self.fmt.split(' ')[0] if self.split else self.fmt
            if self.split:
                name=h[c]+'（时间）'
                while name in self.headers:name+='*'
                self.styles[len(self.headers)]='hh:mm:ss'
                self.headers.append(name)
    def apply(self,n,row,source,log):
        for c in self.ids:
            x=row[c];tm=None
            if x is not None and str(x).strip():
                try:
                    stamp=parse(x,self.epoch,self.lo,self.hi)
                except (ValueError,OverflowError) as e:
                    self.bad+=1
                    row[c]=source[c]
                    reason=str(e) if str(e) in ('格式无法确认','内容过长','超出指定年份范围','1900 日期系统无此日期') else '日期或时间无效'
                    log([n,get_column_letter(c+1),self.headers[c],str(source[c]),'',reason])
                else:
                    self.ok+=1
                    tm=stamp.time()
                    row[c]=stamp.date() if self.split else stamp
                    log([n,get_column_letter(c+1),self.headers[c],str(source[c]),str(stamp),'已处理'])
            if self.split:row.append(tm)
