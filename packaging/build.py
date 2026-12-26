"""Build the two local distributions from the same clean application tree."""
import argparse
import gzip
import hashlib
import io
import json
import os
from pathlib import Path, PurePosixPath
import sys
import tarfile
import zipfile

ROOT=Path(__file__).resolve().parents[1]
SRC=ROOT/'src'
WIN=ROOT/'packaging'/'windows'
UOS=ROOT/'packaging'/'uos'
VER='2.7.2'
sys.path.insert(0,str(SRC))
os.environ['OPENPYXL_LXML']='False'
from help_text import sections

def content(folder):
    for p in sorted(folder.rglob('*')):
        rel=p.relative_to(folder)
        if p.is_symlink():raise ValueError('Unexpected symlink: '+str(rel))
        if p.is_file() and not any(t.startswith('.') or t=='__pycache__' for t in rel.parts) and p.suffix not in ('.pyc','.pyo'):
            yield rel.as_posix(),p.read_bytes()

def collect():
    files={}
    for name,data in content(SRC):
        part=name.split('/')[0]
        if '/' not in name and name.endswith('.py'):files[name]=data
        elif part in ('xlrd','openpyxl','et_xmlfile','openpyxl-3.1.5.dist-info','et_xmlfile-2.0.0.dist-info'):files[name]=data
        elif part=='samples' and name.endswith('.xlsx'):files[name]=data
        else:raise ValueError('Unrecognized file: '+name)
    if sum(p.startswith('samples/') for p in files)!=7:raise ValueError('Expected seven sample files')
    return files

def guide():
    return 'Excel 合并工具 '+VER+'  使用说明\n\n'+'\n\n'.join('【'+n+'】\n'+text.strip() for n,text in sections())+'\n'

def wintext(text):
    return text.replace('\r\n','\n').replace('\n','\r\n').encode('utf-8-sig')

def windows(dest,runtime,app):
    hashes=json.loads((WIN/'runtime.json').read_text('utf8'))
    files={}
    for name,expected in hashes.items():
        if PurePosixPath(name).is_absolute() or '..' in PurePosixPath(name).parts or ':' in name or '\\' in name:
            raise ValueError(name)
        blob=(runtime/name).read_bytes()
        if hashlib.sha256(blob).hexdigest()!=expected:raise ValueError('Runtime integrity failure: '+name)
        files['app/'+name]=blob
    for name,data in app.items():
        if name.startswith('samples/'):rel='试用样表/'+name.split('/',1)[1]
        elif '/' not in name or name.startswith('xlrd/'):rel='app/'+name
        else:rel='app/Lib/site-packages/'+name
        if rel in files and files[rel]!=data:raise ValueError('Dependency mismatch: '+name)
        files[rel]=data
    for bat in WIN.glob('*.bat'):files[bat.name]=bat.read_bytes()
    files['app/winstart.py']=(WIN/'winstart.py').read_bytes()
    files['app/运行库来源.txt']=wintext((WIN/'runtime.txt').read_text('utf8'))
    files['使用说明.txt']=wintext(guide())
    files['第三方组件.txt']=wintext((ROOT/'THIRD_PARTY.md').read_text('utf8'))
    files['先读我.txt']=wintext('Excel 合并工具 '+VER+'  Windows 便携版\n\n完整解压到新文件夹后，双击“启动.bat”。不要单独移动 app 文件夹中的文件。\n首次使用可按 F1，配合“试用样表”练习。建议把结果另存到独立目录。\n如无法启动，双击“运行自检.bat”。使用已更新的 Windows 7 SP1 时仍可能需要系统补丁。\n发布包内附 Python 3.8.10 x86、Tk 和运行库。自检不能证明所有旧系统兼容。\n')
    out=dest/('ExcelMerge_'+VER+'_Windows.zip')
    with zipfile.ZipFile(str(out),'w',compression=zipfile.ZIP_DEFLATED) as z:
        for name,data in sorted(files.items()):z.writestr('ExcelMerge-'+VER+'/'+name,data)
    print(out,len(files))

def pack_tar(files):
    dirs=set()
    for name in files:
        for p in PurePosixPath(name).parents:
            if str(p)!='.':dirs.add(p.as_posix())
    out=io.BytesIO()
    with tarfile.open(fileobj=out,mode='w',format=tarfile.GNU_FORMAT,encoding='utf8') as t:
        for name in sorted(dirs)+sorted(files):
            node=tarfile.TarInfo('./'+name)
            node.uname=node.gname='root'
            node.mode=0o755 if name in dirs or name in ('usr/bin/excel-merge','postinst','postrm') else 0o644
            if name in dirs:
                node.type=tarfile.DIRTYPE
                t.addfile(node)
            else:
                node.size=len(files[name])
                t.addfile(node,io.BytesIO(files[name]))
    return gzip.compress(out.getvalue(),mtime=0)

def uos(dest,app):
    pre='opt/apps/excel-merge/files/'
    doc='usr/share/doc/excel-merge/'
    files={pre+name:blob for name,blob in app.items()}
    files.update(dict(content(UOS)))
    files[pre+'help.txt']=files[doc+'使用说明.txt']=guide().encode('utf8')
    files[doc+'copyright']=(ROOT/'THIRD_PARTY.md').read_bytes()
    files[doc+'README.UOS']=('Excel 合并工具 '+VER+'\n在应用菜单搜索 Excel 合并工具，或在图形桌面执行 excel-merge。按 F1 查看帮助和试用样表。\n需要 python3 >= 3.7.3、python3-tk。图形桌面自检命令为 excel-merge --selftest。\n').encode('utf8')
    files[doc+'changelog.Debian.gz']=gzip.compress((ROOT/'RELEASE_NOTES.md').read_bytes(),mtime=0)
    kb=sum((len(blob)+1023)//1024 for blob in files.values())
    control=('Package: excel-merge\nVersion: '+VER+'\nArchitecture: all\nSection: utils\nPriority: optional\n'
             'Maintainer: TQM <tqm@local>\nDepends: python3 (>= 3.7.3), python3-tk\n'
             'Recommends: xdg-utils, fonts-wqy-microhei | fonts-wqy-zenhei\nInstalled-Size: '+str(kb)+'\n'
             'Description: Excel 合并工具\n 单表合并、批量回填、按列拆分、归集、模板汇总、追加、比对、去重、清洗与格式转换。\n')
    md5=''.join(hashlib.md5(files[n]).hexdigest()+'  '+n+'\n' for n in sorted(files))
    hook=b'#!/bin/sh\nset -e\nif [ -x /usr/bin/update-desktop-database ]; then\n    update-desktop-database -q /usr/share/applications >/dev/null 2>&1 || true\nfi\nexit 0\n'
    metadata={'control':control.encode('utf8'),'md5sums':md5.encode('utf8'),'postinst':hook,'postrm':hook}
    out=dest/('excel-merge_'+VER+'_all.deb')
    with out.open('wb') as f:
        f.write(b'!<arch>\n')
        for name,data in [('debian-binary',b'2.0\n'),('control.tar.gz',pack_tar(metadata)),('data.tar.gz',pack_tar(files))]:
            head='%-16s%-12d%-6d%-6d%-8s%-10d'% (name+'/',0,0,0,'100644',len(data))
            f.write(head.encode('ascii')+bytes([96,10])+data)
            if len(data)%2:f.write(b'\n')
    print(out,len(files))

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument('--uos',action='store_true')
    parser.add_argument('--windows-runtime',type=Path)
    parser.add_argument('--dest',type=Path,default=ROOT/'dist')
    args=parser.parse_args()
    if not (args.uos or args.windows_runtime):parser.error('Select --uos and/or --windows-runtime')
    app=collect()
    args.dest.mkdir(parents=True,exist_ok=True)
    if args.uos:uos(args.dest,app)
    if args.windows_runtime:windows(args.dest,args.windows_runtime,app)

if __name__=='__main__':main()
