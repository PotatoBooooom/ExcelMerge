"""Portable launcher for the packaged Windows runtime only."""
import os
import sys
import traceback

ROOT=os.path.dirname(os.path.abspath(__file__))
sys.path[:0]=[ROOT,os.path.join(ROOT,'Lib','site-packages')]
os.environ['OPENPYXL_LXML']='False'
if os.name=='nt':
    os.environ['TCL_LIBRARY']=os.path.join(ROOT,'tcl','tcl8.6')
    os.environ['TK_LIBRARY']=os.path.join(ROOT,'tcl','tk8.6')

def verify_merge():
    from pathlib import Path
    from tempfile import TemporaryDirectory
    from openpyxl import Workbook,load_workbook
    import excel_join,smart,home250,help_text
    tasks={k for group in home250.GROUPS for k,*_ in group[2]} | {row[0] for row in home250.PRIMARY}
    if len(tasks)!=11 or len(help_text.sections())!=15:
        raise RuntimeError('首页或使用说明不完整，请重新解压。')
    with TemporaryDirectory() as tmp:
        wd=Path(tmp)
        a=wd/'原表.xlsx'
        b=wd/'反馈.et'
        for file,rows in [(a,[['记录编号','企业名称','反馈','合计'],['T1','甲公司','旧','=1+1'],['T2','乙公司',None,'=1+1']]),
                          (b,[['记录编号','联系人','反馈','企业名称','合计'],['T2','乙','已联系','乙公司','=1+1'],['T1','甲','已核查','甲公司','=1+1']])]:
            book=Workbook()
            for row in rows:book.active.append(row)
            book.save(str(file));book.close()
        folder,stats,plan,_=excel_join.analyze(a,[wd],wd/'输出')
        smart.generate(plan,folder)
        out=load_workbook(str(folder/'汇总主表'/a.name))
        try:
            t=out.active
            if (t['C2'].value,t['C3'].value,t['D2'].value,t['E1'].value,t['E3'].value,t['C2'].font.color.rgb)!=('已核查','已联系','=1+1','联系人','乙','FFFF0000') or stats['ET公式格']!=2:
                raise RuntimeError('合并样例结果与预期不符。')
        finally:out.close()

def run():
    import merge_tool
    if not merge_tool._HAS_TK:raise RuntimeError('没有加载到内置的图形界面组件。')
    if sys.argv[1:]==['--check']:
        import studio, join_ui, batch_ui, smart_ui, gather_ui, home250, rulesui26, collection22
        print('Excel 合并工具',merge_tool.APP_VER,'/ Python',sys.version.split()[0])
        verify_merge()
        print('样例合并、插列、覆盖标记、ET 和公式保护检查通过')
        return merge_tool.selftest()
    if sys.argv[1:]==['--data']:
        import runpy
        runpy.run_module('studio',run_name='__main__')
        return 0
    return merge_tool.main()

if __name__=='__main__':
    try:result=run()
    except Exception:
        if sys.argv[1:]==['--check'] or os.name!='nt':raise
        err=traceback.format_exc()
        import ctypes
        ctypes.windll.user32.MessageBoxW(None,'打开失败，请先完整解压压缩包。可双击“运行自检.bat”查看详情。\n\n'+err[-520:],'Excel 合并工具',16)
        result=1
    sys.exit(result or 0)
