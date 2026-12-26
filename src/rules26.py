"""Shared merge policy and conservative anonymous-column alignment. No Tk dependency."""
import xlsxrw
from bisect import bisect_left

class Edits(dict):
    def __init__(self,items,mark):
        super().__init__(items)
        self.mark=options(mark)

def options(mark=None):
    d={'font':True,'fill':False,'color':xlsxrw.MARK_COLORS[0][0]}
    d.update(mark or {})
    if d['color'] not in xlsxrw.MARK_COLOR_RGB:raise ValueError('请重新选择覆盖底色')
    return d

def describe(mark):
    m=options(mark)
    flags=(['红字'] if m['font'] else [])+([m['color']+'底'] if m['fill'] else [])
    return '覆盖（'+('、'.join(flags) or '保留格式')+'）'

def style(mark,old,blue):
    return (bool(old and mark['font']),
            'FFBDE3FF' if blue else xlsxrw.MARK_COLOR_RGB[mark['color']] if old and mark['fill'] else None)

def blanks(original,source,width,other_width,first=1):
    """Match a contiguous unnamed run between the same two named landmarks.
    If inserting, deleting or moving a column changes that run, do not guess.
    Inputs: {position: unique normalized title}; returns source -> destination.
    """
    if not original and not source:
        return {c:c for c in range(first,first+min(width,other_width))} if width==other_width else {}
    if not original or not source:return {}
    if len(set(original.values()))!=len(original) or len(set(source.values()))!=len(source):return {}
    inverse={k:c for c,k in original.items()}
    points=sorted(source)
    named=sorted(original)
    result={}
    previous=first-1
    for nxt in points:
        if nxt>previous+1:
            a=inverse.get(source[previous]) if previous>=first else first-1
            b=inverse.get(source[nxt])
            if a is not None and b is not None and b-a==nxt-previous and named[bisect_left(named,a+1)]==b:
                for c in range(previous+1,nxt):result[c]=a+c-previous
        previous=nxt
    # A tail has no right landmark. Only use coordinates if the named structure stayed put.
    if original==source:
        for c in range(previous+1,first+other_width):result[c]=c
    return result
