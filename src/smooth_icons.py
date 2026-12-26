"""Small cached PNG strokes for Tk 8.6, without an external graphics library."""
import math
import struct
import zlib
import tkinter as tk


def _chunk(kind,data):
    return struct.pack('>I',len(data))+kind+data+struct.pack('>I',zlib.crc32(kind+data))


def _photo(widget, size, rows):
    header=struct.pack('>IIBBBBB',size,size,8,6,0,0,0)
    raw=b''.join(b'\0'+row for row in rows)
    data=(b'\x89PNG\r\n\x1a\n'+_chunk(b'IHDR',header)+
          _chunk(b'IDAT',zlib.compress(raw,1))+_chunk(b'IEND',b''))
    return tk.PhotoImage(master=widget,data=data,format='png')


def _alpha(coverage):
    return min(255,max(0,round(coverage*255)))


def stroke(widget, paths, size, color, width, ring=False):
    # Distance to each finite segment gives round caps and one pixel of coverage.
    radius=width/2
    alpha=[bytearray(size) for _ in range(size)]
    if ring:
        for y,row in enumerate(alpha):
            for x in range(size):
                distance=math.hypot(x+.5-size/2,y+.5-size/2)
                row[x]=_alpha(radius+.5-abs(distance-.4*size))
    gap=math.ceil(radius+1)
    for path in paths:
        pts=[(x*size/24,y*size/24) for x,y in zip(path[::2],path[1::2])]
        for (x0,y0),(x1,y1) in zip(pts,pts[1:]):
            dx,dy=x1-x0,y1-y0
            length=dx*dx+dy*dy or 1.
            for y in range(max(0,int(min(y0,y1))-gap),min(size,int(max(y0,y1))+gap+1)):
                for x in range(max(0,int(min(x0,x1))-gap),min(size,int(max(x0,x1))+gap+1)):
                    u,v=x+.5-x0,y+.5-y0
                    k=min(1.,max(0.,(u*dx+v*dy)/length))
                    cover=radius+.5-math.hypot(u-k*dx,v-k*dy)
                    if cover>0:alpha[y][x]=max(alpha[y][x],_alpha(cover))
    rgb=bytes.fromhex(color[1:])
    palette=[rgb+bytes([i]) for i in range(256)]
    return _photo(widget,size,(b''.join(palette[i] for i in row) for row in alpha))


def corners(widget, radius, fill, edge, weight):
    # Store only four tiny patches. The straight spans remain native rectangles.
    inner=bytes.fromhex(fill[1:])
    outer=bytes.fromhex(edge[1:]) if edge else inner
    pixels=[]
    for y in range(radius):
        row=[]
        for x in range(radius):
            depth=radius+.5-math.hypot(radius-.5-x,radius-.5-y)
            k=min(1.,max(0.,depth-weight))
            rgb=bytes(round(a+(b-a)*k) for a,b in zip(outer,inner))
            row.append(rgb+bytes([_alpha(depth)]))
        pixels.append(row)
    return [_photo(widget,radius,(b''.join(row[::dx]) for row in pixels[::dy]))
            for dx,dy in ((1,1),(-1,1),(1,-1),(-1,-1))]
