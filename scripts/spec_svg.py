"""Use the same validated layout in AI, WPS, PowerPoint and OOXML."""
from pathlib import Path
import math
import sys
from xml.etree import ElementTree as ET

import json

def compute_layout(spec):
    nodes=spec["nodes"]
    vertical=spec.get("layout",{}).get("kind","horizontal")=="vertical"
    manual=spec.get("mode")=="reconstruct"
    canvas=spec.get("canvas",{})
    pad=canvas.get("margin",36)
    title=spec.get("title","")
    y0=pad+(34 if title else 0)
    rules=spec.get("layout",{})
    gap=rules.get("spacing",44)
    if not nodes or gap<0:
        raise ValueError("Expected a non-empty node list and a nonnegative gap")
    def style(n):
        base=dict(fill="#E8F3F4",stroke="#227575",radius=9,stroke_width=1.5)
        label=dict(font="Arial",size=14,color="#193C4D")
        for source in (spec,n):
            base.update(source.get("style",{}))
            label.update(source.get("style",{}).get("text",{}))
        return dict(base,text=label)
    boxes={}
    cursor=y0 if vertical else pad
    for n in nodes:
        ident=n["id"]
        if ident in boxes:raise ValueError("Duplicate node "+ident)
        if manual:
            w,h=canvas["width"],canvas["height"]
            x,y=n["position"]["x"]*w,n["position"]["y"]*h
            u,v=n["width"]*w,n["height"]*h
        else:
            u=n.get("width",rules.get("node_width",172))
            v=n.get("height",rules.get("node_height",68))
            x,y=(pad,cursor) if vertical else (cursor,y0)
            cursor+=(v if vertical else u)+gap
        if min(x,y)<0 or min(u,v)<=0:raise ValueError("Invalid node box")
        boxes[ident]=dict(x=x,y=y,width=u,height=v,style=style(n),label=n.get("label",""),
                          shape=n.get("shape","rounded_rectangle"))
    w=canvas.get("width",max(b["x"]+b["width"] for b in boxes.values())+pad)
    h=canvas.get("height",max(b["y"]+b["height"] for b in boxes.values())+pad)
    for b in boxes.values():
        if b["x"]+b["width"]>w or b["y"]+b["height"]>h:raise ValueError("Node exceeds canvas")
    links=[]
    ids=list(boxes)
    for edge in spec.get("edges",[]):
        paint=dict(color="#227575",width=2,head=True,head_size=9)
        paint.update(edge.get("arrow_style",{}))
        if "points" in edge:
            pts=[[p["x"]*w,p["y"]*h] for p in edge["points"]]
        else:
            p,q=edge["source"],edge["target"]
            if manual or abs(ids.index(p)-ids.index(q))!=1:raise ValueError("Supply explicit edge points")
            def anchor(node,side):
                return (node["x"]+node["width"]*(.5 if vertical else side),
                        node["y"]+node["height"]*(side if vertical else .5))
            forward=int(ids.index(q)>ids.index(p))
            pts=[anchor(boxes[p],forward),anchor(boxes[q],1-forward)]
        if len(pts)<2 or math.dist(*pts[-2:])<=paint["head_size"]:
            raise ValueError("Provide a longer final segment")
        links.append(dict(style=paint,points=pts))
    return dict(title=title,width=w,height=h,nodes=list(boxes.values()),edges=links,
                title_style=style({})["text"],margin=pad)

def to_svg(path,output):
    scene=compute_layout(json.loads(path.read_text(encoding="utf-8-sig")))
    w,h=scene["width"],scene["height"]
    root=ET.Element("svg",xmlns="http://www.w3.org/2000/svg",width=str(w),height=str(h),viewBox=f"0 0 {w} {h}")
    def element(parent,kind,**attrs):
        return ET.SubElement(parent,kind,{k.replace("_","-"):str(v) for k,v in attrs.items()})
    def label(g,name,content,x,y,style):
        lines=content.splitlines()
        size=style["size"]
        font=style["font"] if style["font"]!="ArialMT" else "Arial"
        for n,line in enumerate(lines):
            if not line.strip():continue
            baseline=y+(n-(len(lines)-1)/2)*1.2*size+.34*size
            element(g,"text",id=f"{name}-line-{n}",x=x,y=baseline,font_family=font,
                    text_anchor="middle",font_size=size,fill=style["color"]).text=line
    if scene["title"]:
        label(root,"title",scene["title"],w/2,scene["margin"]+10,scene["title_style"])
    for index,n in enumerate(scene["nodes"]):
        name=f"node-{index}"
        g=element(root,"g",id=name)
        x,y,u,v=n["x"],n["y"],n["width"],n["height"]
        st=n["style"]
        paint=dict(fill=st["fill"] or "none",stroke=st["stroke"] or "none",stroke_width=st["stroke_width"])
        if n["shape"]=="ellipse":
            element(g,"ellipse",cx=x+u/2,cy=y+v/2,rx=u/2,ry=v/2,**paint)
        elif n["shape"]!="text":
            r=min(u/2,v/2,st["radius"]) if n["shape"]=="rounded_rectangle" else 0
            element(g,"rect",x=x,y=y,width=u,height=v,rx=r,ry=r,**paint)
        label(g,name,n["label"],x+u/2,y+v/2,st["text"])
    for i,edge in enumerate(scene["edges"]):
        g=element(root,"g",id=f"edge-{i}")
        st,pts=edge["style"],edge["points"]
        def coords(items):
            return " ".join(f"{x},{y}" for x,y in items)
        if st["head"]:
            (x,y),(u,v)=pts[-2:]
            length=math.hypot(u-x,v-y)
            dx,dy=(u-x)*st["head_size"]/length,(v-y)*st["head_size"]/length
            base=(u-dx,v-dy)
            pts=pts[:-1]+[base]
            element(g,"polygon",points=coords([(u,v),(base[0]-.45*dy,base[1]+.45*dx),
                                                (base[0]+.45*dy,base[1]-.45*dx)]),fill=st["color"])
        element(g,"polyline",points=coords(pts),stroke=st["color"],stroke_width=st["width"],fill="none")
    ET.ElementTree(root).write(output,encoding="utf-8",xml_declaration=True)
