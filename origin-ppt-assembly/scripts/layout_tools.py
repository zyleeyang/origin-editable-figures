"""Point-based grid and editable text placement. No rendering or Office dependency."""
from pathlib import Path
import copy
import json
import math
import re


def grid_boxes(canvas, n, grid):
    if isinstance(grid,str):
        if not re.fullmatch(r'[1-9]\d*[xX×][1-9]\d*',grid):raise ValueError('Use rows x columns, e.g. 2x3')
        rows,cols=map(int,re.split('[xX×]',grid)); grid={'rows':rows,'columns':cols}
    rows,cols=grid['rows'],grid['columns']
    if type(rows)!=int or type(cols)!=int or min(rows,cols)<1 or rows*cols<n:
        raise ValueError('Grid has too few cells')
    l,t,r,b=grid.get('margins_pt',[36,36,36,36])
    dx,dy=grid.get('gaps_pt',[36,36])
    if any(not math.isfinite(x) or x<0 for x in (l,t,r,b,dx,dy)):
        raise ValueError('Use nonnegative margins and gaps')
    w=(canvas[0]-l-r-dx*(cols-1))/cols
    h=(canvas[1]-t-b-dy*(rows-1))/rows
    if min(w,h)<=0: raise ValueError('No space remains for the plots')
    return [[l+i%cols*(w+dx),t+i//cols*(h+dy),w,h] for i in range(n)]


def fit(cell, size):
    x,y,w,h=cell
    sw,sh=size
    if min(sw,sh)<=0: raise ValueError('Cannot scale an empty shape')
    s=min(w/sw,h/sh)
    return [x+(w-sw*s)/2,y+(h-sh*s)/2,sw*s,sh*s]


def prepare(plan, folder):
    p=copy.deepcopy(plan)
    if p.get("layout_from"):
        prior=json.loads((Path(folder)/p["layout_from"]).read_text("utf-8-sig"))
        p.setdefault("canvas_pt",prior["canvas_pt"])
        prior_panels={o["id"]:o for o in prior["panels"]}
        if not p.get("grid") and p["canvas_pt"]!=prior["canvas_pt"]:
            raise ValueError("Use a grid to map a reference to a different canvas")
        for panel in p["panels"]:
            if "plot_rect_pt" in panel or p.get("grid"): continue
            ref=prior_panels[panel.get("layout_id",panel["id"])]
            if "plot_rect_pt" not in ref:
                raise ValueError("Capture with --compiled to identify the reference plot area")
            panel["plot_rect_pt"]=ref["plot_rect_pt"]
        p.setdefault("style_profile",p["layout_from"])
    if p.get('style_profile'):
        profile=json.loads((Path(folder)/p['style_profile']).read_text('utf-8-sig'))
        text=profile.get('text',{})
        if text.get('family'):p.setdefault('font_family',text['family'])
        if text.get('body_pt_at_canvas_size') and 'font_final_pt' not in p:
            p.setdefault('font_pt',text['body_pt_at_canvas_size'])
        colors=profile.get('groups',{}).get('colors',{})
        for group in [p]+p['panels']:
            for t in group.get('texts',[]):
                if t.get('color_group') and 'color' not in t:t['color']=colors[t['color_group']]
                if t.get('role')=='panel_letter' and text.get('panel_letter_pt_at_canvas_size') and 'font_final_pt' not in t:
                    t.setdefault('font_pt',text['panel_letter_pt_at_canvas_size'])
    if p.get('grid'):
        # Use the largest native page margins relative to each plot. This keeps
        # the plot centers aligned without placing an OLE across its neighbor.
        edges=[]
        for panel in p['panels']:
            x,y,w,h=panel['source_plot_rect_pt']
            sw,sh=panel['source_page_pt']
            if min(w,h)<=0:raise ValueError('Invalid native plot size')
            edges.append((x/w,y/h,(sw-x-w)/w,(sh-y-h)/h))
        left,top,right,bottom=[max(0,*items) for items in zip(*edges)]
        for panel,cell in zip(p['panels'],grid_boxes(p['canvas_pt'],len(p['panels']),p['grid'])):
            x,y,w,h=cell
            w/=1+left+right
            h/=1+top+bottom
            panel['plot_rect_pt']=fit([x+w*left,y+h*top,w,h],panel['source_plot_rect_pt'][2:])
    return p


def bounds(text):
    x,y,w,h=text['box_pt']
    rad=math.radians(text.get('rotation_deg',0))
    c,s=abs(math.cos(rad)),abs(math.sin(rad))
    u,v=w*c+h*s,h*c+w*s
    return [x+(w-u)/2,y+(h-v)/2,u,v]


def overlap(a,b):
    x,y,w,h=a; X,Y,W,H=b
    return min(x+w,X+W)-max(x,X)>.05 and min(y+h,Y+H)-max(y,Y)>.05


def inspect_layout(out,plan):
    width,height=out['canvas_pt']
    warnings=out['warnings']
    used=[('reserved:'+str(i),box) for i,box in enumerate(plan.get('reserved_regions_pt',[]))]
    plots=[('plot:'+p['id'],p['plot_rect_pt']) for p in out['panels']]
    for i,(name,box) in enumerate(plots):
        for other,rect in plots[:i]+used:
            if overlap(box,rect):warnings.append(f'{name}: plot intersects {other}')
    shifts=[]
    conflicts=[]
    def inside(b):
        return b[0]>=-.01 and b[1]>=-.01 and b[0]+b[2]<=width+.01 and b[1]+b[3]<=height+.01
    def owner(n):
        return n.split(':')[1] if n.startswith('panel:') else ''
    for t in sorted(out['texts'],key=lambda t: bool(t.get('auto_place'))):
        name=t['name']
        objects=[(n,b) for n,b in plots if n!='plot:'+owner(name)]+used
        x,y,w,h=t['box_pt']
        if t.get('auto_place'):
            limit=float(t.get('max_shift_pt',18))
            if not 0<=limit<=144:raise ValueError('Use max_shift_pt in 0..144')
            options=[(0,0)]
            for d in range(2,int(limit)+1,2):
                options.extend([(0,-d),(0,d),(d,0),(-d,0),(d,-d),(-d,-d),(d,d),(-d,d)])
            for dx,dy in options:
                t['box_pt']=[x+dx,y+dy,w,h]
                b=bounds(t)
                if inside(b) and all(not overlap(b,ob) for _,ob in objects):
                    if dx or dy:shifts.append({'name':name,'delta_pt':[dx,dy]})
                    break
            else:
                t['box_pt']=[x,y,w,h]
                warnings.append(name+': no free position within requested range')
        b=bounds(t)
        if not inside(b):warnings.append(name+': rotated bounding box outside canvas')
        for n,rect in objects:
            if overlap(b,rect):conflicts.append([name,n])
        used.append((name,b))
    if conflicts:warnings.append(f'{len(conflicts)} possible overlaps. Check overlap_candidates against rendered text')
    out.update(overlap_candidates=conflicts,auto_shifts=shifts)
