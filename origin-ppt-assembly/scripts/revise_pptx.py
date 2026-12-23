"""Capture a live layout, swap complete native Origin objects or reposition intact groups."""
from pathlib import Path
import argparse
import hashlib
import json
import posixpath
import re
import sys
from zipfile import ZipFile, ZIP_DEFLATED
from collections import Counter
from lxml import etree as ET
sys.path.insert(0,str(Path(__file__).resolve().parent))
from inspect_pptx import inspect, relationships
from layout_tools import grid_boxes, fit, overlap

P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
CT='{http://schemas.openxmlformats.org/package/2006/content-types}'
UNIT=12700
OLE=b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'


def xml(node):
    return ET.tostring(node,encoding='UTF-8',xml_declaration=True,standalone=True)


def save_json(path,doc):
    path.parent.mkdir(parents=True,exist_ok=True)
    with path.open('x',encoding='utf8') as f:json.dump(doc,f,ensure_ascii=False,indent=2)


def ridpart(part):
    return posixpath.join(posixpath.dirname(part),'_rels',posixpath.basename(part)+'.rels')


def index_panels(slide):
    out={}
    for o in slide['objects']:
        if 'origin' not in str(o.get('ole',{}).get('prog_id','')).casefold():continue
        match=re.fullmatch(r'(?:panel:([^:]+):graph|native:([^:]+))',o['name'])
        pid=(match[1] or match[2]) if match else o['name']
        if pid in out: raise ValueError('Ambiguous Origin object name '+pid)
        out[pid]=o
    return out


def rect(xf):
    off=xf.find(A+'off');ext=xf.find(A+'ext')
    if int(xf.get('rot','0')) or any(xf.get(k) in ('1','true') for k in ['flipH','flipV']):
        raise ValueError('Rotated or flipped panel groups require manual alignment')
    return [int(n.get(k))/UNIT for n,k in [(off,'x'),(off,'y'),(ext,'cx'),(ext,'cy')]]


def topgroups(tree):
    groups={}
    for g in tree.findall(P+'grpSp'):
        name=g.find(P+'nvGrpSpPr/'+P+'cNvPr').get('name')
        if name in groups:raise ValueError('Duplicate group name: '+name)
        groups[name]=g.find(P+'grpSpPr/'+A+'xfrm')
    return groups


def capture(inv,slide,args):
    profiles={}
    if args.compiled:
        data=json.loads(args.compiled.read_text('utf-8-sig'))
        profiles={p['id']:p for p in data['panels']}
    with ZipFile(args.source) as z:root=ET.fromstring(z.read(slide['part']))
    groups=topgroups(root.find(P+'cSld/'+P+'spTree'))
    panels=[]
    for pid,o in index_panels(slide).items():
        group=o['groups'][0] if o['groups'] else None
        p={'id':pid,'graph_shape':o['name'],'group_name':group,'graph_box_pt':o['box_pt']}
        if group in groups:p['group_box_pt']=rect(groups[group])
        if pid in profiles:
            prev=profiles[pid]
            x,y,w,h=o['box_pt']
            sw,sh=prev['source_page_pt']
            dx,dy,rw,rh=prev['source_plot_rect_pt']
            if abs(w/h/(sw/sh)-1)>.004:raise ValueError(f'{pid}: different source aspect ratio')
            p['plot_rect_pt']=[x+w*dx/sw,y+h*dy/sh,w*rw/sw,h*rh/sh]
        panels.append(p)
    texts=[o for o in slide['objects'] if o.get('text')]
    metric=Counter((r.get('latin') or r.get('ea'),r.get('sz')) for o in texts for r in o['runs'] if r.get('sz'))
    text={}
    if metric:
        (face,sz),_=metric.most_common(1)[0]
        text={'family':face,'body_pt_at_canvas_size':int(sz)/100}
    letter=[r.get('sz') for o in texts if re.fullmatch(r'\([A-Za-z]\)',o['text'].strip()) for r in o['runs'] if r.get('sz')]
    if letter:text['panel_letter_pt_at_canvas_size']=int(Counter(letter).most_common(1)[0][0])/100
    doc=dict(schema_version=2,source_name=inv['source_name'],source_sha256=inv['sha256'],slide=args.slide,
             canvas_pt=inv['slide_size_pt'],panels=panels,objects=slide['objects'],
             text=text,notes=inv['notes']+['Font defaults inferred from explicit runs. Keep the saved deck as editing baseline.'])
    if args.style_profile:
        style=json.loads(args.style_profile.read_text('utf-8-sig'))
        doc['groups']=style.get('groups',{})
        if 'origin' in style:doc['origin']=style['origin']
    save_json(args.output,doc)
    print(json.dumps({'panels':len(panels),'texts':len(texts),'slide':args.slide}))


def resize_labels(group,scale):
    # PowerPoint scales group geometry but leaves explicit font sizes in physical points.
    missing=0
    for sh in group.iter(P+'sp'):
        if sh.find(P+'txBody') is None:continue
        for r in sh.iter(A+'r'):
            pr=r.find(A+'rPr')
            if pr is None or not pr.get('sz'):missing+=1
        for n in sh.iter():
            if n.tag in (A+'rPr',A+'defRPr',A+'endParaRPr') and n.get('sz'):
                value=round(int(n.get('sz'))*scale)
                if value<100 or value>40000:raise ValueError('Resized type falls outside 1..400 pt')
                n.set('sz',str(value))
            elif n.tag==A+'spcPts' and n.get('val'): n.set('val',str(round(int(n.get('val'))*scale)))
            elif n.tag==A+'bodyPr':
                for k in ('lIns','rIns','tIns','bIns'):
                    if n.get(k): n.set(k,str(round(int(n.get(k))*scale)))
    return missing


def reflow(files,inv,slide,args):
    root=ET.fromstring(files[slide['part']])
    groups=topgroups(root.find(P+'cSld/'+P+'spTree'))
    panels=index_panels(slide)
    order=args.order or list(panels)
    if not order or len(set(order))!=len(order):raise ValueError('Select unique panels')
    grid={'rows':args.grid[0],'columns':args.grid[1],'margins_pt':args.margins,'gaps_pt':args.gaps}
    boxes=grid_boxes(inv['slide_size_pt'],len(order),grid)
    selected=[]
    for pid in order:
        lineage=panels[pid]['groups']
        if not lineage or lineage[0] not in groups:raise ValueError('Group panel before reflow: '+pid)
        selected.append(lineage[0])
    if len(set(selected))!=len(selected):raise ValueError('Multiple panels share a single parent')
    notes=[]
    for name,cell in zip(selected,boxes):
        xf=groups[name]; box=rect(xf)
        new=fit(cell,box[2:])
        if not args.resize:
            if box[2]>cell[2]+.01 or box[3]>cell[3]+.01:
                raise ValueError(f'{name}: original group exceeds grid slot. Increase canvas space or choose --resize')
            new=[cell[0]+(cell[2]-box[2])/2,cell[1]+(cell[3]-box[3])/2,*box[2:]]
        unscaled=0
        # Fit the intact group inside the largest clear part of a cell when shared labels cross it.
        blockers=[o for o in slide['objects'] if (not o['groups'] or o['groups'][0] not in selected)
                  and o['box_pt'] and overlap(cell,o['box_pt'])]
        if any(overlap(new,o['box_pt']) for o in blockers):
            cx,cy,cw,ch=cell
            options=[]
            for o in blockers:
                x,y,w,h=o['box_pt']
                for subcell in ([cx,cy,cw,y-2-cy],[cx,y+h+2,cw,cy+ch-y-h-2],
                                [cx,cy,x-2-cx,ch],[x+w+2,cy,cx+cw-x-w-2,ch]):
                    if min(subcell[2:])<=0:continue
                    alt=fit(subcell,box[2:])
                    if not args.resize:
                        if alt[2]<box[2]-.01:continue
                        alt=[subcell[0]+(subcell[2]-box[2])/2,subcell[1]+(subcell[3]-box[3])/2,*box[2:]]
                    if not any(overlap(alt,z['box_pt']) for z in blockers):options.append(alt)
            if options:new=max(options,key=lambda b:b[2])
        if args.resize:
            unscaled=resize_labels(xf.getparent().getparent(),new[2]/box[2])
        x,y,w,h=[str(round(v*UNIT)) for v in new]
        xf.find(A+'off').attrib.update({'x':x,'y':y})
        xf.find(A+'ext').attrib.update({'cx':w,'cy':h})
        blockers=[o['name'] for o in slide['objects'] if (not o['groups'] or o['groups'][0] not in selected)
                  and o['box_pt'] and overlap(new,o['box_pt'])]
        notes.append({'group':name,'before_pt':box,'after_pt':new,'scale':new[2]/box[2],
                      'possible_shared_object_overlaps':blockers,'inherited_font_runs_to_review':unscaled})
    files[slide['part']]=xml(root)
    return notes


def one_target(o,role):
    refs=[o['ole']] if role=='ole' else o['images']
    if len(refs)!=1 or refs[0].get('external',True):
        raise ValueError(f'{o["name"]}: need one embedded {role}')
    return refs[0]['target']


def ctype(z,part):
    root=ET.fromstring(z.read('[Content_Types].xml'))
    target=next((n for n in root.findall(CT+'Override') if n.get('PartName')=='/'+part),None)
    if target is None:
        target=next((n for n in root.findall(CT+'Default') if n.get('Extension','').lower()==part.split('.')[-1].lower()),None)
    if target is None:raise ValueError('Missing part content type: '+part)
    return target.get('ContentType')


def native(data):
    if not data.startswith(OLE) or not all(n.encode('utf-16-le') in data for n in ('Contents','\x02OlePres000')):
        raise ValueError('Donor must be a native PowerPoint-pasted Origin object including its presentation stream')


def single_owner(z,part,expected,object_name):
    owners=[]
    for fname in z.namelist():
        if not fname.endswith('.rels') or '/_rels/' not in fname:continue
        base,name=fname.rsplit('/_rels/',1)
        owner=base+'/'+name[:-5]
        for rid,r in relationships(z,owner).items():
            if r['target']==part and not r['external']:owners.append((owner,rid))
    if len(owners)!=1 or owners[0][0]!=expected:raise ValueError('Shared or ambiguous part: '+part)
    rid=owners[0][1]
    root=ET.fromstring(z.read(expected))
    # Allow Choice/Fallback references within this object only.
    uses=[n for n in root.iter() if rid in [n.get(R+'id'),n.get(R+'embed')]]
    if not uses:raise ValueError('No in-slide relationship for '+part)
    for n in uses:
        frame=next((a for a in n.iterancestors() if a.tag==P+'graphicFrame'),None)
        if frame is None or frame.find('.//'+P+'cNvPr').get('name')!=object_name:
            raise ValueError('Part is also used outside target graphicFrame: '+part)
    return rid

def replace(files,inv,slide,args):
    donor=inspect(args.donor)
    dst=index_panels(slide)
    src=index_panels(donor['slides'][args.donor_slide-1])
    changes=[]
    seen=set()
    with ZipFile(args.source) as orig, ZipFile(args.donor) as z:
        for pair in args.panel:
            old,_,new=pair.partition('=')
            if old in seen:raise ValueError('Duplicate target '+old)
            seen.add(old)
            a,b=dst[old],src[new or old]
            if a['ole']['prog_id']!=b['ole']['prog_id'] or b['ole']['prog_id']!='Origin95.Graph':
                raise ValueError('Use a compatible Origin graph')
            if any(o['rotation_deg'] or not o['box_pt'] for o in (a,b)):
                raise ValueError('Verify rotated or unmeasured graphs manually')
            aw,ah=a['box_pt'][2:];bw,bh=b['box_pt'][2:]
            if abs(aw/ah/(bw/bh)-1)>.003:raise ValueError(f'{old}: different native aspect ratio')
            dest=one_target(a,'ole')
            single_owner(orig,dest,slide['part'],a['name'])
            data=z.read(one_target(b,'ole'))
            native(data)
            files[dest]=data
            target=one_target(a,'preview')
            ref=one_target(b,'preview')
            rid=single_owner(orig,target,slide['part'],a['name'])
            mime=ctype(z,ref)
            if ctype(orig,target)!=mime:
                # Preserve the old resource, allocate a new private preview and retarget just its image relationship.
                newname='ppt/media/origin_'+hashlib.sha256((target+ref).encode()+z.read(ref)).hexdigest()[:20]+Path(ref).suffix
                if newname in files:raise ValueError('Preview name occupied')
                rel=ridpart(slide['part']); tree=ET.fromstring(files[rel])
                entry,=[r for r in tree if r.get('Id')==rid]
                entry.set('Target',posixpath.relpath(newname,posixpath.dirname(slide['part'])))
                files[rel]=xml(tree)
                ct=ET.fromstring(files['[Content_Types].xml'])
                ET.SubElement(ct,CT+'Override',PartName='/'+newname,ContentType=mime)
                files['[Content_Types].xml']=xml(ct)
                target=newname
            files[target]=z.read(ref)
            changes.append(dict(panel=old,source_panel=new or old,ole=dest,preview=target,
                                sha256=hashlib.sha256(data).hexdigest(),preview_sha256=hashlib.sha256(files[target]).hexdigest()))
    return changes


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('action',choices=('capture','replace','reflow'))
    ap.add_argument('--source',type=Path,required=True)
    ap.add_argument('--output',type=Path,required=True)
    ap.add_argument('--slide',type=int,default=1)
    ap.add_argument('--style-profile',type=Path)
    ap.add_argument('--compiled',type=Path)
    ap.add_argument('--donor',type=Path)
    ap.add_argument('--donor-slide',type=int,default=1)
    ap.add_argument('--panel',action='append',help='target or target=donor')
    ap.add_argument('--grid',type=int,nargs=2,metavar=('ROWS','COLS'))
    ap.add_argument('--gaps',type=float,nargs=2,default=[12,12])
    ap.add_argument('--margins',type=float,nargs=4,default=[18]*4)
    ap.add_argument('--order',nargs='+')
    ap.add_argument('--resize',action='store_true')
    args=ap.parse_args()
    if args.source.suffix.lower()!='.pptx':ap.error('Expected an existing PPTX')
    if args.output.exists():raise FileExistsError(args.output)
    inv=inspect(args.source)
    if not 1<=args.slide<=len(inv['slides']) or args.donor_slide<1:ap.error('Invalid slide number')
    slide=inv['slides'][args.slide-1]
    if args.action=='capture':
        if args.output.suffix.lower()!='.json':ap.error('Capture requires a .json output')
        return capture(inv,slide,args)
    if args.output.suffix.lower()!='.pptx':ap.error('Choose a new .pptx destination')
    report=args.output.with_suffix('.revision.json')
    if report.exists():raise FileExistsError(report)
    with ZipFile(args.source) as z:
        infos=z.infolist()
        before={i.filename:z.read(i) for i in infos}
        if len(infos)!=len(before):raise ValueError('Duplicate part names')
    files=before.copy()
    if args.action=='replace':
        if not args.panel or not args.donor:ap.error('Specify --donor and --panel')
        notes=replace(files,inv,slide,args)
        allowed={ridpart(slide['part']),'[Content_Types].xml'}|{v[k] for v in notes for k in ('ole','preview')}
    else:
        if not args.grid:ap.error('Supply --grid ROWS COLS')
        notes=reflow(files,inv,slide,args)
        allowed={slide['part']}
    changed=sorted(k for k in files if files[k]!=before.get(k))
    if not set(changed)<=allowed:raise ValueError('Unexpected change outside target parts')
    args.output.parent.mkdir(parents=True,exist_ok=True)
    with ZipFile(args.output,'x',ZIP_DEFLATED) as z:
        for i in infos:z.writestr(i,files[i.filename])
        for name in sorted(files.keys()-before.keys()):z.writestr(name,files[name])
    with ZipFile(args.output) as z:
        if any(z.read(k)!=v for k,v in files.items()):raise ValueError('Part verification failed')
    after=inspect(args.output)
    if args.action=='replace':
        index=index_panels(after['slides'][args.slide-1])
        for v in notes:
            o=index[v['panel']]
            if one_target(o,'ole')!=v['ole'] or one_target(o,'preview')!=v['preview']:raise ValueError('Changed relationship lost')
    save_json(report,dict(action=args.action,source_sha256=inv['sha256'],output_sha256=after['sha256'],
                          slide=args.slide,changes=notes,changed_parts=changed,untouched_parts_identical=True,
                          activation_edit_return='not_tested'))
    print(json.dumps(dict(action=args.action,panels=len(notes),changed_parts=changed)))

if __name__=='__main__':main()
