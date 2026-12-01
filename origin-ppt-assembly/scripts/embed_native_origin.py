"""Create native Origin OLE through visible Copy Page and PowerPoint PasteSpecial.

For a new, single-slide text-layer deck. Does not update an existing assembly.
Activation and edit-return verification must run in a separate process.
"""
import argparse
import hashlib
import io
import json
import math
from pathlib import Path
import site
import sys
import subprocess
import time
import xml.etree.ElementTree as ET
from zipfile import ZipFile,ZIP_DEFLATED
from unlock_grouping import patch_slide

def group_native_parts(source,output,panels):
    ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
    for k,v in ns.items():ET.register_namespace(k,v)
    def elem(tag,attrs=None):
        k,n=tag.split(':');return ET.Element('{'+ns[k]+'}'+n,attrs or {})
    with ZipFile(source) as z:files={n:z.read(n) for n in z.namelist()}
    namespace_map=dict(item for _,item in ET.iterparse(io.BytesIO(files['ppt/slides/slide1.xml']),events=['start-ns']))
    for prefix,uri in namespace_map.items():ET.register_namespace(prefix,uri)
    root=ET.fromstring(files['ppt/slides/slide1.xml']);tree=root.find('p:cSld/p:spTree',ns)
    shape_id=max(int(n.get('id')) for n in root.findall('.//p:cNvPr',ns))
    for panel in panels:
        prefix='panel:'+panel['id']+':'
        selected=[];boxes=[]
        for s in list(tree):
            nv=s.find('.//p:cNvPr',ns)
            if nv is None or not nv.get('name','').startswith(prefix):continue
            xfrm=s.find('p:spPr/a:xfrm',ns)
            if xfrm is None:xfrm=s.find('p:xfrm',ns)
            if xfrm is None:raise ValueError('Missing panel geometry')
            off=xfrm.find('a:off',ns);ext=xfrm.find('a:ext',ns)
            boxes.append([int(off.get('x')),int(off.get('y')),int(ext.get('cx')),int(ext.get('cy'))]);selected.append(s)
        if len(selected)<2:continue
        x=min(b[0] for b in boxes);y=min(b[1] for b in boxes)
        w=max(b[0]+b[2] for b in boxes)-x;h=max(b[1]+b[3] for b in boxes)-y
        group=elem('p:grpSp');nv=elem('p:nvGrpSpPr');shape_id+=1
        nv.extend([elem('p:cNvPr',{'id':str(shape_id),'name':'panel:'+panel['id']}),elem('p:cNvGrpSpPr'),elem('p:nvPr')]);group.append(nv)
        prop=elem('p:grpSpPr');xf=elem('a:xfrm')
        for tag,attrs in [('a:off',{'x':x,'y':y}),('a:ext',{'cx':w,'cy':h}),('a:chOff',{'x':x,'y':y}),('a:chExt',{'cx':w,'cy':h})]:xf.append(elem(tag,{k:str(v) for k,v in attrs.items()}))
        prop.append(xf);group.append(prop)
        # Retain the z-position of the frontmost member. Shared legends and
        # titles above it stay above the group; child order stays back to front.
        tree.insert(list(tree).index(selected[-1]), group)
        for shape in selected:
            tree.remove(shape)
            group.append(shape)
    # ElementTree drops prefixes used only by mc:Choice Requires, notably VML.
    # Preserve those declarations; otherwise native PowerPoint rejects the deck.
    encoded=ET.tostring(root,encoding='utf-8')
    for n in root.iter():
        for attr,value in n.attrib.items():
            if attr.rsplit('}',1)[-1] in ('Requires','Ignorable','PreserveAttributes','PreserveElements','ProcessContent'):
                for item in value.split():
                    prefix=item.split(':')[0]
                    if prefix in namespace_map and ('xmlns:'+prefix+'=').encode() not in encoded:
                        root.set('xmlns:'+prefix,namespace_map[prefix])
    # Retain noChangeAspect and other unrelated locks, but never ship accidental
    # noGrp on ordinary panel objects, including those already nested in a group.
    files['ppt/slides/slide1.xml'],_=patch_slide(ET.tostring(root,encoding='utf-8',xml_declaration=True))
    with ZipFile(output,'x',ZIP_DEFLATED) as z:
        for n,data in files.items():z.writestr(n,data)

def native_page_size(shape, expected, panel_id):
    """Recover the unscaled OLE extent, even if PowerPoint fitted it on paste."""
    shape.LockAspectRatio = 0
    shape.ScaleWidth(1.0, -1)
    shape.ScaleHeight(1.0, -1)
    actual = [shape.Width, shape.Height]
    if len(expected) != 2 or any(not math.isfinite(n) or n <= 0 for n in (*actual, *expected)):
        raise ValueError(f'{panel_id}: invalid native or source page size: {actual}, {expected}')
    if not all(math.isclose(a, b, rel_tol=0.001, abs_tol=0.25) for a, b in zip(actual, expected)):
        raise ValueError(f'{panel_id}: native OLE is {actual} pt; source page is {expected} pt. Check the copy area.')
    return actual

def paste_graph_page(graph, shapes):
    """Paste only a fresh native copy; retry once if Office cannot see it yet."""
    import pythoncom
    import win32clipboard

    count = shapes.Count
    last_error = None
    for attempt in range(2):
        if attempt:
            graph.activate()
            graph.lt_exec('sec -p 0.25;')
        previous = win32clipboard.GetClipboardSequenceNumber()
        graph.copy_page('OLE')
        deadline = time.monotonic() + 1.5
        while time.monotonic() < deadline:
            pythoncom.PumpWaitingMessages()
            if win32clipboard.GetClipboardSequenceNumber() != previous:
                try:
                    pasted = shapes.PasteSpecial(10)
                except pythoncom.com_error as exc:
                    # PowerPoint's "specified data type is unavailable" on a
                    # delayed copy. Other errors and partial pastes must surface.
                    if not exc.excepinfo or exc.excepinfo[5] != -2147188160 or shapes.Count != count:
                        raise
                    last_error = exc
                    break
                return pasted.Item(1)
            time.sleep(0.05)
    raise RuntimeError(f'{graph.name}: two native copies did not provide a fresh OLE object to PowerPoint. '
                       'Check that the Windows desktop clipboard is accessible.') from last_error

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('compiled',type=Path)
    ap.add_argument('--base-deck',type=Path,required=True)
    ap.add_argument('--output',type=Path,required=True)
    ap.add_argument('--origin-dependency-path',type=Path)
    ap.add_argument('--dependency-path',type=Path)
    ap.add_argument('--page-copy-closeness',type=int,default=2,help='Full-page mode measured on this Origin 2026 installation; verify geometry on other versions')
    args=ap.parse_args()
    if args.dependency_path:site.addsitedir(str(args.dependency_path.resolve()))
    if args.origin_dependency_path:sys.path.insert(0,str(args.origin_dependency_path.resolve()))
    import pythoncom
    import win32com.client
    import originpro as op
    plan=json.loads(args.compiled.read_text(encoding='utf-8-sig'))
    output=args.output.resolve()
    if output.exists():raise FileExistsError(output)
    output.parent.mkdir(parents=True,exist_ok=True)
    # All source paths are relative to the invoking working directory unless absolute.
    sources=[Path(p['prepared_opju']).resolve() for p in plan['panels']]
    for src in sources:
        if not src.is_file():raise FileNotFoundError(src)
    pythoncom.CoInitialize()
    app=win32com.client.Dispatch('PowerPoint.Application');deck=None;records=[];pending_close=None
    try:
        deck=app.Presentations.Open(str(args.base_deck.resolve()),False,True,False)
        if deck.Slides.Count!=1:raise ValueError('Only a new single-slide text layer is supported')
        slide=deck.Slides.Item(1)
        def has_ole(shapes):
            return any(s.Type in (7,10) or (s.Type==6 and has_ole(s.GroupItems)) for s in shapes)
        if has_ole(slide.Shapes):raise ValueError('Base already has OLE; preserve and update the latest assembly separately')
        op.set_show(True)
        for p,source in zip(plan['panels'],sources):
            digest=hashlib.sha256(source.read_bytes()).hexdigest()
            op.new()
            if not op.open(str(source)):raise RuntimeError('Cannot open '+str(source))
            g=op.find_graph(p['graph_name'])
            if not g:raise RuntimeError('Missing graph '+p['graph_name'])
            g.activate();g.lt_exec('win -a;page.savewks=1;page.emo=0;')
            prior=op.lt_float('system.copypage.closeness')
            try:
                op.lt_exec(f'system.copypage.closeness={args.page_copy_closeness};')
                shape = paste_graph_page(g, slide.Shapes)
            finally:op.lt_exec(f'system.copypage.closeness={prior};')
            if shape.Type!=7 or shape.OLEFormat.ProgID!='Origin95.Graph':raise RuntimeError('Native paste did not create Origin OLE')
            native_size = native_page_size(shape, p['source_page_pt'], p['id'])
            x,y,w,h=p['graph_box_pt']
            if abs((shape.Width/shape.Height)/(w/h)-1)>.003:
                raise ValueError(f"Copy extent differs for {p['id']}: native={shape.Width,shape.Height}, target={w,h}")
            shape.Name='panel:'+p['id']+':graph';shape.LockAspectRatio=-1
            shape.Width=w;shape.Left=x;shape.Top=y;shape.ZOrder(1)
            if hashlib.sha256(source.read_bytes()).hexdigest()!=digest:raise RuntimeError('Source changed unexpectedly')
            records.append({'panel':p['id'],'source_sha256':digest,'native_copy_paste':True,
                            'native_page_pt':native_size, 'source_page_pt':p['source_page_pt']})
            print(p['id']+': native OLE inserted',flush=True)
        stage=output.with_name(output.stem+'.native-stage.pptx')
        if stage.exists():raise FileExistsError(stage)
        deck.SaveAs(str(stage),24)
    finally:
        try:
            if deck is not None:
                deck.Saved=True
                try:deck.Close()
                except pythoncom.com_error:pending_close=deck.FullName
        finally:
            # Stop only our independent Origin instance even if PPT Close fails.
            # OriginExt tears down COM; finish a pending close in a fresh process.
            deck=None;app=None;shape=None;slide=None
            op.exit()
        if pending_close:
            closer="""import site,sys
if sys.argv[1]:site.addsitedir(sys.argv[1])
import win32com.client
app=win32com.client.Dispatch('PowerPoint.Application')
for deck in list(app.Presentations):
 if deck.FullName.casefold()==sys.argv[2].casefold():
  deck.Saved=True;deck.Close()
"""
            subprocess.run([sys.executable,'-c',closer,str(args.dependency_path.resolve()) if args.dependency_path else '',pending_close],check=True)
    # Build panel groups after native serialization and clear accidental noGrp
    # on panel objects; leave every native OLE binary untouched.
    group_native_parts(stage,output,plan['panels'])
    output.with_suffix('.native_embedding.json').write_text(json.dumps({
        'output':str(output),'panels':records,'activation_edit_return':'not_tested'
    },ensure_ascii=False,indent=2),encoding='utf-8')

if __name__=='__main__':main()
