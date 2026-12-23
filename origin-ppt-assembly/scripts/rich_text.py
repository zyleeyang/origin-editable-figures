"""Convert named formula runs to editable DrawingML text without disturbing other shapes."""
import argparse
import copy
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile
sys.path.insert(0,str(Path(__file__).resolve().parent))
from unlock_grouping import unlocked_package

P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'


def render(data, targets):
    from lxml import etree as ET
    root=ET.fromstring(data)
    found=set()
    for shape in root.iter(P+'sp'):
        nv=shape.find(P+'nvSpPr/'+P+'cNvPr')
        name=nv.get('name') if nv is not None else None
        if name not in targets:continue
        if name in found:raise ValueError('Duplicate text shape '+name)
        spec=targets[name]
        pars=shape.findall(P+'txBody/'+A+'p')
        if len(pars)!=1:raise ValueError('Use a single paragraph for rich labels: '+name)
        p=pars[0]
        default=p.find(A+'r/'+A+'rPr')
        for n in list(p):
            if n.tag in (A+'r',A+'br',A+'fld'):p.remove(n)
        for run in spec['runs']:
            if any(c in run['text'] for c in '\r\n'):raise ValueError('Use separate shapes for multiline runs')
            node=ET.Element(A+'r')
            pr=copy.deepcopy(default) if default is not None else ET.Element(A+'rPr')
            script=run.get('script','normal')
            pr.set('baseline',{'super':'30000','sub':'-25000','normal':'0'}[script])
            size=run.get('font_pt',spec['font_pt']*(.75 if script!='normal' else 1))
            if not 1<=size<=400:raise ValueError('Invalid run font size')
            pr.set('sz',str(round(100*size)))
            for key,attr in [('bold','b'),('italic','i')]:
                pr.set(attr,'1' if run.get(key,spec.get(key,False)) else '0')
            if 'color' in run:
                val=run['color'].lstrip('#')
                if not re.fullmatch('[0-9A-Fa-f]{6}',val):raise ValueError('Use #RRGGBB')
                for ch in list(pr):
                    if ch.tag in [A+t for t in ('noFill','solidFill','gradFill','pattFill','blipFill','grpFill')]:
                        pr.remove(ch)
                fill=ET.Element(A+'solidFill')
                ET.SubElement(fill,A+'srgbClr',val=val.upper())
                pr.insert(int(pr.find(A+'ln') is not None),fill)
            if 'font_family' in run or default is None:
                face=pr.find(A+'latin')
                if face is None:
                    face=ET.Element(A+'latin')
                    pos=next((i for i,x in enumerate(pr) if x.tag in [A+t for t in ('ea','cs','sym','hlinkClick','extLst')]),len(pr))
                    pr.insert(pos,face)
                face.set('typeface',run.get('font_family',spec['font_family']))
            node.append(pr)
            ET.SubElement(node,A+'t').text=run['text']
            end=p.find(A+'endParaRPr')
            if end is None:p.append(node)
            else:end.addprevious(node)
        found.add(name)
    if set(targets)!=found:raise ValueError('Missing formula shapes '+str(set(targets)-found))
    return ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)


def main():
    ap=argparse.ArgumentParser()
    ap.add_argument('source',type=Path)
    ap.add_argument('--output',type=Path,required=True)
    ap.add_argument('--spec',type=Path,required=True)
    args=ap.parse_args()
    texts=json.loads(args.spec.read_text('utf-8-sig'))['texts']
    targets={t['name']:t for t in texts if t.get('runs')}
    infos,payload,comment,counts=unlocked_package(args.source)
    slide='ppt/slides/slide1.xml'
    if targets:payload[slide]=render(payload[slide],targets)
    with ZipFile(args.output,'x') as z:
        z.comment=comment
        for item in infos:z.writestr(item,payload[item.filename])
    if unlocked_package(args.output)[3]:raise RuntimeError('Unexpected noGrp')
    print(json.dumps({'unlocked':counts,'rich_labels':len(targets)}))

if __name__=='__main__':main()
