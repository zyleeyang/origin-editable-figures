"""Read a PPTX package without changing it; inventory leaf objects and OLE parts.

Coordinates are points. Group transforms are applied for position and size.
Rotated objects retain their unrotated box and explicit rotation flag; this is
an inventory, not a collision detector. Text styles are explicit XML values,
not computed theme/layout inheritance. Does not activate embedded objects.
"""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path, PurePosixPath
import posixpath
import xml.etree.ElementTree as ET
from zipfile import ZipFile

NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'rel': 'http://schemas.openxmlformats.org/package/2006/relationships',
      'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006'}
EMU_PT = 12700


def relationships(z, part):
    p = PurePosixPath(part)
    name = str(p.parent / '_rels' / (p.name + '.rels'))
    if name not in z.namelist():
        return {}
    return {x.get('Id'): {'target': x.get('Target') if x.get('TargetMode') == 'External'
                         else posixpath.normpath(posixpath.join(str(p.parent), x.get('Target'))).lstrip('/'),
                         'external': x.get('TargetMode') == 'External', 'type': x.get('Type')}
            for x in ET.fromstring(z.read(name))}


def children(node):
    for child in node:
        if child.tag == '{%s}AlternateContent' % NS['mc']:
            selected = child.find('mc:Choice', NS)
            if selected is None:
                selected = child.find('mc:Fallback', NS)
            if selected is not None:
                yield from children(selected)
        else:
            yield child


def inspect(source):
    with ZipFile(source) as z:
        pres = ET.fromstring(z.read('ppt/presentation.xml'))
        size = pres.find('p:sldSz', NS)
        report = {'source_name': source.name, 'sha256': hashlib.sha256(source.read_bytes()).hexdigest(),
                  'slide_size_pt': [int(size.get(k)) / EMU_PT for k in ('cx', 'cy')],
                  'notes': ['Explicit text styles only; theme inheritance is not resolved.',
                            'Object boxes do not include rotation or visual whitespace.'], 'slides': []}
        slide_rels = relationships(z, 'ppt/presentation.xml')
        for index, sid in enumerate(pres.findall('p:sldIdLst/p:sldId', NS), 1):
            part = slide_rels[sid.get('{%s}id' % NS['r'])]['target']
            rels = relationships(z, part)
            root = ET.fromstring(z.read(part))
            objects = []

            def walk(parent, transform=(1, 1, 0, 0), groups=(), parent_rotation=0):
                sx, sy, ox, oy = transform
                for node in children(parent):
                    kind = node.tag.rsplit('}', 1)[-1]
                    if kind not in ('grpSp', 'sp', 'pic', 'graphicFrame', 'cxnSp'):
                        continue
                    nv = node.find('.//p:cNvPr', NS)
                    obj_id = nv.get('id') if nv is not None else None
                    name = nv.get('name') if nv is not None else kind
                    xfrm = (node.find('p:grpSpPr/a:xfrm', NS) if kind == 'grpSp' else
                            node.find('p:xfrm', NS) if kind == 'graphicFrame' else
                            node.find('p:spPr/a:xfrm', NS))
                    box, rotation = None, parent_rotation
                    local = transform
                    if xfrm is not None:
                        off, ext = xfrm.find('a:off', NS), xfrm.find('a:ext', NS)
                        rotation += int(xfrm.get('rot', '0')) / 60000
                        if off is not None and ext is not None:
                            x, y = int(off.get('x')), int(off.get('y'))
                            w, h = int(ext.get('cx')), int(ext.get('cy'))
                            box = [round(v / EMU_PT, 3) for v in (ox + sx*x, oy + sy*y, sx*w, sy*h)]
                            if kind == 'grpSp':
                                co, ce = xfrm.find('a:chOff', NS), xfrm.find('a:chExt', NS)
                                if co is not None and ce is not None:
                                    nsx, nsy = sx*w/max(int(ce.get('cx')), 1), sy*h/max(int(ce.get('cy')), 1)
                                    local = (nsx, nsy, ox+sx*x-nsx*int(co.get('x')), oy+sy*y-nsy*int(co.get('y')))
                    if kind == 'grpSp':
                        walk(node, local, groups+(name,), rotation)
                        continue
                    texts = [''.join(t.text or '' for t in p.findall('.//a:t', NS)) for p in node.findall('.//a:p', NS)]
                    runs = []
                    for run in node.findall('.//a:r', NS):
                        rp = run.find('a:rPr', NS)
                        r = {'text': ''.join(t.text or '' for t in run.findall('a:t', NS))}
                        if rp is not None:
                            r.update(rp.attrib)
                            for fam in ('latin', 'ea', 'cs'):
                                f = rp.find('a:'+fam, NS)
                                if f is not None:
                                    r[fam] = f.get('typeface')
                        runs.append(r)
                    ole = node.find('.//p:oleObj', NS)
                    item = {'id': obj_id, 'name': name, 'kind': kind, 'groups': list(groups),
                            'box_pt': box, 'rotation_deg': rotation, 'text': '\n'.join(texts), 'runs': runs}
                    if ole is not None:
                        rel = rels.get(ole.get('{%s}id' % NS['r']), {})
                        item['ole'] = {'prog_id': ole.get('progId'), **rel}
                    blips = node.findall('.//a:blip', NS)
                    item['images'] = [rels.get(b.get('{%s}embed' % NS['r']), {}) for b in blips]
                    objects.append(item)
            walk(root.find('p:cSld/p:spTree', NS))
            report['slides'].append({'slide': index, 'part': part, 'objects': objects,
                                     'counts': dict(Counter('origin_ole' if 'ole' in o and 'origin' in (o['ole']['prog_id'] or '').lower()
                                                            else 'other_ole' if 'ole' in o else o['kind'] for o in objects))})
        return report


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source', type=Path)
    ap.add_argument('--output', type=Path, required=True)
    args = ap.parse_args()
    report = inspect(args.source)
    if args.output.resolve() == args.source.resolve():
        ap.error('Output must differ from source')
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open('x', encoding='utf-8') as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({'slide_size_pt': report['slide_size_pt'],
                      'slides': [{'slide': s['slide'], 'counts': s['counts'],
                                  'texts': [o['text'] for o in s['objects'] if o['text']]}
                                 for s in report['slides']]}, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
