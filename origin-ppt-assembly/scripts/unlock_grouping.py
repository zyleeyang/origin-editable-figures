"""Inspect or clear accidental noGrp locks on ordinary slide objects.

Patch only the true attribute values in XML start tags. Preserve XML namespaces,
formatting, OLE binaries, relationships, and all other ZIP entry payloads.
Placeholders and masters/layouts are excluded; their grouping rules differ.
"""
import argparse
import json
from pathlib import Path
import re
from xml.parsers import expat
from zipfile import ZipFile

P = 'http://schemas.openxmlformats.org/presentationml/2006/main}'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main}'
SHAPES = {P + n for n in ('sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp')}
LOCKS = {A + n for n in ('spLocks', 'picLocks', 'graphicFrameLocks',
                         'grpSpLocks', 'cxnSpLocks')}
NO_GROUP = re.compile(rb'''(?<![\w:.-])noGrp\s*=\s*(["'])(1|true)\1''')
SLIDE = re.compile(r'ppt/slides/slide\d+\.xml')


def patch_slide(data):
    parser = expat.ParserCreate(namespace_separator='}')
    owners, changes = [], []
    depth = 0

    def start(name, attrs):
        nonlocal depth
        depth += 1
        if name in SHAPES:
            owners.append({'depth': depth, 'placeholder': False, 'changes': []})
        if name == P + 'ph' and owners:
            owners[-1]['placeholder'] = True
        if name not in LOCKS or attrs.get('noGrp', '').strip() not in ('1', 'true'):
            return
        if not owners:
            raise ValueError('Grouping lock without an owning slide object')
        pos = parser.CurrentByteIndex
        end, quote = pos, None
        while end < len(data):
            char = data[end]
            if quote is not None:
                if char == quote:
                    quote = None
            elif char in (34, 39):
                quote = char
            elif char == 62:
                break
            end += 1
        matches = list(NO_GROUP.finditer(data[pos:end + 1]))
        if len(matches) != 1:
            raise ValueError('Cannot safely locate noGrp in the original XML bytes')
        a, b = matches[0].span(2)
        owners[-1]['changes'].append((pos + a, pos + b))

    def finish(name):
        nonlocal depth
        if owners and owners[-1]['depth'] == depth:
            owner = owners.pop()
            if not owner['placeholder']:
                changes.extend(owner['changes'])
        depth -= 1

    parser.StartElementHandler = start
    parser.EndElementHandler = finish
    parser.Parse(data, True)
    patched = data
    for a, b in sorted(changes, reverse=True):
        patched = patched[:a] + b'0' + patched[b:]
    if changes:
        expat.ParserCreate(namespace_separator='}').Parse(patched, True)
    return patched, len(changes)


def unlocked_package(source):
    with ZipFile(source) as archive:
        if archive.testzip() is not None:
            raise ValueError('Input ZIP failed CRC validation')
        infos = archive.infolist()
        if len({i.filename for i in infos}) != len(infos):
            raise ValueError('Duplicate ZIP entries are not supported')
        payloads, counts = {}, {}
        for info in infos:
            data = archive.read(info)
            if SLIDE.fullmatch(info.filename):
                data, count = patch_slide(data)
                if count:
                    counts[info.filename] = count
            payloads[info.filename] = data
        return infos, payloads, archive.comment, counts


def unlock_package(source, output):
    source, output = Path(source).resolve(), Path(output).resolve()
    if source == output:
        raise ValueError('Use a separate output path; the source stays intact')
    if output.exists():
        raise FileExistsError(output)
    infos, payloads, comment, counts = unlocked_package(source)
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output, 'x') as archive:
        archive.comment = comment
        for info in infos:
            archive.writestr(info, payloads[info.filename])
    _, _, _, remaining = unlocked_package(output)
    if remaining:
        raise RuntimeError('Grouping locks remain after repair')
    return counts


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source', type=Path)
    mode = ap.add_mutually_exclusive_group(required=True)
    mode.add_argument('--output', type=Path)
    mode.add_argument('--check', action='store_true', help='Exit 1 if ordinary objects still have noGrp=true')
    args = ap.parse_args()
    if args.check:
        _, _, _, counts = unlocked_package(args.source)
    else:
        counts = unlock_package(args.source, args.output)
    print(json.dumps({'source': str(args.source), 'output': str(args.output) if args.output else None,
                      'mode': 'check' if args.check else 'repair',
                      'grouping_locks': sum(counts.values()), 'by_part': counts}, ensure_ascii=False))
    if args.check and counts:
        raise SystemExit(1)


if __name__ == '__main__':
    main()
