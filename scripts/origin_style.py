"""Export or apply selected native Origin styles, keeping all data and user edits outside the patch."""
import argparse
import copy
import json
import math
import re
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
from origin_session import OwnedOrigin
from extract_graph_pages import plot_binding, worksheet_state, sha256
from native_checks import axes, labels, matrices

AXIS = {'label.pt','label.font','thickness','tickLength'}
PLOT = {'color','marker_diameter','curve_width','symbol_kind','transparency'}


def load(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def save(path, doc):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('x', encoding='utf8') as f:
        json.dump(doc, f, ensure_ascii=False, indent=2, allow_nan=False)


def group_colors(profile, groups):
    """For data-driven RGB columns, map by group name, never by row position."""
    colors = profile['groups']['colors']
    return [colors[str(g)] for g in groups]


def snapshot(op, layer, group_names):
    layer.activate()
    plots = [plot_binding(op, p) for p in layer.plot_list()]
    if group_names and (len(group_names) != len(plots) or len(set(group_names)) != len(group_names)):
        raise ValueError('Supply one unique group name per plot or omit --groups')
    for i, item in enumerate(plots):
        item['group'] = group_names[i] if group_names else None
    return dict(axes=axes(layer), labels=labels(layer), plots=plots,
                show_frame=layer.get_int('showFrame'))


def export_profile(state, source, graph, layer):
    colors = {p['group']:p['appearance']['color'] for p in state['plots']
              if p['group'] and 'color' in p['appearance']}
    return dict(schema_version=2, origin=state,
                basis=dict(source=source.name, sha256=sha256(source), graph=graph, layer=layer),
                groups=dict(order=list(colors),colors=colors))


def from_profile(profile, target):
    src = profile['origin']
    patch = {'axes':{}, 'labels':{}, 'plots':{}, 'show_frame':src['show_frame']}
    for a, values in src['axes'].items():
        patch['axes'][a] = {k:v for k,v in values.items() if k in AXIS and v is not None}
    for name, values in src['labels'].items():
        if name in target['labels']:
            patch['labels'][name] = {k:v for k,v in values.items() if v is not None}
    src_groups = {p['group']:p for p in src['plots'] if p.get('group')}
    if not src_groups and len(src['plots']) != len(target['plots']):
        raise ValueError('Plot counts differ; match by group name or use a targeted patch')
    for i, t in enumerate(target['plots']):
        if src_groups:
            if t['group'] not in src_groups:
                raise ValueError('Use --groups to match exported group names')
            s = src_groups[t['group']]
        else:
            s = src['plots'][i]
            if len(src['plots']) > 1 and s['dataset'] != t['dataset']:
                raise ValueError('Plot order is ambiguous. Use named groups on both graphs')
        if t['type_id'] != s['type_id']:
            raise ValueError('Reference and destination plot types differ')
        if t['type_id'] not in (200,201,202,203,215,231,233):
            continue
        change = {k:v for k,v in s['appearance'].items()
                  if k in PLOT and v is not None and k in t['appearance']}
        if t['group'] in profile.get('groups',{}).get('colors',{}) and 'color' in change:
            change['color'] = profile['groups']['colors'][t['group']]
        patch['plots'][str(i+1)] = change
    return patch


def from_compiled(compiled, panel_id, target):
    panel, = [p for p in compiled['panels'] if p['id'] == panel_id]
    patch = {'axes':{'x':{},'y':{}},'plots':{}}
    for key,value in panel['origin_style_pt'].items():
        if key in ('axis_width','tick_length'):
            for a in patch['axes'].values():
                a['thickness' if key=='axis_width' else 'tickLength'] = value
            continue
        types = {'marker_diameter':(201,202),'curve_width':(200,202),'errorbar_width':(231,233)}[key]
        eligible = [i for i,t in enumerate(target['plots'],1) if t['type_id'] in types]
        indexes = panel.get('style_targets',{}).get(key, eligible if len(eligible)==1 else [])
        if not indexes or not set(indexes).issubset(eligible):
            raise ValueError('Set explicit 1-based style_targets for '+key)
        for i in indexes:
            patch['plots'].setdefault(str(i),{})['curve_width' if key=='errorbar_width' else key]=value
    return patch


def positive(v, name):
    if type(v) not in (int,float) or not math.isfinite(v) or v <= 0:
        raise ValueError(f'{name} needs a finite positive value')
    return v


def apply(layer, state, patch, protected):
    if set(patch)-{'axes','plots','labels','show_frame'}:
        raise ValueError('Unexpected patch fields')
    if 'show_frame' in patch:
        if patch['show_frame'] not in (0,1): raise ValueError('show_frame must be 0 or 1')
        layer.set_int('showFrame',patch['show_frame'])
    for a, values in patch.get('axes',{}).items():
        if a not in ('x','y') or set(values)-AXIS: raise ValueError('Unsupported axis style')
        for k,v in values.items():
            if state['axes'][a][k] != v:
                layer.set_float(a+'.'+k,positive(v,k))
    for name,values in patch.get('labels',{}).items():
        if name not in state['labels'] or set(values)-{'font','fsize','color'}:
            raise ValueError('Unsupported or missing axis title or legend')
        for k,v in values.items():
            if state['labels'][name][k] != v:
                layer.label(name).set_float(k,positive(v,k))
    plots = layer.plot_list()
    for idx, values in patch.get('plots',{}).items():
        if not str(idx).isdigit() or not 1<=int(idx)<=len(plots):
            raise ValueError('Plot indices start at 1')
        i = int(idx)-1
        p, current = plots[i], state['plots'][i]['appearance']
        for k,v in values.items():
            if k not in PLOT or k not in current or current[k] is None:
                raise ValueError(f'Plot {idx}: unsupported or mapped {k}')
            if current[k] == v: continue
            if k in protected or f'{idx}.{k}' in protected:
                raise ValueError(f'Plot {idx}: cannot change protected {k}')
            if k=='color':
                if not re.fullmatch(r'#[0-9a-fA-F]{6}',v): raise ValueError('Use #RRGGBB')
                p.color=v
            elif k=='marker_diameter':
                if not 0 < current[k] < 1000: raise ValueError('Variable or hidden symbol')
                p.symbol_size=positive(v,k)
            elif k=='curve_width':
                if not 0 < current[k] < 1000: raise ValueError('Variable or hidden line')
                p.set_cmd(f'-wp {positive(v,k)}')
            elif k=='symbol_kind':
                if not isinstance(v,(int,float)) or not float(v).is_integer() or not (0 <= v < 1000):
                    raise ValueError('Symbol kind must be a native code')
                p.symbol_kind=int(v)
            elif k=='transparency':
                if not 0<=v<=100:raise ValueError('Invalid transparency')
                p.transparency=v


def verify(before, after, patch):
    """Compare the saved result with the target, permitting Origin's width quantization."""
    expected=copy.deepcopy(before)
    if 'show_frame' in patch: expected['show_frame']=patch['show_frame']
    for category in ('axes','labels','plots'):
        for name,values in patch.get(category,{}).items():
            if category=='plots':
                left=expected['plots'][int(name)-1]['appearance']
                right=after['plots'][int(name)-1]['appearance']
            else:
                left=expected[category][name]
                right=after[category][name]
            for k,want in values.items():
                actual=right.get(k)
                if k=='color' and category=='plots':
                    if actual!=want.upper():raise ValueError(f'{name}: expected {want}, got {actual}')
                    left['color_code']=right['color_code']
                else:
                    tol=.051 if k in ('thickness','curve_width','marker_diameter','tickLength','label.pt','fsize') else .00001
                    if actual is None or not math.isclose(actual,want,abs_tol=tol):
                        raise ValueError(f'{category}.{name}.{k}: expected {want}, got {actual}')
                left[k]=actual
    if expected!=after:
        raise ValueError('Untargeted binding, range, or style changed after save')

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('action',choices=['capture','apply'])
    ap.add_argument('--source',type=Path,required=True)
    ap.add_argument('--graph',required=True)
    ap.add_argument('--layer',type=int,default=1)
    ap.add_argument('--output',type=Path,required=True)
    ap.add_argument('--groups',nargs='+')
    ap.add_argument('--protect',nargs='*',default=[])
    ap.add_argument('--dependency-path',type=Path)
    ap.add_argument('--panel')
    group=ap.add_mutually_exclusive_group()
    for flag in ['--profile','--patch','--compiled']: group.add_argument(flag,type=Path)
    args=ap.parse_args()
    if args.dependency_path:sys.path.insert(0,str(args.dependency_path.resolve()))
    import originpro as op
    import pandas as pd
    source=args.source.resolve(strict=True)
    dest=args.output.resolve()
    capture=args.action=='capture'
    if dest.suffix.lower()!=('.json' if capture else '.opju'):ap.error('Expected .json for capture or .opju for apply')
    if not capture and not (args.profile or args.patch or args.compiled):ap.error('Choose --profile, --patch or --compiled')
    if args.compiled and not args.panel:ap.error('Supply --panel')
    report_path=dest.with_suffix(dest.suffix+'.verification.json')
    if dest.exists() or report_path.exists():raise FileExistsError(dest)
    dest.parent.mkdir(parents=True,exist_ok=True)
    report={'source_sha256':sha256(source),'graph':args.graph,'layer':args.layer}
    def open_layer(path):
        op.new()
        if not op.open(str(path)): raise ValueError(path)
        g=op.find_graph(args.graph)
        if not g or not 1<=args.layer<=len(g):raise ValueError('Graph or layer not found')
        g.activate()
        return g[args.layer-1]
    with OwnedOrigin(op,report=report,report_path=report_path):
        layer=open_layer(source)
        before=snapshot(op,layer,args.groups)
        if capture:
            save(dest,export_profile(before,source,args.graph,args.layer))
        else:
            tables=worksheet_state(op)
            data=matrices(op)
            if args.profile: patch=from_profile(load(args.profile),before)
            elif args.patch: patch=load(args.patch)
            else:
                compiled=load(args.compiled)
                panel,=[p for p in compiled['panels'] if p['id']==args.panel]
                if panel['graph_name']!=args.graph or Path(panel['prepared_opju']).resolve()!=source:
                    raise ValueError('Panel does not match source file and graph')
                patch=from_compiled(compiled,args.panel,before)
            report['requested']=patch
            layer.activate()
            apply(layer,before,patch,set(args.protect))
            if not op.save(str(dest)):raise RuntimeError('Save failed')
            after=snapshot(op,open_layer(dest),args.groups)
            verify(before,after,patch)
            restored=worksheet_state(op)
            if restored.keys()!=tables.keys() or data!=matrices(op):raise ValueError('Data inventory or matrix values changed')
            for key,df in tables.items():pd.testing.assert_frame_equal(df,restored[key],check_exact=True)
            report.update(reopened=True,values_verified=True,actual=after,matrices=data)
        if sha256(source)!=report['source_sha256']:raise ValueError('Source changed')
    print(json.dumps(dict(action=args.action,output=str(dest),report=str(report_path)),ensure_ascii=False))

if __name__=='__main__':
    main()
