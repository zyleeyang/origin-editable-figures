"""Compile Origin plot rectangles, final-size styles and PPT text anchors.

All geometry uses points (72 pt = 1 inch). Supports ordinary rectangular
single-layer 2D plots with linear/log10 axes, including reversed axes.
This computes a layout; it does not change Origin data or fit models.
"""
import argparse
import copy
import json
import math
from pathlib import Path
import re
import sys
sys.path.insert(0, str(Path(__file__).resolve().parent))
from layout_tools import prepare, inspect_layout


def numbers(values, length, name):
    if len(values) != length or not all(isinstance(x, (float, int)) and math.isfinite(x) for x in values):
        raise ValueError(f'{name}: expected {length} finite numbers')
    return list(values)


def rectangle(value, name):
    b = numbers(value, 4, name)
    if b[2] <= 0 or b[3] <= 0:
        raise ValueError(f'{name}: width and height must be positive')
    return b


def fraction(value, axis):
    limits = numbers(axis['limits'], 2, 'axis limits')
    if limits[0] >= limits[1]:
        raise ValueError('Axis limits must be increasing; use reversed=true to reverse')
    mode = axis.get('scale', 'linear')
    if mode not in ('linear', 'log10'):
        raise ValueError(f'Unsupported axis scale {mode}; supply plot-fraction anchors instead')
    if not math.isfinite(value):
        raise ValueError('Data anchor must be finite')
    if mode == 'log10':
        if min(*limits, value) <= 0:
            raise ValueError('log10 axis requires positive values')
        limits = list(map(math.log10, limits))
        value = math.log10(value)
    f = (value-limits[0])/(limits[1]-limits[0])
    return 1-f if axis.get('reversed', False) else f


def compile_plan(plan, base_dir):
    plan = prepare(plan, base_dir)
    out = {'schema_version': 1, 'canvas_pt': numbers(plan['canvas_pt'], 2, 'canvas_pt'),
           'panels': [], 'texts': [], 'warnings': [], 'font_family': plan.get('font_family', 'Arial')}
    if min(out['canvas_pt']) <= 0:
        raise ValueError('Canvas dimensions must be positive')
    publication_width_mm = plan.get('publication_width_mm', out['canvas_pt'][0]*25.4/72)
    if not isinstance(publication_width_mm, (int, float)) or not math.isfinite(publication_width_mm) or publication_width_mm <= 0:
        raise ValueError('publication_width_mm must be positive')
    pubscale = publication_width_mm*72/25.4/out['canvas_pt'][0]
    out['publication_scale'] = pubscale
    out['publication_width_mm'] = publication_width_mm
    ids, text_ids = set(), set()

    def add_text(spec, name, box):
        if name in text_ids:
            raise ValueError(f'Duplicate text name: {name}')
        text_ids.add(name)
        item = copy.deepcopy(spec)
        item.update(name=name, box_pt=rectangle(box, name))
        # A local canvas size also overrides a document-wide publication size.
        font = spec if any(spec.get(k) is not None for k in ('font_pt', 'font_final_pt')) else plan
        final_size = font.get('font_final_pt')
        size = final_size if final_size is not None else font.get('font_pt', 10)
        if not isinstance(size, (int, float)) or not math.isfinite(size) or size <= 0:
            raise ValueError(f'{name}: font size must be a positive finite number')
        item['font_pt'] = size / pubscale if final_size is not None else size
        item.setdefault('font_family', out['font_family'])
        for k in ('anchor', 'offset_pt', 'size_pt', 'id'):
            item.pop(k, None)
        if "runs" in item:
            runs = item["runs"]
            if not runs or not all(isinstance(r.get('text'),str) and r.get('script','normal') in ('normal','super','sub') for r in runs):
                raise ValueError(f"{name}: invalid rich text")
            plain = ''.join(r['text'] for r in runs)
            if 'text' in item and item['text'] != plain:raise ValueError(f"{name}: text and runs disagree")
            item['text']=plain
        out['texts'].append(item)

    for panel in plan['panels']:
        pid = panel['id']
        tick_policy=panel.get('tick_policy',plan.get('tick_policy','all_ppt'))
        if tick_policy not in ('all_ppt','keep_numeric_ticks'):
            raise ValueError(f'{pid}: unknown tick_policy')
        if not re.fullmatch(r'[A-Za-z0-9_-]+', pid) or pid in ids:
            raise ValueError(f'Invalid or duplicate panel id: {pid}')
        ids.add(pid)
        page = numbers(panel['source_page_pt'], 2, 'source_page_pt')
        if min(page) <= 0:
            raise ValueError('Source page dimensions must be positive')
        src = rectangle(panel['source_plot_rect_pt'], 'source_plot_rect_pt')
        dst = rectangle(panel['plot_rect_pt'], 'plot_rect_pt')
        if src[0] < 0 or src[1] < 0 or src[0]+src[2] > page[0]+.01 or src[1]+src[3] > page[1]+.01:
            raise ValueError(f'{pid}: source plot rectangle must lie inside source page')
        sx, sy = dst[2]/src[2], dst[3]/src[3]
        if abs(sx/sy-1) > 0.002:
            raise ValueError(f'{pid}: nonuniform scale would distort symbols; adjust Origin plot geometry first')
        scale = sx
        graph = [dst[0]-src[0]*scale, dst[1]-src[1]*scale, page[0]*scale, page[1]*scale]
        style = panel.get('style_final_pt', {})
        valid_styles = {'marker_diameter', 'curve_width', 'axis_width', 'errorbar_width', 'tick_length'}
        if set(style)-valid_styles:
            raise ValueError(f'{pid}: unsupported style keys {set(style)-valid_styles}')
        if panel.get('size_encodes_data', False) and 'marker_diameter' in style:
            raise ValueError(f'{pid}: variable symbol sizes encode data; do not replace them with a constant')
        if not all(isinstance(v, (float, int)) and math.isfinite(v) and v > 0 for v in style.values()):
            raise ValueError(f'{pid}: style sizes must be positive finite numbers')
        if panel.get("width_encodes_data") and set(style)&{"curve_width","errorbar_width"}:
            raise ValueError(f"{pid}: keep data-driven widths")
        if set(panel.get("data_driven",[])) & set(style):
            raise ValueError(f"{pid}: requested fixed style conflicts with data mapping")
        if tick_policy=="all_ppt":
            for dim in ("x","y"):
                axis=panel.get("axes",{}).get(dim,{})
                if not axis.get("ppt_ticks") and not axis.get("ticks_intentionally_blank",False):
                    out["warnings"].append(f"{pid}: no PPT ticks supplied for {dim}")
        source = Path(panel['prepared_opju'])
        source = source if source.is_absolute() else base_dir/source
        record = {'id': pid, 'prepared_opju': str(source.resolve()), 'graph_name': panel['graph_name'],
                  'graph_box_pt': graph, 'plot_rect_pt': dst, 'source_page_pt': page,
                  'source_plot_rect_pt': src,
                  'scale': scale, 'style_final_pt': style, 'tick_policy':tick_policy,
                  'origin_style_pt': {k: v/(scale*pubscale) for k, v in style.items()}}
        record["style_targets"] = panel.get("style_targets",{})
        record["axes"] = panel.get("axes",{})
        record["measured_axes"] = panel.get("measured_axes",{})
        for dim, measured in record["measured_axes"].items():
            requested = record["axes"].get(dim,{})
            if not requested or not requested.get("limits"): continue
            if (requested.get("scale","linear")!=measured["scale"] or
                bool(requested.get("reversed",False))!=measured["reversed"] or
                not all(math.isclose(a,b,rel_tol=1e-7,abs_tol=1e-8) for a,b in zip(requested["limits"],measured["limits"]))):
                out["warnings"].append(f"{pid}: {dim} axis differs from measured Origin axis. Check ticks and data anchors")
        out['panels'].append(record)
        for i, spec in enumerate(panel.get('texts', [])):
            anchor = spec.get('anchor', {'space': 'plot_fraction', 'xy': [0, 0]})
            xy = numbers(anchor['xy'], 2, 'anchor.xy')
            space = anchor['space']
            if space == 'data':
                u = fraction(xy[0], panel['axes']['x'])
                v = 1-fraction(xy[1], panel['axes']['y'])
                x, y = dst[0]+u*dst[2], dst[1]+v*dst[3]
            elif space == 'plot_fraction':
                x, y = dst[0]+xy[0]*dst[2], dst[1]+xy[1]*dst[3]
            else:
                raise ValueError(f'Unsupported text anchor: {space}')
            offset = numbers(spec.get('offset_pt', [0, 0]), 2, 'offset_pt')
            size = numbers(spec['size_pt'], 2, 'size_pt')
            add_text(spec, f'panel:{pid}:text:{spec.get("id", i)}', [x+offset[0], y+offset[1], *size])
        for axis_name in ('x', 'y'):
            axis = panel.get('axes', {}).get(axis_name, {})
            for i, tick in enumerate(axis.get('ppt_ticks', []) if tick_policy=='all_ppt' else []):
                f = fraction(tick['value'], axis)
                if not -.000001 <= f <= 1.000001:
                    raise ValueError(f'{pid}: tick {tick} is outside axis limits')
                w, h = numbers(axis.get('tick_box_pt', [28, 12]), 2, 'tick_box_pt')
                gap = axis.get('tick_gap_pt', 3)
                box = ([dst[0]+f*dst[2]-w/2, dst[1]+dst[3]+gap, w, h] if axis_name == 'x' else
                       [dst[0]-gap-w, dst[1]+(1-f)*dst[3]-h/2, w, h])
                tick_text = {k: axis[k] for k in ('font_pt', 'font_final_pt') if k in axis}
                tick_text.update(text=str(tick['label']), alignment='center' if axis_name == 'x' else 'right')
                add_text(tick_text, f'panel:{pid}:tick:{axis_name}:{i}', box)
    for i, spec in enumerate(plan.get('texts', [])):
        add_text(spec, f'global:text:{spec.get("id", i)}', spec['box_pt'])
    inspect_layout(out,plan)
    for obj in [{'name': p['id'], 'box_pt': p['graph_box_pt']} for p in out['panels']]:
        x, y, w, h = obj['box_pt']
        if x < -.01 or y < -.01 or x+w > out['canvas_pt'][0]+.01 or y+h > out['canvas_pt'][1]+.01:
            out['warnings'].append(f'{obj["name"]}: object box extends beyond canvas; inspect visible content and rotation')
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('manifest', type=Path)
    ap.add_argument('--output', required=True, type=Path)
    ap.add_argument('--measure-origin', action='store_true',
                    help='Read page and plot rectangles from the prepared single-layer OPJU files')
    ap.add_argument('--origin-dependency-path', type=Path, help='Directory containing originpro')
    ap.add_argument("--grid", help="Reflow in row-major order, e.g. 2x3")
    ap.add_argument("--style-profile",type=Path)
    ap.add_argument("--layout-from",type=Path)
    args = ap.parse_args()
    plan = json.loads(args.manifest.read_text(encoding='utf-8-sig'))
    base = args.manifest.resolve().parent
    if args.grid:plan["grid"]=args.grid
    if args.layout_from:plan["layout_from"]=str(args.layout_from.resolve(strict=True))
    if args.style_profile:plan["style_profile"]=str(args.style_profile.resolve(strict=True))
    if args.output.exists():
        raise FileExistsError(args.output)
    if args.measure_origin:
        from origin_geometry import measure_panels
        measure_panels(plan['panels'], base, args.origin_dependency_path)
    result = compile_plan(plan, base)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with args.output.open('x', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(json.dumps({'panels': len(result['panels']), 'texts': len(result['texts']), 'warnings': result['warnings']}, ensure_ascii=False))


if __name__ == '__main__':
    main()
