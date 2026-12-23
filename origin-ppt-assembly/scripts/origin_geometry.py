"""Read the physical page and layer frame from prepared native Origin graphs."""
import math
from pathlib import Path
import sys


def measure_graph(op, graph):
    """Return the geometry fields accepted by compile_layout, in PowerPoint points."""
    if len(graph) != 1:
        raise ValueError(f'{graph.name}: automatic measurement needs one layer; supply manual geometry for this layout')
    layer = graph[0]
    layer.activate()
    dpi = [op.lt_float('page.resx'), op.lt_float('page.resy')]
    if not all(math.isfinite(n) and n > 0 for n in dpi):
        raise ValueError(f'{graph.name}: invalid page resolution {dpi}')
    pixel = [72 / n for n in dpi]
    page = [op.lt_float('page.width') * pixel[0], op.lt_float('page.height') * pixel[1]]
    if not all(math.isfinite(n) and n > 0 for n in page):
        raise ValueError(f'{graph.name}: invalid page size {page}')

    # The layer may be expressed in % of page, inches, cm, mm, pixels or points.
    # Reading the current unit preserves both geometry and the user's unit choice.
    unit = layer.get_int('unit')
    factors = {1: (page[0] / 100, page[1] / 100), 2: (72, 72),
               3: (72 / 2.54,) * 2, 4: (72 / 25.4,) * 2, 5: pixel, 6: (1, 1)}
    if unit not in factors:
        raise ValueError(f'{graph.name}: unsupported layer unit {unit}; supply measured frame coordinates')
    sx, sy = factors[unit]
    rect = [layer.get_float(k) * scale for k, scale in
            zip(('left', 'top', 'width', 'height'), (sx, sy, sx, sy))]
    if not all(math.isfinite(n) for n in rect) or min(rect[2:]) <= 0:
        raise ValueError(f'{graph.name}: invalid layer rectangle {rect}')
    measured={}
    for dim in ('x','y'):
        lo,hi=[layer.get_float(dim+'.'+k) for k in ('from','to')]
        scale=layer.get_int(dim+'.type')
        if math.isfinite(lo) and math.isfinite(hi):
            measured[dim]=dict(limits=sorted([lo,hi]),scale={1:'linear',2:'log10'}.get(scale,'special'),
                               reversed=bool(layer.get_int(dim+'.reverse')) or lo>hi)
    return {'source_page_pt': page, 'source_plot_rect_pt': rect, 'measured_axes':measured}


def measure_panels(panels, base_dir, dependency_path=None):
    """Read each prepared project once in a disposable Origin session."""
    if dependency_path:
        sys.path.insert(0, str(dependency_path.resolve()))
    siblings = Path(__file__).resolve().parents[2]
    sys.path.insert(0, str(siblings / 'origin-editable-figures' / 'scripts'))
    import originpro as op
    from origin_session import OwnedOrigin

    by_project = {}
    for panel in panels:
        path = (base_dir / panel['prepared_opju']).resolve(strict=True)
        by_project.setdefault(path, []).append(panel)
    with OwnedOrigin(op):
        for path, members in by_project.items():
            op.new()
            # Normal loading also materializes workbook data used by auto-sized
            # layers. All changes to this private instance are discarded.
            if not op.open(str(path)):
                raise RuntimeError(f'Cannot open {path}')
            for panel in members:
                graph = op.find_graph(panel['graph_name'])
                if not graph:
                    raise ValueError(f'{path}: missing graph {panel["graph_name"]}')
                panel.update(measure_graph(op, graph))
