"""Read-only snapshots. Call in the active layer of an owned Origin session."""
import hashlib
import math


def finite(value):
    return float(value) if math.isfinite(value) else None


def matrices(op):
    import numpy as np
    result = []
    for book in op.pages('m'):
        for sheet in book:
            for n in range(sheet.depth):
                arr = np.ascontiguousarray(sheet.to_np2d(n))
                if arr.dtype.kind in 'fc' and np.isnan(arr).any():
                    arr = arr.copy()
                    arr[np.isnan(arr)] = np.nan
                result.append(dict(book=book.name, sheet=sheet.name, index=n,
                                   shape=list(arr.shape), dtype=str(arr.dtype),
                                   sha256=hashlib.sha256(arr.tobytes()).hexdigest()))
    return result


def prop(plot, key):
    return finite(plot.layer.GetNumProp(f'plot{plot.index()+1}.{key}'))


def appearance(plot, kind):
    raw = prop(plot, 'color')
    info = {'color_code': raw}
    if raw is not None and (1 <= raw <= 24 or 0x1000000 <= raw <= 0x1FFFFFF):
        info['color'] = '#%02X%02X%02X' % plot.color
    if kind in (201, 202):
        info['marker_diameter'] = finite(plot.symbol_size)
        info['symbol_kind'] = finite(plot.symbol_kind)
    if kind in (200, 202, 231, 233):
        info['curve_width'] = prop(plot, 'line.width')
    if kind in (200, 201, 202, 203, 215):
        info['transparency'] = finite(plot.transparency)
    if kind not in (200, 201, 202, 203, 215, 231, 233):
        # Some categorical plots and custom palettes expose only dataset and/or color.
        palette = plot.colormap
        if palette:
            info['palette'] = palette
        count = prop(plot, 'cmap.numcolors')
        if count and 0 < count <= 4096:
            info['levels'] = [prop(plot, f'cmap.z{i+1}') for i in range(int(count))]
            info['above'] = prop(plot, 'cmap.zabove')
    return info


def axes(layer):
    axes = {}
    for a in ('x','y'):
        axes[a] = {k:finite(layer.get_float(a+'.'+k)) for k in
                   ('from','to','inc','type','reverse','label.pt','label.font','thickness','tickLength')}
    return axes


def labels(layer):
    result = {}
    for name in ('xb','yl','legend','xt','yr'):
        label = layer.label(name)
        if label:
            result[name] = {k:finite(label.get_float(k)) for k in ('font','fsize','color')}
    return result
