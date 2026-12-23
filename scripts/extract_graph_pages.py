"""Extract existing Origin graph pages into separate OPJU files.

Requires desktop Windows Origin and originpro. Keeps every non-graph page to
avoid guessing worksheet/formula dependencies. Does not flatten layers or refit.
"""

import argparse
from contextlib import contextmanager
import hashlib
import json
import os
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

from origin_session import OwnedOrigin
from native_checks import matrices, appearance

sys.dont_write_bytecode = True


def sha256(path):
    digest = hashlib.sha256()
    with path.open('rb') as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


@contextmanager
def extraction_folder(output):
    """Reserve this run's destination; a failed preflight can reuse its own report."""
    output.mkdir(parents=True, exist_ok=True)
    verification = output / 'verification'
    report_file = verification / 'extraction.json'
    lock = output / '.extracting'
    temporary = getattr(os, 'O_TEMPORARY', 0)  # Windows closes and removes on process exit.
    claim = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY | temporary)
    try:
        contents = set(output.iterdir()) - {lock}
        if contents:
            retry = False
            if (contents == {verification} and verification.is_dir() and not verification.is_symlink()
                    and set(verification.iterdir()) == {report_file} and report_file.is_file()
                    and not report_file.is_symlink()):
                try:
                    previous = json.loads(report_file.read_text(encoding='utf-8'))
                    retry = (isinstance(previous, dict) and previous.get('task_status') == 'failed'
                             and previous.get('outputs') == [] and 'source_sha256' in previous
                             and 'origin_session' in previous)
                except (ValueError, OSError):
                    pass
            if not retry:
                raise FileExistsError(f'{output} contains existing results or other files; use a new directory')
        yield verification
    finally:
        os.close(claim)
        if not temporary:
            lock.unlink()


def plot_binding(op, plot):
    """Read the plotted sources, including separate X/Y error plots, on the active layer."""
    n = plot.index() + 1
    op.lt_exec(f'range oefPlot={n}; oefType=0; get oefPlot -pt oefType;')
    kind = op.lt_int('oefType')
    record = {'type_id': kind, 'dataset': plot.obj.GetDatasetName()}
    record['appearance'] = appearance(plot, kind)
    if kind not in (200, 201, 202, 203, 215, 231, 233):
        record['scope'] = 'type_and_dataset_only'
        return record

    def reference(axis, option):
        token = f'%({n}{axis},@{option})'
        op.lt_exec(f'string oefValue$=""; oefValue$="{token}";')
        value = op.get_lt_str('oefValue$')
        if not value or value in ('--', token):
            raise ValueError(f'Cannot resolve {token} for {plot.lt_range()}')
        return value

    record.update(scope='xy_columns_and_rows', x=reference('X', 'R1'), y=reference('Y', 'R1'),
                  x_dataset=reference('X', 'D'), y_dataset=reference('Y', 'D'),
                  rows_1based=[int(reference('', 'RB')), int(reference('', 'RE'))])
    if kind in (231, 233):
        # The default axis identifies the error column. X/Y refer to its parent curve.
        record['y_error' if kind == 231 else 'x_error'] = reference('', 'R1')
    return record


def graph_state(op, graph):
    """Snapshot structure/bindings and axis geometry, not all possible styles."""
    graph.activate()
    selected_layer = graph.get_int('Active')
    layers = []
    try:
        for layer in graph:
            layer.activate()
            layers.append({
                'plots': [plot_binding(op, p) for p in layer.plot_list()],
                'geometry': {prop: layer.get_float(prop) for prop in
                             ['x.from', 'x.to', 'y.from', 'y.to', 'left', 'top', 'width', 'height']},
                'show_frame': layer.get_int('showFrame'),
            })
    finally:
        graph.set_int('Active', selected_layer)
    return layers


def worksheet_state(op):
    return {(book.name, sheet.name): sheet.to_df()
            for book in op.pages('w') for sheet in book}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, required=True)
    parser.add_argument('--graphs', nargs='+', required=True,
                        help='Existing short graph-page names, not display titles')
    parser.add_argument('--output-dir', type=Path, required=True,
                        help='New/empty folder, or one containing only a failed extraction report')
    parser.add_argument('--dependency-path', type=Path,
                        help='Optional directory containing the originpro package')
    parser.add_argument('--previews', action='store_true')
    args = parser.parse_args()
    source = args.source.resolve(strict=True)
    output = args.output_dir.resolve()
    if source.suffix.lower() not in ('.opju', '.opj'):
        parser.error('Source must be an OPJU or OPJ project.')
    if len(set(n.casefold() for n in args.graphs)) != len(args.graphs):
        parser.error('Graph names must be unique.')
    for name in args.graphs:
        if not re.fullmatch(r'[A-Za-z][A-Za-z0-9_]*', name):
            parser.error('Use the actual alphanumeric short graph name: ' + name)
        if name.upper() in {'CON', 'PRN', 'AUX', 'NUL', *('COM'+str(i) for i in range(1,10)), *('LPT'+str(i) for i in range(1,10))}:
            parser.error('Graph name is a reserved Windows filename: ' + name)
    if args.dependency_path:
        sys.path.insert(0, str(args.dependency_path.resolve(strict=True)))
    import originpro as op
    import numpy as np
    import pandas as pd

    before = sha256(source)
    report = {'source': str(source), 'source_sha256': before,
              'review_status': {'data': 'not_tested', 'visual': 'not_tested', 'interactive_editing': 'not_tested'},
              'retention': 'All non-graph pages retained; external links not audited.',
              'outputs': []}
    with extraction_folder(output) as verification, OwnedOrigin(op, report=report, report_path=verification/'extraction.json'):
        op.new()
        if not op.open(str(source)):
            raise RuntimeError('Origin could not open the source project.')
        available = {g.name for g in op.pages('g')}
        missing = set(args.graphs) - available
        if missing:
            raise ValueError('Graph pages not found: ' + ', '.join(sorted(missing)))
        original_graphs = {name: graph_state(op, op.find_graph(name)) for name in args.graphs}
        original_worksheets = worksheet_state(op)
        original_matrices = matrices(op)
        verification.mkdir(exist_ok=True)
        for index, name in enumerate(args.graphs):
            if index:
                op.new()
                if not op.open(str(source)):
                    raise RuntimeError('Could not reopen source for ' + name)
            for graph in list(op.pages('g')):
                if graph.name != name:
                    graph.destroy()
            for page in list(op.pages()):
                page.activate()
                op.lt_exec('win -i;')
            graph = op.find_graph(name)
            graph.activate()
            op.lt_exec('win -z;')
            target = output / (name + '.opju')
            if target.exists():
                raise FileExistsError(target)
            if not op.save(str(target)):
                raise RuntimeError('Could not save ' + str(target))
            saved_hash = sha256(target)
            op.new()
            if not op.open(str(target)):
                raise RuntimeError('Could not reopen ' + str(target))
            if [g.name for g in op.pages('g')] != [name] or op.find_graph().name != name:
                raise ValueError(f'{name}: reopened project does not show the expected single graph')
            actual_graph = graph_state(op, op.find_graph(name))
            expected_graph = original_graphs[name]
            if len(actual_graph) != len(expected_graph):
                raise ValueError(f'{name}: layer count changed')
            for layer_index, (actual, expected) in enumerate(zip(actual_graph, expected_graph), 1):
                if actual['plots'] != expected['plots']:
                    raise ValueError(f'{name}, layer {layer_index}: plot bindings or recorded appearance changed\n'
                                     f'Expected {expected["plots"]}\nReopened {actual["plots"]}')
                if actual['show_frame'] != expected['show_frame']:
                    raise ValueError(f'{name}, layer {layer_index}: frame setting changed')
                for prop in expected['geometry']:
                    np.testing.assert_allclose(actual['geometry'][prop], expected['geometry'][prop],
                                               rtol=1e-12, atol=1e-10, equal_nan=True)
            worksheets = worksheet_state(op)
            if worksheets.keys() != original_worksheets.keys():
                raise ValueError(f'{name}: worksheet inventory changed')
            for key, expected in original_worksheets.items():
                pd.testing.assert_frame_equal(worksheets[key], expected, check_exact=True)
            if matrices(op) != original_matrices:
                raise ValueError(f'{name}: matrix identity, dimensions, type or values changed')
            if args.previews:
                preview = verification / (name + '.png')
                if not op.find_graph(name).save_fig(str(preview), width=1200):
                    raise RuntimeError('Preview export failed: ' + str(preview))
                if not preview.is_file() or not preview.stat().st_size:
                    raise RuntimeError(f'Empty preview: {preview}')
            if sha256(target) != saved_hash:
                raise RuntimeError(f'{target} changed after saving')
            plots_by_layer = [layer['plots'] for layer in actual_graph]
            bindings_complete = any(plots_by_layer) and all(
                p['scope'] == 'xy_columns_and_rows' for plots in plots_by_layer for p in plots)
            report['outputs'].append({
                'file': target.name, 'sha256': saved_hash,
                'layers': len(actual_graph),
                'plots_per_layer': [len(plots) for plots in plots_by_layer],
                'plot_bindings_by_layer': plots_by_layer,
                'matrix_objects_verified': len(original_matrices),
                'worksheet_count': len(worksheets), 'reopened': True,
                'worksheet_values_exact': True, 'axis_limits_and_layer_geometry_verified': True,
                'plot_bindings_and_axes_verified': bindings_complete,
                'full_style_or_external_link_verification': 'Not performed by this helper.',
            })
            print(f'Saved {target}; binding coverage: {"XY columns and rows" if bindings_complete else "partial"}', flush=True)
        if sha256(source) != before:
            raise RuntimeError('Source file changed during extraction.')
        report['matrix_inventory'] = original_matrices
        report['source_unchanged'] = True
        complete = all(item['plot_bindings_and_axes_verified'] for item in report['outputs'])
        report['review_status']['data'] = 'passed' if complete else 'partial'
        report['completed_utc'] = datetime.now(timezone.utc).isoformat()
    print(json.dumps(report, ensure_ascii=False), flush=True)


if __name__ == '__main__':
    main()
