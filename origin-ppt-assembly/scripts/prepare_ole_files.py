"""Save selected graph windows as OGGU for file-based OLE embedding.

Input OPJU files stay unchanged. Graph windows carry source workbook data.
This step does not apply style sizes; prepare and verify styles beforehand.
"""
import argparse
import json
from pathlib import Path
import sys
import re


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('compiled',type=Path)
    ap.add_argument('--dependency-path',type=Path)
    ap.add_argument('--output-dir',type=Path,required=True)
    ap.add_argument('--output-manifest',type=Path,required=True)
    args=ap.parse_args()
    if args.dependency_path:sys.path.insert(0,str(args.dependency_path))
    import originpro as op
    plan=json.loads(args.compiled.read_text(encoding='utf-8-sig'))
    if args.output_manifest.exists():raise FileExistsError(args.output_manifest)
    args.output_dir.mkdir(parents=True,exist_ok=True)
    for p in plan['panels']:
        if not re.fullmatch(r'[A-Za-z0-9_-]+',p['id']):raise ValueError('Unsafe panel id')
        if (args.output_dir/(p['id']+'.oggu')).exists():raise FileExistsError(p['id']+'.oggu')
        if (args.output_dir/(p['id']+'.png')).exists():raise FileExistsError(p['id']+'.png')
    try:
        op.set_show(False)
        for p in plan['panels']:
            op.new()
            if not op.open(p['prepared_opju']):raise RuntimeError('Cannot open source OPJU')
            g=op.find_graph(p['graph_name'])
            if not g:raise RuntimeError('Missing selected graph: '+p['graph_name'])
            plots=[len(l.plot_list()) for l in g]
            target=(args.output_dir/(p['id']+'.oggu')).resolve()
            g.activate()
            # Include full source worksheets in the exported window.
            g.lt_exec('page.savewks=1;')
            prior=op.lt_float('system.copypage.closeness')
            try:
                op.lt_exec('system.copypage.closeness=4;')
                g.lt_exec(f'save -ix "{target.as_posix()}";')
            finally:op.lt_exec(f'system.copypage.closeness={prior};')
            if not target.exists():raise RuntimeError('OGGU was not created')
            op.new()
            if not op.open(str(target)):raise RuntimeError('Cannot reopen OGGU')
            graphs=list(op.pages('g'))
            if len(graphs)!=1 or [len(l.plot_list()) for l in graphs[0]]!=plots:
                raise RuntimeError('OGGU graph/plot inventory changed')
            graphs[0].activate()
            actual_page=[op.lt_float('page.width/page.resx*72'),op.lt_float('page.height/page.resy*72')]
            if any(abs(a-b)>.1 for a,b in zip(actual_page,p['source_page_pt'])):
                raise RuntimeError(f'OGGU page size {actual_page} differs from manifest {p["source_page_pt"]}')
            for layer in graphs[0]:
                for plot in layer.plot_list():
                    if not plot.obj.GetDatasetName():raise RuntimeError('Unbound native plot')
            p['prepared_oggu']=str(target)
            p['oggu_verified_plot_counts']=plots
            preview=(args.output_dir/(p['id']+'.png')).resolve()
            prior=op.lt_float('system.copypage.closeness')
            try:
                op.lt_exec('system.copypage.closeness=4;')
                graphs[0].lt_exec(f'expgraph -sw type:=png filename:="{p["id"]}" path:="{preview.parent.as_posix()}" overwrite:=skip tr.Margin:=2 tr1.Unit:=2 tr1.Width:=1800;')
                if not preview.exists():raise RuntimeError('Origin preview export failed')
            finally:op.lt_exec(f'system.copypage.closeness={prior};')
            p['prepared_preview']=str(preview)
    finally:
        op.exit()
    args.output_manifest.parent.mkdir(parents=True,exist_ok=True)
    with args.output_manifest.open('x',encoding='utf-8') as f:json.dump(plan,f,ensure_ascii=False,indent=2)
    print(json.dumps({'oggu_files':len(plan['panels']),'output_manifest':str(args.output_manifest)}))


if __name__=='__main__':main()
