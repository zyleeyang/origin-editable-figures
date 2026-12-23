"""Apply compiled point/line compensation to new OPJU files and link the resulting layout."""
import argparse
import json
import math
from pathlib import Path
import subprocess
import sys

HERE=Path(__file__).resolve().parent
sys.path.insert(0,str(HERE))
from origin_geometry import measure_panels


def read(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('compiled',type=Path)
    ap.add_argument('--output-dir',type=Path,required=True,help='New directory for styled copies')
    ap.add_argument('--origin-dependency-path',type=Path)
    args=ap.parse_args()
    style=HERE.parents[1]/'origin-editable-figures/scripts/origin_style.py'
    if not style.is_file():raise FileNotFoundError(style)
    out=args.output_dir.resolve()
    compiled=args.compiled.resolve(strict=True)
    spec=read(compiled)
    active=[p for p in spec['panels'] if p['origin_style_pt']]
    if not active:ap.error('No per-panel style_final_pt requested')
    out.mkdir(parents=True,exist_ok=False)
    outputs=[]
    for i,p in enumerate(active,1):
        src=Path(p['prepared_opju']).resolve(strict=True)
        dest=out/f'prepared_{i:03d}.opju'
        cmd=[sys.executable,'-B',str(style),'apply','--source',str(src),'--graph',p['graph_name'],
             '--compiled',str(compiled),'--panel',p['id'],'--output',str(dest)]
        if args.origin_dependency_path:cmd.extend(['--dependency-path',str(args.origin_dependency_path.resolve())])
        subprocess.run(cmd,check=True)
        report=read(dest.with_suffix('.opju.verification.json'))
        if not report.get('values_verified') or not report['origin_session']['exit_verified']:
            raise RuntimeError('Incomplete native save verification')
        p['prepared_opju']=str(dest)
        outputs.append(dict(id=p['id'],prepared_opju=str(dest),graph_name=p['graph_name']))
    measure_panels(outputs,out,args.origin_dependency_path)
    for p,actual in zip(active,outputs):
        for k in ['source_page_pt','source_plot_rect_pt']:
            if not all(math.isclose(x,y,abs_tol=.05) for x,y in zip(actual[k],p[k])):
                raise ValueError(f"{p['id']}: native dimensions changed. Recompile using the new OPJU.")
        if p.get('measured_axes') and actual['measured_axes']!=p['measured_axes']:
            raise ValueError(f"{p['id']}: axis changed. Refresh the layout and ticks.")
        p['measured_axes']=actual['measured_axes']
    with (out/'styled.json').open('x',encoding='utf8') as f:
        json.dump(spec,f,ensure_ascii=False,indent=2,allow_nan=False)
    print(json.dumps({'styled':len(active),'layout':str(out/'styled.json')},ensure_ascii=False))


if __name__=='__main__':main()
