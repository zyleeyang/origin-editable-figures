// Creates a new one-slide editable text layer; Origin objects are inserted next.
// Usage: node build_text_layer.mjs compiled.json base.pptx /runtime/node_modules /runtime/python
import fs from 'node:fs/promises';
import path from 'node:path';
import { createRequire } from 'node:module';
import { pathToFileURL, fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
const [input, output, modules, python = process.env.PYTHON_EXECUTABLE || 'python'] = process.argv.slice(2);
if (!input || !output || !modules) throw new Error('Expected compiled.json base.pptx node_modules');
try { await fs.access(output); throw new Error(`Output already exists: ${output}`); }
catch (e) { if (e.code !== 'ENOENT') throw e; }
const req = createRequire(path.join(path.resolve(modules), '__skill_loader.cjs'));
const { Presentation, PresentationFile } = await import(pathToFileURL(req.resolve('@oai/artifact-tool')).href);
const spec = JSON.parse(await fs.readFile(input, 'utf8'));
const px = n => n * 96 / 72;
const pres = Presentation.create({slideSize:{width:px(spec.canvas_pt[0]),height:px(spec.canvas_pt[1])}});
const slide = pres.slides.add();
slide.background.fill = '#FFFFFF';
for (const t of spec.texts) {
  const [x,y,w,h] = t.box_pt;
  const s = slide.shapes.add({geometry:'textbox',name:t.name,
    position:{left:px(x),top:px(y),width:px(w),height:px(h),rotation:t.rotation_deg??0},
    fill:'none',line:{fill:'none',width:0}});
  s.text=t.text;
  s.text.style={typeface:t.font_family,fontSize:px(t.font_pt),color:t.color??'#000000',
    bold:t.bold??false,italic:t.italic??false,alignment:t.alignment??'left',verticalAlignment:'middle',
    wrap:'none',autoFit:'none',insets:{left:0,right:0,top:0,bottom:0}};
}
await fs.mkdir(path.dirname(path.resolve(output)), {recursive:true});
const stage = path.join(path.dirname(path.resolve(output)), path.parse(output).name + '.export-stage.pptx');
try { await fs.access(stage); throw new Error(`Stage already exists: ${stage}`); }
catch (e) { if (e.code !== 'ENOENT') throw e; }
await (await PresentationFile.exportPptx(pres)).save(stage);
// Exporters may emit noGrp=true even for ordinary text boxes. Clear it before
// native OLE assembly so users can later ungroup and regroup their panels.
const unlocker = fileURLToPath(new URL('./rich_text.py', import.meta.url));
const cleaned = spawnSync(python, [unlocker, stage, '--spec', path.resolve(input), '--output', path.resolve(output)], {encoding:'utf8'});
if (cleaned.error) throw cleaned.error;
if (cleaned.status !== 0) throw new Error(cleaned.stderr || cleaned.stdout || 'Grouping unlock failed');
console.log(JSON.stringify({output,texts:spec.texts.length,grouping:JSON.parse(cleaned.stdout)}));
