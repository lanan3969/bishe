import fs from 'node:fs/promises';
import { constants } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const workspace = process.cwd();
const output = path.join(workspace, '汇报');
const build = path.join(workspace, '.report_work', 'first_check', 'sketch_revision');
const skill = String.raw`C:\Users\lanan\.codex\plugins\cache\openai-primary-runtime\presentations\26.1123.11515\skills\presentations`;
const generatedSketch = String.raw`C:\Users\lanan\.codex\generated_images\01a162bc-db47-76a3-83e3-06b75d0dd1f7\exec-b0871169-6d40-4f04-8692-951df3fae056.png`;
const runtime = path.join(process.env.RUNTIME_NODE_MODULES, '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
const { FileBlob, PresentationFile } = await import(pathToFileURL(runtime).href);
const { finalizePresentation } = await import(pathToFileURL(path.join(skill, 'container_tools', 'artifact_tool_utils.mjs')).href);
const source = path.join(output, '第一次选题检查.pptx');
const final = path.join(output, '第一次选题检查（手绘版）.pptx');
const candidate = path.join(build, 'candidate.pptx');
const ink = '#503E32';
const annotation = '#765242';

await fs.mkdir(build, { recursive: true });
const sketch = path.join(build, '开开铅笔草图.png');
await fs.copyFile(generatedSketch, sketch);
const originalBytes = await fs.readFile(source);
const deck = await PresentationFile.importPptx(await FileBlob.load(source));
if (deck.slides.items.length !== 5) throw new Error('Expected five slides in the original draft.');
const slide = deck.slides.items[3];
const diagramHeading = slide.shapes.items.find(shape => shape.name === '轻抱结构示意');
const diagramPanel = slide.shapes.items.find(shape => shape.name === 'rect-19');
if (!diagramHeading || !diagramPanel) throw new Error('The slide 4 diagram does not match the reviewed source.');

const oldDiagram = new Set([
  '左软臂示意', '右软臂示意', 'ellipse-20', 'ellipse-21', 'ellipse-22', 'ellipse-23',
  'ellipse-24', 'ellipse-25', '开开微笑示意', 'ellipse-26', '腹部起伏', 'ellipse-27',
  'ellipse-28', 'rect-29', '肩部微动', 'rect-30', 'rect-31', 'rect-32', '两只手之间留开口',
]);
const oldShapes = slide.shapes.items.filter(shape => oldDiagram.has(shape.name));
if (oldShapes.length !== oldDiagram.size) throw new Error('Missing expected drawing elements on slide 4.');
for (const shape of oldShapes) shape.delete();
diagramPanel.fill = '#F5EEE4';
diagramHeading.text.replace('轻抱结构示意', '轻抱结构草图');
slide.images.add({
  blob: new Uint8Array(await fs.readFile(sketch)),
  contentType: 'image/png',
  alt: '开开的铅笔草图，保留脸部眼纹、腹部三道纹样和张开的软臂。',
  fit: 'contain',
  position: { left: 151, top: 252, width: 304, height: 304 },
});

function label(name, left, top, width, height, options = {}) {
  const shape = slide.shapes.add({
    name, geometry: 'textbox', position: { left, top, width, height },
    fill: 'none', line: { fill: 'none', width: 0 },
  });
  shape.text = name;
  shape.text.style = {
    typeface: 'SimHei', fontSize: options.size ?? 17, color: ink,
    alignment: options.align ?? 'left', verticalAlignment: 'middle',
    bold: options.bold ?? false, wrap: 'none', insets: 0,
  };
}

function guide(name, left, top, width, height, points) {
  slide.shapes.add({
    name, geometry: 'custom', position: { left, top, width, height }, fill: 'none',
    line: { fill: annotation, style: 'solid', width: 1.2 },
    customPaths: [{ width, height, commands: points.map(([x,y], index) => (
      index === 0 ? { moveTo: { x,y } } : { lineTo: { x,y } }
    )) }],
  });
}

function marker(name, centerX, centerY) {
  slide.shapes.add({
    name, geometry: 'ellipse', fill: annotation, line: { fill: '#F5EEE4', style: 'solid', width: 1 },
    position: { left: centerX - 3.5, top: centerY - 3.5, width: 7, height: 7 },
  });
}

label('肩部微动', 94, 336, 100, 25);
guide('肩部标注线', 94, 364, 155, 17, [[0,0],[117,0],[155,17]]);
marker('肩部标注点', 249, 381);
label('腹部起伏', 417, 473, 99, 25);
guide('腹部标注线', 353, 462, 132, 39, [[0,0],[44,39],[132,39]]);
marker('腹部标注点', 353, 462);
guide('双臂开口标注线', 183, 558, 238, 8, [[0,0],[0,8],[238,8],[238,0]]);
label('双臂之间留出开口', 147, 574, 310, 30, { align: 'center', bold: true, size: 20 });

await (await PresentationFile.exportPptx(deck)).save(candidate);
const finalization = {
  workspaceDir: workspace, candidatePath: candidate, finalPath: final, explicitTotalSlideCount: 5,
  pythonExecutable: process.env.RUNTIME_PYTHON,
  integrityValidatorPath: path.join(skill, 'container_tools', 'inspect_presentation_package_integrity.py'),
  layoutValidatorPath: path.join(skill, 'container_tools', 'inspect_presentation_layout_geometry.py'),
  layoutArgs: ['--expected-slide-size-emu','12192000,6858000','--validate-bullet-geometry','--validate-heading-fit'],
  fontPolicy: { basis: 'design', families: ['SimHei'] }, verifyArtifactToolImport: true,
  receiptPath: path.join(build, 'validation.json'),
};
try {
  await finalizePresentation(finalization);
} catch (error) {
  if (error.code !== 'EPERM' || error.syscall !== 'link' || error.dest !== final) throw error;
  // Only the last publishing step uses a hard link. The preceding validation succeeded.
  const checkedBytes = await fs.readFile(candidate);
  await fs.copyFile(candidate, final, constants.COPYFILE_EXCL);
  if (!checkedBytes.equals(await fs.readFile(final))) throw new Error('Validated copy mismatch.');
  const digest = createHash('sha256').update(checkedBytes).digest('hex');
  await fs.writeFile(finalization.receiptPath, JSON.stringify({ publicationMethod: 'exclusive byte-identical copy', sha256: digest }));
}
if (!originalBytes.equals(await fs.readFile(source))) throw new Error('The original file changed.');
console.log(final);
