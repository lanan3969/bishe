import fs from 'node:fs/promises';
import { constants } from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const workspace = process.cwd();
const build = path.join(workspace, '.report_work', 'first_check', 'classroom_revision');
const output = path.join(workspace, '汇报');
const source = path.join(output, '第一次选题检查（汇报版）.pptx');
const final = path.join(output, '第一次选题检查（课堂情境版）.pptx');
const scriptPath = path.join(output, '3分钟讲稿.md');
const candidate = path.join(build, 'candidate.pptx');
const skillTools = String.raw`C:\Users\lanan\.codex\plugins\cache\openai-primary-runtime\presentations\26.1123.11515\skills\presentations\container_tools`;
const runtime = path.join(process.env.RUNTIME_NODE_MODULES, '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
const { FileBlob, PresentationFile } = await import(pathToFileURL(runtime));
const { finalizePresentation } = await import(pathToFileURL(path.join(skillTools, 'artifact_tool_utils.mjs')));

await fs.mkdir(build, { recursive: true });
const scriptBefore = await fs.readFile(scriptPath, 'utf8');
const title = '小老师先示范，同伴准备好再接';
const spoken = '我想象的是小组课里这样一幕。老师请一个孩子当小老师，他拍开开的肚子两下，另一个孩子暂时还没跟上。开开先把这两下的间隔存住，安静等着。等同伴想加入，他自己摸一下开开的手掌，开开就照刚才的节奏响两声。同伴听完可以拍自己的手，做给小老师看，下一轮也可以互换角色。这样，小老师不用为了等待反复示范，同伴也可以按自己的节奏加入。谁先做、什么时候换轮，还是由老师安排。';
const page3Section = /^## 第 3 页[^\r\n]*(?:\r?\n)[\s\S]*?(?=^## 第 4 页)/m;
if (!page3Section.test(scriptBefore)) throw new Error('Page 3 speaking section was not found.');
const scriptAfter = scriptBefore.replace(page3Section, `## 第 3 页　${title}　0:55–1:45\n\n${spoken}\n\n`);

const sourceBytes = await fs.readFile(source);
const deck = await PresentationFile.importPptx(await FileBlob.load(source));
if (deck.slides.items.length !== 5) throw new Error('Expected a five-slide deck.');
const slide = deck.slides.items[2];
const priorHeading = slide.shapes.items.find(shape => shape.name === '第3页标题');
if (!priorHeading) throw new Error('Found an unexpected slide 3.');
for (const shape of [...slide.shapes.items]) {
  if (shape.position.top < 660) shape.delete();
}

const color = { white: '#FFFAEF', soft: '#F4DBBA', gold: '#E8B16F', track: '#78624F', brown: '#47382D' };
function label(name, content, left, top, width, height, style={}) {
  const element = slide.shapes.add({
    name, geometry: 'textbox', position: { left, top, width, height },
    fill: 'none', line: { fill: 'none', width: 0 },
  });
  element.text = content;
  element.text.style = {
    typeface: 'SimHei', fontSize: style.size ?? 23,
    color: style.color ?? color.white, bold: style.bold ?? false,
    alignment: style.align ?? 'left', verticalAlignment: 'middle', wrap: 'none', insets: 0,
  };
}
function fill(name, left, top, width, height, shade, geometry='rect') {
  slide.shapes.add({
    name, geometry, position: { left, top, width, height },
    fill: shade, line: { fill: 'none', width: 0 },
  });
}
function guide(name, left, top, width, height, points) {
  slide.shapes.add({
    name, geometry: 'custom', position: { left, top, width, height }, fill: 'none',
    line: { fill: color.gold, style: 'solid', width: 1.4 },
    customPaths: [{ width, height, commands: points.map(([x,y], i) =>
      i === 0 ? { moveTo: { x,y } } : { lineTo: { x,y } }) }],
  });
}

label('第3页标题', title, 70, 54, 1138, 78, { size: 49, bold: true });
label('课堂情境', '小组课上，一个孩子先做了示范，另一个还没跟上。', 72, 141, 1120, 36, { size: 23, color: color.soft });

const sketchPath = path.join(workspace, '.report_work', 'first_check', 'color_revision', '开开彩铅稿.png');
slide.images.add({
  blob: new Uint8Array(await fs.readFile(sketchPath)), contentType: 'image/png', fit: 'contain',
  alt: '开开的彩铅稿，腹部接收小老师的拍打，手掌供同伴触摸回放。',
  position: { left: 498, top: 206, width: 284, height: 284 },
});

fill('左侧角色顶部线', 72, 229, 285, 1.4, color.track);
label('小老师角色', '小老师', 72, 245, 285, 49, { size: 32, bold: true });
label('小老师示范', '在开开肚子上拍两下。', 72, 310, 320, 34);

fill('右侧角色顶部线', 925, 229, 283, 1.4, color.track);
label('同伴角色', '同伴', 925, 245, 283, 49, { size: 32, bold: true });
label('同伴主动开始', '准备好时摸一下手掌，', 925, 310, 283, 34);
label('同伴听到示范', '听开开按原节奏响两声。', 925, 345, 290, 34);
label('同伴回应小老师', '再拍手回应小老师。', 925, 380, 282, 34);

label('腹部输入标注', '拍腹部', 362, 385, 112, 30, { size: 20, color: color.soft });
guide('腹部引线', 362, 419, 222, 12, [[0,0],[166,0],[222,12]]);
fill('腹部标记', 580.5, 427.5, 7, 7, color.gold, 'ellipse');

label('手掌回放标注', '摸手掌', 812, 307, 102, 30, { size: 20, color: color.soft });
guide('手掌引线', 734, 340, 157, 36, [[0,36],[55,0],[157,0]]);
fill('手掌标记', 730.5, 372.5, 7, 7, color.gold, 'ellipse');

fill('开开和老师各做什么', 72, 532, 1136, 83, color.brown);
label('开开的作用', '开开暂存一轮拍打，等同伴主动来接。', 93, 544, 1093, 32,
  { size: 25, bold: true });
label('老师的作用', '老师安排谁先示范、何时换轮，孩子可以等一等。', 94, 580, 1094, 28,
  { size: 19, color: color.soft });

slide.speakerNotes.text = [
  `0:55–1:45 ${title}`,
  spoken,
  '小老师环节来自现场观察。拍打和回放是拟议的设计演示。成人参与的游戏活动参考 NICE CG170 第 1.3.1 节，https://www.nice.org.uk/guidance/cg170/chapter/Recommendations 。',
];

await (await PresentationFile.exportPptx(deck)).save(candidate);
try {
  await finalizePresentation({
    workspaceDir: workspace, candidatePath: candidate, finalPath: final, explicitTotalSlideCount: 5,
    pythonExecutable: process.env.RUNTIME_PYTHON,
    integrityValidatorPath: path.join(skillTools, 'inspect_presentation_package_integrity.py'),
    layoutValidatorPath: path.join(skillTools, 'inspect_presentation_layout_geometry.py'),
    layoutArgs: ['--expected-slide-size-emu','12192000,6858000','--validate-heading-fit'],
    fontPolicy: { basis: 'design', families: ['SimHei'] }, verifyArtifactToolImport: true,
    receiptPath: path.join(build, 'validation.json'),
  });
} catch(error) {
  if (error.code !== 'EPERM' || error.syscall !== 'link' || error.dest !== final) throw error;
  // The same bytes have passed the finalizer before it tries to publish via a hard link.
  const checkedBytes = await fs.readFile(candidate);
  await fs.copyFile(candidate, final, constants.COPYFILE_EXCL);
  if (!checkedBytes.equals(await fs.readFile(final))) throw new Error('The output differs from the validated file.');
}
if (!sourceBytes.equals(await fs.readFile(source))) throw new Error('The source deck changed.');
if (scriptBefore !== await fs.readFile(scriptPath,'utf8')) throw new Error('The speaking script changed during editing.');
await fs.writeFile(path.join(build, '3分钟讲稿（修改前）.md'), scriptBefore);
await fs.writeFile(scriptPath, scriptAfter);
console.log(final);
