import fs from 'node:fs/promises';
import { constants } from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const workspace = process.cwd();
const build = path.join(workspace, '.report_work', 'first_check', 'hepai-polish');
const output = path.join(workspace, '汇报');
const source = path.join(output, '第一次选题检查（合拍）.pptx');
const scriptSource = path.join(output, '3分钟讲稿（合拍）.md');
const final = path.join(output, '第一次选题检查（合拍完善版）.pptx');
const scriptFinal = path.join(output, '3分钟讲稿（合拍完善版）.md');
const candidate = path.join(build, 'candidate.pptx');
const skillTools = String.raw`C:\Users\lanan\.codex\plugins\cache\openai-primary-runtime\presentations\26.1123.11515\skills\presentations\container_tools`;

const artifactTool = path.join(process.env.RUNTIME_NODE_MODULES, '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
const { FileBlob, PresentationFile } = await import(pathToFileURL(artifactTool));
const { finalizePresentation } = await import(pathToFileURL(path.join(skillTools, 'artifact_tool_utils.mjs')));

const original = await fs.readFile(source);
const deck = await PresentationFile.importPptx(await FileBlob.load(source));
if (deck.slides.items.length !== 5) throw new Error('Expected five slides.');
const [, , interaction, prototype, evaluation] = deck.slides.items;
const readTexts = slide => slide.shapes.items.map(shape => shape.text.toString()).filter(Boolean);
const originalSlideTexts = deck.slides.items.map(readTexts);

function findShape(slide, name) {
  const shape = slide.shapes.items.find(item => item.name === name || item.text.toString() === name);
  if (!shape) throw new Error(`Missing shape: ${name}`);
  return shape;
}

function addLabel(slide, name, content, left, top, width, height, style) {
  const shape = slide.shapes.add({
    name,
    geometry: 'textbox',
    position: { left, top, width, height },
    fill: 'none',
    line: { fill: 'none', width: 0 },
  });
  shape.text = content;
  shape.text.style = { typeface: 'SimHei', verticalAlignment: 'middle', wrap: 'none', insets: 0, ...style };
}

function replaceText(shape, next) {
  shape.text.replace(shape.text.toString(), next);
}

const colors = { white: '#FFFAEF', gold: '#F4DBBA', line: '#8C6F56', accent: '#9E471C', ink: '#28221D', muted: '#5D5148' };

const actionPanel = findShape(interaction, '转换示例底板');
const { left, top, width } = actionPanel.position;
actionPanel.position = { left, top, width, height: 126 };

const storageLabel = findShape(interaction, '动作转换例子');
const nextActionLabel = findShape(interaction, '玩偶何时反馈');
const storageText = storageLabel.text.toString();
const nextActionText = nextActionLabel.text.toString();
storageLabel.delete();
nextActionLabel.delete();

addLabel(interaction, '拍的反馈', '拍一下 → 软垫轻点一下', 94, 506, 488, 37, { fontSize: 25, bold: true, color: colors.white });
addLabel(interaction, '捏的反馈', '捏住 → 软垫慢慢鼓起、停留后回落', 600, 506, 580, 37, { fontSize: 25, bold: true, color: colors.white });
interaction.shapes.add({ name: '回放提示分隔线', geometry: 'rect', position: { left: 94, top: 550, width: 1088, height: 1 }, fill: colors.line, line: { fill: 'none', width: 0 } });
addLabel(interaction, '记录的内容', storageText, 94, 566, 488, 30, { fontSize: 20, color: colors.gold });
addLabel(interaction, '同伴的选择', nextActionText, 600, 566, 580, 30, { fontSize: 20, color: colors.gold });

const previousPrototypeSubtitle = '动作回放用于小组活动，轻抱与腹部起伏可单独开启';
replaceText(findShape(prototype, previousPrototypeSubtitle), '首版样机要跑通一轮互动，同伴主动触碰后能摸到上一位留下的拍和捏。');
addLabel(prototype, '使用场景与补充功能', previousPrototypeSubtitle, 72, 175, 1120, 26, { fontSize: 18, color: colors.muted });
addLabel(prototype, '结构要求', '外壳考虑摔落、拉扯和反复按压，表面便于擦洗。', 580, 615, 628, 28, { fontSize: 18, color: colors.muted });

const previousTestSubtitle = '先试轻点和鼓起能否区分，再看同伴能否接上动作。';
replaceText(findShape(evaluation, previousTestSubtitle), '希望孩子能分辨拍和捏的触感提示，并跟做或回给同伴一个动作。');
addLabel(evaluation, '验证顺序', previousTestSubtitle, 72, 365, 1136, 30, { fontSize: 19, color: colors.muted });

const priorScript = await fs.readFile(scriptSource, 'utf8');
const notesByPage = [
  {
    page: 3,
    heading: '0:55–1:45 开开把动作回放给同伴',
    start: '比如我现在是小老师。',
    body: '比如我现在是小老师。我先在开开背上拍两下，停一拍，再捏住一只爪，松开。开开记下顺序、间隔和捏了多久。下一位准备好时，把手搭在另一只爪的软垫上。他会摸到两下轻点，停一下，再感觉软垫慢慢鼓起、回落。老师可以先演示两种手感对应什么动作，也可以暂停这一轮。同伴摸完可以照着做、回一个自己的动作，或者先跳过。开开在中间负责把动作留下来，等同伴愿意接的时候，再放给他。',
    note: '小老师的角色取自课堂观察。动作记录、轻点和软垫起伏的配对是拟验证的设计。',
  },
  {
    page: 4,
    heading: '1:45–2:30 玩偶的交互和结构',
    start: '动作输入先做拍背和捏爪。',
    body: '首版样机先把这一轮做通。拍背感应短触压，捏爪感应两侧同时受压。我会先手动试两种手感，再把传感器和回放接起来，比较固定规则和 AI 的识别误差。外壳也要考虑拉扯、反复按压和清洁。轻抱由老师单独开启，孩子贴近并按住腹部，软臂才靠近。中间留开口，松手或离开就张开，老师也能按停。腹部的慢起伏可以单开。',
    note: '多种软体触觉反馈的技术参考为 IEEE World Haptics 2025，https://ahsanraza92.github.io/assets/Compact_multimodal2025.pdf 。该研究提供实现参考，儿童对本方案的感受需单独验证。',
  },
  {
    page: 5,
    heading: '2:30–3:00 预期效果与验证',
    start: '我先试轻点和鼓起能不能区分，',
    body: '我希望孩子能分辨拍和捏的提示，愿意跟做或回一个动作。我会先试手感，再用同一个小老师活动比较普通布偶和回放样机，记录孩子有没有接下去、老师补了几次提示。轻抱先做台架测试，确认松手和断电都能释放，再由中心评估能不能试用。',
    note: '以上为拟议原型验证。试用安排由中心评估。',
  },
];

let script = priorScript.trimEnd() + '\n';
for (const { page, heading, start, body, note } of notesByPage) {
  const oldParagraph = script.split('\n').find(line => line.startsWith(start));
  if (!oldParagraph) throw new Error(`Missing paragraph for slide ${page}`);
  script = script.replace(oldParagraph, body);
  deck.slides.items[page - 1].speakerNotes.text = [heading, body, note];
}

for (const [index, slide] of deck.slides.items.entries()) {
  const revised = readTexts(slide);
  const missing = originalSlideTexts[index].filter(value => !revised.includes(value));
  if (missing.length) throw new Error(`Original text missing on slide ${index + 1}: ${missing.join(' / ')}`);
}

await (await PresentationFile.exportPptx(deck)).save(candidate);

try {
  await finalizePresentation({
    workspaceDir: workspace,
    candidatePath: candidate,
    finalPath: final,
    explicitTotalSlideCount: 5,
    pythonExecutable: process.env.RUNTIME_PYTHON,
    integrityValidatorPath: path.join(skillTools, 'inspect_presentation_package_integrity.py'),
    layoutValidatorPath: path.join(skillTools, 'inspect_presentation_layout_geometry.py'),
    layoutArgs: ['--expected-slide-size-emu', '12192000,6858000', '--validate-heading-fit'],
    fontPolicy: { basis: 'user_request', families: ['SimHei'] },
    verifyArtifactToolImport: true,
    receiptPath: path.join(build, 'validation.json'),
  });
} catch (error) {
  if (error.code !== 'EPERM' || error.syscall !== 'link' || error.dest !== final) throw error;
  await fs.copyFile(candidate, final, constants.COPYFILE_EXCL);
  if (!(await fs.readFile(candidate)).equals(await fs.readFile(final))) throw new Error('The fallback copy differs from the validated deck.');
}
if (!original.equals(await fs.readFile(source))) throw new Error('The original deck changed.');
if (priorScript !== await fs.readFile(scriptSource, 'utf8')) throw new Error('The original script changed.');
await fs.writeFile(scriptFinal, script, { flag: 'wx' });
console.log(final);
