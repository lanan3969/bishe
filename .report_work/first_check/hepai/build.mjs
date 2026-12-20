import fs from 'node:fs/promises';
import { constants } from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const workspace = process.cwd();
const output = path.join(workspace, '汇报');
const build = path.join(workspace, '.report_work', 'first_check', 'hepai');
const source = path.join(output, '第一次选题检查（触觉共玩版）.pptx');
const final = path.join(output, '第一次选题检查（合拍）.pptx');
const candidate = path.join(build, 'candidate.pptx');
const skillTools = String.raw`C:\Users\lanan\.codex\plugins\cache\openai-primary-runtime\presentations\26.1123.11515\skills\presentations\container_tools`;
const runtime = path.join(process.env.RUNTIME_NODE_MODULES, '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
const { FileBlob, PresentationFile } = await import(pathToFileURL(runtime));
const { finalizePresentation } = await import(pathToFileURL(path.join(skillTools, 'artifact_tool_utils.mjs')));

const original = await fs.readFile(source);
const deck = await PresentationFile.importPptx(await FileBlob.load(source));
if (deck.slides.items.length !== 5) throw new Error('Expected five slides.');
const [cover, observations, interaction, prototype, evaluation] = deck.slides.items;
const color = { ink: '#28221D', muted: '#5D5148', accent: '#9E471C', gold: '#E8B16F' };

function findShape(slide, anchor) {
  const shape = slide.shapes.items.find(item => item.name === anchor || item.text.toString() === anchor);
  if (!shape) throw new Error(`Missing source shape: ${anchor}`);
  return shape;
}

function replaceText(slide, replacements) {
  for (const [before, after] of replacements) {
    const shape = findShape(slide, before);
    shape.text.replace(shape.text.toString(), after);
  }
}

function addLabel(slide, name, content, left, top, width, height, style) {
  const box = slide.shapes.add({ name, geometry: 'textbox', position: { left, top, width, height }, fill: 'none', line: { fill: 'none', width: 0 } });
  box.text = content;
  box.text.style = { typeface: 'SimHei', verticalAlignment: 'middle', wrap: 'none', insets: 0, ...style };
}

function place(slide, anchor, changes) {
  const shape = findShape(slide, anchor);
  const { left, top, width, height } = shape.position;
  shape.position = { left, top, width, height, ...changes };
}

findShape(cover, '产品名').delete();
findShape(cover, '作品名称').delete();
addLabel(cover, '项目名称', '合拍', 72, 155, 542, 133, { fontSize: 108, bold: true, color: color.ink });
place(cover, '标题下短线', { top: 317 });
place(cover, '毕业设计题目', { top: 342 });
place(cover, '使用场景', { top: 411 });
place(cover, '核心交互', { top: 446 });
replaceText(cover, [
  ['用于老师带领的小组活动。', '为开星果中心的小组活动设计。'],
  ['把一个孩子的拍、捏变成同伴手里的震动提示。', '开开记下孩子的拍和捏，再用软垫回放给同伴。'],
]);

for (const slide of [observations, interaction, prototype, evaluation]) {
  replaceText(slide, [['开开 · 第一次选题检查', '合拍 · 第一次选题检查']]);
}

replaceText(observations, [
  ['一个孩子做了示范，怎样让同伴用触觉接到他的动作？', '一个孩子做完动作，同伴准备好时还能摸到吗？'],
]);

replaceText(interaction, [
  ['开开把拍、捏变成触觉提示', '开开把动作回放给同伴'],
  ['以小老师带同伴做示范为例', '小老师先做，同伴准备好后再接'],
  ['小老师发出动作', '小老师留下动作'],
  ['在开开的一侧手臂上拍一下，', '在开开背上拍两下，停一拍。'],
  ['再捏住一小会儿。', '再捏住一只爪，然后松开。'],
  ['同伴收到提示', '同伴摸到回放'],
  ['准备好后，摸另一侧手掌。', '把手搭在另一只爪的软垫上。'],
  ['先摸到短震，再摸到较长的震动。', '先摸到两下轻点，隔一拍，'],
  ['再试着照刚才的顺序拍、捏。', '再摸到软垫慢慢鼓起、回落。'],
  ['手掌震动', '爪上软垫'],
  ['拍一下对应短震，捏住片刻对应较长震动。', '开开记下动作顺序、间隔和捏住的时长。'],
  ['开开保留动作顺序和间隔，等同伴主动触碰手掌再回放。', '同伴可以照着做，也可以回一个自己的动作。'],
]);
for (const name of ['发送标注', '左臂引线', '左臂标记']) findShape(interaction, name).delete();
addLabel(interaction, '绘图标注', '开开', 566, 468, 148, 21, { fontSize: 17, color: color.gold, alignment: 'center' });
interaction.images.items[0].alt = '开开形象彩铅稿，右侧引线标出拟设置回放软垫的爪部。';

replaceText(prototype, [
  ['课堂共玩使用触压与反馈，陪伴模式提供独立的身体反馈', '动作回放用于小组活动，轻抱与腹部起伏可单独开启'],
  ['共玩模式', '动作回放'],
  ['手臂感知拍、捏，另一侧手掌给出震动提示。', '拍背感应短触压，捏爪感应两侧同时受压。'],
  ['比较个性化动作识别与固定阈值的误触。', '另一只爪上的软垫做轻点和缓慢鼓起。'],
  ['老师开启，孩子贴近并按住触区后，软臂靠近。', '老师开启后，孩子贴近并按住腹部触区，软臂靠近。'],
  ['松手、离开、老师按停或断电时，双臂张开。', '松手、离开、老师按停或断电时，双臂应张开。'],
  ['样机顺序', '原型验证'],
  ['布样先试触感与退出方向，再做气动台架。', '先用手动软垫试手感，再做动作识别和自动回放。'],
  ['分开测试肩部微动、腹部起伏与复位。', '先用固定规则识别，再比较 AI 能否减少误判。'],
]);

replaceText(evaluation, [
  ['先确认同伴能否根据触觉提示分辨并尝试模仿拍、捏。', '先试轻点和鼓起能否区分，再看同伴能否接上动作。'],
  ['能保留动作的开开', '能回放动作的开开'],
  ['共玩记录', '课堂观察'],
  ['同伴能否根据震动尝试模仿，老师补了几次提示。', '同伴是否跟做或接一个动作，老师补了几次提示。'],
  ['孩子能否自主启停，是否误触，撤离和断电时能否释放。', '检查自主启停、误触，以及撤离或断电后的释放。'],
]);

const speech = [
  ['选题介绍', '0:00–0:20', '各位老师好，我的毕设叫《合拍》，是和强脑科技、开星果中心合作的智能玩偶设计。我想让开开记下一个孩子的拍和捏，等同伴准备好时，再把动作回放给他。', '封面为本人提供的开开原型参考照片。'],
  ['课堂观察与设计问题', '0:20–0:55', '我在开星果旁听了一节六个孩子的小组课。有个孩子在几个环节需要老师反复邀请，但他自己提出想当小老师，而且完成了带领动作的任务。还有个孩子会在凑团时主动邀请同伴。所以我把原型放在一个孩子做示范、另一个孩子接下去的场景里。如果两个人准备好的时间不同，玩偶能不能先把动作留一下？', '课堂片段来自本人参访开星果中心时的单次小组课观察。'],
  ['开开把动作回放给同伴', '0:55–1:45', '比如我现在是小老师。我先在开开背上拍两下，停一拍，再捏住一只爪，松开。开开会记下顺序、间隔和捏了多久。下一位准备好时，把手搭在另一只爪的软垫上。他会摸到两下轻点，停一下，再感觉软垫慢慢鼓起来，随后回落。老师可以先演示两种手感对应什么动作。同伴摸完可以照着做，也可以回一个自己的动作，或者先跳过。开开做的是把上一个孩子的动作留下来，在下一个孩子愿意接的时候再放给他。', '小老师的角色取自课堂观察。动作记录、轻点和软垫起伏的配对是拟验证的设计。'],
  ['玩偶的交互和结构', '1:45–2:30', '动作输入先做拍背和捏爪。拍背看一次短触压，捏爪看两侧是不是一起被压住。我会先手动做出两种手感，再用传感器和固定规则接起来，看 AI 有没有必要加入。陪伴时，老师单独开启，孩子贴近并按住腹部，软臂才轻轻靠近。中间留出开口，松手或离开时就张开，老师也能按停。腹部的慢起伏可以单开。', '多种软体触觉反馈的技术参考为 IEEE World Haptics 2025，https://ahsanraza92.github.io/assets/Compact_multimodal2025.pdf 。该研究提供实现参考，儿童对本方案的感受需单独验证。'],
  ['预期效果与验证', '2:30–3:00', '我先试轻点和鼓起能不能区分，再用同一个小老师活动比较普通布偶和回放原型，记录孩子有没有跟做或接一个动作，以及老师一共补了几次提示。轻抱先做台架测试，确认松手和断电都能释放，再由中心评估能不能试用。', '以上为拟议原型验证；试用安排由中心评估。'],
];
for (const [index, [title, timing, body, evidence]] of speech.entries()) {
  deck.slides.items[index].speakerNotes.text = [`${timing} ${title}`, body, evidence];
}

const spoken = '# 合拍｜第一次选题检查 3 分钟讲稿\n\n建议在 0:20、0:55、1:45、2:30 左右换页。第 3 页可以用手比划「拍两下、停一拍、捏住再松开」，下一句接着讲同伴手里摸到什么。\n\n' +
  speech.map(([title, timing, body], index) => `## 第 ${index + 1} 页　${title}　${timing}\n\n${body}`).join('\n\n') + '\n';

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
  if (!(await fs.readFile(candidate)).equals(await fs.readFile(final))) throw new Error('The linked fallback differs from the validated deck.');
}
if (!original.equals(await fs.readFile(source))) throw new Error('The original deck changed.');
await fs.writeFile(path.join(output, '3分钟讲稿（合拍）.md'), spoken, { flag: 'wx' });
console.log(final);
