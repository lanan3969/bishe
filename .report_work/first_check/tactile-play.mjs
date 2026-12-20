import fs from 'node:fs/promises';
import { constants } from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const workspace = process.cwd();
const output = path.join(workspace, '汇报');
const root = path.join(workspace, '.report_work', 'first_check');
const build = path.join(root, 'tactile_revision');
const source = path.join(output, '第一次选题检查（课堂情境版）.pptx');
const final = path.join(output, '第一次选题检查（触觉共玩版）.pptx');
const candidate = path.join(build, 'candidate.pptx');
const scriptPath = path.join(output, '3分钟讲稿.md');
const qaPath = path.join(output, '答辩提醒.md');
const skillTools = String.raw`C:\Users\lanan\.codex\plugins\cache\openai-primary-runtime\presentations\26.1123.11515\skills\presentations\container_tools`;
const runtime = path.join(process.env.RUNTIME_NODE_MODULES, '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
const { FileBlob, PresentationFile } = await import(pathToFileURL(runtime));
const { finalizePresentation } = await import(pathToFileURL(path.join(skillTools, 'artifact_tool_utils.mjs')));

await fs.mkdir(build, { recursive: true });
const sourceBytes = await fs.readFile(source);
const deck = await PresentationFile.importPptx(await FileBlob.load(source));
if (deck.slides.items.length !== 5) throw new Error('Expected five slides.');
const [cover, observations, interaction, prototype, evaluation] = deck.slides.items;
const color = { ink:'#28221D',muted:'#5D5148',accent:'#9E471C',line:'#DBCDBE',wash:'#F3DFC9',white:'#FFFAEF',soft:'#F4DBBA',gold:'#E8B16F',track:'#78624F',brown:'#47382D' };

function label(slide, name, content, left, top, width, height, options = {}) {
  const box = slide.shapes.add({ name, geometry:'textbox', position:{left,top,width,height}, fill:'none', line:{fill:'none',width:0} });
  box.text = content;
  box.text.style = {typeface:'SimHei', fontSize:options.size??23, color:options.color??color.ink, bold:options.bold??false, alignment:options.align??'left', verticalAlignment:'middle', wrap:'none', insets:0};
}
function rectangle(slide, name, left, top, width, height, fill, geometry='rect') {
  slide.shapes.add({name, geometry, position:{left,top,width,height},fill,line:{fill:'none',width:0}});
}
function revise(slide, before, after) {
  const shape = slide.shapes.items.find(item => item.name === before);
  if (!shape) throw new Error(`Missing source text: ${before}`);
  shape.text.replace(before, after);
}

// Cover. Reuse the proven photo and callout on the right, and make the product description readable at a glance.
for (const shape of [...cover.shapes.items]) {
  if (shape.position.left > 40 && shape.position.left < 650) shape.delete();
}
label(cover,'学校与课题','浙江大学工业设计毕业设计',76,96,560,38,{size:23,color:color.muted});
label(cover,'产品名','开开',73,157,535,96,{size:78,bold:true});
label(cover,'作品名称','触觉共玩',74,252,565,78,{size:58,bold:true});
rectangle(cover,'标题下短线',77,353,57,4,color.accent);
label(cover,'毕业设计题目','面向自闭症儿童的 AI 智能玩偶设计',77,374,578,40,{size:27,bold:true,color:color.accent});
label(cover,'使用场景','用于老师带领的小组活动。',77,428,557,33,{size:22,color:color.muted});
label(cover,'核心交互','把一个孩子的拍、捏变成同伴手里的震动提示。',77,463,565,35,{size:22,color:color.muted});
rectangle(cover,'课题信息分隔线',77,534,535,1,color.line);
label(cover,'课题合作方','强脑科技 · 开星果中心联合课题',77,550,570,30,{size:19,color:color.muted});
label(cover,'汇报阶段','第一次选题检查',77,587,300,30,{size:19,color:color.muted});

revise(observations,'一个孩子做了示范，另一个可以等准备好再接吗？','一个孩子做了示范，怎样让同伴用触觉接到他的动作？');

for (const element of [...interaction.shapes.items, ...interaction.images.items]) {
  if (element.position.top < 660) element.delete();
}
const white = {color:color.white};
const gold = {color:color.gold};
const soft = {color:color.soft};
label(interaction,'第3页标题','开开把拍、捏变成触觉提示',70,54,1138,78,{...white,size:49,bold:true});
label(interaction,'示例说明','以小老师带同伴做示范为例',72,141,1120,36,{...soft,size:23});

const sketch = path.join(root,'color_revision','开开彩铅稿.png');
interaction.images.add({blob:new Uint8Array(await fs.readFile(sketch)),contentType:'image/png',fit:'contain',alt:'开开彩铅草图，两边手臂分别用于发出动作和接收触觉提示。',position:{left:507,top:202,width:266,height:266}});
for (const [name,x] of [['发出',72],['接收',856]]) {
  rectangle(interaction,`${name}分隔线`,x,215,350,1.4,color.track);
}
label(interaction,'左侧孩子','小老师发出动作',72,230,370,51,{...white,size:30,bold:true});
label(interaction,'发送动作1','在开开的一侧手臂上拍一下，',72,293,374,36,{...white,size:23});
label(interaction,'发送动作2','再捏住一小会儿。',72,329,374,36,{...white,size:23});
label(interaction,'右侧孩子','同伴收到提示',856,230,350,51,{...white,size:30,bold:true});
label(interaction,'接收动作1','准备好后，摸另一侧手掌。',856,293,350,36,{...white,size:23});
label(interaction,'接收动作2','先摸到短震，再摸到较长的震动。',856,329,350,36,{...white,size:22});
label(interaction,'对同伴的回应','再试着照刚才的顺序拍、捏。',856,369,350,34,{...soft,size:21});

label(interaction,'发送标注','拍 · 捏',440,350,88,29,{...gold,size:18});
rectangle(interaction,'左臂引线',440,379,98,1.5,color.gold);
rectangle(interaction,'左臂标记',535,376,7,7,color.gold,'ellipse');
label(interaction,'接收标注','手掌震动',750,350,102,29,{...gold,size:18,align:'right'});
rectangle(interaction,'右臂引线',735,379,118,1.5,color.gold);
rectangle(interaction,'右臂标记',731.5,376,7,7,color.gold,'ellipse');

rectangle(interaction,'转换示例底板',72,489,1136,114,color.brown);
label(interaction,'动作转换例子','拍一下对应短震，捏住片刻对应较长震动。',94,508,1100,37,{...white,size:26,bold:true});
label(interaction,'玩偶何时反馈','开开保留动作顺序和间隔，等同伴主动触碰手掌再回放。',94,555,1100,32,{...soft,size:21});

revise(prototype,'腹部与手臂感知拍、捏，短音或轻震回放。','手臂感知拍、捏，另一侧手掌给出震动提示。');
revise(evaluation,'先确认一个孩子的动作能不能被另一个孩子接上','先确认同伴能否根据触觉提示分辨并尝试模仿拍、捏。');
revise(evaluation,'同伴有没有接上动作，老师补了几次提示。','同伴能否根据震动尝试模仿，老师补了几次提示。');

const speech = [
  ['选题介绍','0:00–0:20','各位老师好，我的毕设是开开触觉共玩设计，与强脑科技开星果中心合作。我想在老师带领的小组活动里，把一个孩子的拍、捏变成另一个孩子能在手里感觉到的提示。','封面照片为本人提供的开开原型参考图。'],
  ['课堂观察与设计问题','0:20–0:55','我在中心旁听过一节六个孩子的课。有个孩子在几个环节需要老师反复邀请，但主动提出当小老师之后，能带着大家做动作。还有个孩子在凑团时会主动邀请同伴。我想保留孩子自己发起的机会。比如他示范了一次，另一个孩子没有马上跟上，能不能把动作留住，等对方愿意参与时，用手就能接到？','课堂片段来自本人前期参访开星果中心的单次小组课旁听。'],
  ['开开把拍、捏变成触觉提示','0:55–1:45','比如老师请一个孩子做小老师，他在开开的一侧手臂上拍一下，再捏住一小会儿。开开先把动作的顺序和间隔存下来，把拍一下变成短震，把捏住变成较长的震动。另一个孩子准备好时，把手放到另一侧手掌，手里就能感觉到先短后长的两段震动。他可以照这个提示试着拍、捏，再做给小老师看。开开在中间做的是保存动作，再用触觉提示把它交给同伴。孩子决定什么时候来接，老师安排谁先做、什么时候换轮。','小老师来自现场观察。拍、捏与震动的对应是本课题拟做的交互。'],
  ['原型和设计要求','1:45–2:30','首版先用手臂的触压传感器识别拍和捏，用另一侧手掌的小振动模块回放。AI 要验证的是，能不能从少量示范识别一个孩子常用的动作，并减少搬动时的误触。陪伴功能单独开启。孩子贴近并按住专用触区时，软臂轻轻靠近，双臂中间留着开口。松手或离开时，软臂张开。腹部的慢起伏可以单独启用。我会先做布样试触感和退出方向，再做台架。','软体气动结构参考 Harvard Whitesides Group，https://www.gmwgroup.harvard.edu/soft-robotics 。机械安全参考 GB 6675.2-2025，https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=D58D37320C452464E2FBEABC7DA709BB 。本页是原型设想。'],
  ['预期效果与验证','2:30–3:00','我会用同一个小老师活动比较普通布偶和交互原型，看看孩子能不能分辨短震和较长的震动、会不会跟着尝试模仿，也记录老师补了几次提示。陪伴功能另测启停、误触和释放。第一次检查要先确定这套交互是否值得做，后面再根据样机测试调整。','拟议的原型验证方法。主动软臂先完成台架与机械安全评估，儿童试用由中心评估。'],
];
for (const [i,[title,time,body,sourceNote]] of speech.entries()) {
  deck.slides.items[i].speakerNotes.text=[`${time} ${title}`,body,sourceNote];
}

const scriptBefore = await fs.readFile(scriptPath,'utf8');
const script = '# 开开第一次选题检查｜3 分钟讲稿\n\n建议换页时间为 0:20、0:55、1:45、2:30。第 3 页可以用手势示意「拍一下，再捏住」，停一拍再讲同伴怎样摸到短震和长震。\n\n' +
  speech.map(([title,time,body], i)=>`## 第 ${i+1} 页　${title}　${time}\n\n${body}`).join('\n\n') + '\n';
const qaBefore = await fs.readFile(qaPath,'utf8');
const qa = qaBefore
  .replace('第 3 页的拍打接力是设计演示','第 3 页的拍、捏与震动提示是设计演示')
  .replace('普通布偶可以传递，老师也可以带着拍。开开额外做的是留住一个孩子刚才发出的节奏，在同伴准备好时再用触感或短音回放。我会用同一个任务比较两种布偶。如果老师提示次数和同伴接动作的情况没有明显区别，就继续检验这段回放有没有保留价值。','普通布偶可以让两个孩子一起玩。开开增加的是触觉提示，把一侧手臂收到的拍、捏转换成另一侧手掌的短震和较长震动，等同伴主动触碰再回放。我会在同一个任务里比较两种布偶，观察同伴能否察觉提示、尝试模仿，以及老师补了几次提示。')
  .replace('共玩给同伴留一个动作','共玩把拍、捏转成同伴手里的震动提示')
  .replace('用普通布偶和成人手动播放两下反馈演示完整一轮。随后做腹部输入、另一侧取回的最低功能版本。','先用布偶和可手动触发的震动模块演示短震、长震。随后做一侧感知拍、捏、另一侧手掌回放的最低功能版本。');

await (await PresentationFile.exportPptx(deck)).save(candidate);
try {
  await finalizePresentation({workspaceDir:workspace,candidatePath:candidate,finalPath:final,explicitTotalSlideCount:5,
    pythonExecutable:process.env.RUNTIME_PYTHON,
    integrityValidatorPath:path.join(skillTools,'inspect_presentation_package_integrity.py'),
    layoutValidatorPath:path.join(skillTools,'inspect_presentation_layout_geometry.py'),
    layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-heading-fit'],fontPolicy:{basis:'design',families:['SimHei']},
    verifyArtifactToolImport:true,receiptPath:path.join(build,'validation.json')});
} catch(error) {
  if(error.code!=='EPERM'||error.syscall!=='link'||error.dest!==final) throw error;
  const checkedBytes=await fs.readFile(candidate);
  await fs.copyFile(candidate,final,constants.COPYFILE_EXCL);
  if(!checkedBytes.equals(await fs.readFile(final))) throw new Error('The output differs from the validated file.');
}
if (!sourceBytes.equals(await fs.readFile(source))) throw new Error('The source deck changed.');
if (scriptBefore !== await fs.readFile(scriptPath,'utf8') || qaBefore !== await fs.readFile(qaPath,'utf8')) throw new Error('The speaking materials changed during editing.');
await Promise.all([
  fs.writeFile(path.join(build,'3分钟讲稿（修改前）.md'),scriptBefore,{flag:'wx'}),
  fs.writeFile(path.join(build,'答辩提醒（修改前）.md'),qaBefore,{flag:'wx'}),
].map(operation => operation.catch(error => {if (error.code !== 'EEXIST') throw error;})));
await Promise.all([fs.writeFile(scriptPath,script),fs.writeFile(qaPath,qa)]);
console.log(final);
