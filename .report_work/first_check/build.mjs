import fs from 'node:fs/promises';
import { constants } from 'node:fs';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

const workspace = process.cwd();
const build = path.join(workspace, '.report_work', 'first_check');
const output = path.join(workspace, '汇报');
const skill = String.raw`C:\Users\lanan\.codex\plugins\cache\openai-primary-runtime\presentations\26.1123.11515\skills\presentations`;
const photo = String.raw`C:\Users\lanan\AppData\Local\Temp\codex-clipboard-fa53931e-8a45-47bc-bdc7-d68be3d89daf.jpg`;
const artifactPath = path.join(process.env.RUNTIME_NODE_MODULES, '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
const { Presentation, PresentationFile } = await import(pathToFileURL(artifactPath).href);
const { finalizePresentation } = await import(pathToFileURL(path.join(skill, 'container_tools', 'artifact_tool_utils.mjs')).href);
const deck = Presentation.create({slideSize:{width:1280,height:720}});
const theme = {paper:'#F9F4EA', ink:'#28221D', muted:'#5D5148', line:'#DBCDBE', accent:'#9E471C', soft:'#F3DFC9', gold:'#E8B16F', dark:'#332820', white:'#FFFAEF', sage:'#DCE6D9', green:'#385849', brown:'#73492F'};
const font = 'SimHei';
const blank = {fill:'none',width:0};
let index = 0;

function shape(s, type, x,y,w,h, fill='none', stroke='none', sw=0, extras={}) {
  return s.shapes.add({name:`${type}-${++index}`,geometry:type,position:{left:x,top:y,width:w,height:h},fill,line:{fill:stroke,width:sw,style:'solid'},...extras});
}
function text(s,value,x,y,w,h,o={}) {
  const el = s.shapes.add({name:value.replace(/\n/g,' ').slice(0,42),geometry:'textbox',position:{left:x,top:y,width:w,height:h},fill:'none',line:blank});
  el.text=value;
  el.text.style={typeface:font,fontSize:o.size??24,bold:o.bold??false,color:o.color??theme.ink,alignment:o.align??'left',verticalAlignment:o.valign??'middle',wrap:o.wrap??'none',insets:0};
  return el;
}
function box(s,x,y,w,h,fill,stroke='none',sw=0) { return shape(s,'rect',x,y,w,h,fill,stroke,sw); }
function dot(s,x,y,d,fill,stroke='none',sw=0) { return shape(s,'ellipse',x,y,d,d,fill,stroke,sw); }
function rule(s,x,y,w,h=2,color=theme.line) { return box(s,x,y,w,h,color); }
function curve(s, name, x,y,w,h, commands, fill, stroke, sw=0) {
  return s.shapes.add({name,geometry:'custom',position:{left:x,top:y,width:w,height:h},fill,line:{fill:stroke,width:sw,style:'solid'},customPaths:[{width:w,height:h,commands}]});
}
const M=(x,y)=>({moveTo:{x,y}});
const L=(x,y)=>({lineTo:{x,y}});
const B=(x1,y1,x2,y2,x,y)=>({cubicBezTo:{x1,y1,x2,y2,x,y}});
const Z=()=>({close:{}});
function slide(n,title,sub,dark=false) {
  const s=deck.slides.add(); s.background.fill=dark?theme.dark:theme.paper;
  const fg=dark?theme.white:theme.ink;
  const quiet=dark?'#F0D3AD':theme.muted;
  text(s,title,70,54,1138,78,{size:51,bold:true,color:fg});
  if(sub)text(s,sub,72,141,1120,36,{size:23,color:quiet});
  rule(s,72,664,1136,1,dark?'#6D5948':theme.line);
  text(s,'开开 · 第一次选题检查',72,676,290,24,{size:16,color:quiet});
  text(s,`${String(n).padStart(2,'0')} / 05`,1120,676,88,24,{size:16,color:quiet,align:'right'});
  return s;
}

const speech=[
  ['选题介绍','0:00–0:20','各位老师好，我的毕设是自闭症 AI 智能玩偶设计，与强脑科技开星果中心合作。图中间的树懒是开开的原型。我想把它放进有老师带领的教室里，帮助两个孩子接上彼此的动作。'],
  ['课堂观察与设计问题','0:20–0:55','参观时我旁听了一节六名孩子参加的小组课。有个孩子在一些环节里需要老师反复邀请，但当他提出想当小老师、真的轮到他时，完成得还不错。还有一个孩子会主动叫同伴一起站到垫子上。我想沿着这两种已经出现的主动性来做设计。比如一个孩子已经做了示范，另一个还没准备好，能不能把这一次动作先留住，等他准备好再接？'],
  ['同伴接动作','0:55–1:45','以小老师活动为例。老师先安排两个人，一位做示范，一位接动作。第一个孩子拍开开的肚子两下，玩偶把这两下先留住。第二个孩子可以等一会儿。准备好时，他摸一下另一侧的手掌，就能听到两下很短的声音，或感到两下轻震。他可以照着拍，也可以接一个新动作给同伴。老师依然决定谁参与、何时结束。这个操作也可以放进音乐模仿或轮流游戏。我先做一段动作的交接，看看玩偶能不能让两个孩子真的接上彼此。'],
  ['原型和设计要求','1:45–2:30','共玩时，我先用腹部和手臂的触压感知记录动作，用短音或轻震回放。AI 只试一件事，看看少量示范能不能比固定阈值更好地区分主动拍捏和搬动误触。陪伴是辅助功能。老师开启后，孩子贴近并按住专用触区，软臂从肩部慢慢靠近，两只手之间一直留着出口。孩子松手或离开，软臂就张开。腹部的慢起伏也能单独使用。我会先做布样验证触感和退出，再在台架上测主动结构。'],
  ['预期效果与验证','2:30–3:00','我会在相同的课堂任务里比较普通布偶和交互原型，记录孩子能否接上同伴的动作，以及老师补了几次提示。陪伴功能单独看孩子能否自主启停、误触时能否松开。第一次检查，我希望先确定这套交互是否值得做，再根据原型测试决定哪些功能留下。']
];
const sources=[
  '封面照片由本人提供，中央树懒为开开原型。首次检查要求以学校提供的时间规划图为准。',
  '现场材料：本人前期参访开星果中心的单次课堂旁听记录，见《毕设交接说明_v2_2026-11-24》第五节。课堂观察用于提出设计问题。',
  '依据：小老师环节是现场观察，拍两下的完整过程是拟议交互演示。成人参与的游戏活动参考 NICE CG170 第 1.3.1 节，https://www.nice.org.uk/guidance/cg170/chapter/Recommendations 。',
  '软体气动结构参考 Harvard Whitesides Group，https://www.gmwgroup.harvard.edu/soft-robotics 。活动部件的机械安全评估参考 GB 6675.2-2025，https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=D58D37320C452464E2FBEABC7DA709BB 。本页是结构示意。',
  '内容为拟议验证方法。儿童试用以中心沟通、监护人知情同意和儿童愿意参与为前提。主动软臂先完成台架和机械安全评估。'
];

// Cover uses the supplied photograph and points to its central figure.
{
  const s=deck.slides.add(); s.background.fill=theme.paper;
  box(s,0,0,24,720,theme.accent);
  text(s,'浙江大学工业设计毕业设计',75,100,515,37,{size:23,color:theme.muted});
  text(s,'自闭症 AI',72,187,575,81,{size:67,bold:true});
  text(s,'智能玩偶设计',72,270,590,89,{size:71,bold:true});
  rule(s,77,387,58,5,theme.accent);
  text(s,'开开和同伴接动作',76,413,580,59,{size:34,bold:true,color:theme.accent});
  text(s,'强脑科技 · 开星果中心联合课题',77,513,566,38,{size:23,color:theme.muted});
  text(s,'第一次选题检查',77,601,286,35,{size:20,color:theme.muted});
  const image = s.images.add({blob:new Uint8Array(await fs.readFile(photo)),contentType:'image/jpeg',alt:'开开原型在照片中央，左右是两个人形玩偶',fit:'contain',position:{left:679,top:85,width:520,height:520}});
  box(s,679,85,520,520,'none',theme.line,2);
  box(s,884,152,111,38,theme.white);
  text(s,'开开原型',889,154,101,34,{size:21,bold:true,align:'center'});
  rule(s,937,190,2,38,theme.white);
  dot(s,933,224,10,theme.white);
  text(s,'原型参考照片',679,617,520,30,{size:17,color:theme.muted,align:'right'});
}

{
  const s=slide(2,'小组课里的主动参与','开星果中心的一次小组课旁听');
  const observations=[
    {n:'01',x:72,title:'孩子主动争取角色',lines:['一名孩子在几个环节需要反复邀请。','当他主动提出担任小老师时，','他完成了带领动作的任务。']},
    {n:'02',x:670,title:'孩子主动找同伴',lines:['在按人数站到垫子上的游戏里，','一名孩子会邀请另一名孩子加入。','老师也会示范怎样继续邀请。']}
  ];
  for(const entry of observations){
    rule(s,entry.x,221,515,2,theme.line);
    text(s,entry.n,entry.x,238,65,53,{size:40,color:theme.accent});
    text(s,entry.title,entry.x+77,242,426,51,{size:30,bold:true});
    entry.lines.forEach((line,i)=>text(s,line,entry.x,318+i*43,520,40,{size:25,color:theme.muted}));
  }
  rule(s,638,225,1,205,theme.line);
  box(s,72,508,1136,109,theme.soft);
  text(s,'设计问题',92,526,135,29,{size:19,bold:true,color:theme.accent});
  text(s,'一个孩子做了示范，另一个可以等准备好再接吗？',92,561,1087,42,{size:31,bold:true});
}

{
  const s=slide(3,'同伴准备好再接动作','小老师活动中的一轮交互示意',true);
  const steps=[
    {x:72,n:'01',title:'孩子先示范',line1:'小老师拍开开的肚子两下。',line2:'触压传感器记录这两下。'},
    {x:460,n:'02',title:'开开把动作留住',line1:'玩偶暂时保留一个节奏。',line2:'同伴可以先等一等。'},
    {x:846,n:'03',title:'同伴取回并接动作',line1:'同伴摸另一侧手掌，收到短音',line2:'或轻震，再模仿或接一个新动作。'}
  ];
  rule(s,111,271,1010,2,'#846D5A');
  for(const entry of steps){
    dot(s,entry.x,247,50,theme.gold);
    text(s,entry.n,entry.x,248,50,49,{size:21,bold:true,align:'center'});
    text(s,entry.title,entry.x,331,360,48,{size:29,bold:true,color:theme.white});
    text(s,entry.line1,entry.x,399,364,34,{size:21,color:theme.white});
    text(s,entry.line2,entry.x,435,364,34,{size:21,color:theme.white});
  }
  box(s,72,538,1136,75,'#47382D');
  text(s,'老师安排角色，可暂停或清除本轮。',91,551,542,47,{size:21,color:'#F4DBBA'});
  text(s,'同一操作也能用于音乐模仿或轮流游戏。',624,551,563,47,{size:21,color:'#F4DBBA',align:'right'});
}

{
  const s=slide(4,'玩偶的交互和结构','课堂共玩使用触压与反馈，陪伴模式提供独立的身体反馈');
  box(s,72,208,462,415,'#F1E4D4');
  text(s,'轻抱结构示意',93,225,411,34,{size:19,bold:true,color:theme.accent});
  const armStroke='#8A5838';
  const armLeft=[M(94,8),B(66,0,19,25,7,67),B(0,96,11,117,28,116),B(44,116,52,100,55,84),B(61,60,77,54,98,50),Z()];
  const armRight=[M(4,8),B(34,0,81,25,92,67),B(100,96,89,117,72,116),B(56,116,48,100,45,84),B(39,60,23,54,2,50),Z()];
  curve(s,'左软臂示意',157,369,100,120,armLeft,armStroke,'none');
  curve(s,'右软臂示意',349,369,100,120,armRight,armStroke,'none');
  shape(s,'ellipse',226,341,154,195,'#BE7B42');
  shape(s,'ellipse',233,269,141,121,'#D49A5D');
  shape(s,'ellipse',249,284,109,82,'#FFEDD1');
  dot(s,272,311,9,theme.dark);dot(s,325,311,9,theme.dark);
  shape(s,'ellipse',294,317,20,15,theme.dark);
  curve(s,'开开微笑示意',291,338,26,10,[M(0,0),B(8,10,18,10,26,0)],'none',theme.dark,2);
  shape(s,'ellipse',262,414,83,71,'#EDB77D',theme.accent,2);
  text(s,'腹部起伏',261,435,85,26,{size:17,bold:true,align:'center',color:theme.dark});
  dot(s,236,378,15,theme.gold);dot(s,353,378,15,theme.gold);
  rule(s,110,389,58,1,theme.brown);
  text(s,'肩部微动',92,363,105,25,{size:17,color:theme.brown});
  rule(s,185,546,235,1,theme.brown);
  rule(s,185,537,1,10,theme.brown);rule(s,420,537,1,10,theme.brown);
  text(s,'两只手之间留开口',142,553,319,36,{size:20,bold:true,align:'center'});
  const rows=[
    {y:208,title:'共玩模式',a:'腹部与手臂感知拍、捏，短音或轻震回放。',b:'比较个性化动作识别与固定阈值的误触。'},
    {y:345,title:'陪伴模式',a:'老师开启，孩子贴近并按住触区后，软臂靠近。',b:'松手、离开、老师按停或断电时，双臂张开。'},
    {y:482,title:'样机顺序',a:'布样先试触感与退出方向，再做气动台架。',b:'分开测试肩部微动、腹部起伏与复位。'}
  ];
  for(const row of rows){
    rule(s,579,row.y,629,1,theme.line);
    text(s,row.title,580,row.y+14,626,37,{size:26,bold:true,color:theme.accent});
    text(s,row.a,580,row.y+60,628,30,{size:22});
    text(s,row.b,580,row.y+91,628,30,{size:22});
  }
}

{
  const s=slide(5,'预期效果与验证','先确认一个孩子的动作能不能被另一个孩子接上');
  box(s,72,224,1136,133,theme.sage);
  text(s,'用同一个小老师活动比较',94,238,1088,37,{size:22,bold:true,color:theme.green});
  text(s,'普通布偶',94,285,450,47,{size:36,bold:true});
  rule(s,637,282,2,58,'#A6B9A6');
  text(s,'能保留动作的开开',665,285,520,47,{size:36,bold:true});
  rule(s,72,403,1136,1,theme.line);
  text(s,'共玩记录',72,418,222,50,{size:28,bold:true,color:theme.accent});
  text(s,'同伴有没有接上动作，老师补了几次提示。',306,421,890,44,{size:25});
  rule(s,72,482,1136,1,theme.line);
  text(s,'陪伴单独检查',72,498,222,49,{size:28,bold:true,color:theme.accent});
  text(s,'孩子能否自主启停，是否误触，撤离和断电时能否释放。',306,502,895,44,{size:25});
  rule(s,72,561,1136,1,theme.line);
  text(s,'先成人演示和台架测试，再由中心评估是否进入试用。',72,584,1128,44,{size:23,color:theme.muted});
}

for (const [i,s] of deck.slides.items.entries()) {
  s.speakerNotes.text=[`${speech[i][1]} ${speech[i][0]}`,speech[i][2],sources[i]];
}
const candidate=path.join(build,'candidate.pptx');
const final=path.join(output,'第一次选题检查.pptx');
await (await PresentationFile.exportPptx(deck)).save(candidate);

const rehearsal='# 开开第一次选题检查｜3 分钟讲稿\n\n建议换页时间为 0:20、0:55、1:45、2:30。第 3 页可以用手势拍两下，停半拍再讲同伴怎么接。正文按这版练一遍，再根据自己的语速做微调。\n\n'+speech.map(([title,time,body],i)=>`## 第 ${i+1} 页　${title}　${time}\n\n${body}`).join('\n\n')+'\n';
await fs.writeFile(path.join(output,'3分钟讲稿.md'),rehearsal,'utf8');

const reminder=`# 第一次选题检查答辩提醒

## 上场前

- 第 1 页只交代课题和开开形象。画面是已有的树懒原型，第 4 页是拟做的结构示意。
- 第 2 页讲亲眼看到的两件事。第 3 页的拍打接力是设计演示，把两者的时间和性质讲准确。
- 把时间留给第 3 页。第 4 页先讲共玩如何收、放动作，再讲轻抱怎样靠近、怎样松开。快超时就略去第 4 页的气动细节。
- 预期效果用“希望观察到”“准备比较”。手边准备一份离线能打开的 PPT，提前看投影上的图和字号。

## 预计会被追问

**普通布偶也能做，为什么需要开开？**

普通布偶可以传递，老师也可以带着拍。开开额外做的是留住一个孩子刚才发出的节奏，在同伴准备好时再用触感或短音回放。我会用同一个任务比较两种布偶。如果老师提示次数和同伴接动作的情况没有明显区别，就继续检验这段回放有没有保留价值。

**AI 具体用在哪里？**

基础回放用简单规则就能实现。我会先测固定阈值，观察搬动、抱住时有多少误触，再用少量示范尝试识别这个孩子常用的拍、捏方式。只有识别能减少误触或操作负担，AI 才有留下的理由。轻抱的触发和释放走独立控制条件。

**孩子怎么从轻抱里退出？**

双臂从肩部轻微靠近，手掌之间留有开口。陪伴模式由老师开启，孩子贴近并持续按住专用触区才启动。松手、抽离、老师按停或断电都应回到张开位置。先用布样验证退出方向，再在台架上测接触力和释放，确认后才讨论儿童试用。

**共玩与陪伴为什么放在同一只开开上？**

两种用法都围绕孩子主动触碰和玩偶给出身体反馈。共玩给同伴留一个动作，陪伴时则由孩子自己控制起伏或轻抱。老师分别开启，课堂共玩优先。样机先把主玩法做通，再看陪伴是否适合进入同一个实物原型。

**怎么证明设计有效？**

先把“有效”限定为这次设计能观察到的现象。同一课堂任务、相近指导方式下，比较是否接上回合、补了几次提示，同时记录退出或误触。它验证的是玩法和使用方式，临床疗效需要另外的研究。

**第一次检查后最先做哪一步？**

用普通布偶和成人手动播放两下反馈演示完整一轮。随后做腹部输入、另一侧取回的最低功能版本。软臂和腹部起伏先做独立台架，先看能否复位和自由抽离，再考虑装进玩偶。

## 资料备查

- [NICE CG170 第 1.3.1 节](https://www.nice.org.uk/guidance/cg170/chapter/Recommendations)
- [Harvard Whitesides Research Group 软体机器人资料](https://www.gmwgroup.harvard.edu/soft-robotics)
- [GB 6675.2-2025 玩具安全 第 2 部分](https://openstd.samr.gov.cn/bzgk/std/newGbInfo?hcno=D58D37320C452464E2FBEABC7DA709BB)
`;
await fs.writeFile(path.join(output,'答辩提醒.md'),reminder,'utf8');

for(const [i,s] of deck.slides.items.entries()){
  const image=await deck.export({slide:s,format:'png',scale:1});
  await fs.writeFile(path.join(build,`slide-${i+1}.png`),new Uint8Array(await image.arrayBuffer()));
}
const finalization={
  workspaceDir:workspace,candidatePath:candidate,finalPath:final,explicitTotalSlideCount:5,
  pythonExecutable:process.env.RUNTIME_PYTHON,
  integrityValidatorPath:path.join(skill,'container_tools','inspect_presentation_package_integrity.py'),
  layoutValidatorPath:path.join(skill,'container_tools','inspect_presentation_layout_geometry.py'),
  layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-bullet-geometry','--validate-heading-fit'],
  fontPolicy:{basis:'design',families:[font]},
  verifyArtifactToolImport:true,
  receiptPath:path.join(build,'validation.json')
};
let result;
try {
  result=await finalizePresentation(finalization);
} catch(error) {
  if(error.code!=='EPERM' || error.syscall!=='link' || error.dest!==final) throw error;
  // The finalizer reaches this hard-link only after validating the unchanged candidate.
  const hash=async file=>createHash('sha256').update(await fs.readFile(file)).digest('hex');
  const verifiedHash=await hash(candidate);
  await fs.copyFile(candidate,final,constants.COPYFILE_EXCL);
  if(verifiedHash!==await hash(final)) throw new Error('Delivered presentation differs from the validated candidate');
  result={publicationMethod:'exclusive byte-identical copy',sha256:verifiedHash};
  await fs.writeFile(finalization.receiptPath,JSON.stringify(result,null,2));
}
console.log(JSON.stringify({final,slides:deck.slides.items.length,characters:speech.map(row=>row[2].length),validation:result},null,2));
