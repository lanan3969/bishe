import fs from 'node:fs/promises'
import path from 'node:path'
import {pathToFileURL as url} from 'node:url'
const dir='C:/Users/lanan/.codex/plugins/cache/openai-primary-runtime/presentations/26.1218.11356/skills/presentations/container_tools/',D=process.env.D
const {Presentation,PresentationFile,FileBlob}=await import(url(D+'/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs'))
const {finalizePresentation,makeSpeakerNotesParagraphs}=await import(url(dir+'artifact_tool_utils.mjs'))
const {defineLayoutSlot,fillLayoutSlot}=await import(url(dir+'native_layout_slots.mjs'))
const fontPolicy={basis:'design',families:['Microsoft YaHei']},deck=Presentation.create({slideSize:{width:1280,height:720}}),brown='#37281F',rust='#9D461E',green='#206957'
let s,script=''
const style=(size,bold,color)=>({typeface:'Microsoft YaHei',fontSize:size+'pt',color,bold,insets:0,wrap:'none',verticalAlignment:'middle'})
const pos=(left,top,width,height)=>({left,top,width,height})
const m=deck.masters.add('合拍'),l=deck.layouts.add('研究与设计');l.setParentLayoutId(m.id)
const slot=defineLayoutSlot(l,{name:'Title',type:'title',index:0,position:pos(70,48,1150,80),style:style(33,true,brown)})
function tx(t,x,y,w,h,size=19,b=false,c=brown,name='正文'){let a=s.shapes.add({name,geometry:'textbox',position:pos(x,y,w,h),fill:'none',line:{style:'solid',fill:'none',width:0}});a.text=t;a.text.style=style(size,b,c)}
function slide(t,cues,sources){s=deck.slides.add(t=='合拍'?{}:{layoutId:l.id});s.background.fill='#FAF6ED';if(t!='合拍')fillLayoutSlot(s,slot,t);s.speakerNotes.text=makeSpeakerNotesParagraphs({cues:[cues],sources});script+='## '+t+'\n\n'+cues+'\n\n'}
async function pic(f,x,y,w,h){s.images.add({blob:await fs.readFile(f),contentType:'image/png',fit:'contain',alt:f.includes('demo')?'离线原型实际回放画面':'开开彩铅概念稿',position:pos(x,y,w,h)})}
function row(y,label,a,b){tx(label,72,y,295,75,23,true,rust,'Panel heading');tx(a+'\n'+b,380,y,845,84,19)}
const report='《合拍》同伴互动与触觉玩偶调研报告'
slide('合拍','各位老师好，上次汇报后，我把问题往前推了一步。孩子在什么情况下想找同伴一起玩？如果两个人已经能直接玩起来，开开还需要做什么？这次我先聚焦同伴共玩，把主动轻抱放到后面。',['第一次选题检查，合拍完善版讲稿及开开彩铅稿'])
tx('浙江大学工业设计毕业设计　第二次检查',75,90,570,46,16,false,rust)
tx('合拍',68,189,515,146,80,true,brown,'Title')
tx('面向自闭症儿童的 AI 智能玩偶设计',75,355,620,56,23,true,rust,'Subtitle')
tx('小组课上，孩子怎样邀请同伴？\n开开能帮他们把游戏接下去吗？',75,445,615,97,22)
tx('强脑科技与开星果中心联合课题',75,609,570,44,16)
await pic('../first_check/color_revision/开开彩铅稿.png',655,65,580,580)
slide('孩子怎样找到一起玩的人？','在开星果的一节六人课上，有孩子主动要求当小老师，也有孩子在凑团时主动邀请同伴。但我还没有记录他为什么选那个人。英国的儿童访谈给了一个线索，可能先有共同喜欢的游戏，才有靠近的理由。下一次我会把老师指定、孩子自选和对方有没有接分开记。',[report+'，第 1–2 页','https://doi.org/10.1177/23969415241275934','https://pubmed.ncbi.nlm.nih.gov/26341991/'])
row(170,'一节六人小组课','有孩子主动申请当“小老师”，也有孩子在凑团时邀请同伴。','课堂笔记还没记下他为什么选这个人，对方又怎样回应。')
row(318,'19 名儿童的访谈','英国小学生提到，共同兴趣能帮助交友。','下次先看孩子是跟着熟悉的伙伴走，还是先被游戏吸引。')
row(466,'课间独处时间','自闭症组独处约占课间时间的 30%，对照组约为 9%。','仅凭独处时长，无法判断孩子想独自玩还是想加入。')
tx('资料来源　开星果小组课旁听笔记，Fox 等（2024），Locke 等（2016）。两项研究均非中心样本。',72,635,1150,38,13,false,green)
slide('什么时候用图片，什么时候用动作？','我比较了二十个案例和十篇论文。图片交换适合说清想要什么，积木协作给伙伴一个共同任务。六名儿童的辅助沟通研究里，最常见的是索取物品。所以我不打算给拍两下硬配一句“和我玩”。邀请还是由孩子自己发出，开开只负责保存那一段很难用话讲清楚的节奏。',[report+'，第 3–9 页','https://pubmed.ncbi.nlm.nih.gov/31855609/','https://doi.org/10.1044/2016_JSLHR-L-15-0313'])
tx('20 个案例与 10 篇论文中，最影响设计的是“孩子想让对方做什么”。',72,148,1150,47,19,false,green)
row(231,'“我想要这个”','在一项 6 名学龄前儿童参与的辅助沟通研究中，索物最常见。','递图片或指向实物能说清要什么，拍打节奏很难做到。')
row(368,'“跟我这样玩”','孩子先叫名字或递出玩偶，再示范拍背和捏爪。','如果同伴错过示范，开开可以留住动作，等他准备好再放。')
row(505,'“我想先看看”','同伴可以在旁边看、晚一点加入，或直接跳过这一轮。','首版保留这些选择，暂缓主动轻抱。')
tx('资料来源　Bourque 与 Goldstein（2020），PECS and Pals。后两种情境是待验证的设计假设。',72,635,1140,38,13,false,green)
slide('数字原型已经能记录节奏，等同伴准备好再回放','现场可以载入示例，也可以直接拍两下，停一下，按住捏爪再松开。点交给同伴后，先选先看看，它会继续等。再点回放，第三个动作持续的时间跟刚才按住的时间一样。这里用屏幕模拟手感。下一步会用压力传感器试拍和捏，先做规则识别，再看是否值得引入 AI。',[report+'，案例 11–14、论文 09–10','合拍离线原型，示例节奏截图'])
await pic('demo.png',42,170,694,451)
for(let [i,t,a] of [[0,'已完成的网页原型','记录拍背的时刻和捏爪的时长。\n同伴可等待、回放或跳过。'],[1,'下一步做触觉样机','记录背部短压和双侧捏爪，回放时\n用轻点和爪垫鼓起区分两种动作。'],[2,'AI 是否有用？','用同一批动作比较规则和模型，\n看哪种更少把搬动误判为拍打。']]){tx(t,767,170+i*151,475,50,21,true,rust,'Panel heading');tx(a,767,225+i*151,485,78,18)}
tx('画面为离线原型截图。实体触感与识别准确率尚未测试。',70,639,1140,36,14,false,green)
slide('怎样判断孩子是否需要一只能回放的玩偶？','我会先观察直接邀请和普通布偶交接。如果同伴确实想接，但经常错过动作，再比较带回放的样机。最值得看的是，他摸完以后有没有把一个动作回给刚才的伙伴。如果只是一直按设备，或者普通布偶已经一样好，我就不加回放。孩子愿意安静地抱着它，也会单独记作陪伴偏好。',[report+'，第 10–11 页。以下为计划，尚无现场对照结果。'])
row(159,'先看直接邀请','同一对搭档先当面示范，再用普通布偶交接。','记录谁选了谁、谁主动发起，以及同伴有没有错过动作。')
row(296,'再试延迟回放','若同伴愿意接却常错过示范，再加入同形回放样机。','轮换三种条件的顺序，保持动作难度和教师提示规则一致。')
row(433,'看回应给了谁','比较自发回给同伴的比例、老师追加提示次数和再次选择。','单独记录只操作玩偶、选择旁观和明确拒绝的回合。')
tx('如果普通布偶也能让两人继续玩，就保留更简单的方案。',72,592,1160,71,24,true,green)
await fs.writeFile('../../pre2/合拍_三分钟讲稿.md',script)
const candidatePath=path.resolve('draft.pptx'),finalPath=path.resolve('../../pre2/合拍_第二次开题汇报.pptx')
await(await PresentationFile.exportPptx(deck)).save(candidatePath)
let p=await PresentationFile.importPptx(await FileBlob.load(candidatePath))
for(let [i,slide] of p.slides.items.entries())await fs.writeFile(i+'.png',new Uint8Array(await(await p.export({slide,format:'png',scale:1})).arrayBuffer()))
await finalizePresentation({workspaceDir:path.resolve('../..'),candidatePath,finalPath,pythonExecutable:D+'/python/python.exe',integrityValidatorPath:dir+'inspect_presentation_package_integrity.py',layoutValidatorPath:dir+'inspect_presentation_layout_geometry.py',layoutArgs:['--expected-slide-size-emu','12192000,6858000','--validate-bullet-geometry'],explicitTotalSlideCount:5,fontPolicy,verifyArtifactToolImport:true,receiptPath:path.resolve('result.json')})

