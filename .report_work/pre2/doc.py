from docx import Document
from docx.shared import Pt,RGBColor, Inches
from docx.oxml import OxmlElement as X
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
d=Document();s=d.sections[0];s.page_width=Inches(8.5);s.page_height=Inches(11)
s.left_margin=s.right_margin=s.top_margin=s.bottom_margin=Inches(1)
for name,size in [('Normal',12),('Title',19),('Heading 1',17),('Heading 2',13)]:
 st=d.styles[name];st.font.name='Times New Roman';st.font.size=Pt(size);st.font.color.rgb=RGBColor.from_string('231F1B');st._element.rPr.rFonts.set(qn('w:eastAsia'),'微软雅黑' if size>12 else '宋体')
 pf=st.paragraph_format;pf.line_spacing=1.15;pf.space_before=Pt(10 if size>12 else 0);pf.space_after=Pt(6)
 for b in st._element.xpath('./w:pPr/w:pBdr'):b.getparent().remove(b)
s.header.paragraphs[0].add_run('浙江大学工业设计毕业设计　　　　　　　　　合拍　／　第二次检查').font.size=Pt(9)
ft=s.footer.paragraphs[0];ft.alignment=1;x=X('w:fldSimple');x.set(qn('w:instr'),'PAGE');ft._p.append(x)
def link(p,t,u):
 h=X('w:hyperlink');h.set(qn('r:id'),p.part.relate_to(u,RT.HYPERLINK,is_external=True));r=p.add_run(t);r.font.size=Pt(10.5);r.font.color.rgb=RGBColor.from_string('176559');r.underline=True;h.append(r._r);p._p.append(h)
p=d.add_paragraph
def h(t):d.add_heading(t,2)
def page(t):d.add_heading(t,1).paragraph_format.page_break_before=True
d.add_heading('《合拍》同伴互动与触觉玩偶调研报告',0)
p('面向自闭症儿童的 AI 智能玩偶设计　　强脑科技与开星果中心联合课题')
h('研究问题')
p('在开星果小组课上，一个孩子想找人一起玩时，怎样选中同伴、发出邀请，又怎样知道对方愿不愿意接？如果同伴还没准备好，一只能保存动作的玩偶能帮上什么忙？')
h('课堂里已经看到了什么')
p('前期旁听的一节六人小组课包含叫名字、按人数凑团和“小老师”示范。有孩子在其他环节需要老师多次邀请，却主动提出带动作并完成示范。另有孩子在凑团时主动邀请同伴。这提示我们，是否参与可能随角色和任务而变。')
p('课堂笔记没有逐次记录孩子找了谁、怎样靠近、对方如何回应。也没有比较孩子主动选择开开、普通玩具和直接邀请的次数。两人的准备时间是否错开，仍是推测。')
h('目前的设计取舍')
p('把同伴共玩作为主线。孩子先用自己熟悉的方式选人和邀请，再决定是否借开开把一段动作留给同伴。开开只保存玩法，不能替孩子认定朋友、表达同意或判断情绪。')
p('陪伴先落实为可以一起看、晚一点加入、随时退出。主动轻抱与腹部起伏暂缓。如果孩子更喜欢安静抱着普通玩偶，就应优先研究材质和可抱性。')
h('调研范围与证据等级')
p('本报告以同伴发起与回应、友谊体验、辅助沟通、社会性触觉为关键词方向，目的性选取 10 篇论文和 20 个案例。文献依据公开全文或摘要，案例依据项目页、研究及综述。各条绿色文字均可点击查源。')
p('下文把课堂见闻、外部研究和待测方案分别说明。外部样本跨年龄、语言能力和场景，不能合并推算中心需求比例。本报告未新增儿童访谈或实验数据。')
page('孩子怎样找到可以一起玩的人？')
p('先区分三件事。老师分配了搭档，孩子自己选了玩伴，双方愿意把游戏继续下去。三者可能出现在同一堂课里，却需要不同的观察证据。')
h('从共同兴趣开始找人')
p('Fox 等访谈了 19 名英国 7 至 11 岁自闭症儿童。共同兴趣有助于维持友谊，有孩子谈到同伴从一起玩转向谈话后，加入变得困难［01］。在中心可以先摆出两种熟悉活动，观察孩子是跟着某个伙伴走，还是先选择游戏再靠近正在玩的人。')
h('把靠近、邀请与应答分开看')
p('Locke 等在小学课间观察中发现，自闭症组约有 30% 的时间独处，对照同学约为 9%［02］。这是时间占比。既不能据此说三成孩子没有朋友，也不能从独处推断孩子正在等待帮助。')
p('观察时先记同伴在做什么，再记发起者是否朝特定对象递物、叫名字、指向空位或重复对方动作。接着看对方有没有接物、移近、摇头或回做。单纯靠近可记为并排活动，指向不清时留作未知［02、03］。')
h('用凑团和小老师两种情境互相核对')
p('凑团时先记录谁决定搭档。若老师点名后孩子才去找人，说明他能执行任务，仍不知道他会主动选谁。若孩子多次跨活动寻找同一人，再通过本人选择核对是否偏好这位伙伴。')
p('小老师示范时记录错过的具体位置。对方没注意到邀请，先试叫名或递物。对方看到了但没看清动作，试一次直接重做。只有对方稍后还想接、原动作却已结束时，才试延迟回放。')
h('怎样理解陪伴')
p('能说出一个朋友与感到有人陪、能求助并不等价［04］。孩子可能想一起完成一件事，也可能只想有人在旁边。可以让孩子指选“自己玩、一起看、一起做”，随后允许改选。没有选择时保留不确定。')
page('两个孩子想交流什么？')
p('Bourque 等分析了 6 名口语有限的学龄前儿童及同伴的交流。最常见的功能是索取物品，评论和请求动作的增长较小，引起注意的变化很少［05］。这提示我们先找出孩子在当前活动中想达成的事，再决定媒介。')
for a,b in [
('我想要这个','伸手、递图片或用原有沟通设备指明物品。先让同伴有机会递给他。如果一张图就能说清，用节奏代替物品名称只会增加学习负担。'),
('我想和你一起玩','叫名字、把物品递向某人，或指向身边的位置。确认对象和对方意愿后才交接开开。把玩偶放到桌面上本身不足以表明在邀请谁。'),
('你看看我是怎么做的','小老师拍两下，等一拍，再捏住爪子。对方可以原样模仿，也可以换成自己的节奏。只有这一层信息需要保存顺序、间隔和时长。'),
('再来一次，或者换我','孩子主动把玩偶递回、再次示范或用熟悉的图卡要求重复。老师先等对方回应，避免每轮都由成人按下回放。记录回复是给同伴的还是只为启动设备。'),
('我想先看，或者到这里就好','给出等待、拒绝和退出的选项。孩子推开、撤手或表示不适时停止输出，不追问原因。没有明显反应单列，不能自动解释成拒绝或同意。')]:
 h(a);p(b)
h('为什么把“拍”和“捏”留给动作')
p('同一记拍打可能是在示范、探索材质，或只是碰到背部。首版由发起者明确交接、接收者主动开始。系统只回放动作，交流的含义由双方在情境里确认。以上五类为观察假设，尚待中心核对。')
cases="""PECS and Pals|图片交换让儿童向同伴提出请求，同伴有明确的应答机会。若孩子要的是某件物品，先保留能指明物品的图片，比较谁真正接到了请求。|https://doi.org/10.1044/2016_JSLHR-L-15-0313
Stay-Play-Talk 与语音生成设备|同伴也学习操作沟通设备，两人在日常活动中练习交流。开开需要让接收者先体验回应方式，测试时记录同伴有没有主动回传。|31855609
I-SOCIALISE 积木小组|三名儿童在成人支持下协作搭建，共同作品给了彼此沟通的理由。合拍可让两人轮流续写一段节奏，以两人是否都贡献动作判断合作。|38095124
Making the Connection 校园项目|研究比较直接支持目标儿童与调动同伴参与的做法。开星果试验也要看搭档能否等待、注意和回应，避免只统计示范者做对几次。|22118062
JASPER 家长介入方案|研究把共同参与作为重要结果。引入开开前先跟随孩子正在玩的内容，观察多一个物件是否打断原有互动。亲子研究不能直接代表同伴关系。|25822242
互惠模仿训练 RIT|研究区分应要求做出的模仿与自发模仿。小老师活动也要分开记录“老师说再做一遍”和孩子自发接续，否则容易高估主动参与。|20155309
Kaspar|身体多处触摸传感器能让机器人对接触作出回应。首版把输入缩到背部和一只爪子，单测搬动时误触，避免玩偶每次被抱起都抢走回合。|https://www.herts.ac.uk/kaspar/meet-kaspar
Keepon|简化的外形和动作也能表现注意方向。开开回放时先关闭无关声音和表情，观察孩子能否把注意力转回发起动作的同伴。|https://publications.ri.cmu.edu/keepon-a-playful-robot-for-research-therapy-and-entertainment
Probo 社交故事|机器人承担讲故事的角色，可以预先示范情境。老师可借普通玩偶先演一遍“先看看”和“可以跳过”，无需为这个环节开发自动对话。|https://cris.vub.be/ws/portalfiles/portal/98480398/autism_probo_revised3_ramo_Interaction_Studies_final2.pdf#page=2
NAO 模仿系统|人形机器人示范与动作识别结合，便于比较动作。合拍把示范权留给儿童，另记创造新动作的回复，避免只奖励复刻。|39795588
MIT Huggable|研究熊用多模态皮肤感知触摸。毛绒层会改变实际受力路径，拟比较裸传感器与套上布套后的信号，确认缝线附近是否漏检。|https://robots.media.mit.edu/wp-content/uploads/sites/7/2015/01/StiehlBreazeal-ACII-2005.pdf
inTouch|两地使用者借力反馈操作仿佛共享的实体。它强调同时参与，合拍则要验证错时是否常见。若两人总能同步，直接共拍可能更合适。|https://tangible.media.mit.edu/project/intouch/
ComTouch|挤压转为对方可感的振动，让触觉与谈话并行。可比较短振与局部轻点，遮住视觉提示后再问体验者分辨出了几次拍打。|https://www.media.mit.edu/publications/comtouch-a-vibrotactile-communication-device/
HandJive|手持装置用力反馈支持双人游戏。合拍可让下一人改变节奏再交还，观察是否出现第二轮自发邀请，避免回放完就只剩设备操作。|165
YourGloves|以手部受力模拟牵手。穿戴过程本身会增加参与步骤，爪垫先试开放式接触，让接收者无需戴手套就能随时移开。|197
RingU|指部振动可传递简短信号，但信号含义依赖约定。先用一个可感知的短点表示一次拍背，不让振动次数承担复杂社交词汇。|410
POKE|以力和振动呈现戳碰。突然触碰可能令人意外，开开把启动权交给接收者，记录预告后仍选择跳过的次数。|393
Hug over a distance|躯干部受力传递远程拥抱。若目标仅是保存同伴动作，环抱并无必要。先比较孩子是否愿意自主抱住无动力布偶。|369
Huggy Pajama|服装将压力分布在胸腹和背部，涉及多处身体接触。即使儿童喜欢柔软外壳，也不能据此认定愿意接受主动加压。首版不采用。|489
The Hug|装置把温度和振动结合来传递亲近感。若同时加热、振动又发声，很难判断偏好来自哪一项。先比较静态柔软与单一节奏输出。|126""".splitlines()
for i,row in enumerate(cases):
 if i%5==0:
  page(['案例 01–05　怎样把交流交给同伴','案例 06–10　谁来示范，谁来回应','案例 11–15　怎样把动作传到手上','案例 16–20　怎样保留接触的选择权'][i//5])
  p(['先比较不需要智能玩偶的活动。共同目标、清楚的指向和愿意等待的同伴，都可能比设备更重要。','从教师、机器人和孩子三种示范者出发，比较谁掌握回合。首版优先保留儿童发起和改变玩法的机会。','这些案例提供触摸感知和反馈的工程参照。远程装置的可行性不能证明同室儿童需要相同功能。','以下案例均引自 Huisman 博士论文表 6.1。方括号为原表引文号。比较反馈部位与退出方式，不把成人设备的参数用于儿童。'][i//5])
 a,b,u=row.split('|');h(f'{i+1:02}　'+a);pp=p(b+'  ');lab='来源'
 if u.isdigit():
  if len(u)<5:lab='表 6.1 ['+u+']';u='https://ris.utwente.nl/ws/portalfiles/portal/6044980/thesis_G_Huisman.pdf#page=119'
  else:u='https://pubmed.ncbi.nlm.nih.gov/'+u+'/'
 link(pp,lab,u)
papers="""Laura Fox 等（2024）|Autism & Developmental Language Impairments|10.1177/23969415241275934|“I need them for my autism, but I don’t know why”: Exploring the friendship experiences of autistic children in UK primary schools|儿童访谈提示，能一起玩什么是交友的重要线索。可让孩子边玩边选伙伴。英国小学生的叙述不能代替中心孩子自己的选择。
Jill Locke 等（2016）|Autism|26341991|Examining playground engagement between elementary school children with and without autism spectrum disorder|分时观察区分独处、共同参与和发起后的回应。对照组来自同伴榜样，组间差距可能偏大。中心宜比较同一搭档的不同活动。
Nirit Bauminger-Zviely 等（2021）|Autism|10.1177/1362361321989919|Naturalistic evaluation of preschoolers’ spontaneous interactions: The Autism Peer Interaction Observation Scale|观察 50 名自闭症学龄前儿童与 35 名对照儿童。借鉴多维行为记录，分别看靠近、模仿和合作。样本有认知能力筛选，不能照搬评分。
N. Bauminger 与 C. Kasari（2000）|Child Development|10834476|Loneliness and friendship in high-functioning children with autism|22 名自闭症儿童都报告至少有一个朋友，但陪伴、安全感和帮助维度与 19 名对照儿童有差距。应询问相处体验。原题保留当时用语。
Kathy S. Bourque 与 Howard Goldstein（2020 卷期）|JSLHR|31855609|Expanding Communication Modalities and Functions for Preschoolers With Autism Spectrum Disorder: Secondary Analysis of a Peer Partner Speech-Generating Device Intervention|二次分析区分索物、请求动作、评论与引起注意。6 人中有 3 人主要使用手势和设备。记录时允许多种表达同时出现，不能用是否说话判断参与。
Ya-Chih Chang 与 Jill Locke（2016）|Research in Autism Spectrum Disorders|27807466|A systematic review of peer-mediated interventions for children with autism spectrum disorder|综述纳入四项学校研究和一项营地研究。应同时看同伴是否学会回应，另查没有老师提示时能否继续。研究数少，不能确定最适合的玩具。
Barry Wright 等（2023）|Health Technology Assessment|38095124|Play brick therapy to aid the social skills of children and young people with autism spectrum disorder: the I-SOCIALISE cluster RCT|学校整群随机试验中，主要结局组间差为 3.74 分，95% 置信区间为 −0.16 至 7.63，包含零。协作玩法吸引人，仍需独立检验社交结果。
Athanasia Kouroupa 等（2022）|PLOS ONE|35731805|The use of social robots with children and young people on the autism spectrum: A systematic review and meta-analysis|研究综合了多种机器人干预，平台与环境有差异。不能从人机活动推断同伴交流改善。应另记设备撤走后孩子有没有继续与原搭档玩。
Gijs Huisman（2017）|IEEE Transactions on Haptics|28092577|Social Touch Technology: A Survey of Haptic Technology for Social Touch|综述梳理传递社会性触摸的技术。应分别检查能否感到、能否分清、是否愿意接触。识别一次触觉信号不等于理解发起者的意图。
M. M. Jung、X. L. Cang、M. Poel 与 K. E. MacLean（2015）|ACM ICMI|10.1145/2818346.2829993|Touch Challenge ’15: Recognizing Social Touch Gestures|CoST 与 HAART 的阵列数据来自不同触摸情境。用自己的布套与传感器重新采样，按参与者划分训练和测试集，避免把同一个人的习惯当成泛化能力。""".splitlines()
for i,row in enumerate(papers):
 if i%5==0:page(['论文与研究者　儿童如何看待同伴','论文与研究者　如何检验设计假设'][i//5])
 a,b,u,t,c=row.split('|');h(f'{i+1:02}　'+a);pp=p();link(pp,t,'https://pubmed.ncbi.nlm.nih.gov/'+u+'/' if u.isdigit() else 'https://doi.org/'+u);pp.add_run('　'+b).font.size=Pt(10);p(c)
page('下一步怎样判断是否需要开开')
h('先核对需求，再比较原型')
p('拟在中心许可、监护人知情同意及儿童愿意的前提下，先看自由活动和教师组织的凑团、小老师任务。只用匿名代号记行为，不采集人脸或声音。每次都允许退出，明确拒绝后不重复邀请。')
p('先问老师最近一次孩子主动找人玩的经过，谁先做了什么，对方如何回应，什么时候需要成人帮忙。再问家长孩子愿意与谁并排玩，什么时候会拿东西给别人看，平时如何表示不想被碰。请双方各举一个不需要玩偶的例子。')
p('给孩子熟悉的游戏和可指选的选项，让他决定跟谁玩、自己玩还是先看看。优先采用已有沟通方式。对方也可拒绝。不要只问“你喜欢开开吗”。')
h('三种条件如何比较')
p('A 直接邀请并当面示范。B 用同形无动力布偶传递，伙伴可请对方重做。C 用同形回放样机，接收者决定何时开始。三组保持搭档、动作难度、教师提示规则一致，轮换顺序，分开记录首次和重复体验。')
p('先做 A 与 B。只有反复看到双方有意愿却错过示范，才进入 C。现有网页只能演示时序。触觉样机需先做成人辨别、误触和停止测试，再经中心评估。')
h('怎样决定保留哪一项功能')
p('若 B 与 C 相近，且两者都比 A 更容易交接，保留普通布偶。若 C 只增加按键次数，先去掉自动反馈。若 C 在多次错时机会中伴随更多自发回传，提示没有增加，孩子也愿意再选，才继续做延迟回放。')
p('若孩子只想安静地靠近或抱住玩偶，单列为陪伴偏好。另比较普通软偶与不使用玩偶时的主动选择，不能把安静停留计作同伴交流。')
page('现场观察记录单')
p('每次邀请填写一份。没有明确对象的独自探索单独记录。无论对方是否接受，都保留这一轮。')
for a,b in [('活动与条件','日期 ________　场次 ____　匿名搭档 ____ / ____　条件 A　B　C\n自由活动　凑团　小老师　其他 ________　首次 / 重复'),('找到了谁','自己选择　老师指定　同伴先来　对象不明\n先选活动还是先找人？原始动作或话语 _____________________'),('想交流什么','索物　加入　分享示范　要求重复　换人　结束　未知\n表达方式与对象 ________________________________________'),('对方怎样回应','接物　回做　改变动作　旁观　拒绝　无明显回应　其他 ____\n发起时刻 ______　首次回应 ______　是否确实错过示范 ______'),('是否继续','回给同伴　只操作设备　离开　共同继续玩　不确定\n成人追加提示 ____ 次　撤去玩偶后 _______________________'),('孩子自己的选择','下轮选 ______　不适或停止信号 ______　如何处理 ________')]:
 h(a);p(b)
h('统计口径')
p('每种条件分别报告原始次数与分母。自发接续率为未追加提示就向搭档回做或发起新动作的轮数除以有效定向邀请轮数。拒绝属于明确回应，单列且不算接续。等待时间只统计有回应的轮次，同时报告未回应数。')
p('有条件时由两名观察者独立记录同一段活动，逐项核对分歧。小样本先报告每对搭档的变化，不推断治疗效果。')
for para in d.paragraphs[-16:]:para.paragraph_format.space_before=Pt(2);para.paragraph_format.space_after=Pt(4)
d.save('../../pre2/合拍_论文与案例调研报告.docx')

