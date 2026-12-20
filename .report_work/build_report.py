from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
import json

ROOT = Path(r'C:\Users\lanan\Desktop\毕设')
WORK = ROOT / '.report_work'
WORK.mkdir(exist_ok=True)
OUT = ROOT / '自闭症AI智能玩偶初步调研与方案构思.docx'
FONT = r'C:\Windows\Fonts\msyh.ttc'
REFS = {
1: ('世界卫生组织', '自闭症', '2025年9月17日', 'https://www.who.int/zh/news-room/fact-sheets/detail/autism-spectrum-disorders'),
2: ('国家卫生健康委妇幼健康司', '0～6岁儿童孤独症筛查干预服务规范试行文件解读', '2022年9月21日', 'https://www.nhc.gov.cn/fys/c100077/202209/fd3b15770009489bb3fc75c9fdc9a9ee.shtml'),
3: ('NICE', 'Autism spectrum disorder in under 19s support and management  CG170', '2013年发布，2021年更新', 'https://www.nice.org.uk/guidance/cg170/chapter/key-priorities-for-implementation'),
4: ('BrainCo 强脑科技', 'Bridging the Gap Enhancing Social Skills in Children with BCI Technology', '官方产品介绍', 'https://www.brainco.cn/en-US/news/nb3b3m9ekxo4hnu8whhyc7kv'),
5: ('BrainCo 强脑科技', 'BrainCo 强脑科技介绍手册 2506', '2025年，开星果产品页', 'https://www.worldrobotconference.com/profile/robot/download/2025/07/21/20250721112107000522_20250721112107A113.pdf'),
6: ('Wang X N, Zhang T, Han B C, et al.', 'Wearable EEG Neurofeedback Based-on Machine Learning Algorithms for Children with Autism: A Randomized, Placebo-controlled Study', 'Current Medical Science, 2024, 44(6): 1141–1147. DOI 10.1007/s11596-024-2938-3', 'https://pubmed.ncbi.nlm.nih.gov/39565505/'),
}

def flow(name, boxes, alt1, alt2):
    im = Image.new('RGB', (1800, 320), 'white')
    d = ImageDraw.Draw(im)
    f = ImageFont.truetype(FONT, 34)
    fs = ImageFont.truetype(FONT, 30)
    widths = 405
    centers = []
    for i, text in enumerate(boxes):
        x = 6 + i*461
        centers.append(x+widths/2)
        d.rounded_rectangle((x, 12, x+widths, 145), radius=12, fill='#F2F6F6', outline='#A8B8B8', width=2)
        bb = d.multiline_textbbox((0, 0), text, font=f, spacing=9, align='center')
        d.multiline_text((x+(widths-(bb[2]-bb[0]))/2, 34), text, font=f, fill='#172B2B', spacing=9, align='center')
        if i<3:
            ax=x+widths+10
            d.line((ax,78,ax+32,78), fill='#405C5C', width=3)
            d.polygon([(ax+32,78),(ax+21,71),(ax+21,85)], fill='#405C5C')
    d.line((centers[1],146,centers[1],173,28,173,28,232), fill='#819292',width=2)
    d.text((55,189),alt1,font=fs,fill='#303C3C')
    d.text((55,246),alt2,font=fs,fill='#303C3C')
    path=WORK/(name+'.png')
    im.save(path)
    return path

flows=[
flow('flow_turn',['成人选定同伴\n示范传递','儿童传玩偶\n或指向同伴','同伴回应\n完成一轮','成人具体肯定\n换人或结束'], '无回应 → 留出等待 → 成人示范；拒绝 → 跳过或暂停', '语音未识别 → 改用指向或成人确认，不反复要求开口'),
flow('flow_need',['成人摆出\n两个真实选项','儿童按触区\n指认或说短语','玩偶简短转述\n成人确认意思','成人回应需要\n继续或休息'], '无回应 → 减少选项或暂停；拒绝 → 接受并结束该次邀请', '语音未识别 → 改用触摸或实物指认，成人及时回应'),
flow('flow_transition',['成人设置\n现在和下一步','展示下一步\n短语提示一次','儿童参与收尾\n或表达暂停','成人陪同转换\n确认新活动'], '无回应 → 等待并示范第一步；拒绝 → 成人了解原因再协商', '口语未听懂 → 成人确认；需要喝水或休息可随时中断'),
flow('flow_lead',['儿童选节奏\n或简单动作','儿童先做\n成人跟着做','邀请另一人\n模仿或轮换','儿童选继续\n换玩法或结束'], '无回应 → 成人先示范或暂停；拒绝 → 不要求完成模仿', '动作或声音未识别 → 成人确认，保留原节奏共同玩耍')
]

doc=Document()
sec=doc.sections[0]
sec.page_width=Cm(21);sec.page_height=Cm(29.7)
sec.top_margin=Cm(1.9);sec.bottom_margin=Cm(1.8)
sec.left_margin=Cm(2.15);sec.right_margin=Cm(2.15)
sec.footer_distance=Cm(.8)

def style_font(style,name,size,bold=False):
    s=doc.styles[style];s.font.name=name;s.font.size=Pt(size);s.font.bold=bold;s.font.italic=False;s.font.color.rgb=RGBColor(0,0,0)
    rf=s.element.get_or_add_rPr().get_or_add_rFonts()
    for key in ['eastAsia','ascii','hAnsi']:rf.set(qn('w:'+key),name)
    return s

s=style_font('Normal','宋体',10.5)
s.paragraph_format.line_spacing=Pt(17)
s.paragraph_format.space_after=Pt(6)
s.paragraph_format.first_line_indent=Pt(21)
s.paragraph_format.widow_control=True
for sty,size in [('Title',21),('Subtitle',10),('Heading 1',15),('Heading 2',11.5),('Heading 3',10.5)]:
    s=style_font(sty,'微软雅黑',size,sty not in ['Subtitle'])
    s.paragraph_format.first_line_indent=Pt(0)
    s.paragraph_format.space_before=Pt(10 if sty!='Title' else 0)
    s.paragraph_format.space_after=Pt(6)
    s.paragraph_format.keep_with_next=True
    s.paragraph_format.line_spacing=1.15
style_font('Caption','微软雅黑',9)
doc.styles['Caption'].paragraph_format.first_line_indent=Pt(0)
doc.styles['Caption'].paragraph_format.space_after=Pt(5)
for sty in doc.styles:
    for border in list(sty.element.iter(qn('w:pBdr'))):
        border.getparent().remove(border)

def link(p,text,url,size=None):
    h=OxmlElement('w:hyperlink');h.set(qn('r:id'),p.part.relate_to(url,RT.HYPERLINK,is_external=True))
    r=OxmlElement('w:r');rp=OxmlElement('w:rPr')
    c=OxmlElement('w:color');c.set(qn('w:val'),'255E6A');rp.append(c)
    if size:
        sz=OxmlElement('w:sz');sz.set(qn('w:val'),str(int(size*2)));rp.append(sz)
    r.append(rp);t=OxmlElement('w:t');t.text=text;r.append(t);h.append(r);p._p.append(h)

def p(text='',refs=(),lead=None,small=False):
    q=doc.add_paragraph()
    if lead:
        q.paragraph_format.first_line_indent=Pt(0)
        q.add_run(lead+'  ').bold=True
    q.add_run(text)
    for n in refs:link(q,f' [{n}]',REFS[n][3])
    if small:
        q.paragraph_format.line_spacing=Pt(14)
        for run in q.runs:run.font.size=Pt(9)
    return q

def h(text,level=1):return doc.add_paragraph(text,'Heading '+str(level))
def newpage():doc.add_page_break()
def picture(i,caption):
    q=doc.add_paragraph();q.paragraph_format.first_line_indent=Pt(0);q.paragraph_format.space_after=Pt(0)
    q.paragraph_format.line_spacing=1
    run=q.add_run();shape=run.add_picture(str(flows[i]),width=Cm(16.5))
    shape._inline.docPr.set('descr',caption+'。包括正常互动，以及无回应、拒绝和识别失败的替代路径。')
    q.paragraph_format.keep_with_next=True
    q=doc.add_paragraph(caption,'Caption')
    q.paragraph_format.line_spacing=Pt(12)

footer=sec.footer.paragraphs[0]
footer.alignment=WD_ALIGN_PARAGRAPH.CENTER
footer.paragraph_format.first_line_indent=Pt(0)
run=footer.add_run();run.font.size=Pt(9)
fld=OxmlElement('w:fldSimple');fld.set(qn('w:instr'),'PAGE');run._r.addnext(fld)
doc.core_properties.title='自闭症AI智能玩偶初步调研与方案构思'
doc.core_properties.subject='工业设计毕业设计阶段调研与概念比较'
doc.core_properties.author=''
doc.core_properties.keywords='孤独症,工业设计,智能玩偶,开星果,交互设计'

# Page 1
doc.add_paragraph('自闭症AI智能玩偶设计','Title')
doc.add_paragraph('初步调研结果与方案构思    浙江大学工业设计毕业设计    2026年10月','Subtitle')
h('一 项目背景与初步判断')
p('这次走访让我开始重新理解“智能玩偶”可以承担的角色。课堂里的儿童并不是始终主动或始终被动，同一个孩子会随着活动内容、角色安排和教师支持出现不同的参与状态。因此，我希望先找到一个具体而可观察的互动环节，再考虑玩偶的形态与AI功能。目前更值得探索的是：它能否帮助孩子表达一次需要、邀请另一个人，或更清楚地知道接下来要做什么。')
h('项目场景与调研方式',2)
p('本课题与强脑科技联合开展。前期我们走访了公司及开星果中心，与对接教师交流，参观不同活动空间，并旁听一节六名儿童参与的小组课。以下记录以走访后的回忆为基础，教师分别记为A、B，儿童沿用匿名编号；无法准确对应编号的事件不作归属。它能够帮助提出设计问题，但不足以代表所有孤独症儿童，也不构成临床评估。')
h('从能力与支持需要理解差异',2)
p('自闭症也称孤独症谱系障碍，涉及社交沟通以及重复、受限的行为和兴趣等特征。儿童在理解、表达、感知和日常适应方面的需要各不相同，不能只按“爱不爱说话”排成一条轻重顺序。早期支持很重要：我国相关服务规范重点覆盖0～6岁儿童，并强调早发现、早干预；这也不意味着超过某个年龄就不再有支持价值。',refs=(1,2))
p('对设计而言，年龄只能提供初步范围，更需要确认儿童是否理解一个简单提示、能否用动作或声音做选择，以及对哪种反馈感到舒适。目标也不宜统一设为“像普通孩子一样社交”，而应与儿童及家庭的实际生活相联系。')
h('强脑科技与脑电训练的关系',2)
p('强脑科技将开星果定位为结合可穿戴脑机接口、专业训练内容与神经反馈的社交沟通训练系统。可以把其基本机制理解为：采集脑电信号，提取特征，再将结果转为训练中的反馈。设备佩戴在头部，并不等于能直接读取想法；现有信息也不足以确认本次看到的型号、采集位置和游戏算法。',refs=(4,5))
p('一项相关随机安慰对照研究纳入60名3～6岁儿童；在两组同时接受相近行为干预的条件下，经过60次训练，主动神经反馈组在表达性语言及包含共同注意的认知觉知指标上改善更多。研究包含企业研究人员，结果对应特定系统与训练条件，不能直接作为本课题玩偶有效性的证明。',refs=(6,))

# Page 2
newpage();h('二 走访中看到的空间与互动')
h('中心环境与服务流程',2)
p('中心给我的整体印象是近似环形的组织方式：中部似乎是教师办公区域，周围分布洽谈室和不同教室。部分房间以动物图案命名，我们还参观了海洋和大树主题的活动空间，以及放有小型教具、用于感知相关活动的教室。另一些空间布置了做饭、店铺等生活情境。大树主题房间外有呈现不同心情的角色图案墙面。这些记录反映的是当时的空间印象，不等同于准确平面图或正式课程分类。')
p('据对接教师介绍，新入中心的儿童会先接受评估，再安排教师与相应课程。让我印象较深的是，教师没有用一个统一的终点解释“康复完成”：有的家庭更关心语言表达，有的更关心与人相处。家长对孩子成长的期待很具体，也存在差异。对玩偶的设计目标，可能也需要从“提高社交能力”继续缩小到一种能进入日常生活的能力。')
h('进入教室前的探索与回应',2)
p('在入口附近，两名儿童与一名同行成人蹲在地上活动。为便于记录，我将这名成人称为教师A，但其身份尚不能完全确定。A带我们去找教师B时，其中一名男孩跟了过来，随后反复拨弄B办公处蚊帐的边缘，经提醒后才离开。A多次呼唤他返回，过程中他又注意到一辆电动车的储物处，拉开拉链并谈到里面的头盔。关于头盔归属的对话，我没有听清。')
p('这段经历让我注意到，成人希望儿童转移注意、儿童正在探索的物品，以及现场的语言提示，可能并不处在同一节奏上。但单凭这一幕，无法判断他是否听见、理解，或为何没有立即回应。若玩偶也只会重复叫名字，未必能解决同样的问题；提示的时机、对象和等待方式都需要验证。')
h('熟悉物品与陌生人的出现',2)
p('在一间教室门口，一名儿童下课后提到自己的物品，教师随后拿来水杯和一件衣物。他看到我们时显得有些拘谨。由于没有听清物品名称，也不了解他平时的表现，这里不把这种反应解释为固定的性格或症状。它提醒我，访客本身就可能改变儿童当下的状态，观察者需要为这种影响留出位置。')
h('小组课堂的组织方式',2)
p('旁听开始时为两名教师带六名儿童，之后增加到三名教师。通常一人主持活动，另外两人提供个别提醒、陪同和秩序支持。课堂包含自我介绍、动物叫声点名、音乐模仿、寻找同伴、按人数凑团以及翻卡片等活动，具体先后顺序有些已记不清。椅子上贴有儿童自己的照片，大家会据此寻找座位。')
p('这使我看到，参与课堂并不只依靠听懂语言：照片、教师示范、物品位置和同伴行动都在提供线索。产品若能利用儿童已经理解的线索，可能比重新引入一套复杂指令更容易进入活动。')

# Page 3
newpage();h('三 小组课堂中的关键观察')
h('参与状态会随角色发生变化',2)
p('1号对音乐和游戏表现积极，多次希望担任“小老师”，也常主动搬椅子、寻找同伴。2号在多个环节表现出不愿参与，需要一名教师持续陪同；但当他想当小老师并获得机会后，完成情况相对不错。这一前后变化比“积极”或“抗拒”的固定标签更值得保留：角色的自主性可能影响参与，但还需要再次观察才能判断。')
p('自我介绍时，有些儿童主动上前，另一些需要点名。介绍后，教师还会追问大家刚才介绍的同伴叫什么。动物点名则把回应转成模仿叫声。可见同一个“回应别人”的目标，可以通过不同表达形式进入，不必只依赖完整说句子。')
h('儿童之间已经存在主动联系',2)
p('按人数站到垫子上凑团时，4号会主动邀请5号。需要更多人时，教师示范如何叫其他同伴加入；后续也出现儿童主动邀请的情况，但我无法准确确认是哪位儿童发起。小猫抓鱼活动中，孩子们需要通过呼唤名字寻找同伴，有的则会直接走向遮挡处寻找。对“找到人”的理解，与教师希望练习的“叫名字”可能并不完全一致。')
p('这些片段表明，设计可以从儿童已有的邀请、寻找和共同活动出发。玩偶的反馈需要让参与者知道如何继续，也要允许指向、递出物品等表达方式，不能把完成某个口语形式作为唯一成功标准。')
h('想参与某个角色不等于接受全部规则',2)
p('5号希望当小猫，却在轮到自己被抓时表示不愿意，即使教师提出陪同也没有立刻接受。她也曾在活动中提出喝水，教师让她等这个游戏结束后再一起喝。这些情况让我意识到，“喜欢游戏”“愿意扮演角色”和“接受身体接近或等待”是不同问题。产品需要能够表达与承接拒绝，不能只提供“做对了”的反馈。')
p('我还看到5号多次用手触碰耳部，嘴周看起来有些红肿；原因并不清楚。发奖励前，6号因觉得消毒用品气味不好闻而起初拒绝使用，稍后接受了。这两件事不能合并证明某一种感官特征，但足以提醒设计者留意个体对接触、气味和反馈方式的不同接受程度。')
h('奖励与教师支持共同维持活动',2)
p('课堂采用累计三个勾领取食品奖励的方式。2号曾被擦去已得的勾，后续又积累到奖励条件；最后各名儿童都获得了奖励。不能仅凭一次观察判断这种安排的效果，更不能直接照搬为玩偶的自动奖惩规则。奖励之外，教师持续解释、示范、等待和调整角色，同样构成活动得以继续的条件。')
p('水杯带子过长导致杯子接近地面、搬椅子时出现抬拖推等不同方式、翻卡片时有卡片受损，这些小事也说明，实物产品必须适应儿童真实的拿取和操作。课后，主课教师在门口与家长交流；中心里的表现如何延续到家中，仍需通过后续访谈了解。')

# Page 4
newpage();h('四 从观察形成的设计要求')
p('目前的调研更适合提出可检验的设计假设。我把目标暂定为：在成人陪同下，用容易理解的实体交互，支持儿童与另一个人完成一次有意义的交流。NICE指南提出根据发展水平调整游戏互动，并关注视觉支持及个体感官需要；这些原则可以帮助约束设计，但不代表下述玩偶方案已经具有干预效果。',refs=(3,))
h('让儿童知道自己可以怎样参与',2)
p('照片座椅、教师示范及小老师角色，提示我们把抽象要求转成可见、可做的行动。每次只给一个简短提示，如“给妈妈”“轮到你”“先收好”；语句长度与难度由教师确认。先留出等待，再由成人示范或减少步骤，避免玩偶连续追问。无需开口时，也可通过指认、传递、触摸或动作回应。')
h('让回应到达真实的人',2)
p('同伴邀请和喝水请求分别对应发起互动与表达需要。玩偶应帮助对方发现这些表达，并由成人或同伴作出回应。即时反馈可以是“你告诉我了”“我们轮流玩”等具体短语，也可以只保留儿童接受的视觉信号。一次互动是否成功，应看双方是否理解并回应，不能只看孩子是否按指令完成。')
h('为不同状态保留退出方式',2)
p('无回应、拒绝和识别失败需要分别处理：无回应时等待并检查提示是否合适；拒绝时停止本次邀请，由成人了解原因；识别失败时改用触摸或成人确认。表达喝水、休息等基本需要不以完成任务为前提，不自动清空奖励，也不把“乖乖坐好”作为所有功能的进入条件。重复操作若没有造成伤害或妨碍沟通，可以被接纳。')
h('先保证实体交互可理解且可维护',2)
p('外形不宜只追求柔软可爱，还要考虑摔落、拉扯、拆解和重复按压。优先探索轻量软体外壳、较大的固定触区和成人才能开启的电子模块仓；避免儿童可接触的小零件、长挂绳及夹手运动机构。可拆洗外套与内部封闭模块分离，清洁后由成人复位。具体尺寸、材料和耐久要求需要在年龄与使用方式确定后验证。')
p('声、光、振动分别可关闭，先从一种可接受的反馈开始，再按个体情况调整。复杂机械动作暂不作为前提。开开形象的树懒特征可作为探索起点，但是否容易握持、愿意接触，需要实物测试。')
h('AI只承担能验证的任务',2)
p('优先考虑少量短语识别、基于成人确认记录的提示建议，以及活动素材推荐；儿童端规则和话语保持可控。不能从沉默推断情绪，也不能从按压次数生成能力分数。原型先保存匿名事件计数，语音仅在主动操作时采集，默认不留存原始录音；若使用云端识别，需另行明确监护人授权及数据去向。脑电协同留作后续企业接口讨论。')

# Page 5
newpage();h('五 初步方案构思')
h('方案一 轮到你啦',2)
p('依据与目标：从凑团邀请、呼唤同伴和照片座椅出发，把“轮到谁”做成可以拿取和传递的线索，练习发起与回应。参与者为两名儿童与教师，家庭中可换成儿童与家长。',lead='定位')
p('采用便于递出的软体开开玩偶，腹部设固定的大触区，成人端选择参与者及其熟悉称呼。教师先示范把玩偶递给同伴；儿童传递或指向对方后，对方回应，再决定换人或结束。不要求对视或说出完整句子。',lead='一次互动')
picture(0,'图1 轮到你啦的交互过程')
p('短语识别仅帮助辨认成人预先设置的少量称呼，目标对象由指向或成人确认。玩偶无法可靠地自动判断是否传给正确的人。识别不清时保留实物传递；儿童端提示可由教师手动触发。',lead='AI与构成')
p('难点是多人声音混杂、争抢以及只关注玩偶。先用布偶和教师触发的短语演示，观察儿童是否主动把互动转向同伴、需要几次提示、是否愿意传出；再判断电子识别是否必要。',lead='验证重点')
h('方案二 我想告诉你',2)
p('依据与目标：从喝水请求和拒绝被抓出发，让需要支持口语表达的儿童也能发起选择、求助或拒绝。由家长或教师一对一陪同，不预设儿童必须已经会说话。',lead='定位')
p('使用软体玩偶与固定图示触区，初期只呈现两个熟悉选项，如“继续／休息”，之后按儿童理解扩展“帮忙”等。成人摆出相应实物或情境，儿童触摸、指认或说短语，玩偶简短转述，成人确认后及时回应。',lead='一次互动')
picture(1,'图2 我想告诉你的交互过程')
p('AI可识别少量功能短语，候选意思由成人确认，避免把识别结果直接当成真实意图。触摸功能离线可用。实体重点为固定的大触区和可替换图示；形象保持开放，需与儿童已有的沟通方式兼容。',lead='AI与构成')
p('难点是儿童是否理解图示，以及按压究竟是表达还是探索。先比较实物指认、无电子图示和会转述的玩偶，记录表达后是否得到正确回应，不能以按键次数判断沟通改善。',lead='验证重点')

# Page 6
newpage();h('五 初步方案构思 续')
h('方案三 开开陪我换活动',2)
p('依据与目标：从找座位、搬椅子和活动收尾出发，探索帮助儿童理解“现在做什么、接下来做什么”。这不是已确认的普遍困难，需先访谈哪些转换环节实际需要支持。参与者为儿童与熟悉他的成人。',lead='定位')
p('让开开坐在桌边底座上，展示“现在／下一步”两个图示位，由成人装入熟悉的图示。结束前提示一次“先收好”；儿童参与收尾后，成人切换图示并陪同进入下一项活动。过程中可随时表达暂停或生活需要。',lead='一次互动')
picture(2,'图3 开开陪我换活动的交互过程')
p('AI在成人端根据确认过的记录建议提示时机与表述，成人决定是否采用。底座负责显示或翻页，玩偶提供熟悉的触觉线索，不要求自动判断情绪或自动识别任务完成。核心流程可由简单控制器实现。',lead='AI与构成')
p('难点是携带、家庭执行负担与图示理解。先用纸质两步板和普通开开布偶测试，再比较电子提醒是否额外有用；记录成人重复提示次数、儿童的暂停表达及不适信号，不把转场越快视为越好。',lead='验证重点')
h('方案四 今天我来带你玩',2)
p('依据与目标：从2号担任小老师后完成较好、1号主动争取角色出发，让儿童选择玩法并成为带领者，探索共同游戏和轮换。适合亲子、一对一，以及教师支持下的小组活动。',lead='定位')
p('用可拍打、轻摇的软体玩偶作为节奏媒介。儿童选“拍两下”或一种简单动作，自己先做，成人跟着做；再邀请另一人加入，最后由儿童选择继续、换玩法或结束。玩偶不需要机械手臂，儿童示范本身就是互动内容。',lead='一次互动')
picture(3,'图4 今天我来带你玩的交互过程')
p('压力或运动传感器先记录触发与节奏；简单动作可用规则识别。AI可在成人端推荐相近但难度更低的玩法，不以动作识别包装AI。检测失误时成人手动确认，继续模仿儿童原本的节奏。形象可另行探索。',lead='AI与构成')
p('难点是把自由探索误判为不规范动作，或令儿童只追求声光反馈。先让成人手动控制反馈，观察儿童是否发起示范、愿否让另一人加入；重点比较“我来带你玩”与“跟着玩偶做”的体验差别。',lead='验证重点')

# Page 7
newpage();h('六 方案比较与下一步调研')
p('四个方向分别围绕轮流、表达、转换和发起游戏展开，目前不合并成一只功能齐全的玩偶。下表是基于现有材料的设计判断，用于比较原型切入口，不代表用户测试结果。')
rows=[
['比较项','轮到你啦','我想告诉你','开开陪我换活动','今天我来带你玩'],
['观察依据','凑团邀请与轮流','喝水请求与拒绝','座位线索与收尾','小老师角色变化'],
['儿童操作负担','拿取、递出或指向','二选一；需理解选项','理解两步提示','选玩法并作示范'],
['成人支持需求','组织轮次并确认对象','理解与回应真实意图','准备图示并陪同转换','跟随儿童并邀请他人'],
['实现难度','实体简单；多人语音难','触区易做；语义需确认','显示易做；流程适配难','节奏易做；泛化动作难'],
['开开适配性','适合软体传递；握持待测','可沿用；触区优先','适合陪伴形象与底座','可探索新形象与手感'],
['可验证性','观察是否邀请真实同伴','观察表达能否被理解','比较提示负担与舒适度','观察儿童是否主动发起'],
]
t=doc.add_table(rows=1,cols=5);t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
widths=[2.5,3.55,3.55,3.55,3.55]
for j,c in enumerate(t.columns):c.width=Cm(widths[j])
for i,row in enumerate(rows):
    cells=t.rows[0].cells if i==0 else t.add_row().cells
    for j,txt in enumerate(row):
        c=cells[j];c.width=Cm(widths[j]);c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        tcPr=c._tc.get_or_add_tcPr()
        margins=OxmlElement('w:tcMar')
        for edge in ['top','bottom','left','right']:
            v=OxmlElement('w:'+edge);v.set(qn('w:w'),'90');v.set(qn('w:type'),'dxa');margins.append(v)
        tcPr.append(margins)
        borders=OxmlElement('w:tcBorders')
        for edge in ['top','bottom','left','right']:
            v=OxmlElement('w:'+edge);v.set(qn('w:val'),'single');v.set(qn('w:sz'),'4');v.set(qn('w:color'),'D9D9D9');borders.append(v)
        tcPr.append(borders)
        sh=OxmlElement('w:shd');sh.set(qn('w:fill'),'E8EDF0' if i==0 else 'FFFFFF');tcPr.append(sh)
        q=c.paragraphs[0];q.paragraph_format.first_line_indent=Pt(0);q.paragraph_format.space_after=Pt(0);q.paragraph_format.line_spacing=Pt(14)
        q.alignment=WD_ALIGN_PARAGRAPH.CENTER if j==0 else WD_ALIGN_PARAGRAPH.LEFT
        r=q.add_run(txt);r.font.name='宋体';r.font.size=Pt(9);r.font.bold=(i==0 or j==0)
    pr=t.rows[i]._tr.get_or_add_trPr();pr.append(OxmlElement('w:cantSplit'))
    if i==0:pr.append(OxmlElement('w:tblHeader'))
h('优先比较两个最小原型',2)
p('我倾向先比较“我想告诉你”和“轮到你啦”：前者关注表达是否被接住，后者关注互动能否到达另一个人，都可以用低成本实物演示。“今天我来带你玩”适合进一步探索儿童主导的游戏；“开开陪我换活动”则需要先确认转场需求及家庭使用负担。最终选择应由下一轮访谈和试用共同决定。')
h('下一轮需要回答的问题',2)
p('向教师确认：观察班级的年龄与能力范围是什么？儿童已有哪种表达方式？哪些提示、奖励与暂停方式适合他们？哪些场景最需要教具支持？与家长交流时，优先了解最常发生的一件沟通困难、孩子偏好的物品，以及家长愿意投入的操作步骤。',lead='需求')
p('向企业确认开开标准形象、上一届作品功能和现有授权范围；若讨论脑电协同，再核实设备型号、开放接口与可用反馈。不把脑电分值解释为情绪、意图或配合程度。',lead='协作')
p('先由成人试演，再在中心与监护人知情同意、儿童愿意的前提下短时试用。观察发起与回应、成人提示、误触及停止原因；出现不适即停。不用少量短期试用证明康复效果，也不以服从程度、眼神接触或说话多少作为统一评价。',lead='试用')

# Page 8
newpage();h('七 参考资料')
p('正文方括号编号对应以下资料，点击编号或“查看原文”可打开来源。网络资料检索日期为2026年10月22日。',small=True)
for n,(author,title,date,url) in REFS.items():
    q=p(f'[{n}] {author}．{title}．{date}。')
    q.paragraph_format.first_line_indent=Pt(0)
    q.paragraph_format.space_before=Pt(6)
    q.paragraph_format.keep_with_next=True
    notes={
    1:'用于理解能力与支持需要的差异，以及早期到全生命周期的支持。',
    2:'用于核对我国0～6岁儿童筛查干预服务背景与家庭参与。',
    3:'重点参照环境调整、视觉支持及游戏式社交沟通建议。',
    4:'企业对开星果系统定位与游戏化交互的介绍，作为产品资料使用。',
    5:'企业发布的产品手册，由世界机器人大会网站公开托管，作为产品构成资料使用。',
    6:'本文仅采用公开摘要中的研究设计与结果；结论不外推到本课题玩偶。',
    }
    q=p(notes[n],small=True);q.paragraph_format.first_line_indent=Pt(0)
    link(q,'  查看原文',url,9)
h('现场材料',2)
p('本次公司与开星果中心走访后的个人回忆记录，包括与对接教师的交流、空间参观和小组课堂观察；参访日期未作补填。正文中未附来源编号的现场片段来自该记录。',small=True)
p('同学提供的《自闭症AI智能玩偶设计》作为问题线索参照。涉及年龄、儿童编号、行为分型与严重程度的判断没有直接沿用；本报告不为儿童作社交类型或诊断等级划分。导师关于耐摔、重复操作、拆解、极简指令及正向反馈的意见已转化为设计约束。',small=True)
h('开开形象与后续核对',2)
p('开开为树懒形象、另有星星和果果角色，以及上一届使用过开开玩偶，均依据前期现场了解与项目交流。具体标准形象、角色关系及上一届功能，应在进入造型与交互细化前向企业和项目导师核对。',small=True)

doc.save(OUT)
stats={'output':str(OUT),'paragraphs':len(doc.paragraphs),'tables':len(doc.tables),'images':len(doc.inline_shapes),'manual_page_breaks':7,'characters':sum(len(q.text) for q in doc.paragraphs)}
(WORK/'build_stats.json').write_text(json.dumps(stats,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(stats,ensure_ascii=False))
