#!/usr/bin/env python3
# PPT深挖第五轮：统一设计系统/版式可变/结论标题+口径行/公式上屏/原生可编辑图表
# 白底、黑正文、灰辅助、每篇1个重点色。示例数据均标注。
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_MARK
from pptx.oxml.ns import qn

OUT = os.path.dirname(os.path.abspath(__file__))
W, H = Inches(13.333), Inches(7.5)
BLACK = RGBColor(0x11,0x11,0x11); GRAY = RGBColor(0x6B,0x6B,0x6B)
LGRAY = RGBColor(0xD9,0xD9,0xD9); WHITE = RGBColor(0xFF,0xFF,0xFF)
FONT = "Noto Sans CJK SC"

def C(h): return RGBColor.from_string(h)

def set_font(run, size, bold=False, color=BLACK):
    f = run.font; f.name = FONT; f.size = Pt(size); f.bold = bold; f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea","a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {}); rPr.append(e)
        e.set("typeface", FONT)

def tb(slide, x,y,w,h, text, size=16, bold=False, color=BLACK, align=PP_ALIGN.LEFT, leading=1.25):
    box = slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf = box.text_frame; tf.word_wrap = True
    lines = text.split("\n")
    for i,ln in enumerate(lines):
        p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = leading; p.space_after = Pt(4)
        r = p.add_run(); r.text = ln; set_font(r,size,bold,color)
    return box

def rect(slide,x,y,w,h,fill):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    s.fill.solid(); s.fill.fore_color.rgb = fill; s.line.fill.background(); s.shadow.inherit=False
    return s

def line(slide,x,y,w,color=LGRAY,pt=1.0):
    return rect(slide,x,y,w,pt/72,color)

def blank(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    rect(s,0,0,13.333,7.5,WHITE)
    return s

def header(s, deck, kicker, title, caliber, page, unknown):
    accent = deck["accent"]
    rect(s,0.7,0.62,0.55,0.07,accent)
    tb(s,1.4,0.42,8,0.35,kicker,12,True,GRAY)
    tb(s,0.7,0.85,11.9,1.0,title,30,True,BLACK,leading=1.12)
    tb(s,0.7,1.78,11.9,0.4,"口径："+caliber,13,False,GRAY)
    line(s,0.7,7.02,11.93)
    tb(s,0.7,7.12,9.5,0.3,"未知项："+unknown,10.5,False,GRAY)
    tb(s,12.0,7.12,0.65,0.3,f"{page:02d} / 09",10.5,False,GRAY,PP_ALIGN.RIGHT)

def cover(prs, deck):
    s = blank(prs); a = deck["accent"]
    rect(s,0.7,1.15,0.09,3.4,a)
    tb(s,1.15,1.1,10,0.4,deck["kicker"],14,True,a)
    tb(s,1.12,1.62,11.4,2.0,deck["title"],46,True,BLACK,leading=1.12)
    tb(s,1.15,3.85,10.5,0.6,deck["subtitle"],19,False,GRAY)
    line(s,1.15,5.55,11.45)
    tb(s,1.15,5.78,8,0.4,deck["meta"],13,False,GRAY)
    tb(s,10.6,5.78,2.05,0.4,"01 / 09",11,False,GRAY,PP_ALIGN.RIGHT)
    return s

def agenda(prs, deck):
    s = blank(prs)
    header(s,deck,deck["kicker"],"先说清：这篇只回答三个问题",deck["agenda_caliber"],2,deck["unknown"])
    for i,(q,d) in enumerate(deck["agenda"]):
        y = 2.55+i*1.32
        tb(s,0.7,y,1.0,0.6,f"0{i+1}",26,True,deck["accent"])
        tb(s,1.85,y+0.02,6.2,0.55,q,21,True)
        tb(s,8.35,y+0.08,4.25,0.7,d,14,False,GRAY)
        if i<2: line(s,0.7,y+1.02,11.93)
    return s

def points(prs, deck, page=3):
    s = blank(prs); d = deck["points"]
    header(s,deck,deck["kicker"],d["title"],d["caliber"],page,deck["unknown"])
    for i,(t,b) in enumerate(d["items"]):
        x = 0.7+i*4.08
        rect(s,x,2.62,0.5,0.06,deck["accent"] if i==0 else LGRAY)
        tb(s,x,2.9,3.65,0.75,t,20,True,leading=1.18)
        tb(s,x,3.85,3.6,2.2,b,15,False,BLACK,leading=1.45)
        tb(s,x,6.25,3.6,0.35,f"— 0{i+1}",12,True,GRAY)
    return s

def style_chart(chart, deck, number_format='0', legend=False):
    chart.has_title = False
    chart.has_legend = legend
    if legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(12); chart.legend.font.name = FONT
    try:
        va = chart.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = LGRAY
        va.major_gridlines.format.line.width = Pt(0.5)
        va.tick_labels.font.size = Pt(11); va.tick_labels.font.name = FONT
        va.tick_labels.number_format = number_format
        va.format.line.fill.background()
        va.major_tick_mark = XL_TICK_MARK.OUTSIDE
    except Exception: pass
    try:
        ca = chart.category_axis
        ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.name = FONT
        ca.format.line.color.rgb = LGRAY
        ca.major_tick_mark = XL_TICK_MARK.OUTSIDE
    except Exception: pass
    chart.font.size = Pt(12); chart.font.name = FONT

def chart_slide(prs, deck, spec, page):
    s = blank(prs)
    header(s,deck,deck["kicker"],spec["title"],spec["caliber"],page,deck["unknown"])
    data = CategoryChartData(); data.categories = spec["cats"]
    for name, vals in spec["series"]:
        data.add_series(name, vals)
    kind = {"column":XL_CHART_TYPE.COLUMN_CLUSTERED,"bar":XL_CHART_TYPE.BAR_CLUSTERED,
            "line":XL_CHART_TYPE.LINE_MARKERS,"doughnut":XL_CHART_TYPE.DOUGHNUT}[spec["kind"]]
    gf = s.shapes.add_chart(kind, Inches(0.7), Inches(2.45), Inches(8.1), Inches(4.25), data)
    chart = gf.chart
    style_chart(chart, deck, spec.get("fmt",'0'), legend=len(spec["series"])>1 or spec["kind"]=="doughnut")
    fills = [deck["accent"], C("9A9A9A"), C("D9D9D9"), C("555555")]
    if spec["kind"]=="doughnut":
        pts = chart.series[0].points
        for i,p in enumerate(pts):
            p.format.fill.solid(); p.format.fill.fore_color.rgb = fills[i%4]
    else:
        for i,ser in enumerate(chart.series):
            if spec["kind"]=="line":
                ser.format.line.color.rgb = fills[i%4]; ser.format.line.width = Pt(2.75)
                ser.smooth = False
            else:
                ser.format.fill.solid(); ser.format.fill.fore_color.rgb = fills[i%4]
            ser.has_data_labels = spec.get("labels",True)
            if ser.has_data_labels:
                dl = ser.data_labels; dl.show_value = True; dl.show_category_name = False; dl.font.size=Pt(11); dl.font.name=FONT
                dl.number_format = spec.get("fmt",'0')
                dl.position = XL_LABEL_POSITION.OUTSIDE_END
    if spec["kind"] in ("column","bar"):
        chart.plots[0].gap_width = 70
        if len(spec["series"])>1: chart.plots[0].overlap = -10
    # right rail: formula on screen
    x = 9.25
    line(s,x,2.5,3.35,deck["accent"],2)
    tb(s,x,2.72,3.35,0.4,"公式上屏",13,True,deck["accent"])
    tb(s,x,3.18,3.35,1.5,spec["formula"],16,True,leading=1.4)
    tb(s,x,4.85,3.35,1.6,spec["read"],14,False,GRAY,leading=1.45)
    return s

def compare(prs, deck, page=6):
    s = blank(prs); d = deck["compare"]
    header(s,deck,deck["kicker"],d["title"],d["caliber"],page,deck["unknown"])
    for i,(label,head,body) in enumerate(d["cols"]):
        x = 0.7+i*6.12; hot = (i==1)
        if hot: rect(s,x,2.5,5.8,4.15,deck["accent"])
        else: line(s,x,2.5,5.8,LGRAY,1.5)
        col = WHITE if hot else BLACK; sub = WHITE if hot else GRAY
        tb(s,x+0.35,2.78,5.1,0.35,label,13,True,sub if hot else deck["accent"])
        tb(s,x+0.35,3.22,5.1,0.8,head,23,True,col,leading=1.18)
        tb(s,x+0.35,4.25,5.05,2.1,body,15,False,col,leading=1.55)
    return s

def process(prs, deck, page=7):
    s = blank(prs); d = deck["process"]
    header(s,deck,deck["kicker"],d["title"],d["caliber"],page,deck["unknown"])
    line(s,0.95,3.55,11.4,LGRAY,1.5)
    for i,(t,b) in enumerate(d["steps"]):
        x = 0.7+i*3.02
        dot = s.shapes.add_shape(MSO_SHAPE.OVAL,Inches(x+0.22),Inches(3.38),Inches(0.36),Inches(0.36))
        dot.fill.solid(); dot.fill.fore_color.rgb = deck["accent"] if i==len(d["steps"])-1 else WHITE
        dot.line.color.rgb = deck["accent"]; dot.line.width = Pt(2); dot.shadow.inherit=False
        tb(s,x,2.62,2.75,0.4,f"STEP 0{i+1}",12,True,GRAY)
        tb(s,x,4.05,2.75,0.7,t,19,True,leading=1.2)
        tb(s,x,4.85,2.7,1.5,b,14,False,GRAY,leading=1.45)
    return s

def bignum(prs, deck, page=8):
    s = blank(prs); d = deck["big"]
    header(s,deck,deck["kicker"],d["title"],d["caliber"],page,deck["unknown"])
    tb(s,0.7,2.55,6.4,1.6,d["num"],72,True,deck["accent"])
    tb(s,0.75,4.35,6.2,0.5,d["num_label"],16,True)
    tb(s,0.75,4.95,6.1,1.2,d["formula"],15,False,GRAY,leading=1.5)
    line(s,7.65,2.65,4.95,LGRAY,1.5)
    tb(s,7.65,2.9,4.95,0.4,"所以下一步只做三件事",17,True)
    for i,t in enumerate(d["next"]):
        tb(s,7.65,3.55+i*0.92,4.95,0.8,f"{i+1}.  {t}",15,False,leading=1.35)
    return s

def closing(prs, deck, page=9):
    s = blank(prs); a=deck["accent"]
    rect(s,0.7,1.3,0.09,2.9,a)
    tb(s,1.15,1.28,10,0.4,"结论",14,True,a)
    tb(s,1.12,1.78,11.4,1.9,deck["close_title"],38,True,leading=1.22)
    tb(s,1.15,3.95,10.8,0.9,deck["close_body"],17,False,GRAY,leading=1.5)
    line(s,1.15,5.9,11.45)
    tb(s,1.15,6.15,9,0.4,deck["close_meta"],13,False,GRAY)
    tb(s,11.0,6.15,1.65,0.4,"09 / 09",11,False,GRAY,PP_ALIGN.RIGHT)
    return s

DECKS = [
 dict(file="01-年终汇报.pptx", accent=C("B03A2E"), kicker="年终汇报 · 示例数据",
  title="今年做对了一件事：\n把增长做成了可复盘的系统",
  subtitle="结论先行 · 数字带口径 · 未知项不藏",
  meta="汇报人：＿＿＿　｜　周期：2026 全年（示例）",
  agenda_caliber="全年累计，金额为示例测算，非财务报表。",
  agenda=[("结果到底怎么样？","先看总量，再看结构"),("增长从哪来？","拆渠道，不归功于运气"),("明年押什么？","只押能验证的三件事")],
  points=dict(title="增长不是全面开花，是两个渠道扛住了",
   caliber="收入为示例口径：已确认收入，不含未回款。",
   items=[("渠道 A 贡献过半","复购客户稳定，获客成本最低。\n明年预算优先保它，不平均撒。"),
          ("渠道 B 增速最快","基数小、波动大。\n先验证留存，再追加投入。"),
          ("渠道 C 及时止损","连续两季投入产出比低于 1。\n已停投，预算转给 A 与 B。")]),
  chart1=dict(kind="column",title="四季度收入逐季抬升，Q4 不是偶然",
   caliber="单位：万元（示例）；已确认收入，按季度确认。",
   cats=["Q1","Q2","Q3","Q4"],series=[("收入",[82,96,118,141])],
   formula="全年 = 82+96+118+141\n= 437 万元",
   read="读图：环比增速 Q4 仍为正，\n但基数变大后会自然放缓。"),
  chart2=dict(kind="line",title="复购率爬坡，说明交付在变稳",
   caliber="复购率 = 当季复购客户 ÷ 当季全部客户（示例）。",
   cats=["Q1","Q2","Q3","Q4"],series=[("复购率 %",[31,36,42,47])],fmt='0"%"',
   formula="47% = 94 ÷ 200\n分子复购 / 分母全部",
   read="读图：分母同步变大时\n比率还升，才算真改善。"),
  compare=dict(title="明年预算：保 A、验 B、停 C",
   caliber="预算占比为建议值（示例），需财务复核。",
   cols=[("避开","平均分配预算","三个渠道各三分之一，\n看起来公平，实际饿死主力。\n弱渠道继续消耗人力。"),
         ("选它","按证据分配","A 保底 55%，B 验证 35%，\n新尝试 10%，C 停投。\n每季用同一口径复盘再调。")]),
  process=dict(title="明年节奏：每季只验证一个假设",
   caliber="时间为计划值，里程碑以验收为准。",
   steps=[("Q1 保交付","复购率守住 45% 以上"),("Q2 验 B","留存达标才追加预算"),
          ("Q3 做产品化","把服务沉淀成标准件"),("Q4 再扩张","证据够了才招人扩渠道")]),
  big=dict(title="全年目标完成率 92%，差的那 8% 有名字",
   caliber="完成率 = 实际 437 ÷ 目标 475（万元，示例）。",
   num="92%",num_label="目标完成率（示例）",
   formula="437 ÷ 475 = 92.0%\n缺口 38 万元 = 渠道 C 停投影响 25 + Q1 延期 13",
   next=["Q1 先补延期项目，不新开战线","B 渠道留存验证设截止日","每月同一口径公布完成率"]),
  close_title="今年的答案：\n少做一点，做透一点。",
  close_body="需要决策：明年预算按 A55 / B35 / 新尝试10 分配，是否通过？",
  close_meta="数据为示例演示，正式汇报替换为财务口径。",
  unknown="未回款金额、渠道 C 善后成本待财务确认。"),
 dict(file="02-项目复盘.pptx", accent=C("0E7C7B"), kicker="项目复盘 · 示例数据",
  title="项目延期了 12 天，\n但交付质量守住了",
  subtitle="复盘不甩锅：时间、质量、成本分开算",
  meta="项目：＿＿＿　｜　周期：8 周（示例）",
  agenda_caliber="以验收单与工时记录为准，数字为示例。",
  agenda=[("延期卡在哪？","定位到具体环节"),("质量守住了吗？","用缺陷数说话"),("下次怎么改？","改流程，不喊口号")],
  points=dict(title="延期不在开发，在需求确认晚了 9 天",
   caliber="天数为工作日（示例），从立项到验收。",
   items=[("需求确认 +9 天","两次改口径没留书面确认。\n等待占了延期的大头。"),
          ("联调 +3 天","接口文档与实际不一致。\n靠逐个对字段追回。"),
          ("开发本身 0 延期","排期内的活按时交。\n问题在进场前，不在手速。")]),
  chart1=dict(kind="bar",title="延期 12 天，75% 来自等待确认",
   caliber="单位：工作日（示例）；按延期原因归类。",
   cats=["等需求确认","联调对字段","环境问题","其他"],series=[("天数",[9,3,0,0])],
   formula="9 ÷ 12 = 75%\n等待确认占延期四分之三",
   read="读图：先修确认流程，\n比催开发进度有用得多。"),
  chart2=dict(kind="column",title="缺陷逐轮收敛，验收轮只剩 2 个",
   caliber="缺陷数 = 每轮测试新发现数（示例），含已修复。",
   cats=["第1轮","第2轮","第3轮","验收轮"],series=[("新缺陷",[26,15,7,2])],
   formula="收敛率 = 1 − 2÷26\n≈ 92%（示例）",
   read="读图：轮次间下降才健康；\n验收轮暴增说明没测透。"),
  compare=dict(title="下次立项：先签确认单，再排开发期",
   caliber="为流程建议，工时为估算（示例）。",
   cols=[("避开","口头确认就开工","改一次口径返工一次，\n等待和返工一起涨，\n最后全算在开发头上。"),
         ("选它","确认单 + 冻结期","需求书面确认后冻结 2 周，\n变更走评估单。\n预计省下约 7 个工作日。")]),
  process=dict(title="改进动作已经排进下个项目",
   caliber="责任人待指定，日期为相对周次。",
   steps=[("第 1 周","启用需求确认单模板"),("第 2 周","接口文档先评审再开发"),
          ("第 4 周","联调环境提前一周就绪"),("验收时","复盘表与本页同口径对照")]),
  big=dict(title="成本超了 6%，主要超在返工工时",
   caliber="超支率 = (实际−预算) ÷ 预算（示例）。",
   num="+6%",num_label="成本超支率（示例）",
   formula="(212 − 200) ÷ 200 = 6%\n返工工时占超支的 9/12",
   next=["确认单模板本周落地","变更评估单设 48 小时时限","工时按原因分类记录"]),
  close_title="复盘结论：\n慢在确认，不慢在开发。",
  close_body="需要决策：需求冻结期与变更评估单，下个项目是否强制执行？",
  close_meta="数字为示例，正式复盘替换为验收与工时记录。",
  unknown="客户侧确认人变更风险、环境费用未结。"),
 dict(file="03-课程答辩.pptx", accent=C("2E4A9A"), kicker="课程答辩 · 示例数据",
  title="课题结论成立：\n处理组与对照组差异明确",
  subtitle="生物制药课程答辩模板 · 方法、结果、局限分开讲",
  meta="答辩人：＿＿＿　｜　课程：＿＿＿（示例）",
  agenda_caliber="实验数据为教学示例，非真实实验结果。",
  agenda=[("问题是什么？","一句话说清假设"),("证据够不够？","样本与重复都上屏"),("局限在哪？","主动说，不等老师问")],
  points=dict(title="假设被支持，但只在当前条件下成立",
   caliber="条件：示例浓度与时长，超出范围未验证。",
   items=[("效应方向一致","三批重复同方向。\n不是单批偶然。"),
          ("剂量有梯度","中剂量效应最明显。\n高剂量出现回落，待解释。"),
          ("对照干净","阴性对照无漂移。\n排除操作污染的嫌疑。")]),
  chart1=dict(kind="column",title="处理组均值高于对照组，误差线不重叠",
   caliber="单位：示例活性值；柱为均值，n=6/组（示例）。",
   cats=["对照组","低剂量","中剂量","高剂量"],series=[("均值",[1.00,1.18,1.46,1.29])],fmt='0.00',
   formula="提升 = (1.46−1.00)÷1.00\n= +46%（中剂量，示例）",
   read="读图：先看对照，再看梯度；\n高剂量回落是讨论点。"),
  chart2=dict(kind="line",title="效应随时间累积，48 小时趋于平台",
   caliber="同一批样本连续测定（示例），单位同上页。",
   cats=["0h","12h","24h","36h","48h"],series=[("处理组",[1.00,1.12,1.31,1.42,1.46]),
                                                  ("对照组",[1.00,1.01,1.02,1.01,1.03])],fmt='0.00',
   formula="平台判定：36→48h\n增幅 2.8% < 5% 阈值",
   read="读图：两条线分开后\n不再交叉，趋势可信。"),
  compare=dict(title="和文献比：方向一致，幅度偏高",
   caliber="文献值为示例引用，答辩前替换为真实出处。",
   cols=[("文献报告","提升约 +30%","条件：更低浓度、更短时长。\n样本量更大，结论更保守。"),
         ("本课题","提升 +46%（示例）","浓度与时长更高。\n幅度差可能来自条件差，\n不能直接说效果更好。")]),
  process=dict(title="方法四步，每步都有质控点",
   caliber="步骤为模板示例，按实际实验替换。",
   steps=[("分组","随机分组，盲法读数"),("处理","浓度梯度，现配现用"),
          ("测定","同批试剂，双人复核"),("分析","预注册统计方法，不挑数据")]),
  big=dict(title="统计上显著，但样本量只够初步结论",
   caliber="p 值为示例；显著 ≠ 效应量大、≠ 可推广。",
   num="p<0.01",num_label="中剂量 vs 对照（示例）",
   formula="n = 6 / 组，三批重复\n功效不足以检出 <20% 的效应",
   next=["扩大样本量再验高剂量回落","补做机制层面的验证实验","把原始数据附在论文附录"]),
  close_title="结论收束：\n条件内成立，条件外待验。",
  close_body="请老师批评指正。局限已主动列出：样本量、单细胞系、未做机制验证。",
  close_meta="全部数据为教学示例，答辩替换为真实记录。",
  unknown="高剂量回落机制、批间差异来源未查清。"),
 dict(file="04-产品介绍2.pptx", accent=C("D96C00"), kicker="产品介绍 · 示例数据",
  title="它只解决一个问题：\n把重复劳动变成一次配置",
  subtitle="不堆功能表，先讲清为谁省多少时间",
  meta="产品：＿＿＿　｜　版本：v2（示例）",
  agenda_caliber="省时数据为示例测算，需以客户实测为准。",
  agenda=[("谁在用？","先锁定一类人"),("省多少？","分钟数上屏算给你看"),("怎么开始？","三步，不用培训")],
  points=dict(title="目标用户很窄：每周重复做同一张表的人",
   caliber="用户画像为示例访谈归纳，样本 n=12。",
   items=[("痛点具体","每周 3 次手工整理数据。\n每次约 50 分钟，易出错。"),
          ("替代方案贵","现有工具要么太重，\n要么需要写代码。"),
          ("付费意愿明确","访谈中 9/12 愿意试付费版。\n前提是先免费验证一周。")]),
  chart1=dict(kind="column",title="单次处理从 50 分钟降到 8 分钟",
   caliber="单位：分钟/次（示例测算，含人工复核）。",
   cats=["手工","半自动","本产品"],series=[("分钟",[50,26,8])],
   formula="节省 = (50−8) ÷ 50\n= 84%（示例）",
   read="读图：复核时间已计入，\n不是只算机器运行时间。"),
  chart2=dict(kind="doughnut",title="用户时间花在哪：整理占了一大半",
   caliber="占比为示例调研均值，合计 100%。",
   cats=["整理数据","核对","做图","写说明"],series=[("占比 %",[54,22,14,10])],fmt='0"%"',
   formula="整理+核对 = 76%\n先攻这两块，收益最大",
   read="读图：功能优先级\n按时间占比排，不按喜好。"),
  compare=dict(title="和通用工具比：窄，但开箱即用",
   caliber="对比为定位描述，价格为示例。",
   cols=[("通用工具","什么都能做","配置成本高，学习曲线陡。\n小团队往往用不起来，\n最后回到手工。"),
         ("本产品","只做这一件事","导入即出结果，规则可视化。\n超出范围的需求明确拒绝，\n保持简单。")]),
  process=dict(title="开始只要四步，第一天就能验证",
   caliber="时间为典型路径估算（示例）。",
   steps=[("导入","拖入上周的表"),("确认规则","系统提议，你点确认"),
          ("出结果","一键生成，人工复核"),("定版","规则存档，下周复用")]),
  big=dict(title="每周省约 2 小时，一年就是 13 个工作日",
   caliber="按每周 3 次、每次省 42 分钟测算（示例）。",
   num="126 分",num_label="每周节省（示例测算）",
   formula="42 × 3 = 126 分钟/周\n126 × 50 周 ÷ 480 ≈ 13 天/年",
   next=["免费试用一周，用真实表验证","规则模板库先上 5 个高频场景","价格按席位，不按次数"]),
  close_title="一句话：\n重复的活，配置一次就够。",
  close_body="下一步：拿你上周的表来试，8 分钟内出结果再谈价格。",
  close_meta="省时与占比为示例，正式材料以客户实测替换。",
  unknown="大文件性能上限、与现有系统的对接成本。"),
 dict(file="05-读书分享3.pptx", accent=C("8A4B2A"), kicker="读书分享 · 《活着》",
  title="《活着》讲的不是苦难，\n是人怎么继续活",
  subtitle="余华《活着》分享 · 情节少剧透，观点带依据",
  meta="分享人：＿＿＿　｜　版本：作家出版社（请核对版次）",
  agenda_caliber="情节概述为个人理解，引用请核对原版页码。",
  agenda=[("故事讲什么？","一条命，几十年"),("为什么动人？","克制，不煽情"),("对我有什么用？","落到日常选择")],
  points=dict(title="福贵失去一切之后，叙述反而平静了",
   caliber="为文本观察，非作者自述；请以原著为准。",
   items=[("失去是逐件发生的","亲人一个个离开。\n没有一次性的崩塌，\n只有不断的告别。"),
          ("语言极克制","大事小写，悲伤不喊。\n读者替人物难过，\n力量反而更大。"),
          ("结尾不是绝望","人与老牛相伴劳作。\n活着本身成了答案，\n不是口号，是日常。")]),
  chart1=dict(kind="column",title="我的阅读进度：后半程一口气读完",
   caliber="单位：页/天（个人记录示例），全书约 200 页级。",
   cats=["第1天","第2天","第3天","第4天"],series=[("页数",[28,35,62,75])],
   formula="合计 = 28+35+62+75\n= 200 页（示例记录）",
   read="读图：越往后越放不下，\n节奏由情节密度推动。"),
  chart2=dict(kind="bar",title="打动我的三处，按回味程度排",
   caliber="评分为个人主观 1–10 分，仅代表分享人。",
   cats=["结尾相伴","克制的叙述","逐件失去","时代背景"],series=[("回味分",[10,9,8,6])],
   formula="主观评分，无统计意义\n只用来说明分享顺序",
   read="读图：先讲结尾，\n再回头讲叙述手法。"),
  compare=dict(title="两种读法：看苦难，或看韧性",
   caliber="为阅读视角对比，无对错之分。",
   cols=[("读法一","苦难编年史","盯着失去的清单，\n越读越沉重。\n容易只记住惨。"),
         ("读法二","韧性练习","看人如何在失去后\n继续吃饭、劳作、说话。\n对日常更有用。")]),
  process=dict(title="分享顺序：先故事，后手法，再自己",
   caliber="时长按 10 分钟分享设计。",
   steps=[("2 分钟","一句话讲清故事线"),("4 分钟","三处打动点，带原文位置"),
          ("3 分钟","克制叙述的手法分析"),("1 分钟","落到自己的一个选择")]),
  big=dict(title="全书我只划了 3 处线，处处是转折",
   caliber="划线数为个人记录；原文引用须核对版次页码。",
   num="3 处",num_label="我的划线（个人记录）",
   formula="划线标准：改变人物命运\n或改变叙述语气的句子",
   next=["重读时补记时代背景注","和《许三观卖血记》对照读","分享后听听不同读法"]),
  close_title="合上书的结论：\n活着，就是把日子过下去。",
  close_body="推荐给正在低谷、或总想一次解决所有问题的人。先读完，再评价。",
  close_meta="情节与观点为个人理解，引用请核对原版。",
  unknown="不同版次页码差异、作者访谈原话未核。"),
]

def build(deck):
    prs = Presentation(); prs.slide_width = W; prs.slide_height = H
    cover(prs,deck); agenda(prs,deck); points(prs,deck)
    chart_slide(prs,deck,deck["chart1"],4)
    chart_slide(prs,deck,deck["chart2"],5)
    compare(prs,deck); process(prs,deck); bignum(prs,deck); closing(prs,deck)
    path = os.path.join(OUT, deck["file"]); prs.save(path)
    print(path, len(prs.slides.__iter__.__self__._sldIdLst), "slides")

if __name__ == "__main__":
    for d in DECKS: build(d)
