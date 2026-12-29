#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
企业级AI解决方案与长远规划演讲推介 PPT 生成引擎
基于 IBM“零号客户”实战理念与企业大模型落地七大长远考量
输出：16:9 高保真商业演讲幻灯片 (.pptx) + 详尽演讲者备注 (Speaker Notes)
"""

import sys
import pptx
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

# ==============================================================================
# 色彩美学定义（IBM 商务科技深蓝 + 钛金 + 极简现代灰）
# ==============================================================================
C_BG_DARK        = RGBColor(10, 25, 47)      # #0A192F 深邃商务蓝黑
C_BG_CARD_DARK   = RGBColor(17, 34, 64)      # #112240 深色卡片
C_BG_LIGHT       = RGBColor(248, 250, 252)   # #F8FAFC 浅灰背景
C_BG_CARD_LIGHT  = RGBColor(255, 255, 255)   # #FFFFFF 纯白卡片
C_BG_ACCENT_CARD = RGBColor(241, 245, 249)   # #F1F5F9 次级浅灰卡片

C_PRIMARY_BLUE   = RGBColor(15, 98, 254)     # #0F62FE IBM 经典科技蓝
C_ACCENT_CYAN    = RGBColor(0, 196, 223)     # #00C4DF 科技青
C_ACCENT_GOLD    = RGBColor(212, 175, 55)    # #D4AF37 钛金/沉稳琥珀金
C_ACCENT_RED     = RGBColor(218, 30, 40)     # #DA1E28 警示红/痛点标红
C_ACCENT_GREEN   = RGBColor(36, 161, 72)     # #24A148 成功绿/安全绿

C_TEXT_DARK      = RGBColor(15, 23, 42)      # #0F172A 墨黑标题
C_TEXT_BODY      = RGBColor(51, 65, 85)      # #334155 正文深灰
C_TEXT_MUTED     = RGBColor(100, 116, 139)   # #64748B 次级辅助灰
C_TEXT_WHITE     = RGBColor(255, 255, 255)   # #FFFFFF 纯白
C_TEXT_LIGHT_GRAY= RGBColor(203, 213, 225)   # #CBD5E1 浅灰副标
C_BORDER_LIGHT   = RGBColor(226, 232, 240)   # #E2E8F0 极简细边框
C_BORDER_BLUE    = RGBColor(15, 98, 254)     # #0F62FE 蓝色高亮框

FONT_HEADING = "PingFang SC"
FONT_BODY    = "PingFang SC"

def set_font(run, name=FONT_BODY, size=Pt(14), color=C_TEXT_BODY, bold=False, italic=False):
    run.font.name = name
    run.font.size = size
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic

def add_full_bg(slide, prs, color):
    bg_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg_shape.fill.solid()
    bg_shape.fill.fore_color.rgb = color
    bg_shape.line.fill.background()
    return bg_shape

def add_header(slide, tag_text, title_text, subtitle_text=None, is_dark=False):
    # 顶部标签
    tag_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.7), Inches(0.4))
    tf_tag = tag_box.text_frame
    tf_tag.word_wrap = True
    tf_tag.margin_left = tf_tag.margin_top = tf_tag.margin_right = tf_tag.margin_bottom = 0
    p_tag = tf_tag.paragraphs[0]
    p_tag.alignment = PP_ALIGN.LEFT
    r_tag = p_tag.add_run()
    r_tag.text = f"■  {tag_text.upper()}"
    set_font(r_tag, name=FONT_HEADING, size=Pt(11), color=C_ACCENT_GOLD if is_dark else C_PRIMARY_BLUE, bold=True)

    # 主标题
    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.75), Inches(11.7), Inches(0.65))
    tf_title = title_box.text_frame
    tf_title.word_wrap = True
    tf_title.margin_left = tf_title.margin_top = tf_title.margin_right = tf_title.margin_bottom = 0
    p_title = tf_title.paragraphs[0]
    p_title.alignment = PP_ALIGN.LEFT
    r_title = p_title.add_run()
    r_title.text = title_text
    set_font(r_title, name=FONT_HEADING, size=Pt(22), color=C_TEXT_WHITE if is_dark else C_TEXT_DARK, bold=True)

    # 副标题
    if subtitle_text:
        sub_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.38), Inches(11.7), Inches(0.4))
        tf_sub = sub_box.text_frame
        tf_sub.word_wrap = True
        tf_sub.margin_left = tf_sub.margin_top = tf_sub.margin_right = tf_sub.margin_bottom = 0
        p_sub = tf_sub.paragraphs[0]
        p_sub.alignment = PP_ALIGN.LEFT
        r_sub = p_sub.add_run()
        r_sub.text = subtitle_text
        set_font(r_sub, name=FONT_BODY, size=Pt(12), color=C_TEXT_LIGHT_GRAY if is_dark else C_TEXT_MUTED, bold=False)

def add_footer(slide, current_idx, total_count=13, is_dark=False):
    # 底部横线
    line_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(7.0), Inches(11.733), Inches(0.015))
    line_shape.fill.solid()
    line_shape.fill.fore_color.rgb = RGBColor(40, 60, 90) if is_dark else C_BORDER_LIGHT
    line_shape.line.fill.background()

    footer_box = slide.shapes.add_textbox(Inches(0.8), Inches(7.05), Inches(11.733), Inches(0.35))
    tf = footer_box.text_frame
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT

    r_left = p.add_run()
    r_left.text = "企业级AI解决方案与长远规划推介  |  IBM“零号客户”实操范式与架构洞察"
    set_font(r_left, size=Pt(9.5), color=C_TEXT_LIGHT_GRAY if is_dark else C_TEXT_MUTED)

    # 页码在右侧
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.RIGHT
    r_right = p2.add_run()
    r_right.text = f"{current_idx:02d} / {total_count:02d}"
    set_font(r_right, size=Pt(9.5), color=C_ACCENT_GOLD if is_dark else C_PRIMARY_BLUE, bold=True)

def create_card(slide, left, top, width, height, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = bg_color
    if border_color:
        card.line.color.rgb = border_color
        card.line.width = Pt(1)
    else:
        card.line.fill.background()
    return card

def set_speaker_notes(slide, notes):
    slide.notes_slide.notes_text_frame.text = notes.strip()

# ==============================================================================
# 开始组装 13 张幻灯片
# ==============================================================================
def build_deck():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # --------------------------------------------------------------------------
    # Slide 1: 封面（极具震撼力的商务深色大屏）
    # --------------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    add_full_bg(s1, prs, C_BG_DARK)

    # 顶部装饰线与标签
    decor_line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(1.2), Inches(1.5), Inches(0.06))
    decor_line.fill.solid()
    decor_line.fill.fore_color.rgb = C_ACCENT_GOLD
    decor_line.line.fill.background()

    tag1 = s1.shapes.add_textbox(Inches(1.2), Inches(1.4), Inches(10), Inches(0.4))
    tf1_tag = tag1.text_frame
    p1_t = tf1_tag.paragraphs[0]
    r1_t = p1_t.add_run()
    r1_t.text = "ENTERPRISE AI STRATEGY & ARCHITECTURE KEYNOTE"
    set_font(r1_t, size=Pt(12), color=C_ACCENT_CYAN, bold=True)

    # 主标题
    title1 = s1.shapes.add_textbox(Inches(1.2), Inches(1.9), Inches(11.0), Inches(2.2))
    tf1_title = title1.text_frame
    tf1_title.word_wrap = True
    p1_1 = tf1_title.paragraphs[0]
    r1_1 = p1_1.add_run()
    r1_1.text = "浪潮之巅见真章"
    set_font(r1_1, size=Pt(38), color=C_TEXT_WHITE, bold=True)

    p1_2 = tf1_title.add_paragraph()
    r1_2 = p1_2.add_run()
    r1_2.text = "从IBM“零号客户”谈企业级AI落地的七大长远考量"
    set_font(r1_2, size=Pt(28), color=C_ACCENT_GOLD, bold=True)

    # 副标题说明
    sub1 = s1.shapes.add_textbox(Inches(1.2), Inches(4.3), Inches(10.5), Inches(1.0))
    tf1_sub = sub1.text_frame
    tf1_sub.word_wrap = True
    p1_s = tf1_sub.paragraphs[0]
    r1_s = p1_s.add_run()
    r1_s.text = "企业大模型顶层规划 · 混合多云融合 · 细粒度权限治理 · 组织智力资产沉淀"
    set_font(r1_s, size=Pt(15), color=C_TEXT_LIGHT_GRAY)

    # 演讲人信息卡片
    meta_card = create_card(s1, Inches(1.2), Inches(5.4), Inches(10.9), Inches(1.2), bg_color=C_BG_CARD_DARK, border_color=RGBColor(30, 58, 100))
    meta_box = s1.shapes.add_textbox(Inches(1.5), Inches(5.55), Inches(10.3), Inches(0.9))
    tf1_meta = meta_box.text_frame
    p1_m1 = tf1_meta.paragraphs[0]
    r1_m1 = p1_m1.add_run()
    r1_m1.text = "主讲人：孙希宝（东篱居士）  |  资深系统架构师 · 金融IT咨询顾问"
    set_font(r1_m1, size=Pt(14), color=C_TEXT_WHITE, bold=True)

    p1_m2 = tf1_meta.add_paragraph()
    r1_m2 = p1_m2.add_run()
    r1_m2.text = "深耕银行核心系统三十年 · 国际商业机器（IBM）十余载实践沉淀 · 东篱草堂文存（740808.xyz）"
    set_font(r1_m2, size=Pt(12), color=C_ACCENT_CYAN)

    set_speaker_notes(s1, """
【演讲者开场备忘与互动要点】
1. 破冰致意：各位领导、业界同仁，大家好！今天非常荣幸能和大家共同探讨企业智能化升级的根本命题。
2. 引入思考：这两年大模型铺天盖地，人人都在谈算力、谈Prompt、谈Demo。但作为在IBM深耕十余年、经历过三十年企业级系统架构的老兵，我最常被问到的一句话是：“孙老师，我们到底该如何让AI真正成为企业持续赚钱和降本的利器，而不是一堆随时可能暴雷的孤岛玩具？”
3. 亮出主旨：今天我结合IBM百年历程中最重要的“零号客户（Client Zero）”实战理念，为大家系统拆解企业级AI落地不可回避的七大现实考量，帮助大家在起手之时谋好大势，立柱定梁！
""")

    # --------------------------------------------------------------------------
    # Slide 2: 演进困局 —— 狂欢背后的“企业级陷阱”
    # --------------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank_layout)
    add_full_bg(s2, prs, C_BG_LIGHT)
    add_header(s2, "Industry Landscape & Pain Points", "狂欢背后的冷思考：消费级玩具 vs 企业级系统的鸿沟", "企业拥抱AI如果缺乏顶层长远设计，初期看似热闹，后期拓展必陷入混乱与失控")
    add_footer(s2, 2)

    col_w = Inches(3.64)
    col_gap = Inches(0.38)
    top_pos = Inches(1.95)
    card_h = Inches(4.7)

    # 卡片 1: 消费级狂欢
    c1_left = Inches(0.8)
    create_card(s2, c1_left, top_pos, col_w, card_h, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb1 = s2.shapes.add_textbox(c1_left + Inches(0.3), top_pos + Inches(0.3), col_w - Inches(0.6), card_h - Inches(0.6))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p = tf1.paragraphs[0]
    r = p.add_run()
    r.text = "01. 消费级狂欢的假象\n"
    set_font(r, size=Pt(16), color=C_PRIMARY_BLUE, bold=True)

    bullets1 = [
        "参数竞赛白热化：百亿千亿大模型层出不穷，宣传天花乱坠；",
        "Demo 原型惊艳：写首诗、做个PPT大纲、代码单函数补全极其吸睛；",
        "跟风盲目采购：部门蜂拥争抢采购GPU算力卡，生怕错过时代红利；",
        "误区：以为买了几台服务器、搭了一个Web对话框就是AI落地。"
    ]
    for b in bullets1:
        p_b = tf1.add_paragraph()
        p_b.space_before = Pt(10)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(12.5), color=C_TEXT_BODY)

    # 卡片 2: 企业级重负
    c2_left = c1_left + col_w + col_gap
    create_card(s2, c2_left, top_pos, col_w, card_h, bg_color=C_BG_CARD_LIGHT, border_color=RGBColor(254, 205, 205))
    tb2 = s2.shapes.add_textbox(c2_left + Inches(0.3), top_pos + Inches(0.3), col_w - Inches(0.6), card_h - Inches(0.6))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p = tf2.paragraphs[0]
    r = p.add_run()
    r.text = "02. 企业级落地的暗礁\n"
    set_font(r, size=Pt(16), color=C_ACCENT_RED, bold=True)

    bullets2 = [
        "影子AI（Shadow AI）：员工私自绑卡调用公网，商业机密与代码泄露；",
        "权限穿透越权：RAG全局检索导致普通员工查阅到高管薪酬与人事保密数据；",
        "算力黑洞吞噬：Token调用费用缺乏配额熔断，ROI难以衡量证明；",
        "孤岛烟囱林立：各业务部门各搞一套孤立系统，既有云原生设施无法复用。"
    ]
    for b in bullets2:
        p_b = tf2.add_paragraph()
        p_b.space_before = Pt(10)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(12.5), color=C_TEXT_BODY)

    # 卡片 3: 破局基石
    c3_left = c2_left + col_w + col_gap
    create_card(s2, c3_left, top_pos, col_w, card_h, bg_color=RGBColor(240, 247, 255), border_color=C_PRIMARY_BLUE)
    tb3 = s2.shapes.add_textbox(c3_left + Inches(0.3), top_pos + Inches(0.3), col_w - Inches(0.6), card_h - Inches(0.6))
    tf3 = tb3.text_frame
    tf3.word_wrap = True
    p = tf3.paragraphs[0]
    r = p.add_run()
    r.text = "03. 老架构师的破局定力\n"
    set_font(r, size=Pt(16), color=C_PRIMARY_BLUE, bold=True)

    bullets3 = [
        "根本差异：消费级玩具靠惊艳博眼球，企业级系统靠法度承载真金白银；",
        "弈棋之道：善弈者谋势，不善弈者谋子。今天不考虑拓展，明天必定混乱；",
        "顶层规划：构建覆盖模型选型、安全合规、权限治理、系统嵌入的完整防线；",
        "核心底色：将AI转化为持续进化的企业级资产，而非一次性消耗品。"
    ]
    for b in bullets3:
        p_b = tf3.add_paragraph()
        p_b.space_before = Pt(10)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(12.5), color=C_TEXT_BODY)

    set_speaker_notes(s2, """
【演讲要点】
1. 强烈对比：先指出现象——几乎所有公司都在做Demo，但真正投产运行的寥寥无几。
2. 痛点共鸣：询问在座高管，公司内部是否有程序员在偷偷把业务源码复制给公网大模型改bug？知识库上线后是不是有人试着问过“下半年公司会裁掉哪些部门”？这些全都是缺乏长远规划带来的真实事故。
3. 导出金句：“消费级的玩具可以凭借一时的惊艳博人眼球，而企业级的系统却必须托举起真金白银、合规法度与长久信任。”
""")

    # --------------------------------------------------------------------------
    # Slide 3: 核心基石 —— 揭秘 IBM 的“零号客户（Client Zero）”法则
    # --------------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank_layout)
    add_full_bg(s3, prs, C_BG_LIGHT)
    add_header(s3, "Core Philosophy & Foundation", "IBM“零号客户（Client Zero）”的启示：技术先向内扎根，后向外生长", "绝不把未经自身复杂业务千锤百炼的技术推向市场，先在内部把坑踩透、把闭环跑通")
    add_footer(s3, 3)

    # 左右双栏结构
    left_w = Inches(5.6)
    right_w = Inches(5.6)
    gap = Inches(0.533)
    c_top = Inches(1.95)
    c_h = Inches(4.7)

    # 左侧卡片：零号客户内核
    create_card(s3, Inches(0.8), c_top, left_w, c_h, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb_l = s3.shapes.add_textbox(Inches(1.1), c_top + Inches(0.3), left_w - Inches(0.6), c_h - Inches(0.6))
    tfl = tb_l.text_frame
    tfl.word_wrap = True
    pl = tfl.paragraphs[0]
    rl = pl.add_run()
    rl.text = "何谓 IBM 的“零号客户”法则？"
    set_font(rl, size=Pt(18), color=C_PRIMARY_BLUE, bold=True)

    items_l = [
        ("自身的试验田", "IBM将自身视为全球第0号客户。作为拥有数十万员工、百余国家业务的跨国巨头，其自身的组织复杂度超越绝大多数企业。"),
        ("内部自我革命", "在将AI方案推向金融、电信、航空客户之前，首先在自身的HR招聘、财务结算、全球供应链、IT运维服务中全面落地重构。"),
        ("踩遍所有的坑", "在真实的高并发、多语言、严苛安全与合规审计的业务火线上，发现并消灭每一个系统缺陷，积累实战资产。"),
        ("千锤百炼出真知", "经内部多年大规模实践证明真正能提效、安全可控后，才凝练为watsonx等企业级产品与解决方案推向天下。")
    ]
    for title, desc in items_l:
        p_t = tfl.add_paragraph()
        p_t.space_before = Pt(12)
        r_t = p_t.add_run()
        r_t.text = f"◆ {title}："
        set_font(r_t, size=Pt(13), color=C_TEXT_DARK, bold=True)
        r_d = p_t.add_run()
        r_d.text = desc
        set_font(r_d, size=Pt(12), color=C_TEXT_BODY)

    # 右侧卡片：对企业的启示
    create_card(s3, Inches(0.8) + left_w + gap, c_top, right_w, c_h, bg_color=RGBColor(240, 247, 255), border_color=C_PRIMARY_BLUE)
    tb_r = s3.shapes.add_textbox(Inches(0.8) + left_w + gap + Inches(0.3), c_top + Inches(0.3), right_w - Inches(0.6), c_h - Inches(0.6))
    tfr = tb_r.text_frame
    tfr.word_wrap = True
    pr = tfr.paragraphs[0]
    rr = pr.add_run()
    rr.text = "对中国企业智能化转型的三大深远启示"
    set_font(rr, size=Pt(18), color=C_PRIMARY_BLUE, bold=True)

    items_r = [
        ("启示一：解决方案是‘逼’出来的，不是‘想’出来的", "脱离真实业务场景的AI概念都是空中楼阁。必须从企业内部最痛、最高频、最消耗人力的具体业务入手，由内而外淬炼。"),
        ("启示二：从‘项目级交付’走向‘企业级资产’", "不要把AI当作外包的一个个孤立项目。必须建立标准化的AI架构资产库，使每一次技术投入都能成为企业长久复用的底座。"),
        ("启示三：顶层长远规划是‘防乱’的唯一保障", "正因为企业体系庞大，起手之时若无顶层设计，各部门野蛮生长必然演变为灾难。善弈者谋势，不善弈者谋子。")
    ]
    for title, desc in items_r:
        p_t = tfr.add_paragraph()
        p_t.space_before = Pt(14)
        r_t = p_t.add_run()
        r_t.text = f"★ {title}\n"
        set_font(r_t, size=Pt(13), color=C_TEXT_DARK, bold=True)
        r_d = p_t.add_run()
        r_d.text = desc
        set_font(r_d, size=Pt(12), color=C_TEXT_BODY)

    set_speaker_notes(s3, """
【演讲要点】
1. 介绍背景：分享在IBM工作十余年的切身体会——IBM向来不做轻浮的市场炒作，每一套推给银行客户的架构，IBM内部自己早就用了几年了。
2. 启发客户：各位企业负责人，如果你们要向董事会汇报、向业务部门推行AI，也必须学习“零号客户”思维——在自己最熟悉的核心部门先跑通标杆，踩透坑，再全集团推广。
3. 承上启下：那么，要做到像IBM那样从容落地，企业在起步时必须深思熟虑哪七大长远考量？我们来看总体全景图。
""")

    # --------------------------------------------------------------------------
    # Slide 4: 全景蓝图 —— 企业级 AI 长远落地的七大战略支柱（7 Pillars）
    # --------------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank_layout)
    add_full_bg(s4, prs, C_BG_LIGHT)
    add_header(s4, "Architecture Framework", "行棋观大势：企业级AI落地的七大长远战略支柱", "七大支柱环环相扣、层层设防，构成企业迈入AI时代的稳健工程防线")
    add_footer(s4, 4)

    # 7个卡片：上4下3分布
    w4 = Inches(2.7)
    gap4 = Inches(0.3)
    top_r1 = Inches(1.95)
    h_r1 = Inches(2.25)
    top_r2 = Inches(4.45)
    h_r2 = Inches(2.25)

    pillars = [
        ("01. 模型选型与安全", "自建开源 / 公网原厂 / 混合多模型路由与数据分级安全网关", C_PRIMARY_BLUE),
        ("02. 细粒度权限矩阵", "RAG向量检索安全上下文注入、文档ACL与角色模型准入控制", C_PRIMARY_BLUE),
        ("03. 业务原生深度嵌入", "拒绝独立聊天孤岛，在HR/IT系统中内生嵌入AskHR与AskIT", C_PRIMARY_BLUE),
        ("04. 混合多云底座融合", "严防AI新烟囱，将微调与推理全面融入OpenShift/K8s及FinOps", C_PRIMARY_BLUE),
        ("05. 开发者赋能平台", "软件研发企业必备的大模型网关：统一API Key、全工具链与防泄密", C_ACCENT_GOLD),
        ("06. 企业级Skill资产库", "将员工Prompt与隐性业务经验封装为企业可继承的标准化Skill资产", C_ACCENT_GOLD),
        ("07. 行业垂直大模型", "破除通识模型幻觉，基于私域高质量知识深度微调打造领域行家", C_ACCENT_GOLD),
    ]

    # 上排 4 个
    for i in range(4):
        p_title, p_desc, p_color = pillars[i]
        c_left = Inches(0.8) + i * (w4 + gap4)
        create_card(s4, c_left, top_r1, w4, h_r1, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
        tb = s4.shapes.add_textbox(c_left + Inches(0.2), top_r1 + Inches(0.2), w4 - Inches(0.4), h_r1 - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = p_title
        set_font(r, size=Pt(14), color=p_color, bold=True)
        p2 = tf.add_paragraph()
        p2.space_before = Pt(8)
        r2 = p2.add_run()
        r2.text = p_desc
        set_font(r2, size=Pt(11.5), color=C_TEXT_BODY)

    # 下排 3 个（居中排布，宽度稍宽）
    w3 = Inches(3.7)
    gap3 = Inches(0.316)
    for j in range(3):
        p_title, p_desc, p_color = pillars[4 + j]
        c_left = Inches(0.8) + j * (w3 + gap3)
        create_card(s4, c_left, top_r2, w3, h_r2, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
        tb = s4.shapes.add_textbox(c_left + Inches(0.25), top_r2 + Inches(0.25), w3 - Inches(0.5), h_r2 - Inches(0.5))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = p_title
        set_font(r, size=Pt(15), color=p_color, bold=True)
        p2 = tf.add_paragraph()
        p2.space_before = Pt(8)
        r2 = p2.add_run()
        r2.text = p_desc
        set_font(r2, size=Pt(12), color=C_TEXT_BODY)

    set_speaker_notes(s4, """
【演讲要点】
1. 体系大盘：各位请看这张全景图。这七大支柱不是分散的孤立点，而是分工严密的一整套闭环防线。
2. 逻辑递进：前四根支柱（模型、权限、集成、底座）是“筑基工程”，守住安全底线，融入现有系统；后三根支柱（研发平台、Skill库、行业模型）是“跃迁工程”，让AI沉淀为企业带不走的智力资产与竞争壁垒。
3. 演讲节奏：接下来，我们依次逐一深入探讨每一大支柱的具体实战解法！
""")

    # --------------------------------------------------------------------------
    # Slide 5: 考量一：模型路线抉择与数据安全之盾
    # --------------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank_layout)
    add_full_bg(s5, prs, C_BG_LIGHT)
    add_header(s5, "Pillar 01: Model Route & Security", "考量一：开源自建、原厂公域抑或混合多模型架构？", "模型选型决定投入规模与安全底线，构建‘数据分级、模型分流’的动态路由机制")
    add_footer(s5, 5)

    # 3列对比 + 底部横幅建议
    col_w5 = Inches(3.64)
    top5 = Inches(1.95)
    h5 = Inches(2.8)

    # 1. 开源自建
    create_card(s5, Inches(0.8), top5, col_w5, h5, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb = s5.shapes.add_textbox(Inches(1.0), top5 + Inches(0.2), col_w5 - Inches(0.4), h5 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "路线 A：开源私有部署\n(Llama / DeepSeek / Qwen)"
    set_font(r, size=Pt(14), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "优势：数据完全不出内网，绝对物理隔离；自主可控，满足高合规监管；",
        "挑战：GPU硬件采购与租赁极贵；算力运维（vLLM/加速）门槛极高；长上下文推理性能面临瓶颈；开源模型迭代迅速易落后。"
    ]
    for b in bullets:
        p_b = tf.add_paragraph()
        p_b.space_before = Pt(6)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(11.5), color=C_TEXT_BODY)

    # 2. 原厂公域
    create_card(s5, Inches(0.8) + col_w5 + Inches(0.38), top5, col_w5, h5, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb = s5.shapes.add_textbox(Inches(0.8) + col_w5 + Inches(0.38) + Inches(0.2), top5 + Inches(0.2), col_w5 - Inches(0.4), h5 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "路线 B：原厂公有云 API\n(Claude / OpenAI / Azure)"
    set_font(r, size=Pt(14), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "优势：前沿顶尖智力密度，深度推理能力强；开箱即用免运维，弹性伸缩；",
        "挑战：跨国网络与数据驻留合规风险；敏感商业机密与PII泄露隐患；长期强依赖与潜在厂商锁死（Vendor Lock-in）。"
    ]
    for b in bullets:
        p_b = tf.add_paragraph()
        p_b.space_before = Pt(6)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(11.5), color=C_TEXT_BODY)

    # 3. 混合多模型
    create_card(s5, Inches(0.8) + (col_w5 + Inches(0.38))*2, top5, col_w5, h5, bg_color=RGBColor(240, 247, 255), border_color=C_PRIMARY_BLUE)
    tb = s5.shapes.add_textbox(Inches(0.8) + (col_w5 + Inches(0.38))*2 + Inches(0.2), top5 + Inches(0.2), col_w5 - Inches(0.4), h5 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "路线 C：混合多模型范式 ★\n(Hybrid Multi-Model)"
    set_font(r, size=Pt(14), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "核心：两全其美，兼顾绝对安全与前沿智力；数据不动模型动，动态按需调度；",
        "精髓：建立企业级多模型抽象治理层，随时按业务场景、成本、合规策略敏捷切换，不把鸡蛋放在一个篮子里。"
    ]
    for b in bullets:
        p_b = tf.add_paragraph()
        p_b.space_before = Pt(6)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(11.5), color=C_TEXT_BODY)

    # 底部横幅：落地实施方案
    bot_card = create_card(s5, Inches(0.8), Inches(4.95), Inches(11.733), Inches(1.8), bg_color=C_BG_CARD_LIGHT, border_color=C_ACCENT_GOLD)
    tb_bot = s5.shapes.add_textbox(Inches(1.1), Inches(5.1), Inches(11.133), Inches(1.5))
    tf_bot = tb_bot.text_frame
    tf_bot.word_wrap = True
    p = tf_bot.paragraphs[0]
    r = p.add_run()
    r.text = "【落地建议】构建企业级“AI 安全防火墙与智能网关（AI Security Gateway）”"
    set_font(r, size=Pt(15), color=C_TEXT_DARK, bold=True)

    items = [
        ("数据红线（绝密区）", "核心财务、交易风控、专有算法 → 强制路由至内网私有小模型/量化集群，物理封锁，绝不出境；"),
        ("数据绿线（公域区）", "通用编程、公开发布润色、宏观研读 → 经网关自动脱敏（PII Anonymization）后路由至原厂顶尖API；"),
        ("动态安全围栏", "在网关处集成对抗性Prompt注入拦截、内容合规审计与成本计量，让每一次调用都在企业掌控之中。")
    ]
    for title, desc in items:
        p_t = tf_bot.add_paragraph()
        p_t.space_before = Pt(4)
        r_t = p_t.add_run()
        r_t.text = f"✔ {title}："
        set_font(r_t, size=Pt(12), color=C_PRIMARY_BLUE, bold=True)
        r_d = p_t.add_run()
        r_d.text = desc
        set_font(r_d, size=Pt(12), color=C_TEXT_BODY)

    set_speaker_notes(s5, """
【演讲要点】
1. 观点纠偏：很多企业要么走极端——花几千万自建大集群，结果运维不下去了；要么不管不顾直接全用公网API，法务天天提心吊胆。
2. 推荐方案：混合模式才是成熟企业的唯一正解！关键是要在中间立起一个“AI安全网关”。
3. 重点强调红黄绿三级数据流：让现场的合规官和安全官明白，我们不是不要公网大模型，而是用工程手段把安全防线筑死在前面。
""")

    # --------------------------------------------------------------------------
    # Slide 6: 考量二：细粒度权限矩阵与边界防线
    # --------------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank_layout)
    add_full_bg(s6, prs, C_BG_LIGHT)
    add_header(s6, "Pillar 02: Access Control & RAG Isolation", "考量二：细粒度权限矩阵 —— RAG数据隔离与模型角色准入", "谨防语义模糊检索打穿传统SQL权限体系，建立多维安全上下文与角色模型配额")
    add_footer(s6, 6)

    # 左右双栏：左侧 RAG 权限三部曲，右侧模型访问 RBAC
    c6_w = Inches(5.6)
    c6_top = Inches(1.95)
    c6_h = Inches(4.7)

    # 左侧：RAG 隔离
    create_card(s6, Inches(0.8), c6_top, c6_w, c6_h, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb_l = s6.shapes.add_textbox(Inches(1.1), c6_top + Inches(0.3), c6_w - Inches(0.6), c6_h - Inches(0.6))
    tfl = tb_l.text_frame
    tfl.word_wrap = True
    p = tfl.paragraphs[0]
    r = p.add_run()
    r.text = "RAG检索增强生成的‘权限穿透’防范"
    set_font(r, size=Pt(17), color=C_ACCENT_RED, bold=True)

    warn_p = tfl.add_paragraph()
    warn_p.space_before = Pt(8)
    r_w = warn_p.add_run()
    r_w.text = "⚠ 现实教训：知识库全局向量索引导致‘通过模糊检索绕过传统数据库RBAC’，员工提问即可调阅保密人事与薪酬数据！"
    set_font(r_w, size=Pt(11.5), color=C_ACCENT_RED)

    steps = [
        ("第一步：文档入库 ACL 元数据打标", "每个文档切片（Chunk）在Embedding入库时，必须注入密级、归属部门ID与职级访问掩码元数据；"),
        ("第二步：检索阶段注入安全上下文（Pre-filter）", "网关截获用户身份Token，转换为向量检索前置硬过滤条件，用户无权查阅的文档向量直接被物理排除；"),
        ("第三步：回答生成前二次校验（Post-check）", "大模型在组织最终Prompt作答前，再次执行上下文越权稽核，杜绝基于推理联想拼凑出的涉密信息。")
    ]
    for t_s, d_s in steps:
        p_s = tfl.add_paragraph()
        p_s.space_before = Pt(10)
        r_s = p_s.add_run()
        r_s.text = f"▶ {t_s}\n"
        set_font(r_s, size=Pt(12.5), color=C_PRIMARY_BLUE, bold=True)
        r_d = p_s.add_run()
        r_d.text = d_s
        set_font(r_d, size=Pt(11.5), color=C_TEXT_BODY)

    # 右侧：模型角色准入 RBAC
    create_card(s6, Inches(0.8) + c6_w + Inches(0.533), c6_top, c6_w, c6_h, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb_r = s6.shapes.add_textbox(Inches(0.8) + c6_w + Inches(0.533) + Inches(0.3), c6_top + Inches(0.3), c6_w - Inches(0.6), c6_h - Inches(0.6))
    tfr = tb_r.text_frame
    tfr.word_wrap = True
    p = tfr.paragraphs[0]
    r = p.add_run()
    r.text = "基于角色的模型准入策略（RBAC for Models）"
    set_font(r, size=Pt(17), color=C_PRIMARY_BLUE, bold=True)

    intro_p = tfr.add_paragraph()
    intro_p.space_before = Pt(8)
    r_i = intro_p.add_run()
    r_i.text = "★ 治理原则：严禁向全员无差别开放所有顶尖算力模型，按角色与任务场景建立精细化配额与准入矩阵。"
    set_font(r_i, size=Pt(11.5), color=C_PRIMARY_BLUE)

    tiers = [
        ("前台基层员工（行政/客服/日常考勤）", "选用轻量化小模型（SLM）：响应速度以毫秒计，成本极低，足以应付高频常规查询，规避算力浪费；"),
        ("软件工程师与测试团队", "选用代码专属模型（具备工具调用与超长上下文）：定向赋能编码、单测生成与报错日志诊断；"),
        ("核心高管与高级架构师/法务团队", "开放超高阶深层推理大模型：支持复杂架构设计、合规审查与战略分析，严格受控并记录全链路审计日志；"),
        ("企业级配额熔断机制（FinOps）", "按部门、项目设置每月Token上限，防止无节制滥用产生意外天价账单。")
    ]
    for t_s, d_s in tiers:
        p_s = tfr.add_paragraph()
        p_s.space_before = Pt(10)
        r_s = p_s.add_run()
        r_s.text = f"● {t_s}\n"
        set_font(r_s, size=Pt(12.5), color=C_TEXT_DARK, bold=True)
        r_d = p_s.add_run()
        r_d.text = d_s
        set_font(r_d, size=Pt(11.5), color=C_TEXT_BODY)

    set_speaker_notes(s6, """
【演讲要点】
1. 痛点生动举例：很多公司给高管演示RAG时很开心，结果有测试人员试探性输入“请帮我总结一下下周裁员名单”，系统啪一下输出了三页纸——这就是没有在切片时打标ACL的典型惨案。
2. 架构要义：向量数据库本身是不懂组织架构的，安全防线必须做在向量检索的Pre-filtering（前置过滤）阶段。
3. 财务与算力精细化：不要让前台查个放假通知也调用最贵的超大模型，分级配置模型才是成熟企业的风范。
""")

    # --------------------------------------------------------------------------
    # Slide 7: 考量三：润物细无声 —— 告别“孤岛对话框”，深嵌核心业务系统
    # --------------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank_layout)
    add_full_bg(s7, prs, C_BG_LIGHT)
    add_header(s7, "Pillar 03: Native Business Integration", "考量三：润物细无声 —— 拒绝孤岛对话框，大模型深嵌业务神经", "大模型的最高境界不是让人感知到它的存在，而是化作业务系统的智能伴侣")
    add_footer(s7, 7)

    # 顶部反思卡片 + 下面三列落地场景
    banner_w = Inches(11.733)
    banner_h = Inches(1.1)
    create_card(s7, Inches(0.8), Inches(1.95), banner_w, banner_h, bg_color=RGBColor(254, 242, 242), border_color=RGBColor(252, 165, 165))
    tb_b = s7.shapes.add_textbox(Inches(1.1), Inches(2.05), banner_w - Inches(0.6), banner_h - Inches(0.2))
    tf_b = tb_b.text_frame
    tf_b.word_wrap = True
    p = tf_b.paragraphs[0]
    r = p.add_run()
    r.text = "【痛点反思】拒绝‘交差式全员AI聊天网页’！"
    set_font(r, size=Pt(14), color=C_ACCENT_RED, bold=True)
    p2 = tf_b.add_paragraph()
    r2 = p2.add_run()
    r2.text = "搭建一个内网ChatGPT式独立网站让员工来回切换窗口、复制粘贴，割裂感严重、门庭冷落。AI必须以无头组件（Headless UI）或智能体形态，深嵌在日常业务系统的审批流、输入框与表单之中。"
    set_font(r2, size=Pt(12), color=C_TEXT_BODY)

    # 三列落地实践
    col_w7 = Inches(3.64)
    top7 = Inches(3.25)
    h7 = Inches(3.4)

    # 场景 1: HR 系统 AskHR
    create_card(s7, Inches(0.8), top7, col_w7, h7, bg_color=C_BG_CARD_LIGHT, border_color=C_PRIMARY_BLUE)
    tb = s7.shapes.add_textbox(Inches(1.0), top7 + Inches(0.2), col_w7 - Inches(0.4), h7 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "场景一：HR系统内嵌 AskHR\n(业务闭环驱动)"
    set_font(r, size=Pt(15), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "原生嵌入HR门户：用户在考勤福利页面直接唤起侧边栏对话；",
        "精准上下文答复：基于员工司龄、职级、属地政策即时给出无误政策解答；",
        "一键触达业务Action：解答完毕后紧跟一句“是否直接为您提交请假审批单？”，调用标准API一键发起OA流程，无需手动填表。"
    ]
    for b in bullets:
        p_b = tf.add_paragraph()
        p_b.space_before = Pt(8)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(11.5), color=C_TEXT_BODY)

    # 场景 2: IT 运维 AskIT
    create_card(s7, Inches(0.8) + col_w7 + Inches(0.38), top7, col_w7, h7, bg_color=C_BG_CARD_LIGHT, border_color=C_PRIMARY_BLUE)
    tb = s7.shapes.add_textbox(Inches(0.8) + col_w7 + Inches(0.38) + Inches(0.2), top7 + Inches(0.2), col_w7 - Inches(0.4), h7 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "场景二：IT系统内嵌 AskIT\n(故障自愈与运维助手)"
    set_font(r, size=Pt(15), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "控制台报错即时抓取：系统报错时直接读取控制台堆栈信息，无需手动拷日志；",
        "检索历史故障库：秒级比对企业数十年沉淀的历史排障工单与根因分析；",
        "安全自动化处置：生成诊断排查脚本，经工程师授权后自动执行故障节点隔离或重试，缩短MTTR 80%以上。"
    ]
    for b in bullets:
        p_b = tf.add_paragraph()
        p_b.space_before = Pt(8)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(11.5), color=C_TEXT_BODY)

    # 场景 3: 业务流程广泛嵌入
    create_card(s7, Inches(0.8) + (col_w7 + Inches(0.38))*2, top7, col_w7, h7, bg_color=C_BG_CARD_LIGHT, border_color=C_PRIMARY_BLUE)
    tb = s7.shapes.add_textbox(Inches(0.8) + (col_w7 + Inches(0.38))*2 + Inches(0.2), top7 + Inches(0.2), col_w7 - Inches(0.4), h7 - Inches(0.4))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "场景三：ERP/采购/财务嵌入\n(全链路隐形赋能)"
    set_font(r, size=Pt(15), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "报销初审自动化：发票上传时自动比对出差标准，智能校验防伪与合规预警；",
        "合同审查侧边栏：在法务签署系统旁比对历史违约条款，高亮风险表述；",
        "标准架构协议：基于微前端（Micro Frontends）与MCP模型上下文协议，实现即插即用的敏捷装配。"
    ]
    for b in bullets:
        p_b = tf.add_paragraph()
        p_b.space_before = Pt(8)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(11.5), color=C_TEXT_BODY)

    set_speaker_notes(s7, """
【演讲要点】
1. 尖锐反思：很多CIO向我抱怨花大价钱做了个聊天框，员工根本不用。因为换作是我，我也懒得开一个网页去复制粘贴。
2. 核心价值：AI不是目的，业务流程才是目的！在HR系统中嵌入AskHR，让AI不只是“答复”，而是能够直接“调用接口帮我请假”；在IT运维中嵌入AskIT，直接抓堆栈报错出诊断方案。
3. 架构理念：微前端 + 无头UI（Headless），像插座一样让任何业务系统随插随用。
""")

    # --------------------------------------------------------------------------
    # Slide 8: 考量四：基础设施底座 —— 混合多云融合，绝不另起“AI 烟囱”
    # --------------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank_layout)
    add_full_bg(s8, prs, C_BG_LIGHT)
    add_header(s8, "Pillar 04: Cloud-Native & Infrastructure Fusion", "考量四：混合多云融合 —— 严防重蹈覆辙，绝不另起“AI 烟囱”", "将AI工作负载全面纳入既有云原生调度、全栈可观测性与FinOps算力财务运营")
    add_footer(s8, 8)

    # 三张大卡片，横向展开
    col_w8 = Inches(3.64)
    top8 = Inches(1.95)
    h8 = Inches(4.7)

    # 1. 容器化编排
    create_card(s8, Inches(0.8), top8, col_w8, h8, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb1 = s8.shapes.add_textbox(Inches(1.0), top8 + Inches(0.3), col_w8 - Inches(0.4), h8 - Inches(0.6))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p = tf1.paragraphs[0]
    r = p.add_run()
    r.text = "01. 云原生统一调度\n(反烟囱 / 统一纳管)"
    set_font(r, size=Pt(16), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "拒绝硬件孤岛：坚决防止业务部门私下采购几台高配服务器拉宽带搞孤立系统；",
        "容器化全面纳管：将微调、推理、Embedding向量库全部容器化，纳管至OpenShift / Kubernetes统一资源池；",
        "GPU算力池化：支持多租户切分与动态分配（vGPU / MIG），根据白天推理高峰与夜间微调训练实现弹性潮汐调度；",
        "跨云灾备集成：无缝融入企业既有的混合多云网络隔离与异地容灾架构。"
    ]
    for b in bullets:
        p_b = tf1.add_paragraph()
        p_b.space_before = Pt(10)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(12), color=C_TEXT_BODY)

    # 2. 全栈可观测性
    create_card(s8, Inches(0.8) + col_w8 + Inches(0.38), top8, col_w8, h8, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb2 = s8.shapes.add_textbox(Inches(0.8) + col_w8 + Inches(0.38) + Inches(0.2), top8 + Inches(0.3), col_w8 - Inches(0.4), h8 - Inches(0.6))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p = tf2.paragraphs[0]
    r = p.add_run()
    r.text = "02. 全栈指标可观测性\n(打开模型黑盒)"
    set_font(r, size=Pt(16), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "传统指标同台监控：杜绝AI作为不可见黑盒运转，将AI服务与传统微服务共同监控；",
        "模型特有指标捕获：实时监控Token消耗速率、首字延迟（TTFT）、并发吞吐量、上下文饱和度；",
        "质量与幻觉告警：建立模型响应语义漂移检测、输出拒答率与内容安全触发率告警流水线；",
        "统一运维大盘：汇聚至企业现有Prometheus / OpenTelemetry大盘，实现端到端链路追踪。"
    ]
    for b in bullets:
        p_b = tf2.add_paragraph()
        p_b.space_before = Pt(10)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(12), color=C_TEXT_BODY)

    # 3. FinOps 算力治理
    create_card(s8, Inches(0.8) + (col_w8 + Inches(0.38))*2, top8, col_w8, h8, bg_color=RGBColor(240, 247, 255), border_color=C_PRIMARY_BLUE)
    tb3 = s8.shapes.add_textbox(Inches(0.8) + (col_w8 + Inches(0.38))*2 + Inches(0.2), top8 + Inches(0.3), col_w8 - Inches(0.4), h8 - Inches(0.6))
    tf3 = tb3.text_frame
    tf3.word_wrap = True
    p = tf3.paragraphs[0]
    r = p.add_run()
    r.text = "03. AI 财务运营（FinOps）\n(算力清晰分摊)"
    set_font(r, size=Pt(16), color=C_PRIMARY_BLUE, bold=True)
    bullets = [
        "算力分摊（Chargeback）：打破大锅饭，基于API Key与项目组精准计量每一次Token消耗；",
        "预算配额与熔断：设定部门月度与年度预算硬阈值，超限自动降级为经济型模型或熔断报警；",
        "ROI投资回报衡量：清晰量化各业务条线算力支出与业务产出效率的比值；",
        "持续成本优化：通过Prompt缓存（Prompt Caching）、小模型蒸馏与量化推理削减50%+长远成本。"
    ]
    for b in bullets:
        p_b = tf3.add_paragraph()
        p_b.space_before = Pt(10)
        r_b = p_b.add_run()
        r_b.text = "• " + b
        set_font(r_b, size=Pt(12), color=C_TEXT_BODY)

    set_speaker_notes(s8, """
【演讲要点】
1. 对齐CIO关切：过去十几年我们花巨资搭建了云原生基座（K8s/OpenShift），千万不要因为AI来了就再搞一套割裂的物理服务器。
2. 架构规范：大模型本质上也是一种高并发微服务，必须被现有的调度器统一纳管、统一监控。
3. 财务与治理：向领导汇报最怕说不清花了多少钱。引入AI FinOps，哪个部门用了多少Token、谁超标了、谁节省了，一清二楚。
""")

    # --------------------------------------------------------------------------
    # Slide 9: 考量五：软件开发型企业破局 —— 打造统一的大模型开发者门户
    # --------------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank_layout)
    add_full_bg(s9, prs, C_BG_LIGHT)
    add_header(s9, "Pillar 05: Developer Enablement & Gateway", "考量五：软件研发型企业破局 —— 统一开发者门户与安全网关", "既放开手脚给程序员最强大的智能利器，又在无形中为企业专有源码扣紧安全长城")
    add_footer(s9, 9)

    # 4个横向分块卡片
    col_w9 = Inches(2.7)
    gap9 = Inches(0.3)
    top9 = Inches(1.95)
    h9 = Inches(4.7)

    modules = [
        ("01. 统一凭证与生命周期", "一站式API Key申请与审批流；支持细粒度IP白名单绑定；项目结束或员工离职自动失效；定期强制密钥轮转（Rotation），根除影子AI个人私下绑卡乱象。", C_PRIMARY_BLUE),
        ("02. 协议标准代理转换", "屏蔽底层各大模型厂家API差异；向上输出业界通用的标准格式接口；实现底层在Claude、DeepSeek、自建开源模型之间的一键无缝热切换，对上层透明。", C_PRIMARY_BLUE),
        ("03. 全研发工具链覆盖", "不仅支持Web界面；更原生支撑IDE代码补全插件；深度兼容新一代自主终端智能体（如Claude Code、Codex工具集、DeepSeek harness），打通CI/CD与自动化诊断。", C_ACCENT_GOLD),
        ("04. 源码防泄露安全网", "出站代码自动静态语义扫描；实时检测并阻断硬编码密码、数据库凭证与专有协议泄露；拦截存在侵权风险的开源协议代码片段，为企业知识产权筑牢防火墙。", C_ACCENT_RED),
    ]

    for idx, (m_title, m_desc, m_color) in enumerate(modules):
        c_left = Inches(0.8) + idx * (col_w9 + gap9)
        create_card(s9, c_left, top9, col_w9, h9, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
        tb = s9.shapes.add_textbox(c_left + Inches(0.2), top9 + Inches(0.25), col_w9 - Inches(0.4), h9 - Inches(0.5))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = m_title
        set_font(r, size=Pt(15), color=m_color, bold=True)

        # 描述分段
        lines = m_desc.split("；")
        for line in lines:
            if line.strip():
                p_l = tf.add_paragraph()
                p_l.space_before = Pt(10)
                r_l = p_l.add_run()
                r_l.text = "• " + line.strip()
                set_font(r_l, size=Pt(12), color=C_TEXT_BODY)

    set_speaker_notes(s9, """
【演讲要点】
1. 直击痛点：台下很多研发主管肯定深有感触——工程师们为了提效，私下找各种插件、用自己的外网账号。你的核心业务逻辑、数据库密码，随时在被上传给外网大模型。
2. 堵不如疏：严厉禁止是没有用的，必须主动搭建“企业级开发者门户（AI Developer Gateway）”。
3. 武器支持：统一发放企业Key，无论开发人员在IDE里写代码，还是在终端用新一代智能体（如Claude Code、Codex工具、DeepSeek harness），全部接入企业网关，后台自动拦截密码与敏感代码，安全与生产力兼得！
""")

    # --------------------------------------------------------------------------
    # Slide 10: 考量六：智力资产永续 —— 建立企业 Skill 库，化员工技能为组织财富
    # --------------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank_layout)
    add_full_bg(s10, prs, C_BG_LIGHT)
    add_header(s10, "Pillar 06: Enterprise Skill Asset Library", "考量六：智力资产永续 —— 建立企业Skill库，化员工技能为组织财富", "通用Prompt没有技术壁垒，业务编排的Skill与MCP工作流才是企业真正的核心资产")
    add_footer(s10, 10)

    # 左右结构：左侧认知升级与资产化痛点，右侧三大机制建设
    c10_w = Inches(5.6)
    c10_top = Inches(1.95)
    c10_h = Inches(4.7)

    create_card(s10, Inches(0.8), c10_top, c10_w, c10_h, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb_l = s10.shapes.add_textbox(Inches(1.1), c10_top + Inches(0.3), c10_w - Inches(0.6), c10_h - Inches(0.6))
    tfl = tb_l.text_frame
    tfl.word_wrap = True
    p = tfl.paragraphs[0]
    r = p.add_run()
    r.text = "从‘Prompt技巧’到‘企业级Skill资产’"
    set_font(r, size=Pt(17), color=C_PRIMARY_BLUE, bold=True)

    points_l = [
        ("传统企业的隐痛：人走经验走", "资深架构师或业务专家离职，脑海中的排障经验、业务潜规则、系统架构精妙取舍随之流失，Word文档根本无法记载全部精髓。"),
        ("认知的代际升维：何谓Skill？", "不仅是一段简单的自然语言Prompt，而是融合了特定业务上下文、参数校验、MCP工具调用规范（Tool Use）与自动化编排的复合工作流。"),
        ("核心护城河确立", "开源模型大家都能下载，公网API人人都能调用。唯独企业多年沉淀的独家业务Skill库，才是对手不可复制的数字护城河。")
    ]
    for t_p, d_p in points_l:
        p_t = tfl.add_paragraph()
        p_t.space_before = Pt(12)
        r_t = p_t.add_run()
        r_t.text = f"◆ {t_p}\n"
        set_font(r_t, size=Pt(13), color=C_TEXT_DARK, bold=True)
        r_d = p_t.add_run()
        r_d.text = d_p
        set_font(r_d, size=Pt(12), color=C_TEXT_BODY)

    create_card(s10, Inches(0.8) + c10_w + Inches(0.533), c10_top, c10_w, c10_h, bg_color=RGBColor(240, 247, 255), border_color=C_PRIMARY_BLUE)
    tb_r = s10.shapes.add_textbox(Inches(0.8) + c10_w + Inches(0.533) + Inches(0.3), c10_top + Inches(0.3), c10_w - Inches(0.6), c10_h - Inches(0.6))
    tfr = tb_r.text_frame
    tfr.word_wrap = True
    p = tfr.paragraphs[0]
    r = p.add_run()
    r.text = "落地建设的三大关键机制"
    set_font(r, size=Pt(17), color=C_PRIMARY_BLUE, bold=True)

    points_r = [
        ("机制一：搭建企业统一‘AI技能集市（Skill Marketplace）’", "各部门按标准化规范封装高频业务技能（如：财报交叉审计Skill、慢SQL自动调优Agent、合规合同比对器），评审后上架全集团共享。"),
        ("机制二：革新绩效激励文化，奖励‘资产贡献者’", "设立企业AI技能卓越贡献奖，将员工沉淀技能资产的质量与年度晋升、绩效挂钩，打破‘教会徒弟饿死师父’的本位主义。"),
        ("机制三：铸就永不贬值的‘超级组织大脑’", "新员工入职即可一键调用十余年老专家沉淀的标准化Skill，瞬间具备专家级作战能力。铁打的营盘流水的兵，企业智力复利不断增长。")
    ]
    for t_p, d_p in points_r:
        p_t = tfr.add_paragraph()
        p_t.space_before = Pt(12)
        r_t = p_t.add_run()
        r_t.text = f"★ {t_p}\n"
        set_font(r_t, size=Pt(13), color=C_TEXT_DARK, bold=True)
        r_d = p_t.add_run()
        r_d.text = d_p
        set_font(r_d, size=Pt(12), color=C_TEXT_BODY)

    set_speaker_notes(s10, """
【演讲要点】
1. 触动一把手：这一页最容易引起董事长、CEO和HRD的共鸣。问台下管理者：核心骨干离职，是不是你们最担心的事？
2. 概念破局：不要跟风天天比赛写Prompt了！Prompt是廉价的，Skill（包含上下文、工具调用、逻辑分支的自动化工作流）才是无价的。
3. 最终效果：把十位老专家的绝活变成标准Skill，新员工入职就能调起来用，企业的智力资产实现了永续传承。
""")

    # --------------------------------------------------------------------------
    # Slide 11: 考量七：深水区突围 —— 行业垂直大模型的深耕与定制化解法
    # --------------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank_layout)
    add_full_bg(s11, prs, C_BG_LIGHT)
    add_header(s11, "Pillar 07: Domain-Specific Vertical LLM", "考量七：深水区突围 —— 行业垂直大模型的深耕与定制解法", "通用大模型懂通识但不懂深水区行规，基于私域高质量知识打造专业数字行家")
    add_footer(s11, 11)

    # 上下结构：上方是通识局限 vs 垂直价值；下方是落地科学组合拳
    c11_top_w = Inches(11.733)
    c11_top_h = Inches(1.8)
    create_card(s11, Inches(0.8), Inches(1.95), c11_top_w, c11_top_h, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
    tb_t = s11.shapes.add_textbox(Inches(1.1), Inches(2.1), c11_top_w - Inches(0.6), c11_top_h - Inches(0.3))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    p = tf_t.paragraphs[0]
    r = p.add_run()
    r.text = "【核心洞见】通用大模型的‘通识幻觉’与行业深水区的严苛要求"
    set_font(r, size=Pt(15), color=C_PRIMARY_BLUE, bold=True)

    p_body = tf_t.add_paragraph()
    p_body.space_before = Pt(6)
    r_b = p_body.add_run()
    r_b.text = "通用大模型可以写唐诗宋词，可以做通识答疑，但在面对银行反洗钱（AML）嵌套穿透、工业高精加工微秒级故障时序、特种医疗复杂合规禁忌时，往往产生致命幻觉。核心生产力场景必须依靠深谙‘行业黑话、业务因果与监管红线’的行业专属模型。"
    set_font(r_b, size=Pt(12), color=C_TEXT_BODY)

    # 下方：四步科学落地组合拳
    w11_col = Inches(2.7)
    gap11 = Inches(0.3)
    top11_sub = Inches(3.95)
    h11_sub = Inches(2.7)

    steps11 = [
        ("01. 拒绝盲目零训练", "坚决不做从零预训练万亿参数大模型的烧钱游戏；直接选用业界最优秀的开源工业级/可信基座模型作为坚实底座。", C_PRIMARY_BLUE),
        ("02. 私域高质量数据清洗", "汇聚企业数十年积累的独有拓扑图谱、合规文件、故障案例库与术语库；执行严苛的数据清洗与专业语义标注。", C_PRIMARY_BLUE),
        ("03. 领域持续微调（SFT）", "针对深水区业务逻辑进行领域持续预训练与精细化指令微调（SFT），让模型在潜空间中参透行业特有因果链条。", C_ACCENT_GOLD),
        ("04. 专家反馈对齐（RLHF）", "引入资深行业业务专家建立评估奖励模型，通过强化学习（DPO/RLHF）对齐监管底线，彻底消除高危幻觉。", C_ACCENT_GREEN),
    ]

    for idx, (s_title, s_desc, s_color) in enumerate(steps11):
        c_left = Inches(0.8) + idx * (w11_col + gap11)
        create_card(s11, c_left, top11_sub, w11_col, h11_sub, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
        tb = s11.shapes.add_textbox(c_left + Inches(0.2), top11_sub + Inches(0.2), w11_col - Inches(0.4), h11_sub - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = s_title
        set_font(r, size=Pt(14), color=s_color, bold=True)

        p2 = tf.add_paragraph()
        p2.space_before = Pt(8)
        r2 = p2.add_run()
        r2.text = s_desc
        set_font(r2, size=Pt(11.5), color=C_TEXT_BODY)

    set_speaker_notes(s11, """
【演讲要点】
1. 澄清常识误区：不要相信通用模型无所不能的炒作。金融风控、医疗、电网调度，错一个小数点就要出大事故，通用模型的“一本正经胡说八道”是不可接受的。
2. 务实工程路径：企业千万不要被忽悠去从零训模型！站在开源巨人的肩膀上，用我们独家、干净的行业业务数据做持续SFT和专家对齐，花费几十万就能做出极其实用、行业壁垒极深的专属专家模型。
""")

    # --------------------------------------------------------------------------
    # Slide 12: 总结与行动蓝图 —— 企业级 AI 建设的“三步走”实施路径
    # --------------------------------------------------------------------------
    s12 = prs.slides.add_slide(blank_layout)
    add_full_bg(s12, prs, C_BG_LIGHT)
    add_header(s12, "Roadmap & Action Blueprint", "行动蓝图：企业级AI落地的‘三步走’推进路线", "从底线防线到场景深耕，最终迈向沉淀行业资产的全面智能化卓越组织")
    add_footer(s12, 12)

    col_w12 = Inches(3.64)
    top12 = Inches(1.95)
    h12 = Inches(3.3)

    phases = [
        ("阶段一：筑牢底座与安全边界\n(第 1 - 3 个月)", [
            "构建企业统一大模型开发者网关，收拢公网API调用；",
            "建立数据红黄绿分级标准与安全过滤拦截机制；",
            "实施RAG切片ACL打标与向量检索前置硬过滤；",
            "搭建基于K8s/OpenShift的统一算力容器化纳管。"
        ], C_PRIMARY_BLUE),
        ("阶段二：业务原生嵌入与Skill沉淀\n(第 4 - 6 个月)", [
            "在HR与IT运维系统中深度嵌入AskHR与AskIT微服务；",
            "在采购、报销、审批流中实现无头化智能伴侣；",
            "上线企业级AI技能资产集市（Skill Marketplace）；",
            "推出技能贡献激励制度，推动骨干业务经验代码化。"
        ], C_PRIMARY_BLUE),
        ("阶段三：深水区突围与全面复利\n(第 7 - 12 个月)", [
            "汇聚私域高质量行业数据，启动垂直领域模型微调；",
            "全面推行AI FinOps算力计量与动态部门成本分摊；",
            "沉淀具备数十万复用能力的超级组织大脑；",
            "形成面向市场输出的行业级高壁垒数字解决方案。"
        ], C_ACCENT_GOLD),
    ]

    for idx, (p_title, p_bullets, p_color) in enumerate(phases):
        c_left = Inches(0.8) + idx * (col_w12 + Inches(0.38))
        create_card(s12, c_left, top12, col_w12, h12, bg_color=C_BG_CARD_LIGHT, border_color=C_BORDER_LIGHT)
        tb = s12.shapes.add_textbox(c_left + Inches(0.2), top12 + Inches(0.2), col_w12 - Inches(0.4), h12 - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = p_title
        set_font(r, size=Pt(15), color=p_color, bold=True)
        for b in p_bullets:
            p_b = tf.add_paragraph()
            p_b.space_before = Pt(8)
            r_b = p_b.add_run()
            r_b.text = "✔ " + b
            set_font(r_b, size=Pt(11.5), color=C_TEXT_BODY)

    # 底部金句横幅
    motto_card = create_card(s12, Inches(0.8), Inches(5.45), Inches(11.733), Inches(1.3), bg_color=C_BG_DARK, border_color=C_ACCENT_GOLD)
    tb_m = s12.shapes.add_textbox(Inches(1.1), Inches(5.55), Inches(11.133), Inches(1.1))
    tf_m = tb_m.text_frame
    tf_m.word_wrap = True
    p = tf_m.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "“不为一时的 Demo 幻象所惑，善弈者谋势，不善弈者谋子。”"
    set_font(r, size=Pt(16), color=C_ACCENT_GOLD, bold=True)
    p2 = tf_m.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_before = Pt(6)
    r2 = p2.add_run()
    r2.text = "把底座筑牢，把边界划清，把资产留住，把业务做实 —— 立于不败之地，行至从容之境！"
    set_font(r2, size=Pt(13), color=C_TEXT_WHITE)

    set_speaker_notes(s12, """
【演讲总结要点】
1. 给出实操节奏：不要试图一天之内把所有事情做完。按照“稳固底线（1-3月）→ 嵌入业务与沉淀资产（4-6月）→ 行业模型深耕（7-12月）”三步走，每一步都有可交付、可量化的里程碑。
2. 总结升华：呼应开头的“零号客户”精神——我们要做的是能支撑企业未来十年数字化生命力的基石工程，而不是昙花一现的烟火秀。
""")

    # --------------------------------------------------------------------------
    # Slide 13: 封底（Q&A 与致谢交流）
    # --------------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank_layout)
    add_full_bg(s13, prs, C_BG_DARK)

    # 标题与副标题
    title13 = s13.shapes.add_textbox(Inches(1.2), Inches(1.8), Inches(10.9), Inches(1.8))
    tf13 = title13.text_frame
    tf13.word_wrap = True
    p = tf13.paragraphs[0]
    r = p.add_run()
    r.text = "感谢聆听 · 敬请指正"
    set_font(r, size=Pt(36), color=C_TEXT_WHITE, bold=True)

    p2 = tf13.add_paragraph()
    p2.space_before = Pt(8)
    r2 = p2.add_run()
    r2.text = "Q & A  |  现场交流与深度探讨"
    set_font(r2, size=Pt(22), color=C_ACCENT_GOLD, bold=True)

    # 交流联系卡片
    c13 = create_card(s13, Inches(1.2), Inches(3.8), Inches(10.9), Inches(2.2), bg_color=C_BG_CARD_DARK, border_color=RGBColor(30, 58, 100))
    tb_c = s13.shapes.add_textbox(Inches(1.5), Inches(4.0), Inches(10.3), Inches(1.8))
    tfc = tb_c.text_frame
    tfc.word_wrap = True

    p = tfc.paragraphs[0]
    r = p.add_run()
    r.text = "主讲人：孙希宝（东篱居士）"
    set_font(r, size=Pt(16), color=C_TEXT_WHITE, bold=True)

    items_contact = [
        ("专业背景", "三十年银行核心系统架构与软件工程 · 国际商业机器（IBM）十余载实践"),
        ("文章存卷", "东篱草堂文存 · 原文深度万字长卷详见：https://740808.xyz"),
        ("结语寄语", "愿与各位业界同仁携手，以从容沉稳之定力，共筑企业智能化之长青基业！")
    ]
    for k, v in items_contact:
        p_item = tfc.add_paragraph()
        p_item.space_before = Pt(8)
        r_k = p_item.add_run()
        r_k.text = f"• {k}： "
        set_font(r_k, size=Pt(13), color=C_ACCENT_CYAN, bold=True)
        r_v = p_item.add_run()
        r_v.text = v
        set_font(r_v, size=Pt(13), color=C_TEXT_LIGHT_GRAY)

    set_speaker_notes(s13, """
【封底互动要点】
1. 感谢所有到场嘉宾的耐心聆听！
2. 开放现场提问：大家在各自企业落地大模型或AI项目的过程中，遇到过哪些权限、安全、算力成本或者架构集成的具体困扰？我们现在可以深入交流探讨！
3. 提示听众可以访问博客 740808.xyz 查阅该篇博文的万字长卷原文。
""")

    # 保存演示文稿
    output_filename = "企业级AI解决方案与长远规划演讲推介.pptx"
    prs.save(output_filename)
    print(f"🎉 演示文稿生成完毕！已成功保存至：{output_filename}")
    print(f"📊 幻灯片共 {len(prs.slides)} 页，16:9 宽屏，已注入完整演讲者逐字备注。")

if __name__ == "__main__":
    build_deck()
