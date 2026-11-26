# -*- coding: utf-8 -*-
"""
Generate an executive-grade 16:9 widescreen PowerPoint presentation (.pptx):
國軍生成式AI文宣大海報製作教學.pptx
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor

OUTPUT_PPTX = "國軍生成式AI文宣大海報製作教學.pptx"
ASSETS_DIR = "assets"

# Color Palette
BG_DARK = RGBColor(6, 16, 30)         # #06101E 深邃深藍底色
BG_CARD = RGBColor(17, 34, 64)        # #112240 卡片背景
BORDER_COLOR = RGBColor(35, 53, 84)   # #233554 邊框灰藍
GOLD_COLOR = RGBColor(197, 160, 89)   # #C5A059 國軍榮譽金
CYAN_COLOR = RGBColor(100, 255, 218)  # #64FFDA 戰術科技青
TEXT_WHITE = RGBColor(255, 255, 255)  # 主標題白
TEXT_MUTED = RGBColor(136, 146, 176)  # #8892B0 說明灰
TEXT_BODY = RGBColor(204, 214, 246)   # #CCD6F6 內文淺藍白
ALERT_RED = RGBColor(229, 57, 53)     # 警戒紅
SAFE_GREEN = RGBColor(46, 125, 50)    # 安全綠

def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    def set_slide_background(slide):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = BG_DARK
        bg.line.fill.background()
        return bg

    def add_header(slide, category_text, title_text, slide_num):
        # Header text box
        header_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.733), Inches(0.9))
        tf = header_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

        # Category
        p_cat = tf.paragraphs[0]
        p_cat.text = category_text.upper()
        p_cat.font.name = "微軟正黑體"
        p_cat.font.size = Pt(11)
        p_cat.font.bold = True
        p_cat.font.color.rgb = GOLD_COLOR

        # Title
        p_title = tf.add_paragraph()
        p_title.text = title_text
        p_title.font.name = "微軟正黑體"
        p_title.font.size = Pt(22)
        p_title.font.bold = True
        p_title.font.color.rgb = TEXT_WHITE
        p_title.space_before = Pt(4)

        # Footer
        footer_box = slide.shapes.add_textbox(Inches(0.8), Inches(6.9), Inches(11.733), Inches(0.4))
        ftf = footer_box.text_frame
        ftf.word_wrap = True
        ftf.margin_left = ftf.margin_top = ftf.margin_right = ftf.margin_bottom = 0
        p_foot = ftf.paragraphs[0]
        p_foot.text = f"國軍政治作戰局 文宣心戰處 ｜ 內部教育訓練 ｜ 機密等級：公開 ｜ Slide {slide_num:02d} of 25"
        p_foot.font.name = "微軟正黑體"
        p_foot.font.size = Pt(9.5)
        p_foot.font.color.rgb = TEXT_MUTED

    def add_card(slide, left, top, width, height, fill_color=BG_CARD, border_color=BORDER_COLOR):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = fill_color
        if border_color:
            card.line.color.rgb = border_color
            card.line.width = Pt(1.5)
        else:
            card.line.fill.background()
        return card

    # ==========================================
    # SLIDE 1: 封面
    # ==========================================
    s1 = prs.slides.add_slide(blank_layout)
    set_slide_background(s1)

    # Decorative banner card
    add_card(s1, Inches(1.5), Inches(1.2), Inches(10.333), Inches(5.1), fill_color=BG_CARD, border_color=GOLD_COLOR)

    tb1 = s1.shapes.add_textbox(Inches(1.8), Inches(1.5), Inches(9.733), Inches(4.5))
    tf1 = tb1.text_frame
    tf1.word_wrap = True

    p0 = tf1.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    p0.text = "★ 國軍基層行政與政戰文宣進階實戰教材 ★"
    p0.font.name = "微軟正黑體"
    p0.font.size = Pt(13)
    p0.font.bold = True
    p0.font.color.rgb = GOLD_COLOR

    p1 = tf1.add_paragraph()
    p1.alignment = PP_ALIGN.CENTER
    p1.text = "生成式 AI 影像生成與\n國軍大型文宣海報實戰攻略"
    p1.font.name = "微軟正黑體"
    p1.font.size = Pt(36)
    p1.font.bold = True
    p1.font.color.rgb = TEXT_WHITE
    p1.space_before = Pt(14)
    p1.space_after = Pt(12)

    p2 = tf1.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.text = "從美工視覺理論、精準提示詞工程、11 大國軍實務案例到 300 DPI 實體大圖輸出全攻略"
    p2.font.name = "微軟正黑體"
    p2.font.size = Pt(14)
    p2.font.color.rgb = TEXT_BODY
    p2.space_after = Pt(20)

    p3 = tf1.add_paragraph()
    p3.alignment = PP_ALIGN.CENTER
    p3.text = "指導單位：國防部政治作戰局 文宣心戰處 ｜ 全民防衛動員署\n適用對象：基層行政與文宣業管官兵、AI 初學者 ｜ 機密等級：公開"
    p3.font.name = "微軟正黑體"
    p3.font.size = Pt(11)
    p3.font.color.rgb = TEXT_MUTED

    # ==========================================
    # SLIDE 2: 痛點與價值
    # ==========================================
    s2 = prs.slides.add_slide(blank_layout)
    set_slide_background(s2)
    add_header(s2, "Chapter 01 ｜ 緒論與現代化思維", "基層文宣痛點 vs. 生成式 AI 賦能價值", 2)

    # Left Card: Pain points
    add_card(s2, Inches(0.8), Inches(1.5), Inches(5.7), Inches(5.1), border_color=ALERT_RED)
    tb2_l = s2.shapes.add_textbox(Inches(1.0), Inches(1.7), Inches(5.3), Inches(4.7))
    tf2_l = tb2_l.text_frame
    tf2_l.word_wrap = True

    p = tf2_l.paragraphs[0]
    p.text = "✕ 傳統基層文宣四大行政困境"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = ALERT_RED
    p.space_after = Pt(14)

    pains = [
        ("缺乏專業美工人力", "基層連營鮮少編配美工專才，公務繁忙難以投入數日精細修圖。"),
        ("公文與素材死板陳舊", "受限於過時剪貼圖庫，宣導品容易流於「俗套呆板、應付差事」。"),
        ("溝通往返耗時費工", "文字企劃抽象，長官與業管單位難以具體想像最終成效。"),
        ("委外廠商成本與涉密風險", "發包外部廣告商費用昂貴，且涉及部隊裝備細節外流隱憂。")
    ]
    for title, desc in pains:
        pt = tf2_l.add_paragraph()
        pt.text = f"• {title}："
        pt.font.name = "微軟正黑體"
        pt.font.size = Pt(12)
        pt.font.bold = True
        pt.font.color.rgb = TEXT_WHITE
        pt.space_before = Pt(6)

        pd = tf2_l.add_paragraph()
        pd.text = f"  {desc}"
        pd.font.name = "微軟正黑體"
        pd.font.size = Pt(11)
        pd.font.color.rgb = TEXT_MUTED

    # Right Card: Value
    add_card(s2, Inches(6.8), Inches(1.5), Inches(5.7), Inches(5.1), border_color=CYAN_COLOR)
    tb2_r = s2.shapes.add_textbox(Inches(7.0), Inches(1.7), Inches(5.3), Inches(4.7))
    tf2_r = tb2_r.text_frame
    tf2_r.word_wrap = True

    p = tf2_r.paragraphs[0]
    p.text = "✔ 生成式 AI 帶來的四大核心飛躍"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = CYAN_COLOR
    p.space_after = Pt(14)

    values = [
        ("視覺發想極速成型", "數分鐘內生成多種構圖、色調與情境的雛形，迅速確認主視覺方向。"),
        ("頂級電影質感提振軍心", "高解析光影與現代戰術美感，迅速點燃官兵榮譽感與全民認同。"),
        ("零美術基礎專注提示詞", "無需掌握複雜 3D 建模，只需掌握精確提示詞架構即可創作。"),
        ("無損超解析度直連印刷", "配合離線 Upscaling 技術放大至 300 DPI，直接輸出全開大文宣。")
    ]
    for title, desc in values:
        pt = tf2_r.add_paragraph()
        pt.text = f"• {title}："
        pt.font.name = "微軟正黑體"
        pt.font.size = Pt(12)
        pt.font.bold = True
        pt.font.color.rgb = TEXT_WHITE
        pt.space_before = Pt(6)

        pd = tf2_r.add_paragraph()
        pd.text = f"  {desc}"
        pd.font.name = "微軟正黑體"
        pd.font.size = Pt(11)
        pd.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDE 3: 保防五大鐵律
    # ==========================================
    s3 = prs.slides.add_slide(blank_layout)
    set_slide_background(s3)
    add_header(s3, "Security & Compliance ｜ 保防與法規紀律", "國軍行政人員應用生成式 AI 之「五大保防鐵律」", 3)

    rules = [
        ("鐵律一：絕對禁止輸入涉密公文", "嚴禁將真實作戰計畫代號、真實受校番號、戰備陣地座標、加密頻率與未公開公文輸入雲端 AI 平台，防範機敏外流。", ALERT_RED),
        ("鐵律二：嚴禁生成涉密裝備內部構造", "我國現役主力裝備（如飛彈導引段、雷達內部電路、潛艦管路），嚴禁嘗試藉由 AI 描繪內部技術；文宣以公開大部外觀為主。", ALERT_RED),
        ("鐵律三：杜絕偽冒混淆真實新聞", "AI 生成圖屬藝術文宣創作，嚴禁在官方發言場合將其偽稱為「實兵操演現場真實照片」，維護國軍新聞紀實之崇高公信力。", ALERT_RED),
        ("鐵律四：離線與封閉環境優先原則", "高畫質放大與排版，優先使用手冊推薦之開源離線工具（如 Upscayl），確保內部公務資料與實體外網實體隔離。", GOLD_COLOR),
        ("鐵律五：文宣品出刊前雙重權限審查", "所有以 AI 輔助製作之大型海報、展版或文宣摺頁，送印公開前均須循政戰作業程序逐級呈報單位政戰主管及權責主官核定。", GOLD_COLOR)
    ]

    card_coords = [
        (Inches(0.8), Inches(1.5), Inches(3.7), Inches(2.5)),
        (Inches(4.8), Inches(1.5), Inches(3.7), Inches(2.5)),
        (Inches(8.8), Inches(1.5), Inches(3.7), Inches(2.5)),
        (Inches(0.8), Inches(4.2), Inches(5.7), Inches(2.4)),
        (Inches(6.8), Inches(4.2), Inches(5.7), Inches(2.4))
    ]

    for i, (title, desc, color) in enumerate(rules):
        left, top, w, h = card_coords[i]
        add_card(s3, left, top, w, h, border_color=color)
        tb = s3.shapes.add_textbox(left + Inches(0.2), top + Inches(0.2), w - Inches(0.4), h - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = f"🛡️ {title}"
        p1.font.name = "微軟正黑體"
        p1.font.size = Pt(13)
        p1.font.bold = True
        p1.font.color.rgb = color
        p1.space_after = Pt(8)

        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = "微軟正黑體"
        p2.font.size = Pt(11)
        p2.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDE 4: SOP 流程
    # ==========================================
    s4 = prs.slides.add_slide(blank_layout)
    set_slide_background(s4)
    add_header(s4, "Workflow & SOP ｜ 標準作業程序", "國軍 AI 文宣大海報標準製作流程 (SOP)", 4)

    sop_steps = [
        ("STEP 01", "企劃與法規審查", "確認受眾與宣傳目的\n比對涉密管制清單\n確定直式或橫幅規格", CYAN_COLOR),
        ("STEP 02", "提示詞工程建構", "確立構圖與光影理論\n套入五大支柱語法\n加入預留留白詞組", GOLD_COLOR),
        ("STEP 03", "AI 生圖與局部重繪", "Midjourney 生成四格\nInpainting 修復手指\n鎖定 Seed 種子微調", CYAN_COLOR),
        ("STEP 04", "超解析度無損放大", "開源離線工具 Upscayl\n4X~8X 神經網絡放大\n精準達到 300 DPI", GOLD_COLOR),
        ("STEP 05", "排版校色與審查", "套印軍徽與大標題\nRGB 轉 CMYK 校色\n五道安全檢查簽核", ALERT_RED)
    ]

    for i, (step_tag, step_title, step_desc, col) in enumerate(sop_steps):
        left = Inches(0.8 + i * 2.4)
        add_card(s4, left, Inches(1.6), Inches(2.2), Inches(4.9), border_color=col)
        tb = s4.shapes.add_textbox(left + Inches(0.15), Inches(1.8), Inches(1.9), Inches(4.5))
        tf = tb.text_frame
        tf.word_wrap = True

        p_tag = tf.paragraphs[0]
        p_tag.text = step_tag
        p_tag.font.name = "Consolas"
        p_tag.font.size = Pt(12)
        p_tag.font.bold = True
        p_tag.font.color.rgb = col

        p_title = tf.add_paragraph()
        p_title.text = step_title
        p_title.font.name = "微軟正黑體"
        p_title.font.size = Pt(14)
        p_title.font.bold = True
        p_title.font.color.rgb = TEXT_WHITE
        p_title.space_before = Pt(4)
        p_title.space_after = Pt(12)

        p_desc = tf.add_paragraph()
        p_desc.text = step_desc
        p_desc.font.name = "微軟正黑體"
        p_desc.font.size = Pt(11)
        p_desc.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDE 5: 構圖理論
    # ==========================================
    s5 = prs.slides.add_slide(blank_layout)
    set_slide_background(s5)
    add_header(s5, "Aesthetics 01 ｜ 美工構圖理論", "三大視覺構圖法則在軍事文宣中的應用", 5)

    comps = [
        ("三分法則構圖 (Rule of Thirds)", "將主角置於九宮格四個黃金交會點上，賦予畫面自然呼吸感與視覺流動，避免死板呆立。", "關鍵字：rule of thirds composition, placed at right third", CYAN_COLOR),
        ("中央對稱與紀念碑式平衡 (Symmetry)", "用於九三軍人節向烈士致敬、大型表揚勳章主視覺，傳達無可撼動的神聖莊嚴與鐵血紀律。", "關鍵字：perfect symmetry, monumental balance", GOLD_COLOR),
        ("對角線與動態引導線 (Leading Lines)", "利用戰車履帶車轍、戰機穿雲航跡牽引觀眾視線直達核心主體，營造兵貴神速的動態張力。", "關鍵字：dynamic diagonal lines, leading lines to hero", CYAN_COLOR)
    ]

    for i, (title, desc, kw, col) in enumerate(comps):
        left = Inches(0.8 + i * 4.0)
        add_card(s5, left, Inches(1.6), Inches(3.7), Inches(4.9), border_color=col)
        tb = s5.shapes.add_textbox(left + Inches(0.2), Inches(1.8), Inches(3.3), Inches(4.5))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = title
        p1.font.name = "微軟正黑體"
        p1.font.size = Pt(14)
        p1.font.bold = True
        p1.font.color.rgb = col
        p1.space_after = Pt(12)

        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = "微軟正黑體"
        p2.font.size = Pt(11.5)
        p2.font.color.rgb = TEXT_BODY
        p2.space_after = Pt(16)

        p3 = tf.add_paragraph()
        p3.text = f"【提示詞模組】\n{kw}"
        p3.font.name = "Consolas"
        p3.font.size = Pt(10.5)
        p3.font.color.rgb = GOLD_COLOR

    # ==========================================
    # SLIDE 6: 預留留白
    # ==========================================
    s6 = prs.slides.add_slide(blank_layout)
    set_slide_background(s6)
    add_header(s6, "Aesthetics 02 ｜ 海報生命線", "預留留白 (Negative Space / Copy Space) 核心觀念", 6)

    add_card(s6, Inches(0.8), Inches(1.6), Inches(5.7), Inches(4.9), border_color=ALERT_RED)
    tb6_l = s6.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.3), Inches(4.5))
    tf6_l = tb6_l.text_frame
    tf6_l.word_wrap = True

    p = tf6_l.paragraphs[0]
    p.text = "✕ 初學者常犯的致命錯誤：背景雜亂"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = ALERT_RED
    p.space_after = Pt(12)

    p_desc = tf6_l.add_paragraph()
    p_desc.text = "若只在提示詞輸入「勇猛震撼海報」，AI 會在畫面上方填滿火光、繁雜山脈、飛鳥與碎雲。\n\n後製打上白色大標題時，文字會完全與背景雜訊混雜，完全無法閱讀，海報徹底失去宣傳功能！\n\n結果：文字被吞沒，不得不花費數小時手動去背或加厚黑底框，嚴重破壞美感。"
    p_desc.font.name = "微軟正黑體"
    p_desc.font.size = Pt(12)
    p_desc.font.color.rgb = TEXT_BODY

    add_card(s6, Inches(6.8), Inches(1.6), Inches(5.7), Inches(4.9), border_color=CYAN_COLOR)
    tb6_r = s6.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.5))
    tf6_r = tb6_r.text_frame
    tf6_r.word_wrap = True

    p = tf6_r.paragraphs[0]
    p.text = "✔ 專業美編提示詞習慣：預留文字安全區"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = CYAN_COLOR
    p.space_after = Pt(12)

    p_desc2 = tf6_r.add_paragraph()
    p_desc2.text = "在提示詞中主動約束 AI，要求在畫面上方或側邊保留 25%~35% 的純淨天空漸層或暗調背景，為後續套印招募標題與電話提供天然純淨的版面空間。\n\n【推薦必加語句】：\ngenerous clean negative copy space at top for typography overlay, minimalist twilight sky"
    p_desc2.font.name = "微軟正黑體"
    p_desc2.font.size = Pt(12)
    p_desc2.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDE 7: 光影理論
    # ==========================================
    s7 = prs.slides.add_slide(blank_layout)
    set_slide_background(s7)
    add_header(s7, "Aesthetics 03 ｜ 光影理論", "光影賦予鋼鐵軍魂：四大光學修飾策略", 7)

    lights = [
        ("邊緣光 / 輪廓光", "Rim Light", "強光源從後側照射，在鋼盔與迷彩肩膀勾勒金黃銳利邊緣，將戰士從深色戰場分離。", "dramatic golden rim lighting", GOLD_COLOR),
        ("體積光 / 耶穌光", "Volumetric Rays", "晨光穿透演習戰場煙塵或救災晨霧，形成清晰可見的聖潔光束，營造正義與崇高使命。", "volumetric sun rays piercing smoke", CYAN_COLOR),
        ("戲劇性明暗對比", "Chiaroscuro", "大面積深黑陰影與雷達儀表微光強烈對比，專用於夜間警戒、坑道與資安作戰題材。", "dramatic chiaroscuro, high contrast", GOLD_COLOR),
        ("金黃時刻與藍調", "Golden & Blue Hour", "日出日落前後 30 分鐘天然光學。金黃暖光代表保衛鄉里；深邃冷藍代表無間斷夜巡戰備。", "warm golden hour sunlight, blue hour", CYAN_COLOR)
    ]

    for i, (title, sub, desc, kw, col) in enumerate(lights):
        left = Inches(0.8 + i * 2.95)
        add_card(s7, left, Inches(1.6), Inches(2.8), Inches(4.9), border_color=col)
        tb = s7.shapes.add_textbox(left + Inches(0.15), Inches(1.8), Inches(2.5), Inches(4.5))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = title
        p1.font.name = "微軟正黑體"
        p1.font.size = Pt(13)
        p1.font.bold = True
        p1.font.color.rgb = col

        p_sub = tf.add_paragraph()
        p_sub.text = sub
        p_sub.font.name = "Consolas"
        p_sub.font.size = Pt(10)
        p_sub.font.color.rgb = TEXT_MUTED
        p_sub.space_after = Pt(10)

        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = "微軟正黑體"
        p2.font.size = Pt(11)
        p2.font.color.rgb = TEXT_BODY
        p2.space_after = Pt(14)

        p3 = tf.add_paragraph()
        p3.text = f"【提示詞】\n{kw}"
        p3.font.name = "Consolas"
        p3.font.size = Pt(10)
        p3.font.color.rgb = CYAN_COLOR

    # ==========================================
    # SLIDE 8: 色彩學與字體
    # ==========================================
    s8 = prs.slides.add_slide(blank_layout)
    set_slide_background(s8)
    add_header(s8, "Aesthetics 04 ｜ 色彩學與字體層級", "三軍標準色碼心理學與三大視覺字體層級", 8)

    # Left: Colors
    add_card(s8, Inches(0.8), Inches(1.6), Inches(5.7), Inches(4.9), border_color=CYAN_COLOR)
    tb8_l = s8.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.3), Inches(4.5))
    tf8_l = tb8_l.text_frame
    tf8_l.word_wrap = True

    p = tf8_l.paragraphs[0]
    p.text = "🎨 三軍標準色系與心理情緒"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = CYAN_COLOR
    p.space_after = Pt(12)

    colors_data = [
        ("陸軍 ROCA：大地叢林綠、戰術泥灰", "堅韌不拔、厚重守土保鄉的強大力量。"),
        ("海軍 ROCN：深海海軍藍、浪花純白", "深邃浩瀚、克服巨浪、迎風破浪的果敢意志。"),
        ("空軍 ROCAF：高空天青藍、鈦金屬銀", "精準迅捷、超越極限、捍衛高空的非凡魄力。"),
        ("保防安全：科技曜石黑、警示緋紅", "鐵壁防禦、滴水不漏、肅諜防滲透之高度警戒。")
    ]
    for c_title, c_desc in colors_data:
        pt = tf8_l.add_paragraph()
        pt.text = f"• {c_title}"
        pt.font.name = "微軟正黑體"
        pt.font.size = Pt(11.5)
        pt.font.bold = True
        pt.font.color.rgb = TEXT_WHITE
        pt.space_before = Pt(4)

        pd = tf8_l.add_paragraph()
        pd.text = f"  {c_desc}"
        pd.font.name = "微軟正黑體"
        pd.font.size = Pt(10.5)
        pd.font.color.rgb = TEXT_MUTED

    # Right: Typography Hierarchy
    add_card(s8, Inches(6.8), Inches(1.6), Inches(5.7), Inches(4.9), border_color=GOLD_COLOR)
    tb8_r = s8.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.5))
    tf8_r = tb8_r.text_frame
    tf8_r.word_wrap = True

    p = tf8_r.paragraphs[0]
    p.text = "🔤 大海報三大視覺文字層級"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = GOLD_COLOR
    p.space_after = Pt(12)

    typos_data = [
        ("第一層級：Hero 大標題 (視覺焦點)", "字級最大、筆畫厚重。選用蒙納剛黑、思源黑體 Heavy 或魏碑體（如「堅若磐石」）。4~8 字最佳。"),
        ("第二層級：副標題與活動宣傳語", "字級為主標題 40%~50%，負責解釋主題（如「115年國軍志願役專業預備軍官招募」）。"),
        ("第三層級：行動呼籲與聯絡資訊", "報名專線、QR Code、公務資訊。最重易讀性，印刷時務必手動設定為「單色黑 (K:100%)」防重影！")
    ]
    for t_title, t_desc in typos_data:
        pt = tf8_r.add_paragraph()
        pt.text = f"• {t_title}"
        pt.font.name = "微軟正黑體"
        pt.font.size = Pt(11.5)
        pt.font.bold = True
        pt.font.color.rgb = TEXT_WHITE
        pt.space_before = Pt(6)

        pd = tf8_r.add_paragraph()
        pd.text = f"  {t_desc}"
        pd.font.name = "微軟正黑體"
        pd.font.size = Pt(10.5)
        pd.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDE 9: 提示詞五大支柱公式
    # ==========================================
    s9 = prs.slides.add_slide(blank_layout)
    set_slide_background(s9)
    add_header(s9, "Prompt Engineering ｜ 提示詞工程", "軍事文宣提示詞五大支柱公式與負面詞庫", 9)

    pillars = [
        ("支柱 01", "主體對象", "明確定義兵種、數位迷彩、戰術鋼盔與英勇動作。", "Taiwanese soldier, digital camo", CYAN_COLOR),
        ("支柱 02", "環境場域", "定義台灣灘岸、中央山脈雲霧或太平洋大洋風浪。", "coastal defense, Pacific waves", GOLD_COLOR),
        ("支柱 03", "光影色彩", "設定金黃輪廓光、戰場體積煙塵或高對比冷暖調。", "dramatic golden rim light", CYAN_COLOR),
        ("支柱 04", "風格留白", "指定仰視角度、真實紀實，強制頂部預留留白。", "low-angle hero, copy space at top", GOLD_COLOR),
        ("支柱 05", "相機參數", "設定哈蘇鏡頭、8k 高畫質、直式海報畫幅比例。", "Hasselblad 8k --ar 2:3 --v 6.1", CYAN_COLOR)
    ]

    for i, (p_tag, p_title, p_desc, p_kw, col) in enumerate(pillars):
        left = Inches(0.8 + i * 2.4)
        add_card(s9, left, Inches(1.6), Inches(2.2), Inches(3.4), border_color=col)
        tb = s9.shapes.add_textbox(left + Inches(0.15), Inches(1.75), Inches(1.9), Inches(3.1))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = p_tag
        p1.font.name = "Consolas"
        p1.font.size = Pt(11)
        p1.font.bold = True
        p1.font.color.rgb = col

        p2 = tf.add_paragraph()
        p2.text = p_title
        p2.font.name = "微軟正黑體"
        p2.font.size = Pt(13)
        p2.font.bold = True
        p2.font.color.rgb = TEXT_WHITE
        p2.space_before = Pt(3)
        p2.space_after = Pt(6)

        p3 = tf.add_paragraph()
        p3.text = p_desc
        p3.font.name = "微軟正黑體"
        p3.font.size = Pt(10)
        p3.font.color.rgb = TEXT_BODY
        p3.space_after = Pt(8)

        p4 = tf.add_paragraph()
        p4.text = p_kw
        p4.font.name = "Consolas"
        p4.font.size = Pt(9.5)
        p4.font.color.rgb = col

    # Bottom card: Universal Negative Prompts
    add_card(s9, Inches(0.8), Inches(5.2), Inches(11.733), Inches(1.4), border_color=ALERT_RED)
    tb_neg = s9.shapes.add_textbox(Inches(1.0), Inches(5.3), Inches(11.333), Inches(1.2))
    tf_neg = tb_neg.text_frame
    tf_neg.word_wrap = True

    p = tf_neg.paragraphs[0]
    p.text = "🛡️ 萬用負面過濾提示詞 (Universal Negative Prompts) —— 徹底杜絕六指與變形槍械："
    p.font.name = "微軟正黑體"
    p.font.size = Pt(11.5)
    p.font.bold = True
    p.font.color.rgb = ALERT_RED
    p.space_after = Pt(4)

    p_neg_text = tf_neg.add_paragraph()
    p_neg_text.text = "deformed hands, extra fingers, missing fingers, malformed limbs, distorted face, mutated anatomy, bad proportions, distorted firearms, extra gun barrels, plastic skin, blurry, watermark, low resolution, poorly drawn face, anime, illustration, oversaturated"
    p_neg_text.font.name = "Consolas"
    p_neg_text.font.size = Pt(10.5)
    p_neg_text.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDES 10 ~ 20: 11 大軍事案例情境
    # ==========================================
    cases_data = [
        (
            10, "Case Study 01 ｜ 招募行政業務", "國軍志願役專業人才招募形象海報（三軍聯合）",
            "fig_case1_recruitment.png",
            "【業務情境與美學重點】\n年度招募主視覺。低角度仰視英雄視角 (Low-angle)，晨曦金黃輪廓光勾勒三軍堅毅臉龐與鋼盔線條，頂部預留 30% 天空留白套印招募大標與免付費專線 0800。",
            "Cinematic heroic recruitment poster for Republic of China Taiwan Armed Forces. Three diverse elite Taiwanese soldiers standing shoulder to shoulder: Army special forces operator in modern digital green camouflage, Navy officer in white uniform, Air Force pilot holding flight helmet. Gaze determinedly toward rising sun horizon. Low-angle hero perspective, sharp focus, warm golden hour rim lighting. Minimalist gradient sky at top one-third reserved for typography. Photorealistic, Hasselblad H6D-100c, 8k --ar 2:3 --v 6.1",
            "--ar 2:3 (標準直式海報規格)", "全開海報 (B1: 728 × 1030 mm) 300 DPI 印刷標準"
        ),
        (
            11, "Case Study 02 ｜ 作戰演訓紀實", "漢光演習實兵操演紀實風動員海報（雲豹八輪甲車）",
            "fig_case2_hankuaug.png",
            "【業務情境與美學重點】\n灘岸反擊動態紀實。對角線構圖引導視線，八輪甲車疾馳揚起厚重泥沙粒子；晨光體積光穿透硝煙，營造國家地理戰地紀實質感，展現「堅若磐石」鋼鐵防禦決心。",
            "Action-packed military documentary poster of Taiwanese mechanized infantry exercise. Modern Taiwanese 8x8 wheeled armored infantry fighting vehicle with 30mm autocannon maneuvering aggressively through rugged sandy terrain along coastal defense position. Thick dust and sand particles kicking up dynamically. Volumetric sunbeams cutting through smoke. Dynamic diagonal composition. Matte camouflage paint, mud splatters. Deep solemn tones. Upper sky provides copy space. Sony A1, 8k --ar 3:4 --v 6.1",
            "--ar 3:4 (直式動員大圖比例)", "戶外抗候大圖輸出帆布 (120 × 160 cm)"
        ),
        (
            12, "Case Study 03 ｜ 海疆守護遠航", "海軍艦隊遠航巡弋與捍衛海疆主題海報（乘風破浪）",
            "fig_case3_navy.png",
            "【業務情境與美學重點】\n海軍戰備巡弋與主權護衛。海平面壓在畫面下三分之一，艦艏劈開白色巨浪激起水霧，深海冷藍與白沫形成強烈色彩反差，右上留白天空放置海軍軍徽與大標題。",
            "Breathtaking wide-angle military poster honoring Republic of China Navy. Modern stealth guided-missile frigate cutting fiercely through massive turbulent deep blue ocean waves in open Pacific. Sharp bow cleaves through towering swells, dramatic spray and mist glistening. Stormy yet majestic maritime sky, silver-lined clouds. Phased array radar panels. High contrast between deep abyssal ultramarine sea and dazzling white wave crests. Horizon line at lower third. Cinematic, 8k --ar 2:3 --v 6.1",
            "--ar 2:3 (海軍基地展版)", "軍港官廳迎賓大廳海報 (全開 B1) 蒙納剛黑體"
        ),
        (
            13, "Case Study 04 ｜ 空防主權威懾", "空軍戰機穿雲破霧捍衛領空精神海報（音爆蒸氣環）",
            "fig_case4_airforce.png",
            "【業務情境與美學重點】\n八一四空軍節與聯隊成軍特刊。45 度仰角穿音速拉升，後燃器橘紅尾焰與冰藍高空形成極致冷暖互補，機身凝結之白色音爆蒸氣錐帶來無可匹敵的速度震撼。",
            "Dynamic aviation art poster celebrating ROC Air Force. Modern supersonic multirole fighter jet roaring upwards at dramatic 45-degree angle, piercing through atmospheric clouds into clear high-altitude skies. Aircraft executing high-G transonic pull, iconic white aerodynamic condensation vapor cone around fuselage. Dual afterburners blazing with orange-blue thermal exhaust rings. Gleaming metallic gray airframe. Upper-left quadrant has clean smooth sky for Air Force badge. 8k --ar 2:3 --v 6.1",
            "--ar 2:3 (垂直燈箱規格)", "聯隊隊史館與大門垂直燈箱背板"
        ),
        (
            14, "Case Study 05 ｜ 愛民救災紀實", "國軍軍民一心、防救災愛民紀實海報（工兵馳援）",
            "fig_case5_disaster_relief.png",
            "【業務情境與美學重點】\n風災後工兵深入鄉里清淤扶老。採用溫暖大地色與晨光暖調，特寫官兵沾滿泥濘卻充滿關懷的雙手攙扶受災長者，淺景深虛化後方工程車，傳達軍愛民深厚情感。",
            "Heartwarming documentary style humanitarian poster for Armed Forces disaster relief operations. Compassionate Taiwanese Army combat engineer soldier wearing rolled-up digital camouflage uniform, muddy boots, gently assisting elderly rural grandmother walking safely across cleared village road after storm. Mud splatters showing hard work, warm reassuring smile. In blurred background, Army engineering vehicles clearing debris. Golden morning sunlight. Leica SL2, 50mm f/1.4 --ar 3:4 --v 6.1",
            "--ar 3:4 (愛民成果展板)", "鄉鎮公所宣傳欄與營區愛民成果展板 (A1 直式)"
        ),
        (
            15, "Case Study 06 ｜ 榮譽慶典主視覺", "九三軍人節官兵楷模榮譽表揚主視覺（大禮服勳章）",
            "fig_case6_armed_forces_day.png",
            "【業務情境與美學重點】\n國軍楷模慶祝大會會場主視覺。嚴謹中央垂直軸心對稱，特寫大禮服胸前佩掛之金質勳獎章，微距聚焦金屬雕花反光；暗紅與海軍藍漸層背景，散發崇高尊嚴。",
            "Prestigious and solemn keynote visual poster celebrating ROC Armed Forces Day (September 3rd). Stately close-up of distinguished Taiwanese military officer standing at rigorous attention in pristine dark navy formal dress uniform. On chest, prestigious military medals and gold braided aiguillette meticulously pinned, catching brilliant spotlight gleam. Flawless symmetry. Rich backdrop of ceremonial crimson into royal navy blue. Hasselblad 120mm macro, 8k --ar 2:3 --v 6.1",
            "--ar 2:3 (慶典大會背板)", "國軍文藝中心簽到主看板 (寬 3m × 高 4.5m)"
        ),
        (
            16, "Case Study 07 ｜ 保防資安警戒", "國軍保防安全宣導與防諜肅諜海報（數位資訊盾牌）",
            "fig_case7_security.png",
            "【業務情境與美學重點】\n保防教育月走廊常態宣傳。新黑白科技冷調 (Cyber-Noir)，曜石黑底色對比鈷藍數位護盾，警示紅與高警戒黃撞色突刺，將抽象保防化為「鐵壁防禦」視覺符號。",
            "Striking high-contrast modern counter-espionage and cybersecurity awareness poster for Armed Forces. Conceptual composition: formidable glowing crystalline digital energy shield engraved with geometric national crest, creating impenetrable barrier against crimson data corruption streams. In dark background, resolute silhouette of vigilant soldier standing guard before advanced radar network. Cyber-noir aesthetic: deep obsidian blacks, slate grays, cold cobalt cyan. Octane 3D render, 8k --ar 2:3 --v 6.1",
            "--ar 2:3 (保防走廊專刊)", "衛哨所與通資電中心走廊 (附檢舉專線 0800)"
        ),
        (
            17, "Case Study 08 ｜ 全民後備動員", "後備軍人教育召集精實訓練海報（就地動員保家邦）",
            "fig_case8_reservist.png",
            "【業務情境與美學重點】\n新制 14 天教召動員紀實。特寫成熟堅毅的後備戰士臉龐滾落之真實汗珠與迷彩汗斑，眼神透過準星凝視前方，背景為農村田野防禦陣地，凸顯保鄉保土決心。",
            "Authentic gritty documentary military poster honoring Taiwanese army reservist mobilization training. Intense macro portrait of mature, determined Taiwanese reservist soldier in modern digital camouflage gear and tactical vest, participating in tactical drills. Real beads of sweat rolling down weathered cheek, dirt smudges on jawline showing honest dedication, focused gaze. In background, squad mates advancing across rural farmland defense perimeter. Canon EOS R5, RF 85mm f/1.2L, 8k --ar 3:4 --v 6.1",
            "--ar 3:4 (後備指揮部海報)", "地區後備指揮部與教召報到處全開海報"
        ),
        (
            18, "Case Study 09 ｜ 官兵身心守護", "國軍心理衛生心輔關懷宣導海報（溫馨手繪心連心）",
            "fig_case9_mental_health.png",
            "【業務情境與美學重點】\n營區防自我傷害與心輔推廣。顛覆冷硬武器，改採溫暖水彩插畫風 (Watercolor)，以迷彩雙手捧護綠色嫩芽，粉綠與溫暖米黃配色，散發療癒與傾聽同行的關懷力量。",
            "Gentle, uplifting, soothing mental health awareness poster designed for military community. Warm artistic watercolor illustration depicting soldier's hands wearing soft camo cuffs, gently cupping and nurturing tender green sprouting seedling of hope. Soft golden morning sun rays filtering through peaceful clouds. Tranquil rolling green hills and gentle flying dove. Calming pastel color palette: soft sage green, warm cream yellow, serene sky blue. Therapeutic, comforting mood --ar 3:4 --v 6.1",
            "--ar 3:4 (營區中山室張貼)", "連級中山室與心輔預約室走廊 (附專線 1985)"
        ),
        (
            19, "Case Study 10 ｜ 全民同樂嘉年華", "全民國防教育「營區開放日」嘉年華海報（彩煙衝場）",
            "fig_case10_open_day.png",
            "【業務情境與美學重點】\n年度知性之旅大盛會。高飽和嘉年華構圖，雷虎小組藍白紅三色彩煙橫貫天際形成優美弧線框，孩童揮舞國旗笑臉，營造全民同樂與軍民一家親的歡樂節慶感。",
            "Vibrant, joyful, festive grand poster for National Defense Education Open Camp Day carnival. High in dazzling sunny blue sky, aerobatic demonstration team performs precision flyover, trailing spectacular vivid red, white, blue colored smoke trails curving gracefully across horizon. On airfield tarmac, excited Taiwanese children and happy families holding small national flags wave toward sky. Static displays of helicopters and tanks. Bright daylight, grand panoramic view, 8k --ar 2:3 --v 6.1",
            "--ar 2:3 (大眾交通看板)", "高鐵/捷運燈箱、公車車體廣告與活動導覽摺頁"
        ),
        (
            20, "Case Study 11 ｜ 國防科技自主", "國防自主科技研發與軍事特展海報（先進無人機）",
            "fig_case11_defense_tech.png",
            "【業務情境與美學重點】\n中科院與國防自主研發成果大展。極致未來感，流線型匿蹤無人機滑翔於深夜星空，周圍環繞全息三維雷達脈衝波紋與數據鏈網格，彰顯「科技強軍」戰略視野。",
            "Futuristic high-tech keynote exhibition poster showcasing indigenous defense technology and defense autonomy. Sleek stealthy unmanned combat aerial vehicle (UCAV) soaring gracefully through deep midnight blue cybernetic sky. Drone surrounded by glowing holographic tactical telemetry interfaces, 3D radar wireframes, and luminous digital data link nodes connecting defense networks. Clean aerodynamic carbon-fiber body. Imposing minimalist aesthetic, 8k --ar 2:3 --v 6.1",
            "--ar 2:3 (科技展覽背板)", "世貿航太軍事展覽入口巨型迎賓看板與論壇背板"
        )
    ]

    for c in cases_data:
        s_num, s_cat, s_title, img_fname, s_desc, s_pos, s_param, s_print = c
        s_case = prs.slides.add_slide(blank_layout)
        set_slide_background(s_case)
        add_header(s_case, s_cat, s_title, s_num)

        # Left Column: Poster Image Card
        add_card(s_case, Inches(0.8), Inches(1.5), Inches(3.8), Inches(5.2), border_color=BORDER_COLOR)
        img_path = os.path.join(ASSETS_DIR, img_fname)
        if os.path.exists(img_path):
            s_case.shapes.add_picture(img_path, Inches(0.95), Inches(1.6), width=Inches(3.5))

        # Right Column Card 1: Context & Aesthetics
        add_card(s_case, Inches(4.8), Inches(1.5), Inches(7.733), Inches(1.4), border_color=CYAN_COLOR)
        tb_r1 = s_case.shapes.add_textbox(Inches(5.0), Inches(1.55), Inches(7.333), Inches(1.3))
        tf_r1 = tb_r1.text_frame
        tf_r1.word_wrap = True
        p = tf_r1.paragraphs[0]
        p.text = s_desc
        p.font.name = "微軟正黑體"
        p.font.size = Pt(11)
        p.font.color.rgb = TEXT_BODY

        # Right Column Card 2: Positive Prompt
        add_card(s_case, Inches(4.8), Inches(3.05), Inches(7.733), Inches(2.6), border_color=GOLD_COLOR)
        tb_r2 = s_case.shapes.add_textbox(Inches(5.0), Inches(3.15), Inches(7.333), Inches(2.4))
        tf_r2 = tb_r2.text_frame
        tf_r2.word_wrap = True
        p_lbl = tf_r2.paragraphs[0]
        p_lbl.text = "◆ 正向提示詞 (Positive Prompt 英文構建)："
        p_lbl.font.name = "微軟正黑體"
        p_lbl.font.size = Pt(11)
        p_lbl.font.bold = True
        p_lbl.font.color.rgb = GOLD_COLOR
        p_lbl.space_after = Pt(4)

        p_txt = tf_r2.add_paragraph()
        p_txt.text = s_pos
        p_txt.font.name = "Consolas"
        p_txt.font.size = Pt(9.5)
        p_txt.font.color.rgb = CYAN_COLOR

        # Right Column Card 3: Specs
        add_card(s_case, Inches(4.8), Inches(5.8), Inches(7.733), Inches(0.9), border_color=BORDER_COLOR)
        tb_r3 = s_case.shapes.add_textbox(Inches(5.0), Inches(5.85), Inches(7.333), Inches(0.8))
        tf_r3 = tb_r3.text_frame
        tf_r3.word_wrap = True
        p_spec = tf_r3.paragraphs[0]
        p_spec.text = f"畫幅參數：{s_param}   ｜   印刷規格：{s_print}"
        p_spec.font.name = "微軟正黑體"
        p_spec.font.size = Pt(10.5)
        p_spec.font.color.rgb = TEXT_WHITE

    # ==========================================
    # SLIDE 21: 電腦操作與局部重繪
    # ==========================================
    s21 = prs.slides.add_slide(blank_layout)
    set_slide_background(s21)
    add_header(s21, "Computer Operations 01 ｜ 電腦實機操作", "生圖操作流程與局部重繪 (Inpainting) 瑕疵修復", 21)

    steps_ops = [
        ("步驟一：指令呼叫與輸入", "在 Midjourney 對話框鍵入 `/imagine`，貼入五大支柱提示詞，確認已加上直式海報參數 `--ar 2:3` 或 `--ar 3:4` 後發送。", "語法：/imagine prompt: [英文字串] --ar 2:3", CYAN_COLOR),
        ("步驟二：四格預覽矩陣選拔", "約 45 秒後生成 4 格候選圖。滿意某張但需微調時點擊 `V1~V4`；完全符合預期直接點擊 `U1~U4` 提取高畫質原圖。", "U = Upscale (提取原圖) ｜ V = Variation (微變異)", GOLD_COLOR),
        ("步驟三：Inpainting 局部修復", "點擊 `Vary (Region)`，用筆刷塗抹出問題的手指或雙槍管，清空原提示詞，單獨輸入手部解剖詞即可瞬間修復！", "提示詞：natural hand, 5 fingers, gripping rifle", ALERT_RED)
    ]

    for i, (title, desc, kw, col) in enumerate(steps_ops):
        left = Inches(0.8 + i * 4.0)
        add_card(s21, left, Inches(1.6), Inches(3.7), Inches(4.9), border_color=col)
        tb = s21.shapes.add_textbox(left + Inches(0.2), Inches(1.8), Inches(3.3), Inches(4.5))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = title
        p1.font.name = "微軟正黑體"
        p1.font.size = Pt(14)
        p1.font.bold = True
        p1.font.color.rgb = col
        p1.space_after = Pt(12)

        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = "微軟正黑體"
        p2.font.size = Pt(11.5)
        p2.font.color.rgb = TEXT_BODY
        p2.space_after = Pt(16)

        p3 = tf.add_paragraph()
        p3.text = f"【操作要訣】\n{kw}"
        p3.font.name = "Consolas"
        p3.font.size = Pt(10)
        p3.font.color.rgb = col

    # ==========================================
    # SLIDE 22: 超解析度無損放大 300 DPI
    # ==========================================
    s22 = prs.slides.add_slide(blank_layout)
    set_slide_background(s22)
    add_header(s22, "Computer Operations 02 ｜ 印刷解析度管理", "AI 圖片超解析度無損放大（從 72 跳躍至 300 DPI）", 22)

    add_card(s22, Inches(0.8), Inches(1.6), Inches(5.7), Inches(4.9), border_color=ALERT_RED)
    tb22_l = s22.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.3), Inches(4.5))
    tf22_l = tb22_l.text_frame
    tf22_l.word_wrap = True

    p = tf22_l.paragraphs[0]
    p.text = "📊 實體印刷解析度生死線"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = ALERT_RED
    p.space_after = Pt(12)

    p_d1 = tf22_l.add_paragraph()
    p_d1.text = "❌ 原生 AI 生成圖 (1024 × 1536 像素)\n若直接拉大印製全開 (B1) 海報，實體解析度僅剩 35 DPI。人物面孔模糊成團，迷彩顆粒布滿馬賽克鋸齒！\n\n✔ 經 Upscayl / ESRGAN 放大後 (8192 × 12288 像素)\n神經網絡補插值放大 8 倍，突破 1 億畫素，實體精準達到 300 DPI 頂級印刷標準，纖毫畢現！"
    p_d1.font.name = "微軟正黑體"
    p_d1.font.size = Pt(11.5)
    p_d1.font.color.rgb = TEXT_BODY

    add_card(s22, Inches(6.8), Inches(1.6), Inches(5.7), Inches(4.9), border_color=SAFE_GREEN)
    tb22_r = s22.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(4.5))
    tf22_r = tb22_r.text_frame
    tf22_r.word_wrap = True

    p = tf22_r.paragraphs[0]
    p.text = "🛡️ 推薦離線開源神器：Upscayl"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = SAFE_GREEN
    p.space_after = Pt(12)

    p_d2 = tf22_r.add_paragraph()
    p_d2.text = "• 完全斷網離線運行：符合國軍資安規範，機敏營區內部電腦亦可安心運行。\n\n• 開源免費無版權爭議：支援 Windows/Mac，操作直覺只需拖入圖檔。\n\n• 推薦核心模型：選擇「Digital Art」或「General Photo (Fast)」，放大倍率勾選 4X 或 8X (Double Upscale)。\n\n【全開 B1 印刷需求】：8598 × 12165 像素 (達到 300 DPI)"
    p_d2.font.name = "微軟正黑體"
    p_d2.font.size = Pt(11.5)
    p_d2.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDE 23: 後期排版與 CMYK 色彩
    # ==========================================
    s23 = prs.slides.add_slide(blank_layout)
    set_slide_background(s23)
    add_header(s23, "Computer Operations 03 ｜ 排版與印刷校色", "海報後期排版合成與 RGB 轉 CMYK 校色指引", 23)

    steps_prepress = [
        ("工序一：建立 3mm 出血邊", "新建海報畫布時，四邊必須各加 3mm 出血（例如 A1 尺寸 594×841mm，畫布設為 600×847mm），防止印刷廠裁刀裁切時偏差露白。", "規格：300 DPI, 含四邊 3mm 出血邊", GOLD_COLOR),
        ("工序二：向量軍徽與文字樣式", "在 Photopea 或 Photoshop 頂端留白處套入大標題，加入 5px 柔和陰影與 1px 描邊脫離背景；植入官方透明軍徽向量檔。", "技巧：文字加入 Drop Shadow 避免背景干擾", CYAN_COLOR),
        ("工序三：文字強制單色黑 (K100)", "印刷色彩切換為 Japan Color 2001 Coated。小字電話號碼務必設為單色黑（C:0, M:0, Y:0, K:100），杜絕四色黑套印模糊重影！", "鐵律：C:0, M:0, Y:0, K:100 (絕不用四色黑)", ALERT_RED)
    ]

    for i, (title, desc, kw, col) in enumerate(steps_prepress):
        left = Inches(0.8 + i * 4.0)
        add_card(s23, left, Inches(1.6), Inches(3.7), Inches(4.9), border_color=col)
        tb = s23.shapes.add_textbox(left + Inches(0.2), Inches(1.8), Inches(3.3), Inches(4.5))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = title
        p1.font.name = "微軟正黑體"
        p1.font.size = Pt(14)
        p1.font.bold = True
        p1.font.color.rgb = col
        p1.space_after = Pt(12)

        p2 = tf.add_paragraph()
        p2.text = desc
        p2.font.name = "微軟正黑體"
        p2.font.size = Pt(11.5)
        p2.font.color.rgb = TEXT_BODY
        p2.space_after = Pt(16)

        p3 = tf.add_paragraph()
        p3.text = f"【技術標準】\n{kw}"
        p3.font.name = "Consolas"
        p3.font.size = Pt(10)
        p3.font.color.rgb = col

    # ==========================================
    # SLIDE 24: 品質審查清單
    # ==========================================
    s24 = prs.slides.add_slide(blank_layout)
    set_slide_background(s24)
    add_header(s24, "Quality Assurance ｜ 互動式安全審查", "國軍文宣品出刊前「五道保防與法規安全檢查表」", 24)

    qa_items = [
        ("第一道：保密安全審查", "畫面未出現任何涉密雷達天線、未公開軍品內部構造、通信密碼機及戰備陣地精確座標。", "單位保防官 / 保防安全處", ALERT_RED),
        ("第二道：軍紀禮節形象審查", "官兵鋼盔繫帶扣合確實、軍服徽章縫製位置與階級正確、無多餘手指或穿幫儀態。", "基層政戰主任 / 輔導長", GOLD_COLOR),
        ("第三道：著作權與法規審查", "提示詞未侵犯特定藝術家風格版權、海報所用字體具備公務商業合法授權。", "政戰文宣官 / 法務官", CYAN_COLOR),
        ("第四道：標語文案精確審查", "招募電話 0800、心輔專線 1985、活動日期民國年份與部隊正式全銜無錯別字。", "業務承辦行政官 / 主管", GOLD_COLOR),
        ("第五道：印刷品質規格審查", "實體尺寸精確、四邊保留 3mm 出血邊、解析度達 300 DPI、公務小字設為單色黑 (K100)。", "文宣美編承辦人 / 印廠", CYAN_COLOR)
    ]

    for i, (title, desc, sign, col) in enumerate(qa_items):
        top = Inches(1.5 + i * 1.0)
        add_card(s24, Inches(0.8), top, Inches(11.733), Inches(0.9), border_color=col)
        tb = s24.shapes.add_textbox(Inches(1.0), top + Inches(0.1), Inches(11.333), Inches(0.7))
        tf = tb.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        p.text = f"✔ {title}   [ 簽核權責：{sign} ]"
        p.font.name = "微軟正黑體"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = col

        p_desc = tf.add_paragraph()
        p_desc.text = desc
        p_desc.font.name = "微軟正黑體"
        p_desc.font.size = Pt(10)
        p_desc.font.color.rgb = TEXT_BODY

    # ==========================================
    # SLIDE 25: 參考文獻與結語
    # ==========================================
    s25 = prs.slides.add_slide(blank_layout)
    set_slide_background(s25)
    add_header(s25, "References & Conclusion ｜ 文獻與結語", "參考文獻來源與實務學習總結", 25)

    add_card(s25, Inches(0.8), Inches(1.6), Inches(5.7), Inches(3.6), border_color=GOLD_COLOR)
    tb25_l = s25.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(5.3), Inches(3.2))
    tf25_l = tb25_l.text_frame
    tf25_l.word_wrap = True

    p = tf25_l.paragraphs[0]
    p.text = "📚 軍方官方依據規範"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = GOLD_COLOR
    p.space_after = Pt(8)

    refs_mil = [
        "國防部政治作戰局《國軍政治作戰教範（文宣心戰篇）》",
        "國防部保防安全處《國軍保防工作手冊》",
        "政治作戰局文宣心戰處《國軍各級部隊文宣品編印與發行審查要領》",
        "青年日報社《國軍軍事新聞傳播與平面視覺設計工作手冊》",
        "全民防衛動員署《全民國防教育宣導規劃與文宣教材編製指引》"
    ]
    for r in refs_mil:
        pr = tf25_l.add_paragraph()
        pr.text = f"• {r}"
        pr.font.name = "微軟正黑體"
        pr.font.size = Pt(10)
        pr.font.color.rgb = TEXT_BODY

    add_card(s25, Inches(6.8), Inches(1.6), Inches(5.7), Inches(3.6), border_color=CYAN_COLOR)
    tb25_r = s25.shapes.add_textbox(Inches(7.0), Inches(1.8), Inches(5.3), Inches(3.2))
    tf25_r = tb25_r.text_frame
    tf25_r.word_wrap = True

    p = tf25_r.paragraphs[0]
    p.text = "🌐 政府與技術國際規範"
    p.font.name = "微軟正黑體"
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = CYAN_COLOR
    p.space_after = Pt(8)

    refs_tech = [
        "行政院《政府機關使用生成式AI參考指引》",
        "Stability AI Technical Report (SDXL High-Resolution Synthesis)",
        "Midjourney Documentation & Style Reference System v6.1",
        "ISO 12647-2 國際印刷標準與色彩分離規範",
        "The Non-Designer's Design Book 四大設計核心原則"
    ]
    for r in refs_tech:
        pr = tf25_r.add_paragraph()
        pr.text = f"• {r}"
        pr.font.name = "微軟正黑體"
        pr.font.size = Pt(10)
        pr.font.color.rgb = TEXT_BODY

    # Bottom summary card
    add_card(s25, Inches(0.8), Inches(5.4), Inches(11.733), Inches(1.2), border_color=GOLD_COLOR)
    tb_end = s25.shapes.add_textbox(Inches(1.0), Inches(5.5), Inches(11.333), Inches(1.0))
    tf_end = tb_end.text_frame
    tf_end.word_wrap = True

    p_end1 = tf_end.paragraphs[0]
    p_end1.alignment = PP_ALIGN.CENTER
    p_end1.text = "掌握現代生成式 AI 武器，共築堅定國防文宣心戰戰力！"
    p_end1.font.name = "微軟正黑體"
    p_end1.font.size = Pt(14)
    p_end1.font.bold = True
    p_end1.font.color.rgb = TEXT_WHITE
    p_end1.space_after = Pt(4)

    p_end2 = tf_end.add_paragraph()
    p_end2.alignment = PP_ALIGN.CENTER
    p_end2.text = "同仁可搭配本地完整 Word 指南手冊與網頁版簡報，在確保機密安全前提下，大膽實踐美學創意。"
    p_end2.font.name = "微軟正黑體"
    p_end2.font.size = Pt(11)
    p_end2.font.color.rgb = TEXT_MUTED

    # Save
    prs.save(OUTPUT_PPTX)
    print(f"Presentation saved successfully as: {OUTPUT_PPTX}")

if __name__ == "__main__":
    create_presentation()
