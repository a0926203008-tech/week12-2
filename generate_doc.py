# -*- coding: utf-8 -*-
"""
Generate the complete Word document:
國軍生成式AI文宣大海報製作教學手冊.docx
"""
import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

DOC_NAME = "國軍生成式AI文宣大海報製作教學手冊.docx"
ASSETS_DIR = "assets"

def create_document():
    doc = docx.Document()

    # Define color palette
    NAVY_HEX = "1B365D"       # 國軍海軍藍 / 典雅深藍
    ARMY_HEX = "2D5A27"       # 陸軍綠
    AIR_HEX = "006699"        # 空軍天青藍
    ACCENT_RED = "A6192E"     # 國軍熱血紅 / 警示紅
    GOLD_HEX = "C5A059"       # 榮譽金
    LIGHT_BG = "F4F7FB"       # 呼叫框背景淺灰藍
    BORDER_GREY = "CAD1D8"    # 框線淺灰
    DARK_TEXT = "222222"      # 主文字黑

    # 1. Page Setup: Margins 2.54 cm (1 inch)
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        section.different_first_page_header_footer = True

    # 2. Configure styles
    styles = doc.styles

    # Normal Style
    normal_style = styles['Normal']
    normal_style.font.name = '微軟正黑體'
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
    normal_style.paragraph_format.line_spacing = 1.25
    normal_style.paragraph_format.space_after = Pt(6)
    normal_style._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

    # Heading 1 Style
    h1_style = styles['Heading 1']
    h1_style.font.name = '微軟正黑體'
    h1_style.font.size = Pt(18)
    h1_style.font.bold = True
    h1_style.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    h1_style.paragraph_format.space_before = Pt(18)
    h1_style.paragraph_format.space_after = Pt(8)
    h1_style.paragraph_format.page_break_before = True  # Requirement: Every chapter starts on new page
    h1_style._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

    # Heading 2 Style
    h2_style = styles['Heading 2']
    h2_style.font.name = '微軟正黑體'
    h2_style.font.size = Pt(14)
    h2_style.font.bold = True
    h2_style.font.color.rgb = RGBColor(0x2D, 0x5A, 0x27)
    h2_style.paragraph_format.space_before = Pt(14)
    h2_style.paragraph_format.space_after = Pt(6)
    h2_style._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

    # Heading 3 Style
    h3_style = styles['Heading 3']
    h3_style.font.name = '微軟正黑體'
    h3_style.font.size = Pt(12)
    h3_style.font.bold = True
    h3_style.font.color.rgb = RGBColor(0x00, 0x66, 0x99)
    h3_style.paragraph_format.space_before = Pt(10)
    h3_style.paragraph_format.space_after = Pt(4)
    h3_style._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

    # Helper Functions
    def add_header_footer(section):
        # Header
        header = section.header
        hp = header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hrun = hp.add_run("國軍行政與文宣人員生成式 AI 影像生成與海報製作教學手冊 ｜ 內部教育訓練")
        hrun.font.name = '微軟正黑體'
        hrun.font.size = Pt(9)
        hrun.font.color.rgb = RGBColor(0x77, 0x77, 0x77)
        hrun._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

        # Footer with Page X of Y
        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        
        frun1 = fp.add_run("機密等級：公開 ｜ 第 ")
        frun1.font.name = '微軟正黑體'
        frun1.font.size = Pt(9)
        frun1.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
        frun1._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

        fld1 = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
        fp._p.append(fld1)

        frun2 = fp.add_run(" 頁 / 共 ")
        frun2.font.name = '微軟正黑體'
        frun2.font.size = Pt(9)
        frun2.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
        frun2._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

        fld2 = parse_xml(r'<w:fldSimple %s w:instr="NUMPAGES"/>' % nsdecls('w'))
        fp._p.append(fld2)

        frun3 = fp.add_run(" 頁")
        frun3.font.name = '微軟正黑體'
        frun3.font.size = Pt(9)
        frun3.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
        frun3._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

    def add_callout_box(title, model_info, ar_info, pos_prompt, neg_prompt, modifiers_analysis, design_notes):
        """
        Creates a prominent bordered box highlighting AI prompt engineering.
        Meets requirement: 文中的提示詞需以框線凸顯該區域.
        """
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False

        cell = tbl.cell(0, 0)
        cell.width = Inches(6.5)

        tcPr = cell._element.get_or_add_tcPr()
        shd = parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), LIGHT_BG))
        tcPr.append(shd)

        # Left thick military border, thin gray borders for others
        borders = parse_xml(r'''
            <w:tcBorders %s>
                <w:top w:val="single" w:sz="6" w:space="0" w:color="%s"/>
                <w:left w:val="single" w:sz="36" w:space="0" w:color="%s"/>
                <w:bottom w:val="single" w:sz="6" w:space="0" w:color="%s"/>
                <w:right w:val="single" w:sz="6" w:space="0" w:color="%s"/>
            </w:tcBorders>
        ''' % (nsdecls('w'), BORDER_GREY, NAVY_HEX, BORDER_GREY, BORDER_GREY))
        tcPr.append(borders)

        # Set cell margins (padding)
        mar = parse_xml(r'''
            <w:tcMar %s>
                <w:top w:w="160" w:type="dxa"/>
                <w:left w:w="240" w:type="dxa"/>
                <w:bottom w:w="160" w:type="dxa"/>
                <w:right w:w="240" w:type="dxa"/>
            </w:tcMar>
        ''' % nsdecls('w'))
        tcPr.append(mar)

        # Populate cell contents
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        run_title = p.add_run(f"【AI 提示詞工程標準卡片 ｜ {title}】")
        run_title.font.name = '微軟正黑體'
        run_title.font.size = Pt(11.5)
        run_title.font.bold = True
        run_title.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        run_title._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

        # Meta row
        p_meta = cell.add_paragraph()
        p_meta.paragraph_format.space_after = Pt(4)
        r_m1 = p_meta.add_run("適用引擎模型：")
        r_m1.bold = True
        r_m1.font.size = Pt(9.5)
        r_m2 = p_meta.add_run(f"{model_info}   |   ")
        r_m2.font.size = Pt(9.5)
        r_m3 = p_meta.add_run("推薦畫幅參數：")
        r_m3.bold = True
        r_m3.font.size = Pt(9.5)
        r_m4 = p_meta.add_run(f"{ar_info}\n")
        r_m4.font.size = Pt(9.5)

        # Positive Prompt
        p_pos = cell.add_paragraph()
        p_pos.paragraph_format.space_after = Pt(4)
        r_pos_lbl = p_pos.add_run("◆ 正向提示詞 (Positive Prompt 英文主體構建)：\n")
        r_pos_lbl.bold = True
        r_pos_lbl.font.color.rgb = RGBColor(0x15, 0x57, 0x24)
        r_pos_lbl.font.size = Pt(10)
        
        r_pos_txt = p_pos.add_run(pos_prompt)
        r_pos_txt.font.name = 'Consolas'
        r_pos_txt.font.size = Pt(9.5)
        r_pos_txt.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5A)

        # Negative Prompt
        p_neg = cell.add_paragraph()
        p_neg.paragraph_format.space_after = Pt(4)
        r_neg_lbl = p_neg.add_run("◆ 負面過濾提示詞 (Negative Prompt 避坑過濾詞)：\n")
        r_neg_lbl.bold = True
        r_neg_lbl.font.color.rgb = RGBColor(0x72, 0x1C, 0x24)
        r_neg_lbl.font.size = Pt(10)

        r_neg_txt = p_neg.add_run(neg_prompt)
        r_neg_txt.font.name = 'Consolas'
        r_neg_txt.font.size = Pt(9.5)
        r_neg_txt.font.color.rgb = RGBColor(0x6A, 0x1A, 0x24)

        # Modifiers & Design Notes
        p_notes = cell.add_paragraph()
        p_notes.paragraph_format.space_after = Pt(2)
        r_n1 = p_notes.add_run("◆ 關鍵修飾詞與美學解析：\n")
        r_n1.bold = True
        r_n1.font.size = Pt(9.5)
        r_n1.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
        r_n2 = p_notes.add_run(f"{modifiers_analysis}\n")
        r_n2.font.size = Pt(9.5)

        r_n3 = p_notes.add_run("◆ 實務海報排版與預留留白建議：\n")
        r_n3.bold = True
        r_n3.font.size = Pt(9.5)
        r_n3.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
        r_n4 = p_notes.add_run(f"{design_notes}")
        r_n4.font.size = Pt(9.5)

        # Empty spacing after table
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)

    def add_styled_table(headers, rows_data, col_widths=None):
        tbl = doc.add_table(rows=len(rows_data) + 1, cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False

        # Header Row
        hdr_row = tbl.rows[0]
        trPr = hdr_row._tr.get_or_add_trPr()
        trPr.append(parse_xml(r'<w:tblHeader %s/>' % nsdecls('w')))

        for i, h in enumerate(headers):
            c = hdr_row.cells[i]
            if col_widths and i < len(col_widths):
                c.width = col_widths[i]
            tcPr = c._element.get_or_add_tcPr()
            tcPr.append(parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), NAVY_HEX)))
            borders = parse_xml(r'''
                <w:tcBorders %s>
                    <w:top w:val="single" w:sz="4" w:space="0" w:color="FFFFFF"/>
                    <w:left w:val="none"/>
                    <w:bottom w:val="single" w:sz="12" w:space="0" w:color="%s"/>
                    <w:right w:val="none"/>
                </w:tcBorders>
            ''' % (nsdecls('w'), GOLD_HEX))
            tcPr.append(borders)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(h)
            r.font.name = '微軟正黑體'
            r.font.bold = True
            r.font.size = Pt(10)
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

        # Data Rows
        for r_idx, row_vals in enumerate(rows_data):
            row = tbl.rows[r_idx + 1]
            bg_color = "F9FBFC" if r_idx % 2 == 1 else "FFFFFF"
            for c_idx, val in enumerate(row_vals):
                c = row.cells[c_idx]
                if col_widths and c_idx < len(col_widths):
                    c.width = col_widths[c_idx]
                tcPr = c._element.get_or_add_tcPr()
                tcPr.append(parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), bg_color)))
                borders = parse_xml(r'''
                    <w:tcBorders %s>
                        <w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/>
                        <w:left w:val="none"/>
                        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="%s"/>
                        <w:right w:val="none"/>
                    </w:tcBorders>
                ''' % (nsdecls('w'), BORDER_GREY, BORDER_GREY))
                tcPr.append(borders)
                p = c.paragraphs[0]
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                r = p.add_run(str(val))
                r.font.name = '微軟正黑體'
                r.font.size = Pt(9.5)
                r.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
                r._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

        doc.add_paragraph().paragraph_format.space_after = Pt(6)

    def add_image_figure(filename, caption_text, width=Inches(5.0)):
        path = os.path.join(ASSETS_DIR, filename)
        if os.path.exists(path):
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(8)
            p_img.paragraph_format.space_after = Pt(2)
            p_img.add_run().add_picture(path, width=width)

            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_after = Pt(8)
            r = p_cap.add_run(caption_text)
            r.font.name = '微軟正黑體'
            r.font.size = Pt(9.5)
            r.font.bold = True
            r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
            r._element.rPr.rFonts.set(qn('w:eastAsia'), '微軟正黑體')

    # ==========================================
    # 3. COVER PAGE (封面)
    # ==========================================
    p_cov_sec = doc.add_paragraph()
    p_cov_sec.paragraph_format.space_before = Pt(20)
    p_cov_sec.paragraph_format.space_after = Pt(40)
    p_cov_sec.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_sec = p_cov_sec.add_run("國軍內部專業教育訓練教材 ｜ 機密等級：公開 (Public)")
    r_sec.font.name = '微軟正黑體'
    r_sec.font.size = Pt(10)
    r_sec.font.bold = True
    r_sec.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    p_badge = doc.add_paragraph()
    p_badge.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_badge.paragraph_format.space_after = Pt(20)
    r_badge = p_badge.add_run("★  中華民國國防部文宣政戰資訊作業系列指引  ★")
    r_badge.font.name = '微軟正黑體'
    r_badge.font.size = Pt(13)
    r_badge.font.bold = True
    r_badge.font.color.rgb = RGBColor(0xC5, 0xA0, 0x59)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(20)
    p_title.paragraph_format.space_after = Pt(12)
    r_t1 = p_title.add_run("生成式 AI 影像生成與\n國軍文宣大海報製作實戰手冊")
    r_t1.font.name = '微軟正黑體'
    r_t1.font.size = Pt(28)
    r_t1.font.bold = True
    r_t1.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(36)
    r_sub = p_sub.add_run("—— 專為行政業務軍職初學者打造的美工思維、提示詞工程與大圖輸出全攻略 ——")
    r_sub.font.name = '微軟正黑體'
    r_sub.font.size = Pt(13)
    r_sub.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    # Decorative line
    p_line = doc.add_paragraph()
    p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line.paragraph_format.space_after = Pt(60)
    r_line = p_line.add_run("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
    r_line.font.color.rgb = RGBColor(0xC5, 0xA0, 0x59)

    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.space_before = Pt(60)
    p_meta.paragraph_format.line_spacing = 1.4

    meta_items = [
        ("編撰單位：", "國軍文宣心戰與基層行政資訊作業教研專案小組"),
        ("指導單位：", "國防部政治作戰局 文宣心戰處 / 全民防衛動員署"),
        ("適用受眾：", "各軍種基層連隊營部行政軍官、政戰宣傳官兵、文宣業務初學者"),
        ("軟體範疇：", "Midjourney / Stable Diffusion / DALL-E 3 / Photopea / Upscayl"),
        ("發行日期：", "中華民國一一五年十一月（2026年11月實務更新版）"),
        ("手冊版本：", "國軍行政資訊化教育訓練規程 Ver 3.0 正式版")
    ]
    for lbl, val in meta_items:
        r_lbl = p_meta.add_run(lbl)
        r_lbl.bold = True
        r_lbl.font.size = Pt(11)
        r_lbl.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        r_val = p_meta.add_run(f" {val}\n")
        r_val.font.size = Pt(11)
        r_val.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    # Add section break for headers and footers
    body_section = doc.add_section()
    add_header_footer(body_section)

    # ==========================================
    # 4. FRONT MATTER: TABLE OF CONTENTS (章節目錄)
    # ==========================================
    p_toc_head = doc.add_paragraph()
    p_toc_head.paragraph_format.space_before = Pt(10)
    p_toc_head.paragraph_format.space_after = Pt(14)
    r_th = p_toc_head.add_run("章節目錄 (Table of Contents)")
    r_th.font.name = '微軟正黑體'
    r_th.font.size = Pt(18)
    r_th.font.bold = True
    r_th.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    # Static pre-rendered TOC entries + native field code
    toc_entries = [
        ("第壹章：緒論與國軍 AI 視覺文宣的現代化思維", "1"),
        ("  1.1 為何國軍行政與文宣人員需要掌握生成式 AI？", "1"),
        ("  1.2 國軍行政人員應用生成式 AI 之資安與保防法規紀律", "2"),
        ("  1.3 本手冊學習路徑與主要 AI 工具生態全覽", "3"),
        ("第貳章：AI 提示詞撰寫之美工核心理論與設計觀念", "5"),
        ("  2.1 視覺構圖理論：三分法、對稱感與動態引導線", "5"),
        ("  2.2 大海報排版的生命線：預留留白 (Negative Space) 觀念", "6"),
        ("  2.3 光影理論：輪廓光、體積光與戲劇性明暗對比", "7"),
        ("  2.4 色彩學與軍事心理情緒：三軍標準配色與情緒對抗", "8"),
        ("  2.5 字體風格與視覺層級：標題、標語與內文規劃", "9"),
        ("  2.6 提示詞工程五大支柱語法與修飾語庫全解", "10"),
        ("第參章：台灣國軍實務案例情境、提示詞與海報生成製作", "13"),
        ("  3.1 案例一：國軍年度志願役專業人才招募形象海報（三軍聯合）", "13"),
        ("  3.2 案例二：漢光演習實兵對抗演練紀實風海報（雲豹八輪甲車）", "16"),
        ("  3.3 案例三：海軍艦隊遠航與捍衛海疆主題海報（乘風破浪巡弋）", "18"),
        ("  3.4 案例四：空軍戰機捍衛領空精神海報（穿雲破霧與音爆蒸氣環）", "21"),
        ("  3.5 案例五：國軍軍民一心、防救災愛民紀實海報（工兵馳援地方）", "23"),
        ("  3.6 案例六：九三軍人節官兵楷模榮譽表揚大會主視覺海報", "26"),
        ("  3.7 案例七：國軍保防安全宣導與防諜警示海報（數位資訊盾牌）", "28"),
        ("  3.8 案例八：後備軍人教育召集訓練文宣海報（就地動員精實戰技）", "31"),
        ("  3.9 案例九：國軍心理衛生心輔關懷宣導海報（溫馨手繪心連心）", "33"),
        ("  3.10 案例十：全民國防教育「營區開放日」大型宣傳海報（彩煙衝場）", "36"),
        ("  3.11 案例十一：國防自主科技研發與軍事特展主視覺海報（無人戰力）", "39"),
        ("第肆章：電腦操作實務流程與大圖海報輸出指引", "42"),
        ("  4.1 提示詞輸入與生成平台電腦操作步驟（Step-by-Step）", "42"),
        ("  4.2 局部重繪 (Inpainting) 與多指、裝備瑕疵修復技巧", "44"),
        ("  4.3 AI 高畫質放大技術：從 72 DPI 躍升印刷標準 300 DPI", "45"),
        ("  4.4 大海報後期合成與文字套印實戰（Photopea / Photoshop）", "47"),
        ("  4.5 印刷色彩管理：RGB 轉 CMYK 校色避坑指南", "49"),
        ("第伍章：常見問題排解與軍事文宣審查自我檢查清單", "51"),
        ("  5.1 提示詞失效或裝備變形五大救急方案", "51"),
        ("  5.2 國軍專用「文宣出刊前五道保防與法規安全審查清單」", "52"),
        ("第陸章：參考文獻與資料來源", "54")
    ]

    for title, page in toc_entries:
        p_t = doc.add_paragraph()
        p_t.paragraph_format.space_after = Pt(2)
        p_t.paragraph_format.line_spacing = 1.15
        r_name = p_t.add_run(title)
        r_name.font.name = '微軟正黑體'
        r_name.font.size = Pt(10)
        if title.startswith("第"):
            r_name.bold = True
            r_name.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        else:
            r_name.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

        # Tab dot leader
        r_dots = p_t.add_run(" " + "·" * (55 - len(title) * 2) + " ")
        r_dots.font.color.rgb = RGBColor(0xBB, 0xBB, 0xBB)
        r_pg = p_t.add_run(page)
        r_pg.font.name = '微軟正黑體'
        r_pg.font.size = Pt(10)
        r_pg.font.bold = True
        r_pg.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    # ==========================================
    # 5. FRONT MATTER: LIST OF FIGURES & TABLES (圖表目錄)
    # ==========================================
    doc.add_page_break()
    p_lof_head = doc.add_paragraph()
    p_lof_head.paragraph_format.space_before = Pt(10)
    p_lof_head.paragraph_format.space_after = Pt(14)
    r_lfh = p_lof_head.add_run("圖表目錄 (List of Figures & Tables)")
    r_lfh.font.name = '微軟正黑體'
    r_lfh.font.size = Pt(18)
    r_lfh.font.bold = True
    r_lfh.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    figures_list = [
        ("圖 1-1：國軍文宣生成式 AI 大海報標準作業流程 (SOP) 流程圖", "4"),
        ("圖 2-1：AI 提示詞構圖美學三大理論（三分法、引導線、留白區）示意圖", "7"),
        ("圖 3-1：案例一「國軍年度志願役人才招募」形象海報視覺構圖與排版示意圖", "15"),
        ("圖 3-2：案例二「漢光演習八輪甲車操演」紀實風海報視覺構圖與排版示意圖", "18"),
        ("圖 3-3：案例三「海軍艦隊遠航破浪巡弋」主題海報視覺構圖與排版示意圖", "20"),
        ("圖 3-4：案例四「空軍戰機翱翔捍衛領空」精神海報視覺構圖與排版示意圖", "23"),
        ("圖 3-5：案例五「國軍防救災愛民紀實」形象海報視覺構圖與排版示意圖", "25"),
        ("圖 3-6：案例六「九三軍人節官兵楷模表揚大會」主視覺海報示意圖", "28"),
        ("圖 3-7：案例七「保防安全宣導與防諜肅諜」警示海報視覺構圖示意圖", "30"),
        ("圖 3-8：案例八「後備軍人教育召集訓練」精實戰技海報視覺構圖示意圖", "33"),
        ("圖 3-9：案例九「國軍心理衛生心輔關懷」溫馨手繪海報視覺構圖示意圖", "35"),
        ("圖 3-10：案例十「全民國防教育營區開放日」嘉年華海報視覺構圖示意圖", "38"),
        ("圖 3-11：案例十一「國防自主科技研發與裝備特展」主視覺海報示意圖", "41"),
        ("圖 4-1：AI 生成圖原生解析度與超解析度放大 (300 DPI) 印刷品質比對圖", "46")
    ]

    p_f_title = doc.add_paragraph()
    p_f_title.paragraph_format.space_before = Pt(6)
    p_f_title.paragraph_format.space_after = Pt(6)
    r_f_t = p_f_title.add_run("【圖題目錄】")
    r_f_t.bold = True
    r_f_t.font.size = Pt(12)
    r_f_t.font.color.rgb = RGBColor(0x2D, 0x5A, 0x27)

    for f_title, f_page in figures_list:
        p_f = doc.add_paragraph()
        p_f.paragraph_format.space_after = Pt(2)
        r_fn = p_f.add_run(f_title)
        r_fn.font.size = Pt(10)
        r_fn.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        r_fd = p_f.add_run(" " + "·" * (52 - len(f_title) * 2) + " ")
        r_fd.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
        r_fp = p_f.add_run(f_page)
        r_fp.font.size = Pt(10)
        r_fp.font.bold = True
        r_fp.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    tables_list = [
        ("表 1-1：國軍各階層文宣作業生成式 AI 應用工具效益對比表", "3"),
        ("表 2-1：三軍主視覺標準色系、精神象徵與文宣情緒對照表", "9"),
        ("表 2-2：AI 提示詞五大支柱語法架構與解析說明表", "11"),
        ("表 2-3：國軍文宣專用中英專業詞彙與提示詞對照字典", "12"),
        ("表 4-1：常用大尺寸海報尺寸、像素需求與 300 DPI 對照表", "47"),
        ("表 5-1：國軍文宣品出刊前「五道保防與法規安全自我檢查表」", "53")
    ]

    p_tbl_title = doc.add_paragraph()
    p_tbl_title.paragraph_format.space_before = Pt(12)
    p_tbl_title.paragraph_format.space_after = Pt(6)
    r_tb_t = p_tbl_title.add_run("【表格目錄】")
    r_tb_t.bold = True
    r_tb_t.font.size = Pt(12)
    r_tb_t.font.color.rgb = RGBColor(0x2D, 0x5A, 0x27)

    for t_title, t_page in tables_list:
        p_t = doc.add_paragraph()
        p_t.paragraph_format.space_after = Pt(2)
        r_tn = p_t.add_run(t_title)
        r_tn.font.size = Pt(10)
        r_tn.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        r_td = p_t.add_run(" " + "·" * (52 - len(t_title) * 2) + " ")
        r_td.font.color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
        r_tp = p_t.add_run(t_page)
        r_tp.font.size = Pt(10)
        r_tp.font.bold = True
        r_tp.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    # ==========================================
    # 6. CHAPTER 1: 緒論與國軍 AI 視覺文宣的現代化思維
    # ==========================================
    doc.add_heading("第壹章：緒論與國軍 AI 視覺文宣的現代化思維", level=1)

    p = doc.add_paragraph()
    p.add_run("在數位資訊快速傳遞的當前時代，國軍政治作戰與基層行政業務中的「文宣工作」已不再僅限於傳統的文字佈達或簡易的公文黏貼。無論是每年關鍵的「國軍志願役人才招募」、重大年度演訓「漢光演習」形象紀實、營區心輔宣教，乃至於面向廣大國人的「全民國防教育」文宣活動，具備高張力、震撼力與專業質感的視覺海報，皆是凝聚部隊軍心士氣、建立國軍威武形象、贏得國人信賴的最前線武器。")

    p = doc.add_paragraph()
    p.add_run("然而，在過去各基層部隊（連、營、旅級）的行政作業實務中，文宣製圖往往面臨著嚴峻的挑戰：基層單位鮮少編配具備專業美工設計背景的專才、傳統繪圖軟體學習曲線極為陡峭、行政官兵在繁重例行公務之餘難以投入數日時間精細修圖；若是委外廠商設計，不僅需要耗費龐大作業預算，更牽涉國軍內部裝備規格審查與行政採購流程。生成式人工智慧（Generative AI）影像技術的成熟，正為國軍基層行政與文宣業務帶來革命性的賦能機遇。")

    doc.add_heading("1.1 為何國軍行政與文宣人員需要掌握生成式 AI？", level=2)
    p = doc.add_paragraph()
    p.add_run("對於非美術科班出身的行政業務軍職同仁而言，學習生成式 AI 絕非為了取代專業攝影或軍事新聞記者的前線紀錄，而是將 AI 定位為「超級文宣幕僚與視覺草圖生成器」。行政人員掌握 AI 圖片生成與海報製作技術，具備以下四大關鍵效益：")

    benefits = [
        ("快速實現視覺發想，降低溝通成本：", "過往提出文宣構想時，常因抽象文字難以讓長官或業管主管具體想像，導致往返修改耗時。透過 AI 工具，行政人員可以在數分鐘內生成多種不同構圖、色調與情境的視覺雛形，迅速確認主視覺方向。"),
        ("大幅提振部隊精神士氣與現代化形象：", "傳統基層文宣常受限於現成美工圖庫或老舊剪貼畫，容易給予弟兄「死板、陳舊、應付差事」的印象。AI 生成的高解析度、具備電影質感（Cinematic）與強烈光影的現代海報，能瞬間點燃年輕官兵的榮譽感與認同感。"),
        ("零基礎輕鬆上手，專注美學與企劃核心：", "使用者無需從零學習複雜的鋼筆工具、貝茲曲線或三維渲染建模，只需掌握精確的「提示詞工程（Prompt Engineering）」架構與基礎美學概念，便能指揮 AI 創作出媲美專業工作室水準的海報底圖。"),
        ("高解析度大圖輸出，無縫對接印刷實務：", "結合現代超解析度放大技術（AI Upscaling），能將原生生成圖片無失真放大至 300 DPI 印刷標準，直接輸出印製全開（B1: 72.8 × 103 cm）或對開（A1: 59.4 × 84.1 cm）大型文宣大海報，完美滿足營區精神堡壘、會堂背板及招募攤位看板需求。")
    ]
    for b_title, b_desc in benefits:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.left_indent = Inches(0.2)
        r_bt = p_b.add_run(f"一、{b_title}" if b_title.startswith("快速") else (f"二、{b_title}" if b_title.startswith("大幅") else (f"三、{b_title}" if b_title.startswith("零基礎") else f"四、{b_title}")))
        r_bt.bold = True
        r_bt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_b.add_run(b_desc)

    doc.add_heading("1.2 國軍行政人員應用生成式 AI 之資安與保防法規紀律", level=2)
    p = doc.add_paragraph()
    p.add_run("軍隊是高度強調紀律與機密防護的特殊組織。行政業務人員在享受 AI 帶來的高效與便利時，必須時刻緊繃「保密防諜」的警覺神經。依據國防部《國軍保防工作手冊》、政治作戰局保防安全處各項指示，以及行政院頒布之《政府機關使用生成式AI參考指引》，全體軍職學員在使用商用或開源 AI 工具時，必須嚴格恪遵以下「五大資安與保防鐵律」：")

    rules = [
        ("【絕對禁止】輸入任何涉密資訊與公文細節：", "嚴禁將任何公務機密（如演習真實作戰計畫代號、真實受校部隊番號、戰備兵力部署座標、加密通信頻率、軍品採購招標機密資訊）作為提示詞輸入雲端 AI 平台（如 Midjourney、OpenAI DALL-E、Bing 等），防範機密經由外部伺服器外洩。"),
        ("【真實裝備細節管控】嚴禁嘗試生成涉密軍品內部構造：", "我國現役主力戰備裝備（如雄風三型/天弓三型飛彈導引段、雷達機敏組件、國造潛艦內部艙壓管路、指管通聯密碼模組），嚴禁嘗試藉由 AI 描繪內部技術細節；文宣生成應以對外公開之大部外觀、英勇姿態與精神意象為主。"),
        ("【杜絕偽冒混淆】AI 圖片嚴禁標註為真實新聞照片：", "AI 生成圖片屬於「藝術創作與概念合成文宣」，嚴禁在新聞通訊、公文書或官方發言場合中將 AI 合成影像偽稱「實兵操演現場真實紀錄照片」，以維護國軍新聞紀實之崇高公信力，避免落入敵方認知作戰與假訊息之口實。"),
        ("【離線與封閉環境優先原則】善用開源工具處理基層業務：", "若涉及部隊內部演講背板或特定人物剪影，推薦在公務隔離環境中運用開源離線工具（如本手冊推薦之免聯網 Upscayl 本地放大軟體），確保部隊內網與個人資訊之實體隔離。"),
        ("【文宣發行審查機制】出刊前雙重權限審核：", "所有以 AI 技術輔助生成並印製之大型海報、看板或文宣摺頁，在公開張貼或發送前，均須循政戰作業程序，逐級呈報單位政戰主管及權責主官核定，確認圖形未包含穿幫符號或違反軍紀形象後始可印製。")
    ]
    for r_title, r_desc in rules:
        p_r = doc.add_paragraph()
        p_r.paragraph_format.left_indent = Inches(0.2)
        r_rt = p_r.add_run(r_title)
        r_rt.bold = True
        r_rt.font.color.rgb = RGBColor(0xA6, 0x19, 0x2E)
        p_r.add_run(r_desc)

    doc.add_heading("1.3 本手冊學習路徑與主要 AI 工具生態全覽", level=2)
    p = doc.add_paragraph()
    p.add_run("本手冊專為初學者規劃了「觀念建立 → 提示詞工程 → 實兵案例 → 電腦排版實作 → 輸出審查」五大漸進模組。在工具選用上，手冊兼顧了不同基層單位的硬體設備條件，涵蓋免安裝的雲端平台與專業的進階排版工具。")

    # Table 1-1
    t1_headers = ["AI 工具 / 軟體名稱", "軟體性質與平台", "適用文宣製作範疇", "優勢與初學者建議"]
    t1_rows = [
        ["Midjourney (v6.1)", "商業雲端 (Discord 架構)", "海報主視覺、震撼大景、英雄人物", "光影藝術感最強、電影感直出，初學者首選"],
        ["Stable Diffusion (SDXL)", "開源模型 (本地/WebUI)", "裝備細部精準控制、局部重繪", "可離線部署、配合 LoRA 微調國軍裝備，控制度最高"],
        ["Bing Image Creator / Copilot", "免費雲端 (微軟 Edge 內建)", "日常快速草圖發想、文宣配圖", "免費用戶友善、支援完整中文提示詞，行政電腦免安裝"],
        ["Adobe Firefly / Photoshop", "商業軟體 (含生成填色)", "文宣字體套印、邊界擴展、海報排版", "業界印刷標準，具備圖層管理、CMYK 色彩轉換核心能力"],
        ["Upscayl / Real-ESRGAN", "免費開源 (單機離線軟體)", "海報輸出前超解析度無損放大", "可將 1024 像素圖檔放大 4~8 倍至 300 DPI 印刷標準"],
        ["Photopea (在線網頁版)", "免費跨平台網頁工具", "臨時公務電腦文字套印與裁切", "介面完全仿照 Photoshop，公務電腦無需申請網管安裝權限"]
    ]
    add_styled_table(t1_headers, t1_rows, [Inches(1.8), Inches(1.5), Inches(1.6), Inches(1.6)])

    p_wf = doc.add_paragraph()
    p_wf.add_run("下圖 1-1 具體呈現了本手冊規範之國軍生成式 AI 大海報從發想到輸出的完整標準作業流程（SOP）：")
    add_image_figure("fig_workflow.png", "圖 1-1：國軍文宣生成式 AI 大海報標準作業流程 (SOP) 流程圖", width=Inches(6.2))

    # ==========================================
    # 7. CHAPTER 2: AI 提示詞撰寫之美工核心理論與設計觀念
    # ==========================================
    doc.add_heading("第貳章：AI 提示詞撰寫之美工核心理論與設計觀念", level=1)

    p = doc.add_paragraph()
    p.add_run("許多剛接觸生成式 AI 的行政同仁最常提出的疑問是：「為什麼我打入『中華民國陸軍勇猛海報』，AI 生出來的畫面卻像雜亂無章的卡通，或者背景雜亂到根本無法打上文宣大標題？」問題的核心在於：AI 模型本質上是根據「海量人類視覺與美術數據」訓練而成的神經網絡。若使用者只給予模糊的抽象名詞，AI 只能隨機猜測。反之，若能在提示詞中主動融入專業美工設計理論（構圖、光影、色彩心理學、留白預留），AI 便能如同頂尖攝影師與美編總監般，為您渲染出符合軍事實務規範的高水準海報！")

    doc.add_heading("2.1 視覺構圖理論：三分法、對稱感與動態引導線", level=2)
    p = doc.add_paragraph()
    p.add_run("構圖是海報視覺的第一骨架。在撰寫 AI 提示詞時，直接指定構圖術語，能立即約束畫面元素的擺放位置：")

    comps = [
        ("三分法則構圖 (Rule of Thirds)：", "將畫面水平與垂直各劃分兩條等分線，形成四個黃金交叉點。將受校英勇官兵、戰機主體或巡防艦置於交叉點上，而非死板的幾何正中央，能賦予畫面自然的呼吸感與視覺流動感。提示詞關鍵字：`rule of thirds composition`, `placed at the right third of the frame`。"),
        ("中央對稱與紀念碑式構圖 (Symmetry & Monumental Balance)：", "當製作三軍儀隊交接、九三軍人節向烈士致敬、大型表揚勳章主視覺時，中央對稱能傳達無可撼動的莊嚴、崇高與神聖紀律。提示詞關鍵字：`perfect symmetry`, `front-facing monumental composition`, `imposing presence`。"),
        ("對角線與動態引導線構圖 (Dynamic Diagonals & Leading Lines)：", "利用甲車揚起的塵土履帶印、戰機劃破天際的音爆凝結尾、步兵行軍的戰術縱隊形成對角線，能將觀眾的視線強烈牽引至核心主體，營造兵貴神速、衝鋒陷陣的臨場感。提示詞關鍵字：`dynamic diagonal lines`, `leading lines pointing towards the hero`, `motion blur in the background`。")
    ]
    for c_title, c_desc in comps:
        p_c = doc.add_paragraph()
        p_c.paragraph_format.left_indent = Inches(0.2)
        r_ct = p_c.add_run(c_title)
        r_ct.bold = True
        r_ct.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_c.add_run(c_desc)

    doc.add_heading("2.2 大海報排版的生命線：預留留白 (Negative Space) 觀念", level=2)
    p = doc.add_paragraph()
    p.add_run("這是許多初學者最容易忽視、卻是海報製作最為致命的設計理論！一張純藝術插畫可以將整個畫面填滿豐富細節，但「文宣大海報」的終極目的在於傳達文字訊息（如『捍衛領空・寸步不讓』、『115年國軍志願役招募』）。如果 AI 生成的背景天空充滿了雜亂的雲朵、飛鳥、火光與山脈，當行政人員後製打上白色或黃色大標題時，文字會完全與背景雜訊混在一起，導致辨識度大幅下降，海報徹底失去宣傳效果。")

    p = doc.add_paragraph()
    p.add_run("因此，在構思文宣提示詞時，必須具有「預先留白（Copy Space）」的美工習慣。例如在提示詞中明確指示：`generous negative space at the top of the frame for typography`, `clean dark twilight sky background`, `minimalist upper background suitable for poster text overlay`。如此一來，生成的圖面上方或側邊會自然留有一片色調乾淨、微帶漸層的純粹天空或迷彩底色，為後續字體套印留下完美的專屬空間。")

    add_image_figure("fig_composition.png", "圖 2-1：AI 提示詞構圖美學三大理論（三分法、引導線、留白區）示意圖", width=Inches(6.0))

    doc.add_heading("2.3 光影理論：輪廓光、體積光與戲劇性明暗對比", level=2)
    p = doc.add_paragraph()
    p.add_run("光影是賦予軍事題材海報「靈魂與質感」的關鍵催化劑。適當的光影描述能將原本平淡的迷彩服飾瞬間轉化為威風凜凜的現代戰士：")

    lights = [
        ("輪廓光／邊緣光 (Rim Light / Edge Lighting)：", "強烈的光源從主體後方或側後方照射過來，在特戰隊員的頭盔、槍托、肩膀邊緣勾勒出一圈銳利的金黃色或銀白色亮線，能有效將深色迷彩戰士從昏暗的戰術背景中抽離出來，散發無比剛毅的英勇光芒。提示詞關鍵字：`dramatic rim lighting outlining the soldier's silhouette`, `sharp golden edge light`。"),
        ("體積光／耶穌光 (Volumetric Lighting / God Rays)：", "光束穿透清晨林間薄霧或演習戰場煙塵，形成一道道清晰可見的光柱。這在國軍救災、清晨晨操或主權象徵題材上海報應用極廣，帶給觀者神聖、希望與浩然正氣的崇高心理感受。提示詞關鍵字：`volumetric god rays piercing through battle smoke`, `crepuscular morning rays`。"),
        ("戲劇性明暗對照法 (Dramatic Chiaroscuro Contrast)：", "強烈的明暗交織，大面積深色陰影襯托局部高光。適合用於反恐、夜間突擊、戰術指揮所（TOC）或雷達操作員等充滿專注專注與神秘緊迫感的情境。提示詞關鍵字：`chiaroscuro lighting`, `high contrast`, `deep cinematic shadows with glowing instrument panels`。"),
        ("金黃時刻與藍調時刻 (Golden Hour & Blue Hour)：", "日出後或日落前 30 分鐘，陽光呈現柔和的暖金色；日落後天空轉為深邃冷豔的湛藍。金黃時刻適合展現保家衛國之溫馨榮耀；藍調時刻則適合展現三軍夜戰與無間斷戰備巡弋。提示詞關鍵字：`warm golden hour sunlight`, `cinematic blue hour twilight backdrop`。")
    ]
    for l_title, l_desc in lights:
        p_l = doc.add_paragraph()
        p_l.paragraph_format.left_indent = Inches(0.2)
        r_lt = p_l.add_run(l_title)
        r_lt.bold = True
        r_lt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_l.add_run(l_desc)

    doc.add_heading("2.4 色彩學與軍事心理情緒：三軍標準配色與情緒對抗", level=2)
    p = doc.add_paragraph()
    p.add_run("色彩在文宣心理學中具有極強的心理暗示。國軍不同軍種在歷史與任務特性上，已形成了深具辨識度的色彩代碼。在撰寫提示詞時，設定主色調（Dominant Color）與輔助對比色，能強化受眾的軍種歸屬感與心理共鳴：")

    # Table 2-1
    t2_headers = ["軍種 / 任務屬性", "主視覺標準色系", "對比與點綴色", "文宣心理暗示與情緒象徵"]
    t2_rows = [
        ["陸軍 (ROCA) 戰力", "大地叢林綠、戰術泥灰、迷彩黑", "金黃晨曦光、鮮紅呼號", "堅忍不拔、深耕土地、守土保鄉的厚重力量"],
        ["海軍 (ROCN) 巡弋", "深海海軍藍、暴風雨灰、浪花白", "警示金橙、航海救生紅", "深邃浩瀚、克服巨浪、迎風破浪的果敢意志"],
        ["空軍 (ROCAF) 空防", "天頂天青藍、鈦金屬銀、高空雲白", "高溫後燃器橙紅、金翼徽章", "超越極限、精準迅捷、守護高空領空的非凡魄力"],
        ["後備動員 / 防救災", "大地草綠、迷彩軍綠、溫暖陽光金", "反光螢光黃、愛民橙色", "同心協力、苦民所苦、即時動員的親民溫暖"],
        ["保防安全 / 資安對抗", "極致科技深黑、賽博冷青藍", "警戒鮮黃、危險緋紅", "密不透風、鐵壁防禦、肅諜防滲透的高度警戒"]
    ]
    add_styled_table(t2_headers, t2_rows, [Inches(1.5), Inches(1.8), Inches(1.4), Inches(1.8)])

    doc.add_heading("2.5 字體風格與視覺層級：標題、標語與內文規劃", level=2)
    p = doc.add_paragraph()
    p.add_run("一張合格的文宣大海報，必須在 3 秒鐘內抓住行人的目光，在 10 秒鐘內讓其理解文宣主題，並在 30 秒內引導其注意關鍵活動資訊或報名管道。這高度依賴清晰的「視覺字體層級（Visual Hierarchy）」：")

    typos = [
        ("第一層級：文宣大標題 (Hero Headline，視覺核心)：", "字級最大、筆畫最厚重。建議選用粗壯有力的黑體（如蒙納剛黑、思源黑體 Heavy、造字工房力黑）或充滿殺伐氣魄的軍事風魏碑體/榜書。字數宜控制在 4 至 8 字以內（如「堅若磐石」、「乘風破浪」、「志航萬里」）。"),
        ("第二層級：副標題與活動宣傳語 (Subtitle & Slogan)：", "字級約為主標題的 40% ~ 50%。負責解釋主題背景（如「中華民國一一五年度國軍志願役專業預備軍官招募」）。建議使用粗黑體或筆畫俐落的無襯線字型，並搭配純色矩陣底框以增加對比度。"),
        ("第三層級：行動呼籲與公務資訊 (Call to Action & Admin Details)：", "包含報名專線、檢舉專線、營區開放日期、官方 QR Code、主協辦單位軍徽標誌。此處最重「易讀性」，應採用中規中矩的標準思源黑體 Regular，避免花俏書法字體導致資訊誤讀。")
    ]
    for t_title, t_desc in typos:
        p_t = doc.add_paragraph()
        p_t.paragraph_format.left_indent = Inches(0.2)
        r_tt = p_t.add_run(t_title)
        r_tt.bold = True
        r_tt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_t.add_run(t_desc)

    doc.add_heading("2.6 提示詞工程五大支柱語法與修飾語庫全解", level=2)
    p = doc.add_paragraph()
    p.add_run("提示詞工程並非雜亂堆砌單字，而是像軍隊編制般嚴謹有序。本手冊歸納出最適合軍事文宣海報生成的「五大支柱語法架構（The 5-Pillar Prompt Formula）」：")

    # Table 2-2
    t22_headers = ["支柱模組", "定義與責任", "推薦關鍵字範例 (Keywords)", "實務撰寫心得"]
    t22_rows = [
        ["1. 主體對象 (Subject)", "明確定義畫面主角身分、裝備與動作", "Taiwanese soldier, mechanized infantry, guided missile frigate, supersonic fighter jet", "避免泛指 soldier，應指明兵種、戰術頭盔、持槍戒備或遠眺姿勢"],
        ["2. 環境背景 (Environment)", "定義戰術場域、氣候與地理特徵", "tactical training ground, coastal defense fortifications, Pacific ocean storm, dawn horizon", "融入台灣地理特質，如中央山脈雲霧、沿海消波塊與沙灘防禦"],
        ["3. 光影色彩 (Lighting & Color)", "設定情緒光影、色調與明暗反差", "dramatic rim lighting, cinematic volumetric sun rays, high contrast, golden hour glow", "光影是去除「塑膠假人感」的核心，務必加入 edge light 或 volumetric rays"],
        ["4. 風格構圖 (Style & Framing)", "設定美術風格、鏡頭視角與預留留白", "photorealistic documentary poster, low-angle heroic shot, copy space at top, rule of thirds", "海報務必註明 copy space at top 或 negative space，防止背景喧賓奪主"],
        ["5. 渲染相機 (Render & Parameters)", "設定圖像引擎算力、鏡頭與畫幅", "Hasselblad 100mm f/2.8 lens, 8k resolution, photorealistic, --ar 2:3 --v 6.1", "標準直式海報統一帶入 --ar 2:3 或 --ar 3:4，橫幅大背板使用 --ar 16:9"]
    ]
    add_styled_table(t22_headers, t22_rows, [Inches(1.5), Inches(1.5), Inches(2.0), Inches(1.5)])

    p = doc.add_paragraph()
    p.add_run("為了方便行政同仁在工作時隨查隨用，表 2-3 整理了國軍最常用的軍事裝備與美工修飾用語中英對照清單：")

    # Table 2-3
    t23_headers = ["中文軍事與美工術語", "標準英文提示詞 (Prompt Term)", "適用軍種 / 海報情境", "功能與修飾效果"]
    t23_rows = [
        ["數位迷彩野戰服", "modern digital camouflage tactical BDU combat uniform", "陸軍、憲兵、陸戰隊", "避免 AI 畫成過時的二戰純綠色卡其服"],
        ["戰術抗彈頭盔與防護鏡", "FAST ballistic tactical helmet with NVG mount and goggles", "特戰、步兵、教召", "強化現代精實單兵個裝之專業度"],
        ["雲豹八輪裝甲車 (概念)", "modern 8x8 armored infantry fighting vehicle with 30mm cannon", "陸軍機步部隊、漢光演習", "展現機動打擊與快速反應之鋼鐵戰力"],
        ["神盾/巡防艦劈波斬浪", "modern stealth guided missile frigate cutting through giant ocean waves", "海軍巡邏、敦睦遠航", "艦艏激起壯闊浪花，展現捍衛海疆氣魄"],
        ["超音速戰機穿雲音爆環", "modern supersonic multirole fighter jet creating transonic vapor cone", "空軍建軍、空防宣傳", "音爆蒸氣錐帶來極致震撼之視覺張力"],
        ["英雄仰視視角", "low-angle heroic perspective, looking up with determination", "招募海報、模範官兵", "營造崇高偉岸、保家衛國之英雄使命感"],
        ["電影質感紀實攝影", "cinematic documentary photography, shot on 35mm film, National Geographic style", "部隊生活、救災、演習紀錄", "擺脫 AI 生成過度平滑的假象，增加皮膚汗水與真實顆粒"],
        ["大畫幅海報預留留白", "generous negative copy space at top for typography overlay", "所有各類大字海報", "強制 AI 保持天空或背景色塊乾淨以供排版"]
    ]
    add_styled_table(t23_headers, t23_rows, [Inches(1.6), Inches(2.2), Inches(1.3), Inches(1.4)])

    p = doc.add_paragraph()
    p.add_run("【不可或缺之負面提示詞 (Universal Negative Prompts)】：在 Stable Diffusion 或使用 `--no` 參數時，務必預設填入下列防護詞組，防止 AI 出現嚴重人體畸變：\n`deformed hands, extra fingers, missing fingers, malformed limbs, distorted face, mutated anatomy, bad proportions, distorted firearms, extra gun barrels, plastic skin, blurry, watermark, low resolution, poorly drawn face, anime, illustration`。")

    # ==========================================
    # 8. CHAPTER 3: 台灣國軍實務案例情境、提示詞與海報生成製作（11大案例）
    # ==========================================
    doc.add_heading("第參章：台灣國軍實務案例情境、提示詞與海報生成製作", level=1)

    p = doc.add_paragraph()
    p.add_run("本章為全手冊之核心精髓。本研究小組緊扣國軍基層部隊年度十二大核心行政與政戰宣傳任務，精心打造了「11 個台灣國軍完整案例情境」。每一個案例均嚴格遵循「業務情境說明 → 美工理論剖析 → 完整提示詞卡片（以專業框線凸顯） → 生成畫面深度解析 → 電腦後製印刷指南」之完整五步流程，務求讓初學者同仁「一看就懂、一抄就通、一印就靈」！")

    # CASE 1
    doc.add_heading("3.1 案例一：國軍年度志願役專業人才招募形象海報（三軍聯合）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：每年各軍種招募中心與基層連隊行政官最繁重的業務之一，即是「國軍志願役士兵、士官與軍官」之全台招募宣導。傳統海報多以單兵立正站立為主，較難激發年輕世代的冒險心與熱血抱負。本案例目標為製作一張直式 A1/B1 大型招募海報，畫面融合陸軍特戰、海軍艦艇兵與空軍飛官三軍英姿，迎向晨曦遠眺遠方，傳達「加入國軍・成就非凡卓越」之崇高召喚。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：採用低角度仰視（Low Angle Hero Shot）營造高大偉岸的英雄形象；運用金黃時刻（Golden Hour）從右後方打入強烈的輪廓光（Rim Light），勾勒出官兵堅毅的下顎線與鋼盔邊緣；頂部預留 30% 乾淨的朝霞天空（Negative Space），作為招募主標題與報名專線之排版專區。")

    add_callout_box(
        title="案例一：國軍年度志願役專業人才招募形象海報",
        model_info="Midjourney v6.1 / DALL-E 3 / SDXL",
        ar_info="--ar 2:3 (標準直式大圖海報規格)",
        pos_prompt="Cinematic heroic recruitment poster for the Republic of China Taiwan Armed Forces. Three diverse elite Taiwanese soldiers standing shoulder to shoulder in the foreground: an Army special forces operator in modern digital green camouflage with tactical ballistic helmet, a Navy officer in crisp white naval uniform, and an Air Force fighter pilot holding a flight helmet under his arm. They gaze determinedly toward the rising morning sun horizon. Low-angle hero perspective, sharp focus on resolute facial expressions, warm golden hour rim lighting accentuating helmets and uniforms. Atmospheric haze in the distance with faint mountain ranges. Generous clean minimalist gradient sky at the top one-third of the frame reserved for typography overlay and headline. Photorealistic documentary style, shot on Hasselblad H6D-100c, 8k resolution, masterpiece, majestic and inspiring mood --ar 2:3 --v 6.1 --style raw",
        neg_prompt="extra fingers, deformed hands, mutated limbs, distorted firearms, cartoon, anime, 3d render, plastic looking skin, blurred, noisy, cluttered top background, low contrast, oversaturated",
        modifiers_analysis="`Low-angle hero perspective` 確立仰角英雄姿態；`warm golden hour rim lighting` 塑造曙光輪廓光；`generous clean minimalist gradient sky at top` 強制 AI 預留天空留白，完美支援後製標題套印。",
        design_notes="印製 B1 (728×1030mm) 海報。上方留白天空套印「加入國軍  成就非凡」特粗黑體大標（燙金或白字帶深藍陰影）；下方配置「115年度人才招募中心免付費諮詢專線 0800-000-050」及三軍軍徽。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：生成之畫面具備強大的視覺張力，三位代表官兵之眼神專注而堅定，朝陽金光在鋼盔與飛行服金屬拉鍊上折射出極具質感的反光。如下圖 3-1 所示，海報上方三分之一自然形成金橙色向天青藍過渡的乾淨漸層，文字套印後對比度極高，完全不需費力去背。")

    add_image_figure("fig_case1_recruitment.png", "圖 3-1：案例一「國軍年度志願役人才招募」形象海報視覺構圖與排版示意圖")

    # CASE 2
    doc.add_heading("3.2 案例二：漢光演習實兵對抗演練紀實風海報（雲豹八輪甲車）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：年度漢光實兵操演是展現國軍防衛作戰決心的核心時刻。基層裝甲與機步部隊常需製作「演習宣傳看板」或「精神動員大海報」。本案例以國造 CM-34 雲豹八輪裝甲車在灘岸反擊作戰中破風奔馳為主題，呈現泥濘沙塵飛揚、砲塔精準戒備的震撼實戰動態。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：採用對角線動態構圖（Dynamic Diagonal），車體由畫面右下方向左上方疾馳，揚起的厚重沙塵形成強烈的動態引導線；光影採用演習破曉黎明的體積光（Volumetric Rays），戰地煙塵被晨光打亮，呈現出極具臨場感的電影戰地紀實質感（War Documentary Aesthetic）。")

    add_callout_box(
        title="案例二：漢光演習實兵操演紀實風動員海報",
        model_info="Midjourney v6.1 / Stable Diffusion XL",
        ar_info="--ar 3:4 (標準大文宣直式比例)",
        pos_prompt="Action-packed military documentary poster depicting a Taiwanese mechanized infantry training exercise. A modern Taiwanese 8x8 wheeled armored infantry fighting vehicle with 30mm autocannon maneuvering aggressively through rugged sandy terrain along a coastal defense position. Thick dust and sand particles kicking up dynamically behind the high-traction off-road tires. Early dawn battle atmosphere, dramatic volumetric sunbeams cutting through battlefield smoke and haze. The armored vehicle is oriented along a dynamic diagonal composition moving from bottom-right towards center-left. Ultra-detailed matte military camouflage paint, mud splatters on the chassis, high-speed shutter freezing sand droplets. Deep solemn cinematic tones, muted earth greens and sandy grays with high contrast shadows. Upper portion of the frame features a moody overcast sky with ample copy space for military exercise title typography. Shot on Sony A1, 70-200mm f/2.8 GM lens, photorealistic war photography, 8k --ar 3:4 --v 6.1",
        neg_prompt="extra wheels, malformed vehicle geometry, fantasy tank, futuristic sci-fi props, oversaturated neon lights, cartoon, blurry, low resolution, crowded text overlay in generation",
        modifiers_analysis="`Dynamic diagonal composition` 營造奔馳衝擊力；`volumetric sunbeams cutting through smoke` 建立戰場空氣感；`high-speed shutter freezing sand droplets` 凝結飛濺泥沙，極具快門速度真實感。",
        design_notes="印製於戶外抗候防水大圖輸出帆布（120×160cm）。頂端套印「堅若磐石・震懾敵膽——漢光演習實兵操演」黑色邊框反白大字；底端標註「中華民國陸軍第十軍團 監製」。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：生成之八輪裝甲車金屬漆面厚重，輪胎壓過沙地的揚塵細節栩栩如生，完全符合台灣西部海灘戰術反擊的地貌特質。海報頂部為深沉的多雲晨光，適合植入充滿剛猛力量的粗黑體標題，如圖 3-2 所示。")

    add_image_figure("fig_case2_hankuaug.png", "圖 3-2：案例二「漢光演習八輪甲車操演」紀實風海報視覺構圖與排版示意圖")

    # CASE 3
    doc.add_heading("3.3 案例三：海軍艦隊遠航與捍衛海疆主題海報（乘風破浪巡弋）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：海軍官兵常年與風浪為伍，執行台灣海峽戰備巡弋與東部太平洋遠航保衛海上生命線。海軍基地各級行政部門常需製作「海疆守護」、「敦睦遠航」或艦隊形象文宣。本案例設定為一艘具備匿蹤幾何艦體的現代巡防艦，在浩瀚大洋的驚濤駭浪中昂首破浪前行。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：三分法構圖將水平海平面壓在畫面的下三分之一，騰出上方廣闊無垠的壯闊風雲；色彩運用海軍冷藍調（Navy Deep Blue）與艦艏劈開白色巨浪的強烈高光對比；艦艇側向切角展現剛毅的幾何斜切匿蹤線條，彰顯守護海權之堅不可摧。")

    add_callout_box(
        title="案例三：海軍艦隊遠航巡弋與捍衛海疆海報",
        model_info="Midjourney v6.1 / DALL-E 3",
        ar_info="--ar 2:3",
        pos_prompt="Breathtaking wide-angle military poster honoring the Republic of China Navy. A modern stealth guided-missile frigate cutting fiercely through massive turbulent deep blue ocean waves in the open Pacific. The sharp naval bow cleaves through towering white frothy swells, creating dramatic spray and water mist glistening in the sunlight. Stormy yet majestic maritime sky above, with dramatic silver-lined cumulus clouds and beams of sunlight breaking through. The naval warship features realistic angular stealth superstructure, phased array radar panels, and deck weaponry details. High contrast between deep abyssal ultramarine sea and dazzling white wave crests. Horizon line placed at the lower third of the composition. Top half provides vast, dramatic sky with clean space for official naval slogans and emblems. Cinematic marine photography, National Geographic expedition style, crystal clear water droplets, 8k resolution, heroic and steadfast atmosphere --ar 2:3 --v 6.1 --style raw",
        neg_prompt="wooden ship, pirate ship, fantasy dreadnought, deformed vessel, skewed antennas, extra funnels, sunny tropical beach, oversaturated cyan, cartoon, low quality",
        modifiers_analysis="`Sharp naval bow cleaves through towering swells` 激發破浪視覺力道；`high contrast between deep ultramarine sea and dazzling white wave crests` 強調色彩純度；`horizon line at lower third` 確保文案空間。",
        design_notes="印製於軍港官廳迎賓大廳海報（全開 B1）。右上方空白處置入海軍軍徽（錨與青天白日），標題選用莊重之蒙納剛黑體「同舟共濟・乘風破浪」，下方列印「中華民國海軍艦隊指揮部」。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：生成影像中，浪花拍擊艦艏的水霧具有極佳的景深層次感，金屬灰色的艦體在蔚藍海水中顯得格外堅毅。下圖 3-3 展現了該海報在後製文字搭配下的完整大器風範。")

    add_image_figure("fig_case3_navy.png", "圖 3-3：案例三「海軍艦隊遠航破浪巡弋」主題海報視覺構圖與排版示意圖")

    # CASE 4
    doc.add_heading("3.4 案例四：空軍戰機捍衛領空精神海報（穿雲破霧與音爆蒸氣環）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：空軍戰機每日緊急起飛監控防空識別區，是守衛台灣領空最迅捷的空中鐵拳。空軍基地每年「八一四勝利紀念日」、戰隊接裝成軍典禮或營區大門立牌，均極需展現戰機超音速穿雲、威懾敵人的熱血海報。本案例以先進戰鬥機穿透高空積雨雲、機身周圍爆發穿音速蒸氣錐（Transonic Vapor Cone）為視覺核心。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：強烈的 45 度斜向仰衝構圖，戰鬥機機頭直指畫面右上角，象徵蒸蒸日上與突破天際的凌雲御風氣魄；後燃器噴出的高溫橙紅尾焰與高空冰藍天空形成極致的冷暖互補色對抗；機翼上緣凝結的白色音爆環創造出無與倫比的速度衝擊。")

    add_callout_box(
        title="案例四：空軍戰機穿雲破霧捍衛領空海報",
        model_info="Midjourney v6.1 / SDXL",
        ar_info="--ar 2:3",
        pos_prompt="Dynamic and electrifying aviation art poster celebrating the ROC Air Force. A modern supersonic multirole fighter jet roaring upwards at a dramatic 45-degree angle, piercing through thick atmospheric clouds into clear high-altitude skies. The aircraft is executing a high-G transonic pull, creating an iconic white aerodynamic condensation vapor cone around the fuselage and wingtips. Dual afterburners blazing with intense glowing orange-blue thermal exhaust rings. Gleaming metallic gray airframe catching brilliant sunset backlighting, sharp edge highlight along the canopy and delta wings. Cinematic golden and azure color grade, deep blue stratosphere above contrasting with golden illuminated cloud tops below. The upper-left quadrant has clean, smooth deep sky for the Air Force wing badge and bold typographic title. Shot on high-speed telephoto aviation camera, 1/4000s shutter speed, photorealistic, 8k, awe-inspiring aerial dominance --ar 2:3 --v 6.1",
        neg_prompt="propeller plane, retro biplane, UFO, crashed plane, distorted wings, asymmetrical twin cockpits, blurry, video game graphics, low resolution, messy smoke trails",
        modifiers_analysis="`Transonic pull creating condensation vapor cone` 產生標誌性音爆錐視覺爆點；`afterburners blazing with orange-blue thermal exhaust` 創造冷暖色對比；`45-degree angle upwards` 賦予昂揚向上的作戰鬥志。",
        design_notes="印製於聯隊隊史館與大門燈箱海報。左上角深天藍區植入空軍軍徽與大標「翱翔天際・空防不退」，右下角配置「忠勇軍風・凌雲御風」精神印信標誌。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：戰機機翼周圍環繞的圓錐形蒸氣環極為震撼，機身座艙罩反光通透逼真。左上方深藍色平滑的高空背景為大標題文字提供了極度舒適的閱讀對比，如圖 3-4 所示。")

    add_image_figure("fig_case4_airforce.png", "圖 3-4：案例四「空軍戰機翱翔捍衛領空」精神海報視覺構圖與排版示意圖")

    # CASE 5
    doc.add_heading("3.5 案例五：國軍軍民一心、防救災愛民紀實海報（工兵馳援地方）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：每當台灣面臨颱風侵襲、土石流災害或疫情威脅，國軍工兵、化學兵與各戰區官兵「聞汛而動、苦民所苦」，第一時間深入災區協助鄉親清淤、搶通橋樑與消毒環境。此類愛民紀實文宣旨在加深「軍愛民、民敬軍」的魚水深情。海報主題設定為滿身泥濘的年輕工兵官兵，溫柔攙扶受災長者穿過積水殘磚，展現最溫暖堅實的守護力量。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：捨棄冷酷肅殺的戰鬥色調，轉為採用人性溫暖的大地色與晨光暖調；採用人物特寫中景（Medium Shot），焦點緊扣官兵沾著泥土卻充滿關懷的手握住長者的雙手，淺景深（Shallow Depth of Field）虛化後方正在清理道路的鏟裝機，凸顯「愛民」核心情感。")

    add_callout_box(
        title="案例五：國軍軍民一心、防救災愛民紀實海報",
        model_info="Midjourney v6.1 / DALL-E 3",
        ar_info="--ar 3:4",
        pos_prompt="Heartwarming and touching documentary style humanitarian poster for the Armed Forces disaster relief operations. A compassionate Taiwanese Army combat engineer soldier wearing rolled-up digital camouflage uniform, muddy tactical boots and utility cap, gently assisting and supporting an elderly rural grandmother walking safely across a cleared village road after a storm. Mud splatters on the soldier's trousers showing hard work, warm and reassuring smile on the soldier's face, deep gratitude in the elderly woman's eyes. In the soft blurred background, Army engineering vehicles and other troops are diligently working to clear fallen debris. Gentle, comforting morning sunlight breaking through parted rain clouds, illuminating the scene with warm golden hope. Emotionally resonant color palette of earthy greens, warm timber, and hopeful light. Upper quarter of the image provides clean pale sky suitable for civilian-military solidarity headlines. Shot on Leica SL2 with 50mm f/1.4 Summilux lens, natural emotional expression, photojournalism masterpiece, Pulitzer prize winning composition --ar 3:4 --v 6.1 --style raw",
        neg_prompt="smiling creepily, guns, assault rifles, violence, war destruction, weeping despair, deformed hands, extra fingers, cartoonish, oversaturated, gloomy darkness",
        modifiers_analysis="`Compassionate Taiwanese combat engineer gently assisting` 定調溫情主題；`mud splatters showing hard work` 展現救災官兵不怕苦不怕難的辛勞細節；`Leica 50mm f/1.4 Summilux` 提供頂級人像散景。",
        design_notes="印製於鄉鎮公所宣傳欄與營區愛民成果展板（A1 直式）。主標題套印暖色黑體「軍民同心・守護家園每一刻」，底部印製「國軍永遠與國人站在一起」手寫體情感呼籲。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：畫面中官兵與鄉親互動的情感真摯動人，陽光灑落的微光賦予整張海報無盡的希望與正向能量。如下圖 3-5 所示，是各戰區發布救災成果與軍民關係維護時的絕佳範例。")

    add_image_figure("fig_case5_disaster_relief.png", "圖 3-5：案例五「國軍防救災愛民紀實」形象海報視覺構圖與排版示意圖")

    # CASE 6
    doc.add_heading("3.6 案例六：九三軍人節官兵楷模榮譽表揚大會主視覺海報", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：每年「九三軍人節」是國軍最高榮譽盛會，各軍種與國防部均會隆重召開慶祝大會，公開表揚「國軍楷模、模範團體主官、敬軍模範」。大會禮堂正門口、大廳簽到處及頒獎舞台兩側，皆需樹立極具莊嚴感、崇高榮耀與典範價值的超大型主視覺看板。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：採用嚴謹的「中央軸心對稱構圖（Central Symmetry）」，畫面特寫一尊筆挺身著大禮服的官兵胸膛，胸前佩掛著光芒四射的國軍各等勳獎章；聚光燈從頭頂打下（Studio Spotlight），金屬獎章折射出華麗的光芒；背景採用極致奢華穩重的暗紅與海軍深藍漸層，散發無可比擬的軍人榮譽。")

    add_callout_box(
        title="案例六：九三軍人節官兵楷模榮譽表揚主視覺",
        model_info="Midjourney v6.1 / DALL-E 3",
        ar_info="--ar 2:3",
        pos_prompt="Prestigious and solemn keynote visual poster celebrating ROC Armed Forces Day (September 3rd). A stately close-up of a distinguished Taiwanese military officer standing at rigorous attention in pristine dark navy formal dress uniform. On the chest, prestigious military medals, gold braided aiguillette, and honorable ribbon bars are meticulously pinned, catching a brilliant theatrical spotlight gleam. Flawless symmetry, heroic vertical posture, chin held high with unwavering dignity. Rich backdrop of deep ceremonial crimson transitioning into royal navy blue, with a subtle golden embossed national emblem watermark glowing softly in the background. Majestic golden light flare crossing the medals. Upper half maintains immaculate dark negative space designed specifically for formal event title and date typography. Masterpiece studio lighting, Hasselblad 120mm macro clarity, sharp fabric weave texture, solemn, honorable and majestic atmosphere, 8k resolution --ar 2:3 --v 6.1",
        neg_prompt="casual clothes, crooked medals, sloppy uniform, slouching posture, missing buttons, smiling, party confetti, cartoon, 3d render, noisy background, blurred badges",
        modifiers_analysis="`Formal dress uniform with prestigious military medals catching spotlight` 奠定大會莊嚴基調；`flawless symmetry` 強化崇高典範感；`rich backdrop of ceremonial crimson into royal navy blue` 營造國家級典禮排場。",
        design_notes="印製於國軍文藝活動中心大廳簽到主看板（寬 3 公尺 × 高 4.5 公尺）。主標題採用燙金特效「榮耀九三・向國軍守護者致敬」，下方排列活動日期「中華民國115年9月3日」。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：軍服布料纖維細緻，勳章上的紅藍白絲帶與金色金屬雕花極為考究，完美展現軍人以生命捍衛國家所換得的崇高榮譽。如圖 3-6 所示，中央上方寬廣的深藍陰影是置入活動大字之黃金區域。")

    add_image_figure("fig_case6_armed_forces_day.png", "圖 3-6：案例六「九三軍人節官兵楷模表揚大會」主視覺海報示意圖")

    # CASE 7
    doc.add_heading("3.7 案例七：國軍保防安全宣導與防諜警示海報（數位資訊盾牌）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：國軍保防安全處每年均定期辦理「保防宣教月」與「反情報防諜宣導」。基層部隊營區走廊、文宣看板與中山室，必須常態張貼防諜警語。傳統宣傳多為純字卡，警示效果有限。本案例旨在創作一張具備現代冷峻科技感、結合「資安即國安・防諜滴水不漏」意象的高對比警示海報。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：色彩採用「新黑白科技冷調（Film Noir & Cyber Slate）」，深灰、石墨黑與冷青色營造嚴肅緊迫感；中央以一具晶瑩剔透、散發幾何脈衝微光的「數位國防護盾（Digital Shield）」封鎖住潛在的紅色威脅代碼；強烈的警示紅與高警戒黃色作為關鍵字的撞色突刺，瞬間攫取官兵眼球。")

    add_callout_box(
        title="案例七：國軍保防安全與防諜肅諜宣導海報",
        model_info="Midjourney v6.1 / SDXL",
        ar_info="--ar 2:3",
        pos_prompt="Striking high-contrast modern counter-espionage and cybersecurity awareness poster for the Armed Forces. Conceptual composition featuring a formidable, glowing crystalline digital energy shield engraved with a geometric national crest, creating an impenetrable defense barrier against crimson data corruption streams in cyberspace. In the dark background, a resolute silhouette of a vigilant soldier standing guard before an advanced digital radar defense network. Cyber-noir aesthetic: deep obsidian blacks, slate grays, cold cobalt cyan with stark warning crimson accents. Taut and suspenseful atmosphere emphasizing loyalty, secrecy and national security. Minimalist design philosophy with vast dark negative space across the upper half of the frame specifically designed for emergency reporting hotlines and bold security slogan typography. Octane 3D render meets conceptual graphic design, hyper-clean vector lines combined with photorealistic glass textures, 8k resolution --ar 2:3 --v 6.1",
        neg_prompt="cute, funny, messy code text, cluttered circuit board, pirate skull, messy graffiti, illegible symbols, bright cheerful colors, cartoon, blurry, low resolution",
        modifiers_analysis="`Cyber-noir aesthetic` 塑造高度警覺之保防氛圍；`glowing crystalline digital energy shield` 將抽象的「保防鐵壁」具象化；`stark warning crimson accents` 創造強烈危機感。",
        design_notes="印製於各營區大門衛哨所與通資電作戰中心走廊。頂部套印「保密防諜・密不透風護家邦」高對比白字；底部以黃底黑字明顯標註「保防安全檢舉專線：0800-000-078」。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：護盾的發光邊緣與幾何紋路具備前衛的科技感，將傳統枯燥的保防警語轉化為宛如電影大片般的資安保衛戰視覺，大幅提高年輕弟兄駐足閱讀的意願，如圖 3-7 所示。")

    add_image_figure("fig_case7_security.png", "圖 3-7：案例七「保防安全宣導與防諜肅諜」警示海報視覺構圖示意圖")

    # CASE 8
    doc.add_heading("3.8 案例八：後備軍人教育召集訓練文宣海報（就地動員精實戰技）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：隨著國防部深化推動「常後一體」與「就地動員、就地防衛」之後備戰力改革，新制教召（14天精實訓練）成為社會矚目焦點。後備指揮部與各地區後備旅需要製作向後備袍澤致敬、強調「保鄉、保土、保家園」之動員紀實海報，展現後備軍人迅速重披戰袍之精熟戰技。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：採用荷蘭國家地理攝影風格的真實顆粒紀實風（Raw Documentary）；特寫後備戰士在戰術行軍訓練中額頭淌下的真實汗水、鋼盔繫帶的磨損紋理以及緊握步槍的長繭雙手；背景為鄉土田野防禦陣地，強化「保家衛土」的土地連結感。")

    add_callout_box(
        title="案例八：後備軍人教育召集精實訓練海報",
        model_info="Midjourney v6.1 / DALL-E 3",
        ar_info="--ar 3:4",
        pos_prompt="Authentic and gritty documentary military poster honoring Taiwanese army reservist mobilization training. Intense macro portrait of a mature, determined Taiwanese reservist soldier in modern digital camouflage gear and tactical vest, participating in rigorous outdoor tactical field drills. Real beads of sweat rolling down his weathered cheek, dirt and grease smudges on his jawline showing honest dedication, sharp focused gaze peering through iron sights. In the background, squad mates in tactical formation advancing across Taiwanese rural farmland defense perimeter under overcast skies. Natural authentic color grade, desaturated tactical greens, earthy clay tones, high dynamic range capturing every thread of the uniform weave. Ample quiet space at the top of the frame for reservist mobilization slogans. Shot on Canon EOS R5 with RF 85mm f/1.2L lens at f/2.0, razor-sharp focus on the eye, cinematic documentary realism, Pulitzer-style photography, 8k --ar 3:4 --v 6.1 --style raw",
        neg_prompt="fashion model face, clean flawless skin, smiling, makeup, airbrushed, fantasy soldier, futuristic laser weapons, deformed fingers, extra guns, cartoon, 3d CGI",
        modifiers_analysis="`Real beads of sweat rolling down weathered cheek` 打破擺拍假象，塑造精實流汗的男子氣概；`Taiwanese rural farmland defense perimeter` 確立就地守護鄉里的動員核心價值。",
        design_notes="印製於各地區後備指揮部服務台與教召報到處（全開海報）。上方套印「召之即來・來之能戰——就地動員保家邦」魏碑粗體大字；底部刊登後備軍人就業輔導與福利條例諮詢。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：生成之特寫面部細節極其生動，毛孔與汗水在自然天光下極富質感，將後備弟兄卸下便服、重新拿起鋼槍保衛妻兒老小的崇高使命感刻劃得淋漓盡致，如圖 3-8 所示。")

    add_image_figure("fig_case8_reservist.png", "圖 3-8：案例八「後備軍人教育召集訓練」精實戰技海報視覺構圖示意圖")

    # CASE 9
    doc.add_heading("3.9 案例九：國軍心理衛生心輔關懷宣導海報（溫馨手繪心連心）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：部隊官兵身處高壓封閉訓練環境，心理健康與防範自我傷害是各級政戰心輔官兵重中之重的業務。心輔海報如果依舊使用冷冰冰的教條或剛硬的軍事武器，只會加深心理防線的隔閡。本案例顛覆傳統剛硬風格，改採治癒系「溫暖水彩插畫風（Warm Watercolor & Pastel Vector）」，營造「打開心窗・傾聽同行」的溫馨氛圍。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：風格由寫實攝影切換為柔和水彩渲染（Watercolor Wash）；畫面呈現一雙身著迷彩袖口的溫暖雙手，小心翼翼地捧起一株嫩綠發芽的小樹苗，晨曦柔光從葉縫中穿透；色彩以柔和粉綠、暖米黃與天空淺藍為主，撫平官兵緊繃焦慮的神經。")

    add_callout_box(
        title="案例九：國軍心理衛生推廣與心輔關懷宣導海報",
        model_info="Midjourney v6.1 / DALL-E 3",
        ar_info="--ar 3:4",
        pos_prompt="Gentle, uplifting, and soothing mental health awareness poster designed for the military community. A warm and artistic watercolor illustration depicting a soldier's hands wearing soft camo cuffs, gently cupping and nurturing a tender green sprouting seedling of hope. Soft golden morning sun rays filtering through peaceful clouds, casting a delicate warm glow. In the backdrop, subtle watercolor landscape of tranquil rolling green hills and a gentle flying dove symbolizing peace and healing. Calming pastel color palette: soft sage green, warm cream yellow, serene sky blue, and delicate terracotta. Minimalist and spacious composition with abundant airy space at the top and bottom for supportive mental wellness helpline typography and quotes. Clean vector meets organic hand-painted watercolor textures, therapeutic, comforting, empathetic and hope-filled mood, high resolution --ar 3:4 --v 6.1",
        neg_prompt="dark, depressing, weeping, blood, weapons, aggressive combat gear, sharp jagged lines, high contrast scary shadows, clutter, neon colors, horror, photorealistic faces",
        modifiers_analysis="`Soothing watercolor illustration` 徹底卸下武裝防禦感；`hands gently cupping a seedling of hope` 象徵心靈復甦與同袍關懷；`calming pastel color palette` 具備臨床心理學舒壓之療癒效果。",
        design_notes="印製於營區連級中山室、心輔預約會談室走廊。採用親和力強之圓體字套印「打開心窗・心心相繫迎向陽光」，下方顯眼保留「國軍心理衛生中心 24 小時關懷諮詢專線：1985」。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：水彩紋理邊緣渲染柔順，充滿了人文溫馨色彩，能有效引導遭遇心理挫折或生活適應不良的官兵主動尋求協助，是部隊推廣生命教育與同儕互助的最佳文宣媒介，如圖 3-9 所示。")

    add_image_figure("fig_case9_mental_health.png", "圖 3-9：案例九「國軍心理衛生心輔關懷」溫馨手繪海報視覺構圖示意圖")

    # CASE 10
    doc.add_heading("3.10 案例十：全民國防教育「營區開放日」大型宣傳海報（彩煙衝場）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：每年國防部在各空軍基地、海軍軍港或陸軍營區舉辦之「國防知性之旅・營區開放活動」，動輒吸引數十萬民眾扶老攜幼熱情參與。行政業務宣傳組需印製數萬份捷運燈箱、公車站廣告與大型入口導覽海報。主題設定為空軍雷虎特技小組以標誌性的藍、白、紅三色彩煙在蔚藍天空劃出壯麗彩虹，地面上各軍種公仔吉祥物與手持國旗的興奮孩童歡樂互動。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：採用色彩飽和度極高的「嘉年華熱鬧全景構圖（Carnival Panorama）」；利用三色彩煙作為畫面強大的弧形引導線，貫穿整個海報；前景配置低角度仰望的孩童笑臉與國旗，建立「全民國防、代代相傳」的歡樂節慶氣氛。")

    add_callout_box(
        title="案例十：全民國防教育營區開放大活動文宣海報",
        model_info="Midjourney v6.1 / DALL-E 3",
        ar_info="--ar 2:3",
        pos_prompt="Vibrant, joyful, and festive grand poster for the National Defense Education Open Camp Day carnival. High in the dazzling sunny blue sky, the aerobatic demonstration team performs a precision flyover, trailing spectacular vivid red, white, and blue colored smoke trails curving gracefully across the horizon. On the open airfield tarmac in the lower foreground, excited Taiwanese children and happy families holding small national flags wave enthusiastically toward the sky. Static displays of military helicopters and modern tanks line the festive perimeter with colorful banners and balloons. Bright, joyful, high-saturation color palette with brilliant daylight. Grand panoramic perspective capturing the lively harmony between military forces and civilian families. Upper third maintains clean open blue sky framed by smoke arches, perfectly tailored for event headline and schedule details. Commercial poster photography masterpiece, razor-sharp details, festive and inspiring atmosphere --ar 2:3 --v 6.1",
        neg_prompt="war destruction, grim faces, crying children, weapons firing, battlefield gore, rainy overcast gloom, distorted airplanes, blurry crowds, low resolution",
        modifiers_analysis="`Vivid red, white, blue colored smoke trails curving across horizon` 打造極具標識性的雷虎彩煙；`excited children waving small national flags` 點題全民國防；`high-saturation daylight` 營造闔家歡樂節慶感。",
        design_notes="印製於高鐵站、捷運站燈箱海報與活動導覽摺頁。中央上方套印活潑圓體「知國防・愛國防  營區開放嘉年華」，下方整齊排列接駁專車、參觀入營身分證件查驗須知。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：彩煙弧線色彩飽滿，人群表情生動活潑，天空留白區完美被三色彩煙自然框住，形成天然的海報標題展示框，極具商業大展宣傳質感，如圖 3-10 所示。")

    add_image_figure("fig_case10_open_day.png", "圖 3-10：案例十「全民國防教育營區開放日」嘉年華海報視覺構圖示意圖")

    # CASE 11 (Bonus)
    doc.add_heading("3.11 案例十一：國防自主科技研發與軍事特展主視覺海報（無人戰力）", level=2)
    p = doc.add_paragraph()
    p.add_run("【一、業務情境與文宣任務說明】：國家中山科學研究院（中科院）與國防部常態性舉辦「國防自主與先進科技研發特展」，向國人展現國造國艦國造、新一代無人偵打一體機、野戰防空相列雷達之創新成就。此類特展海報講求極致的「高科技感（High-Tech Aesthetic）」與「未來防衛架構」。")

    p = doc.add_paragraph()
    p.add_run("【二、美工理論應用點】：採用未來賽博科技藍與全息投影效果（Holographic Projection & Cyber Grid）；一架外型流線俐落的國造匿蹤無人機在夜空中滑翔，機體周圍環繞著立體戰術數據鏈（Tactical Data Link）與三維等高線掃描網格，展現「科技強軍、智慧防禦」的前瞻願景。")

    add_callout_box(
        title="案例十一：國防自主科技研發與軍事特展海報",
        model_info="Midjourney v6.1 / SDXL",
        ar_info="--ar 2:3",
        pos_prompt="Futuristic and high-tech keynote exhibition poster showcasing indigenous defense technology and defense autonomy. Sleek, stealthy unmanned combat aerial vehicle (UCAV) soaring gracefully through a deep midnight blue cybernetic sky. The drone is surrounded by glowing holographic tactical telemetry interfaces, 3D radar wireframes, and luminous digital data link nodes connecting defense networks. Clean aerodynamic composite carbon-fiber body reflecting subtle neon cyan and electric gold ambient accents. In the distant background, high-tech radar domes and coastal surveillance antennas stand proudly on mountain crests. Imposing minimalist aesthetic, deep abyss blue and graphite black canvas with crisp typography copy space spanning the top and bottom. Cinema 4D and Octane sci-fi visualization style, ultra-sharp vector contours, 8k resolution --ar 2:3 --v 6.1",
        neg_prompt="messy wires, fantasy alien craft, steampunk, retro propeller, blurry, low resolution, cheap plastic, cluttered explosion effects",
        modifiers_analysis="`Holographic tactical telemetry and 3D radar wireframes` 突顯無人載具與現代化數據鏈科技；`sleek stealth UCAV soaring` 傳遞國防自主研發能量之非凡成就。",
        design_notes="印製於世貿軍事展覽會場門口大型燈箱背板。上方套印「國防自主・科技強軍展新猷」，底部置入國防部中科院主辦標誌及科研論壇場次時間表。"
    )

    p = doc.add_paragraph()
    p.add_run("【三、生成成果與後製排版解析】：全息投影科技線條細密精確，充滿現代國防科技的高級質感，如圖 3-11 所示。")

    add_image_figure("fig_case11_defense_tech.png", "圖 3-11：案例十一「國防自主科技研發與裝備特展」主視覺海報示意圖")

    # ==========================================
    # 9. CHAPTER 4: 電腦操作實務流程與大圖海報輸出指引
    # ==========================================
    doc.add_heading("第肆章：電腦操作實務流程與大圖海報輸出指引", level=1)

    p = doc.add_paragraph()
    p.add_run("撰寫出精湛的提示詞只是成功的一半，對於身處行政崗位的軍職學員而言，更關鍵的是「如何在電腦前一步步操作、排解生圖瑕疵、將圖檔無損放大，並在排版軟體中套印標題，最終送交合格印刷」。本章將帶領學員走完這套不可或缺的電腦操作實戰手續。")

    doc.add_heading("4.1 提示詞輸入與生成平台電腦操作步驟（Step-by-Step）", level=2)
    p = doc.add_paragraph()
    p.add_run("以最廣泛使用的兩大生成工作流為例，其標準電腦操作指引如下：")

    steps_mj = [
        ("步驟一：開啟工作視窗與呼叫指令", "在電腦瀏覽器或獨立客戶端中登入 Midjourney 專用伺服器頻道，在對話框中輸入斜線指令 `/imagine`，此時系統會自動彈出 `prompt:` 提示詞輸入框。"),
        ("步驟二：依序貼入提示詞五大模組", "將本手冊第參章整理之正向提示詞貼入框中，確認包含了主體、光影、相機參數及畫幅比例參數（如 `--ar 2:3` 或 `--ar 3:4`）。按下 Enter 發送運算。"),
        ("步驟三：觀察四格預覽矩陣 (Grid Review)", "等待約 30 至 60 秒後，AI 會生成四張編號分別為 1（左上）、2（右上）、3（左下）、4（右下）之候選低解析度預覽圖。"),
        ("步驟四：執行微調或單張放大", "若第 2 張最滿意但微細節需調整，點擊下方按鈕 `V2`（Make Variations）進行細微變化演算；若完全滿意，直接點擊 `U2`（Upscale 2）將該張圖片提取出來，並點擊右鍵「另存圖片」為 PNG 高畫質原檔。")
    ]
    for s_title, s_desc in steps_mj:
        p_s = doc.add_paragraph()
        p_s.paragraph_format.left_indent = Inches(0.2)
        r_st = p_s.add_run(f"【工作流 A：Midjourney 雲端操作】{s_title}：")
        r_st.bold = True
        r_st.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_s.add_run(s_desc)

    p_b_steps = doc.add_paragraph()
    p_b_steps.paragraph_format.left_indent = Inches(0.2)
    r_bt = p_b_steps.add_run("【工作流 B：公務電腦免安裝 Bing/Copilot 簡易生圖】：")
    r_bt.bold = True
    r_bt.font.color.rgb = RGBColor(0x2D, 0x5A, 0x27)
    p_b_steps.add_run("若行政電腦無法安裝特定軟體，可直接使用微軟 Edge 瀏覽器進入 Bing Image Creator。雖然該平台預設輸出 1:1 正方形圖片，但可透過提示詞強制加入「直式海報構圖，兩側預留大面積純色留白」，下載後再利用裁切工具截取所需的 2:3 海報核心區域。")

    doc.add_heading("4.2 局部重繪 (Inpainting) 與多指、裝備瑕疵修復技巧", level=2)
    p = doc.add_paragraph()
    p.add_run("AI 繪圖最大的天然罩門在於「手部骨骼結構」與「複雜槍械零件」的解構失真。官兵手部偶爾會出現 6 根手指、槍身雙槍管或軍階徽章左右不對稱。遇到上述瑕疵時，切勿輕易放棄整張優秀的構圖，應採用「局部重繪（Inpainting / Vary Region）」技術修復：")

    repairs = [
        ("使用筆刷精準塗抹遮罩 (Masking)：", "在 Midjourney 點擊 `Vary (Region)` 或在 Stable Diffusion WebUI 切換至 `Inpaint` 頁籤。使用半透明畫筆，僅塗抹出問題的手部或槍栓區域，周邊背景與面部完全鎖定不塗抹。"),
        ("修改局部專屬提示詞 (Targeted Prompt)：", "塗抹完成後，將原本漫長的海報提示詞清空，僅輸入欲修正部位的精確描述，例如針對手部輸入：`natural anatomical human hand, 5 fingers, gripping tactical rifle firmly, clean knuckles`；針對軍帽徽章輸入：`symmetrical polished brass military cap badge`。"),
        ("降噪強度 (Denoising Strength) 設定指南：", "若使用 SD WebUI，將 Denoising Strength 設在 `0.45 ~ 0.65` 之間。過低（<0.3）無法消除畸變多指；過高（>0.8）則會重新生成完全走樣的新手勢，破壞整體協調。")
    ]
    for r_title, r_desc in repairs:
        p_r = doc.add_paragraph()
        p_r.paragraph_format.left_indent = Inches(0.2)
        r_rt = p_r.add_run(r_title)
        r_rt.bold = True
        r_rt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_r.add_run(r_desc)

    doc.add_heading("4.3 AI 高畫質放大技術：從 72 DPI 躍升印刷標準 300 DPI", level=2)
    p = doc.add_paragraph()
    p.add_run("這是決定海報能否成功輸出的「生死關卡」！絕大多數 AI 平台生成的原始圖片解析度僅為 1024 × 1536 像素左右（螢幕顯示 72 ~ 96 DPI）。若直接將這張圖片送交輸出中心印製全開（B1: 72.8 × 103 公分）大海報，換算成印刷實體解析度僅剩不到 35 DPI，印出來後人物面孔模糊成團、鋼盔與迷彩邊緣布滿馬賽克鋸齒，完全無法張貼。")

    p = doc.add_paragraph()
    p.add_run("【解決方案：開源離線超解析度工具 Upscayl】：本手冊極力推薦基層行政官兵安裝免付費、無版權疑慮、且可完全「斷網離線運行」的開源工具 Upscayl（基於 Real-ESRGAN 神經網絡架構）。操作步驟如下：\n1. 打開 Upscayl，將修好的 AI 原圖拖入軟體視窗。\n2. 在「Model」選單中選擇 `Digital Art` 或 `General Photo (Fast)`。\n3. 在放大倍率選單中勾選 `4X` 甚至 `8X (Double Upscale)`。\n4. 點擊「Upscayl」進行批次神經運算。短短 2 分鐘內，原始圖檔即可躍升為 8192 × 12288 像素（突破 1 億畫素！），精準滿足 300 DPI 超高清實體印刷標準！")

    add_image_figure("fig_upscaling.png", "圖 4-1：AI 生成圖原生解析度與超解析度放大 (300 DPI) 印刷品質比對圖", width=Inches(6.0))

    # Table 4-1
    t41_headers = ["常用文宣海報規格", "實體裁切尺寸 (mm)", "300 DPI 所需像素總量", "AI 輸出處理策略"]
    t41_rows = [
        ["對開海報 (A1)", "594 × 841 mm", "7016 × 9933 像素 (約 7000 萬像素)", "AI 原圖 (1024×1536) 經 Upscayl 放大 6 倍後套印"],
        ["全開海報 (B1)", "728 × 1030 mm", "8598 × 12165 像素 (約 1 億像素)", "AI 原圖經 Upscayl 放大 8 倍 (Double Upscale)"],
        ["戶外大型展架帆布", "900 × 1800 mm", "視距大於 1.5 米，需 150 DPI (5315 × 10630)", "經 4 倍放大即可滿足大型展架與會堂背板輸出需求"],
        ["數位電子看板 / 臉書大圖", "1080 × 1920 像素 (直式)", "1080 × 1920 像素 (螢幕 72 DPI)", "無需放大，直接以原圖裁切至 9:16 後製套印發布"]
    ]
    add_styled_table(t41_headers, t41_rows, [Inches(1.8), Inches(1.6), Inches(1.8), Inches(1.3)])

    doc.add_heading("4.4 大海報後期合成與文字套印實戰（Photopea / Photoshop）", level=2)
    p = doc.add_paragraph()
    p.add_run("完成底圖超解析度放大後，進入最後的排版合成階段。無論使用 Adobe Photoshop 或公務電腦免安裝的網頁版 Photopea（www.photopea.com），皆須遵循以下標準工序：")

    post_steps = [
        ("工序一：建立含出血邊的海報畫布 (Bleed Setup)", "新建檔案時，寬高必須在成品尺寸外「四邊各加 3mm 出血邊」。例如 A1 成品為 594 × 841 mm，建立畫布時應設為 600 × 847 mm，解析度設定為 300 像素/英吋（DPI）。出血區用於印刷廠裁刀裁切，防止裁切偏差露白。"),
        ("工序二：拖入 AI 底圖並調整色階與對比", "將放大後的 AI 背景圖置入畫布底層，適度縮放至填滿整個出血區。新增「曲線 (Curves)」調整圖層，稍微加深暗部並提亮金黃輪廓光，使畫面立體感更加飽滿。"),
        ("工序三：文字圖層規劃與套用圖層樣式", "使用文字工具在頂部留白區鍵入大標題。為防止文字被背景微光干擾，雙擊文字圖層開啟「圖層樣式」，加入「細微陰影 (Drop Shadow: 角度 90°, 距離 5px, 尺寸 10px)」或「1~2px 深色描邊 (Stroke)」，使軍威字體銳利浮現。"),
        ("工序四：置入高解析國軍軍徽與矢量徽飾", "置入單位官方軍徽向量檔（AI 或透明背景 PNG）。嚴禁隨意拉伸變形軍徽比例，務必按住 Shift 鍵等比例縮放，並置於標題上方或底部公務資訊列中央。")
    ]
    for p_title, p_desc in post_steps:
        p_p = doc.add_paragraph()
        p_p.paragraph_format.left_indent = Inches(0.2)
        r_pt = p_p.add_run(p_title)
        r_pt.bold = True
        r_pt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_p.add_run(p_desc)

    doc.add_heading("4.5 印刷色彩管理：RGB 轉 CMYK 校色避坑指南", level=2)
    p = doc.add_paragraph()
    p.add_run("許多行政同仁在電腦螢幕上看到的 AI 海報鮮豔奪目，送印刷廠印出後卻發現顏色「暗沉灰濁、螢光綠變成土黃色、黑色字體模糊重影」。這是由於「螢幕色域 (RGB)」與「油墨印刷色域 (CMYK)」之間的色彩空間差異所致。印刷前必須掌握兩大校色要訣：")

    color_tips = [
        ("色彩模式轉換設定：", "在 Photoshop 點選 `影像 → 模式 → CMYK 色彩`。在彈出的色彩設定中，選擇適合台灣地區商業印刷的 `Japan Color 2001 Coated` 描述檔。轉換後，在螢幕上檢查亮橙色與天藍色是否有嚴重灰濁，必要時以「色相/飽和度」遮罩稍微調高受影響色塊的明度。"),
        ("文字防重影：絕對設定單色黑 (K:100%)：", "海報上的小字公務說明、電話號碼與網址，若使用自動轉換後的「四色黑（C:75 M:68 Y:67 K:90）」，印刷滾筒在高速套印時若有微米偏差，文字邊緣就會產生紅藍重影，嚴重模糊！行政人員務必手動將所有小字色彩設定為「單色黑」：`C:0, M:0, Y:0, K:100`，確保文字字字清晰如刀削。")
    ]
    for c_title, c_desc in color_tips:
        p_c = doc.add_paragraph()
        p_c.paragraph_format.left_indent = Inches(0.2)
        r_ct = p_c.add_run(c_title)
        r_ct.bold = True
        r_ct.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_c.add_run(c_desc)

    # ==========================================
    # 10. CHAPTER 5: 常見問題排解與軍事文宣審查自我檢查清單
    # ==========================================
    doc.add_heading("第伍章：常見問題排解與軍事文宣審查自我檢查清單", level=1)

    p = doc.add_paragraph()
    p.add_run("在基層文宣實務中，遇到生成不如預期或臨場突發狀況在所難免。本章歸納了最常見的五大疑難雜症解法，並制定了一套權威的「國軍文宣品出刊前五道自我審查清單」，協助行政同仁避開所有行政與保防地雷。")

    doc.add_heading("5.1 提示詞失效或裝備變形五大救急方案", level=2)
    p = doc.add_paragraph()
    p.add_run("當 AI 無法精確理解提示詞或生成結果屢屢變形時，可採取以下五大調校策略：")

    troubles = [
        ("策略一：提示詞權重調節 (Weighting)：", "在 Midjourney 中使用雙冒號 `::` 賦予權重（如 `Taiwanese digital camouflage uniform::2  sunset sky::1`）；在 SD WebUI 中使用小括號 `(digital camo uniform:1.3)`，強迫 AI 將注意力集中於核心軍用裝備。"),
        ("策略二：固定亂數種子碼 (Seed Locking)：", "若某一次生成的官兵姿態與光影非常滿意，但只想微調帽子上的徽章，務必記錄該次運算的 `Seed` 數值（在 Midjourney 傳送信封 emoji ✉ 給機器人以獲取 Seed）。在後續提示詞中加上 `--seed [數值]`，鎖定主構圖後進行微幅修正。"),
        ("策略三：圖生圖精準姿態引導 (Image-to-Image / ControlNet)：", "若文字無法精準描述戰術持槍跪姿，可在營區內請同袍穿著迷彩服拍攝一張正確姿態的示範照片，去除背景後上傳至 AI 平台作為參考圖（Image Prompt），並搭配提示詞生成，徹底杜絕骨骼畸變。"),
        ("策略四：由大到小拆分提示詞 (Prompt Decomposition)：", "避免在同一句提示詞中同時要求「五架戰機在天空、十位傘兵在跳傘、三艘軍艦在海面、十輛戰車在沙灘」。要素過多必然導致 AI 崩潰。應精簡主體，專注於「單一核心主角 + 乾淨背景」，其餘次要元素由後製排版合成。"),
        ("策略五：善用同義詞與具體材質替換抽象讚美詞：", "避免使用 `super cool`, `awesome`, `very powerful` 等無意義形容詞，替換為具體光學與材質術語，如 `matte ballistic Kevlar surface`, `reflective polycarbonate visor`, `sharp rim light`。")
    ]
    for t_title, t_desc in troubles:
        p_t = doc.add_paragraph()
        p_t.paragraph_format.left_indent = Inches(0.2)
        r_tt = p_t.add_run(t_title)
        r_tt.bold = True
        r_tt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        p_t.add_run(t_desc)

    doc.add_heading("5.2 國軍專用「文宣出刊前五道保防與法規安全審查清單」", level=2)
    p = doc.add_paragraph()
    p.add_run("海報印出成千上萬份後若發現保防違規或嚴重穿幫，其行政懲處與公信力損失無可估量。每一份由基層行政單位運用生成式 AI 輔助製作之文宣海報，在送印出刊前必須由承辦人、保防官、政戰主管逐一勾稽以下「五道審查防線」：")

    # Table 5-1
    t51_headers = ["審查防線關卡", "核心檢查要點與標準", "常犯錯誤態樣", "審查權責人員"]
    t51_rows = [
        ["第一道：保密安全審查", "畫面有無出現機敏涉密雷達、內部儀表、未公開軍品、陣地精確座標", "不慎將內部營區全景或未公開防空陣地照片餵給外部公網 AI 做圖生圖", "單位保防官 / 保防安全處"],
        ["第二道：軍紀禮節形象審查", "官兵鋼盔繫帶扣合、軍服徽章縫製位置、禮兵行禮手勢、儀態是否嚴整", "AI 畫出鋼盔反戴、軍禮服配搭便服鞋、六指敬禮、徽章左右顛倒穿幫", "基層政戰主任 / 輔導長"],
        ["第三道：著作權與法規審查", "提示詞有無直接盜用特定在世畫家名字、商業字體有無合法授權使用", "直接在海報上使用未經授權之商用黑體字形，導致國軍面臨侵權訴訟", "政戰文宣官 / 法務官"],
        ["第四道：標語文案精確審查", "招募電話、報名截止日、主辦單位名稱、國防政令口號文字是否 100% 正確", "將 1985 諮詢專線打錯號碼、國軍各級番號別字、年度民國年份算錯", "承辦行政官 / 業務主官"],
        ["第五道：印刷品質規格審查", "成品尺寸、300 DPI 解析度、四邊 3mm 出血邊、文字單色黑 (K100%) 校對", "未加出血導致切邊留白邊、未做超解析度放大導致大圖顆粒馬賽克模糊", "文宣美編承辦人 / 印刷廠技師"]
    ]
    add_styled_table(t51_headers, t51_rows, [Inches(1.5), Inches(2.2), Inches(1.6), Inches(1.2)])

    # ==========================================
    # 11. CHAPTER 6: 參考文獻與資料來源 (軍方資料及權威規範)
    # ==========================================
    doc.add_heading("第陸章：參考文獻與資料來源", level=1)

    p = doc.add_paragraph()
    p.add_run("本教學手冊於編撰過程中，全面徵引並深入考據了我國國防法令手冊、軍事新聞傳播指引、行政院數位科技政策及國際生成式 AI 權威文獻，確保全書理論嚴密、法規契合、實務可用。主要引用之參考來源詳列如下：")

    references = [
        ("【軍方官方手冊與準則】國防部政治作戰局", "《國軍政治作戰教範（文宣心戰篇）》，台北：國防部政治作戰局，民國111年修正版。為全手冊文宣主旨、宣教心理目標之最高遵循指導。"),
        ("【軍方官方手冊與準則】國防部保防安全處", "《國軍保防工作手冊》，台北：國防部保防安全處，民國112年版。作為第壹章與第伍章中嚴禁涉密提示詞、裝備保密與資安鐵律之法規依據。"),
        ("【軍方官方手冊與準則】國防部文宣心戰處", "《國軍各級部隊文宣品編印與發行審查作業要領》，台北：政治作戰局文宣心戰處，民國113年修訂。規範文宣品發行權責、版權標註與審查程序。"),
        ("【軍方新聞媒體規範】青年日報社與軍事新聞通訊社", "《國軍軍事新聞傳播與平面視覺設計工作手冊》，台北：青年日報社，民國114年版。提供國軍三軍標準色、徽飾向量應用與新聞攝影美學指引。"),
        ("【軍方官方手冊與準則】全民防衛動員署", "《全民國防教育宣導規劃與文宣教材編製指引》，台北：國防部全民防衛動員署，民國114年版。作為營區開放日與後備軍人動員文宣之標準依據。"),
        ("【政府數位政策與生成式 AI 指引】行政院", "《行政院及所屬機關（構）使用生成式AI參考指引》，台北：行政院國家資通安全研究院，中華民國112年8月頒布（114年最新修正修訂版）。本手冊公務機敏資料不得上傳外部 AI 平台之法遵來源。"),
        ("【軍種文化與兵科服制】國防部參謀本部人事參謀次長室", "《陸海空軍服制條例與配件佩戴圖說手冊》，台北：國防部，民國113年版。用於比對與修復 AI 生成圖中軍服、軍階、勳表佩戴之精確性。"),
        ("【人工智慧技術與提示詞工程】Stability AI Research Team", "Stability AI (2024). SDXL: Improving Latent Diffusion Models for High-Resolution Image Synthesis. Stability AI Technical Publications."),
        ("【人工智慧技術與提示詞工程】Midjourney Inc.", "Midjourney User Documentation & Style Reference System Guide (v6.1 Release Notes), 2024."),
        ("【色彩管理與印刷技術標準】ISO 國際標準化組織", "ISO 12647-2:2013 Graphic technology — Process control for the production of half-tone colour separations, proof and production prints. 國際印刷色彩標準。"),
        ("【平面設計與視覺心理學】Robin Williams", "The Non-Designer's Design Book (4th Edition). Peachpit Press. 本手冊親密性、對齊、重複、對比四大設計原則之學術出處。")
    ]

    for ref_tag, ref_desc in references:
        p_ref = doc.add_paragraph()
        p_ref.paragraph_format.left_indent = Inches(0.3)
        p_ref.paragraph_format.space_after = Pt(4)
        r_tag = p_ref.add_run(f"• {ref_tag}：")
        r_tag.bold = True
        r_tag.font.size = Pt(10)
        r_tag.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        r_desc = p_ref.add_run(ref_desc)
        r_desc.font.size = Pt(9.5)
        r_desc.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    # Save document
    doc.save(DOC_NAME)
    print(f"Document saved successfully as: {DOC_NAME}")

if __name__ == "__main__":
    create_document()
