# -*- coding: utf-8 -*-
"""
Generate professional preview figures for the Armed Forces AI Poster Guide.
"""
import os
from PIL import Image, ImageDraw, ImageFont

ASSETS_DIR = "assets"
os.makedirs(ASSETS_DIR, exist_ok=True)

FONT_PATH_BOLD = r"C:\Windows\Fonts\msjhbd.ttc"
FONT_PATH_REG = r"C:\Windows\Fonts\msjh.ttc"

def get_font(size, bold=False):
    path = FONT_PATH_BOLD if bold else FONT_PATH_REG
    try:
        return ImageFont.truetype(path, size)
    except:
        return ImageFont.load_default()

def draw_header_bar(draw, w, title, subtitle="", bg_color=(27, 54, 93)):
    draw.rectangle([(0, 0), (w, 60)], fill=bg_color)
    f_title = get_font(24, bold=True)
    draw.text((20, 15), title, fill=(255, 255, 255), font=f_title)
    if subtitle:
        f_sub = get_font(14)
        draw.text((w - 280, 22), subtitle, fill=(210, 225, 245), font=f_sub)

def create_case_poster(filename, title, subtitle, theme_colors, slogan, composition_notes, callout_text):
    """
    Creates a simulated poster layout preview showing composition, negative space,
    visual hierarchy, and prompt realization.
    """
    w, h = 800, 1100
    img = Image.new("RGB", (w, h), color=(245, 247, 250))
    draw = ImageDraw.Draw(img)

    # 1. Top banner / classification
    draw.rectangle([(0, 0), (w, 35)], fill=(20, 35, 60))
    f_sec = get_font(13, bold=True)
    draw.text((25, 8), "全民國防文宣範例 ｜ 內部教育訓練專用", fill=(200, 220, 240), font=f_sec)
    draw.text((w - 180, 8), "機密等級：公開", fill=(180, 240, 180), font=f_sec)

    # 2. Main visual area (simulating 2:3 or 3:4 poster hero image)
    top_y = 50
    main_h = 620
    c_start, c_end = theme_colors

    # Draw gradient-like background for the visual area
    for y in range(top_y, top_y + main_h):
        ratio = (y - top_y) / main_h
        r = int(c_start[0] * (1 - ratio) + c_end[0] * ratio)
        g = int(c_start[1] * (1 - ratio) + c_end[1] * ratio)
        b = int(c_start[2] * (1 - ratio) + c_end[2] * ratio)
        draw.line([(30, y), (w - 30, y)], fill=(r, g, b))

    # Border for visual area
    draw.rectangle([(30, top_y), (w - 30, top_y + main_h)], outline=(180, 195, 215), width=2)

    # Simulated Hero Visual Content in Poster
    # Rule of thirds grid lines (subtle overlay)
    third_x1 = 30 + (w - 60) // 3
    third_x2 = 30 + 2 * (w - 60) // 3
    third_y1 = top_y + main_h // 3
    third_y2 = top_y + 2 * main_h // 3
    draw.line([(third_x1, top_y), (third_x1, top_y + main_h)], fill=(255, 255, 255, 80), width=1)
    draw.line([(third_x2, top_y), (third_x2, top_y + main_h)], fill=(255, 255, 255, 80), width=1)
    draw.line([(30, third_y1), (w - 30, third_y1)], fill=(255, 255, 255, 80), width=1)
    draw.line([(30, third_y2), (w - 30, third_y2)], fill=(255, 255, 255, 80), width=1)

    # Decorative visual silhouette / graphic badge in center-hero
    draw.ellipse([(w//2 - 120, top_y + 120), (w//2 + 120, top_y + 360)], outline=(255, 215, 0), width=3)
    draw.polygon([
        (w//2, top_y + 140),
        (w//2 + 100, top_y + 220),
        (w//2 + 65, top_y + 330),
        (w//2 - 65, top_y + 330),
        (w//2 - 100, top_y + 220)
    ], fill=None, outline=(255, 255, 255), width=2)

    # Negative Space indicator text
    f_badge = get_font(18, bold=True)
    draw.rectangle([(w//2 - 160, top_y + 40), (w//2 + 160, top_y + 85)], fill=(0, 0, 0, 160), outline=(255, 215, 0), width=1)
    draw.text((w//2 - 145, top_y + 50), "【AI 生成預留上方主視覺標題留白區】", fill=(255, 230, 150), font=get_font(14, bold=True))

    # Hero Poster Title overlay
    f_main_title = get_font(38, bold=True)
    draw.text((60, top_y + 100), title, fill=(255, 255, 255), font=f_main_title)

    f_slogan = get_font(22, bold=True)
    draw.rectangle([(60, top_y + 165), (w - 60, top_y + 205)], fill=(210, 35, 42))
    draw.text((75, top_y + 172), slogan, fill=(255, 255, 255), font=f_slogan)

    # Callout text inside image
    f_center = get_font(20, bold=True)
    draw.text((w//2 - 140, top_y + 240), f"★ {subtitle} ★", fill=(255, 240, 200), font=f_center)
    draw.text((w//2 - 160, top_y + 280), "（AI 生成之高張力主體與邊緣光效果）", fill=(220, 235, 255), font=get_font(15))

    # Bottom portion of visual: copy space
    draw.rectangle([(50, top_y + main_h - 110), (w - 50, top_y + main_h - 20)], fill=(10, 20, 35, 200))
    draw.text((70, top_y + main_h - 100), f"【排版應用說明】: {callout_text}", fill=(240, 240, 240), font=get_font(14))
    draw.text((70, top_y + main_h - 70), f"【構圖理論實踐】: {composition_notes}", fill=(180, 220, 255), font=get_font(13))
    draw.text((70, top_y + main_h - 45), "國防部政治作戰局 文宣心戰處 監製 / 青年日報社 協力製作", fill=(160, 180, 200), font=get_font(12))

    # 3. Lower Explanation Panel: Post-production & Printing Specifications
    panel_y = top_y + main_h + 20
    draw.rectangle([(30, panel_y), (w - 30, h - 30)], fill=(255, 255, 255), outline=(200, 210, 225), width=2)
    
    # Title of technical notes
    draw.rectangle([(30, panel_y), (w - 30, panel_y + 36)], fill=(40, 75, 120))
    draw.text((45, panel_y + 8), "海報後製合成與電腦排版印刷規範 (Poster Production Specs)", fill=(255, 255, 255), font=get_font(14, bold=True))

    specs = [
        ("建議成品尺寸", "全開海報 (B1: 728 × 1030 mm) / A1 海報 (594 × 841 mm)"),
        ("AI 生成原生比例", "--ar 2:3 或 --ar 3:4 (直式大構圖，預留 25% 頂端與底部文案安全區)"),
        ("輸出解析度需求", "印刷標準 300 DPI (透過 Upscayl 或 Topaz Gigapixel 放大至 8600 × 12200 像素)"),
        ("色彩管理設定", "原始生成 RGB (sRGB) -> 印刷端轉為 CMYK (Japan Color 2001 Coated) 避免溢色"),
        ("後製軟體建議", "Adobe Photoshop / Illustrator / Photopea (匯入 AI 底圖並套入國軍標準字與徽飾)")
    ]

    row_y = panel_y + 48
    for label, val in specs:
        draw.rectangle([(45, row_y), (180, row_y + 28)], fill=(235, 242, 250))
        draw.text((50, row_y + 5), label, fill=(30, 50, 80), font=get_font(13, bold=True))
        draw.text((190, row_y + 5), val, fill=(40, 40, 40), font=get_font(12))
        row_y += 34

    # Save
    path = os.path.join(ASSETS_DIR, filename)
    img.save(path, quality=95)
    print(f"Generated {path}")

# Generate 11 case studies
cases = [
    (
        "fig_case1_recruitment.png",
        "加入國軍  成就非凡卓越",
        "115年度國軍志願役專業人才招募",
        ((15, 30, 65), (35, 80, 140)),
        "【保家衛國・榮耀一生】即刻報考 實現非凡夢想",
        "三分法則主體定位、仰視英雄角度 (Low angle heroic shot)、右側晨曦金黃輪廓光",
        "下方預留招募專線、QR Code 報名連結及三軍代表徽飾區"
    ),
    (
        "fig_case2_hankuaug.png",
        "堅若磐石  精實戰力震山河",
        "漢光演習三軍聯合作戰紀實海報",
        ((40, 50, 35), (20, 25, 20)),
        "【同心協力・守土衛國】聯戰操演 展現鋼鐵意志",
        "對角線動態引導線（八輪甲車馳騁帶動沙塵）、冷灰與煙塵戰場色調、體積光穿透",
        "四邊預留防風吹裂黑框邊距，上方配置沉穩粗黑體大標題"
    ),
    (
        "fig_case3_navy.png",
        "航向蔚藍  守護浩瀚海疆",
        "海軍遠航巡弋與主權維護文宣海報",
        ((10, 35, 80), (20, 70, 120)),
        "【同舟共濟・乘風破浪】捍衛海權 誓作國家海上長城",
        "水平線三分法下三分之一、巡防艦艦艏劈浪衝擊力、冷色調深藍與白色浪花對比",
        "艦體右上方留白天空放置海軍軍徽與大氣磅礡標題文字"
    ),
    (
        "fig_case4_airforce.png",
        "翱翔天際  捍衛我空防不退",
        "空軍戰機穿雲巡弋捍衛領空精神海報",
        ((15, 25, 50), (45, 90, 160)),
        "【志航萬里・凌雲御風】枕戈待旦 築起空中不摧屏障",
        "強烈斜向對角構圖、超音速音爆蒸氣錐、金色夕陽逆光勾勒機身銳利金屬輪廓",
        "左上留白區置入空軍隊徽，右下角配置精簡作戰部隊誓詞"
    ),
    (
        "fig_case5_disaster_relief.png",
        "軍民同心  守護家園每一刻",
        "國軍部隊防救災愛民紀實與形象海報",
        ((50, 60, 45), (100, 110, 80)),
        "【苦民所苦・疾民所疾】災後復原 工兵與化學兵攜手馳援",
        "暖色調人情溫暖、特寫官兵協助鄉親手部牽扶細節、淺景深凸顯深厚軍民情誼",
        "底部置入「國軍始終與國人站在一起」情感召喚文案與地方政府聯絡資訊"
    ),
    (
        "fig_case6_armed_forces_day.png",
        "榮耀九三  致敬國軍守護者",
        "九三軍人節慶祝大會與模範官兵表揚主視覺",
        ((80, 20, 25), (40, 10, 15)),
        "【軍人榮耀・國之干城】表揚英勇模範 弘揚忠誠軍魂",
        "中央對稱軸心構圖、勳章與軍禮服金屬徽章微距特寫、金色舞台聚光燈效果",
        "上下對稱大器排版，中央標題採用燙金質感字形設計"
    ),
    (
        "fig_case7_security.png",
        "保密防諜  密不透風護家邦",
        "國軍保防安全宣導與防範滲透警示海報",
        ((15, 15, 25), (35, 40, 55)),
        "【全民防諜・滴水不漏】資安即國安 提高警覺守護核心機密",
        "高對比冷酷黑白帶藍調、數位科技矩陣護盾、鑰匙孔引導線與安全鎖意象",
        "標語採用高警戒度黃色/紅色撞色警示框，凸顯保密檢舉專線 0800"
    ),
    (
        "fig_case8_reservist.png",
        "召之即來  就地動員保家邦",
        "後備軍人教育召集訓練文宣推廣海報",
        ((45, 45, 30), (25, 30, 20)),
        "【平時蓄力・戰時發威】後備戰力再升級 守護鄉里寸土不讓",
        "寫實紀實攝影風格（Documentary）、汗水與迷彩汗斑特寫、戰術行軍縱隊景深",
        "右側垂直排版口號，底部條列後備軍人各項福利與優待條例宣導"
    ),
    (
        "fig_case9_mental_health.png",
        "打開心窗  心心相繫迎向陽光",
        "國軍心理衛生推廣與官兵關懷宣導海報",
        ((35, 80, 90), (120, 170, 150)),
        "【心輔心連心・溫暖同行】傾聽同行 守護官兵心理健康",
        "暖心水彩插畫風（Warm watercolor flat vector）、雙手捧護綠芽、晨光穿雲柔和光線",
        "採用柔和圓體字，底部顯眼標註心理衛生中心關懷專線與線上預約"
    ),
    (
        "fig_case10_open_day.png",
        "知國防・愛國防  營區開放嘉年華",
        "全民國防教育營區開放大活動文宣海報",
        ((25, 60, 120), (220, 90, 40)),
        "【全民同樂・共襄盛舉】精采戰技操演 戰機衝場 彩煙劃破天際",
        "熱鬧多彩活力滿版構圖、雷虎小組三色彩煙橫貫畫面、孩童仰望戰車笑臉",
        "活動日期、交通接駁車路線、入營身分查驗注意事項完整版面規劃"
    ),
    (
        "fig_case11_defense_tech.png",
        "國防自主  科技強軍展新猷",
        "國軍自主國造先進裝備科技特展主視覺海報",
        ((10, 20, 40), (20, 60, 100)),
        "【研發創新・戰力加乘】無人載具與智慧防空 擘劃現代化防衛骨幹",
        "深邃賽博科技藍與全息投影光效、無人機氣動線條、三維雷達脈衝波紋",
        "展覽日期、主協辦單位、國防科研論壇場次資訊網格排版"
    )
]

for c in cases:
    create_case_poster(c[0], c[1], c[2], c[3], c[4], c[5], c[6])

# Also generate general diagrams: Workflow, Composition, Upscaling
def create_workflow_diagram():
    w, h = 850, 450
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw_header_bar(draw, w, "圖 1-1：國軍文宣生成式 AI 大海報標準作業流程 (SOP)", "標準作業規範")

    steps = [
        ("步驟一：企劃與法規審查", "確認文宣主題\n清查涉密裝備清單\n確定受眾與版面規格", (41, 128, 185)),
        ("步驟二：提示詞工程建構", "美工理論設定\n五大支柱語法撰寫\n負面提示詞防護", (39, 174, 96)),
        ("步驟三：AI 生圖與迭代", "生成候選批次\nSeeds 種子碼微調\n局部重繪 (Inpaint)", (230, 126, 34)),
        ("步驟四：超解析度放大", "Upscayl / ESRGAN\n放大至 300 DPI\n消除噪點強化邊緣", (142, 68, 173)),
        ("步驟五：排版與輸出審查", "套入國軍徽飾標題\nRGB 轉 CMYK 校色\n保防文宣五道審查", (192, 57, 43))
    ]

    box_w = 145
    box_h = 280
    start_x = 25
    y = 100

    f_step_title = get_font(13, bold=True)
    f_step_body = get_font(11)

    for i, (stitle, sbody, scolor) in enumerate(steps):
        x = start_x + i * 165
        # Box header
        draw.rectangle([(x, y), (x + box_w, y + 45)], fill=scolor)
        draw.text((x + 8, y + 12), stitle.split("：")[0], fill=(255, 255, 255), font=f_step_title)
        
        # Subtitle
        draw.rectangle([(x, y + 45), (x + box_w, y + 75)], fill=(240, 244, 248))
        draw.text((x + 6, y + 52), stitle.split("：")[1], fill=(20, 30, 50), font=get_font(11, bold=True))

        # Body
        draw.rectangle([(x, y + 75), (x + box_w, y + box_h)], fill=(250, 252, 255), outline=scolor, width=2)
        lines = sbody.split("\n")
        line_y = y + 90
        for line in lines:
            draw.text((x + 10, line_y), f"• {line}", fill=(50, 50, 50), font=f_step_body)
            line_y += 32

        # Arrow
        if i < len(steps) - 1:
            arrow_x = x + box_w + 3
            arrow_y = y + box_h // 2
            draw.polygon([
                (arrow_x, arrow_y - 12),
                (arrow_x + 14, arrow_y),
                (arrow_x, arrow_y + 12)
            ], fill=(120, 140, 160))

    img.save(os.path.join(ASSETS_DIR, "fig_workflow.png"), quality=95)
    print("Generated workflow diagram.")

def create_composition_diagram():
    w, h = 850, 380
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw_header_bar(draw, w, "圖 2-1：AI 提示詞構圖美學三大理論示意圖", "美工視覺導引")

    panels = [
        ("三分法構圖 (Rule of Thirds)", "將畫布以九宮格劃分\n主角置於交會點\n創造自然呼吸感與視覺流動", (235, 245, 255)),
        ("引導線構圖 (Leading Lines)", "利用車轍、跑道、浪花線條\n牽引觀者視線直達核心主體\n強化行軍或衝鋒之動態張力", (255, 245, 235)),
        ("留白預留 (Negative Space)", "在天空或背景刻意預留空曠\n確保後續可套印大標題與徽章\n避免文案與背景雜物重疊干擾", (240, 255, 240))
    ]

    pw = 250
    ph = 260
    y = 85

    for i, (title, desc, bg) in enumerate(panels):
        x = 25 + i * 275
        draw.rectangle([(x, y), (x + pw, y + ph)], fill=bg, outline=(180, 190, 205), width=2)
        draw.rectangle([(x, y), (x + pw, y + 40)], fill=(30, 60, 100))
        draw.text((x + 15, y + 10), title, fill=(255, 255, 255), font=get_font(13, bold=True))

        # Draw diagram inside panel
        box_in_x = x + 25
        box_in_y = y + 55
        box_in_w = 200
        box_in_h = 110
        draw.rectangle([(box_in_x, box_in_y), (box_in_x + box_in_w, box_in_y + box_in_h)], fill=(255, 255, 255), outline=(150, 160, 180), width=1)

        if i == 0:
            # Rule of thirds grid
            draw.line([(box_in_x + 66, box_in_y), (box_in_x + 66, box_in_y + box_in_h)], fill=(200, 50, 50), width=1)
            draw.line([(box_in_x + 133, box_in_y), (box_in_x + 133, box_in_y + box_in_h)], fill=(200, 50, 50), width=1)
            draw.line([(box_in_x, box_in_y + 36), (box_in_x + box_in_w, box_in_y + 36)], fill=(200, 50, 50), width=1)
            draw.line([(box_in_x, box_in_y + 73), (box_in_x + box_in_w, box_in_y + 73)], fill=(200, 50, 50), width=1)
            draw.ellipse([(box_in_x + 66 - 8, box_in_y + 36 - 8), (box_in_x + 66 + 8, box_in_y + 36 + 8)], fill=(220, 20, 20))
            draw.text((box_in_x + 80, box_in_y + 30), "主體視覺焦點", fill=(200, 20, 20), font=get_font(10, bold=True))
        elif i == 1:
            # Leading lines
            draw.line([(box_in_x, box_in_y + box_in_h), (box_in_x + box_in_w // 2, box_in_y + 20)], fill=(30, 120, 200), width=3)
            draw.line([(box_in_x + box_in_w, box_in_y + box_in_h), (box_in_x + box_in_w // 2, box_in_y + 20)], fill=(30, 120, 200), width=3)
            draw.ellipse([(box_in_x + box_in_w // 2 - 12, box_in_y + 10), (box_in_x + box_in_w // 2 + 12, box_in_y + 34)], fill=(255, 140, 0))
            draw.text((box_in_x + 40, box_in_y + 75), "視線自然匯聚於主體", fill=(30, 80, 160), font=get_font(10, bold=True))
        else:
            # Negative space
            draw.rectangle([(box_in_x + 10, box_in_y + 10), (box_in_x + box_in_w - 10, box_in_y + 45)], fill=(255, 240, 200), outline=(220, 160, 40), width=1)
            draw.text((box_in_x + 25, box_in_y + 18), "文宣大標題預留留白區", fill=(140, 80, 0), font=get_font(11, bold=True))
            draw.rectangle([(box_in_x + 30, box_in_y + 60), (box_in_x + 170, box_in_y + 100)], fill=(120, 160, 200))
            draw.text((box_in_x + 55, box_in_y + 75), "AI 主體畫面", fill=(255, 255, 255), font=get_font(11))

        # Desc text
        lines = desc.split("\n")
        dy = y + 180
        for l in lines:
            draw.text((x + 15, dy), l, fill=(40, 40, 40), font=get_font(11))
            dy += 22

    img.save(os.path.join(ASSETS_DIR, "fig_composition.png"), quality=95)
    print("Generated composition diagram.")

def create_upscaling_diagram():
    w, h = 850, 360
    img = Image.new("RGB", (w, h), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw_header_bar(draw, w, "圖 4-1：AI 生成圖輸出印刷解析度 (DPI) 與超解析放大比對圖", "印刷品質管理")

    # Left: AI native 72/96 DPI
    draw.rectangle([(30, 80), (410, 320)], fill=(253, 242, 242), outline=(220, 100, 100), width=2)
    draw.rectangle([(30, 80), (410, 120)], fill=(210, 50, 50))
    draw.text((45, 90), "原生 AI 生成圖（直接印製全開海報）: ❌ 不合格", fill=(255, 255, 255), font=get_font(13, bold=True))

    draw.text((45, 135), "• 解析度：1024 × 1536 像素 (約 150 萬像素)", fill=(80, 20, 20), font=get_font(12))
    draw.text((45, 165), "• 若拉大至 B1 全開尺寸：實際 DPI 僅剩 35 ~ 50 DPI", fill=(80, 20, 20), font=get_font(12))
    draw.text((45, 195), "• 視覺後果：官兵面部嚴重模糊、槍枝裝備邊緣鋸齒", fill=(160, 30, 30), font=get_font(12, bold=True))
    draw.text((45, 225), "• 迷彩服數位紋理失真、印刷網點粗糙產生馬賽克", fill=(160, 30, 30), font=get_font(12))
    draw.text((45, 260), "嚴重影響國軍威武嚴整之專業文宣形象！", fill=(200, 0, 0), font=get_font(13, bold=True))

    # Right: AI Upscaled 300 DPI
    draw.rectangle([(440, 80), (820, 320)], fill=(240, 253, 244), outline=(46, 133, 64), width=2)
    draw.rectangle([(440, 80), (820, 120)], fill=(34, 139, 34))
    draw.text((455, 90), "經過 Upscayl / ESRGAN 放大後：✔ 印刷專業標準", fill=(255, 255, 255), font=get_font(13, bold=True))

    draw.text((455, 135), "• 放大倍率：4X ~ 8X 智慧神經網路補插值運算", fill=(20, 60, 30), font=get_font(12))
    draw.text((455, 165), "• 最終尺寸：8192 × 12288 像素 (高達 1 億像素)", fill=(20, 60, 30), font=get_font(12))
    draw.text((455, 195), "• 印製 B1/A1 海報品質：實體精準達到 300 DPI", fill=(20, 100, 40), font=get_font(12, bold=True))
    draw.text((455, 225), "• 成果特點：鋼盔反光細緻、數位迷彩方格銳利清楚", fill=(20, 100, 40), font=get_font(12))
    draw.text((455, 260), "達成國軍大型戶外海報、展覽掛圖頂級精美品質！", fill=(10, 120, 40), font=get_font(13, bold=True))

    img.save(os.path.join(ASSETS_DIR, "fig_upscaling.png"), quality=95)
    print("Generated upscaling comparison diagram.")

create_workflow_diagram()
create_composition_diagram()
create_upscaling_diagram()
print("All 14 graphics generated successfully.")
