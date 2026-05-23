from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

# 創建簡報
prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

# 定義顏色
COLOR_BEIGE = RGBColor(245, 245, 220)  # 米色
COLOR_DARK_RED = RGBColor(139, 0, 0)   # 深紅
COLOR_GOLD = RGBColor(218, 165, 32)    # 金色
COLOR_WHITE = RGBColor(255, 255, 255)
COLOR_BLACK = RGBColor(0, 0, 0)
COLOR_DARK_GRAY = RGBColor(64, 64, 64)

def add_background(slide):
    """添加米色背景"""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = COLOR_BEIGE

def add_title_shape(slide, title_text, subtitle_text=""):
    """添加標題框"""
    # 標題框背景
    shape = slide.shapes.add_shape(1, Inches(0.5), Inches(0.3), Inches(9), Inches(1.2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLOR_DARK_RED
    shape.line.color.rgb = COLOR_GOLD
    shape.line.width = Pt(3)
    
    # 標題文本
    text_frame = shape.text_frame
    text_frame.clear()
    p = text_frame.paragraphs[0]
    p.text = title_text
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = COLOR_GOLD
    p.alignment = PP_ALIGN.CENTER
    
    # 副標題
    if subtitle_text:
        p2 = text_frame.add_paragraph()
        p2.text = subtitle_text
        p2.font.size = Pt(18)
        p2.font.color.rgb = COLOR_WHITE
        p2.alignment = PP_ALIGN.CENTER

def add_content_box(slide, x, y, width, height, title, content, title_bg=COLOR_DARK_RED):
    """添加內容框"""
    # 框架
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLOR_WHITE
    shape.line.color.rgb = COLOR_GOLD
    shape.line.width = Pt(2)
    
    # 標題
    title_shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(width), Inches(0.4))
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = title_bg
    title_shape.line.color.rgb = COLOR_GOLD
    title_shape.line.width = Pt(1)
    
    title_frame = title_shape.text_frame
    title_frame.clear()
    p = title_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = COLOR_GOLD
    p.alignment = PP_ALIGN.CENTER
    
    # 內容
    text_box = slide.shapes.add_textbox(Inches(x+0.15), Inches(y+0.5), Inches(width-0.3), Inches(height-0.6))
    text_frame = text_box.text_frame
    text_frame.word_wrap = True
    
    p = text_frame.paragraphs[0]
    p.text = content
    p.font.size = Pt(12)
    p.font.color.rgb = COLOR_BLACK
    p.line_spacing = 1.3

# ========== 幻燈片 1: 封面 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)

# 標題
title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1.5))
tf = title_box.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = "捍衛馬克思主義"
p.font.size = Pt(72)
p.font.bold = True
p.font.color.rgb = COLOR_DARK_RED
p.alignment = PP_ALIGN.CENTER

# 副標題
subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(3.7), Inches(9), Inches(1))
tf = subtitle_box.text_frame
p = tf.paragraphs[0]
p.text = "在帝國主義全面進攻下的理論回應"
p.font.size = Pt(28)
p.font.color.rgb = COLOR_GOLD
p.alignment = PP_ALIGN.CENTER

# 下方標語
quote_box = slide.shapes.add_textbox(Inches(0.5), Inches(5.8), Inches(9), Inches(1))
tf = quote_box.text_frame
p = tf.paragraphs[0]
p.text = "「馬克思主義從未如此切題」"
p.font.size = Pt(20)
p.font.italic = True
p.font.color.rgb = COLOR_DARK_GRAY
p.alignment = PP_ALIGN.CENTER

# ========== 幻燈片 2: 目錄 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "演講大綱", "10-12分鐘核心內容")

# 目錄內容
menu_text = """I.    開場：現實的召喚
      ——2026年的帝國主義危機

II.   帝國主義的真實面目
      ——川習峰會、洪都拉斯、軍事干預

III.  謊言是帝國主義的武器
      ——媒體操控與虛假藉口

IV.   背叛的教訊——委內瑞拉案例
      ——官僚化與革命妥協

V.    為什麼我們需要馬克思主義
      ——改良主義無法應對帝國主義

VI.   結語：捍衛未來
      ——國際主義的革命力量"""

text_box = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(5))
tf = text_box.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = menu_text
p.font.size = Pt(16)
p.font.color.rgb = COLOR_BLACK
p.line_spacing = 1.5

# ========== 幻燈片 3: 開場 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "開場：現實的召喚", "2026年的帝國主義危機")

# 四大危機
crises = [
    ("伊朗戰爭", "美帝國主義陷入泥淖無法脫身\n數十年軍事佔領依然無法控制局面"),
    ("委內瑞拉", "總統被綁架、主權被踐踏\n以「毒品罪」為藉口劫持國家領導人"),
    ("古巴封鎖", "中世紀式經濟封鎖\n首都電力中斷22小時、人民挨餓"),
    ("洪都拉斯", "政府官員洩露錄音\n暗殺、賄選、軍事基地、資源掠奪")
]

y_pos = 1.8
for i, (title, desc) in enumerate(crises):
    x = 0.5 if i % 2 == 0 else 5.3
    if i == 2:
        y_pos = 4.5
    y = y_pos if i < 2 else y_pos
    
    add_content_box(slide, x, y, 4.2, 1.5, title, desc, COLOR_DARK_RED)

# ========== 幻燈片 4: 帝國主義真實面目 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "帝國主義的真實面目", "壟斷資本對外擴張的制度性必然")

# 左側：列寧理論
add_content_box(slide, 0.5, 1.8, 4.5, 3.5,
    "馬克思主義理論",
    """✓ 馬克思：資本主義內在邏輯驅動擴張

✓ 列寧：帝國主義是資本主義最高階段

✓ 壟斷資本向外擴張是制度性必然

✓ 爭奪市場、資源、勢力範圍

✓ 非某個領導人的個人野心""",
    COLOR_DARK_RED)

# 右側：現實驗證
add_content_box(slide, 5.2, 1.8, 4.3, 3.5,
    "2026年現實",
    """✓ 川習峰會隨行：馬斯克、黃仁勳、庫克
    —— 壟斷資本代表人物

✓ 「川普推論」國家安全戰略：
    —— 控制美洲戰略資產與礦產

✓ 洪都拉斯錄音：
    —— 軍事基地、資源控制、特赦罪犯""",
    COLOR_GOLD)

# ========== 幻燈片 5: 帝國主義手段 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "帝國主義的運作方式", "暴力、謊言、收買、封鎖")

# 四大手段表格
methods = [
    ("暴力干預", "軍事佔領、無人機、導彈、軍事基地"),
    ("謊言宣傳", "虛假報導、編造威脅、媒體操控"),
    ("收買腐蝕", "賄賂官員、特赦罪犯、利益交換"),
    ("經濟封鎖", "金融制裁、貿易禁運、資源控制")
]

y_start = 1.8
for i, (method, desc) in enumerate(methods):
    y = y_start + (i * 1.3)
    # 方法名
    shape = slide.shapes.add_shape(1, Inches(0.5), Inches(y), Inches(2), Inches(0.9))
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLOR_DARK_RED
    shape.line.color.rgb = COLOR_GOLD
    shape.line.width = Pt(2)
    
    tf = shape.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = method
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = COLOR_GOLD
    p.alignment = PP_ALIGN.CENTER
    
    # 描述
    text_box = slide.shapes.add_textbox(Inches(2.7), Inches(y), Inches(6.8), Inches(0.9))
    tf = text_box.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = desc
    p.font.size = Pt(12)
    p.font.color.rgb = COLOR_BLACK

# ========== 幻燈片 6: 謊言武器 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "謊言是帝國主義的武器", "Axios古巴報導案例")

# 左側：謊言內容
add_content_box(slide, 0.5, 1.8, 4.5, 4.8,
    "虛假報導內容",
    """標題：Axios獨家爆料

聲稱：古巴獲得300架軍用無人機

計劃：攻擊關塔那摩基地、美國艦艇、佛州西礁島

目的：為美國侵略古巴製造藉口""",
    COLOR_DARK_RED)

# 右側：真實情況
add_content_box(slide, 5.2, 1.8, 4.3, 4.8,
    "事實查核真相",
    """作者自己的註記：

「美國官員並不認為古巴是迫在眉睫的威脅，也沒有積極計劃攻擊美國利益」

歷史重演：
• 緬因號事件（1898）
• 東京灣事件（1964）
• 伊拉克WMD（2003）
• 古巴（2026）""",
    COLOR_GOLD)

# ========== 幻燈片 7: 媒體與資本 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "媒體的階級本質", "思想生產掌握在資本手中")

text_box = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(5.2))
tf = text_box.text_frame
tf.word_wrap = True

content = """核心原理：
掌控生產資料的人，同時也掌控思想的生產
——馬克思主義的透視力

Axios的所有者結構：
• 母公司：考克斯企業集團
• 控制人：億萬富翁資本家
• 利益：維護美帝國主義全球霸權

媒體的真實功能：
✓ 不是「中立的新聞機構」
✓ 而是「資本階級的意識形態工具」
✓ 為侵略製造藉口、為暴力正名、為掠奪辯護

結論：
馬克思主義讓我們識破謊言，看穿本質"""

p = tf.paragraphs[0]
p.text = content
p.font.size = Pt(13)
p.font.color.rgb = COLOR_BLACK
p.line_spacing = 1.4

# ========== 幻燈片 8: 委內瑞拉背叛 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "背叛的教訊——委內瑞拉案例", "官僚化與革命的妥協")

# 時間軸
timeline = [
    ("2013年", "馬杜羅上台\n高呼社會主義"),
    ("2018年", "貨幣改革\n向市場投降"),
    ("2023年", "私有化改革\n官僚累積財富"),
    ("2026年", "政治變化\n薩布被驅逐")
]

y_pos = 2.2
for year, event in timeline:
    shape = slide.shapes.add_shape(1, Inches(0.5 + timeline.index((year, event))*2.2), Inches(y_pos), Inches(1.8), Inches(0.6))
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLOR_GOLD
    shape.line.color.rgb = COLOR_DARK_RED
    shape.line.width = Pt(2)
    
    tf = shape.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = year
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_DARK_RED
    p.alignment = PP_ALIGN.CENTER

# 下方詳細說明
add_content_box(slide, 0.5, 3.8, 9, 3,
    "關鍵：官僚集團的背叛",
    """阿歷克斯·薩布的故事：
• 馬杜羅時期的心腹，「繞過制裁功臣」，工業部長
• 德爾西·羅德里格斯政權向美國低頭後，薩布被驅逐
• 多年被高呼「無辜」，一夜之間變成「多項犯罪嫌疑人」

警示：
沒有工人階級的直接參與和民主控制，任何革命政府都面臨官僚化與腐化
一旦官僚集團形成，他們最終會為了自身利益而出賣革命""",
    COLOR_DARK_RED)

# ========== 幻燈片 9: 為什麼需要馬克思主義 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "為什麼需要馬克思主義？", "改良主義的幻滅")

# 左側：改良主義的失敗
add_content_box(slide, 0.5, 1.8, 4.5, 4.8,
    "改良主義承諾",
    """「只要改革就好」
✗ 洪都拉斯選舉被川普干預

「只要民主就好」
✗ 委內瑞拉主權被軍事踐踏

「只要法治就好」
✗ 古巴被中世紀式封鎖

所謂「民主程序」「國際法」「人道主義」
在帝國主義面前
不過是隨時可以撕下的遮羞布""",
    COLOR_DARK_RED)

# 右側：馬克思主義的答案
add_content_box(slide, 5.2, 1.8, 4.3, 4.8,
    "馬克思主義答案",
    """✓ 問題不在哪個政客更壞
✓ 而在於整個制度

✓ 資本主義帝國主義邏輯：
  — 對外擴張、對內壓榨

✓ 改變邏輯需要：
  — 改變生產關係
  — 改變國家權力性質
  — 工人階級奪取政權""",
    COLOR_GOLD)

# ========== 幻燈片 10: 國際主義必要性 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "國際主義的必要性", "沒有孤立的社會主義")

text_box = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(5.2))
tf = text_box.text_frame
tf.word_wrap = True

content = """鬥爭是國際性的：

古巴革命的命運，不只取決於古巴人民
也取決於：
  • 巴西、墨西哥、哥倫比亞的工人運動
  • 美國本土反帝國主義的力量
  • 全世界被剝削者的覺醒與連結

現實啟示：
沒有任何一個國家能在孤立中獨自捍衛社會主義

國際主義不是口號
而是社會主義生存的條件"""

p = tf.paragraphs[0]
p.text = content
p.font.size = Pt(14)
p.font.color.rgb = COLOR_BLACK
p.line_spacing = 1.5

# ========== 幻燈片 11: 結語上 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "捍衛馬克思主義", "就是捍衛看穿現實的能力")

# 三個應用場景
scenarios = [
    ("Axios虛假報導", "馬克思主義讓我們識破謊言"),
    ("委內瑞拉背叛", "馬克思主義讓我們理解根源"),
    ("洪都拉斯腐敗", "馬克思主義讓我們看清本質")
]

y_start = 1.8
for i, (scenario, response) in enumerate(scenarios):
    y = y_start + (i * 1.5)
    
    # 場景框
    shape = slide.shapes.add_shape(1, Inches(0.5), Inches(y), Inches(4), Inches(0.6))
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLOR_DARK_RED
    shape.line.color.rgb = COLOR_GOLD
    shape.line.width = Pt(1.5)
    
    tf = shape.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = scenario
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_GOLD
    
    # 回應框
    shape = slide.shapes.add_shape(1, Inches(4.7), Inches(y), Inches(4.8), Inches(0.6))
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLOR_WHITE
    shape.line.color.rgb = COLOR_GOLD
    shape.line.width = Pt(1.5)
    
    tf = shape.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = response
    p.font.size = Pt(11)
    p.font.color.rgb = COLOR_DARK_RED

# ========== 幻燈片 12: 結語下 ==========
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_background(slide)
add_title_shape(slide, "捍衛未來", "革命火炬不熄，帝國主義沒有終局勝利")

text_box = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(5.2))
tf = text_box.text_frame
tf.word_wrap = True

content = """我們捍衛的不是：
  ✗ 一本教科書
  ✗ 一座雕像
  ✗ 某個歷史政權

我們捍衛的是：
  ✓ 看穿現實的能力
  ✓ 理解壓迫根源的工具
  ✓ 組織反抗的方法論

古巴革命曾向世界證明：
在帝國主義眼皮底下，另一種社會是可能的

今天它在被扼殺
但只要：
  • 工人階級的國際連帶存在
  • 革命馬克思主義的火炬不熄
帝國主義就不會有最後的勝利

捍衛馬克思主義，就是捍衛被壓迫者的尊嚴與未來"""

p = tf.paragraphs[0]
p.text = content
p.font.size = Pt(12)
p.font.color.rgb = COLOR_BLACK
p.line_spacing = 1.4

# 保存
prs.save('marxism_defense_presentation.pptx')
print("✓ PPT已生成：marxism_defense_presentation.pptx")