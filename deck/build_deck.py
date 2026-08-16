# -*- coding: utf-8 -*-
"""京都旅行 仮案 v13 — デザイン改善版ジェネレータ"""
import math, os
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
IMG = os.path.join(HERE, "img")

# ---------------------------------------------------------------- palette
INK      = "1C1F26"   # 墨
ACCENT   = "C1452F"   # 朱
ACC_LT   = "E5836B"   # 朱（暗背景用）
GRAY     = "6E7480"
BODY     = "3A404B"
MUTED    = "B8B2A8"
RULE     = "E2DED8"
CHIP     = "F0EDE7"
CARD     = "F4F2EF"
# dark key
D_LABEL  = "9AA0AA"
D_NUM    = "6B7280"
D_BODY   = "E8E6E2"
D_SUB    = "C9CBD1"
D_CHIP   = "2E333D"
D_RULE   = "3A404B"
WHITE    = "FFFFFF"
# 分布バーの階調
RAMP     = [ACCENT, "D07B66", "DC9C8B", "E7BDB0"]

MINCHO = "Yu Mincho"
GOTHIC = "Meiryo"

SW, SH = 12192000, 6858000
M      = 822960          # 標準左右マージン 0.9"

TOTAL_SLIDES = 16


# ---------------------------------------------------------------- helpers
def rgb(h):
    return RGBColor.from_string(h)


def add_slide(prs, dark=False):
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = rgb(INK if dark else WHITE)
    return s


def text(slide, x, y, w, h, runs, *, align=None, line_spacing=None,
         anchor=MSO_ANCHOR.MIDDLE):
    """runs: [(text, size, bold, color, font, spc)]"""
    box = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    if align is not None:
        p.alignment = align
    if line_spacing is not None:
        p.line_spacing = line_spacing
    for t, size, bold, color, font, spc in runs:
        r = p.add_run()
        r.text = t
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)
        r.font.name = font
        rPr = r.font._rPr
        # 日本語グリフにも同じフォントを適用
        for tag in ("a:ea", "a:cs"):
            e = rPr.makeelement(qn(tag), {"typeface": font})
            rPr.append(e)
        if spc:
            rPr.set("spc", str(spc))
            rPr.set("kern", "0")
    return box


def rect(slide, x, y, w, h, color, *, radius=None, alpha=None):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
        Emu(x), Emu(y), Emu(w), Emu(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(color)
    shp.line.fill.background()
    shp.shadow.inherit = False
    if radius is not None:
        shp.adjustments[0] = radius
    if alpha is not None:
        clr = shp.fill.fore_color._xFill.find(qn("a:srgbClr"))
        a = clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 100000))})
        clr.append(a)
    tf = shp.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    return shp


def chip(slide, x, y, w, h, label, *, dark=False):
    shp = rect(slide, x, y, w, h, D_CHIP if dark else CHIP)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.size = Pt(12.5)
    r.font.bold = True
    r.font.color.rgb = rgb(WHITE if dark else INK)
    r.font.name = GOTHIC
    for tag in ("a:ea", "a:cs"):
        r.font._rPr.append(r.font._rPr.makeelement(qn(tag), {"typeface": GOTHIC}))
    return shp


def rule(slide, x, y, w, color=RULE, h=7315):
    return rect(slide, x, y, w, h, color)


def picture(slide, path, x, y, w, h, *, fx=0.5, fy=0.5):
    """アスペクト比を保った中央（focal）クロップで枠を埋める。"""
    pic = slide.shapes.add_picture(path, Emu(x), Emu(y), Emu(w), Emu(h))
    sw, sh = Image.open(path).size
    sa, ba = sw / sh, w / h
    if sa > ba:                       # 元画像が横長 → 左右をクロップ
        cut = 1 - ba / sa
        pic.crop_left, pic.crop_right = cut * fx, cut * (1 - fx)
    elif sa < ba:                     # 元画像が縦長 → 上下をクロップ
        cut = 1 - sa / ba
        pic.crop_top, pic.crop_bottom = cut * fy, cut * (1 - fy)
    return pic


def header(slide, label, page, *, x=M, right=SW - M, dark=False, num_color=None):
    """■ ラベル ……… ページ番号"""
    rect(slide, x, 827532, 100584, 100584, ACCENT)
    text(slide, x + 219456, 740664, right - x - 1000000, 274320,
         [(label, 11.5, True, D_LABEL if dark else GRAY, GOTHIC, 150)])
    text(slide, right - 777240, 740664, 777240, 274320,
         [(f"{page:02d}", 11.5, True,
           num_color or (D_NUM if dark else MUTED), GOTHIC, None)],
         align=PP_ALIGN.RIGHT)


def scrim(width_px=1600, height_px=900, solid=0.30, fade_end=0.82, top=0.90):
    """左→右にフェードする暗幕PNGを生成（ヒーロー写真用）。

    左 solid% はほぼ不透明にして文字の可読性を確保し、そこから
    コサインカーブでなめらかに透明へ抜ける。"""
    path = os.path.join(HERE, f"scrim_{int(solid*100)}_{int(fade_end*100)}_{int(top*100)}.png")
    if os.path.exists(path):
        return path
    im = Image.new("RGBA", (width_px, height_px), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    r, g, b = 0x1C, 0x1F, 0x26
    for x in range(width_px):
        t = x / width_px
        if t <= solid:
            a = top
        elif t < fade_end:
            u = (t - solid) / (fade_end - solid)
            a = top * 0.5 * (1 + math.cos(math.pi * u))
        else:
            a = 0.0
        d.line([(x, 0), (x, height_px)], fill=(r, g, b, int(a * 255)))
    im.save(path)
    return path


def notes(slide, txt):
    if txt:
        slide.notes_slide.notes_text_frame.text = txt


def chip_w(label):
    """元デッキのチップ幅ルール（基準 + 文字数）"""
    return 402336 + 169164 * len(label)


# ---------------------------------------------------------------- content
SPOTS = [
    dict(name="南禅寺", roman="NANZEN-JI", area="東山・岡崎", sub="水路閣",
         desc="水路閣と三門で、寺院建築と近代土木のコントラストを楽しめる。",
         chips=["水路閣", "三門", "方丈庭園"],
         note="落ち着いた雰囲気で、岡崎エリア散策の起点にしやすい。",
         img="image-4-1.jpg", fx=0.5,
         note_full="南禅寺（東山・岡崎）｜水路閣 / 三門 / 方丈庭園"),
    dict(name="知恩院", roman="CHION-IN", area="東山・祇園北", sub="三門",
         desc="巨大な三門と御影堂がつくるスケール感が魅力。東山の重厚感を感じやすい。",
         chips=["三門", "御影堂", "男坂・女坂"],
         note="青蓮院や祇園方面と近く、東山散策の一部として回りやすい。",
         img="image-5-1.jpg", fx=0.5,
         note_full="知恩院（東山・祇園北）｜三門 / 御影堂 / 男坂・女坂"),
    dict(name="平安神宮", roman="HEIAN JINGU", area="岡崎", sub="大鳥居・社殿",
         desc="朱塗りの社殿と大鳥居が華やかで、寺院中心の候補地に色の変化を付けられる。",
         chips=["大鳥居", "応天門", "神苑"],
         note="南禅寺から比較的近く、岡崎エリアとしてまとめやすい。",
         img="image-6-1.jpg", fx=0.5,
         note_full="平安神宮（岡崎）｜大鳥居 / 応天門 / 神苑"),
    dict(name="清水寺", roman="KIYOMIZU-DERA", area="東山南部", sub="本堂・舞台",
         desc="舞台からの眺望と参道まで含め、「京都に来た感」が最も強い主役候補。",
         chips=["本堂・舞台", "音羽の滝", "二年坂・三年坂"],
         note="観光密度が高いため、周辺の坂道散策まで含めて時間を見たい。",
         img="image-7-1.jpg", fx=0.62, hero=True,
         note_full="清水寺（東山南部）｜本堂・舞台 / 音羽の滝 / 二年坂・三年坂"),
    dict(name="下鴨神社", roman="SHIMOGAMO JINJA", area="洛北・出町柳", sub="糺の森・楼門",
         desc="糺の森から楼門へ抜ける緑の参道が印象的。市街地の中で静けさを感じやすい。",
         chips=["糺の森", "楼門", "御手洗社"],
         note="森と神社の空気感が強く、東山とは違う京都らしさがある。",
         img="image-8-1.jpg", fx=0.5,
         note_full="下鴨神社（洛北・出町柳）｜糺の森 / 楼門 / 御手洗社"),
    dict(name="嵐山", roman="ARASHIYAMA", area="洛西・嵯峨", sub="渡月橋・竹林",
         desc="渡月橋、竹林、寺院をまとめて楽しめるため、半日単位で独立させたい候補。",
         chips=["渡月橋", "竹林", "天龍寺周辺"],
         note="市中心部から離れるため、他エリアと詰め込みすぎない方がよい。",
         img="image-9-1.jpg", fx=0.5,
         note_full="嵐山（洛西・嵯峨）｜渡月橋 / 竹林 / 天龍寺周辺"),
    dict(name="青蓮院", roman="SHOREN-IN", area="東山・粟田口", sub="庭園",
         desc="門跡寺院らしい落ち着いた庭と室内からの眺めで、東山散策の静かな候補になる。",
         chips=["庭園", "大楠", "室内からの眺め"],
         note="知恩院に近く、東山の中でも落ち着いた時間を作りやすい。",
         img="image-10-1.jpg", fx=0.5,
         note_full="青蓮院（東山・粟田口）｜庭園 / 大楠 / 室内からの眺め"),
    dict(name="伏見稲荷", roman="FUSHIMI INARI", area="伏見・稲荷", sub="千本鳥居",
         desc="千本鳥居を歩く体験そのものが強く、写真だけでなく散策として楽しめる。",
         chips=["千本鳥居", "楼門", "奥社奉拝所"],
         note="京都駅からJRで寄りやすいが、山側まで歩くかは体力次第。",
         img="image-11-1.jpg", fx=0.5, hero=True,
         note_full="伏見稲荷（伏見・稲荷）｜千本鳥居 / 楼門 / 奥社奉拝所"),
]


# ---------------------------------------------------------------- slides
def slide_title(prs):
    s = add_slide(prs, dark=True)
    picture(s, f"{IMG}/image-1-1.jpg", 5943600, 0, SW - 5943600, SH, fx=0.62)
    # 写真左端をわずかに落として文字面との境界をなじませる
    x = M
    text(s, x, 868680, 4572000, 274320,
         [("KYOTO  2026.10", 12, True, ACCENT, GOTHIC, 300)])
    text(s, x, 1298448, 4846320, 1005840,
         [("京都旅行 仮案", 46, True, WHITE, MINCHO, None)])
    text(s, x, 2212848, 4846320, 274320,
         [("KYOTO TRIP  |  DRAFT PLAN", 9.5, False, "8A8F98", GOTHIC, 250)])
    text(s, x, 2651760, 4846320, 320040,
         [("2026/10/10（土）– 10/12（月）　2泊3日　大人2名", 14, False, D_SUB, GOTHIC, None)])
    text(s, x, 3200400, 4663440, 731520,
         [("京都駅直結の宿を拠点に、東山・岡崎、洛北、伏見、嵐山を巡る。", 15, False, D_BODY, GOTHIC, None)],
         line_spacing=1.35)
    rule(s, x, 4224528, 4663440, D_RULE)
    stats = [("支払額", "¥156,460"), ("京都着", "11:12"), ("候補地", "8寺社・2カフェ")]
    for i, (lb, vl) in enumerate(stats):
        sx = x + i * 1572768
        text(s, sx, 4434840, 1920240, 256032,
             [(lb, 10.5, False, D_LABEL, GOTHIC, 100)])
        text(s, sx, 4709160, 1920240, 365760,
             [(vl, 15, True, WHITE, GOTHIC, None)])
    text(s, 5943600, 6080760, SW - 5943600 - 320040, 320040,
         [("清水寺｜本堂・舞台", 11, False, WHITE, GOTHIC, None)], align=PP_ALIGN.RIGHT)
    notes(s, "京都旅行の仮案。日程・宿・候補地・費用を確認する。")


def slide_agenda(prs):
    s = add_slide(prs)
    img_x = 9189720
    picture(s, f"{IMG}/image-2-1.jpg", img_x, 0, SW - img_x, SH, fx=0.5)
    header(s, "AGENDA", 2, right=img_x - 594360)
    text(s, M, 1097280, 7772400, 731520,
         [("旅程条件・候補地・カフェ・費用", 34, True, INK, MINCHO, None)])
    rows = [
        ("03", "新幹線・宿", "往路時間とホテルの前提"),
        ("04–12", "巡っておきたい寺社仏閣", "候補地ごとの見どころ"),
        ("13", "候補地のエリア整理", "東山・岡崎、洛北、伏見、嵐山"),
        ("14–15", "カフェ候補", "茶寮都路里、FUKUNAGA901"),
        ("16", "費用", "新幹線代と宿代の目安"),
    ]
    w = img_x - 594360 - M
    y = 2331720
    step = 804672
    for i, (num, ttl, sub) in enumerate(rows):
        yy = y + i * step
        text(s, M, yy, 1005840, 365760, [(num, 15, True, ACCENT, GOTHIC, None)])
        text(s, M + 1097280, yy, 3017520, 365760, [(ttl, 17, True, INK, GOTHIC, None)])
        text(s, M + 4206240, yy, w - 4206240, 365760,
             [(sub, 13, False, GRAY, GOTHIC, None)])
        if i < len(rows) - 1:
            rule(s, M, yy + 566928, w)


def slide_premise(prs):
    s = add_slide(prs)
    header(s, "前提条件", 3, right=6857999)
    text(s, M, 1097280, 6126480, 685800,
         [("京都着11:12、宿は京都駅直結", 30, True, INK, MINCHO, None)])
    text(s, M, 1874520, 6035040, 457200,
         [("初日午後から動ける時間設計。駅直結ホテルのため、荷物と移動のストレスを抑えやすい。",
           13.5, False, GRAY, GOTHIC, None)], line_spacing=1.35)

    # --- 往路タイムライン（旧: 単なる項目行）
    tl_y = 2624328
    tl_w = 5897880
    rect(s, M, tl_y, tl_w, 1188720, CARD)
    text(s, M + 320040, tl_y + 210312, 2000000, 256032,
         [("往路", 10.5, True, ACCENT, GOTHIC, 100)])
    text(s, M + 320040, tl_y + 502920, 1600000, 411480,
         [("08:33", 19, True, INK, GOTHIC, None)])
    text(s, M + 320040, tl_y + 868680, 1600000, 228600,
         [("東京", 10.5, False, GRAY, GOTHIC, None)])
    # 線と所要時間
    line_x0, line_x1 = M + 2011680, M + tl_w - 1737360
    rule(s, line_x0, tl_y + 640080, line_x1 - line_x0, MUTED)
    rect(s, line_x0 - 45720, tl_y + 594360, 100584, 100584, ACCENT)
    rect(s, line_x1 - 54864, tl_y + 594360, 100584, 100584, ACCENT)
    text(s, line_x0, tl_y + 320040, line_x1 - line_x0, 256032,
         [("2時間39分", 11, True, GRAY, GOTHIC, 50)], align=PP_ALIGN.CENTER)
    text(s, line_x0, tl_y + 795528, line_x1 - line_x0, 228600,
         [("ひかり635号・グリーン車", 10.5, False, GRAY, GOTHIC, None)],
         align=PP_ALIGN.CENTER)
    text(s, M + tl_w - 1600000 - 320040, tl_y + 502920, 1600000, 411480,
         [("11:12", 19, True, INK, GOTHIC, None)], align=PP_ALIGN.RIGHT)
    text(s, M + tl_w - 1600000 - 320040, tl_y + 868680, 1600000, 228600,
         [("京都", 10.5, False, GRAY, GOTHIC, None)], align=PP_ALIGN.RIGHT)

    # --- 条件フィールド 2×2
    fields = [("日程", "10/10（土）– 10/12（月）"), ("人数", "大人2名"),
              ("宿", "ホテルグランヴィア京都"), ("条件", "朝食付き想定")]
    col_x = [M, 3886200]
    row_y = [4114800, 5166360]
    for i, (lb, vl) in enumerate(fields):
        x, y = col_x[i % 2], row_y[i // 2]
        text(s, x, y, 2834640, 256032, [(lb, 10.5, True, ACCENT, GOTHIC, 100)])
        text(s, x, y + 274320, 2834640, 411480, [(vl, 15, False, INK, GOTHIC, None)])
        rule(s, x, y + 749808, 2651760)

    # --- 右カラム写真
    px, pw = 7269480, 4114800
    picture(s, f"{IMG}/image-3-1.jpg", px, 777240, pw, 2468880)
    text(s, px, 3291840, pw, 274320, [("ひかり635号", 11, False, GRAY, GOTHIC, None)])
    picture(s, f"{IMG}/image-3-2.jpg", px, 3703320, pw, 2148840)
    text(s, px, 5925312, pw, 274320,
         [("ホテルグランヴィア京都｜京都駅直結", 11, False, GRAY, GOTHIC, None)])


def slide_divider(prs):
    """寺社仏閣セクションの扉（新規）"""
    s = add_slide(prs, dark=True)
    # 背景の大きな数字（モチーフ）
    text(s, 6858000, 2011680, 4511040, 3657600,
         [("08", 200, True, "23272F", MINCHO, None)], align=PP_ALIGN.RIGHT)
    header(s, "候補地", 4, dark=True)
    text(s, M, 1691640, 6400800, 914400,
         [("巡っておきたい寺社仏閣", 40, True, WHITE, MINCHO, None)])
    text(s, M, 2697480, 6400800, 256032,
         [("TEMPLES & SHRINES", 9.5, False, ACC_LT, GOTHIC, 250)])
    text(s, M, 3108960, 5303520, 731520,
         [("東山・岡崎を中心に8か所。エリアごとの見どころを1枚ずつ整理する。",
           14.5, False, D_BODY, GOTHIC, None)], line_spacing=1.45)

    # 8候補地の一覧（2列 × 4行）
    col_w = 2926080
    lx = [M, M + col_w + 594360]
    top = 4023360
    step = 548640
    for i, sp in enumerate(SPOTS):
        x = lx[i % 2]
        y = top + (i // 2) * step
        text(s, x, y, 457200, 320040,
             [(f"{i+1:02d}", 11, True, ACC_LT, GOTHIC, 50)])
        text(s, x + 548640, y, 1188720, 320040,
             [(sp["name"], 15, True, WHITE, MINCHO, None)])
        text(s, x + 1828800, y, col_w - 1828800, 320040,
             [(sp["area"], 10, False, D_LABEL, GOTHIC, None)])
        rule(s, x, y + 425196, col_w, D_RULE)


def slide_spot(prs, sp, page):
    """候補地1枚（左右交互 / ヒーローは全面写真）"""
    num_color = None
    if sp.get("hero"):
        s = add_slide(prs, dark=True)
        picture(s, f"{IMG}/{sp['img']}", 0, 0, SW, SH, fx=sp.get("fx", 0.5))
        s.shapes.add_picture(scrim(), Emu(0), Emu(0), Emu(SW), Emu(SH))
        tx = M
        dark = True
        num_color = "8A8F98"
    else:
        s = add_slide(prs)
        left_img = (page % 2 == 1)      # 交互配置
        iw = 5852160
        picture(s, f"{IMG}/{sp['img']}", 0 if left_img else SW - iw, 0, iw, SH,
                fx=sp.get("fx", 0.5))
        tx = 6537960 if left_img else 868680
        dark = False

    tw = 4800600
    header(s, sp["area"], page, x=tx, right=tx + tw, dark=dark, num_color=num_color)
    text(s, tx, 1298448, tw, 822960,
         [(sp["name"], 40, True, WHITE if dark else INK, MINCHO, None)])
    text(s, tx, 2148840, tw, 256032,
         [(sp["roman"], 9.5, False, ACC_LT if dark else ACCENT, GOTHIC, 250)])
    text(s, tx, 2450592, tw, 274320,
         [(sp["sub"], 12.5, False, D_SUB if dark else GRAY, GOTHIC, None)])
    text(s, tx, 2926080, tw, 1005840,
         [(sp["desc"], 14.5, False, D_BODY if dark else BODY, GOTHIC, None)],
         line_spacing=1.45)
    text(s, tx, 4114800, tw, 256032,
         [("見どころ", 10, True, D_LABEL if dark else GRAY, GOTHIC, 150)])
    cx = tx
    for c in sp["chips"]:
        w = chip_w(c)
        chip(s, cx, 4480560, w, 420624, c, dark=dark)
        cx += w + 128016
    rule(s, tx, 5532120, 4709160, D_RULE if dark else RULE)
    text(s, tx, 5669280, 4709160, 640080,
         [(sp["note"], 12, False, D_LABEL if dark else GRAY, GOTHIC, None)],
         line_spacing=1.3, anchor=MSO_ANCHOR.TOP)
    notes(s, sp["note_full"])


def slide_areas(prs, page):
    s = add_slide(prs)
    header(s, "エリア別の見方", page)
    text(s, M, 1051560, 10058400, 731520,
         [("東山・岡崎に候補が集中、伏見と嵐山は独立感が強い", 32, True, INK, MINCHO, None)])

    areas = [
        ("東山・岡崎", 5, "南禅寺 / 知恩院 / 平安神宮 / 青蓮院 / 清水寺",
         "候補が最も密集。徒歩移動を含めてまとめやすい。"),
        ("洛北", 1, "下鴨神社", "糺の森が主役。東山とは違う静かな雰囲気。"),
        ("伏見", 1, "伏見稲荷", "京都駅から寄りやすいが、歩く距離は伸びやすい。"),
        ("洛西", 1, "嵐山", "市中心部から離れるため、半日単位で見たい候補。"),
    ]
    total = sum(a[1] for a in areas)
    bw = SW - 2 * M
    by, bh = 2148840, 438912
    gap = 27432
    x = M
    for i, (name, n, _, _) in enumerate(areas):
        seg = int(bw * n / total)
        if i == len(areas) - 1:
            seg = M + bw - x
        rect(s, x, by, seg - (gap if i < len(areas) - 1 else 0), bh, RAMP[i])
        text(s, x + 164592, by, seg - 329184, bh,
             [(name, 11, True, WHITE if i == 0 else INK, GOTHIC, 50),
              (f"　{n}", 11, True, WHITE if i == 0 else INK, GOTHIC, None)])
        x += seg
    text(s, M, 2761488, bw, 256032,
         [("候補地8か所の分布（箇所数）", 10, False, MUTED, GOTHIC, 100)])

    top = 3200400
    step = 786384
    for i, (name, n, spots, note) in enumerate(areas):
        y = top + i * step
        rule(s, M, y, bw)
        rect(s, M, y + 274320, 100584, 100584, RAMP[i])
        text(s, M + 274320, y + 173736, 2200000, 320040,
             [(name, 19, True, INK, MINCHO, None)])
        text(s, 3383280, y + 210312, 1005840, 274320,
             [(f"{n} 箇所", 12.5, True, ACCENT, GOTHIC, None)], align=PP_ALIGN.RIGHT)
        text(s, 4846320, y + 155448, 6522720, 274320,
             [(spots, 12.5, False, BODY, GOTHIC, None)])
        text(s, 4846320, y + 466344, 6522720, 274320,
             [(note, 11.5, False, GRAY, GOTHIC, None)])
    rule(s, M, top + len(areas) * step, bw)


def slide_cafe(prs, page, *, name, roman, sub, desc, fields, img, fx=0.5):
    s = add_slide(prs)
    ix = 7223760
    picture(s, f"{IMG}/{img}", ix, 0, SW - ix, SH, fx=fx)
    header(s, "カフェ候補", page, right=ix - 594360)
    tw = ix - 594360 - M
    text(s, M, 1097280, tw, 777240, [(name, 36, True, INK, MINCHO, None)])
    text(s, M, 1920240, tw, 256032, [(roman, 9.5, False, ACCENT, GOTHIC, 250)])
    text(s, M, 2212848, tw, 274320, [(sub, 12.5, False, GRAY, GOTHIC, None)])
    text(s, M, 2697480, tw, 822960, [(desc, 14.5, False, BODY, GOTHIC, None)],
         line_spacing=1.45)
    y = 3703320
    for lb, vl in fields:
        text(s, M, y, 1371600, 274320, [(lb, 10.5, True, ACCENT, GOTHIC, 100)])
        text(s, M, y + 292608, tw, 365760, [(vl, 14.5, False, INK, GOTHIC, None)])
        rule(s, M, y + 713232, tw)
        y += 823032


def slide_cost(prs, page):
    s = add_slide(prs, dark=True)
    header(s, "費用", page, dark=True)
    text(s, M, 1097280, 8686800, 731520,
         [("支払額は2名合計 156,460円", 34, True, WHITE, MINCHO, None)])
    text(s, M, 1874520, 7315200, 365760,
         [("新幹線代と宿代はパッケージのため、内訳は参考値。", 13.5, False, D_LABEL, GOTHIC, None)])
    stats = [("支払額", "¥156,460", ACCENT), ("1名あたり", "¥78,230", WHITE),
             ("日程", "2泊3日", WHITE)]
    for i, (lb, vl, col) in enumerate(stats):
        x = M + i * 3657600
        text(s, x, 2697480, 3291840, 274320, [(lb, 11, False, D_LABEL, GOTHIC, 100)])
        text(s, x, 2971800, 3291840, 685800, [(vl, 34, True, col, GOTHIC, None)])
    rule(s, M, 3977640, SW - 2 * M, D_RULE)
    rows = [("旅行代金合計", "¥157,460"), ("クーポン", "▲¥1,000"), ("支払額", "¥156,460")]
    for i, (lb, vl) in enumerate(rows):
        y = 4297680 + i * 566928
        text(s, M, y, 2926080, 347472, [(lb, 13.5, False, D_SUB, GOTHIC, None)])
        text(s, 3749040, y, 2011680, 347472,
             [(vl, 14.5, True, WHITE, GOTHIC, None)], align=PP_ALIGN.RIGHT)
        if i < len(rows) - 1:
            rule(s, M, y + 448056, 4937760, "2E333D")
    notes_col = [("内訳の考え方", "新幹線代 + 宿代 + パッケージ条件として整理"),
                 ("要確認", "通常予約との差額、朝食条件、キャンセル条件")]
    for i, (lb, vl) in enumerate(notes_col):
        y = 4297680 + i * 822960
        text(s, 6858000, y, 4480560, 274320, [(lb, 10.5, True, ACC_LT, GOTHIC, 100)])
        text(s, 6858000, y + 274320, 4480560, 320040,
             [(vl, 13, False, D_BODY, GOTHIC, None)])


# ---------------------------------------------------------------- assemble
def main():
    prs = Presentation(os.path.join(HERE, "orig.pptx"))
    # 既存スライドを全削除（マスター / テーマ / レイアウトは踏襲）
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        prs.part.drop_rel(sldId.rId)
        sldIdLst.remove(sldId)

    slide_title(prs)
    slide_agenda(prs)
    slide_premise(prs)
    slide_divider(prs)
    for i, sp in enumerate(SPOTS):
        slide_spot(prs, sp, 5 + i)
    slide_areas(prs, 13)
    slide_cafe(prs, 14, name="茶寮都路里", roman="SARYO TSUJIRI", sub="抹茶パフェ系",
               desc="抹茶甘味の休憩候補。清水寺や祇園方面の散策と合わせやすい。",
               fields=[("エリア", "祇園四条・東山方面"),
                       ("良さ", "京都らしい抹茶甘味を入れやすい"),
                       ("注意", "人気店のため待ち時間は見込みたい")],
               img="image-13-1.jpg", fx=0.5)
    slide_cafe(prs, 15, name="FUKUNAGA901", roman="KYOTO STATION BLDG.",
               sub="フルーツパフェ系",
               desc="駅ビル内のため、帰路前や天候が悪い日の休憩候補にしやすい。",
               fields=[("エリア", "京都駅ビル内"),
                       ("良さ", "新幹線・ホテルとの相性が高い"),
                       ("注意", "季節メニューや行列は直前確認")],
               img="image-14-1.jpg", fx=0.45)
    slide_cost(prs, 16)

    out = os.path.join(HERE, "kyoto_trip_20261012_v13.pptx")
    prs.save(out)
    print("saved", out, len(prs.slides.__iter__.__self__._sldIdLst))


if __name__ == "__main__":
    main()
