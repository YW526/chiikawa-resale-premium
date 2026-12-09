"""김연우데이터분석.pptx를 템플릿으로 발표 PPT를 채운다.

실행:
    /opt/miniconda3/bin/python build_presentation.py
"""

from __future__ import annotations

import shutil
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

ROOT = Path(__file__).resolve().parent
TEMPLATE = ROOT / "김연우데이터분석.pptx"
OUT = ROOT / "치이카와_리셀_발표.pptx"
FIG = ROOT / "figures"

FONT = "그리운 예은체"

# Soft Chiikawa-adjacent palette
CREAM = RGBColor(0xFF, 0xF7, 0xEB)
CREAM_DEEP = RGBColor(0xFF, 0xEE, 0xD6)
SKY = RGBColor(0xEA, 0xF5, 0xF8)
TEAL = RGBColor(0x5B, 0x9B, 0xB0)
TEAL_SOFT = RGBColor(0xE7, 0xF3, 0xF7)
TEAL_DEEP = RGBColor(0x3F, 0x7A, 0x8C)
CORAL = RGBColor(0xE0, 0x7A, 0x5F)
CORAL_SOFT = RGBColor(0xFF, 0xF0, 0xEB)
PEACH = RGBColor(0xFF, 0xF3, 0xEC)
MINT = RGBColor(0xEE, 0xF7, 0xF2)
LAVENDER = RGBColor(0xF3, 0xF0, 0xF8)
NAVY = RGBColor(0x3A, 0x4F, 0x5E)
INK = RGBColor(0x2C, 0x35, 0x3C)
MUTED = RGBColor(0x6B, 0x78, 0x84)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD9, 0xE4, 0xEA)


def set_run_font(run, size_pt, bold=False, color=INK, font=FONT):
    run.font.name = font
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color
    r_pr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        node = r_pr.find(qn(tag))
        if node is None:
            node = r_pr.makeelement(qn(tag), {})
            r_pr.append(node)
        node.set("typeface", font)


def add_textbox(
    slide,
    left,
    top,
    width,
    height,
    text,
    size=18,
    bold=False,
    color=INK,
    align=PP_ALIGN.LEFT,
    font=FONT,
    anchor=MSO_ANCHOR.TOP,
):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    try:
        tf.auto_size = None
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    set_run_font(run, size, bold=bold, color=color, font=font)
    return box


def add_paragraph(tf, text, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT, space_after=6, space_before=0):
    p = tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(space_after)
    p.space_before = Pt(space_before)
    run = p.add_run()
    run.text = text
    set_run_font(run, size, bold=bold, color=color)
    return p


def set_shape_text(shape, lines, size=18, bold=False, color=INK, align=PP_ALIGN.LEFT):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    first = True
    for line in lines:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        p.space_after = Pt(4)
        run = p.add_run()
        run.text = line
        set_run_font(run, size, bold=bold, color=color)


def round_rect(slide, left, top, width, height, fill, line=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(1)
    # Soft corner
    try:
        shape.adjustments[0] = 0.18
    except Exception:
        pass
    return shape


def pill(slide, left, top, width, height, text, fill, color=WHITE, size=12, bold=True):
    shape = round_rect(slide, left, top, width, height, fill)
    box = add_textbox(slide, left, top, width, height, text, size=size, bold=bold, color=color, align=PP_ALIGN.CENTER)
    return shape, box


def title_bar(slide, text, fill=CREAM):
    round_rect(slide, Emu(320000), Emu(220000), Emu(5200000), Emu(780000), fill)
    add_textbox(slide, Emu(480000), Emu(340000), Emu(4800000), Emu(560000), text, size=26, bold=True, color=NAVY)


def add_picture_safe(slide, path, left, top, width=None, height=None):
    path = Path(path)
    if not path.exists():
        return None
    kwargs = {"image_file": str(path), "left": left, "top": top}
    if width is not None:
        kwargs["width"] = width
    if height is not None:
        kwargs["height"] = height
    return slide.shapes.add_picture(**kwargs)


def remove_shapes(slide, predicate):
    for shape in list(slide.shapes):
        if predicate(shape):
            el = shape._element
            el.getparent().remove(el)


def kv_row(slide, left, top, width, height, label, value, alt=False):
    bg = TEAL_SOFT if alt else WHITE
    round_rect(slide, left, top, width, height, bg, line=LINE)
    # label chip
    chip_w = Emu(1800000)
    pill(slide, left + Emu(180000), top + Emu(170000), chip_w, Emu(420000), label, TEAL, WHITE, size=12, bold=True)
    add_textbox(
        slide,
        left + Emu(2200000),
        top + Emu(160000),
        width - Emu(2500000),
        height - Emu(280000),
        value,
        size=15,
        color=INK,
        align=PP_ALIGN.LEFT,
    )


def metric_card(slide, left, top, width, height, eyebrow, value, caption, fill=WHITE, value_color=TEAL_DEEP):
    round_rect(slide, left, top, width, height, fill, line=LINE)
    box = slide.shapes.add_textbox(left + Emu(180000), top + Emu(160000), width - Emu(360000), height - Emu(280000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = eyebrow
    set_run_font(run, 12, bold=True, color=MUTED)
    add_paragraph(tf, value, size=28, bold=True, color=value_color, space_after=4, space_before=4)
    add_paragraph(tf, caption, size=12, color=MUTED, space_after=0)


def model_card(slide, left, top, width, height, badge, badge_fill, title, body):
    round_rect(slide, left, top, width, height, WHITE, line=LINE)
    pill(slide, left + Emu(180000), top + Emu(200000), Emu(1100000), Emu(380000), badge, badge_fill, WHITE, 11, True)
    box = slide.shapes.add_textbox(left + Emu(180000), top + Emu(700000), width - Emu(360000), height - Emu(900000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = title
    set_run_font(run, 18, bold=True, color=NAVY)
    add_paragraph(tf, body, size=13, color=MUTED, space_after=0, space_before=8)


def update_cover(slide):
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = shape.text_frame.text
        if "치이카와" in text:
            set_shape_text(
                shape,
                ["치이카와 굿즈, 정가 대비 중고가는", "무엇으로 예측되는가"],
                size=34,
                bold=True,
                color=INK,
            )
        elif "발표자" in text:
            set_shape_text(shape, ["발표자  202444004 김연우"], size=16, color=NAVY)
    # question pill
    round_rect(slide, Emu(480000), Emu(1680000), Emu(8200000), Emu(620000), TEAL_SOFT, line=None)
    add_textbox(
        slide,
        Emu(620000),
        Emu(1780000),
        Emu(7900000),
        Emu(450000),
        "캐릭터 · 품목 · 한정·콜라보 여부만으로 프리미엄율을 예측할 수 있는가",
        size=16,
        bold=True,
        color=TEAL_DEEP,
    )


def update_data_slide(slide):
    # Remove old table and previous text boxes we may have added; keep pictures.
    remove_shapes(slide, lambda s: s.has_table or (s.has_text_frame and s.shape_type != MSO_SHAPE_TYPE.PICTURE and "그림" not in s.name))

    title_bar(slide, "데이터 한눈에")

    rows = [
        ("출처", "번개장터 240건  ·  네이버카페 호가 1건"),
        ("기간", "2026-11-27  ·  2026-12-05  ·  2026-12-07"),
        ("분석 건수", "241건  (검토 242건 중 카드 1건 제외)"),
        ("가격의 의미", "241건 모두 체결가가 아닌 호가"),
        ("예측 대상", "프리미엄율 = 가격 ÷ 정가"),
    ]
    top = Emu(1180000)
    for i, (label, value) in enumerate(rows):
        kv_row(slide, Emu(1700000), top + Emu(i * 720000), Emu(8200000), Emu(650000), label, value, alt=(i % 2 == 1))

    # highlight median
    metric_card(
        slide,
        Emu(1700000),
        Emu(4900000),
        Emu(3900000),
        Emu(1400000),
        "전체 중앙값",
        "3.123",
        "정가의 약 3.1배 호가",
        fill=CREAM,
        value_color=CORAL,
    )
    metric_card(
        slide,
        Emu(5800000),
        Emu(4900000),
        Emu(4100000),
        Emu(1400000),
        "품목 구성",
        "4종",
        "특전 · 인형 · 키링 · 팝콘통",
        fill=TEAL_SOFT,
        value_color=TEAL_DEEP,
    )
    add_textbox(
        slide,
        Emu(1700000),
        Emu(6400000),
        Emu(8200000),
        Emu(350000),
        "매장 상품은 공식 판매가  ·  무료 특전은 영화표 1매(14,000원)를 정가로 둠",
        size=12,
        color=MUTED,
        align=PP_ALIGN.CENTER,
    )


def fill_eda_slide(slide):
    remove_shapes(slide, lambda s: s.shape_type != MSO_SHAPE_TYPE.PICTURE)
    title_bar(slide, "탐색 결과")

    # chart frame
    round_rect(slide, Emu(250000), Emu(1150000), Emu(7600000), Emu(5200000), WHITE, line=LINE)
    add_picture_safe(slide, FIG / "08_keyword_median.png", Emu(350000), Emu(1250000), width=Emu(7400000))

    # right stack of metric cards
    metric_card(slide, Emu(8050000), Emu(1150000), Emu(3800000), Emu(1450000), "전체 중앙값", "3.123", "241건 기준", CREAM, CORAL)
    metric_card(slide, Emu(8050000), Emu(2750000), Emu(3800000), Emu(1450000), "가장 높음", "8.451", "치이카와 9090", CORAL_SOFT, CORAL)
    metric_card(slide, Emu(8050000), Emu(4350000), Emu(3800000), Emu(1450000), "가장 낮음", "1.129", "치이카와 팝콘통", TEAL_SOFT, TEAL_DEEP)

    round_rect(slide, Emu(8050000), Emu(5950000), Emu(3800000), Emu(650000), LAVENDER, line=None)
    add_textbox(
        slide,
        Emu(8250000),
        Emu(6050000),
        Emu(3400000),
        Emu(500000),
        "같은 우사기라도 트리 4.333 · ANA 2.092",
        size=12,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.CENTER,
    )


def fill_method_slide(slide):
    remove_shapes(slide, lambda s: True)
    # soft bg
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), Emu(12192000), Emu(6858000))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SKY
    bg.line.fill.background()

    title_bar(slide, "분석 방법")

    round_rect(slide, Emu(400000), Emu(1180000), Emu(11400000), Emu(1200000), WHITE, line=LINE)
    add_textbox(slide, Emu(600000), Emu(1300000), Emu(11000000), Emu(400000), "설명 변수", size=13, bold=True, color=MUTED)
    # feature chips
    chips = ["캐릭터", "품목", "한정여부", "콜라보여부", "구성"]
    x = Emu(600000)
    for chip in chips:
        w = Emu(1600000)
        pill(slide, x, Emu(1750000), w, Emu(420000), chip, TEAL, WHITE, 13, True)
        x += Emu(1750000)
    add_textbox(
        slide,
        Emu(9400000),
        Emu(1750000),
        Emu(2200000),
        Emu(420000),
        "80 / 20  ·  RMSE",
        size=13,
        bold=True,
        color=TEAL_DEEP,
        align=PP_ALIGN.CENTER,
    )

    model_card(
        slide,
        Emu(400000),
        Emu(2700000),
        Emu(3600000),
        Emu(2600000),
        "기준",
        TEAL,
        "선형회귀",
        "속성만으로 설명되는\n평균적인 관계를 본다",
    )
    model_card(
        slide,
        Emu(4300000),
        Emu(2700000),
        Emu(3600000),
        Emu(2600000),
        "비교",
        CORAL,
        "Random Forest",
        "속성 조합의 비선형\n관계를 학습한다",
    )
    model_card(
        slide,
        Emu(8200000),
        Emu(2700000),
        Emu(3600000),
        Emu(2600000),
        "비교",
        RGBColor(0xC9, 0xA2, 0x4A),
        "XGBoost",
        "같은 분할에서\n트리 부스팅을 비교한다",
    )

    round_rect(slide, Emu(400000), Emu(5550000), Emu(11400000), Emu(900000), CREAM, line=None)
    add_textbox(
        slide,
        Emu(600000),
        Emu(5750000),
        Emu(11000000),
        Emu(550000),
        "통계 모형만으로 끝내지 않았다  ·  1.5배 이상 분류는 보조 결과이며 결론은 회귀를 따른다",
        size=14,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.CENTER,
    )


def fill_performance_slide(slide):
    remove_shapes(slide, lambda s: True)
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), Emu(12192000), Emu(6858000))
    bg.fill.solid()
    bg.fill.fore_color.rgb = LAVENDER
    bg.line.fill.background()

    title_bar(slide, "모델 성능 비교")

    round_rect(slide, Emu(350000), Emu(1150000), Emu(6200000), Emu(5000000), WHITE, line=LINE)
    add_picture_safe(slide, FIG / "05_model_rmse.png", Emu(500000), Emu(1350000), width=Emu(5800000))

    metric_card(
        slide,
        Emu(6800000),
        Emu(1150000),
        Emu(5000000),
        Emu(1900000),
        "Best  ·  Random Forest",
        "1.338",
        "검증 RMSE  ·  선형회귀보다 0.078 낮음",
        fill=CORAL_SOFT,
        value_color=CORAL,
    )

    # compact comparison cards
    comps = [
        ("선형회귀", "1.416", TEAL_SOFT, TEAL_DEEP),
        ("XGBoost", "1.374", CREAM, RGBColor(0xB0, 0x86, 0x2E)),
        ("기준선", "1.900", MINT, NAVY),
    ]
    top = Emu(3300000)
    for i, (name, val, fill, color) in enumerate(comps):
        left = Emu(6800000)
        round_rect(slide, left, top + Emu(i * 950000), Emu(5000000), Emu(850000), fill, line=LINE)
        add_textbox(slide, left + Emu(220000), top + Emu(i * 950000) + Emu(220000), Emu(2400000), Emu(450000), name, size=14, bold=True, color=MUTED)
        add_textbox(
            slide,
            left + Emu(2800000),
            top + Emu(i * 950000) + Emu(180000),
            Emu(1900000),
            Emu(520000),
            val,
            size=24,
            bold=True,
            color=color,
            align=PP_ALIGN.RIGHT,
        )


def fill_importance_slide(slide):
    remove_shapes(slide, lambda s: True)
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), Emu(12192000), Emu(6858000))
    bg.fill.solid()
    bg.fill.fore_color.rgb = MINT
    bg.line.fill.background()

    title_bar(slide, "주요 영향 요인")

    round_rect(slide, Emu(300000), Emu(1150000), Emu(6900000), Emu(5200000), WHITE, line=LINE)
    add_picture_safe(slide, FIG / "06_feature_importance.png", Emu(450000), Emu(1300000), width=Emu(6600000))

    # rank cards
    round_rect(slide, Emu(7500000), Emu(1150000), Emu(4300000), Emu(2100000), WHITE, line=LINE)
    pill(slide, Emu(7750000), Emu(1350000), Emu(900000), Emu(400000), "1순위", CORAL, WHITE, 12, True)
    add_textbox(slide, Emu(7750000), Emu(1900000), Emu(3800000), Emu(500000), "품목_인형", size=22, bold=True, color=NAVY)
    add_textbox(slide, Emu(7750000), Emu(2500000), Emu(3800000), Emu(450000), "중요도  0.222", size=18, bold=True, color=CORAL)

    round_rect(slide, Emu(7500000), Emu(3450000), Emu(4300000), Emu(2100000), WHITE, line=LINE)
    pill(slide, Emu(7750000), Emu(3650000), Emu(900000), Emu(400000), "2순위", TEAL, WHITE, 12, True)
    add_textbox(slide, Emu(7750000), Emu(4200000), Emu(3800000), Emu(500000), "품목_키링", size=22, bold=True, color=NAVY)
    add_textbox(slide, Emu(7750000), Emu(4800000), Emu(3800000), Emu(450000), "중요도  0.183", size=18, bold=True, color=TEAL_DEEP)

    round_rect(slide, Emu(7500000), Emu(5750000), Emu(4300000), Emu(850000), CREAM, line=None)
    add_textbox(
        slide,
        Emu(7700000),
        Emu(5900000),
        Emu(3900000),
        Emu(600000),
        "품목은 극장 상품과 인형을 나눈다\n키링 7건 중 6건이 9090",
        size=12,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.CENTER,
    )


def fill_action_slide(slide):
    remove_shapes(slide, lambda s: True)
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), Emu(12192000), Emu(6858000))
    bg.fill.solid()
    bg.fill.fore_color.rgb = PEACH
    bg.line.fill.background()

    title_bar(slide, "실행 제언과 한계")

    # left card
    round_rect(slide, Emu(350000), Emu(1150000), Emu(5600000), Emu(4300000), WHITE, line=LINE)
    pill(slide, Emu(550000), Emu(1350000), Emu(1400000), Emu(400000), "실행 제언", TEAL, WHITE, 12, True)

    box = slide.shapes.add_textbox(Emu(550000), Emu(1950000), Emu(5100000), Emu(3200000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "매장"
    set_run_font(run, 15, bold=True, color=TEAL_DEEP)
    add_paragraph(tf, "9090 · 랏코 · 콩쿠리 · 트리 마스코트는\n정가 입고 때 1인 수량을 둔다", size=14, color=INK, space_after=14, space_before=4)
    add_paragraph(tf, "구매자", size=15, bold=True, color=TEAL_DEEP, space_after=4)
    add_paragraph(tf, "우사기라는 이름만으로 배율을 정하지 않는다\n호가÷정가를 상품군 중앙값과 비교한다", size=14, color=INK, space_after=16)
    add_paragraph(tf, "9090 8.5  ·  랏코 5.7  ·  트리 4.3\n팝콘통 1.1  ·  풀백카 1.4", size=13, bold=True, color=CORAL, space_after=0)

    # right card
    round_rect(slide, Emu(6200000), Emu(1150000), Emu(5600000), Emu(4300000), WHITE, line=LINE)
    pill(slide, Emu(6400000), Emu(1350000), Emu(1100000), Emu(400000), "한계", CORAL, WHITE, 12, True)

    box = slide.shapes.add_textbox(Emu(6400000), Emu(1950000), Emu(5100000), Emu(3200000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "호가 자료"
    set_run_font(run, 15, bold=True, color=CORAL)
    add_paragraph(tf, "241건이 모두 호가라서\n실제 체결 금액과 다를 수 있다", size=14, color=INK, space_after=14, space_before=4)
    add_paragraph(tf, "정가 가정", size=15, bold=True, color=CORAL, space_after=4)
    add_paragraph(tf, "무료 특전은 영화표 14,000원을 정가로 두었다\n엔화 상품은 2026-12-07 환율로 환산했다", size=14, color=INK, space_after=0)

    round_rect(slide, Emu(350000), Emu(5700000), Emu(11450000), Emu(750000), CREAM, line=None)
    add_textbox(
        slide,
        Emu(550000),
        Emu(5850000),
        Emu(11000000),
        Emu(500000),
        "수집일 2026-11-27 · 2026-12-05 · 2026-12-07   ·   이후 재입고가 나오면 배율은 달라질 수 있다",
        size=13,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.CENTER,
    )


def add_backup_slides(prs):
    blank = prs.slide_layouts[6]

    s = prs.slides.add_slide(blank)
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), Emu(12192000), Emu(6858000))
    bg.fill.solid()
    bg.fill.fore_color.rgb = SKY
    bg.line.fill.background()
    title_bar(s, "Q&A  ·  성능 지표")
    metric_card(s, Emu(400000), Emu(1200000), Emu(3600000), Emu(2000000), "Random Forest", "1.338", "검증 RMSE", CORAL_SOFT, CORAL)
    metric_card(s, Emu(4300000), Emu(1200000), Emu(3600000), Emu(2000000), "XGBoost", "1.374", "검증 RMSE", CREAM, RGBColor(0xB0, 0x86, 0x2E))
    metric_card(s, Emu(8200000), Emu(1200000), Emu(3600000), Emu(2000000), "선형회귀", "1.416", "검증 RMSE", TEAL_SOFT, TEAL_DEEP)
    round_rect(s, Emu(400000), Emu(3500000), Emu(11400000), Emu(2800000), WHITE, line=LINE)
    box = s.shapes.add_textbox(Emu(700000), Emu(3800000), Emu(10800000), Emu(2300000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "보조 분류  ·  프리미엄율 1.5 이상"
    set_run_font(run, 16, bold=True, color=TEAL_DEEP)
    add_paragraph(tf, "세 모형 모두  Accuracy 0.878  ·  Precision 0.951  ·  Recall 0.907", size=18, bold=True, color=INK, space_before=12)
    add_paragraph(tf, "Accuracy는 전부 1.5 이상으로 볼 때의 값과 같아 순위를 나누지 않는다", size=14, color=MUTED, space_before=10)

    s = prs.slides.add_slide(blank)
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), Emu(12192000), Emu(6858000))
    bg.fill.solid()
    bg.fill.fore_color.rgb = CREAM
    bg.line.fill.background()
    title_bar(s, "Q&A  ·  전처리 기준")
    items = [
        ("242 → 241", "프리미엄율 0.2 미만 카드 매물 1건 제외"),
        ("공식", "프리미엄율 = 가격 ÷ 정가"),
        ("특전 정가", "관람료 14,000원  ·  2개·3개는 배수"),
        ("상관", "한정여부 0.159  ·  콜라보여부 −0.088"),
    ]
    for i, (label, value) in enumerate(items):
        kv_row(s, Emu(900000), Emu(1200000) + Emu(i * 1100000), Emu(10400000), Emu(950000), label, value, alt=i % 2 == 1)

    s = prs.slides.add_slide(blank)
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(0), Emu(0), Emu(12192000), Emu(6858000))
    bg.fill.solid()
    bg.fill.fore_color.rgb = TEAL_SOFT
    bg.line.fill.background()
    title_bar(s, "Q&A  ·  데이터 출처")
    round_rect(s, Emu(700000), Emu(1200000), Emu(10800000), Emu(4800000), WHITE, line=LINE)
    box = s.shapes.add_textbox(Emu(1000000), Emu(1500000), Emu(10200000), Emu(4200000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "데이터"
    set_run_font(run, 16, bold=True, color=TEAL)
    add_paragraph(tf, "번개장터  https://m.bunjang.co.kr/search/products", size=14, color=INK, space_before=8)
    add_paragraph(tf, "정가표 retail_prices.csv  ·  매물 listings.csv", size=14, color=INK)
    add_paragraph(tf, "ANA 공식가  chiikawamarket.jp", size=14, color=INK, space_after=18)
    add_paragraph(tf, "생성형 AI", size=16, bold=True, color=TEAL, space_after=6)
    add_paragraph(tf, "Cursor의 Grok  ·  수집 스크립트, 분석 코드, 표·그림, 초고 수치 문장", size=14, color=INK)
    add_paragraph(tf, "매물 호가와 정가 기입은 작성자가 확인한 값이다", size=13, color=MUTED, space_before=8)


def add_reason_callout(slide):
    round_rect(slide, Emu(220000), Emu(5750000), Emu(8600000), Emu(780000), CREAM)
    add_textbox(
        slide,
        Emu(400000),
        Emu(5900000),
        Emu(8200000),
        Emu(500000),
        "관심 증가보다, 어떤 속성이 웃돈을 만드는지가 이번 질문이다",
        size=16,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.CENTER,
    )


def main():
    if not TEMPLATE.exists():
        raise FileNotFoundError(TEMPLATE)
    shutil.copy2(TEMPLATE, OUT)
    prs = Presentation(str(OUT))

    update_cover(prs.slides[0])
    add_reason_callout(prs.slides[2])
    update_data_slide(prs.slides[5])
    fill_eda_slide(prs.slides[7])
    fill_method_slide(prs.slides[9])
    fill_performance_slide(prs.slides[11])
    fill_importance_slide(prs.slides[13])
    fill_action_slide(prs.slides[15])
    add_backup_slides(prs)

    prs.save(str(OUT))
    print(f"saved {OUT} slides={len(prs.slides)}")


if __name__ == "__main__":
    main()
