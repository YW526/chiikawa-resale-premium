"""템플릿 없이 image/ 캐릭터로 새 발표 PPT를 만든다. PDF는 만들지 않는다.

실행:
    /opt/miniconda3/bin/python build_fresh_presentation.py
"""

from __future__ import annotations

import unicodedata
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "치이카와_리셀_발표.pptx"
ASSETS = ROOT / "_ppt_assets"
FIG = ROOT / "figures"

# Fresh palette: cool mint + ink, blush accent. Not the old yellow template.
BG = RGBColor(0xF4, 0xF8, 0xF6)
INK = RGBColor(0x1E, 0x2B, 0x2F)
MUTED = RGBColor(0x5E, 0x6F, 0x74)
TEAL = RGBColor(0x2F, 0x6F, 0x6A)
TEAL_SOFT = RGBColor(0xDD, 0xEE, 0xE9)
BLUSH = RGBColor(0xE8, 0x8B, 0x7A)
BLUSH_SOFT = RGBColor(0xFA, 0xE8, 0xE3)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD2, 0xE0, 0xDB)
SAND = RGBColor(0xEE, 0xF3, 0xE8)
GOLD = RGBColor(0xC4, 0x96, 0x3A)

FONT = "Gmarket Sans TTF Medium"
FONT_BOLD = "Gmarket Sans TTF Bold"

W = Emu(12192000)
H = Emu(6858000)


def font_run(run, size, bold=False, color=INK):
    name = FONT_BOLD if bold else FONT
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    r_pr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        node = r_pr.find(qn(tag))
        if node is None:
            node = r_pr.makeelement(qn(tag), {})
            r_pr.append(node)
        node.set("typeface", name)


def txt(slide, left, top, width, height, text, size=16, bold=False, color=INK, align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    font_run(run, size, bold=bold, color=color)
    return box


def para(tf, text, size=14, bold=False, color=INK, align=PP_ALIGN.LEFT, after=6, before=0):
    p = tf.add_paragraph()
    p.alignment = align
    p.space_after = Pt(after)
    p.space_before = Pt(before)
    run = p.add_run()
    run.text = text
    font_run(run, size, bold=bold, color=color)
    return p


def rect(slide, left, top, width, height, fill, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1)
    return s


def round_box(slide, left, top, width, height, fill, line=None, adj=0.12):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1)
    try:
        s.adjustments[0] = adj
    except Exception:
        pass
    return s


def asset(name: str) -> Path:
    # macOS paths are often NFD; source strings are usually NFC.
    candidates = [
        ASSETS / name,
        ASSETS / unicodedata.normalize("NFD", name),
        ASSETS / unicodedata.normalize("NFC", name),
    ]
    for path in candidates:
        if path.exists():
            return path
    target = unicodedata.normalize("NFC", name)
    for path in ASSETS.iterdir():
        if unicodedata.normalize("NFC", path.name) == target:
            return path
    raise FileNotFoundError(ASSETS / name)


def pic(slide, name, left, top, width=None, height=None):
    kwargs = {"image_file": str(asset(name)), "left": left, "top": top}
    if width is not None:
        kwargs["width"] = width
    if height is not None:
        kwargs["height"] = height
    return slide.shapes.add_picture(**kwargs)


def fig(slide, name, left, top, width=None, height=None):
    path = FIG / name
    kwargs = {"image_file": str(path), "left": left, "top": top}
    if width is not None:
        kwargs["width"] = width
    if height is not None:
        kwargs["height"] = height
    return slide.shapes.add_picture(**kwargs)


def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def paint_bg(slide, color=BG):
    rect(slide, Emu(0), Emu(0), W, H, color)


def rail(slide, color=TEAL):
    rect(slide, Emu(0), Emu(0), Emu(90000), H, color)


def header(slide, chapter, title):
    rail(slide)
    txt(slide, Emu(360000), Emu(260000), Emu(1800000), Emu(320000), chapter, size=12, bold=True, color=TEAL)
    txt(slide, Emu(360000), Emu(520000), Emu(9000000), Emu(520000), title, size=28, bold=True, color=INK)


def metric(slide, left, top, width, height, label, value, note, fill=WHITE, value_color=TEAL):
    round_box(slide, left, top, width, height, fill, LINE)
    box = slide.shapes.add_textbox(left + Emu(200000), top + Emu(180000), width - Emu(400000), height - Emu(320000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = label
    font_run(run, 12, bold=True, color=MUTED)
    para(tf, value, size=30, bold=True, color=value_color, after=4, before=6)
    para(tf, note, size=12, color=MUTED, after=0)


def chip(slide, left, top, width, height, text, fill=TEAL, color=WHITE):
    round_box(slide, left, top, width, height, fill, adj=0.4)
    txt(slide, left, top + Emu(70000), width, height - Emu(100000), text, size=12, bold=True, color=color, align=PP_ALIGN.CENTER)


# ---------- slides ----------

def slide_cover(prs):
    s = blank(prs)
    paint_bg(s, RGBColor(0xE9, 0xF3, 0xEF))
    # left panel
    rect(s, Emu(0), Emu(0), Emu(7000000), H, RGBColor(0xE9, 0xF3, 0xEF))
    rect(s, Emu(7000000), Emu(0), Emu(5192000), H, TEAL)

    txt(s, Emu(520000), Emu(700000), Emu(6000000), Emu(300000), "데이터분석 기말발표", size=14, bold=True, color=TEAL)
    txt(
        s,
        Emu(520000),
        Emu(1200000),
        Emu(6200000),
        Emu(1600000),
        "치이카와 굿즈,\n정가 대비 중고가는\n무엇으로 예측되는가",
        size=34,
        bold=True,
        color=INK,
    )
    round_box(s, Emu(520000), Emu(3200000), Emu(6000000), Emu(900000), WHITE, LINE)
    txt(
        s,
        Emu(700000),
        Emu(3400000),
        Emu(5600000),
        Emu(600000),
        "캐릭터 · 품목 · 한정·콜라보 여부만으로\n프리미엄율을 예측할 수 있는가",
        size=15,
        bold=True,
        color=TEAL,
    )
    txt(s, Emu(520000), Emu(4500000), Emu(5000000), Emu(500000), "202444004  김연우", size=16, bold=True, color=INK)

    # characters on teal panel
    pic(s, "엄지척 치이.png", Emu(7600000), Emu(900000), width=Emu(3800000))
    pic(s, "딸기모몽가.png", Emu(9300000), Emu(4300000), width=Emu(2400000))
    pic(s, "하치이 굿포즈.png", Emu(7200000), Emu(4500000), width=Emu(2000000))


def slide_reason(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "01  주제", "왜 이 주제인가")
    pic(s, "인어의섬치이.png", Emu(9200000), Emu(200000), width=Emu(2600000))

    round_box(s, Emu(360000), Emu(1300000), Emu(8400000), Emu(1600000), WHITE, LINE)
    box = s.shapes.add_textbox(Emu(560000), Emu(1500000), Emu(8000000), Emu(1300000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "극장판 이후, 품절과 중고 웃돈이 같이 나타났다"
    font_run(run, 18, bold=True, color=INK)
    para(tf, "같은 검색 결과 안에도 정가 근처 매물과 몇 배 매물이 섞여 있다.\n관심 증가보다, 어떤 속성이 웃돈을 만드는지가 이번 질문이다.", size=14, color=MUTED, before=10)

    metric(s, Emu(360000), Emu(3200000), Emu(3600000), Emu(2200000), "번개장터 검색량", "약 14배", "10월 1주 vs 7월 1주", BLUSH_SOFT, BLUSH)
    metric(s, Emu(4200000), Emu(3200000), Emu(3600000), Emu(2200000), "안전결제 거래", "약 9.6배", "같은 기간 비교", TEAL_SOFT, TEAL)
    metric(s, Emu(8040000), Emu(3200000), Emu(3600000), Emu(2200000), "팝콘통 정가", "29,000", "중고 호가는 그보다 위", SAND, GOLD)

    pic(s, "호박우사기.png", Emu(9800000), Emu(5200000), width=Emu(1800000))


def slide_data(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "02  데이터", "분석에 쓴 매물")
    pic(s, "3인방1.png", Emu(9800000), Emu(150000), width=Emu(2000000))

    rows = [
        ("출처", "번개장터 240건 · 네이버카페 호가 1건"),
        ("기간", "2026-11-27 · 2026-12-05 · 2026-12-07"),
        ("분석 건수", "241건  (검토 242건 중 카드 1건 제외)"),
        ("가격", "모두 체결가가 아닌 호가"),
        ("타깃", "프리미엄율 = 가격 ÷ 정가"),
    ]
    for i, (k, v) in enumerate(rows):
        top = Emu(1250000) + Emu(i * 700000)
        round_box(s, Emu(360000), top, Emu(7600000), Emu(620000), WHITE, LINE)
        chip(s, Emu(520000), top + Emu(120000), Emu(1600000), Emu(380000), k, TEAL, WHITE)
        txt(s, Emu(2400000), top + Emu(160000), Emu(5300000), Emu(360000), v, size=15, color=INK)

    metric(s, Emu(8300000), Emu(1250000), Emu(3400000), Emu(1800000), "전체 중앙값", "3.123", "정가의 약 3.1배", BLUSH_SOFT, BLUSH)
    metric(s, Emu(8300000), Emu(3300000), Emu(3400000), Emu(1800000), "품목", "4종", "특전 · 인형 · 키링 · 팝콘통", TEAL_SOFT, TEAL)

    txt(
        s,
        Emu(360000),
        Emu(5000000),
        Emu(7600000),
        Emu(700000),
        "매장 상품은 공식 판매가  ·  무료 특전은 영화표 1매(14,000원)를 정가로 둠",
        size=12,
        color=MUTED,
    )
    pic(s, "우사기목차.png", Emu(9000000), Emu(5300000), width=Emu(2400000))


def slide_eda(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "03  탐색", "상품군마다 이미 갈린다")
    pic(s, "치이목차.png", Emu(10200000), Emu(180000), width=Emu(1600000))

    round_box(s, Emu(300000), Emu(1150000), Emu(7400000), Emu(5200000), WHITE, LINE)
    fig(s, "08_keyword_median.png", Emu(400000), Emu(1250000), width=Emu(7200000))

    metric(s, Emu(7900000), Emu(1150000), Emu(3900000), Emu(1450000), "전체 중앙값", "3.123", "241건", WHITE, TEAL)
    metric(s, Emu(7900000), Emu(2750000), Emu(3900000), Emu(1450000), "최고  9090", "8.451", "정가의 약 8.5배", BLUSH_SOFT, BLUSH)
    metric(s, Emu(7900000), Emu(4350000), Emu(3900000), Emu(1450000), "최저  팝콘통", "1.129", "정가 근처", TEAL_SOFT, TEAL)

    round_box(s, Emu(7900000), Emu(5950000), Emu(3900000), Emu(550000), SAND)
    txt(s, Emu(8100000), Emu(6050000), Emu(3500000), Emu(400000), "같은 우사기라도 트리 4.33 · ANA 2.09", size=11, bold=True, color=INK, align=PP_ALIGN.CENTER)


def slide_method(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "04  방법", "같은 분할에서 세 모형을 비교")
    pic(s, "모몽가목차.png", Emu(10000000), Emu(150000), width=Emu(1800000))

    round_box(s, Emu(360000), Emu(1200000), Emu(11450000), Emu(1100000), WHITE, LINE)
    txt(s, Emu(560000), Emu(1320000), Emu(3000000), Emu(300000), "설명 변수", size=12, bold=True, color=MUTED)
    chips = ["캐릭터", "품목", "한정여부", "콜라보여부", "구성"]
    x = Emu(560000)
    for c in chips:
        chip(s, x, Emu(1680000), Emu(1600000), Emu(420000), c)
        x += Emu(1750000)
    txt(s, Emu(9400000), Emu(1680000), Emu(2200000), Emu(420000), "80/20  ·  RMSE", size=13, bold=True, color=TEAL, align=PP_ALIGN.CENTER)

    cards = [
        ("기준", "선형회귀", "속성만으로 설명되는\n평균 관계를 본다", TEAL),
        ("비교", "Random Forest", "속성 조합의 비선형\n관계를 학습한다", BLUSH),
        ("비교", "XGBoost", "같은 분할에서\n트리 부스팅을 비교한다", GOLD),
    ]
    for i, (badge, title, body, color) in enumerate(cards):
        left = Emu(360000) + Emu(i * 3850000)
        round_box(s, left, Emu(2600000), Emu(3650000), Emu(2600000), WHITE, LINE)
        chip(s, left + Emu(220000), Emu(2820000), Emu(1100000), Emu(380000), badge, color)
        txt(s, left + Emu(220000), Emu(3400000), Emu(3200000), Emu(500000), title, size=20, bold=True, color=INK)
        txt(s, left + Emu(220000), Emu(4000000), Emu(3200000), Emu(900000), body, size=14, color=MUTED)

    round_box(s, Emu(360000), Emu(5500000), Emu(11450000), Emu(900000), TEAL_SOFT)
    txt(
        s,
        Emu(560000),
        Emu(5700000),
        Emu(11000000),
        Emu(550000),
        "통계 모형만으로 끝내지 않았다  ·  1.5배 이상 분류는 보조이며 결론은 회귀를 따른다",
        size=14,
        bold=True,
        color=TEAL,
        align=PP_ALIGN.CENTER,
    )
    pic(s, "랏코목차.png", Emu(10500000), Emu(2500000), width=Emu(1400000))


def slide_perf(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "05  성능", "검증 RMSE가 가장 낮은 모형")
    pic(s, "하치목차.png", Emu(10200000), Emu(160000), width=Emu(1600000))

    round_box(s, Emu(360000), Emu(1150000), Emu(6200000), Emu(5000000), WHITE, LINE)
    fig(s, "05_model_rmse.png", Emu(520000), Emu(1400000), width=Emu(5800000))

    metric(s, Emu(7100000), Emu(1150000), Emu(4600000), Emu(1900000), "Best  Random Forest", "1.338", "선형회귀보다 0.078 낮음", BLUSH_SOFT, BLUSH)

    comps = [
        ("선형회귀", "1.416", TEAL_SOFT, TEAL),
        ("XGBoost", "1.374", SAND, GOLD),
        ("학습 평균 기준", "1.900", WHITE, MUTED),
    ]
    for i, (name, val, fill, color) in enumerate(comps):
        top = Emu(3300000) + Emu(i * 950000)
        round_box(s, Emu(7100000), top, Emu(4600000), Emu(850000), fill, LINE)
        txt(s, Emu(7350000), top + Emu(240000), Emu(2200000), Emu(400000), name, size=14, bold=True, color=MUTED)
        txt(s, Emu(9600000), top + Emu(180000), Emu(1800000), Emu(500000), val, size=24, bold=True, color=color, align=PP_ALIGN.RIGHT)


def slide_importance(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "06  영향 요인", "예측에 쓰인 속성 순위")
    pic(s, "시사목차.png", Emu(10200000), Emu(160000), width=Emu(1600000))

    round_box(s, Emu(300000), Emu(1150000), Emu(6800000), Emu(5000000), WHITE, LINE)
    fig(s, "06_feature_importance.png", Emu(450000), Emu(1300000), width=Emu(6500000))

    round_box(s, Emu(7200000), Emu(1150000), Emu(4500000), Emu(2100000), WHITE, LINE)
    chip(s, Emu(7450000), Emu(1350000), Emu(1100000), Emu(380000), "1순위", BLUSH)
    txt(s, Emu(7450000), Emu(1900000), Emu(4000000), Emu(450000), "품목_인형", size=24, bold=True, color=INK)
    txt(s, Emu(7450000), Emu(2500000), Emu(4000000), Emu(400000), "중요도  0.222", size=16, bold=True, color=BLUSH)

    round_box(s, Emu(7200000), Emu(3450000), Emu(4500000), Emu(2100000), WHITE, LINE)
    chip(s, Emu(7450000), Emu(3650000), Emu(1100000), Emu(380000), "2순위", TEAL)
    txt(s, Emu(7450000), Emu(4200000), Emu(4000000), Emu(450000), "품목_키링", size=24, bold=True, color=INK)
    txt(s, Emu(7450000), Emu(4800000), Emu(4000000), Emu(400000), "중요도  0.183", size=16, bold=True, color=TEAL)

    round_box(s, Emu(7200000), Emu(5750000), Emu(4500000), Emu(700000), SAND)
    txt(
        s,
        Emu(7400000),
        Emu(5880000),
        Emu(4100000),
        Emu(500000),
        "키링 7건 중 6건이 9090\n같은 우사기 인형은 속성만으로 안 갈린다",
        size=11,
        bold=True,
        color=INK,
        align=PP_ALIGN.CENTER,
    )


def slide_action(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "07  제언", "실행과 한계")
    pic(s, "나뭇잎뭉치잡은치이.png", Emu(10000000), Emu(120000), width=Emu(1800000))

    round_box(s, Emu(360000), Emu(1200000), Emu(5600000), Emu(4000000), WHITE, LINE)
    chip(s, Emu(560000), Emu(1400000), Emu(1400000), Emu(380000), "실행 제언", TEAL)
    box = s.shapes.add_textbox(Emu(560000), Emu(2000000), Emu(5000000), Emu(2900000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "매장"
    font_run(run, 15, bold=True, color=TEAL)
    para(tf, "9090 · 랏코 · 콩쿠리 · 트리 마스코트는\n정가 입고 때 1인 수량을 둔다", size=14, color=INK, before=4, after=14)
    para(tf, "구매자", size=15, bold=True, color=TEAL, after=4)
    para(tf, "우사기라는 이름만으로 배율을 정하지 않는다\n호가÷정가를 상품군 중앙값과 비교한다", size=14, color=INK, after=14)
    para(tf, "9090 8.5  ·  랏코 5.7  ·  트리 4.3\n팝콘통 1.1  ·  풀백카 1.4", size=13, bold=True, color=BLUSH, after=0)

    round_box(s, Emu(6200000), Emu(1200000), Emu(5400000), Emu(4000000), WHITE, LINE)
    chip(s, Emu(6400000), Emu(1400000), Emu(1100000), Emu(380000), "한계", BLUSH)
    box = s.shapes.add_textbox(Emu(6400000), Emu(2000000), Emu(4900000), Emu(2900000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "호가 자료"
    font_run(run, 15, bold=True, color=BLUSH)
    para(tf, "241건이 모두 호가라서\n실제 체결 금액과 다를 수 있다", size=14, color=INK, before=4, after=14)
    para(tf, "정가 가정", size=15, bold=True, color=BLUSH, after=4)
    para(tf, "무료 특전은 영화표 14,000원을 정가로 두었다\n엔화 상품은 2026-12-07 환율로 환산했다", size=14, color=INK, after=0)

    round_box(s, Emu(360000), Emu(5450000), Emu(11240000), Emu(900000), TEAL_SOFT)
    txt(
        s,
        Emu(560000),
        Emu(5650000),
        Emu(10800000),
        Emu(550000),
        "수집일 2026-11-27 · 2026-12-05 · 2026-12-07   ·   이후 재입고가 나오면 배율은 달라질 수 있다",
        size=13,
        bold=True,
        color=TEAL,
        align=PP_ALIGN.CENTER,
    )
    pic(s, "유치원생 모몽가.png", Emu(10000000), Emu(5200000), width=Emu(1800000))


def slide_qa_metrics(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "Q&A", "성능 지표")
    pic(s, "쿠리만쥬목차.png", Emu(10200000), Emu(160000), width=Emu(1600000))
    metric(s, Emu(360000), Emu(1250000), Emu(3600000), Emu(2000000), "Random Forest", "1.338", "검증 RMSE", BLUSH_SOFT, BLUSH)
    metric(s, Emu(4200000), Emu(1250000), Emu(3600000), Emu(2000000), "XGBoost", "1.374", "검증 RMSE", SAND, GOLD)
    metric(s, Emu(8040000), Emu(1250000), Emu(3600000), Emu(2000000), "선형회귀", "1.416", "검증 RMSE", TEAL_SOFT, TEAL)
    round_box(s, Emu(360000), Emu(3600000), Emu(11440000), Emu(2500000), WHITE, LINE)
    box = s.shapes.add_textbox(Emu(600000), Emu(3900000), Emu(10900000), Emu(2000000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "보조 분류  ·  프리미엄율 1.5 이상"
    font_run(run, 16, bold=True, color=TEAL)
    para(tf, "세 모형 모두  Accuracy 0.878  ·  Precision 0.951  ·  Recall 0.907", size=18, bold=True, color=INK, before=12)
    para(tf, "Accuracy는 전부 1.5 이상으로 볼 때의 값과 같아 순위를 나누지 않는다", size=14, color=MUTED, before=10)


def slide_qa_prep(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "Q&A", "전처리 기준")
    pic(s, "카니목차.png", Emu(10200000), Emu(160000), width=Emu(1600000))
    items = [
        ("242 → 241", "프리미엄율 0.2 미만 카드 매물 1건 제외"),
        ("공식", "프리미엄율 = 가격 ÷ 정가"),
        ("특전 정가", "관람료 14,000원  ·  2개·3개는 배수"),
        ("상관", "한정여부 0.159  ·  콜라보여부 −0.088"),
    ]
    for i, (k, v) in enumerate(items):
        top = Emu(1250000) + Emu(i * 1100000)
        round_box(s, Emu(360000), top, Emu(11200000), Emu(950000), WHITE, LINE)
        chip(s, Emu(560000), top + Emu(260000), Emu(2200000), Emu(420000), k, TEAL if i % 2 == 0 else BLUSH)
        txt(s, Emu(3100000), top + Emu(280000), Emu(8000000), Emu(450000), v, size=16, color=INK)


def slide_qa_source(prs):
    s = blank(prs)
    paint_bg(s)
    header(s, "Q&A", "데이터 출처")
    pic(s, "겨울모몽가.png", Emu(9800000), Emu(120000), width=Emu(2000000))
    round_box(s, Emu(360000), Emu(1250000), Emu(11200000), Emu(4700000), WHITE, LINE)
    box = s.shapes.add_textbox(Emu(700000), Emu(1550000), Emu(10400000), Emu(4000000))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "데이터"
    font_run(run, 16, bold=True, color=TEAL)
    para(tf, "번개장터  https://m.bunjang.co.kr/search/products", size=14, color=INK, before=10)
    para(tf, "정가표 retail_prices.csv  ·  매물 listings.csv", size=14, color=INK)
    para(tf, "ANA 공식가  chiikawamarket.jp", size=14, color=INK, after=18)
    para(tf, "생성형 AI", size=16, bold=True, color=TEAL, after=6)
    para(tf, "Cursor의 Grok  ·  수집 스크립트, 분석 코드, 표·그림, 초고 수치 문장", size=14, color=INK)
    para(tf, "매물 호가와 정가 기입은 작성자가 확인한 값이다", size=13, color=MUTED, before=10)
    pic(s, "배경모몽가.png", Emu(9000000), Emu(4200000), width=Emu(2600000))


def slide_end(prs):
    s = blank(prs)
    paint_bg(s, RGBColor(0xE9, 0xF3, 0xEF))
    rect(s, Emu(0), Emu(0), Emu(90000), H, TEAL)
    txt(s, Emu(700000), Emu(2200000), Emu(7000000), Emu(800000), "들어 주셔서 감사합니다", size=34, bold=True, color=INK)
    txt(s, Emu(700000), Emu(3200000), Emu(7000000), Emu(500000), "질문 있으시면 말씀해 주세요", size=18, color=MUTED)
    txt(s, Emu(700000), Emu(4200000), Emu(7000000), Emu(400000), "202444004  김연우", size=16, bold=True, color=TEAL)
    pic(s, "입벌린치이.png", Emu(8500000), Emu(1800000), width=Emu(3000000))
    pic(s, "딸기모몽가.png", Emu(7000000), Emu(4200000), width=Emu(2200000))


def main():
    prs = Presentation()
    prs.slide_width = W
    prs.slide_height = H

    slide_cover(prs)
    slide_reason(prs)
    slide_data(prs)
    slide_eda(prs)
    slide_method(prs)
    slide_perf(prs)
    slide_importance(prs)
    slide_action(prs)
    slide_qa_metrics(prs)
    slide_qa_prep(prs)
    slide_qa_source(prs)
    slide_end(prs)

    prs.save(str(OUT))
    print(f"saved {OUT} slides={len(prs.slides)}")


if __name__ == "__main__":
    main()
