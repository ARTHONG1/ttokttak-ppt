from __future__ import annotations

from pathlib import Path
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from engine.ooxml_engine import A_NS, NS
from engine.original import normalize_new_chart_axes

NAVY = RGBColor(0x0F, 0x1E, 0x36)
SLATE_DARK = RGBColor(0x1E, 0x29, 0x3B)
SLATE_MUTED = RGBColor(0x64, 0x74, 0x8B)
TEAL = RGBColor(0x0F, 0x76, 0x6E)
BG_LIGHT = RGBColor(0xF8, 0xFA, 0xFC)
BORDER_GRAY = RGBColor(0xCB, 0xD5, 0xE1)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def _set_korean_run(run, text: str, size_pt: float, bold: bool = False, color: RGBColor = SLATE_DARK, font_name: str = "맑은 고딕"):
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find("a:ea", NS)
    if ea is None:
        ea = etree.SubElement(rpr, A_NS + "ea")
    ea.set("typeface", font_name)


def _clear_autoshape_shadow(shp):
    eff = shp._element.find("p:spPr/a:effectLst", NS)
    if eff is not None:
        shp._element.find("p:spPr", NS).remove(eff)
    st = shp._element.find("p:style/a:effectRef", NS)
    if st is not None:
        st.set("idx", "0")


def _add_header_bar(slide, section_tag: str, slide_title: str, page_no: str):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = BG_LIGHT

    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(960), Pt(8))
    top_bar.name = "상단_브랜드바"
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = NAVY
    top_bar.line.fill.background()
    _clear_autoshape_shadow(top_bar)

    tag_box = slide.shapes.add_textbox(Pt(44), Pt(24), Pt(320), Pt(22))
    tag_box.name = "섹션_분류"
    p = tag_box.text_frame.paragraphs[0]
    _set_korean_run(p.add_run(), section_tag, 11, bold=True, color=TEAL)

    title_box = slide.shapes.add_textbox(Pt(44), Pt(44), Pt(780), Pt(38))
    title_box.name = "슬라이드_제목"
    p2 = title_box.text_frame.paragraphs[0]
    _set_korean_run(p2.add_run(), slide_title, 24, bold=True, color=NAVY)

    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(44), Pt(88), Pt(872), Pt(1.5))
    divider.name = "헤더_구분선"
    divider.fill.solid()
    divider.fill.fore_color.rgb = BORDER_GRAY
    divider.line.fill.background()
    _clear_autoshape_shadow(divider)

    footer = slide.shapes.add_textbox(Pt(44), Pt(506), Pt(872), Pt(22))
    footer.name = "하단_기관표기"
    pf = footer.text_frame.paragraphs[0]
    _set_korean_run(pf.add_run(), "한국디지털혁신진흥원 · OOO본부  |  2025년도 경영실적 점검자료", 9.5, False, SLATE_MUTED)
    pf_right = slide.shapes.add_textbox(Pt(860), Pt(506), Pt(56), Pt(22))
    pf_right.name = "페이지_번호"
    pfr = pf_right.text_frame.paragraphs[0]
    pfr.alignment = PP_ALIGN.RIGHT
    _set_korean_run(pfr.add_run(), page_no, 9.5, True, SLATE_MUTED)


def build_sample_template(out_path: str | Path) -> Path:
    out = Path(out_path).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation()
    prs.slide_width = Inches(13.333333)  # 960 pt
    prs.slide_height = Inches(7.5)       # 540 pt
    blank_layout = prs.slide_layouts[6]

    # Slide 1: Institutional Cover
    s1 = prs.slides.add_slide(blank_layout)
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = NAVY

    accent_strip = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(18), Pt(540))
    accent_strip.name = "표지_좌측포인트"
    accent_strip.fill.solid()
    accent_strip.fill.fore_color.rgb = TEAL
    accent_strip.line.fill.background()
    _clear_autoshape_shadow(accent_strip)

    badge = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(68), Pt(128), Pt(190), Pt(30))
    badge.name = "표지_연도배지"
    badge.fill.solid()
    badge.fill.fore_color.rgb = TEAL
    badge.line.fill.background()
    _clear_autoshape_shadow(badge)
    badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    bp = badge.text_frame.paragraphs[0]
    bp.alignment = PP_ALIGN.CENTER
    _set_korean_run(bp.add_run(), "2025년도 정기 경영보고", 12, True, WHITE)

    main_title = s1.shapes.add_textbox(Pt(68), Pt(178), Pt(820), Pt(120))
    main_title.name = "표지_메인타이틀"
    mtp = main_title.text_frame.paragraphs[0]
    _set_korean_run(mtp.add_run(), "2025년도 주요 사업실적 및\n핵심 과제 추진 현황", 38, True, WHITE)

    sub_title = s1.shapes.add_textbox(Pt(68), Pt(322), Pt(760), Pt(54))
    sub_title.name = "표지_서브타이틀"
    stp = sub_title.text_frame.paragraphs[0]
    _set_korean_run(stp.add_run(), "주관부서: OOO본부  |  작성기준일: 2025. 11. 000", 15, False, RGBColor(0xCB, 0xD5, 0xE1))

    # Slide 2: Quantitative Table + Native Column Chart
    s2 = prs.slides.add_slide(blank_layout)
    _add_header_bar(s2, "01. 정량 경영실적 총괄", "2025년도 부문별 사업수익 및 분기 추이", "02")

    kpi_banner = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(44), Pt(104), Pt(872), Pt(44))
    kpi_banner.name = "핵심요약_배너"
    kpi_banner.adjustments[0] = 0.12
    kpi_banner.fill.solid()
    kpi_banner.fill.fore_color.rgb = RGBColor(0xE6, 0xF4, 0xF1)
    kpi_banner.line.color.rgb = TEAL
    kpi_banner.line.width = Pt(1)
    _clear_autoshape_shadow(kpi_banner)
    kpi_banner.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    kpi_banner.text_frame.margin_left = Pt(16)
    kp = kpi_banner.text_frame.paragraphs[0]
    _set_korean_run(kp.add_run(), "핵심 요약: ", 13, True, TEAL)
    _set_korean_run(kp.add_run(), "2025년 연간 누적 수익 000억 원 달성 (전년 대비 +0.0% 성장)", 13, False, SLATE_DARK)

    tbl_shape = s2.shapes.add_table(4, 4, Pt(44), Pt(166), Pt(424), Pt(296))
    tbl_shape.name = "사업실적_요약표"
    tbl = tbl_shape.table
    col_widths = [Pt(134), Pt(96), Pt(96), Pt(98)]
    for idx, cw in enumerate(col_widths):
        tbl.columns[idx].width = cw

    headers = ["사업 부문", "전년 실적", "당해 목표", "달성 증감"]
    rows = [
        ["디지털 플랫폼", "410억", "450억", "+9.8%"],
        ["AI 데이터 인프라", "320억", "350억", "+9.4%"],
        ["공공 클라우드 전환", "260억", "280억", "+7.7%"],
    ]
    all_rows = [headers] + rows
    for r_i, r_vals in enumerate(all_rows):
        for c_i, val in enumerate(r_vals):
            cell = tbl.cell(r_i, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY if r_i == 0 else (WHITE if r_i % 2 == 1 else RGBColor(0xF1, 0xF5, 0xF9))
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if (r_i > 0 and c_i == 0) else PP_ALIGN.CENTER
            _set_korean_run(
                p.add_run(),
                val,
                11.5,
                bold=(r_i == 0 or c_i == 3),
                color=WHITE if r_i == 0 else (TEAL if c_i == 3 else SLATE_DARK),
            )

    chart_data = CategoryChartData()
    chart_data.categories = ["1분기", "2분기", "3분기", "4분기"]
    chart_data.add_series("2024 실적", (230, 245, 255, 260))
    chart_data.add_series("2025 목표", (250, 265, 280, 285))

    chart_frame = s2.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(490), Pt(166), Pt(426), Pt(312), chart_data
    )
    chart_frame.name = "분기수익_차트"
    chart = chart_frame.chart
    normalize_new_chart_axes(chart)
    chart.has_title = True
    chart.chart_title.text_frame.text = "분기별 사업수익 추이 (단위: 억 원)"
    for p in chart.chart_title.text_frame.paragraphs:
        for r in p.runs:
            r.font.name = "맑은 고딕"
            r.font.size = Pt(13)
            r.font.bold = True
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.name = "맑은 고딕"
    chart.legend.font.size = Pt(10)

    # Slide 3: Legacy Dense Bullet Wall (Target for Layout Overhaul)
    s3 = prs.slides.add_slide(blank_layout)
    _add_header_bar(s3, "02. 중점 추진과제 개편안", "2025년도 하반기 핵심 추진과제 세부내용", "03")

    legacy_box = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(44), Pt(108), Pt(872), Pt(376))
    legacy_box.name = "레거시_장문텍스트상자"
    legacy_box.fill.solid()
    legacy_box.fill.fore_color.rgb = WHITE
    legacy_box.line.color.rgb = BORDER_GRAY
    _clear_autoshape_shadow(legacy_box)
    tf = legacy_box.text_frame
    tf.word_wrap = True
    tf.margin_left = Pt(18)
    tf.margin_top = Pt(16)

    bullets = [
        "1. 생성형 AI 행정지원 체계 구축: 기관 내부 기안·보고서 초안 자동화 및 데이터 검증 파이프라인 도입 필요 (담당: OOO본부, 목표율 000%)",
        "2. 권역별 클라우드 통합관제 고도화: 무중단 장애 탐지율 향상 및 노후 서버 단계적 통폐합 추진, 운영비용 절감 시급",
        "3. 데이터 개방 표준화 및 민간 활용 확대: 고수요 공공 API 응답속도 개선 및 산학연 공동 실증과제 확대 운영 예정",
        "※ 문제점: 기존 줄글 나열식 보고 슬라이드는 핵심 지표와 추진 과제가 한눈에 들어오지 않아 의사결정 가독성이 크게 떨어짐.",
    ]
    for idx, line in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(14)
        _set_korean_run(p.add_run(), line, 14, bold=(idx == 3), color=SLATE_DARK)

    prs.save(str(out))
    return out
