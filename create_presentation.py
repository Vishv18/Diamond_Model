"""Generate a faculty-ready PowerPoint presentation for the Diamond Carat Prediction project."""

from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_DATA_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


OUTPUT_PATH = Path(__file__).resolve().parent / "Diamond_Carat_Prediction_Presentation.pptx"

# Theme palette (Deep Sapphire & Diamond Cyan on Crisp Light Canvas)
BG_DARK = RGBColor(11, 19, 43)       # #0B132B
BG_LIGHT = RGBColor(248, 250, 252)   # #F8FAFC
CARD_BG = RGBColor(255, 255, 255)    # #FFFFFF
CARD_TINT = RGBColor(239, 246, 255)  # #EFF6FF
BORDER_CLR = RGBColor(203, 213, 225) # #CBD5E1
DARK_BORDER = RGBColor(30, 58, 138)  # #1E3A8A

TEXT_DARK = RGBColor(15, 23, 42)     # #0F172A
TEXT_MUTED = RGBColor(71, 85, 105)   # #475569
TEXT_LIGHT = RGBColor(241, 245, 249) # #F1F5F9
TEXT_SUB_LT = RGBColor(148, 163, 184)# #94A3B8

ACCENT_BLUE = RGBColor(29, 78, 216)  # #1D4ED8
ACCENT_CYAN = RGBColor(14, 165, 233) # #0EA5E9
ACCENT_TEAL = RGBColor(5, 150, 105)  # #059669
ACCENT_AMBER = RGBColor(217, 119, 6) # #D97706
WHITE = RGBColor(255, 255, 255)

FONT_HEAD = "Segoe UI"
FONT_BODY = "Segoe UI"


def set_slide_bg(slide, color: RGBColor) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor,
    border_color: RGBColor | None = None,
    border_pt: float = 1.0,
    rounded: bool = True,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if rounded:
        shape.adjustments[0] = 0.06
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color is not None:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    font_size: int = 14,
    bold: bool = False,
    color: RGBColor = TEXT_DARK,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    font_name: str = FONT_BODY,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    return tb


def add_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: list[tuple[str, str]],
    font_size: int = 13,
    text_color: RGBColor = TEXT_DARK,
    muted_color: RGBColor = TEXT_MUTED,
    space_after: int = 8,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.15
        if lead:
            r1 = p.add_run()
            r1.text = f"{lead}: "
            r1.font.name = FONT_BODY
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = text_color
        r2 = p.add_run()
        r2.text = body
        r2.font.name = FONT_BODY
        r2.font.size = Pt(font_size)
        r2.font.bold = False
        r2.font.color.rgb = muted_color
    return tb


def add_header(slide, eyebrow: str, title: str, slide_num: int, dark: bool = False) -> None:
    if not dark:
        add_rect(slide, 0, 0, 13.333, 0.08, ACCENT_BLUE, rounded=False)
    add_textbox(
        slide,
        0.6,
        0.26,
        9.0,
        0.28,
        eyebrow.upper(),
        font_size=10,
        bold=True,
        color=ACCENT_CYAN if dark else ACCENT_BLUE,
        font_name=FONT_HEAD,
    )
    add_textbox(
        slide,
        0.6,
        0.52,
        11.2,
        0.52,
        title,
        font_size=26,
        bold=True,
        color=WHITE if dark else TEXT_DARK,
        font_name=FONT_HEAD,
    )
    add_rect(
        slide,
        0.6,
        1.10,
        12.133,
        0.02,
        RGBColor(30, 41, 59) if dark else BORDER_CLR,
        rounded=False,
    )
    # Footer
    add_textbox(
        slide,
        0.6,
        7.12,
        8.0,
        0.26,
        "Diamond Carat Prediction System  |  ML & Django Web Application",
        font_size=9,
        color=TEXT_SUB_LT if dark else TEXT_MUTED,
    )
    add_textbox(
        slide,
        11.8,
        7.12,
        0.933,
        0.26,
        f"{slide_num} / 10",
        font_size=9,
        bold=True,
        color=TEXT_SUB_LT if dark else TEXT_MUTED,
        align=PP_ALIGN.RIGHT,
    )


def add_kpi_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    value: str,
    label: str,
    accent: RGBColor = ACCENT_BLUE,
    sub: str = "",
):
    add_rect(slide, left, top, width, height, CARD_BG, BORDER_CLR, 1.0)
    add_rect(slide, left + 0.02, top + 0.02, width - 0.04, 0.07, accent, rounded=False)
    add_textbox(
        slide,
        left + 0.16,
        top + 0.18,
        width - 0.32,
        0.48,
        value,
        font_size=26,
        bold=True,
        color=accent,
        font_name=FONT_HEAD,
    )
    add_textbox(
        slide,
        left + 0.16,
        top + 0.68,
        width - 0.32,
        0.28,
        label,
        font_size=12,
        bold=True,
        color=TEXT_DARK,
    )
    if sub:
        add_textbox(
            slide,
            left + 0.16,
            top + 0.94,
            width - 0.32,
            0.28,
            sub,
            font_size=10,
            color=TEXT_MUTED,
        )


def build_slide_1(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)

    # Geometric diamond motif on right
    d1 = slide.shapes.add_shape(
        MSO_SHAPE.DIAMOND, Inches(9.2), Inches(1.1), Inches(3.8), Inches(3.8)
    )
    d1.fill.solid()
    d1.fill.fore_color.rgb = RGBColor(19, 36, 78)
    d1.line.color.rgb = ACCENT_CYAN
    d1.line.width = Pt(1.5)

    d2 = slide.shapes.add_shape(
        MSO_SHAPE.DIAMOND, Inches(9.85), Inches(1.75), Inches(2.5), Inches(2.5)
    )
    d2.fill.solid()
    d2.fill.fore_color.rgb = RGBColor(14, 116, 144)
    d2.line.color.rgb = RGBColor(125, 211, 252)
    d2.line.width = Pt(1.5)

    d3 = slide.shapes.add_shape(
        MSO_SHAPE.DIAMOND, Inches(10.55), Inches(2.45), Inches(1.1), Inches(1.1)
    )
    d3.fill.solid()
    d3.fill.fore_color.rgb = ACCENT_CYAN
    d3.line.fill.background()

    # Accent bar
    add_rect(slide, 0.75, 1.35, 1.1, 0.08, ACCENT_CYAN, rounded=False)

    # Eyebrow pill
    pill = add_rect(
        slide, 0.75, 1.62, 4.3, 0.38, RGBColor(23, 37, 84), ACCENT_CYAN, 1.0
    )
    pill.adjustments[0] = 0.5
    add_textbox(
        slide,
        0.85,
        1.65,
        4.1,
        0.32,
        "MACHINE LEARNING & DJANGO DEPLOYMENT",
        font_size=10,
        bold=True,
        color=RGBColor(125, 211, 252),
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
    )

    add_textbox(
        slide,
        0.75,
        2.22,
        8.2,
        1.45,
        "Diamond Carat\nPrediction System",
        font_size=46,
        bold=True,
        color=WHITE,
        font_name=FONT_HEAD,
    )

    add_textbox(
        slide,
        0.75,
        3.82,
        8.0,
        0.9,
        "Predicting diamond carat weight from physical dimensions and gemological\n"
        "attributes using Degree 3 Polynomial Regression and Django 5.2.",
        font_size=17,
        color=RGBColor(203, 213, 225),
    )

    # Bottom metric pills
    metrics_data = [
        ("53,940", "Dataset Records"),
        ("99.89%", "R2 Accuracy (0.9989)"),
        ("0.0089 ct", "Mean Absolute Error"),
        ("Django 5.2", "Live Web Portal"),
    ]
    for i, (val, lbl) in enumerate(metrics_data):
        x = 0.75 + i * 3.0
        add_rect(slide, x, 5.35, 2.75, 1.12, RGBColor(17, 29, 63), RGBColor(30, 58, 138), 1.0)
        add_textbox(
            slide, x + 0.18, 5.47, 2.4, 0.45, val, font_size=22, bold=True, color=ACCENT_CYAN
        )
        add_textbox(
            slide, x + 0.18, 5.98, 2.4, 0.34, lbl, font_size=11, color=RGBColor(203, 213, 225)
        )

    add_textbox(
        slide,
        0.75,
        6.85,
        11.8,
        0.32,
        "Project Presentation  |  Data Science & Full-Stack ML Implementation",
        font_size=11,
        color=TEXT_SUB_LT,
    )


def build_slide_2(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "Motivation & Problem Statement", "Why Predict Diamond Carat Weight?", 2)

    cards = [
        (
            "Physical Verification & Authenticity",
            "Retail diamond prices fluctuate with market demand and jeweler markup, whereas carat weight is an objective physical property tied directly to stone dimensions (x, y, z).",
            ACCENT_BLUE,
        ),
        (
            "Automated Appraisal Support",
            "Estimating carat from optical measurements and quality grades helps jewelers cross-check mounted stones where direct scale weighing is impractical.",
            ACCENT_CYAN,
        ),
        (
            "Why Linear Regression Falls Short",
            "Weight scales with 3D volume (length x width x depth), creating non-linear interactions that a degree-1 linear hyperplane cannot model accurately.",
            ACCENT_TEAL,
        ),
    ]
    for idx, (heading, desc, clr) in enumerate(cards):
        y = 1.42 + idx * 1.82
        add_rect(slide, 0.6, y, 7.1, 1.62, CARD_BG, BORDER_CLR, 1.0)
        add_rect(slide, 0.6, y + 0.16, 0.09, 1.30, clr, rounded=False)
        add_textbox(slide, 0.88, y + 0.16, 6.6, 0.34, heading, font_size=15, bold=True, color=TEXT_DARK)
        add_textbox(slide, 0.88, y + 0.54, 6.6, 0.95, desc, font_size=12, color=TEXT_MUTED)

    # Right side: 3D Volume Analogy panel
    add_rect(slide, 8.0, 1.42, 4.73, 5.26, BG_DARK, DARK_BORDER, 1.2)
    add_textbox(
        slide, 8.28, 1.65, 4.2, 0.32, "CORE MATHEMATICAL INSIGHT", font_size=10, bold=True, color=ACCENT_CYAN
    )
    add_textbox(
        slide, 8.28, 1.98, 4.2, 0.45, "The 3D Volume Relationship", font_size=20, bold=True, color=WHITE
    )

    # Geometric diamond icon box
    add_rect(slide, 8.3, 2.62, 4.13, 1.45, RGBColor(19, 36, 78), ACCENT_CYAN, 1.0)
    add_textbox(
        slide,
        8.45,
        2.78,
        3.83,
        0.42,
        "Carat  ~  Density  x  (x  *  y  *  z)",
        font_size=16,
        bold=True,
        color=RGBColor(125, 211, 252),
        align=PP_ALIGN.CENTER,
    )
    add_textbox(
        slide,
        8.45,
        3.28,
        3.83,
        0.65,
        "PolynomialFeatures(degree=3) explicitly generates third-order interaction terms such as x * y * z alongside quality and proportion features.",
        font_size=11,
        color=RGBColor(203, 213, 225),
        align=PP_ALIGN.CENTER,
    )

    add_bullets(
        slide,
        8.3,
        4.32,
        4.15,
        2.15,
        [
            ("Degree 1 (Linear)", "R2 = 0.9720 — misses cubic volume geometry"),
            ("Degree 3 (Cubic)", "R2 = 0.9989 — models 3D physical structure"),
            ("Production Impact", "Average error reduced below 0.009 carats"),
        ],
        font_size=12,
        text_color=WHITE,
        muted_color=RGBColor(203, 213, 225),
        space_after=10,
    )


def build_slide_3(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "Exploratory Data Analysis", "Dataset Overview (diamonds.csv)", 3)

    kpis = [
        ("53,940", "Total Records", "Standard gemology dataset", ACCENT_BLUE),
        ("11 Columns", "9 Features + Target", "Drops index; predicts carat", ACCENT_CYAN),
        ("0", "Missing Values", "Verified via df.isnull().sum()", ACCENT_TEAL),
        ("3 + 6", "Feature Mix", "3 categorical, 6 numeric", ACCENT_AMBER),
    ]
    for i, (val, lbl, sub, clr) in enumerate(kpis):
        add_kpi_card(slide, 0.6 + i * 3.08, 1.32, 2.88, 1.24, val, lbl, clr, sub)

    # Left: Native Bar Chart for Cut Distribution
    add_rect(slide, 0.6, 2.78, 6.2, 4.05, CARD_BG, BORDER_CLR, 1.0)
    add_textbox(
        slide, 0.82, 2.92, 5.7, 0.34, "Sample Distribution by Diamond Cut Grade", font_size=14, bold=True, color=TEXT_DARK
    )

    chart_data = CategoryChartData()
    chart_data.categories = ["Ideal", "Premium", "Very Good", "Good", "Fair"]
    chart_data.add_series("Diamonds", (21551, 13791, 12082, 4906, 1610))

    chart_frame = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(0.75),
        Inches(3.32),
        Inches(5.85),
        Inches(3.35),
        chart_data,
    )
    chart = chart_frame.chart
    chart.has_legend = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
    plot.data_labels.font.size = Pt(10)
    plot.data_labels.font.bold = True
    plot.data_labels.font.color.rgb = TEXT_DARK
    series = plot.series[0]
    series.format.fill.solid()
    series.format.fill.fore_color.rgb = ACCENT_BLUE

    chart.value_axis.visible = False
    chart.value_axis.has_major_gridlines = False
    chart.category_axis.tick_labels.font.size = Pt(11)
    chart.category_axis.tick_labels.font.color.rgb = TEXT_DARK

    # Right: 9 Input Features Table
    add_rect(slide, 7.05, 2.78, 5.68, 4.05, CARD_BG, BORDER_CLR, 1.0)
    add_textbox(
        slide, 7.28, 2.92, 5.2, 0.34, "9 Input Features & Target Variable", font_size=14, bold=True, color=TEXT_DARK
    )

    rows_data = [
        ("Feature", "Type", "Description / Range"),
        ("cut", "Categorical", "Fair, Good, Ideal, Premium, Very Good"),
        ("color", "Categorical", "D (best) through J (7 grades)"),
        ("clarity", "Categorical", "I1, SI2, SI1, VS2, VS1, VVS2, VVS1, IF"),
        ("depth", "Float (%)", "Total depth percentage (z / mean(x, y))"),
        ("table", "Float (%)", "Width of top facet relative to widest point"),
        ("price", "Integer ($)", "Retail price in US dollars"),
        ("x, y, z", "Float (mm)", "Length (x), width (y), depth (z) in mm"),
        ("carat (Target)", "Float (ct)", "Diamond weight to predict (1 ct = 200 mg)"),
    ]
    tbl_shape = slide.shapes.add_table(
        len(rows_data), 3, Inches(7.24), Inches(3.34), Inches(5.30), Inches(3.32)
    )
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(1.35)
    tbl.columns[1].width = Inches(1.20)
    tbl.columns[2].width = Inches(2.75)

    for r_idx, row in enumerate(rows_data):
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = BG_DARK
            elif r_idx == len(rows_data) - 1:
                cell.fill.fore_color.rgb = CARD_TINT
            elif r_idx % 2 == 0:
                cell.fill.fore_color.rgb = BG_LIGHT
            else:
                cell.fill.fore_color.rgb = WHITE

            p = cell.text_frame.paragraphs[0]
            run = p.add_run()
            run.text = val
            run.font.name = FONT_BODY
            run.font.size = Pt(10)
            run.font.bold = (r_idx == 0 or c_idx == 0 or r_idx == len(rows_data) - 1)
            run.font.color.rgb = WHITE if r_idx == 0 else (ACCENT_BLUE if r_idx == len(rows_data) - 1 else TEXT_DARK)


def build_slide_4(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "Feature Engineering", "Data Preprocessing & Label Encoding", 4)

    add_textbox(
        slide,
        0.6,
        1.30,
        12.1,
        0.48,
        "Categorical attributes are transformed using scikit-learn LabelEncoder during training and replicated identically via deterministic dictionaries in views.py to prevent training-serving skew.",
        font_size=13,
        color=TEXT_MUTED,
    )

    enc_cards = [
        (
            "Cut Encoding (5 Classes)",
            "CUT_ENCODING in views.py",
            [
                ("Fair", "0   (1,610 rows)"),
                ("Good", "1   (4,906 rows)"),
                ("Ideal", "2   (21,551 rows)"),
                ("Premium", "3   (13,791 rows)"),
                ("Very Good", "4   (12,082 rows)"),
            ],
            ACCENT_BLUE,
        ),
        (
            "Color Encoding (7 Classes)",
            "COLOR_ENCODING in views.py",
            [
                ("D", "0   (6,775 rows)"),
                ("E", "1   (9,797 rows)"),
                ("F", "2   (9,542 rows)"),
                ("G", "3   (11,292 rows)"),
                ("H / I / J", "4 / 5 / 6   (16,534 rows)"),
            ],
            ACCENT_CYAN,
        ),
        (
            "Clarity Encoding (8 Classes)",
            "CLARITY_ENCODING in views.py",
            [
                ("I1 / IF", "0 / 1   (741 / 1,790)"),
                ("SI1 / SI2", "2 / 3   (13,065 / 9,194)"),
                ("VS1 / VS2", "4 / 5   (8,171 / 12,258)"),
                ("VVS1", "6   (3,655 rows)"),
                ("VVS2", "7   (5,066 rows)"),
            ],
            ACCENT_TEAL,
        ),
    ]

    for i, (title, subtitle, pairs, clr) in enumerate(enc_cards):
        x = 0.6 + i * 4.11
        add_rect(slide, x, 1.92, 3.91, 3.35, CARD_BG, BORDER_CLR, 1.0)
        add_rect(slide, x + 0.02, 1.94, 3.87, 0.08, clr, rounded=False)
        add_textbox(slide, x + 0.20, 2.12, 3.5, 0.34, title, font_size=15, bold=True, color=TEXT_DARK)
        add_textbox(slide, x + 0.20, 2.44, 3.5, 0.26, subtitle, font_size=10, color=clr, bold=True)
        add_bullets(
            slide,
            x + 0.20,
            2.82,
            3.5,
            2.30,
            pairs,
            font_size=12,
            text_color=TEXT_DARK,
            muted_color=TEXT_MUTED,
            space_after=8,
        )

    # Bottom validation & polynomial expansion callout
    add_rect(slide, 0.6, 5.50, 12.13, 1.32, CARD_TINT, ACCENT_BLUE, 1.0)
    add_textbox(
        slide,
        0.85,
        5.64,
        11.6,
        0.32,
        "Input Validation & Polynomial Feature Expansion",
        font_size=14,
        bold=True,
        color=ACCENT_BLUE,
    )
    add_bullets(
        slide,
        0.85,
        5.98,
        11.6,
        0.78,
        [
            ("Django Form Guards (forms.py)", "Enforces min_value=0 on numeric fields and requires physical dimensions x, y, z > 0."),
            ("PolynomialFeatures(degree=3)", "Expands the 9 encoded inputs into degree-3 polynomial & interaction terms before LinearRegression."),
        ],
        font_size=12,
        text_color=TEXT_DARK,
        muted_color=TEXT_MUTED,
        space_after=4,
    )


def build_slide_5(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "Model Experimentation", "Polynomial Degree Comparison (Degrees 1 to 4)", 5)

    # Left: Native Column Chart
    add_rect(slide, 0.6, 1.38, 7.65, 5.42, CARD_BG, BORDER_CLR, 1.0)
    add_textbox(
        slide,
        0.85,
        1.55,
        7.1,
        0.34,
        "R2 Accuracy Score Across Polynomial Degrees (Diamond_model.ipynb)",
        font_size=15,
        bold=True,
        color=TEXT_DARK,
    )

    chart_data = CategoryChartData()
    chart_data.categories = ["Degree 1\n(Linear)", "Degree 2\n(Quadratic)", "Degree 3\n(Selected)", "Degree 4\n(Quartic)"]
    chart_data.add_series("R2 Score", (0.9720, 0.9986, 0.9989, 0.9950))

    chart_frame = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.82),
        Inches(2.05),
        Inches(7.2),
        Inches(4.55),
        chart_data,
    )
    chart = chart_frame.chart
    chart.has_legend = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.position = XL_DATA_LABEL_POSITION.OUTSIDE_END
    plot.data_labels.number_format = "0.0000"
    plot.data_labels.font.size = Pt(11)
    plot.data_labels.font.bold = True
    plot.data_labels.font.color.rgb = TEXT_DARK

    series = plot.series[0]
    bar_colors = [
        RGBColor(148, 163, 184),
        ACCENT_CYAN,
        ACCENT_TEAL,
        ACCENT_AMBER,
    ]
    for idx, clr in enumerate(bar_colors):
        pt = series.points[idx]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = clr

    val_axis = chart.value_axis
    val_axis.minimum_scale = 0.96
    val_axis.maximum_scale = 1.005
    val_axis.tick_labels.number_format = "0.00"
    val_axis.tick_labels.font.size = Pt(10)
    chart.category_axis.tick_labels.font.size = Pt(11)

    # Right: Decision Rationale
    rationale = [
        (
            "Degree 1 Underfits (0.9720)",
            "Standard linear regression assumes additive effects and cannot model x * y * z cubic diamond volume.",
            RGBColor(100, 116, 139),
        ),
        (
            "Degree 3 Peaks (0.9989)",
            "Captures third-order geometric interactions cleanly, achieving 99.89% explained variance with minimal error.",
            ACCENT_TEAL,
        ),
        (
            "Degree 4 Degrades (0.9950)",
            "Adding fourth-order terms increases feature complexity and causes accuracy to drop from 0.9989 to 0.9950.",
            ACCENT_AMBER,
        ),
    ]
    for i, (head, txt, clr) in enumerate(rationale):
        y = 1.38 + i * 1.85
        add_rect(slide, 8.5, y, 4.23, 1.72, CARD_BG, BORDER_CLR, 1.0)
        add_rect(slide, 8.5, y + 0.14, 0.08, 1.44, clr, rounded=False)
        add_textbox(slide, 8.74, y + 0.16, 3.82, 0.32, head, font_size=14, bold=True, color=TEXT_DARK)
        add_textbox(slide, 8.74, y + 0.54, 3.82, 1.05, txt, font_size=12, color=TEXT_MUTED)


def build_slide_6(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "Performance & Validation", "Final Model Metrics & Sample Prediction", 6)

    # Top 3 metric cards
    metrics = [
        ("0.9989", "R2 Score (99.89%)", "Explains 99.89% of carat variance across 53,940 diamonds", ACCENT_TEAL),
        ("0.0089 ct", "Mean Absolute Error (MAE)", "Exact notebook MAE: 0.00889 carats (< 0.01 ct error)", ACCENT_BLUE),
        ("0.000241", "Mean Squared Error (MSE)", "Exact notebook MSE: 0.0002411 (RMSE ~ 0.0155 ct)", ACCENT_CYAN),
    ]
    for i, (val, lbl, sub, clr) in enumerate(metrics):
        add_kpi_card(slide, 0.6 + i * 4.11, 1.36, 3.91, 1.46, val, lbl, clr, sub)

    # Worked Example Panel
    add_rect(slide, 0.6, 3.08, 12.13, 3.74, CARD_BG, BORDER_CLR, 1.0)
    add_textbox(
        slide,
        0.85,
        3.24,
        11.6,
        0.34,
        "Worked Prediction Example (Dataset Row 0 & Web Form Default)",
        font_size=15,
        bold=True,
        color=TEXT_DARK,
    )

    # Input Table inside panel
    sample_rows = [
        ("Cut", "Color", "Clarity", "Depth", "Table", "Price ($)", "X (mm)", "Y (mm)", "Z (mm)"),
        ("Ideal (2)", "E (1)", "SI2 (3)", "61.5", "55.0", "326", "3.95", "3.98", "2.43"),
    ]
    tbl_shape = slide.shapes.add_table(2, 9, Inches(0.85), Inches(3.72), Inches(11.63), Inches(0.98))
    tbl = tbl_shape.table
    for r_idx, row in enumerate(sample_rows):
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = BG_DARK if r_idx == 0 else BG_LIGHT
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = val
            run.font.name = FONT_BODY
            run.font.size = Pt(11)
            run.font.bold = (r_idx == 0)
            run.font.color.rgb = WHITE if r_idx == 0 else TEXT_DARK

    # Bottom comparison boxes
    comp = [
        ("Actual Dataset Carat", "0.230 ct", "Ground truth from diamonds.csv row 0", TEXT_DARK, BG_LIGHT),
        ("Notebook Raw Output", "0.2286 ct", "Direct model.predict(sample_poly) result", ACCENT_BLUE, CARD_TINT),
        ("Web App Output", "0.229 ct", "Clamped >= 0.0 and rounded to 3 decimals in views.py", ACCENT_TEAL, RGBColor(236, 253, 245)),
    ]
    for i, (lbl, val, desc, clr, bg) in enumerate(comp):
        x = 0.85 + i * 3.94
        add_rect(slide, x, 4.98, 3.74, 1.56, bg, BORDER_CLR, 1.0)
        add_textbox(slide, x + 0.18, 5.12, 3.38, 0.28, lbl, font_size=11, bold=True, color=TEXT_MUTED)
        add_textbox(slide, x + 0.18, 5.42, 3.38, 0.48, val, font_size=24, bold=True, color=clr)
        add_textbox(slide, x + 0.18, 5.98, 3.38, 0.42, desc, font_size=10, color=TEXT_MUTED)


def build_slide_7(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "System Architecture", "End-to-End Django ML Inference Pipeline", 7)

    stages = [
        ("1", "Web UI Input", "User submits 9 attributes via predict.html form.", ACCENT_BLUE),
        ("2", "Form Validation", "DiamondPredictionForm enforces x, y, z > 0 & valid choices.", ACCENT_CYAN),
        ("3", "Encode & Expand", "Maps text to integers & builds degree-3 polynomials.", ACCENT_BLUE),
        ("4", "Cached Inference", "@lru_cache serves Diamond_Model.pkl from RAM.", ACCENT_TEAL),
        ("5", "Render Output", "Clamps >= 0.0, rounds to 3 decimals, displays result.", ACCENT_DARK := BG_DARK),
    ]
    for i, (num, title, desc, clr) in enumerate(stages):
        x = 0.6 + i * 2.47
        add_rect(slide, x, 1.65, 2.25, 2.75, CARD_BG, BORDER_CLR, 1.0)
        badge = add_rect(slide, x + 0.85, 1.85, 0.54, 0.54, clr, rounded=True)
        badge.adjustments[0] = 0.5
        add_textbox(
            slide, x + 0.85, 1.88, 0.54, 0.48, num, font_size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE
        )
        add_textbox(
            slide, x + 0.14, 2.55, 1.97, 0.36, title, font_size=14, bold=True, color=TEXT_DARK, align=PP_ALIGN.CENTER
        )
        add_textbox(
            slide, x + 0.14, 2.98, 1.97, 1.25, desc, font_size=11, color=TEXT_MUTED, align=PP_ALIGN.CENTER
        )
        if i < 4:
            arrow = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, Inches(x + 2.28), Inches(2.86), Inches(0.16), Inches(0.24)
            )
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = ACCENT_CYAN
            arrow.line.fill.background()

    # Two technical detail cards below
    add_rect(slide, 0.6, 4.72, 5.9, 2.08, CARD_BG, BORDER_CLR, 1.0)
    add_textbox(slide, 0.85, 4.88, 5.4, 0.32, "Low-Latency Model Caching (views.py)", font_size=14, bold=True, color=ACCENT_BLUE)
    add_bullets(
        slide,
        0.85,
        5.26,
        5.4,
        1.35,
        [
            ("load_model()", "Decorated with @lru_cache(maxsize=1) to unpickle Diamond_Model.pkl once per worker."),
            ("load_polynomial_transformer()", "Caches fitted PolynomialFeatures(degree=3) for 9-feature vectors."),
        ],
        font_size=12,
        space_after=8,
    )

    add_rect(slide, 6.83, 4.72, 5.9, 2.08, CARD_BG, BORDER_CLR, 1.0)
    add_textbox(slide, 7.08, 4.88, 5.4, 0.32, "Error Handling & Safety Guards", font_size=14, bold=True, color=ACCENT_TEAL)
    add_bullets(
        slide,
        7.08,
        5.26,
        5.4,
        1.35,
        [
            ("Graceful Exception Capture", "Missing pickle or scikit-learn errors surface cleanly as prediction_error alerts."),
            ("Output Post-Processing", "round(max(float(prediction), 0.0), 3) prevents negative carat edge outputs."),
        ],
        font_size=12,
        space_after=8,
    )


def build_slide_8(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "Implementation", "Web Portal Features & Project Structure", 8)

    # Left: Web UI features
    add_rect(slide, 0.6, 1.42, 6.1, 5.38, CARD_BG, BORDER_CLR, 1.0)
    add_textbox(slide, 0.85, 1.60, 5.6, 0.36, "Interactive Django Web Application", font_size=16, bold=True, color=TEXT_DARK)
    add_bullets(
        slide,
        0.85,
        2.06,
        5.6,
        4.5,
        [
            ("Root Route (/)", "Mapped via Diamond_Model/urls.py -> Diamond_Model_1/urls.py to diamond_prediction_view."),
            ("Pre-Filled Defaults", "Loads sample values (Ideal, E, SI2, 61.5, 55.0, $326, 3.95, 3.98, 2.43) for instant testing."),
            ("Inline Validation", "Displays field-level errors if dimensions x, y, or z are <= 0."),
            ("Result & Audit Panel", "Shows predicted carat weight alongside all 9 submitted values for verification."),
            ("Custom Styling", "Responsive layout built with template inheritance (base.html, predict.html) and styles.css."),
        ],
        font_size=12,
        space_after=12,
    )

    # Right: Directory tree card
    add_rect(slide, 7.0, 1.42, 5.73, 5.38, BG_DARK, DARK_BORDER, 1.2)
    add_textbox(slide, 7.28, 1.60, 5.2, 0.36, "Repository Structure", font_size=16, bold=True, color=WHITE)

    tree_text = (
        "Diamond_Model/                  (Workspace Root)\n"
        "|-- .venv/                      (Python 3.11 Virtual Env)\n"
        "|-- PROJECT_EXPLANATION_FOR_FACULTY.md\n"
        "|-- Diamond_Model/              (Django Project Root)\n"
        "    |-- manage.py             (Django CLI Entrypoint)\n"
        "    |-- diamonds.csv          (53,940-Row Dataset)\n"
        "    |-- Diamond_model.ipynb   (Training & Evaluation)\n"
        "    |-- Diamond_Model.pkl     (Saved LinearRegression)\n"
        "    |-- db.sqlite3            (Default SQLite DB)\n"
        "    |-- Diamond_Model/        (settings.py, urls.py)\n"
        "    |-- Diamond_Model_1/      (Prediction App)\n"
        "        |-- forms.py          (Form & Validation)\n"
        "        |-- views.py          (Encoding & Inference)\n"
        "        |-- urls.py           (App URL Routing)\n"
        "        |-- templates/        (base.html, predict.html)\n"
        "        |-- static/           (styles.css)"
    )
    add_textbox(
        slide,
        7.28,
        2.06,
        5.2,
        4.55,
        tree_text,
        font_size=11,
        color=RGBColor(186, 230, 253),
        font_name="Consolas",
    )


def build_slide_9(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_LIGHT)
    add_header(slide, "Architecture Stack", "Technology Stack & Engineering Highlights", 9)

    stack = [
        ("Python 3.11 & .venv", "Isolated virtual environment managing all ML and web dependencies reproducibly.", ACCENT_BLUE),
        ("scikit-learn (1.9.0)", "LabelEncoder, PolynomialFeatures(degree=3), LinearRegression, and R2/MAE/MSE metrics.", ACCENT_CYAN),
        ("pandas & numpy", "Fast tabular ingestion of diamonds.csv (53,940 rows) and numerical array operations.", ACCENT_TEAL),
        ("Django 5.2 (MVT)", "Handles URL routing, CSRF protection, form validation, and HTML template rendering.", ACCENT_BLUE),
        ("Pickle & @lru_cache", "Serializes trained model to Diamond_Model.pkl and keeps it cached in RAM for <10ms inference.", ACCENT_CYAN),
        ("HTML5, CSS3 & SQLite", "Clean UI in base.html/predict.html/styles.css backed by Django's standard SQLite setup.", ACCENT_AMBER),
    ]
    for i, (title, desc, clr) in enumerate(stack):
        col = i % 3
        row = i // 3
        x = 0.6 + col * 4.11
        y = 1.48 + row * 2.65
        add_rect(slide, x, y, 3.91, 2.38, CARD_BG, BORDER_CLR, 1.0)
        add_rect(slide, x + 0.02, y + 0.02, 3.87, 0.08, clr, rounded=False)
        add_textbox(slide, x + 0.22, y + 0.28, 3.47, 0.38, title, font_size=16, bold=True, color=TEXT_DARK)
        add_textbox(slide, x + 0.22, y + 0.78, 3.47, 1.35, desc, font_size=12, color=TEXT_MUTED)


def build_slide_10(prs: Presentation) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, BG_DARK)
    add_header(slide, "Summary & Roadmap", "Conclusion & Future Enhancements", 10, dark=True)

    # Left: Key Achievements
    add_rect(slide, 0.6, 1.45, 5.9, 4.15, RGBColor(17, 29, 63), DARK_BORDER, 1.2)
    add_textbox(slide, 0.88, 1.68, 5.3, 0.36, "Key Achievements", font_size=18, bold=True, color=ACCENT_CYAN)
    add_bullets(
        slide,
        0.88,
        2.18,
        5.3,
        3.2,
        [
            ("High Predictive Accuracy", "Achieved R2 = 0.9989 (99.89%) and MAE = 0.0089 carats on 53,940 diamond records."),
            ("Domain-Aligned Modeling", "Degree 3 polynomial terms naturally capture 3D volume (x * y * z) and physical density."),
            ("Production Web Integration", "Delivered a responsive Django 5.2 app with input validation and in-memory model caching."),
        ],
        font_size=13,
        text_color=WHITE,
        muted_color=RGBColor(203, 213, 225),
        space_after=14,
    )

    # Right: Future Scope
    add_rect(slide, 6.83, 1.45, 5.9, 4.15, RGBColor(17, 29, 63), DARK_BORDER, 1.2)
    add_textbox(slide, 7.11, 1.68, 5.3, 0.36, "Future Scope", font_size=18, bold=True, color=RGBColor(52, 211, 153))
    add_bullets(
        slide,
        7.11,
        2.18,
        5.3,
        3.2,
        [
            ("Train/Test Cross-Validation", "Evaluate k-fold generalization and filter zero-dimension outliers in diamonds.csv."),
            ("REST API & Batch Scoring", "Add Django REST Framework endpoints for bulk jewelry inventory CSV uploads."),
            ("Model Lifecycle Alignment", "Re-export Diamond_Model.pkl under scikit-learn 1.9.0 and containerize with Docker."),
        ],
        font_size=13,
        text_color=WHITE,
        muted_color=RGBColor(203, 213, 225),
        space_after=14,
    )

    # Closing banner
    add_rect(slide, 0.6, 5.88, 12.13, 0.96, RGBColor(23, 37, 84), ACCENT_CYAN, 1.2)
    add_textbox(
        slide,
        0.85,
        5.98,
        7.0,
        0.42,
        "Thank You!  Questions & Live Demonstration",
        font_size=20,
        bold=True,
        color=WHITE,
    )
    add_textbox(
        slide,
        0.85,
        6.40,
        11.5,
        0.32,
        "Run locally:  .venv\\Scripts\\python.exe Diamond_Model\\manage.py runserver   ->   http://127.0.0.1:8000/",
        font_size=11,
        color=RGBColor(125, 211, 252),
        font_name="Consolas",
    )


def main() -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    build_slide_1(prs)
    build_slide_2(prs)
    build_slide_3(prs)
    build_slide_4(prs)
    build_slide_5(prs)
    build_slide_6(prs)
    build_slide_7(prs)
    build_slide_8(prs)
    build_slide_9(prs)
    build_slide_10(prs)

    prs.save(str(OUTPUT_PATH))
    print(f"Presentation generated successfully: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()

