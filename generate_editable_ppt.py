import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION

# -----------------------------
# 1. Sample Data
# -----------------------------
df1 = pd.DataFrame({
    "Month": ["Dec-22","Mar-23","Jun-23","Sep-23","Dec-23"],
    "Secured": [120,140,160,180,210],
    "Unsecured": [80,90,110,130,150],
    "NBFC": [40,50,55,60,75],
    "HFC": [20,25,30,35,45]
})

# Slightly different datasets for additional same-style charts
df2 = pd.DataFrame({
    "Month": df1["Month"],
    "Secured": [125,138,165,176,218],
    "Unsecured": [78,95,108,132,148],
    "NBFC": [42,48,58,63,72],
    "HFC": [22,27,29,37,43],
})

df3 = pd.DataFrame({
    "Month": df1["Month"],
    "Secured": [118,145,158,186,205],
    "Unsecured": [82,88,114,128,154],
    "NBFC": [41,53,57,61,74],
    "HFC": [19,24,32,36,46],
})

df4 = pd.DataFrame({
    "Month": df1["Month"],
    "Secured": [123,142,162,182,214],
    "Unsecured": [79,92,112,129,151],
    "NBFC": [39,51,56,62,73],
    "HFC": [21,26,31,34,44],
})

# -----------------------------
# 2. Create Presentation
# -----------------------------
prs = Presentation()
slide_layout = prs.slide_layouts[5]
slide = prs.slides.add_slide(slide_layout)

# Title
title = slide.shapes.title
title.text = "Portfolio Mix Over Time"
# Push title further upward and keep a compact height.
title.left = Inches(0.5)
title.top = Inches(0.02)
title.width = Inches(9.0)
title.height = Inches(0.6)
title.text_frame.paragraphs[0].font.size = Pt(30)

# -----------------------------
# 3. Helper: add stacked portfolio chart
# -----------------------------
def add_stacked_portfolio_chart(slide, df, x, y, cx, cy):
    chart_data = CategoryChartData()
    chart_data.categories = df["Month"]

    for col in df.columns[1:]:
        chart_data.add_series(col, df[col])

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_STACKED,
        x, y, cx, cy,
        chart_data
    ).chart

    # Legend
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(9)

    # Data Labels (inside stacks)
    plot = chart.plots[0]
    plot.has_data_labels = True

    data_labels = plot.data_labels
    data_labels.number_format = '0'
    data_labels.position = XL_LABEL_POSITION.CENTER
    data_labels.font.size = Pt(10)

    # Format Axis
    category_axis = chart.category_axis
    category_axis.tick_labels.font.size = Pt(9)

    value_axis = chart.value_axis
    value_axis.tick_labels.font.size = Pt(9)

    return chart


# -----------------------------
# 4. Add four charts with different data
# -----------------------------
# Layout: 2x2 grid with safe margins inside slide bounds.
left_margin = Inches(0.30)
top_margin = Inches(0.80)
col_gap = Inches(0.30)
row_gap = Inches(0.30)
chart_w = Inches(4.25)
chart_h = Inches(2.85)

x_positions = [left_margin, left_margin + chart_w + col_gap]
y_positions = [top_margin, top_margin + chart_h + row_gap]

chart_datasets = [df1, df2, df3, df4]
for idx, df in enumerate(chart_datasets):
    row = idx // 2
    col = idx % 2
    add_stacked_portfolio_chart(
        slide,
        df,
        x_positions[col],
        y_positions[row],
        chart_w,
        chart_h,
    )

# -----------------------------
# 8. Save PPT
# -----------------------------
prs.save("stacked_4charts_f3.pptx")

print("PowerPoint created: stacked_4charts_f3.pptx")
