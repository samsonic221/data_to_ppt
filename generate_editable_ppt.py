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

# Slightly different dataset for the second (same-style) chart
df2 = pd.DataFrame({
    "Month": df1["Month"],
    "Secured": [125,138,165,176,218],
    "Unsecured": [78,95,108,132,148],
    "NBFC": [42,48,58,63,72],
    "HFC": [22,27,29,37,43],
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

    # Data Labels (inside stacks)
    plot = chart.plots[0]
    plot.has_data_labels = True

    data_labels = plot.data_labels
    data_labels.number_format = '0'
    data_labels.position = XL_LABEL_POSITION.CENTER

    # Format Axis
    category_axis = chart.category_axis
    category_axis.tick_labels.font.size = Pt(11)

    value_axis = chart.value_axis
    value_axis.tick_labels.font.size = Pt(11)

    return chart


# -----------------------------
# 4. Add two charts with different data
# -----------------------------
# Layout: 2 side-by-side charts with safe margins inside slide bounds.
x_left = Inches(0.35)
x_right = Inches(5.15)
y = Inches(1.55)
cx = Inches(4.5)
cy = Inches(4.9)

add_stacked_portfolio_chart(slide, df1, x_left, y, cx, cy)
add_stacked_portfolio_chart(slide, df2, x_right, y, cx, cy)

# -----------------------------
# 8. Save PPT
# -----------------------------
prs.save("stacked_chart.pptx")

print("PowerPoint created: stacked_chart.pptx")
