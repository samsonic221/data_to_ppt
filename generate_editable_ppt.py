import pandas as pd
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.dml.color import RGBColor

# -----------------------------
# 1. Sample Data
# -----------------------------
df = pd.DataFrame({
    "Month": ["Dec-22","Mar-23","Jun-23","Sep-23","Dec-23"],
    "Secured": [120,140,160,180,210],
    "Unsecured": [80,90,110,130,150],
    "NBFC": [40,50,55,60,75],
    "HFC": [20,25,30,35,45]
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
# 3. Prepare Chart Data
# -----------------------------
chart_data = CategoryChartData()
chart_data.categories = df["Month"]

for col in df.columns[1:]:
    chart_data.add_series(col, df[col])

# -----------------------------
# 4. Add Stacked Bar Chart
# -----------------------------
x = Inches(0.5)
y = Inches(1.5)
cx = Inches(9)
cy = Inches(5)

chart = slide.shapes.add_chart(
    XL_CHART_TYPE.COLUMN_STACKED,
    x, y, cx, cy,
    chart_data
).chart

# -----------------------------
# 5. Legend
# -----------------------------
chart.has_legend = True
chart.legend.include_in_layout = False

# -----------------------------
# 6. Data Labels (inside stacks)
# -----------------------------
plot = chart.plots[0]
plot.has_data_labels = True

data_labels = plot.data_labels
data_labels.number_format = '0'
data_labels.position = XL_LABEL_POSITION.CENTER

# -----------------------------
# 7. Format Axis
# -----------------------------
category_axis = chart.category_axis
category_axis.tick_labels.font.size = Pt(11)

value_axis = chart.value_axis
value_axis.tick_labels.font.size = Pt(11)

# -----------------------------
# 8. Save PPT
# -----------------------------
prs.save("stacked_chart.pptx")

print("PowerPoint created: stacked_chart.pptx")
