import win32com.client as win32
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

# === CONFIGURATION ===
excel_path = r"E:\Projects\Python Projects\Automate PPT generation\Demo.xlsx"
sheet_name = "Demo sheet"
# cell_range = "A1:Z100"
temp_image_path = r"E:\Projects\Python Projects\Automate PPT generation\temp_range.png"
ppt_path = r"E:\Projects\Python Projects\Automate PPT generation\output_presentation.pptx"

# --- Step 1: Export Excel Range as Image ---
excel = win32.Dispatch("Excel.Application")
excel.Visible = False
wb = excel.Workbooks.Open(excel_path)
ws = wb.Sheets(sheet_name)

xlUp = -4162
xlToLeft = -4159

# Find last used row and column (works anywhere in sheet)
last_row = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
last_col = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

# Find first used row and column
first_row = ws.UsedRange.Row
first_col = ws.UsedRange.Column

# ✅ Build dynamic range safely
cell_range = ws.Range(ws.Cells(first_row, first_col), ws.Cells(last_row, last_col))
print(cell_range)

# Copy range as picture
cell_range.CopyPicture(Format=2)

# Copy range as picture
# ws.Range(cell_range).CopyPicture(Format=2)

# Paste to chart object for export
# chart = ws.ChartObjects().Add(0, 0, ws.Range(cell_range).Width, ws.Range(cell_range).Height)
chart = ws.ChartObjects().Add(0, 0, cell_range.Width, cell_range.Height)
chart.Chart.Paste()
chart.Chart.Export(temp_image_path)
chart.Delete()

wb.Close(False)
excel.Quit()

# --- Step 2: Create PPT without opening PowerPoint ---
prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout

# Add title (centered at top, underlined)
title_shape = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.33), Inches(1))
text_frame = title_shape.text_frame
text_frame.text = "Input and Output analysis"


# Style the title
p = text_frame.paragraphs[0]
p.alignment = PP_ALIGN.CENTER
run = p.runs[0]
run.font.size = Pt(28)
run.font.bold = True
run.font.underline = True
run.font.color.rgb = RGBColor(0, 0, 0)

# Insert picture and center it
pic = slide.shapes.add_picture(temp_image_path, 0, 0, width=Inches(12.33), height=Inches(6.22))

# Slide dimensions
slide_width = prs.slide_width
slide_height = prs.slide_height

# Center image horizontally & vertically
pic.left = int((slide_width - pic.width) / 2)
pic.top = int((slide_height - pic.height) / 2) + Inches(0.3)

# Save PPT
prs.save(ppt_path)
print(f"✅ Slide created with title and centered image at {ppt_path}")
