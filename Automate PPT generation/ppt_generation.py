import win32com.client as win32

# === CONFIGURATION ===
excel_path = r"E:\Projects\Python Projects\Automate PPT generation\Demo.xlsx"
sheet_name = "Demo sheet"
cell_range = "A1:H19"
ppt_path = r"E:\Projects\Python Projects\Automate PPT generation\output_presentation.pptx" 

left_inch = 1
top_inch = 1
width_inch = 5

# Launch Excel (hidden)
excel = win32.Dispatch("Excel.Application")
excel.Visible = False
wb = excel.Workbooks.Open(excel_path)
ws = wb.Sheets(sheet_name)

# Copy the range as a picture (xlPicture = -4147)
ws.Range(cell_range).CopyPicture(Format=-4147)

# Launch PowerPoint
ppt = win32.Dispatch("PowerPoint.Application")
ppt.Visible = True
ppt.DisplayAlerts = False

# Create a new presentation
presentation = ppt.Presentations.Add()
slide = presentation.Slides.Add(1, 12)  # 12 = ppLayoutBlank

# Paste the picture onto the slide
shape = slide.Shapes.Paste()[0]

# Convert inches to points (1 inch = 72 points in PowerPoint)
shape.Left = left_inch * 72
shape.Top = top_inch * 72
if width_inch:
    shape.Width = width_inch * 72

# Save PPT
presentation.SaveAs(ppt_path)

# Clean up
presentation.Close()
wb.Close(False)
excel.Quit()
ppt.Quit()

print(f"✅ Screenshot of {cell_range} from {sheet_name} inserted into {ppt_path}")
