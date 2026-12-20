from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

blank_layout = prs.slide_layouts[6]
slide = prs.slides.add_slide(blank_layout)

# Title Header
txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(12.33), Inches(1.0))
tf = txBox.text_frame
tf.word_wrap = True
p = tf.paragraphs[0]
p.text = "AI-Enabled IoT Platform for Intelligent Monitoring of Electrical Devices"
p.font.bold = True
p.font.size = Pt(22)
p.alignment = PP_ALIGN.CENTER

p2 = tf.add_paragraph()
p2.text = "AJEENKYA DY PATIL SCHOOL OF ENGINEERING PUNE - DEPARTMENT OF AI & DS"
p2.font.size = Pt(12)
p2.alignment = PP_ALIGN.CENTER

# Save file
prs.save("AIoT_A3_Project_Poster_Filled.pptx")