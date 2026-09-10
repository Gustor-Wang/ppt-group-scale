import math, os
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR

here = os.path.dirname(os.path.abspath(__file__))
os.chdir(here)

img = Image.new('RGB', (800, 500), 'white')
d = ImageDraw.Draw(img)
d.line([(60, 440), (760, 440)], fill='black', width=3)
d.line([(60, 440), (60, 40)], fill='black', width=3)
pts = [(x, 440 - 180 * math.exp(-((x - 400) / 140.0) ** 2) - 60 * math.exp(-((x - 200) / 80.0) ** 2))
       for x in range(60, 760, 4)]
d.line(pts, fill=(200, 30, 30), width=4)
pts = [(x, 440 - 300 * math.exp(-((x - 550) / 110.0) ** 2)) for x in range(60, 760, 4)]
d.line(pts, fill=(30, 60, 200), width=4)
img.save('fig_sample.png')

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
s = prs.slides.add_slide(prs.slide_layouts[6])

tb = s.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(12), Inches(0.8))
r = tb.text_frame.paragraphs[0].add_run()
r.text = '组合等比缩放测试（选中组合 → 组合缩放选项卡）'
r.font.size = Pt(28)
r.font.name = 'Microsoft YaHei'

pic = s.shapes.add_picture('fig_sample.png', Inches(1), Inches(1.6), width=Inches(6))

lab = s.shapes.add_textbox(Inches(1.2), Inches(5.8), Inches(4), Inches(0.6))
rl = lab.text_frame.paragraphs[0].add_run()
rl.text = '图 3B  G(r) 对分布函数'
rl.font.size = Pt(20)
rl.font.name = 'Microsoft YaHei'

ann = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.5), Inches(2.0), Inches(2.6), Inches(0.9))
ann.text_frame.text = '主峰 T = 620 K'
for para in ann.text_frame.paragraphs:
    for rn in para.runs:
        rn.font.size = Pt(18)
        rn.font.name = 'Microsoft YaHei'

ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(7.2), Inches(2.45), Inches(5.2), Inches(3.1))
ln.line.width = Pt(2.5)

tag = s.shapes.add_textbox(Inches(9.8), Inches(4.6), Inches(2.4), Inches(0.6))
r2 = tag.text_frame.paragraphs[0].add_run()
r2.text = 'ΔG = 12.4 meV'
r2.font.size = Pt(22)
r2.font.name = 'Microsoft YaHei'

prs.save('test.pptx')
print('TEST DECK OK: 1 slide, 6 shapes (pic+3 text+rect+connector)')
