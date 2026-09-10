from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.enum.shapes import MSO_SHAPE_TYPE

def group_xfrm(g):
    xfrm = g.element.find(qn('p:grpSpPr')).find(qn('a:xfrm'))
    off, ext = xfrm.find(qn('a:off')), xfrm.find(qn('a:ext'))
    cho, che = xfrm.find(qn('a:chOff')), xfrm.find(qn('a:chExt'))
    return (int(off.get('x')), int(off.get('y')), int(ext.get('cx')), int(ext.get('cy')),
            int(cho.get('x')), int(cho.get('y')), int(che.get('cx')), int(che.get('cy')))

def abs_rect_of_picture(g):
    gx, gy, gcx, gcy, cx0, cy0, ccx, ccy = group_xfrm(g)
    sx, sy = gcx / float(ccx), gcy / float(ccy)
    for ch in g.shapes:
        if ch.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return (gx + (ch.left - cx0) * sx, gy + (ch.top - cy0) * sy,
                    ch.width * sx, ch.height * sy)
    return None

def find_group(prs, name):
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.name == name:
                return sh
    return None

def runs_of(shape):
    out = []
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for ch in shape.shapes:
            out += runs_of(ch)
    elif shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                if r.font.size:
                    out.append((r.text, r.font.size.pt))
    return out

b = Presentation('test_before.pptx')
a = Presentation('test_after.pptx')
gb, ga = find_group(b, 'TESTGROUP'), find_group(a, 'TESTGROUP')
rw, rh = ga.width / float(gb.width), ga.height / float(gb.height)
print('group ext  before: %.1f x %.1f pt' % (gb.width.pt, gb.height.pt))
print('group ext  after : %.1f x %.1f pt   ratio=%.4f / %.4f' % (ga.width.pt, ga.height.pt, rw, rh))
rb, ra = runs_of(gb), runs_of(ga)
ok = True
for (t1, s1), (t2, s2) in zip(rb, ra):
    ratio = s2 / s1
    ok = ok and abs(ratio - 1.5) < 0.01
    print('font %-26r %6.2f -> %6.2f  ratio=%.4f' % (t1, s1, s2, ratio))

pb, pa = abs_rect_of_picture(gb), abs_rect_of_picture(ga)
if pb and pa:
    wr, hr, lr, tr = (pa[2] / pb[2], pa[3] / pb[3], pa[0] / pb[0], pa[1] / pb[1])
    print('picture abs size  %.1f x %.1f -> %.1f x %.1f pt   ratio=%.4f / %.4f'
          % (pb[2], pb[3], pa[2], pa[3], wr, hr))
    ok = ok and abs(wr - 1.5) < 0.01 and abs(hr - 1.5) < 0.01
print('VERIFY:', 'PASS' if ok else 'FAIL')
