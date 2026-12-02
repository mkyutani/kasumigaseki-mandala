"""picture.py・bands.py が共有する描画の部品（色・角の丸み・線・文字の幅）。"""

from pptx.enum.shapes import MSO_CONNECTOR
from pptx.oxml.ns import qn
from pptx.util import Pt

import render_mandala as M


tint = M.tint      # 白と混合した色（f=0 で元の色、1 で白）


def set_alpha(shape, alpha):
    """塗りの不透明度（0〜1）。"""
    for clr in shape._element.spPr.iter(qn("a:srgbClr")):
        el = clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 100000))})
        clr.append(el)
        break


def rounded(shape, r=0.2):
    """角の丸み（調整値）。調整値の無い形はそのまま。"""
    try:
        shape.adjustments[0] = r
    except (IndexError, AttributeError):
        pass
    return shape


def line(slide, x1, y1, x2, y2, color, width=0.75, dash=False, head=False):
    """直線。head=True で終点に矢じりを付ける。"""
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
    c.line.color.rgb = M._rgb(color)
    c.line.width = Pt(width)
    ln = c.line._get_or_add_ln()
    if dash:
        ln.append(ln.makeelement(qn("a:prstDash"), {"val": "sysDash"}))
    if head:
        ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))
    return c


def text_w(runs) -> float:
    """runs = [(text, pt, bold, color[, URL])] を 1 行に並べたときの幅（pt）。"""
    return sum(M._w(ch, bool(b)) * pt for t, pt, b, *_ in runs for ch in t)
