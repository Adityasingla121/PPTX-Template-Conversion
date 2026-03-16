import warnings
import copy
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN


TITLE_FONT   = "Lora"
HEADING_FONT = "Raleway"
BODY_FONT    = "PT Sans"
DARK         = RGBColor(0x36, 0x36, 0x36)
SUBTEXT      = RGBColor(0x55, 0x55, 0x55)
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)

ZONES = {
    "s1_title":  (0.046, 0.213, 0.580, 0.267),
    "s1_title2": (0.046, 0.533, 0.580, 0.267),
    "s1_sub":    (0.046, 0.640, 0.580, 0.133),
    "s2_title":  (0.037, 0.100, 0.900, 0.093),
    "s2_n1":     (0.052, 0.267, 0.188, 0.200), "s2_h1": (0.052, 0.493, 0.247, 0.080), "s2_b1": (0.052, 0.587, 0.247, 0.280),
    "s2_n2":     (0.356, 0.267, 0.188, 0.200), "s2_h2": (0.356, 0.493, 0.247, 0.080), "s2_b2": (0.356, 0.587, 0.247, 0.280),
    "s2_n3":     (0.660, 0.267, 0.188, 0.200), "s2_h3": (0.660, 0.493, 0.247, 0.080), "s2_b3": (0.660, 0.587, 0.247, 0.280),
    "s3_label":  (0.068, 0.213, 0.600, 0.053),
    "s3_title":  (0.068, 0.280, 0.600, 0.373),
    "s3_sub":    (0.068, 0.680, 0.525, 0.120),
    "s4_title":  (0.465, 0.133, 0.502, 0.113),
    "s4_body":   (0.465, 0.280, 0.502, 0.600),
    "s5_title":  (0.037, 0.100, 0.900, 0.093),
    "s5_lh":     (0.056, 0.813, 0.405, 0.080), "s5_lb": (0.056, 0.907, 0.405, 0.107),
    "s5_rh":     (0.536, 0.813, 0.405, 0.080), "s5_rb": (0.536, 0.907, 0.405, 0.107),
    "s6_title":  (0.037, 0.100, 0.900, 0.093),
    "s6_tl_h":   (0.049, 0.240, 0.412, 0.060), "s6_tl_b": (0.049, 0.320, 0.412, 0.213),
    "s6_tr_h":   (0.529, 0.240, 0.412, 0.060), "s6_tr_b": (0.529, 0.320, 0.412, 0.213),
    "s6_bl_h":   (0.049, 0.613, 0.412, 0.060), "s6_bl_b": (0.049, 0.693, 0.412, 0.213),
    "s6_br_h":   (0.529, 0.613, 0.412, 0.060), "s6_br_b": (0.529, 0.693, 0.412, 0.213),
    "s7_title":  (0.037, 0.100, 0.900, 0.093),
    "s7_n1":     (0.037, 0.487, 0.281, 0.073), "s7_d1": (0.052, 0.573, 0.251, 0.307),
    "s7_n2":     (0.349, 0.487, 0.281, 0.073), "s7_d2": (0.364, 0.573, 0.251, 0.307),
    "s7_n3":     (0.660, 0.487, 0.281, 0.073), "s7_d3": (0.675, 0.573, 0.251, 0.307),
    "s8_title":  (0.037, 0.100, 0.900, 0.093),
    "s8_h1":     (0.037, 0.527, 0.203, 0.060), "s8_b1": (0.037, 0.607, 0.203, 0.280),
    "s8_h2":     (0.278, 0.527, 0.203, 0.060), "s8_b2": (0.278, 0.607, 0.203, 0.280),
    "s8_h3":     (0.517, 0.527, 0.203, 0.060), "s8_b3": (0.517, 0.607, 0.203, 0.280),
    "s8_h4":     (0.757, 0.527, 0.203, 0.060), "s8_b4": (0.757, 0.607, 0.203, 0.280),
    "s9_title":  (0.068, 0.120, 0.525, 0.120),
    "s9_l1":     (0.101, 0.280, 0.517, 0.060), "s9_l2": (0.101, 0.387, 0.517, 0.060),
    "s9_l3":     (0.101, 0.493, 0.517, 0.060), "s9_l4": (0.101, 0.600, 0.517, 0.060),
    "s9_l5":     (0.101, 0.707, 0.517, 0.060),
}


def _t(slide, zk, text, SW, SH, font=BODY_FONT, size=14, bold=False, color=DARK, align=PP_ALIGN.LEFT):
    if not str(text).strip():
        return
    xf, yf, wf, hf = ZONES[zk]
    txb = slide.shapes.add_textbox(Inches(xf*SW), Inches(yf*SH), Inches(wf*SW), Inches(hf*SH))
    tf  = txb.text_frame
    tf.word_wrap = True
    para = tf.paragraphs[0]
    para.alignment = align
    run = para.add_run()
    run.text = str(text)
    run.font.name      = font
    run.font.size      = Pt(max(7, round(size * SH / 7.5)))
    run.font.bold      = bold
    run.font.color.rgb = color


def _copy_bg(tmpl_prs, idx, target_prs):
    src = tmpl_prs.slides[idx]
    s   = target_prs.slides.add_slide(src.slide_layout)
    sp  = s.shapes._spTree
    for el in list(sp):
        if el.tag.endswith('}sp'):
            sp.remove(el)
    for el in src.shapes._spTree:
        if any(el.tag.endswith(t) for t in ('}sp','}pic','}grpSp','}cxnSp')):
            sp.append(copy.deepcopy(el))
    for sh in s.shapes:
        if sh.has_text_frame and not sh.is_placeholder:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    r.text = ""
    return s


def _title(data):
    t = data.get("slide_title","").strip()
    if t: return t
    b = data.get("body_text",[])
    return b[0].strip() if b else ""


def _lines(data):
    t = _title(data)
    b = data.get("bullets",[])
    x = data.get("body_text",[])
    ls = [i.get("text","") for i in b] if b else list(x)
    return [l for l in ls if l.strip() and l.strip() != t]


def _s1(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 0, target)
    title = _title(d); lines = _lines(d)
    words = title.split(); mid = max(1, len(words)//2)
    _t(s,"s1_title", " ".join(words[:mid]), SW,SH, font=TITLE_FONT,   size=44, bold=True,  color=DARK)
    _t(s,"s1_title2"," ".join(words[mid:]), SW,SH, font=TITLE_FONT,   size=44, bold=True,  color=DARK)
    if lines: _t(s,"s1_sub", lines[0], SW,SH, font=BODY_FONT, size=15, color=SUBTEXT)


def _s2(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 1, target)
    title = _title(d); lines = _lines(d)
    _t(s,"s2_title",title,SW,SH,font=TITLE_FONT,size=22,bold=True,color=DARK,align=PP_ALIGN.CENTER)
    c = max(1,(len(lines)+2)//3)
    gs = [lines[i:i+c] for i in range(0,len(lines),c)][:3]
    for i,(nk,hk,bk) in enumerate([("s2_n1","s2_h1","s2_b1"),("s2_n2","s2_h2","s2_b2"),("s2_n3","s2_h3","s2_b3")]):
        if i>=len(gs): break
        g=gs[i]
        _t(s,nk,str(i+1),SW,SH,font=HEADING_FONT,size=46,bold=True,color=DARK,align=PP_ALIGN.CENTER)
        _t(s,hk,g[0],SW,SH,font=HEADING_FONT,size=15,bold=True,color=DARK,align=PP_ALIGN.CENTER)
        if len(g)>1: _t(s,bk," ".join(g[1:]),SW,SH,font=BODY_FONT,size=11,color=SUBTEXT,align=PP_ALIGN.CENTER)


def _s3(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 2, target)
    title = _title(d); lines = _lines(d)
    pts = title.split(None,1); label = pts[1] if len(pts)>1 and pts[0][0].isdigit() else title
    _t(s,"s3_label","CHAPTER",SW,SH,font=HEADING_FONT,size=10,bold=True,color=SUBTEXT)
    _t(s,"s3_title",label,SW,SH,font=TITLE_FONT,size=38,bold=True,color=DARK)
    if lines: _t(s,"s3_sub",lines[0],SW,SH,font=BODY_FONT,size=13,color=SUBTEXT)


def _s4(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 3, target)
    title = _title(d); lines = _lines(d)
    _t(s,"s4_title",title,SW,SH,font=TITLE_FONT,size=22,bold=True,color=DARK)
    if lines: _t(s,"s4_body"," ".join(lines),SW,SH,font=BODY_FONT,size=13,color=DARK)


def _s5(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 4, target)
    title = _title(d); lines = _lines(d)
    _t(s,"s5_title",title,SW,SH,font=TITLE_FONT,size=22,bold=True,color=DARK,align=PP_ALIGN.CENTER)
    mid=max(1,len(lines)//2); L=lines[:mid]; R=lines[mid:]
    if L:
        _t(s,"s5_lh",L[0],SW,SH,font=HEADING_FONT,size=15,bold=True,color=DARK,align=PP_ALIGN.CENTER)
        if len(L)>1: _t(s,"s5_lb"," ".join(L[1:]),SW,SH,font=BODY_FONT,size=11,color=SUBTEXT,align=PP_ALIGN.CENTER)
    if R:
        _t(s,"s5_rh",R[0],SW,SH,font=HEADING_FONT,size=15,bold=True,color=DARK,align=PP_ALIGN.CENTER)
        if len(R)>1: _t(s,"s5_rb"," ".join(R[1:]),SW,SH,font=BODY_FONT,size=11,color=SUBTEXT,align=PP_ALIGN.CENTER)


def _s6(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 5, target)
    title = _title(d); lines = _lines(d)
    _t(s,"s6_title",title,SW,SH,font=TITLE_FONT,size=22,bold=True,color=DARK)
    c=max(1,(len(lines)+3)//4); gs=[lines[i:i+c] for i in range(0,len(lines),c)][:4]
    for i,(hk,bk) in enumerate([("s6_tl_h","s6_tl_b"),("s6_tr_h","s6_tr_b"),("s6_bl_h","s6_bl_b"),("s6_br_h","s6_br_b")]):
        if i>=len(gs): break
        g=gs[i]
        _t(s,hk,g[0],SW,SH,font=HEADING_FONT,size=13,bold=True,color=DARK)
        if len(g)>1: _t(s,bk," ".join(g[1:]),SW,SH,font=BODY_FONT,size=11,color=SUBTEXT)


def _s7(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 6, target)
    title = _title(d); lines = _lines(d)
    _t(s,"s7_title",title,SW,SH,font=TITLE_FONT,size=22,bold=True,color=DARK,align=PP_ALIGN.CENTER)
    pairs=[(lines[i],lines[i+1] if i+1<len(lines) else "") for i in range(0,min(len(lines),6),2)][:3]
    for i,(nk,dk) in enumerate([("s7_n1","s7_d1"),("s7_n2","s7_d2"),("s7_n3","s7_d3")]):
        if i>=len(pairs): break
        _t(s,nk,pairs[i][0],SW,SH,font=HEADING_FONT,size=14,bold=True,color=DARK,align=PP_ALIGN.CENTER)
        _t(s,dk,pairs[i][1],SW,SH,font=BODY_FONT,size=11,color=SUBTEXT,align=PP_ALIGN.CENTER)


def _s8(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 7, target)
    title = _title(d); lines = _lines(d)
    _t(s,"s8_title",title,SW,SH,font=TITLE_FONT,size=22,bold=True,color=DARK,align=PP_ALIGN.CENTER)
    c=max(1,(len(lines)+3)//4); gs=[lines[i:i+c] for i in range(0,len(lines),c)][:4]
    for i,(hk,bk) in enumerate([("s8_h1","s8_b1"),("s8_h2","s8_b2"),("s8_h3","s8_b3"),("s8_h4","s8_b4")]):
        if i>=len(gs): break
        g=gs[i]
        _t(s,hk,g[0],SW,SH,font=HEADING_FONT,size=13,bold=True,color=DARK,align=PP_ALIGN.CENTER)
        if len(g)>1: _t(s,bk," ".join(g[1:]),SW,SH,font=BODY_FONT,size=11,color=SUBTEXT,align=PP_ALIGN.CENTER)


def _s9(tmpl, target, d, SW, SH):
    s = _copy_bg(tmpl, 8, target)
    title = _title(d); lines = _lines(d)
    _t(s,"s9_title",title,SW,SH,font=TITLE_FONT,size=28,bold=True,color=DARK)
    for i,lk in enumerate(["s9_l1","s9_l2","s9_l3","s9_l4","s9_l5"]):
        if i>=len(lines): break
        _t(s,lk,lines[i],SW,SH,font=BODY_FONT,size=13,color=SUBTEXT)


_MIDDLE = [_s2, _s3, _s4, _s5, _s6, _s7, _s8]


def generate_presentation(slides: list[dict], template_path: Path, output_path: Path):
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    tmpl   = Presentation(str(template_path))
    target = Presentation(str(template_path))
    SW     = target.slide_width.inches
    SH     = target.slide_height.inches

    for sid in list(target.slides._sldIdLst):
        target.slides._sldIdLst.remove(sid)

    total = len(slides)
    seq   = 0
    for idx, data in enumerate(slides):
        if idx == 0:
            fn = _s1
        elif idx == total - 1:
            fn = _s9
        else:
            fn   = _MIDDLE[seq % len(_MIDDLE)]
            seq += 1
        fn(tmpl, target, data, SW, SH)

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        target.save(str(output_path))

    print(f"  Saved {total} slides → {output_path}  [{SW:.1f}x{SH:.1f}\"]")