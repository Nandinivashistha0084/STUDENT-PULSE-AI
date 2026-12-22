"""Add entrance animations + slide transitions to a pptxgenjs deck.

Shapes named a<step>[f|u|z|w]_<label> animate automatically when the slide opens (no clicks):
step = order group, f = fade, u = float in, z = zoom, w = wipe from left. Default: picture -> zoom,
line -> wipe, everything else -> float in.
usage: python animate.py in.pptx out.pptx
"""
import re, sys, zipfile
from lxml import etree

NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
NAME = re.compile(r"^a(\d+)([fuzw]?)_")
GAP, STAGGER = 280, 60  # ms between steps / between items inside a step


class Ids:
    def __init__(self): self.n = 2
    def __call__(self): self.n += 1; return self.n


def tgt(spid): return f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'


def show(nid, spid):
    return (f'<p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
            f'{tgt(spid)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
            f'<p:to><p:strVal val="visible"/></p:to></p:set>')


def anim(nid, spid, attr, frm, to, dur):
    return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}" fill="hold"/>{tgt(spid)}'
            f'<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>'
            f'<p:tav tm="0"><p:val><p:strVal val="{frm}"/></p:val></p:tav>'
            f'<p:tav tm="100000"><p:val><p:strVal val="{to}"/></p:val></p:tav></p:tavLst></p:anim>')


def effect(nid, spid, kind, delay, first):
    node = "afterEffect" if first else "withEffect"
    if kind == "f":
        preset, sub, dur = 10, 0, 500
        body = show(nid, spid) + f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/>{tgt(spid)}</p:cBhvr></p:animEffect>'
    elif kind == "w":
        preset, sub, dur = 22, 8, 450
        body = show(nid, spid) + f'<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/>{tgt(spid)}</p:cBhvr></p:animEffect>'
    elif kind == "z":
        preset, sub, dur = 53, 16, 500
        body = (show(nid, spid) + anim(nid, spid, "ppt_w", "0", "#ppt_w", dur) + anim(nid, spid, "ppt_h", "0", "#ppt_h", dur)
                + f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/>{tgt(spid)}</p:cBhvr></p:animEffect>')
    else:  # float in
        preset, sub, dur = 42, 0, 600
        body = (show(nid, spid) + f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{nid()}" dur="{dur}"/>{tgt(spid)}</p:cBhvr></p:animEffect>'
                + anim(nid, spid, "ppt_x", "#ppt_x", "#ppt_x", dur) + anim(nid, spid, "ppt_y", "#ppt_y+.1", "#ppt_y", dur))
    return (f'<p:par><p:cTn id="{nid()}" presetID="{preset}" presetClass="entr" presetSubtype="{sub}" fill="hold" grpId="0" nodeType="{node}">'
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>')


def timing_for(xml_bytes):
    root = etree.fromstring(xml_bytes)
    items = []  # (step, order, spid, kind, is_sp)
    for order, el in enumerate(root.iter("{%s}sp" % NS["p"], "{%s}pic" % NS["p"], "{%s}cxnSp" % NS["p"])):
        c = el.find(".//p:cNvPr", NS)
        if c is None: continue
        m = NAME.match(c.get("name", ""))
        if not m: continue
        kind = m.group(2)
        if not kind:
            geom = el.find(".//a:prstGeom", NS)
            if el.tag.endswith("pic"): kind = "z"
            elif geom is not None and geom.get("prst") == "line": kind = "w"
            else: kind = "u"
        items.append((int(m.group(1)), order, c.get("id"), kind, not el.tag.endswith("pic")))
    if not items: return None
    items.sort()
    steps = sorted({s for s, *_ in items})
    start = {s: i * GAP for i, s in enumerate(steps)}
    nid = Ids()
    effects, seen = [], {}
    for k, (s, _, spid, kind, _) in enumerate(items):
        i = seen.get(s, 0); seen[s] = i + 1
        effects.append(effect(nid, spid, kind, start[s] + i * STAGGER, k == 0))
    outer = nid(); inner = nid()
    bld = "".join(f'<p:bldP spid="{spid}" grpId="0" animBg="1"/>' for *_, spid, _, is_sp in items if is_sp)
    return ('<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            f'<p:par><p:cTn id="{outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="{inner}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            + "".join(effects) +
            '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
            '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            '</p:childTnLst></p:cTn></p:par></p:tnLst>'
            + (f'<p:bldLst>{bld}</p:bldLst>' if bld else '') + '</p:timing>')


TRANSITIONS = ['<p:fade/>', '<p:push dir="u"/>', '<p:wipe dir="r"/>', '<p:fade/>']


def main(src, dst):
    zin = zipfile.ZipFile(src)
    zout = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
    for info in zin.infolist():
        data = zin.read(info.filename)
        m = re.match(r"ppt/slides/slide(\d+)\.xml$", info.filename)
        if m:
            n = int(m.group(1))
            xml = data.decode("utf-8")
            xml = re.sub(r"<p:transition.*?</p:transition>|<p:timing>.*?</p:timing>", "", xml, flags=re.S)
            trans = f'<p:transition spd="med">{TRANSITIONS[(n - 1) % len(TRANSITIONS)] if n > 1 else "<p:fade/>"}</p:transition>'
            timing = timing_for(data) or ""
            anchor = "<p:extLst>" if re.search(r"</p:clrMapOvr>\s*<p:extLst>", xml) else "</p:sld>"
            idx = xml.rfind(anchor)
            xml = xml[:idx] + trans + timing + xml[idx:]
            data = xml.encode("utf-8")
            print('slide', n, xml.count('presetClass="entr"'), 'animations')
        zout.writestr(info, data)
    zout.close()


main(sys.argv[1], sys.argv[2])
