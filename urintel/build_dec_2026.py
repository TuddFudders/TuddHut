import copy, sys
from pptx import Presentation
from pptx.oxml.ns import qn

SRC, OUT = sys.argv[1], sys.argv[2]
prs = Presentation(SRC)
slide = prs.slides[0]
shp = {s.shape_id: s for s in slide.shapes}

def R(text, b=None, i=None, u=None, sz=None, link=None):
    return dict(text=text, b=b, i=i, u=u, sz=sz, link=link)

def build_para(tmpl_p, runs):
    """New <a:p> from template paragraph: keeps pPr and first run's rPr styling."""
    p = copy.deepcopy(tmpl_p)
    tmpl_r = None
    for child in list(p):
        if child.tag in (qn('a:r'), qn('a:br'), qn('a:fld')):
            if tmpl_r is None and child.tag == qn('a:r'):
                tmpl_r = copy.deepcopy(child)
            p.remove(child)
    if tmpl_r is None:
        tmpl_r = p.makeelement(qn('a:r'), {}); tmpl_r.append(p.makeelement(qn('a:t'), {}))
    end = p.find(qn('a:endParaRPr'))
    for spec in runs:
        r = copy.deepcopy(tmpl_r)
        rPr = r.find(qn('a:rPr'))
        if rPr is None:
            rPr = r.makeelement(qn('a:rPr'), {}); r.insert(0, rPr)
        for h in rPr.findall(qn('a:hlinkClick')): rPr.remove(h)
        for key, attr in (('b','b'),('i','i')):
            v = spec[key]
            if v is None: rPr.attrib.pop(attr, None)
            else: rPr.set(attr, '1' if v else '0')
        if spec['u']: rPr.set('u', 'sng')
        else: rPr.attrib.pop('u', None)
        if spec['sz']: rPr.set('sz', str(int(spec['sz']*100)))
        r.find(qn('a:t')).text = spec['text']
        if end is not None: end.addprevious(r)
        else: p.append(r)
    return p

def set_text(shape, paras):
    """paras: list of (template_paragraph_index, [runs])"""
    txBody = shape.text_frame._txBody
    old = txBody.findall(qn('a:p'))
    new = [build_para(old[ti], runs) for ti, runs in paras]
    for o in old: txBody.remove(o)
    for n in new: txBody.append(n)
    # hyperlinks: go back through python-pptx to create rels
    links = [spec['link'] for _, runs in paras for spec in runs]
    allruns = [r for p in shape.text_frame.paragraphs for r in p.runs]
    assert len(allruns) == len(links), (len(allruns), len(links))
    for r, l in zip(allruns, links):
        if l: r.hyperlink.address = l

# ---------------- Header ----------------
ed = shp[23]
ed.left, ed.width = 2650000, 3900000
runs = ed.text_frame.paragraphs[0].runs
runs[0].text, runs[1].text, runs[2].text = 'December 2026: 5', 'th', ' Edition'

H = lambda t: R(t, b=True, sz=11)
B = lambda t: R(t, sz=11)
L = lambda t, url: R(t, i=True, sz=10, link=url)
C = lambda t: R(t, i=True, sz=10)
blank = (3, [R('', sz=10.5)])

set_text(shp[13], [
  (0, [R('Executive Summary:', b=True, u=True, sz=14), R(' ', b=True, sz=14),
       B('In its tenth month, the Iran war became a contest of clocks: Washington says it no longer needs a deal as the CIA forecasts Iran\u2019s oil revenue hitting zero by year\u2019s end, while Tehran ordered its forces to break the blockade and two more ships burned in Hormuz. An F-16 was lost off Oman, Houthi missiles struck Riyadh, and the carrier count fell back to two as USS Theodore Roosevelt relieved USS George Washington.')]),
  (1, [R('Key Events', b=True, u=True, sz=14)]),
  (2, [H('Tehran Orders Forces to Break Blockade:'),
       B(' In mid-December security chief Mohsen Rezaei said blockade-breaking operations had begun and told forces to attack U.S. ships that close within an unstated range. CENTCOM reports 174 ships diverted and seven disabled as of 20 December. '),
       L('(Confirmed \u2014 Al Jazeera', 'https://www.aljazeera.com/news/2026/12/16/iran-says-it-has-begun-to-break-the-us-naval-blockade-what-are-its-options'),
       C(', '),
       L('CENTCOM)', 'https://www.aninews.in/news/world/europe/us-forces-divert-174-vessels-disable-7-attempting-to-breach-iran-blockade-centcom20261221060132/')]),
  blank,
  (2, [H('Two Ships Struck in Hormuz:'),
       B(' On 20 December UKMTO reported a tanker and a bulk carrier hit by unidentified projectiles; both caught fire, with no casualties. The IRGC Navy claimed two tankers struck mines. '),
       L('(Confirmed \u2014 UKMTO)', 'https://www.arabnews.com/middle-east/two-vessels-struck-set-ablaze-in-hormuz-maritime-agency-3017218')]),
  blank,
  (2, [H('F-16 Lost Off Oman:'),
       B(' An F-16 went down near Hormuz on 4 December; the pilot was rescued. CENTCOM\u2019s preliminary finding is \u201cincorrect targeting\u201d by another aircraft; the full investigation continues. '),
       L('(Probable \u2014 CBS News)', 'https://www.cbsnews.com/news/us-f-16-fighter-friendly-fire-confirmed-strait-of-hormuz/')]),
  blank,
  (2, [H('Houthi Missiles Hit Riyadh:'),
       B(' A 9 December strike on the Kingdom Tower injured 13; Saudi defenses downed more missiles and drones on 15\u201316 December. Pakistan and Turkey pledged support under the Mecca pact. '),
       L('(Confirmed \u2014 Al Jazeera', 'https://www.aljazeera.com/news/2026/12/9/houthi-strike-on-riyadhs-kingdom-tower-injures-13-damages-site'),
       C(', '),
       L('NBC)', 'https://www.nbcnews.com/world/pakistan/pakistan-turkey-pledge-support-saudi-arabia-houthi-attacks-defense-pac-rcna611628')]),
  blank,
  (10, [H('\u201cAnalyst\u201d Comment: '),
        B('Tehran\u2019s order will likely play out as deniable mine and projectile attacks on merchant ships, not a direct fight with U.S. warships. '),
        H('The Bottom Line: '),
        B('January tests whose clock runs out first: Iran\u2019s treasury or the Navy\u2019s endurance on an open-ended blockade. '),
        H('Holiday Note: '),
        B('On Christmas Eve, the only unknown track we want on the scope is NORAD\u2019s Santa.')]),
])

# ---------------- AOR history ----------------
set_text(shp[22], [
  (0, [R('The Soviet Christmas Airlift (24 Dec 1979): ', b=True, sz=10.5),
       R('On Christmas Eve, Soviet transports began flying elite troops into Kabul and Bagram; motorized rifle divisions crossed the border the next day. Washington answered with the Carter Doctrine and, on 1 March 1980, the Rapid Deployment Joint Task Force, with Ninth Air Force as its air arm \u2014 the lineage of today\u2019s AFCENT ', sz=10.5),
       R('(State Dept', sz=10.5, link='https://history.state.gov/milestones/1977-1980/soviet-invasion-afghanistan'),
       R(', ', sz=10.5),
       R('AFCENT)', sz=10.5, link='https://www.afcent.af.mil/About/History/'),
       R('.', sz=10.5)]),
  (1, [R('Recommended: ', b=True, i=True, sz=10.5), R('Steve Coll\u2019s ', i=True, sz=10.5),
       R('Ghost Wars', i=True, sz=10.5, link='https://search.worldcat.org/search?q=Ghost+Wars+Steve+Coll'),
       R('.', i=True, sz=10.5)]),
])

# ---------------- Fun facts ----------------
set_text(shp[49], [
  (0, [R('A wrong number in a 1955 Sears ad sent a child\u2019s call to Col. Harry Shoup\u2019s air-defense ops desk. He played along, and NORAD has tracked Santa every Christmas Eve since. ', sz=10.5),
       R('(Military Times)', sz=10.5, link='https://www.militarytimes.com/veterans/military-history/2025/12/24/the-real-story-of-how-norad-began-tracking-santa-claus/')]),
  (2, [R('Bob Hope\u2019s final USO Christmas tour (Dec 1990) played to Desert Shield troops in Saudi Arabia and Bahrain. ', sz=10.5),
       R('(USO)', sz=10.5, link='https://www.uso.org/stories/2523-for-40-years-bob-hope-uso-christmas-shows-brightened-the-holidays-for-deployed-troops')]),
])
from pptx.util import Pt
shp[49].text_frame.paragraphs[1].space_before = Pt(5)
shp[49].top = shp[49].top - 30000

# ---------------- Asset of the Day ----------------
set_text(shp[11], [(0, [R('Asset ', b=True, sz=16), R('of the Day: ', b=True, sz=16), R('Coyote C-UAS', b=True, i=True, sz=16)])])
shp[32].width = 4500000
set_text(shp[32], [(0, [R('Role: ', b=True, sz=10.5),
    R('RTX\u2019s jet-powered, tube-launched interceptor', sz=10.5, link='https://en.wikipedia.org/wiki/Raytheon_Coyote'),
    R(' \u2014 the hard-kill shooter of the Army\u2019s LIDS counter-drone system.', sz=10.5)])])
set_text(shp[18], [
  (0, [R('Max Range: ', b=True, sz=11), R('~15 km', sz=11)]),
  (1, [R('Speed: ', b=True, sz=11), R('~555 km/h', sz=11)]),
  (2, [R('Targets: ', b=True, sz=11), R('Grp 1\u20133 UAS', sz=11)]),
  (3, [R('Launcher: ', b=True, sz=11), R('4-cell', sz=11)]),
])
set_text(shp[15], [(0, [R('Note: ', b=True, i=True, sz=12),
    R('Built so a $40K Shahed costs a Coyote, not a Patriot. CJCS Gen. Caine said Coyote and Merops have \u201cprobably been doing the lion\u2019s share of the drone killing\u201d in the Iran war; RTX is scaling production. ', i=True, sz=11),
    R('(DefenseScoop', i=True, sz=11, link='https://defensescoop.com/2026/04/10/drone-defense-middle-east-centcom-jiatf-401/'),
    R(', ', i=True, sz=11),
    R('NDM)', i=True, sz=11, link='https://www.nationaldefensemagazine.org/articles/2026/7/20/raytheon-scaling-coyote-effector-production-for-operation-epic-fury')])])

# ---------------- Christmas lights on the black divider lines ----------------
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from lxml import etree
COLORS = ['E3262E', '1FA34A', 'F7C325', '2F7DE1', 'F2F2F2', 'E3262E', 'F7C325', '1FA34A', '2F7DE1']
BW, BH, CW, CH = 62000, 100000, 44000, 26000   # bulb w/h, cap w/h (EMU)
_n = [0]
def bulb(cx, cy, direction, tilt, sc=1.0):
    """cx,cy = point on the line; direction: 'up','down','left','right'"""
    color = COLORS[_n[0] % len(COLORS)]; _n[0] += 1
    rot = {'down': 0, 'up': 180, 'right': 270, 'left': 90}[direction] + tilt
    import math
    a = math.radians(rot)
    # unit vector pointing from line toward bulb tip (screen coords, y down)
    ux, uy = -math.sin(a), math.cos(a)
    def put(shape_type, w, h, dist, fill, glow):
        x = cx + ux*dist - w/2; y = cy + uy*dist - h/2
        s = slide.shapes.add_shape(shape_type, int(x), int(y), int(w), int(h))
        s.rotation = rot % 360
        s.fill.solid(); s.fill.fore_color.rgb = RGBColor.from_string(fill)
        s.line.fill.background()
        s.shadow.inherit = False
        if glow:
            spPr = s._element.spPr
            eff = spPr.find(qn('a:effectLst'))
            if eff is None: eff = etree.SubElement(spPr, qn('a:effectLst'))
            g = etree.SubElement(eff, qn('a:glow'), rad='50800')
            c = etree.SubElement(g, qn('a:srgbClr'), val=fill)
            etree.SubElement(c, qn('a:alpha'), val='55000')
        return s
    bw, bh, cw, ch = BW*sc, BH*sc, CW*sc, CH*sc
    put(MSO_SHAPE.ROUNDED_RECTANGLE, cw, ch, ch/2, '2E4A2E', False)          # socket cap
    put(MSO_SHAPE.OVAL, bw, bh, ch + bh/2 - 8000*sc, color, True)              # bulb
    put(MSO_SHAPE.OVAL, bw*0.32, bh*0.32, ch + bh*0.32, 'FFFFFF', False)       # highlight

def string_h(y, x0, x1, step, direction, skip=(), sc=1.0):
    x = x0; k = 0
    while x <= x1:
        if not any(a <= x <= b for a, b in skip):
            bulb(x, y, direction, 14 if k % 2 else -14, sc)
        x += step; k += 1

def string_v(x, y0, y1, step, skip=(), sc=1.0):
    y = y0; k = 0
    while y <= y1:
        if not any(a <= y <= b for a, b in skip):
            bulb(x, y, 'left' if k % 2 else 'right', 0, sc)
        y += step; k += 1

LINE_HDR_Y = 1159345   # header bottom
VLINE_X    = 4576174   # center divider
RH1_Y      = 2821386   # AOR history / fun facts
RH2_Y      = 4216319   # fun facts / asset
string_h(LINE_HDR_Y - 22860, 120000, 9080000, 290000, 'up', sc=0.85)
string_v(VLINE_X, 1600000, 6780000, 330000, sc=0.8)
string_h(RH1_Y - 22860, 4800000, 9080000, 290000, 'up', sc=0.85)
string_h(RH2_Y - 22860, 4800000, 9080000, 290000, 'up', sc=0.75)
# lift tagline + edition clear of the header string
for sid, dy in ((7, -100000), (23, -80000)):
    shp[sid].top = shp[sid].top + dy

# ---------------- Picture ----------------
if len(sys.argv) > 3:
    pic = shp[56]
    img_part = pic.image._part if hasattr(pic.image, '_part') else None
    rId = pic._element.blipFill.find(qn('a:blip')).get(qn('r:embed'))
    part = slide.part.related_part(rId)
    part._blob = open(sys.argv[3], 'rb').read()

prs.save(OUT)
print('saved', OUT)
