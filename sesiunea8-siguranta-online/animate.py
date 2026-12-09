"""Post-process a pptxgenjs deck: add entrance animations (on click), trigger
(interactive) animations, slide transitions and 3D bevels.

spec JSON: { "<slide number>": {
    "transition": "fade" | "push" | "wipe",
    "clicks": [ {"shapes": ["name", ...], "effect": "fade"|"wipe"|"zoom"}, ... ],
    "auto":   [ {"shapes": [...], "effect": "fade", "delay": 0} ],   # after previous, no click
    "triggers": [ {"trigger": "name", "shapes": [...], "effect": "fade"} ]
}}
Shapes whose name starts with "3d-" get a bevel + light rig.
"""
import json, re, sys, zipfile, shutil, os

src, spec_path, out = sys.argv[1:4]
spec = json.load(open(spec_path))

EFFECTS = {
    # presetID, subtype, behaviour xml (spid placeholder {s}, ids {a})
    "fade": (10, 0, '<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{a}" dur="500"/><p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl></p:cBhvr></p:animEffect>'),
    "wipe": (22, 8, '<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr><p:cTn id="{a}" dur="500"/><p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl></p:cBhvr></p:animEffect>'),
    "up": (22, 4, '<p:animEffect transition="in" filter="wipe(down)"><p:cBhvr><p:cTn id="{a}" dur="500"/><p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl></p:cBhvr></p:animEffect>'),
    "zoom": (53, 16, '<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{a}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_w</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_w"/></p:val></p:tav></p:tavLst></p:anim><p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{b}" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_h</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_h"/></p:val></p:tav></p:tavLst></p:anim><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{c}" dur="500"/><p:tgtEl><p:spTgt spid="{s}"/></p:tgtEl></p:cBhvr></p:animEffect>'),
}

class Ids:
    def __init__(self): self.n = 2
    def next(self):
        self.n += 1
        return self.n

def effect_xml(ids, spid, effect, node_type, delay=0):
    pid, sub, beh = EFFECTS[effect]
    ctn = ids.next()
    setid = ids.next()
    beh = beh.format(s=spid, a=ids.next(), b=ids.next(), c=ids.next())
    return (f'<p:par><p:cTn id="{ctn}" presetID="{pid}" presetClass="entr" presetSubtype="{sub}" fill="hold" grpId="0" nodeType="{node_type}">'
            f'<p:stCondLst><p:cond delay="{delay}"/></p:stCondLst><p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="{setid}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
            f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
            f'<p:to><p:strVal val="visible"/></p:to></p:set>{beh}</p:childTnLst></p:cTn></p:par>')

def group_xml(ids, spids, effect, first_type, outer_delay):
    """One click/step: outer par (delay) > inner par > effects (first = first_type, rest with)."""
    o, i = ids.next(), ids.next()
    effs = "".join(effect_xml(ids, s, effect, first_type if k == 0 else "withEffect") for k, s in enumerate(spids))
    return (f'<p:par><p:cTn id="{o}" fill="hold"><p:stCondLst><p:cond delay="{outer_delay}"/></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="{i}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{effs}'
            f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>')

TRANS = {"fade": '<p:fade/>', "push": '<p:push dir="u"/>', "wipe": '<p:wipe dir="r"/>'}

def bevel(xml):
    def add(m):
        sp = m.group(0)
        if "<a:scene3d>" in sp: return sp
        return sp.replace("</p:spPr>", '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
                          '<a:sp3d><a:bevelT w="88900" h="50800"/></a:sp3d></p:spPr>', 1)
    return re.sub(r'<p:sp>(?:(?!</p:sp>).)*?name="3d-[^"]*"(?:(?!</p:sp>).)*?</p:sp>', add, xml, flags=re.S)

tmp = out + ".dir"
shutil.rmtree(tmp, ignore_errors=True)
zipfile.ZipFile(src).extractall(tmp)
sld_dir = os.path.join(tmp, "ppt", "slides")
problems = []
for f in os.listdir(sld_dir):
    m = re.match(r"slide(\d+)\.xml$", f)
    if not m: continue
    num = m.group(1)
    p = os.path.join(sld_dir, f)
    xml = open(p, encoding="utf-8").read()
    xml = bevel(xml)
    sp = spec.get(num, {})
    names = {}
    for mm in re.finditer(r'<p:cNvPr id="(\d+)" name="([^"]*)"', xml):
        names.setdefault(mm.group(2), mm.group(1))
    # which ids are text-bearing sp (need bldP)
    sp_ids = set(re.findall(r'<p:sp>\s*<p:nvSpPr>\s*<p:cNvPr id="(\d+)"', xml))
    def ids_of(lst):
        r = []
        for n in lst:
            if n not in names: problems.append(f"slide {num}: missing shape {n}")
            else: r.append(names[n])
        return r
    timing = ""
    animated = []
    if sp.get("clicks") or sp.get("triggers") or sp.get("auto"):
        ids = Ids()
        main = ""
        for a in sp.get("auto", []):
            s = ids_of(a["shapes"]); animated += s
            main += group_xml(ids, s, a.get("effect", "fade"), "afterEffect", a.get("delay", 0))
        for c in sp.get("clicks", []):
            s = ids_of(c["shapes"]); animated += s
            main += group_xml(ids, s, c.get("effect", "fade"), "clickEffect", "indefinite")
        seqs = ""
        if main:
            seqs += ('<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
                     + main + '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
                     '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>')
        for t in sp.get("triggers", []):
            trig = ids_of([t["trigger"]])
            s = ids_of(t["shapes"]); animated += s
            if not trig or not s: continue
            sid = ids.next()
            body = group_xml(ids, s, t.get("effect", "fade"), "clickEffect", "0")
            seqs += (f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{sid}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
                     f'<p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{trig[0]}"/></p:tgtEl></p:cond></p:stCondLst>'
                     f'<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>{body}</p:childTnLst></p:cTn>'
                     f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>')
        if not main:
            # PowerPoint expects ids starting at 2 for first seq: renumbering not required, ids are unique
            pass
        bld = "".join(f'<p:bldP spid="{s}" grpId="0" animBg="1"/>' for s in dict.fromkeys(animated) if s in sp_ids)
        timing = ('<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
                  + seqs + '</p:childTnLst></p:cTn></p:par></p:tnLst>' + (f'<p:bldLst>{bld}</p:bldLst>' if bld else "") + '</p:timing>')
    trans = TRANS.get(sp.get("transition", "fade"))
    trans_xml = f'<p:transition spd="med">{trans}</p:transition>'
    xml = re.sub(r'<p:transition.*?</p:transition>|<p:timing>.*?</p:timing>', '', xml, flags=re.S)
    if "</p:clrMapOvr>" in xml:
        xml = xml.replace("</p:clrMapOvr>", "</p:clrMapOvr>" + trans_xml + timing, 1)
    else:
        xml = xml.replace("</p:cSld>", "</p:cSld>" + trans_xml + timing, 1)
    open(p, "w", encoding="utf-8").write(xml)

if problems:
    print("\n".join(problems)); sys.exit(1)
if os.path.exists(out): os.remove(out)
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    # [Content_Types].xml first
    z.write(os.path.join(tmp, "[Content_Types].xml"), "[Content_Types].xml")
    for root, _, files in os.walk(tmp):
        for fn in files:
            full = os.path.join(root, fn)
            arc = os.path.relpath(full, tmp)
            if arc == "[Content_Types].xml": continue
            z.write(full, arc)
shutil.rmtree(tmp)
print("animated", out)
