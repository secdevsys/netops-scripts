#!/usr/bin/env python3
"""
Recrée la diapositive « 4 étapes » (4_step_process.pptx) à l'identique :
formes, positions, couleurs, textes et animations.

Utilisation :
    pip install python-pptx
    python creer_4_etapes.py                 -> 4_step_process.pptx
    python creer_4_etapes.py mon_fichier.pptx

Les réglages modifiables sont regroupés dans la section PARAMÈTRES.
"""
import sys
from lxml import etree
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.dml.color import RGBColor

# ---------------------------------------------------------------- PARAMÈTRES
SORTIE = sys.argv[1] if len(sys.argv) > 1 else "4_step_process.pptx"

LARGEUR_DIAPO, HAUTEUR_DIAPO = 12192000, 6858000      # 16:9 « Grand écran » (EMU)
NB_ETAPES = 4
PAS = 2590800                                          # écart entre deux cercles (EMU)

CERCLE_X0, CERCLE_Y, CERCLE_D = 685800, 2247900, 2362200
TEXTE_X0, TEXTE_Y, TEXTE_D = 838200, 2400300, 2057400
ARC_X0, ARC_Y, ARC_D = 508000, 2070100, 2717800
ARC_EPAISSEUR = 4673          # adj3 de l'arc plein (en 1/100 000 du diamètre)

COULEUR_ARC = "00B0F0"        # bleu clair
COULEUR_CERCLE_ACTIF = "0E2841"  # bleu nuit atteint par l'animation
# Couleur de départ des cercles : couleur d'arrière-plan 1 (blanc) assombrie à 85 %

TITRE_ETAPE = "Étape {n}"
TEXTE_ETAPE = "Vous pouvez remplacer ce texte d’exemple"
POLICE_TITRES, POLICE_CORPS = "Aptos Display", "Aptos"

DUREE_BALAYAGE = 500          # ms – apparition / disparition des arcs
DUREE_COULEUR = 2000          # ms – passage du cercle au bleu nuit
DUREE_TEXTE = 1000            # ms – apparition du texte

# Identifiants de formes (mêmes que l'original)
ID_CERCLE, ID_TEXTE, ID_ARC = 10, 20, 30

# ------------------------------------------------------------- CONSTRUCTION
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def set_id(shape, new_id, name):
    shape._element.nvSpPr.cNvPr.set("id", str(new_id))
    shape.name = name


def no_line(shape):
    shape.line.fill.background()


def strip_style(shape):
    """Retire le style de thème (ombre, contour) qu'ajoute python-pptx."""
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)


def solid_scheme(shape, scheme_val, lum_mod=None):
    spPr = shape._element.spPr
    for tag in ("a:solidFill", "a:noFill", "a:gradFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    fill = etree.SubElement(spPr, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:schemeClr"), val=scheme_val)
    if lum_mod:
        etree.SubElement(clr, qn("a:lumMod"), val=str(lum_mod))
    # a:solidFill doit précéder a:ln
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        spPr.remove(fill)
        ln.addprevious(fill)


def set_theme_fonts(prs, major, minor):
    master = prs.slide_master
    for rel in master.part.rels.values():
        if rel.reltype.endswith("/theme"):
            theme = etree.fromstring(rel.target_part.blob)
            theme.find(f".//{{{NS_A}}}majorFont/{{{NS_A}}}latin").set("typeface", major)
            theme.find(f".//{{{NS_A}}}minorFont/{{{NS_A}}}latin").set("typeface", minor)
            rel.target_part._blob = etree.tostring(theme, xml_declaration=True,
                                                   encoding="UTF-8", standalone=True)


prs = Presentation()
prs.slide_width, prs.slide_height = Emu(LARGEUR_DIAPO), Emu(HAUTEUR_DIAPO)
set_theme_fonts(prs, POLICE_TITRES, POLICE_CORPS)
slide = prs.slides.add_slide(prs.slide_layouts[6])   # disposition vide
shapes = slide.shapes

# 1) Cercles (gris clair au départ)
for k in range(NB_ETAPES):
    c = shapes.add_shape(MSO_SHAPE.OVAL, Emu(CERCLE_X0 + k * PAS), Emu(CERCLE_Y),
                         Emu(CERCLE_D), Emu(CERCLE_D))
    set_id(c, ID_CERCLE + k, f"Stage {k+1} circle")
    strip_style(c)
    no_line(c)
    solid_scheme(c, "bg1", 85000)

# 2) Zones de texte (blanches, centrées)
for k in range(NB_ETAPES):
    tb = shapes.add_textbox(Emu(TEXTE_X0 + k * PAS), Emu(TEXTE_Y), Emu(TEXTE_D), Emu(TEXTE_D))
    set_id(tb, ID_TEXTE + k, f"Stage {k+1} text")
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    p1.space_after = Pt(6)
    r = p1.add_run(); r.text = TITRE_ETAPE.format(n=k + 1)
    r.font.size = Pt(20); r.font.bold = True; r.font.underline = True
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r = p2.add_run(); r.text = TEXTE_ETAPE
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

# 3) Arcs : étapes impaires en bas (rotation 180°), paires en haut
for k in range(NB_ETAPES):
    a = shapes.add_shape(MSO_SHAPE.BLOCK_ARC, Emu(ARC_X0 + k * PAS), Emu(ARC_Y),
                         Emu(ARC_D), Emu(ARC_D))
    set_id(a, ID_ARC + k, f"Stage {k+1} arc")
    strip_style(a)
    a.fill.solid(); a.fill.fore_color.rgb = RGBColor.from_string(COULEUR_ARC)
    no_line(a)
    if k % 2 == 0:
        a.rotation = 180
    av = a._element.spPr.find(qn("a:prstGeom")).find(qn("a:avLst"))
    for g in list(av):
        av.remove(g)
    for name, val in (("adj1", 10800000), ("adj2", 0), ("adj3", ARC_EPAISSEUR)):
        etree.SubElement(av, qn("a:gd"), name=name, fmla=f"val {val}")

# ------------------------------------------------------------- ANIMATIONS
_id = [2]
def nid():
    _id[0] += 1
    return _id[0]

def tgt(sp):
    return f'<p:tgtEl><p:spTgt spid="{sp}"/></p:tgtEl>'

def set_vis(sp, val, delay=0):
    return (f'<p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold"><p:stCondLst>'
            f'<p:cond delay="{delay}"/></p:stCondLst></p:cTn>{tgt(sp)}<p:attrNameLst>'
            f'<p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
            f'<p:to><p:strVal val="{val}"/></p:to></p:set>')

def wipe_in(sp, node):            # Entrée « Balayer » depuis la gauche
    head = 'presetID="22" presetClass="entr" presetSubtype="8"'
    i = nid()
    body = set_vis(sp, "visible")
    body += (f'<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr>'
             f'<p:cTn id="{nid()}" dur="{DUREE_BALAYAGE}"/>{tgt(sp)}</p:cBhvr></p:animEffect>')
    return _wrap(head, node, body, 0, i)

def wipe_out(sp, node):           # Sortie « Balayer » vers la gauche
    head = 'presetID="22" presetClass="exit" presetSubtype="8"'
    i = nid()
    body = (f'<p:animEffect transition="out" filter="wipe(left)"><p:cBhvr>'
            f'<p:cTn id="{nid()}" dur="{DUREE_BALAYAGE}"/>{tgt(sp)}</p:cBhvr></p:animEffect>')
    body += set_vis(sp, "hidden", DUREE_BALAYAGE - 1)
    return _wrap(head, node, body, 1, i)

def fill_color(sp, node, color):  # Accentuation « Couleur de remplissage »
    head = 'presetID="1" presetClass="emph" presetSubtype="2"'
    i = nid()
    def bhvr(attr):
        return (f'<p:cBhvr><p:cTn id="{nid()}" dur="{DUREE_COULEUR}" fill="hold"/>{tgt(sp)}'
                f'<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr>')
    body = (f'<p:animClr clrSpc="rgb" dir="cw">{bhvr("fillcolor")}'
            f'<p:to><a:srgbClr xmlns:a="{NS_A}" val="{color}"/></p:to></p:animClr>'
            f'<p:set>{bhvr("fill.type")}<p:to><p:strVal val="solid"/></p:to></p:set>'
            f'<p:set>{bhvr("fill.on")}<p:to><p:strVal val="true"/></p:to></p:set>')
    return _wrap(head, node, body, None, i)

def text_in(sp, node, from_top):
    # « Flottant entrant » : vers le bas (47) ou vers le haut (42), avec fondu
    preset = 47 if from_top else 42
    head = f'presetID="{preset}" presetClass="entr" presetSubtype="0"'
    i = nid()
    y0 = "#ppt_y-.1" if from_top else "#ppt_y+.1"
    def anim(attr, v0, v1):
        return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr>'
                f'<p:cTn id="{nid()}" dur="{DUREE_TEXTE}" fill="hold"/>{tgt(sp)}'
                f'<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr>'
                f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{v0}"/></p:val></p:tav>'
                f'<p:tav tm="100000"><p:val><p:strVal val="{v1}"/></p:val></p:tav></p:tavLst></p:anim>')
    body = set_vis(sp, "visible")
    body += (f'<p:animEffect transition="in" filter="fade"><p:cBhvr>'
             f'<p:cTn id="{nid()}" dur="{DUREE_TEXTE}"/>{tgt(sp)}</p:cBhvr></p:animEffect>')
    body += anim("ppt_x", "#ppt_x", "#ppt_x") + anim("ppt_y", y0, "#ppt_y")
    return _wrap(head, node, body, 0, i)

def _wrap(head, node, body, grp, i):
    g = f' grpId="{grp}"' if grp is not None else ""
    return (f'<p:par><p:cTn id="{i}" {head} fill="hold"{g} nodeType="{node}">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{body}'
            f'</p:childTnLst></p:cTn></p:par>')

def click(build_effects):
    outer, inner = nid(), nid()
    effects = build_effects()
    return (f'<p:par><p:cTn id="{outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
            f'</p:stCondLst><p:childTnLst><p:par><p:cTn id="{inner}" fill="hold"><p:stCondLst>'
            f'<p:cond delay="0"/></p:stCondLst><p:childTnLst>{effects}</p:childTnLst></p:cTn>'
            f'</p:par></p:childTnLst></p:cTn></p:par>')

clicks = []
for k in range(NB_ETAPES):
    def build(k=k):
        out = ""
        if k == 0:
            out += wipe_in(ID_ARC, "clickEffect")
        else:
            out += wipe_out(ID_ARC + k - 1, "clickEffect")
            out += wipe_in(ID_ARC + k, "withEffect")
        out += fill_color(ID_CERCLE + k, "withEffect", COULEUR_CERCLE_ACTIF)
        out += text_in(ID_TEXTE + k, "withEffect", from_top=(k % 2 == 0))
        return out
    clicks.append(click(build))

bld = '<p:bldP spid="%d" grpId="0" animBg="1"/>' % ID_TEXTE
bld += "".join('<p:bldP spid="%d" grpId="0"/>' % (ID_TEXTE + k) for k in range(1, NB_ETAPES))
for k in range(NB_ETAPES):
    bld += '<p:bldP spid="%d" grpId="0" animBg="1"/>' % (ID_ARC + k)
    if k < NB_ETAPES - 1:
        bld += '<p:bldP spid="%d" grpId="1" animBg="1"/>' % (ID_ARC + k)

timing = (f'<p:timing xmlns:p="{NS_P}"><p:tnLst><p:par>'
          f'<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
          f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
          f'<p:childTnLst>{"".join(clicks)}</p:childTnLst></p:cTn>'
          f'<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
          f'<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
          f'</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>{bld}</p:bldLst></p:timing>')
slide._element.append(etree.fromstring(timing))

prs.save(SORTIE)
print(f"Créé : {SORTIE}")
