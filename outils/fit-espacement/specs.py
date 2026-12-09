# EXEMPLE : ce fichier est réglé pour UN deck précis (Theme1_Agromillora), forme par forme.
# Il ne marchera pas tel quel sur le vôtre : faites-le réécrire pour votre deck (voir README.md).
"""Per-slide layout specs (data only) for Theme1_Agromillora_Presentation.pptx (design v2, editorial: no cards, hairlines).
Shape names are the objectName values written by deck/build.js.
Roles: body (bullets, descriptions), head (column headings), note (small grey notes); native tables are
NTable nodes. Captions, credits, big numbers and diagram labels are moved but not scaled.
Vertical hairlines between columns are the "bg" of a Box (top and height follow the box); horizontal hairlines
sit in a Gap (rules=...). Hairlines not named here (top rule of a grid, SWOT vertical) stay where build.js put them.
Slides 1, 2, 6, 14, 15 have no spec: cover, plan, flow diagram and references are left as built.
Previous specs (design v1, cards with side bars): specs_v1.py."""
from fit import Cell as C, Band as B, Fixed as F, Gap as G, ImgRow as I, Box as X, Cols as K, NTable as NT, Stack as S

AREA_TOP = 1.85           # top of content on every content slide (under kicker + two-line title)
RULE_CLEAR = 0.07         # content stops this far above the hairline that sits over the « Repère source » line


def area_bottom(slide):
    for sh in slide.Shapes:
        if sh.Name == "foot_rule":
            return sh.Top / 72.0 - RULE_CLEAR
    return 6.38


def nos(n):   # caption / label: moved, never scaled
    return C(n, "caption", scale=False)


def col(head, text, rules=(), gap=0.12, padT=0.0, padB=0.0, attach=()):
    """open column: heading + text; optional vertical hairline(s) spanning the column height"""
    return X(list(rules), [B([C(head, "head")], attach=list(attach)), G(w=0, f=gap), B([C(text)])], padT=padT, padB=padB)


def box(p, head, text, padT=0.15, padB=0.18, gap=0.12):
    """outlined diagram node (slide 4): p_bg is a hairline rectangle"""
    return X([p + "_bg"], [B([C(head, "head")]), G(w=0, f=gap), B([C(text)])], padT=padT, padB=padB)


SPECS = {}

# ---------------------------------------------------------------- 3 · contexte : 3 colonnes ouvertes + photo, « Réponse » sous un filet
SPECS[3] = dict(driver="card_1_text", stacks=[
    S("main", [K([[col("card_1_head", "card_1_text", gap=0.12)],
                  [col("card_2_head", "card_2_text", ["card_2_rule"], gap=0.12)],
                  [col("card_3_head", "card_3_text", ["card_3_rule"], gap=0.12)],
                  [I([["photo_web"]]), G(w=0, f=0.08), B([nos("photo_caption")])]], equal_box=True),
               G(w=1, f=0.2, rules=["band_rule"]),
               X([], [B([C("band_head", "head")]), G(w=0, f=0.14), B([C("band_text_1"), C("band_text_2")])], padT=0.0, padB=0.0)]),
])

# ---------------------------------------------------------------- 4 · organisation : deux niveaux de nœuds filetés reliés par des flèches
SPECS[4] = dict(driver="group_text", stacks=[
    S("main", [K([[box("group", "group_head", "group_text")],
                  [box("rd", "rd_head", "rd_text")]], equal_box=True, attach=["link_rd"]),
               G(w=0, f=0.75, rules=["arrow_down", "arrow_label"]),
               K([[I([["photo_lab"]])],
                  [box("maroc", "maroc_head", "maroc_text")]], equal_box=True,
                 attach=["obt_bg", "obt_text", "arrow_obt"])]),
])

# ---------------------------------------------------------------- 5 · gammes : tableau natif, vignettes, notes [B]
SPECS[5] = dict(driver="notes", stacks=[
    S("main", [NT("table"), G(w=0, f=0.14),
               I([["thumb_1"], ["thumb_2"], ["thumb_3"]], mode="crop", maxgrow=0.5), G(w=0, f=0.14),
               B([C("notes")])], check=False),
])

# ---------------------------------------------------------------- 7 · composantes : 3 colonnes photo / filet / titre / puces
SPECS[7] = dict(driver="col_1_text", stacks=[
    S("grid", [I([["photo_1"], ["photo_2"], ["photo_3"]], mode="crop", maxgrow=0.8),
               G(w=0, f=0.26, rules=["col_1_rule", "col_2_rule", "col_3_rule"], at=0.62),
               B([C("col_1_head", "head"), C("col_2_head", "head"), C("col_3_head", "head")]),
               G(w=0, f=0.12),
               B([C("col_1_text"), C("col_2_text"), C("col_3_text")])]),
])


# ---------------------------------------------------------------- 8 · qualité : 3 verrous en colonnes ouvertes + « pourquoi », photos fixes
def _lock(i):
    p = "card_%d" % i
    return [col(p + "_head", p + "_text", [p + "_rule"] if i > 1 else [], gap=0.16)]


SPECS[8] = dict(driver="card_1_text", stacks=[
    S("left", [K([_lock(1), _lock(2), _lock(3)], equal_box=True), G(w=1, f=0.2, rules=["why_rule"]),
               X([], [B([C("why_text")])], padT=0.0, padB=0.0)]),
])

# ---------------------------------------------------------------- 9 · performance : tableau + encadré de calcul (seule surface teintée) ; mise en garde
SPECS[9] = dict(driver="calc_text", stacks=[
    S("left", [NT("table"), G(w=1),
               X(["calc_bg"], [B([C("calc_head", "head")]), G(w=0, f=0.14),
                               B([C("calc_text")], attach=[("calc_big", "top")])], padT=0.17, padB=0.2)]),
    S("right", [B([C("caveat", "note")])], top=4.76),
])


# ---------------------------------------------------------------- 10 · modèle économique : canevas ouvert 3 + 2, indicateurs
def _cell(p, rule):
    return [X([p + "_rule"] if rule else [], [B([C(p + "_head", "head")]), G(w=0, f=0.08), B([C(p + "_text")])], padT=0.14, padB=0.14)]


def _kpi(i):
    p = "kpi_%d" % i
    return [X([p + "_rule"] if i > 1 else [], [F([p + "_num"]), G(w=0, f=0.06), B([C(p + "_text")])], padT=0.16, padB=0.04)]


SPECS[10] = dict(driver="res_text", stacks=[
    S("main", [K([_cell("res", False), _cell("val", True), _cell("cli", True)], equal_box=True),
               G(w=0, f=0.0, rules=["canvas_rule_2"]),
               K([_cell("cost", False), _cell("rev", True)], equal_box=True),
               G(w=1, f=0.0, rules=["kpi_rule"], at=1.0),
               K([_kpi(1), _kpi(2), _kpi(3)], equal_box=True)]),
])

# ---------------------------------------------------------------- 11 · durabilité : tableau natif seul (photos à gauche fixes)
SPECS[11] = dict(driver=None, base=13.0, stacks=[S("table", [NT("table")])])


# ---------------------------------------------------------------- 12 · SWOT : quadrants ouverts, croix de filets
def _q(p):
    return [col(p + "_head", p + "_text", gap=0.14)]


SPECS[12] = dict(driver="forces_text", stacks=[
    S("grid", [K([_q("forces"), _q("faiblesses")], equal_box=True), G(w=1, f=0.4, rules=["swot_hrule"]),
               K([_q("opportunites"), _q("menaces")], equal_box=True)]),
])


# ---------------------------------------------------------------- 13 · verdict : échelles + encadré de calcul | perspectives numérotées
def _segs(p):
    return [("%s_seg_%d" % (p, k), "top") for k in range(1, 6)]


SPECS[13] = dict(driver="modern_text", stacks=[
    S("left", [B([C("modern_head", "head")], attach=_segs("modern")), G(w=0, f=0.1), B([C("modern_text")]),
               G(w=1, rules=["gauge_rule"]),
               B([C("durab_head", "head")], attach=_segs("durab")), G(w=0, f=0.1), B([C("durab_text")]),
               G(w=1.5),
               X(["calc_bg"], [B([C("calc_head", "head")]), G(w=0, f=0.13), B([C("calc_text")]),
                               G(w=0, f=0.13), B([C("calc_note", "note")])], padT=0.15, padB=0.2)]),
    S("right", [B([C("persp_head", "head")]), G(w=1),
                B([C("persp_1_text")], attach=[("persp_1_num", "top")]), G(w=1.4, rules=["persp_rule_1"]),
                B([C("persp_2_text")], attach=[("persp_2_num", "top")]), G(w=1.4, rules=["persp_rule_2"]),
                B([C("persp_3_text")], attach=[("persp_3_num", "top")])]),
])
