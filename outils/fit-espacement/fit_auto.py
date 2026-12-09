"""Réduit la taille du texte qui déborde, dans n'importe quel .pptx. Windows + PowerPoint seulement.

  python fit_auto.py mon_deck.pptx --plan       rapport seulement, rien n'est modifié
  python fit_auto.py mon_deck.pptx              écrit mon_deck_fit.pptx (l'original n'est jamais touché)
  python fit_auto.py mon_deck.pptx 2,3,4        seulement les diapos 2, 3 et 4
  python fit_auto.py mon_deck.pptx --min 14     ne jamais descendre sous 14 pt (12 par défaut)

La mesure est faite par PowerPoint lui-même (TextRange.BoundHeight), comme dans fit.py.
"""
import argparse, os, shutil, subprocess, sys
import win32com.client

TOL = 1.0   # pt de marge avant de dire « déborde »


def pt(x):
    return f"{x:g}".replace(".", ",")


def text_shapes(shapes):
    """Toutes les formes avec du texte, y compris dans les groupes. Tableaux et SmartArt ignorés."""
    for i in range(1, shapes.Count + 1):
        sh = shapes.Item(i)
        if sh.Type == 6:                                   # groupe
            yield from text_shapes(sh.GroupItems)
        elif sh.HasTextFrame and sh.TextFrame2.HasText:
            yield sh


def overflows(sh, slide_h):
    tf = sh.TextFrame
    tr = tf.TextRange
    need = tr.BoundHeight + tf.MarginTop + tf.MarginBottom
    out_of_shape = sh.TextFrame2.AutoSize != 1 and need > sh.Height + TOL   # 1 = la forme s'agrandit toute seule
    out_of_slide = tr.BoundTop < -TOL or tr.BoundTop + tr.BoundHeight > slide_h + TOL
    return out_of_shape or out_of_slide


def fit_shape(sh, slide_h, min_pt):
    """Renvoie None si rien à faire, (avant, après) si corrigé, (avant, None) si ça ne tient pas au minimum."""
    autosize = sh.TextFrame2.AutoSize
    if autosize == 2:              # « ajuster le texte » : COM lit la taille réduite, on lit la vraie
        sh.TextFrame2.AutoSize = 0
    if not overflows(sh, slide_h):
        sh.TextFrame2.AutoSize = autosize
        return None
    tr = sh.TextFrame.TextRange
    # positions figées : deux runs devenus de même taille peuvent fusionner en route
    runs = [(r.Start, r.Length, r.Font.Size) for r in (tr.Runs(i) for i in range(1, tr.Runs().Count + 1))]
    main = max(runs, key=lambda r: r[1])[2]   # taille du texte principal (le run le plus long)

    def resize(size_of):
        for start, length, o in runs:
            tr.Characters(start, length).Font.Size = size_of(o)

    def set_size(target):          # tout est réduit dans la même proportion ; ce qui est déjà sous le minimum ne bouge pas
        k = target / main
        resize(lambda o: o if o < min_pt else max(min_pt, round(o * k * 2) / 2))

    cands = [min_pt + 0.5 * i for i in range(int((main - min_pt) / 0.5))]   # min .. main-0,5, croissant
    if cands:
        set_size(cands[0])
    if not cands or overflows(sh, slide_h):   # même au minimum : on remet tout et on signale
        resize(lambda o: o)
        sh.TextFrame2.AutoSize = autosize
        return main, None
    lo, hi = 0, len(cands) - 1     # plus grande taille qui tient (recherche par dichotomie)
    while lo < hi:
        mid = (lo + hi + 1) // 2
        set_size(cands[mid])
        if overflows(sh, slide_h): hi = mid - 1
        else: lo = mid
    set_size(cands[lo])
    return main, cands[lo]


def main():
    ap = argparse.ArgumentParser(description="Réduit la taille du texte qui déborde dans un .pptx.")
    ap.add_argument("deck", help="le fichier .pptx")
    ap.add_argument("diapos", nargs="?", help="ex. 2,3,4 (toutes par défaut)")
    ap.add_argument("--min", type=float, default=12.0, help="taille minimale en pt (12 par défaut)")
    ap.add_argument("--plan", action="store_true", help="rapport seulement, aucun fichier écrit")
    a = ap.parse_args()

    src = os.path.abspath(a.deck)
    if not os.path.isfile(src) or not src.lower().endswith(".pptx"):
        sys.exit(f"Fichier introuvable ou pas en .pptx : {src}")
    path = src
    if not a.plan:
        path = os.path.splitext(src)[0] + "_fit.pptx"
        try:
            shutil.copyfile(src, path)
        except PermissionError:
            sys.exit(f"Impossible d'écrire {path} : il est sans doute ouvert dans PowerPoint. Fermez-le et relancez.")

    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE"], capture_output=True, text=True).stdout
    was_running = "POWERPNT.EXE" in out.upper()
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.DisplayAlerts = 1          # aucune boîte de dialogue
    pres = None
    fixed = failed = seen = 0
    try:
        pres = app.Presentations.Open(path, a.plan, False, False)   # lecture seule en mode --plan, sans fenêtre
        slide_h = pres.PageSetup.SlideHeight
        nums = [int(x) for x in a.diapos.split(",")] if a.diapos else range(1, pres.Slides.Count + 1)
        for n in nums:
            for sh in text_shapes(pres.Slides.Item(n).Shapes):
                seen += 1
                r = fit_shape(sh, slide_h, a.min)
                if r is None:
                    continue
                extrait = sh.TextFrame.TextRange.Text.replace("\r", " ").strip()[:40]
                where = f"Diapo {n}, « {sh.Name} » ({extrait}...)"
                if r[1] is None:
                    failed += 1
                    print(f"{where} : ne tient pas même à {pt(a.min)} pt, à raccourcir")
                else:
                    fixed += 1
                    print(f"{where} : {pt(r[0])} -> {pt(r[1])} pt")
        if not a.plan:
            pres.Save()
    finally:
        if pres:
            pres.Close()
        if not was_running:        # on ne ferme pas un PowerPoint que vous aviez déjà ouvert
            app.Quit()
    verb = "à corriger" if a.plan else "corrigée(s)"
    print(f"\n{seen} forme(s) de texte lue(s) : {fixed} {verb}, {failed} à raccourcir à la main.")
    print("Mode --plan : aucun fichier écrit." if a.plan else f"Copie écrite : {path}")


if __name__ == "__main__":
    main()
