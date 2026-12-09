"""Deterministic, measurement-driven vertical fit (adapted to the Theme 1 Agromillora deck).
Native PowerPoint tables are handled by the NTable node: fonts scaled with the driver, rows measured
at their minimal height, free space shared as row padding.

Usage:
  python fit.py plan  2,3,4        -> best-fit driver size per slide (no save)
  python fit.py apply 2,3,4 [sizes.json]  -> apply (sizes.json may force a driver size per slide), save work.pptx

All geometry/fonts of the shapes named in a slide spec are first reset from original.pptx,
so a run is idempotent. Measurement uses PowerPoint's own layout engine (TextRange2.BoundHeight).
"""
import sys, os, json, math, subprocess
import win32com.client

W = os.path.dirname(os.path.abspath(__file__))
ORIG = os.path.join(W, "original.pptx")
WORK = os.path.join(W, "work.pptx")
IN = 72.0
SIZES = [x / 2 for x in range(24, 41)]          # 12 .. 20 pt, 0.5 steps (body sizes of this deck)
MIN_PT = 10.0                                   # no run that was >= 10 pt may go below 10 pt (source tags)
GMIN_F, GMAX_F = 0.8, 2.0                       # gap bounds in driver line heights


def line_h(s):
    return 1.2 * s / IN


# ---------------------------------------------------------------- spec node types
class Cell:
    def __init__(self, name, role="body", scale=True, keep=False):
        self.name, self.role, self.scale, self.keep = name, role, scale, keep


class Band:
    def __init__(self, cells, attach=(), bg=None, padT=0.0, padB=0.0, minh=0.0):
        self.minh = minh
        self.cells = [c if isinstance(c, Cell) else Cell(c) for c in cells]
        self.attach = list(attach)   # (name, 'top'|'line1')
        self.bg, self.padT, self.padB = bg, padT, padB


class Fixed:
    def __init__(self, names):
        self.names = list(names)


class Gap:
    def __init__(self, w=1.0, f=0.0, rules=(), at=0.5):
        self.w, self.f, self.rules, self.at = w, f, list(rules), at


class ImgRow:
    def __init__(self, units, mode="none", maxgrow=0.0):
        self.units, self.mode, self.maxgrow = [list(u) for u in units], mode, maxgrow
        self.grow = 0.0


class Box:
    def __init__(self, bg, items, padT=0.3, padB=0.3):
        self.bg, self.items, self.padT, self.padB = bg, items, padT, padB


class Cols:
    def __init__(self, stacks, justify=False, equal_box=False, attach=()):
        self.stacks, self.justify, self.equal_box, self.attach = stacks, justify, equal_box, list(attach)


class Table:
    def __init__(self, header, rows, rules, rowbg=None, mode="pad"):
        self.header, self.rows, self.rules = header, [r if isinstance(r, Band) else Band(r) for r in rows], rules
        self.rowbg = rowbg or [None] * len(rows)
        self.mode = mode


class NTable:
    """A native table shape: height = sum of minimal row heights + rows * gw * g."""
    def __init__(self, name, gw=1.0):
        self.name, self.gw = name, gw


class Stack:
    def __init__(self, name, items, top=None, bottom=None, check=True):
        self.name, self.items, self.top, self.bottom, self.check = name, items, top, bottom, check


# ---------------------------------------------------------------- engine
class Engine:
    def __init__(self, app, opres, wpres):
        self.app, self.opres, self.wpres = app, opres, wpres

    # ---- shape access
    @staticmethod
    def _item(slide, n):
        """'Name' -> first shape of that name; 'Name#k' -> k-th shape of that name (z-order), for duplicate names."""
        if "#" not in n: return slide.Shapes.Item(n)
        base, k = n.rsplit("#", 1); k = int(k)
        for i in range(1, slide.Shapes.Count + 1):
            s = slide.Shapes.Item(i)
            if s.Name == base:
                k -= 1
                if k == 0: return s
        raise KeyError(n)

    def osh(self, n):
        return self._item(self.oslide, n)

    def sh(self, n):
        return self._item(self.slide, n)

    def top(self, n): return self.sh(n).Top / IN
    def height(self, n): return self.sh(n).Height / IN
    def otop(self, n): return self.orig[n]["T"]
    def oh(self, n): return self.orig[n]["H"]

    def set_top(self, n, v): self.sh(n).Top = float(v * IN)
    def set_h(self, n, v): self.sh(n).Height = float(v * IN)

    # ---- collect names used by a spec
    def names_of(self, node, acc):
        if isinstance(node, list):
            for x in node: self.names_of(x, acc)
        elif isinstance(node, Stack): self.names_of(node.items, acc)
        elif isinstance(node, Band):
            acc.update(c.name for c in node.cells); acc.update(a[0] for a in node.attach)
            if node.bg: acc.add(node.bg)
        elif isinstance(node, Fixed): acc.update(node.names)
        elif isinstance(node, NTable): acc.add(node.name)
        elif isinstance(node, Gap): acc.update(node.rules)
        elif isinstance(node, ImgRow):
            for u in node.units: acc.update(u)
        elif isinstance(node, Box):
            acc.update(node.bg if isinstance(node.bg, list) else [node.bg]); self.names_of(node.items, acc)
        elif isinstance(node, Cols): self.names_of(node.stacks, acc); acc.update(node.attach)
        elif isinstance(node, Table):
            self.names_of(node.header, acc); self.names_of(node.rows, acc)
            acc.update(r for r in node.rules if r); acc.update(r for r in node.rowbg if r)
        return acc

    def tables_of(self, node, acc):
        if isinstance(node, list):
            for x in node: self.tables_of(x, acc)
        elif isinstance(node, Stack): self.tables_of(node.items, acc)
        elif isinstance(node, NTable): acc.append(node)
        elif isinstance(node, Box): self.tables_of(node.items, acc)
        elif isinstance(node, Cols): self.tables_of(node.stacks, acc)
        return acc

    def cells_of(self, node, acc):
        if isinstance(node, list):
            for x in node: self.cells_of(x, acc)
        elif isinstance(node, Stack): self.cells_of(node.items, acc)
        elif isinstance(node, Band): acc.extend(node.cells)
        elif isinstance(node, Box): self.cells_of(node.items, acc)
        elif isinstance(node, Cols): self.cells_of(node.stacks, acc)
        elif isinstance(node, Table): self.cells_of(node.header, acc); self.cells_of(node.rows, acc)
        return acc

    # ---- reset from original
    def reset(self, names):
        self.orig = {}
        for n in names:
            o, w = self.osh(n), self.sh(n)
            rec = dict(L=o.Left / IN, T=o.Top / IN, W=o.Width / IN, H=o.Height / IN, sizes=None)
            if o.HasTable:
                ot, wt = o.Table, w.Table
                cells = {}
                for r in range(1, ot.Rows.Count + 1):
                    for c in range(1, ot.Columns.Count + 1):
                        ort = ot.Cell(r, c).Shape.TextFrame.TextRange
                        wrt = wt.Cell(r, c).Shape.TextFrame.TextRange
                        sz = [ort.Runs(i).Font.Size for i in range(1, ort.Runs().Count + 1)] if ort.Length else []
                        for i, v in enumerate(sz, 1): wrt.Runs(i).Font.Size = v
                        cells[(r, c)] = sz
                for r in range(1, ot.Rows.Count + 1): wt.Rows(r).Height = ot.Rows(r).Height
                w.Left, w.Top = o.Left, o.Top
                rec["cells"] = cells
                self.orig[n] = rec
                continue
            if o.Type == 13:
                w.LockAspectRatio = 0
                oc, wc = o.PictureFormat.Crop, w.PictureFormat.Crop
                for p in ("ShapeWidth", "ShapeHeight", "PictureWidth", "PictureHeight", "PictureOffsetX", "PictureOffsetY"):
                    setattr(wc, p, getattr(oc, p))
            w.Left, w.Top, w.Width, w.Height = o.Left, o.Top, o.Width, o.Height
            if o.HasTextFrame and o.TextFrame2.HasText:
                # normAutofit: COM reports the SHRUNK size (fontScale) while autofit is on. Turn it off
                # (in memory only, original is read-only) so we read the nominal sz, and turn it off on
                # the work shape before writing so the nominal size is what lands.
                if o.TextFrame2.AutoSize != 0: o.TextFrame2.AutoSize = 0
                if w.TextFrame2.AutoSize != 0: w.TextFrame2.AutoSize = 0
                ort, wrt = o.TextFrame.TextRange, w.TextFrame.TextRange
                sizes = [ort.Runs(i).Font.Size for i in range(1, ort.Runs().Count + 1)]
                for i, sz in enumerate(sizes, 1): wrt.Runs(i).Font.Size = sz
                rec["sizes"] = sizes
            self.orig[n] = rec

    def apply_geom(self, geom):
        for n, g in geom.items():
            s = self.sh(n)
            if "L" in g: s.Left = float(g["L"] * IN)
            if "W" in g: s.Width = float(g["W"] * IN)
            if "T" in g: s.Top = float(g["T"] * IN)
            if "H" in g: s.Height = float(g["H"] * IN)
            for k in g: self.orig[n][k] = g[k]

    # ---- text measurement
    def set_scale(self, cells, k):
        def nz(sz):
            v = round(sz * k * 2) / 2
            return max(MIN_PT, v) if sz >= MIN_PT else v
        for c in cells:
            if not c.scale: continue
            tr = self.sh(c.name).TextFrame.TextRange
            for i, sz in enumerate(self.orig[c.name]["sizes"], 1):
                tr.Runs(i).Font.Size = nz(sz)
        for t in getattr(self, "ntables", []):
            tb = self.sh(t.name).Table
            for (r, c), szs in self.orig[t.name]["cells"].items():
                tr = tb.Cell(r, c).Shape.TextFrame.TextRange
                for i, sz in enumerate(szs, 1): tr.Runs(i).Font.Size = nz(sz)
        self.k = k
        self.cache = {}

    def lines(self, n):
        return self.sh(n).TextFrame.TextRange.Lines().Count

    def cell_h(self, c):
        if c.name not in self.cache:
            s = self.sh(c.name); tf = s.TextFrame
            h = (tf.TextRange.BoundHeight + tf.MarginTop + tf.MarginBottom) / IN + 0.01
            bad = c.keep and self.lines(c.name) > self.orig_lines[c.name]
            self.cache[c.name] = (h, bad)
        return self.cache[c.name]

    def table_rows(self, t):
        key = ("table", t.name)
        if key not in self.cache:
            tb = self.sh(t.name).Table
            for r in range(1, tb.Rows.Count + 1): tb.Rows(r).Height = 7.2   # PowerPoint grows each row back to its text
            self.cache[key] = [tb.Rows(r).Height / IN for r in range(1, tb.Rows.Count + 1)]
        return self.cache[key]

    # ---- heights
    def band_h(self, b):
        hs = [self.cell_h(c) for c in b.cells]
        if any(x[1] for x in hs): self.violation = True
        return b.padT + max(max(x[0] for x in hs), b.minh) + b.padB

    def item_h(self, it, g):
        if isinstance(it, Band): return self.band_h(it)
        if isinstance(it, Fixed):
            t = min(self.otop(n) for n in it.names); b = max(self.otop(n) + self.oh(n) for n in it.names)
            return b - t
        if isinstance(it, NTable):
            rows = self.table_rows(it)
            return sum(rows) + len(rows) * it.gw * g
        if isinstance(it, ImgRow):
            return max(self.unit_h(u) for u in it.units) + it.grow
        if isinstance(it, Box): return it.padT + self.seq_h(it.items, g) + it.padB
        if isinstance(it, Cols): return max(self.seq_h(st, g) for st in it.stacks)
        raise ValueError(it)

    def unit_h(self, u):
        return self.oh(u[0])

    def seq(self, items):
        """normalise to [(item, gap_before_next)] with default gaps"""
        out = []
        for it in items:
            if isinstance(it, Gap):
                out[-1][1] = it
            else:
                if out and out[-1][1] is None: out[-1][1] = Gap()
                out.append([it, None])
        return out

    def seq_h(self, items, g):
        tot = 0.0
        for it, gp in self.seq(items):
            tot += self.item_h(it, g)
            if gp: tot += gp.w * g + gp.f
        return tot

    def weight(self, items):
        return sum(gp.w for it, gp in self.seq(items) if gp)

    # ---- table
    def table_solve(self, t, H):
        hh = self.band_h(t.header)
        cs = [max(self.cell_h(c)[0] for c in r.cells) for r in t.rows]
        for r in t.rows: self.band_h(r)
        n = len(cs)
        if t.mode == "equal":
            rowh = (H - hh) / n
            pad = min(rowh - c for c in cs)
            heights = [rowh] * n
        else:
            pad = (H - hh - sum(cs)) / n
            heights = [c + pad for c in cs]
        return hh, heights, pad

    # ---- stack solve: returns dict
    def solve_stack(self, st, s):
        top = st.top if st.top is not None else self.area_top
        bot = st.bottom if st.bottom is not None else self.area_bot
        H = bot - top
        gmin, gmax = GMIN_F * line_h(s), GMAX_F * line_h(s)
        self.violation = False
        tables = [it for it in st.items if isinstance(it, Table)]
        if tables:
            t = tables[0]
            hh, heights, pad = self.table_solve(t, H)
            ok = (pad >= gmin or not st.check) and not self.violation
            return dict(top=top, bot=bot, H=H, g=pad, ok=ok, table=(hh, heights), used=H, gmin=gmin, gmax=gmax)
        for it in st.items:
            if isinstance(it, ImgRow): it.grow = 0.0
        h0 = self.seq_h(st.items, 0.0)
        Wt = self.seq_h(st.items, 1.0) - h0          # total gap weight, nested boxes/cols included
        if Wt < 1e-6:
            g = 0.0
        else:
            lo, hi = 0.0, 6.0
            for _ in range(40):
                mid = (lo + hi) / 2
                if self.seq_h(st.items, mid) > H: hi = mid
                else: lo = mid
            g = lo if h0 <= H else -1.0
        ok = (h0 <= H) and (g >= gmin or not st.check or Wt == 0) and not self.violation
        return dict(top=top, bot=bot, H=H, g=g, ok=ok, gmin=gmin, gmax=gmax)

    def finalize_stack(self, st, s, r):
        """cap gaps, grow images, compute used height"""
        if "table" in r: return r
        g = r["g"]
        if st.check and g > r["gmax"]: g = r["gmax"]
        used = self.seq_h(st.items, g)
        left = r["H"] - used
        if left > 0.005:
            rows = [it for it in st.items if isinstance(it, ImgRow) and it.mode != "none" and it.maxgrow > 0]
            cap = sum(it.maxgrow for it in rows)
            for it in rows:
                it.grow = min(it.maxgrow, left * it.maxgrow / cap)
            used = self.seq_h(st.items, g)
            # if images capped and gaps still below gmax-uncapped, nothing else to do (blank stays, reported)
        r["g"], r["used"] = g, used
        return r

    # ---- placement
    def place_seq(self, items, y, g, metrics):
        for it, gp in self.seq(items):
            h = self.item_h(it, g)
            self.place_item(it, y, h, g, metrics)
            y += h
            if gp:
                gs = gp.w * g + gp.f
                for rn in gp.rules:
                    rh = self.oh(rn)
                    center = y + gp.at * gs          # position within the whole gap (w*g + f)
                    self.set_top(rn, center - rh / 2)
                if gp.w > 0: metrics["gaps"].append(gs)
                y += gs
        return y

    def place_item(self, it, y, h, g, metrics):
        if isinstance(it, Band):
            y0 = y + it.padT
            ref = it.cells[0].name
            otop0 = self.otop(ref)
            for c in it.cells:
                ch = self.cell_h(c)[0]
                self.set_top(c.name, y0); self.set_h(c.name, ch)
            for n, mode in it.attach:
                ah = self.oh(n)
                if mode == "center":
                    self.set_top(n, y0 + (h - it.padT - it.padB - ah) / 2)
                elif mode == "line1":
                    off = (self.otop(n) + ah / 2 - otop0) * self.k
                    self.set_top(n, y0 + off - ah / 2)
                else:
                    self.set_top(n, y0 + self.otop(n) - otop0)
            if it.bg:
                self.set_top(it.bg, y); self.set_h(it.bg, h)
        elif isinstance(it, NTable):
            tb = self.sh(it.name).Table
            for r, rh in enumerate(self.table_rows(it), 1): tb.Rows(r).Height = float((rh + it.gw * g) * IN)
            self.set_top(it.name, y)
        elif isinstance(it, Fixed):
            t = min(self.otop(n) for n in it.names)
            for n in it.names: self.set_top(n, y + self.otop(n) - t)
        elif isinstance(it, ImgRow):
            for u in it.units:
                t = self.otop(u[0])
                for n in u:
                    s = self.sh(n); off = self.otop(n) - t
                    if n == u[0] and s.Type == 13 and it.mode == "crop":   # a picture alone: grow by cropping, width kept
                        self.crop_grow(s, self.oh(n) + it.grow); self.set_top(n, y + off)
                    elif n == u[0]:
                        self.set_top(n, y + off); self.set_h(n, self.oh(n) + it.grow)
                    elif s.Type == 13 and it.mode == "crop":
                        self.crop_grow(s, self.oh(n) + it.grow); self.set_top(n, y + off)
                    elif s.Type == 13 and it.mode == "fit":
                        self.set_top(n, y + off + it.grow / 2)
                    else:
                        self.set_top(n, y + off)
        elif isinstance(it, Box):
            for b in (it.bg if isinstance(it.bg, list) else [it.bg]):
                self.set_top(b, y); self.set_h(b, h)
            self.place_seq(it.items, y + it.padT, g, {"gaps": []})
        elif isinstance(it, Cols):
            for st in it.stacks:
                if it.equal_box:
                    self.place_item(st[0], y, h, g, metrics)
                elif it.justify:
                    lo, hi = g, 6.0
                    for _ in range(40):
                        mid = (lo + hi) / 2
                        if self.seq_h(st, mid) > h: hi = mid
                        else: lo = mid
                    self.place_seq(st, y, lo, {"gaps": []})
                else:
                    self.place_seq(st, y, g, {"gaps": []})
            for n in it.attach:
                self.set_top(n, y + (h - self.oh(n)) / 2)

    def crop_grow(self, s, newh):
        s.LockAspectRatio = 0
        c = s.PictureFormat.Crop
        c.ShapeHeight = float(newh * IN)
        ph, pw = c.PictureHeight, c.PictureWidth
        need = max(1.0, (c.ShapeHeight + 2 * abs(c.PictureOffsetY)) / ph, (c.ShapeWidth + 2 * abs(c.PictureOffsetX)) / pw)
        if need > 1.0:
            c.PictureHeight = float(ph * need); c.PictureWidth = float(pw * need)

    def place_table(self, t, top, hh, heights):
        self.place_item(t.header, top, hh, 0, {"gaps": []})
        y = top + hh
        for i, r in enumerate(t.rows):
            rh = heights[i]
            rule = t.rules[i]
            ruleh = self.oh(rule) if rule else 0.0
            inner = rh - ruleh
            for c in r.cells:
                ch = self.cell_h(c)[0]
                self.set_top(c.name, y + (inner - ch) / 2); self.set_h(c.name, ch)
            if rule: self.set_top(rule, y + rh - ruleh)
            if t.rowbg[i]: self.set_top(t.rowbg[i], y); self.set_h(t.rowbg[i], inner)
            y += rh
        return y

    # ---- one slide
    def run_slide(self, num, spec, forced=None, apply=False):
        variants = spec.get("variants") or [("base", {})]
        best = None
        for label, vg in variants:
            out = self.evaluate(num, spec, vg, forced, apply=False)
            key = (out["feasible"], out["driver_pt"], -round(sum(st["bottom_blank"] for st in out["stacks"]), 2))
            if best is None or key > best[0]:
                best = (key, label, vg, out)
        _, label, vg, out = best
        if apply or len(variants) > 1:
            out = self.evaluate(num, spec, vg, forced, apply=apply)
        out["variant"] = label
        return out

    def evaluate(self, num, spec, vgeom, forced, apply):
        self.slide = self.wpres.Slides.Item(num)
        self.oslide = self.opres.Slides.Item(num)
        stacks = spec["stacks"]
        geom = dict(spec.get("geom", {})); geom.update(vgeom)
        names = self.names_of(stacks, set()) | set(spec.get("geom", {}).keys())
        for _, vg in spec.get("variants") or []: names |= set(vg.keys())
        self.reset(names)
        self.apply_geom(geom)
        cells = self.cells_of(stacks, [])
        self.ntables = self.tables_of(stacks, [])
        for c in cells: self.sh(c.name).TextFrame2.AutoSize = 0
        self.orig_lines = {c.name: self.lines(c.name) for c in cells}
        self.area_top = spec.get("top", AREA_TOP)
        self.area_bot = spec.get("bottom", area_bottom(self.slide))
        drv = spec["driver"]
        # body size of the driver (inline source tags are smaller); a table-only slide gives it as "base"
        s0 = spec["base"] if "base" in spec else max(self.orig[drv]["sizes"])
        cands = [s for s in spec.get("sizes", SIZES) if spec.get("smin", 0) <= s <= spec.get("smax", 24)]
        if forced:
            cands = [forced]

        def feasible(s):
            self.set_scale(cells, s / s0)
            res = [self.solve_stack(st, s) for st in stacks]
            return all(r["ok"] for r in res), res

        best, bres = None, None
        lo, hi = 0, len(cands) - 1
        # feasibility is monotone in s: binary search the largest feasible size
        ok0, r0 = feasible(cands[0])
        if not ok0:
            best, bres = cands[0], r0
        else:
            best, bres = cands[0], r0
            while lo < hi:
                mid = (lo + hi + 1) // 2
                ok, r = feasible(cands[mid])
                if ok: lo = mid; best, bres = cands[mid], r
                else: hi = mid - 1
        s = best
        self.set_scale(cells, s / s0)
        res = [self.solve_stack(st, s) for st in stacks]
        out = dict(slide=num, driver_pt=s, feasible=all(r["ok"] for r in res), stacks=[])
        roles = {}
        for c in cells:
            if c.scale: roles.setdefault(c.role, set()).add(round(max(self.orig[c.name]["sizes"]) * s / s0 * 2) / 2)
        out["roles"] = {k: sorted(v) for k, v in roles.items()}
        for st, r in zip(stacks, res):
            r = self.finalize_stack(st, s, r)
            m = {"gaps": []}
            if "table" in r:
                t = [it for it in st.items if isinstance(it, Table)][0]
                bottom = self.place_table(t, r["top"], *r["table"]) if apply else r["bot"]
                m["gaps"] = [r["g"]]
                content_bot = r["top"] + r["used"]
            else:
                content_bot = r["top"] + r["used"]
                if apply: self.place_seq(st.items, r["top"], r["g"], m)
            grow = [round(it.grow, 3) for it in st.items if isinstance(it, ImgRow)]
            out["stacks"].append(dict(
                name=st.name, top=round(r["top"], 3), bottom=round(r["bot"], 3),
                unit_gap=round(r["g"], 3), gmin=round(r["gmin"], 3), gmax=round(r["gmax"], 3),
                fill=round((content_bot - r["top"]) / r["H"], 3),
                bottom_blank=round(r["bot"] - content_bot, 3),
                largest_gap=round(max(m["gaps"]) if m["gaps"] else 0.0, 3),
                img_grow=grow, ok=r["ok"]))
        if apply:
            out["overflow"] = self.check_overflow(cells)
        return out

    def check_overflow(self, cells):
        bad = []
        for c in cells:
            s = self.sh(c.name); tf = s.TextFrame
            need = tf.TextRange.BoundHeight + tf.MarginTop + tf.MarginBottom
            if need > s.Height + 0.5 or s.TextFrame2.AutoSize != 0: bad.append(c.name)
        return bad


def ppt_running():
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE"], capture_output=True, text=True).stdout
    return "POWERPNT.EXE" in out.upper()


def main():
    global SPECS, AREA_TOP, area_bottom
    from specs import SPECS, AREA_TOP, area_bottom
    mode = sys.argv[1]
    slides = [int(x) for x in sys.argv[2].split(",")]
    forced = json.load(open(sys.argv[3])) if len(sys.argv) > 3 else {}
    import time, pywintypes
    BUSY = (-2147418111, -2147417846, -2147023170)   # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER, RPC_S_CALL_FAILED
    was_running = ppt_running()                      # quit PowerPoint at the end only if this run started it
    for attempt in range(8):                         # PowerPoint is shared: retry the whole (idempotent) run when busy
        app = win32com.client.Dispatch("PowerPoint.Application")
        app.DisplayAlerts = 1                        # ppAlertsNone: no dialog may block a COM call
        op = wp = None
        results = []
        try:
            op = app.Presentations.Open(ORIG, True, False, False)
            wp = app.Presentations.Open(WORK, mode != "apply", False, False)
            eng = Engine(app, op, wp)
            for n in slides:
                r = eng.run_slide(n, SPECS[n], forced.get(str(n)), apply=(mode == "apply"))
                results.append(r)
                print(json.dumps(r, ensure_ascii=False), flush=True)
            if mode == "apply":
                wp.Save()
            break
        except pywintypes.com_error as e:
            if e.hresult not in BUSY or attempt == 7: raise
            print("PowerPoint busy, retry", attempt + 1, flush=True)
            time.sleep(1.5 * (attempt + 1))
        finally:
            for p in (wp, op):                       # close only what we opened; never Quit (shared instance)
                try:
                    if p: p.Close()
                except Exception:
                    pass
            if not was_running:
                try:
                    app.Quit()
                except Exception:
                    pass
    log = os.path.join(W, f"metrics_{mode}.json")
    prev = {}
    if os.path.exists(log):
        prev = {str(r["slide"]): r for r in json.load(open(log, encoding="utf8"))}
    for r in results: prev[str(r["slide"])] = r
    json.dump([prev[k] for k in sorted(prev, key=int)], open(log, "w", encoding="utf8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    import fit
    fit.main()
