# Copyright (c) 2026 Swaidi (trading as A.T.Grep). See LICENSE.md.
"""Windows for the optional project features: hover tips, the Quick Start Guide and the
Dashboard (timeline with links and the critical path). Used by grepmail.py only."""
import datetime as dt
import tkinter as tk

import ttkbootstrap as ttk   # the same styled widgets grepmail.py uses (bootstyle=...)

import gm_platform
import gm_projects as gp

FONT = ("Segoe UI", 10)
FONT_BOLD = ("Segoe UI", 10, "bold")
FONT_SMALL = ("Segoe UI", 9)
FONT_STAT = ("Segoe UI", 20, "bold")
CRIT = {"light": "#C2570C", "dark": "#FFA65C"}


# =========================================================
# HOVER TIPS
# =========================================================
def attach_tip(widget, text, enabled, delay=500):
    """Shows `text` in a small box when the pointer rests on `widget` for `delay` ms.
    `enabled` is called each time, so the Settings switch takes effect at once."""
    state = {"job": None, "win": None}

    def hide(_e=None):
        if state["job"] is not None:
            try:
                widget.after_cancel(state["job"])
            except Exception:
                pass
            state["job"] = None
        if state["win"] is not None:
            try:
                state["win"].destroy()
            except Exception:
                pass
            state["win"] = None

    def show():
        state["job"] = None
        try:
            if not enabled() or not widget.winfo_exists():
                return
            win = tk.Toplevel(widget)
            win.wm_overrideredirect(True)
            tk.Label(win, text=text, justify="left", wraplength=320, bg="#1F2937", fg="#F2F5F8",
                     relief="solid", bd=1, padx=8, pady=5, font=FONT_SMALL).pack()
            win.update_idletasks()
            w, h = win.winfo_width(), win.winfo_height()
            x = widget.winfo_rootx()
            y = widget.winfo_rooty() + widget.winfo_height() + 6
            x = max(8, min(x, widget.winfo_screenwidth() - w - 8))
            if y + h > widget.winfo_screenheight() - 8:
                y = max(8, widget.winfo_rooty() - h - 6)
            win.wm_geometry("+%d+%d" % (x, y))
            state["win"] = win
        except Exception:
            hide()

    def enter(_e=None):
        hide()
        try:
            if enabled():
                state["job"] = widget.after(delay, show)
        except Exception:
            pass

    widget.bind("<Enter>", enter, add="+")
    widget.bind("<Leave>", hide, add="+")
    widget.bind("<ButtonPress>", hide, add="+")
    widget.bind("<Destroy>", hide, add="+")
    return widget


# =========================================================
# QUICK START GUIDE
# =========================================================
def show_quick_start(app):
    """Opens (or raises) the Quick Start Guide. It does not block the main window."""
    old = getattr(app, "_guide_win", None)
    try:
        if old is not None and old.winfo_exists():
            old.lift()
            old.focus_set()
            return old
    except Exception:
        pass
    p = app.pal
    win = tk.Toplevel(app)
    app._guide_win = win
    win.title("Quick Start Guide")
    win.transient(app)
    win.geometry("760x640")
    win.minsize(560, 420)
    footer = ttk.Frame(win, padding=(18, 10))
    footer.pack(side="bottom", fill="x")
    ttk.Separator(win).pack(side="bottom", fill="x")
    head = ttk.Frame(win, padding=(20, 16, 20, 4))
    head.pack(side="top", fill="x")
    ttk.Label(head, text="Quick Start Guide", font=("Segoe UI", 15, "bold")).pack(anchor="w")
    ttk.Label(head, text="Steps for %s. Follow them once. Everything can be changed later."
              % ("Windows" if gm_platform.IS_WINDOWS else "Linux"),
              bootstyle="secondary").pack(anchor="w", pady=(2, 0))

    wrap = ttk.Frame(win)
    wrap.pack(side="top", fill="both", expand=True)
    cv = tk.Canvas(wrap, highlightthickness=0, bg=p["bg"])
    vs = ttk.Scrollbar(wrap, orient="vertical", command=cv.yview)
    cv.configure(yscrollcommand=vs.set)
    vs.pack(side="right", fill="y")
    cv.pack(side="left", fill="both", expand=True)
    body = ttk.Frame(cv, padding=(20, 8, 20, 12))
    inner = cv.create_window((0, 0), window=body, anchor="nw")
    body.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
    cv.bind("<Configure>", lambda e: cv.itemconfigure(inner, width=e.width))

    def wheel(e):
        step = -1 if (getattr(e, "num", 0) == 4 or getattr(e, "delta", 0) > 0) else 1
        cv.yview_scroll(step * 2, "units")
    for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
        win.bind(seq, wheel)

    steps = gp.quick_start_steps(gm_platform.IS_WINDOWS, app.cfg.pm_enabled)
    for i, (title, text) in enumerate(steps, 1):
        row = ttk.Frame(body)
        row.pack(fill="x", pady=6)
        row.columnconfigure(1, weight=1)
        tk.Label(row, text=str(i), width=3, font=FONT_BOLD, bg=p["primary"], fg="#FFFFFF").grid(
            row=0, column=0, rowspan=2, sticky="n", padx=(0, 12))
        ttk.Label(row, text=title, font=FONT_BOLD).grid(row=0, column=1, sticky="w")
        ttk.Label(row, text=text, wraplength=620, justify="left", bootstyle="secondary").grid(
            row=1, column=1, sticky="w")
    ttk.Separator(body).pack(fill="x", pady=(10, 6))
    ttk.Label(body, text="What each page does", font=FONT_BOLD).pack(anchor="w", pady=(4, 6))
    pages = list(gp.QUICK_START_PAGES)
    if app.cfg.pm_on("links"):
        pages.insert(4, gp.QUICK_START_PAGES_PROJECT[0])
    grid = ttk.Frame(body)
    grid.pack(fill="x")
    grid.columnconfigure(1, weight=1)
    for r, (name, text) in enumerate(pages):
        ttk.Label(grid, text=name, font=FONT_BOLD).grid(row=r, column=0, sticky="nw", padx=(0, 16), pady=3)
        ttk.Label(grid, text=text, wraplength=520, justify="left", bootstyle="secondary").grid(
            row=r, column=1, sticky="w", pady=3)

    dont = tk.BooleanVar(value=not app.cfg.show_guide)
    win._keep_alive = (dont,)

    def changed():
        app.cfg.show_guide = not dont.get()
        app.cfg.save()
        try:
            app.set_guide.set(app.cfg.show_guide)
        except Exception:
            pass
    ttk.Checkbutton(footer, text="Don't show this again after creating a database", variable=dont,
                    command=changed).pack(side="left")
    ttk.Button(footer, text="Close", bootstyle="primary", command=win.destroy).pack(side="right")
    win.update_idletasks()
    x = app.winfo_rootx() + max(0, (app.winfo_width() - win.winfo_width()) // 2)
    y = app.winfo_rooty() + max(0, (app.winfo_height() - win.winfo_height()) // 4)
    win.geometry("+%d+%d" % (x, y))
    return win


# =========================================================
# DASHBOARD
# =========================================================
def _mix(c1, c2, t):
    """c1 blended with c2; t is the share of c1."""
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(int(x * t + y * (1 - t)) for x, y in zip(a, b))


def _next_month(d):
    return dt.date(d.year + (1 if d.month == 12 else 0), d.month % 12 + 1, 1)


class DashboardView(ttk.Frame):
    """All projects on one timeline: bars from start to deadline, links between them, the
    critical path and a table of projected dates. It only reads the database."""

    ZOOMS = (("Compact", 2.2), ("Normal", 4.0), ("Wide", 7.0))
    ROW, HEAD, LABEL_W = 40, 32, 230

    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.sel = None
        self.px = 4.0
        self.cpm = None
        self.projects, self.links, self.order = [], [], []
        self._scrolled = False
        self.cat = tk.StringVar(value="All")
        self.show_done = tk.BooleanVar(value=False)
        self.show_cpm = tk.BooleanVar(value=True)
        self.zoom = tk.StringVar(value="Normal")
        self.note_var = tk.StringVar()
        self.detail_var = tk.StringVar()
        self.cpm_var = tk.StringVar()
        self._build()

    def _theme(self):
        return getattr(self.app, "theme_name", "light")

    # ----- layout -----
    def _tip(self, widget, key):
        attach_tip(widget, gp.TIPS[key], lambda: self.app.cfg.hover_tips)

    def _build(self):
        p = self.app.pal
        self.tiles_bar = tk.Frame(self, bg=p["bg"])
        self.tiles_bar.pack(fill="x", pady=(0, 10))
        self.tiles = {}
        for key, caption in (("active", "Active"), ("hold", "On hold"), ("done", "Completed"),
                             ("crit", "On critical path"), ("overdue", "Overdue"),
                             ("conflict", "Link conflicts")):
            box = tk.Frame(self.tiles_bar, highlightthickness=1, bd=0, padx=14, pady=6)
            num = tk.Label(box, text="0", font=FONT_STAT, anchor="w")
            cap = tk.Label(box, text=caption, font=FONT_SMALL, anchor="w")
            num.pack(anchor="w")
            cap.pack(anchor="w")
            self.tiles[key] = (box, num, cap)
        bar = ttk.Frame(self)
        bar.pack(fill="x", pady=(0, 8))
        ttk.Label(bar, text="Category").pack(side="left")
        self.cat_combo = ttk.Combobox(bar, textvariable=self.cat, values=["All"], state="readonly", width=18)
        self.cat_combo.pack(side="left", padx=(6, 16))
        self.cat_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        self._tip(self.cat_combo, "filter_category")
        c = ttk.Checkbutton(bar, text="Show completed", variable=self.show_done, command=self.refresh,
                            bootstyle="round-toggle")
        c.pack(side="left", padx=(0, 16))
        self._tip(c, "show_completed")
        self.cpm_check = ttk.Checkbutton(bar, text="Highlight critical path", variable=self.show_cpm,
                                         command=self.refresh, bootstyle="round-toggle")
        self.cpm_check.pack(side="left", padx=(0, 16))
        self._tip(self.cpm_check, "dash_cpm")
        zf = ttk.Frame(bar)
        zf.pack(side="left")
        for label, _px in self.ZOOMS:
            rb = ttk.Radiobutton(zf, text=label, value=label, variable=self.zoom, command=self._zoom_changed,
                                 bootstyle="secondary-toolbutton")
            rb.pack(side="left")
            self._tip(rb, "dash_zoom")

        # chart: labels | header + chart
        self.note_label = ttk.Label(self, textvariable=self.note_var, bootstyle="secondary")
        grid = ttk.Frame(self)
        grid.pack(fill="both", expand=True)
        self._grid = grid
        grid.columnconfigure(1, weight=1)
        grid.rowconfigure(1, weight=1)
        ttk.Label(grid, text="PROJECT", font=FONT_SMALL, bootstyle="secondary").grid(
            row=0, column=0, sticky="w", padx=(10, 0))
        self.hd = tk.Canvas(grid, height=self.HEAD, highlightthickness=0, bd=0)
        self.hd.grid(row=0, column=1, sticky="ew")
        self.lb = tk.Canvas(grid, width=self.LABEL_W, highlightthickness=0, bd=0, height=150)
        self.lb.grid(row=1, column=0, sticky="ns")
        self.cv = tk.Canvas(grid, highlightthickness=0, bd=0, height=150)
        self.cv.grid(row=1, column=1, sticky="nsew")
        self.vs = ttk.Scrollbar(grid, orient="vertical", command=self._yview)
        self.vs.grid(row=1, column=2, sticky="ns")
        self.hs = ttk.Scrollbar(grid, orient="horizontal", command=self._xview)
        self.hs.grid(row=2, column=1, sticky="ew")
        self.cv.configure(yscrollcommand=self.vs.set, xscrollcommand=self.hs.set)
        for w in (self.cv, self.lb, self.hd):
            w.bind("<MouseWheel>", self._wheel)
            w.bind("<Button-4>", self._wheel)
            w.bind("<Button-5>", self._wheel)
            w.bind("<Shift-MouseWheel>", self._hwheel)

        self.nb = ttk.Notebook(self, height=150)
        self.nb.pack(fill="x", pady=(8, 0))
        sel = ttk.Frame(self.nb, padding=10)
        self.nb.add(sel, text="  Selected project  ")
        self.detail_label = ttk.Label(sel, textvariable=self.detail_var, justify="left", wraplength=900)
        self.detail_label.pack(anchor="nw", side="left", fill="x", expand=True)
        self.open_btn = ttk.Button(sel, text="Open in References", command=self._open, state="disabled",
                                   bootstyle="secondary-outline")
        self.open_btn.pack(anchor="ne", side="right")
        self.cpm_tab = ttk.Frame(self.nb, padding=8)
        self.nb.add(self.cpm_tab, text="  Critical path  ")
        ttk.Label(self.cpm_tab, textvariable=self.cpm_var, justify="left", wraplength=900).pack(anchor="w")
        cols = ("Project", "Planned", "Projected", "Slip", "Float")
        self.cpm_tree = ttk.Treeview(self.cpm_tab, columns=cols, show="headings", height=4)
        for col, w in zip(cols, (110, 210, 210, 80, 110)):
            self.cpm_tree.heading(col, text=col, anchor="w")
            self.cpm_tree.column(col, width=w, anchor="w")
        self.cpm_tree.pack(fill="both", expand=True, pady=(6, 0))
        self.restyle()

    def restyle(self):
        p = self.app.pal
        for w in (self.hd, self.lb, self.cv):
            w.configure(bg=p["surface"])
        self.tiles_bar.configure(bg=p["bg"])
        for box, num, cap in self.tiles.values():
            box.configure(bg=p["surface"], highlightbackground=p["border"], highlightcolor=p["border"])
            num.configure(bg=p["surface"], fg=p["fg"])
            cap.configure(bg=p["surface"], fg=p["muted"])
        crit = CRIT[self._theme()]
        self.cpm_tree.tag_configure("crit", foreground=crit)
        self.cpm_tree.tag_configure("late", foreground=p["fg_bad"])
        if self.app.db:
            self._draw()

    # ----- scrolling -----
    def _yview(self, *args):
        self.cv.yview(*args)
        self.lb.yview_moveto(self.cv.yview()[0])

    def _xview(self, *args):
        self.cv.xview(*args)
        self.hd.xview_moveto(self.cv.xview()[0])

    def _wheel(self, e):
        step = -1 if (getattr(e, "num", 0) == 4 or getattr(e, "delta", 0) > 0) else 1
        self._yview("scroll", step, "units")

    def _hwheel(self, e):
        step = -1 if getattr(e, "delta", 0) > 0 else 1
        self._xview("scroll", step * 3, "units")

    def _zoom_changed(self):
        self.px = dict(self.ZOOMS).get(self.zoom.get(), 4.0)
        self._draw()

    # ----- data -----
    def refresh(self):
        app = self.app
        if not app.db:
            return
        c = app.cfg
        self.projects = app.db.list_projects()
        self.links = app.db.list_links() if c.pm_on("links") else []
        cats = sorted({p["Category"] for p in self.projects if p["Category"]}, key=str.lower)
        self.cat_combo.configure(values=["All"] + cats)
        if self.cat.get() not in ["All"] + cats:
            self.cat.set("All")
        self.cpm = None
        cpm_on = c.pm_on("cpm")
        if cpm_on:
            self.cpm_check.state(["!disabled"])
        else:
            self.cpm_check.state(["disabled"])
        if cpm_on and self.show_cpm.get():
            self.cpm = gp.compute_cpm(self.projects, self.links)
        tabs = self.nb.tabs()
        if cpm_on and str(self.cpm_tab) not in tabs:
            self.nb.add(self.cpm_tab, text="  Critical path  ")
        elif not cpm_on and str(self.cpm_tab) in tabs:
            self.nb.forget(self.cpm_tab)
        if self.sel and self.sel.upper() not in {p["Reference"].upper() for p in self.projects}:
            self.sel = None
        self._tiles()
        self._draw()
        self._detail()
        self._cpm_panel()

    def _nodes(self):
        return self.cpm["nodes"] if self.cpm and not self.cpm["cycle"] else {}

    def _tiles(self):
        today = dt.date.today()
        n = {"active": 0, "hold": 0, "done": 0, "overdue": 0}
        for p in self.projects:
            st = p["Status"]
            n["active" if st == gp.STATUS_ACTIVE else "hold" if st == gp.STATUS_HOLD else "done"] += 1
            d = gp.to_date(p["Deadline"])
            if st != gp.STATUS_DONE and d and d < today:
                n["overdue"] += 1
        n["conflict"] = len(gp.link_conflicts(self.projects, self.links))
        n["crit"] = sum(1 for v in self._nodes().values() if v["crit"])
        p = self.app.pal
        show = ["active", "hold", "done"] + (["crit"] if self._nodes() else []) + ["overdue", "conflict"]
        for key, (box, num, cap) in self.tiles.items():
            box.pack_forget()
        for key in show:
            box, num, cap = self.tiles[key]
            num.configure(text=str(n[key]))
            bad = key in ("overdue", "conflict") and n[key]
            if key == "crit" and n[key]:
                color = CRIT[self._theme()]
            else:
                color = p["danger"] if bad else p["fg"]
            num.configure(fg=color)
            box.configure(highlightbackground=color if (bad or (key == "crit" and n[key])) else p["border"])
            box.pack(side="left", padx=(0, 10))

    # ----- drawing -----
    def _visible(self):
        cat = self.cat.get()
        out = []
        for p in self.projects:
            if cat != "All" and p["Category"] != cat:
                continue
            if p["Status"] == gp.STATUS_DONE and not self.show_done.get():
                continue
            out.append(p)
        return out

    @staticmethod
    def _span(p):
        end = gp.to_date(p["Deadline"])
        start = gp.to_date(p["StartDate"]) or end
        return (start if start and end and start <= end else end), end

    def _draw(self):
        p = self.app.pal
        crit_color = CRIT[self._theme()]
        for w in (self.cv, self.lb, self.hd):
            w.delete("all")
        today = dt.date.today()
        t0 = today.toordinal()
        vis = self._visible()
        dated = [x for x in vis if gp.to_date(x["Deadline"])]
        undated = len(vis) - len(dated)
        self.note_var.set(("%d project(s) have no deadline and are not drawn." % undated) if undated else "")
        if undated:
            self.note_label.pack(fill="x", before=self._grid)
        else:
            self.note_label.pack_forget()
        by_ref = {x["Reference"].upper(): x for x in dated}
        parent_of = {}
        for ref, kind, to in self.links:
            if kind == gp.LINK_PART and ref.upper() in by_ref and to.upper() in by_ref:
                parent_of[ref.upper()] = to.upper()
        key = lambda x: (self._span(x)[0], x["Reference"].upper())
        order = []
        for t in sorted([x for x in dated if x["Reference"].upper() not in parent_of], key=key):
            order.append((t, 0))
            for c in sorted([x for x in dated if parent_of.get(x["Reference"].upper()) == t["Reference"].upper()],
                            key=key):
                order.append((c, 1))
        placed = {o[0]["Reference"].upper() for o in order}
        for x in sorted(dated, key=key):
            if x["Reference"].upper() not in placed:
                order.append((x, 1))
        self.order = order
        if not order:
            self.cv.create_text(20, 24, anchor="w", text="No projects to show with these filters.", fill=p["muted"],
                                font=FONT)
            self.cv.configure(scrollregion=(0, 0, 400, 60))
            self.lb.configure(scrollregion=(0, 0, self.LABEL_W, 60))
            self.hd.configure(scrollregion=(0, 0, 400, self.HEAD))
            return
        offs = [0] + [(d - today).days for x, _ in order for d in self._span(x)]
        first = dt.date.fromordinal(t0 + min(offs)).replace(day=1)
        end = _next_month(dt.date.fromordinal(t0 + max(offs)))
        o0, o1 = (first - today).days, (end - today).days
        px = self.px
        width = int((o1 - o0) * px) + 70
        row, head = self.ROW, self.HEAD
        height = len(order) * row
        X = lambda o: (o - o0) * px
        cy = lambda i: i * row + row / 2
        idx = {x["Reference"].upper(): i for i, (x, _) in enumerate(order)}
        nodes = self._nodes()
        conf = {(c["ref"].upper(), c["needs"].upper()) for c in gp.link_conflicts(self.projects, self.links)}
        con = None
        if self.sel:
            s = self.sel.upper()
            con = {s}
            for a, _k, b in self.links:
                if a.upper() == s:
                    con.add(b.upper())
                if b.upper() == s:
                    con.add(a.upper())

        def fade(color, ref=None, hot=True):
            if con is None or hot:
                return color
            return _mix(color, p["surface"], 0.3)

        # month bands + header
        cur, k = first, 0
        while cur < end:
            nx = _next_month(cur)
            xa, xb = X((cur - today).days), X((nx - today).days)
            self.cv.create_rectangle(xa, 0, xb, height, fill=p["alt"] if k % 2 else p["surface"], outline="")
            self.hd.create_rectangle(xa, 0, xb, head, fill=p["alt"] if k % 2 else p["surface"], outline="")
            self.hd.create_text(xa + 6, head - 12, anchor="w", text=cur.strftime("%b %Y"), fill=p["muted"],
                                font=FONT_BOLD)
            cur, k = nx, k + 1
        for i in range(len(order) + 1):
            self.cv.create_line(0, i * row, width, i * row, fill=p["border"])
            self.lb.create_line(0, i * row, self.LABEL_W, i * row, fill=p["border"])
        xt = X(0)
        self.cv.create_line(xt, 0, xt, height, fill=p["danger"], width=2)
        self.hd.create_line(xt, 0, xt, head, fill=p["danger"], width=2)
        self.hd.create_text(xt + 4, 8, anchor="w", text="Today", fill=p["danger"], font=FONT_SMALL)

        # links under the bars
        for ref, kind, to in self.links:
            a, b = by_ref.get(ref.upper()), by_ref.get(to.upper())
            if kind == gp.LINK_PART or a is None or b is None:
                continue
            hot = bool(self.sel) and self.sel.upper() in (ref.upper(), to.upper())
            sa, ea = self._span(a)
            sb, eb = self._span(b)
            na, nb_ = nodes.get(ref.upper()), nodes.get(to.upper())
            bad = (ref.upper(), to.upper()) in conf
            cr = bool(kind == gp.LINK_DEP and na and nb_ and na["crit"] and nb_["crit"]
                      and nb_["ef"] == na["es"])
            if kind == gp.LINK_DEP:
                pred, succ = b, a
            else:
                pred, succ = (b, a) if sa >= sb else (a, b)
            lo, hi = max(sa, sb), min(ea, eb)
            if kind == gp.LINK_REL and lo <= hi:
                xr = X((lo.toordinal() + hi.toordinal()) / 2 - t0)
                pts = [xr, cy(idx[ref.upper()]), xr, cy(idx[to.upper()])]
            else:
                x1, x2 = X((self._span(pred)[1] - today).days), X((self._span(succ)[0] - today).days)
                y1, y2 = cy(idx[pred["Reference"].upper()]), cy(idx[succ["Reference"].upper()])
                pts = [x1, y1, x1 + 10, y1, x1 + 10, y2, x2, y2]
            if kind == gp.LINK_REL:
                color, dash, wd = p["success"], (2, 3), 2
            elif cr:
                color, dash, wd = crit_color, (6, 3) if bad else (), 3
            elif bad:
                color, dash, wd = p["danger"], (6, 3), 2
            else:
                color, dash, wd = p["muted"], (), 2
            if hot:
                wd += 1
            opts = {"fill": fade(color, hot=hot), "width": wd}
            if dash:
                opts["dash"] = dash
            if kind == gp.LINK_DEP:
                opts.update(arrow=tk.LAST, arrowshape=(9, 11, 4))
            self.cv.create_line(*pts, **opts)

        # bars and labels
        for i, (x, ind) in enumerate(order):
            ref = x["Reference"]
            st = x["Status"]
            start, endd = self._span(x)
            xs, xe = X((start - today).days), X((endd - today).days)
            w = max(8.0, xe - xs)
            y = i * row + 9
            n = nodes.get(ref.upper())
            hot = con is None or ref.upper() in con
            overdue = st != gp.STATUS_DONE and endd < today
            if st == gp.STATUS_ACTIVE:
                fill, outline, txt, dash = p["primary"], "", "#FFFFFF", ()
            elif st == gp.STATUS_HOLD:
                fill, outline, txt, dash = p["tint_warn"], p["fg_warn"], p["fg_warn"], (4, 3)
            else:
                fill, outline, txt, dash = p["tint_past"], p["fg_past"], p["fg_past"], ()
            wd = 1 if outline else 0
            if overdue:
                outline, wd, dash = p["danger"], 3, ()
            if n and n["crit"]:
                outline, wd, dash = crit_color, 3, ()
            if self.sel and ref.upper() == self.sel.upper():
                outline, wd, dash = p["fg"], 3, ()
            tag = "p:" + ref
            fill, outline = fade(fill, hot=hot), (fade(outline, hot=hot) if outline else "")
            opts = {"fill": fill, "outline": outline, "width": wd, "tags": (tag,)}
            if dash and outline:
                opts["dash"] = dash
            if gp.to_date(x["StartDate"]):
                self.cv.create_rectangle(xs, y, xs + w, y + 22, **opts)
                if w >= 70:
                    self.cv.create_text(xs + 8, y + 11, anchor="w", text=ref, fill=fade(txt, hot=hot),
                                        font=FONT_BOLD, tags=(tag,))
                else:
                    self.cv.create_text(xs + w + 6, y + 11, anchor="w", text=ref, fill=fade(p["fg"], hot=hot),
                                        font=FONT_BOLD, tags=(tag,))
            else:   # no start date: a diamond on the deadline
                self.cv.create_polygon(xe - 11, y + 11, xe, y, xe + 11, y + 11, xe, y + 22, **opts)
                self.cv.create_text(xe + 16, y + 11, anchor="w", text=ref, fill=fade(p["fg"], hot=hot),
                                    font=FONT_BOLD, tags=(tag,))
            if n and (n["es"] != n["start"] or n["ef"] != n["end"]):
                self.cv.create_rectangle(X(n["es"] - t0), y + 24, X(n["es"] - t0) + max(4, n["ef"] - n["es"]) * px,
                                         y + 28, fill=fade(crit_color, hot=hot), outline="", tags=(tag,))
            self.cv.tag_bind(tag, "<Button-1>", lambda e, r=ref: self._pick(r))
            # label column
            ltag = "l:" + ref
            top = i * row
            if self.sel and ref.upper() == self.sel.upper():
                self.lb.create_rectangle(0, top, self.LABEL_W, top + row, fill=p["nav_active"], outline="",
                                         tags=(ltag,))
            else:
                self.lb.create_rectangle(0, top, self.LABEL_W, top + row, fill=p["surface"], outline="",
                                         tags=(ltag,))
            self.lb.create_line(0, top + row, self.LABEL_W, top + row, fill=p["border"])
            x0 = 10 + ind * 14
            t1 = self.lb.create_text(x0, top + 12, anchor="w", text=("└ " if ind else "") + ref,
                                     fill=p["fg"], font=FONT_BOLD, tags=(ltag,))
            bb = self.lb.bbox(t1)
            extra = st
            if n:
                extra += "  " + ("Critical" if n["crit"] else "Float %d d" % n["float"])
            self.lb.create_text(bb[2] + 8, top + 12, anchor="w", text=extra,
                                fill=crit_color if (n and n["crit"]) else p["muted"], font=FONT_SMALL,
                                tags=(ltag,))
            name = x["ProjectName"]
            if len(name) > 30:
                name = name[:29] + "…"
            self.lb.create_text(x0, top + 28, anchor="w", text=name, fill=p["muted"], font=FONT_SMALL,
                                tags=(ltag,))
            self.lb.tag_bind(ltag, "<Button-1>", lambda e, r=ref: self._pick(r))
        self.cv.configure(scrollregion=(0, 0, width, height))
        self.lb.configure(scrollregion=(0, 0, self.LABEL_W, height))
        self.hd.configure(scrollregion=(0, 0, width, head))
        self._width, self._xtoday = width, xt
        if not self._scrolled:
            self._scrolled = True
            self.after(60, self._scroll_today)

    def _scroll_today(self):
        try:
            w = max(1, self.cv.winfo_width())
            self._xview("moveto", max(0.0, (self._xtoday - w / 3) / self._width))
        except Exception:
            pass

    # ----- selection and panels -----
    def _pick(self, ref):
        self.sel = None if (self.sel and self.sel.upper() == ref.upper()) else ref
        self._draw()
        self._detail()

    def _open(self):
        if self.sel:
            self.app._open_project(self.sel)

    def _detail(self):
        info = {x["Reference"].upper(): x for x in self.projects}
        x = info.get(self.sel.upper()) if self.sel else None
        if not x:
            self.detail_var.set("Click a bar or a name in the timeline to see its dates and links. "
                                "Unrelated projects fade out.")
            self.open_btn.configure(state="disabled")
            return
        self.open_btn.configure(state="normal")
        today = dt.date.today()
        start, end = gp.to_date(x["StartDate"]), gp.to_date(x["Deadline"])
        lines = ["%s%s   [%s]" % (x["Reference"], (" - " + x["ProjectName"]) if x["ProjectName"] else "", x["Status"])]
        bits = ["Start %s" % (start or "-"), "Deadline %s" % (end or "-")]
        if start and end:
            bits.append("Duration %d days" % (end - start).days)
        if end:
            left = (end - today).days
            bits.append("%d days left" % left if left >= 0 else "%d days overdue" % -left)
        lines.append("    ".join(bits))
        lines.append("Owner: %s    Category: %s" % (x["Owner"] or "-", x["Category"] or "-"))
        conf = {(c["ref"].upper(), c["needs"].upper()): c for c in gp.link_conflicts(self.projects, self.links)}
        for ref, kind, to in self.links:
            if ref.upper() == self.sel.upper():
                t = info.get(to.upper())
                line = "%s %s%s" % (kind, to, (" (%s)" % t["ProjectName"]) if t and t["ProjectName"] else "")
                c = conf.get((ref.upper(), to.upper()))
                if c:
                    line += "  - Conflict: starts %d days before %s finishes." % (c["days"], c["needs"])
                lines.append(line)
            elif to.upper() == self.sel.upper():
                o = info.get(ref.upper())
                lines.append("%s %s%s" % (gp.LINK_REVERSE[kind], ref,
                                          (" (%s)" % o["ProjectName"]) if o and o["ProjectName"] else ""))
        if x["Notes"]:
            lines.append("Notes: " + x["Notes"])
        self.detail_var.set("\n".join(lines))

    def _cpm_panel(self):
        self.cpm_tree.delete(*self.cpm_tree.get_children())
        if not self.app.cfg.pm_on("cpm"):
            return
        if not self.show_cpm.get():
            self.cpm_var.set("Turn on Highlight critical path to calculate it.")
            return
        c = self.cpm
        if c is None:
            return
        if c["cycle"]:
            self.cpm_var.set("Circular links found (%s). Remove one of the Depends on links to calculate the path."
                             % ", ".join(c["cycle"]))
            return
        if not c["nodes"]:
            self.cpm_var.set('No "Depends on" links between projects that are not Completed, so there is no chain '
                             "to calculate.")
            return
        lines = []
        for g in c["groups"]:
            line = "%s.  Planned finish %s, projected finish %s. " % (
                "  →  ".join(g["critical"]), g["planned_finish"], g["projected_finish"])
            line += ("Late by %d day(s)." % g["slip"]) if g["slip"] > 0 else "On plan."
            lines.append(line)
        lines.append("A project cannot start before its own start date or before the projects it depends on have "
                     "finished. Completed projects are ignored.")
        self.cpm_var.set("\n".join(lines))
        for n in sorted(c["nodes"].values(), key=lambda v: (v["es"], v["ref"])):
            tags = ("crit",) if n["crit"] else ()
            self.cpm_tree.insert("", "end", tags=tags, values=(
                n["ref"], "%s to %s" % (n["planned_start"], n["planned_end"]),
                "%s to %s" % (n["proj_start"], n["proj_end"]),
                ("+%d d" % n["slip"]) if n["slip"] > 0 else "None",
                "0 (critical)" if n["crit"] else "%d d" % n["float"]))
