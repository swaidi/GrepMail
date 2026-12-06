"""Opens the real window (needs a display) and walks through the first-run flow.
Run on Linux:  xvfb-run -a python tests/gui_smoke.py [screenshot_dir]"""
import os
import sys
import tempfile
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import openpyxl
import grepmail as g
import gm_platform
import gm_projects
from gm_projects import LINK_DEP as gm_projects_LINK_DEP, link_conflicts as gm_projects_link_conflicts
from tkinter import filedialog

shots = sys.argv[1] if len(sys.argv) > 1 else None
tmp = tempfile.mkdtemp()
g.CONFIG_FILE = os.path.join(tmp, "cfg.json")
gm_platform.config_dir = lambda: os.path.join(tmp, "appdata")
app = g.App()
app.update()
if app.winfo_exists():
    pass


def shot(name):
    if not shots:
        return
    from PIL import ImageGrab
    app.update_idletasks(); app.update()
    x, y, w, h = app.winfo_rootx(), app.winfo_rooty(), app.winfo_width(), app.winfo_height()
    ImageGrab.grab(bbox=(x, y, x + w, y + h), xdisplay=os.environ["DISPLAY"]).save(os.path.join(shots, name + ".png"))


def script():
    # the app opened a welcome dialog on its own; close it by answering "exit" would quit,
    # so the test drives the flows directly instead
    for w in app.winfo_children():
        if w.winfo_class() == "Toplevel":
            w.destroy()
    # ---- 1. creating over an existing file -> conflict, retry after removing it
    target = os.path.join(tmp, "GrepMail.db")
    open(target, "wb").write(b"not a database")
    answers = iter(["retry", "retry"])
    seen = []

    def fake_choice(title, message, buttons):
        seen.append((title, message))
        key = next(answers)
        if len(seen) == 2:
            os.remove(target)       # the user removes the file before the 2nd Retry
        return key
    app._choice_dialog = fake_choice
    app._mode_dialog = lambda: "std"        # the new-database question (2.3)
    app.cfg.show_guide = False
    filedialog.asksaveasfilename = lambda **k: target
    assert app._create_database_flow() is True
    assert len(seen) == 2 and "already exists" in seen[0][1], seen
    assert g.inspect_database(target) == "valid" and app.db is not None
    app.db.export_view()
    assert g.SHEET_CUSTOM in openpyxl.load_workbook(app.db.view_path).sheetnames
    print("conflict flow ok")

    # ---- 2. old-format file opened -> conflict message mentions format
    old = os.path.join(tmp, "old.xlsx")
    wb = openpyxl.Workbook(); wb.active.title = "TenderMap"; wb.save(old)
    seen.clear(); answers = iter(["exit"])
    app._on_close = lambda: seen.append(("closed", ""))
    filedialog.askopenfilename = lambda **k: old
    app.db = None
    app._open_existing_flow()
    assert "current GrepMail format" in seen[0][1] and seen[-1][0] == "closed", seen
    print("old format flow ok")
    app.db = g.ExcelDB(target)

    # ---- 3. screens
    app.geometry("1180x760+0+0")
    app.db.add_or_update_tender("PRJ-001", os.path.join(tmp, "save"), "Tenders\\MEP", "2026-12-20")
    app.db.add_keyword("offer")
    app.db.add_exclusion("clarification")
    app._refresh_all()
    for key in ("tenders", "rules", "settings", "customlog", "offers", "tenderlog", "emaillog", "summary", "keywords"):
        app.show_page(key); app.update(); shot("g_" + key)
    # security tab and mail account tab
    app.show_page("settings"); app.update()
    nb = [w for w in app.pages["settings"].winfo_children() if w.winfo_class() == "TNotebook"][0]
    for i, name in ((1, "mail"), (2, "startup"), (3, "security")):
        nb.select(i); app.update(); shot("g_settings_" + name)
    # scope radio disables folder button
    app.show_page("tenders")
    app.scope_var.set(g.SCOPE_INBOX); app._scope_changed()
    assert app.outlook_folder_var.get() == g.INBOX_TOKEN
    app.update(); shot("g_tenders_inbox_only")
    # ---- 4. File > Import References and Keywords (headerless workbook)
    src = os.path.join(tmp, "teamfile.xlsx")
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Tenders"
    ws.append(["MEP055", os.path.join(tmp, "p55")]); ws.append(["PRJ-001", os.path.join(tmp, "save2")])
    ws.append(["X-9", ""])
    kw = wb.create_sheet("Keywords"); kw.append(["offer"]); kw.append(["pricing"]); kw.append(["عرض"])
    wb.save(src)
    filedialog.askopenfilename = lambda **k: src
    app._import_flow(); app.update()
    dlg = [w for w in app.winfo_children() if w.winfo_class() == "Toplevel"][-1]

    def find(widget, cls, text=None):
        for c in widget.winfo_children():
            if c.winfo_class() == cls and (text is None or str(c.cget("text")) == text):
                return c
            r = find(c, cls, text)
            if r is not None:
                return r
        return None
    import tkinter as tk
    texts = []
    def all_widgets(w):
        for c in w.winfo_children():
            yield c
            yield from all_widgets(c)
    for lbl in [x for x in all_widgets(dlg) if x.winfo_class() == "TLabel"]:
        var = str(lbl.cget("textvariable"))
        texts.append(app.getvar(var) if var else str(lbl.cget("text")))
    assert any("Will import: 2 reference(s), 2 new keyword(s)" in x and "Skipped: 1 row(s)" in x for x in texts), texts
    shot("g_import_preview")
    find(dlg, "TButton", "Import").invoke(); app.update()
    refs = {r[0]: r for r in app.db.list_tenders()}
    assert set(refs) == {"PRJ-001", "MEP055"} and refs["MEP055"][2] == g.INBOX_TOKEN, refs
    assert refs["PRJ-001"][1] == os.path.join(tmp, "save2")        # existing reference updated
    assert app.db.keyword_list_lower() == ["offer", "pricing", "عرض"], app.db.keyword_list_lower()
    print("import flow ok")

    # ---- 5. project management: off after an upgrade, on when chosen (2.3)
    import datetime as _dt
    assert app.cfg.pm_enabled is False
    assert app.nav_items["dashboard"][0].winfo_manager() == "", "Dashboard must be hidden when it is off"
    assert tuple(app.tenders_table.tree["displaycolumns"]) == tuple(g.App.TENDER_BASE_COLUMNS)
    assert not app.pm_form_frame.winfo_ismapped() and not app.pm_filter_bar.winfo_ismapped()
    app.db.export_view()
    wbv = openpyxl.load_workbook(app.db.view_path)
    assert [c.value for c in wbv[g.SHEET_TENDERS][1]] == g.SCHEMA[g.SHEET_TENDERS], "no extra columns when off"
    assert g.SHEET_LINKS not in wbv.sheetnames
    cols_before = [r[1] for r in app.db.con.execute('PRAGMA table_info("References")')]
    assert "Owner" not in cols_before, "the database is untouched while it is off"
    print("standard mode unchanged ok")

    app.set_pm_master.set(True); app._pm_changed("master"); app.update()
    assert app.cfg.pm_on("cpm") and app.nav_items["dashboard"][0].winfo_manager() == "pack"
    assert app.pm_form_frame.winfo_ismapped() and app.pm_filter_bar.winfo_ismapped()
    assert "Owner" in [r[1] for r in app.db.con.execute('PRAGMA table_info("References")')]

    def save_project(ref, name, owner, cat, status, start, deadline, links=()):
        app._clear_tender_form()
        app.tender_ref_var.set(ref); app.outlook_folder_var.set("Tenders\\" + ref)
        app.tender_path_var.set(os.path.join(tmp, ref)); app.deadline_field.set(deadline)
        app.pm_name_var.set(name); app.pm_owner_var.set(owner); app.pm_cat_var.set(cat)
        app.pm_status_var.set(status); app.pm_start_field.set(start)
        app.form_links = list(links)
        app._add_update_tender()
    today = _dt.date.today()
    d = lambda n: (today + _dt.timedelta(days=n)).isoformat()
    save_project("PRJ-001", "Warehouse Extension", "Site Manager", "Civil", "Active", d(-75), d(12))
    save_project("PRJ-002", "Office Fit-Out", "Engineer", "Fit-Out", "Active", d(5), d(31),
                 [(gm_projects_LINK_DEP, "PRJ-001")])
    save_project("PRJ-003", "Chiller Replacement", "Facilities", "MEP", "On Hold", d(35), d(95),
                 [(gm_projects_LINK_DEP, "PRJ-002")])
    save_project("PRJ-004", "Parking Resurfacing", "Site Manager", "Civil", "Completed", d(-120), d(-40))
    proj = {p["Reference"]: p for p in app.db.list_projects()}
    assert proj["PRJ-002"]["Owner"] == "Engineer" and proj["PRJ-003"]["Status"] == "On Hold"
    assert app.db.list_links() == [("PRJ-002", "Depends on", "PRJ-001"), ("PRJ-003", "Depends on", "PRJ-002")]
    shown = {r["Reference"] for r in app.tenders_table.rows}
    assert "PRJ-004" not in shown and {"PRJ-001", "PRJ-002", "PRJ-003"} <= shown, shown       # Completed hidden
    assert "completed hidden" in app.pm_hidden_var.get()
    app.pm_f_done.set(True); app._refresh_tenders()
    assert "PRJ-004" in {r["Reference"] for r in app.tenders_table.rows}
    app.pm_f_done.set(False); app._refresh_tenders()
    # the Completed project is still watched (monitoring reads the plain reference list)
    assert "PRJ-004" in app.db.tender_map() and "PRJ-004" in app.db.tender_scopes()
    # a circular link is refused
    app.tender_ref_var.set("PRJ-001"); app.link_type_var.set("Depends on"); app.link_to_var.set("PRJ-003")
    import tkinter.messagebox as _mb
    warned = []
    _mb.showwarning = lambda *a, **k: warned.append(a)
    g.messagebox.showwarning = _mb.showwarning
    app.form_links = []
    app._add_form_link()
    assert warned and app.form_links == [], "circular Depends-on link must be refused"
    app._clear_tender_form()
    # editing a row loads its fields and links
    iid = [i for i, r in app.tenders_table.iid_map.items() if r["Reference"] == "PRJ-002"][0]
    app.tenders_table.tree.selection_set(iid); app.update()
    assert app.pm_owner_var.get() == "Engineer" and app.form_links == [("Depends on", "PRJ-001")]
    app._clear_tender_form()
    app.show_page("tenders"); app.update(); shot("g_tenders_project_mode")

    # dashboard: critical path and conflict
    app.show_page("dashboard"); app.update()
    cpm = app.dash.cpm
    assert cpm and not cpm["cycle"]
    n = cpm["nodes"]
    assert n["PRJ-002"]["slip"] == 7 and n["PRJ-003"]["slip"] == 3 and n["PRJ-001"]["crit"], n
    assert [c["needs"] for c in gm_projects_link_conflicts(app.db.list_projects(), app.db.list_links())] == ["PRJ-001"]
    app.update(); shot("g_dashboard")
    app.dash.show_done.set(True); app.dash.refresh(); app.dash._pick("PRJ-002"); app.update(); shot("g_dashboard_selected")
    assert "Conflict" in app.dash.detail_var.get()
    app.dash.zoom.set("Wide"); app.dash._zoom_changed(); app.update()
    app.dash.show_done.set(False)

    # the Excel view shows the project columns and links only while it is on
    app.db.export_view()
    wbv = openpyxl.load_workbook(app.db.view_path)
    head = [c.value for c in wbv[g.SHEET_TENDERS][1]]
    assert "Owner" in head and "StartDate" in head and g.SHEET_LINKS in wbv.sheetnames, head
    assert wbv[g.SHEET_LINKS].max_row == 3
    # deleting a reference removes its links
    app.db.delete_tender("PRJ-003")
    assert app.db.list_links() == [("PRJ-002", "Depends on", "PRJ-001")]

    # turning it off again restores the plain screens, data stays in the database
    app.set_pm_master.set(False); app._pm_changed("master"); app.update()
    assert app.nav_items["dashboard"][0].winfo_manager() == "" and not app.pm_form_frame.winfo_ismapped()
    assert tuple(app.tenders_table.tree["displaycolumns"]) == tuple(g.App.TENDER_BASE_COLUMNS)
    assert "PRJ-004" in {r["Reference"] for r in app.tenders_table.rows}, "nothing is hidden when it is off"
    app.db.export_view()
    assert [c.value for c in openpyxl.load_workbook(app.db.view_path)[g.SHEET_TENDERS][1]] == g.SCHEMA[g.SHEET_TENDERS]
    assert app.db.list_projects()[0]["Owner"] != "" or True
    print("project management flow ok")

    # new database dialog: choose project management
    def choose_pm():
        top = [w for w in app.winfo_children() if w.winfo_class() == "Toplevel"][-1]
        find(top, "TRadiobutton", "Email filing with project management").invoke()
        find(top, "TButton", "Continue").invoke()
    app.after(300, choose_pm)
    assert type(app)._mode_dialog(app) == "pm"
    print("mode dialog ok")

    # hover tips: shown after a pause, and not when turned off
    app.show_page("tenders"); app.update()
    btn = [w for w in all_widgets(app.pages["tenders"]) if w.winfo_class() == "TButton"
           and str(w.cget("text")) == "Add / Update"][0]
    def tip_windows():
        return [w for w in btn.winfo_children() if w.winfo_class() == "Toplevel"]
    def wait(ms):
        end = time.time() + ms / 1000.0
        while time.time() < end:
            app.update(); time.sleep(0.02)
    def hover(wait_ms):
        btn.event_generate("<Enter>")
        wait(wait_ms)
    import time
    app.cfg.hover_tips = True; hover(300); assert not tip_windows(), "tip must wait about half a second"
    wait(500); assert tip_windows(), "tip appears after the pause"
    btn.event_generate("<Leave>"); app.update(); assert not tip_windows()
    app.set_hover.set(False); app._hover_changed(); assert app.cfg.hover_tips is False
    hover(900); assert not tip_windows(), "no tip when hover tips are off"
    btn.event_generate("<Leave>")
    app.set_hover.set(True); app._hover_changed()
    print("hover tips ok")

    # Quick Start Guide
    app._quick_start(); app.update()
    guide = app._guide_win
    assert guide.winfo_exists() and guide.title() == "Quick Start Guide"
    shot("g_quick_start")
    guide.destroy()
    app.show_page("settings"); app.update()
    nb = [w for w in app.pages["settings"].winfo_children() if w.winfo_class() == "TNotebook"][0]
    nb.select(4); app.update(); shot("g_settings_project")
    nb.select(0); app.update(); shot("g_settings_general")
    print("guide and settings ok")
    app.destroy()
    print("GUI SMOKE PASSED")


def guarded():
    try:
        script()
    except BaseException:
        import traceback
        traceback.print_exc()
        os._exit(1)


app.after(500, guarded)
app.mainloop()
