# Copyright (c) 2026 Swaidi (trading as A.T.Grep). See LICENSE.md.
"""Project management (GrepMail 2.3): off by default, links, conflicts, critical path, database."""
import datetime as dt
import os
import sqlite3
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import openpyxl
import grepmail as g
import gm_import as gi
import gm_projects as gp

TMP = tempfile.mkdtemp()
D = dt.date(2026, 12, 6)


def day(n):
    return (D + dt.timedelta(days=n)).isoformat()


def project(ref, start, end, status="Active"):
    return {"Reference": ref, "StartDate": day(start) if start is not None else "",
            "Deadline": day(end) if end is not None else "", "Status": status}


def new_db(name):
    path = os.path.join(TMP, name)
    db = g.GrepDB(path, create=True)
    return db


def test_helpers():
    assert gp.clean_status("on hold") == "On Hold" and gp.clean_status("COMPLETED") == "Completed"
    assert gp.clean_status("") == "Active" and gp.clean_status("nonsense") == "Active"
    assert gp.to_date("2026-12-06") == D and gp.to_date("x") is None and gp.to_date(dt.datetime(2026, 12, 6, 5)) == D
    links = gp.clean_links([("A", "Depends on", "B"), ("a", "Depends on", "b"), ("A", "Depends on", "A"),
                            ("A", "bogus", "B"), ("", "Depends on", "B"), ("A", "Related to", "B")])
    assert links == [("A", "Depends on", "B"), ("A", "Related to", "B")], links
    chain = [("B", "Depends on", "A"), ("C", "Depends on", "B")]
    assert gp.would_create_cycle(chain, "A", "C") and not gp.would_create_cycle(chain, "C", "A")
    assert not gp.would_create_cycle([("A", "Related to", "B")], "B", "A")      # only Depends-on counts
    print("helpers ok")


def test_conflicts_and_cpm():
    projects = [project("PRJ-001", -75, 12), project("PRJ-002", 5, 31), project("PRJ-003", 35, 95, "On Hold"),
                project("PRJ-004", -120, -40, "Completed"), project("PRJ-007", 10, 25), project("PRJ-006", -30, -3)]
    links = [("PRJ-002", "Depends on", "PRJ-001"), ("PRJ-003", "Depends on", "PRJ-002"),
             ("PRJ-003", "Depends on", "PRJ-007"), ("PRJ-007", "Part of", "PRJ-002"),
             ("PRJ-004", "Related to", "PRJ-001"), ("PRJ-002", "Depends on", "PRJ-004")]
    conf = gp.link_conflicts(projects, links)
    assert conf == [{"ref": "PRJ-002", "needs": "PRJ-001", "days": 7}], conf     # PRJ-004 is Completed
    r = gp.compute_cpm(projects, links)
    assert r["cycle"] is None
    n = r["nodes"]
    assert set(n) == {"PRJ-001", "PRJ-002", "PRJ-003", "PRJ-007"}, set(n)          # Completed / unlinked left out
    assert n["PRJ-002"]["slip"] == 7 and n["PRJ-003"]["slip"] == 3 and n["PRJ-001"]["slip"] == 0
    assert n["PRJ-001"]["crit"] and n["PRJ-002"]["crit"] and n["PRJ-003"]["crit"] and not n["PRJ-007"]["crit"]
    assert n["PRJ-007"]["float"] == 13, n["PRJ-007"]["float"]
    g0 = r["groups"][0]
    assert g0["critical"] == ["PRJ-001", "PRJ-002", "PRJ-003"], g0
    assert g0["planned_finish"] == D + dt.timedelta(days=95) and g0["slip"] == 3
    assert g0["projected_finish"] == D + dt.timedelta(days=98)
    print("conflicts and critical path ok")


def test_cpm_edge_cases():
    # a project without a start date counts as a milestone; one without a deadline is ignored
    projects = [project("A", None, 10), project("B", 0, 20), project("C", 0, None)]
    r = gp.compute_cpm(projects, [("B", "Depends on", "A"), ("C", "Depends on", "A")])
    assert set(r["nodes"]) == {"A", "B"} and r["nodes"]["A"]["dur"] == 0
    assert r["nodes"]["B"]["es"] == D.toordinal() + 10 and r["nodes"]["B"]["slip"] == 10
    # two separate chains are reported separately
    projects = [project("A", 0, 5), project("B", 5, 9), project("X", 0, 2), project("Y", 2, 30)]
    r = gp.compute_cpm(projects, [("B", "Depends on", "A"), ("Y", "Depends on", "X")])
    assert len(r["groups"]) == 2 and r["groups"][0]["critical"] == ["A", "B"]
    assert r["nodes"]["A"]["float"] == 0 and r["nodes"]["X"]["float"] == 0
    # a circle is reported instead of calculated
    r = gp.compute_cpm([project("A", 0, 5), project("B", 5, 9)],
                       [("B", "Depends on", "A"), ("A", "Depends on", "B")])
    assert r["cycle"] == ["A", "B"] and r["nodes"] == {}
    # no links, no chain
    r = gp.compute_cpm([project("A", 0, 5)], [])
    assert r["nodes"] == {} and r["groups"] == [] and r["cycle"] is None
    print("critical path edge cases ok")


def test_config_defaults():
    old = g.CONFIG_FILE
    g.CONFIG_FILE = os.path.join(TMP, "cfg_old.json")
    open(g.CONFIG_FILE, "w").write('{"poll_seconds": 45, "theme": "dark"}')       # a 2.2.0 settings file
    c = g.Config()
    assert c.pm_enabled is False and not c.pm_on("fields") and not c.pm_on("links") and not c.pm_on("cpm")
    assert c.hover_tips is True and c.show_guide is True and c.poll_seconds == 45
    c.pm_enabled = True
    assert c.pm_on("fields") and c.pm_on("links") and c.pm_on("cpm")
    c.pm_links = False
    assert c.pm_on("fields") and not c.pm_on("links") and not c.pm_on("cpm")
    c.pm_links, c.pm_fields = True, False
    assert not c.pm_on("fields") and not c.pm_on("links")
    c.pm_fields = True
    c.save()
    c2 = g.Config()
    assert c2.pm_enabled is True and c2.pm_cpm is True
    g.CONFIG_FILE = old
    print("config defaults ok")


def test_database_upgrade_is_opt_in():
    db = new_db("a.db")
    db.add_or_update_tender("PRJ-001", "D:/p1", "Tenders\\A", "2026-12-31")
    db.flush()
    cols = [r[1] for r in db.con.execute('PRAGMA table_info("References")')]
    assert cols == ["id"] + g.SCHEMA[g.SHEET_TENDERS], cols                        # no project columns yet
    assert db.list_links() == []
    db.export_view()
    wb = openpyxl.load_workbook(db.view_path)
    assert [c.value for c in wb["References"][1]] == g.SCHEMA[g.SHEET_TENDERS] and "ProjectLinks" not in wb.sheetnames
    db.enable_project_columns()
    cols = [r[1] for r in db.con.execute('PRAGMA table_info("References")')]
    assert set(gp.PROJECT_COLUMNS) <= set(cols)
    assert db.list_tenders() == [("PRJ-001", "D:/p1", "Tenders\\A", "2026-12-31")], "old data untouched"
    db.export_view()                                         # still plain until the app asks for the project view
    assert [c.value for c in openpyxl.load_workbook(db.view_path)["References"][1]] == g.SCHEMA[g.SHEET_TENDERS]
    db.project_view = True
    db.export_view()
    wb = openpyxl.load_workbook(db.view_path)
    assert [c.value for c in wb["References"][1]][-6:] == gp.PROJECT_COLUMNS and "ProjectLinks" in wb.sheetnames
    db.close()
    # a 2.2 program still opens the upgraded database (it only needs the first columns)
    assert g.inspect_database(os.path.join(TMP, "a.db")) == "valid"
    print("upgrade is opt-in ok")


def test_project_fields_and_links():
    db = new_db("b.db")
    for ref, dl in (("PRJ-001", "2026-12-31"), ("PRJ-002", "2027-02-01"), ("PRJ-003", "")):
        db.add_or_update_tender(ref, "D:/" + ref, "Tenders\\X", dl)
    db.set_project_info("prj-001", {"ProjectName": "Warehouse", "Owner": "Site", "Category": "Civil",
                                    "Status": "completed", "Notes": "done", "StartDate": "2026-01-05"})
    p = {x["Reference"]: x for x in db.list_projects()}
    assert p["PRJ-001"]["Status"] == "Completed" and p["PRJ-001"]["StartDate"] == "2026-01-05"
    assert p["PRJ-002"]["Status"] == "Active" and p["PRJ-002"]["Owner"] == ""      # defaults for the rest
    for bad, msg in (({"StartDate": "2027-03-01"}, "after the deadline"), ({"StartDate": "nope"}, "Start date")):
        try:
            db.set_project_info("PRJ-002", bad)
            assert False, "should refuse"
        except ValueError as e:
            assert msg in str(e), e
    try:
        db.set_project_info("NOPE", {})
        assert False
    except ValueError:
        pass
    # re-saving a reference keeps its project fields (the plain Add/Update never clears them)
    db.add_or_update_tender("PRJ-001", "D:/new", "Tenders\\X", "2026-12-31")
    assert {x["Reference"]: x for x in db.list_projects()}["PRJ-001"]["Owner"] == "Site"
    # links
    db.set_links("PRJ-002", [("Depends on", "prj-001"), ("Related to", "PRJ-003")])
    assert db.list_links() == [("PRJ-002", "Depends on", "PRJ-001"), ("PRJ-002", "Related to", "PRJ-003")]
    for args, msg in ((("PRJ-002", [("Depends on", "PRJ-002")]), "itself"),
                      (("PRJ-002", [("Depends on", "GONE")]), "not a reference"),
                      (("PRJ-001", [("Depends on", "PRJ-002")]), "circle"),
                      (("PRJ-002", [("Sideways", "PRJ-001")]), "Unknown link type"),
                      (("GONE", []), "not a reference")):
        try:
            db.set_links(*args)
            assert False, "should refuse %s" % (args,)
        except ValueError as e:
            assert msg in str(e), e
    assert len(db.list_links()) == 2, "a refused change leaves the links as they were"
    db.set_links("PRJ-002", [("Part of", "PRJ-003")])                       # replaces this reference's links
    assert db.list_links() == [("PRJ-002", "Part of", "PRJ-003")]
    db.set_links("PRJ-001", [("Related to", "PRJ-002")])
    db.delete_tender("PRJ-002")                                             # links to and from it go
    assert db.list_links() == [] and {x["Reference"] for x in db.list_projects()} == {"PRJ-001", "PRJ-003"}
    # monitoring only needs the plain reference list, whatever the status
    assert "PRJ-001" in db.tender_map() and "PRJ-001" in db.tender_scopes()
    db.close()
    print("project fields and links ok")


def test_import_reads_project_columns():
    p = os.path.join(TMP, "proj.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "References"
    ws.append(["Reference", "LocalPath", "MailFolder", "Deadline", "ProjectName", "Owner", "Category", "Status", "StartDate"])
    ws.append(["PRJ-1", "D:/a", "Tenders\\A", "2026-12-31", "Warehouse", "Site", "Civil", "On Hold", "2026-06-01"])
    wb.save(p)
    d = gi.read_source(p)["references"][0]
    assert d["ProjectName"] == "Warehouse" and d["Status"] == "On Hold" and d["Owner"] == "Site", d
    # a plain 2.2 file gives empty project fields
    q = os.path.join(TMP, "plain.xlsx")
    wb = openpyxl.Workbook(); wb.active.title = "Tenders"; wb.active.append(["X-1", "D:/q"]); wb.save(q)
    d = gi.read_source(q)["references"][0]
    assert d["Owner"] == "" and d["Status"] == "" and d["StartDate"] == ""
    # another GrepMail.db with project columns
    db = new_db("src.db")
    db.add_or_update_tender("PRJ-9", "D:/z", "Tenders\\Z", "2027-01-01")
    db.set_project_info("PRJ-9", {"ProjectName": "Nine", "Owner": "Me", "Status": "Active"})
    db.close()
    d = gi.read_source(os.path.join(TMP, "src.db"))["references"][0]
    assert d["ProjectName"] == "Nine" and d["Owner"] == "Me"
    print("import reads project columns ok")


def test_texts():
    for windows in (True, False):
        for pm in (True, False):
            steps = gp.quick_start_steps(windows, pm)
            assert len(steps) == 8 and all(t and x for t, x in steps)
            text = " ".join(x for _t, x in steps)
            assert ("Windows Defender" in text) == windows and ("ClamAV" in text) == (not windows)
    assert all(v for v in gp.TIPS.values())
    print("guide and tip texts ok")


if __name__ == "__main__":
    test_helpers()
    test_conflicts_and_cpm()
    test_cpm_edge_cases()
    test_config_defaults()
    test_database_upgrade_is_opt_in()
    test_project_fields_and_links()
    test_import_reads_project_columns()
    test_texts()
    print("ALL PROJECT TESTS PASSED")
