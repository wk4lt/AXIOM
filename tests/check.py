"""Run via bash test.sh. Uses a disposable directory and loopback port."""

import os, sys, tempfile, subprocess, json, socket, time, http.client, io
from urllib.parse import urlencode
from openpyxl import load_workbook

tmp = tempfile.TemporaryDirectory()
os.environ["RD_DATA"] = tmp.name
import app

app.setpass("temporary-only-test")
# Seed legacy and existing target rows before the server opens this database.
with app.engine.begin() as db:
    db.exec_driver_sql("INSERT INTO projects VALUES (-99, '旧项目')")
    db.exec_driver_sql("INSERT INTO subsystems VALUES (-99, '旧子系统')")
    db.exec_driver_sql("INSERT INTO links VALUES (-99,-99)")
    legacy_rows = [(i, name, app.encode(["", "同一编号", str(i)] + [""] * 10))
                   for i, name in enumerate(["软件", "HELF领域", "底软领域"], 1)]
    db.exec_driver_sql("INSERT INTO requirements(id,p,s,d,fields) VALUES(?,-99,-99,?,?)", legacy_rows)
    db.exec_driver_sql("INSERT INTO requirements(id,p,s,d,fields) VALUES(?,-99,-99,'功能领域',?)", [
        (4, app.encode(["", "OLD-SR"] + [""] * 11 + ["SR", "", "", ""])),
        (5, app.encode(["OLD-SR", "OLD-AR"] + [""] * 11 + ["AR", "不涉及", "", ""])),
    ])
subprocess.run([sys.executable, "-c", "import app"], check=True)
with socket.socket() as s:
    s.bind(("127.0.0.1", 0))
    port = s.getsockname()[1]
proc = subprocess.Popen(
    [
        sys.executable,
        "-m",
        "uvicorn",
        "app:app",
        "--port",
        str(port),
        "--log-level",
        "warning",
    ]
)
cookie = ""


def request(url, x=None, status=200, method=None):
    global cookie
    client = http.client.HTTPConnection("127.0.0.1", port, timeout=10)
    h = {
        "X-RD": "1",
        "Cookie": cookie,
        "Content-Type": "application/octet-stream"
        if isinstance(x, bytes)
        else "application/json",
    }
    body = x if isinstance(x, bytes) or x is None else json.dumps(x)
    client.request(method or ("POST" if body else "GET"), "/api/" + url, body, h)
    r = client.getresponse()
    data = r.read()
    assert r.status == status, (url, r.status, data[:200])
    if r.getheader("set-cookie"):
        cookie = r.getheader("set-cookie").split(";")[0]
    client.close()
    return load_workbook(io.BytesIO(data)) if url == "export" else json.loads(data)


try:
    for _ in range(80):
        try:
            info = request("meta")
            break
        except OSError:
            time.sleep(0.1)
    assert not info["admin"]
    request("config", {"table": "projects", "name": "A"}, 403)
    auth = {"name": "admin", "password": "temporary-only-test"}
    request("login", auth)
    assert request("meta")["admin"]
    for t in ("projects", "subsystems"):
        for name in ("A", "B"):
            request("config", dict(table=t, name=name))
    for p in (1, 2):
        request("config", dict(table="links", id=p, ids=[1, 2]))
    request("logout", {})
    assert info["domains"] == ["功能领域", "软件领域", "运控领域", "底软领域", "TestBench", "DevBench"]
    scope = dict(p=1, d="软件领域")

    def rows(**kw):
        return request("rows?" + urlencode({**scope, **kw}))

    for domain, ids in [("软件领域", [1]), ("底软领域", [3, 2])]:
        migrated = rows(p=-99, d=domain)["rows"]
        assert [a["id"] for a in migrated] == ids
        for a in migrated:
            assert a["fields"][:13] == json.loads(legacy_rows[a["id"] - 1][2])
    old_group = rows(p=-99, d="功能领域", tree=True)["rows"][0]
    migrated_ar = old_group["children"][0]
    assert migrated_ar["fields"][17] == migrated_ar["fields"][0] == "OLD-SR"
    assert migrated_ar["rev"] == 2
    migrated_ar["fields"][17] = ""
    request("rows", migrated_ar)
    subprocess.run([sys.executable, "-c", "import app"], check=True)
    assert rows(p=-99, d="功能领域", tree=True)["groups"] == 2
    assert request("rows/5?p=-99")["fields"][17] == ""
    wb = request("export", dict(mode="template"))
    ws = wb.active
    old_expected = "子系统 父需求编号 协同上游需求 需求编号 标题 PI 优先级 预估工作量(人天) 设计责任人 特性 合入版本 测试策略 真机验证结果 需求类型 目标领域 目标子系统 目标SR编号 变更说明".split()
    expected = "子系统 父需求编号 协同上游需求 需求编号 协同下游领域 协同下游子系统 协同下游SR编号 标题 PI 优先级 预估工作量(人天) 设计责任人 特性 合入版本 测试策略 真机验证结果 需求类型 变更说明".split()
    functional = [label for label in expected if label != "协同上游需求"]
    compact = [label for label in expected if not label.startswith("协同下游")]
    layouts = {"功能领域": functional, "底软领域": compact, "TestBench": compact, "DevBench": compact}
    assert [a.value for a in ws[1]] == expected
    for domain in info["domains"]:
        columns = layouts.get(domain, expected)
        assert [info["headers"][i] for i in info["orders"][domain]] == columns
        template = request("export", dict(mode="template", d=domain)).active
        assert list(next(template.values)) == columns
        dv = template.data_validations.dataValidation
        type_col = {15:"N", 17:"P", 18:"Q"}[len(columns)]
        assert str(dv[0].sqref) == f"{type_col}2:{type_col}5001"
        if columns == compact:
            assert len(dv) == 1 and template["E1"].value == "标题"
        else:
            assert str(dv[1].sqref) == ("D2:D5001" if domain == "功能领域" else "E2:E5001")
        assert template[template.freeze_panes].column == columns.index("需求编号")+2
    print("PASS: all six domains, column order, dropdowns and freeze panes")
    legacy = request("export", dict(mode="template"))
    legacy.active.insert_cols(6)
    legacy.active["F1"] = "领域"
    old = io.BytesIO()
    legacy.save(old)
    assert "领域" in request("import?" + urlencode(scope), old.getvalue(), 400)["detail"]
    for sub in ["A", "B", "未知"]:
        ws.append(
            [
                sub,
                "",
                "001",
                "00012", "", "", "",
                "测试",
                "PI1",
                "高",
                "3.5",
                "李",
                "X",
                "V1",
                "test",
                "通过", "", "多行\n文字",
            ]
        )
    buf = io.BytesIO()
    wb.save(buf)
    for _ in range(2):
        report = request("import?" + urlencode(scope), buf.getvalue())
        assert report["count"] == 2 and len(report["errors"]) == 1
    assert rows()["total"] == 4 and rows(s=1)["total"] == 2 and rows(p=2)["total"] == 0
    for d in set(info["domains"]) - {scope["d"]}:
        assert rows(d=d)["total"] == 0
    for domain in info["domains"]:
        target = dict(p=1, d=domain)
        if domain != scope["d"]:
            content = buf.getvalue()
            if domain == "功能领域":
                assert "17 列" in request("import?" + urlencode(target), content, 400)["detail"]
                copy = load_workbook(io.BytesIO(content))
                copy.active.delete_cols(3)
                out = io.BytesIO()
                copy.save(out)
                content = out.getvalue()
            assert request("import?" + urlencode(target), content)["count"] == 2
        exported_rows = request("export", dict(**target, mode="all")).active
        assert list(next(exported_rows.values)) == (layouts.get(domain, expected))
        assert exported_rows.max_row == (5 if domain == scope["d"] else 3)
        assert all(a["d"] == domain for a in rows(d=domain)["rows"])
        if domain in ("底软领域", "TestBench", "DevBench"):
            assert exported_rows.max_column == 15 and exported_rows["C2"].value == "001"
            assert exported_rows["E2"].value == "测试" and exported_rows["O2"].value == "多行\n文字"
            new_file = request("export", dict(**target, mode="template"))
            new_file.active.append(["A", "", "上游编号", "SR-X", "独立需求"] + [""]*8 + ["SR", "变更"])
            output = io.BytesIO()
            new_file.save(output)
            assert request("import?" + urlencode(target), output.getvalue())["count"] == 1
            record = rows(d=domain, keyword="SR-X")["rows"][0]
            assert record["fields"][0:3] == ["上游编号", "SR-X", "独立需求"]
            assert record["fields"][13] == "SR" and record["fields"][5] == "变更"
    row = rows()["rows"][0]
    assert row["fields"][4:7] == ["", "多行\n文字", "高"]
    row["fields"][4] = "历史领域值"
    row["fields"][2] = "=1+2"
    request("rows", row)
    request("rows", row, 409)
    assert rows(keyword="=1")["total"] == 1 and rows(pi="PI1")["total"] == 4
    for mode, n in [("selected", 1), ("filter", 2), ("all", 4)]:
        w = request("export", dict(**scope, mode=mode, ids=[row["id"]], s=1))
        assert w.active.max_row == n + 1 and w.active["D2"].value == "00012"
        assert [cell.value for cell in w.active[1]] == expected
        assert [cell.value for cell in w.active[2]][9:] == ["高", "3.5", "李", "X", "V1", "test", "通过", None, "多行\n文字"]
        if mode == "selected":
            exported = io.BytesIO()
            w.save(exported)
            other = dict(p=2, d="运控领域")
            assert request("import?" + urlencode(other), exported.getvalue())["count"] == 1
            restored = rows(**other)["rows"][0]["fields"]
            assert restored == row["fields"][:4] + [""] + row["fields"][5:]
            assert rows()["rows"][0]["fields"][4] == "历史领域值"
            assert w.active["H2"].data_type == "s"
    url = f"rows/{row['id']}?rev=2"
    request(url, None, 403, "DELETE")
    request("login", auth)
    request("config", dict(table="links", id=1, ids=[]), 409)
    request("config", dict(table="projects", id=1, delete=True), 409)
    request("config", dict(table="subsystems", id=1, delete=True), 409)
    request(url, None, 200, "DELETE")
    assert rows()["total"] == 3
    def add(domain, sub, code, parent="", dest="", target="", number="", status=200):
        fields = ["", code, "示例"] + [""] * 10 + ["AR" if parent else "SR", dest, target, number, parent]
        return request("rows", dict(p=2, s=sub, d=domain, fields=fields), status)

    def graph():
        return {n["code"]: n for n in request("trace?p=2")}

    book = request("export", {"mode": "template", "d": "功能领域"})
    sheet = book.active
    assert "DevBench" not in sheet.data_validations.dataValidation[1].formula1
    # The previous 18-column workbook remains readable, including hidden history.
    for col, label in enumerate(old_expected, 1):
        sheet.cell(1, col, label)
    sheet.append(["A", "F1", "外部需求-8", "A1"] + [""]*9 + ["AR", "软件领域", "B", "S1", "跨系统"])
    sheet.append(["A", "", "协同-1", "F1"] + [""]*9 + ["SR"])
    sheet.append(["A", "F1", "", "A2"] + [""]*9 + ["AR", "不涉及"])
    sheet.append(["A", "F1", "", "A3"] + [""]*9 + ["AR", "DevBench", "A", "D1"])
    data = io.BytesIO()
    book.save(data)
    report = request("import?" + urlencode(dict(p=2,d="功能领域")), data.getvalue())
    assert report["count"] == 3 and len(report["errors"]) == 1
    assert report["warnings"] == ["第 2 行已导入，待关联：协同下游 SR 未找到"]
    assert sorted((n["d"], n["code"]) for n in request("trace?p=1")) == sorted(
        (d, "SR-X") for d in ("底软领域", "TestBench", "DevBench")
    )
    add("软件领域", 2, "S1")
    add("软件领域", 2, "SA1", "S1", "DevBench", "A", "D1")
    add("DevBench", 1, "D1")
    add("软件领域", 2, "SA2", "S1", "功能领域", "A", "F1", 400)
    add("功能领域", 1, "A4", "F1", "软件领域,运控领域", "B", "S1", 400)
    add("功能领域", 1, "A4", "F1", "软件领域", "B", "S1,S2", 400)
    add("功能领域", 1, "A4", "F1", "软件领域", "未知", "S1", 400)
    g = graph()
    assert all(not n["issues"] for n in g.values())
    assert g["F1"]["children"] == [g["A1"]["id"], g["A2"]["id"]]
    for start, end in [("A1","S1"), ("S1","SA1"), ("SA1","D1")]:
        assert g[start]["children"] == [g[end]["id"]]
    # Two different upstream ARs share a single target, even across subsystems.
    add("功能领域", 2, "A5", "F1", "软件领域", "B", "S1")
    source = rows(p=2, d="功能领域", tree=True)
    assert (source["total"], source["groups"]) == (4, 1)
    children = source["rows"][0]["children"]
    assert [r["fields"][1] for r in children] == ["A1", "A2", "A5"]
    assert [r["targetId"] for r in children] == [g["S1"]["id"], None, g["S1"]["id"]]
    target = rows(p=2, d="软件领域", tree=True)["rows"][0]
    assert [r["code"] for r in target["incoming"]] == ["A1", "A5"]
    assert [r["sub"] for r in target["incoming"]] == ["A", "B"]
    assert graph()["S1"]["incoming"] == [children[0]["id"], children[2]["id"]]
    assert target["children"][0]["fields"][1] == "SA1"
    filtered = rows(p=2, d="功能领域", tree=True, s=2)
    assert filtered["total"] == 1 and filtered["rows"][0]["parentId"] == g["F1"]["id"]
    assert rows(p=2, d="功能领域", tree=True, keyword="A5")["rows"][0]["fields"][1] == "A5"
    assert rows(p=-99, d="底软领域", tree=True)["groups"] == 2
    for i in range(10):
        add("功能领域", 1, f"EXTRA-{i}")
    second = rows(p=2, d="功能领域", tree=True, page=2, size=10)
    assert second["groups"] == 11 and second["rows"][0]["children"] == children
    shared = request("export", dict(p=2, d="软件领域", mode="all")).active
    assert shared.max_row == 3 and shared["B3"].value is None
    print("PASS: tree pagination, shared SR, upstream AR identities, filtering, flat export")
    # Rebind one AR independently and verify reverse links after every save.
    assert info["targets"]["功能领域"] == ["软件领域", "运控领域", "底软领域", "TestBench"]
    ar_id = g["A2"]["id"]
    for domain in info["targets"]["功能领域"]:
        code = "SR-" + domain
        add(domain, 2, code)
        ar = request(f"rows/{ar_id}?p=2")
        ar["fields"][14:17] = [domain, "B", code]
        request("rows", ar)
        trace = graph()
        assert trace["A2"]["children"] == [trace[code]["id"]]
        assert trace[code]["incoming"] == [ar_id]
        assert sum(ar_id in n["incoming"] for n in trace.values()) == 1
        assert trace["S1"]["incoming"] == [children[0]["id"], children[2]["id"]]
    ar = request(f"rows/{ar_id}?p=2")
    ar["fields"][14:17] = ["不涉及", "", ""]
    request("rows", ar)
    assert not any(ar_id in n["incoming"] for n in graph().values())
    print("PASS: functional AR link, rebind and unlink across all four allowed domains")
    link = g["A1"]["id"]
    request(f"rows/{link}?p=1", None, 404)
    add("软件领域", 1, "S2")
    add("软件领域", 2, "S3")
    add("功能领域", 1, "A6", "F1", "软件领域", "B", "S1\nS3")
    add("功能领域", 1, "A7", "F1", "软件领域", "B", "S1\nS1", 400)
    add("功能领域", 1, "A7", "F1", "软件领域", "B\nA", "S1\nS2\nS3", 400)
    ar = request(f"rows/{ar_id}?p=2")
    ar["fields"][14:17] = ["软件领域", "B\nA", "S1\nS2"]
    request("rows", ar)
    trace = graph()
    assert trace["A2"]["children"] == [trace["S1"]["id"], trace["S2"]["id"]]
    assert trace["A6"]["children"] == [trace["S1"]["id"], trace["S3"]["id"]]
    assert len(trace["S1"]["incoming"]) == 4
    assert trace["S2"]["incoming"] == [ar_id]
    multi = request("export", dict(p=2,d="功能领域",mode="selected",ids=[ar_id]))
    assert multi.active.max_row == 2 and multi.active.max_column == 17
    assert multi.active["E2"].value == "B\nA" and multi.active["F2"].value == "S1\nS2"
    multi.active["C2"] = "A7"
    data = io.BytesIO()
    multi.save(data)
    result = request("import?" + urlencode(dict(p=2,d="功能领域")), data.getvalue())
    assert result == {"count":1, "errors":[], "warnings":[]}
    assert graph()["A7"]["children"] == trace["A2"]["children"]
    request("config", dict(table="subsystems", id=2, name="B2"))
    assert request(f"rows/{link}?p=2")["fields"][15] == "B2"
    assert not graph()["A1"]["issues"]
    exported = request("export",dict(p=2,d="功能领域",mode="selected",ids=[link]))
    assert [c.value for c in exported.active[2]][3:6] == ["软件领域","B2","S1"]
    assert [c.value for c in exported.active[2]][15:] == ["AR","跨系统"]
    assert request(f"rows/{link}?p=2")["fields"][0] == "外部需求-8"
    add("软件领域", 2, "S1")
    assert graph()["A1"]["issues"] == ["协同下游 SR 重号"] and not graph()["A1"]["children"]
    partial = rows(p=2, d="功能领域", tree=True, keyword="A7")["rows"][0]
    assert partial["fields"][15] == "B2\nA"
    assert [t["id"] for t in partial["targets"]] == [None, trace["S2"]["id"]]
    assert graph()["A7"]["children"] == [trace["S2"]["id"]]
    assert exported.active["B2"].value == "F1" and exported.active["C2"].value == "A1"
    edit = request(f"rows/{link}?p=2")
    edit["fields"][0] = "EXTRA-0"
    request("rows", edit)
    assert graph()["A1"]["parent"] == g["F1"]["id"]
    edit = request(f"rows/{link}?p=2")
    edit["fields"][17] = "EXTRA-1"
    request("rows", edit)
    after = graph()
    assert after["A1"]["parent"] == after["EXTRA-1"]["id"]
    assert request(f"rows/{link}?p=2")["fields"][0] == "EXTRA-0"
    print("PASS: independent parent, migration, clearing and reparenting")
    print("PASS: multi-target, shared SR, partial resolution, Excel round trip, rename")
    print("PASS: SR/AR, trace, rename, cross-subsystem, isolation, ambiguous matches, 15/17/18 columns")
    # Child-first Excel import, with two IR rows rejected independently.
    ir_scope = dict(p=1, d="功能领域")
    ir_book = request("export", dict(**ir_scope, mode="template"))
    sheet = ir_book.active
    assert "IR" in sheet.data_validations.dataValidation[0].formula1
    def ir_row(code, kind, parent="", dest="", system="", target=""):
        return ["A", parent, code, dest, system, target, "层级验证"] + [""] * 8 + [kind, ""]

    sheet.append(ir_row("L-AR", "AR", "L-SR"))
    sheet.append(ir_row("L-SR", "SR", "L-IR"))
    sheet.append(ir_row("L-SR2", "SR", "L-IR"))
    sheet.append(ir_row("L-IR", "IR"))
    sheet.append(ir_row("L-BAD", "IR", "L-SR"))
    sheet.append(ir_row("L-CROSS", "IR", "", "软件领域", "A", "S2"))
    buf = io.BytesIO()
    ir_book.save(buf)
    report = request("import?" + urlencode(ir_scope), buf.getvalue())
    assert report["count"] == 4 and len(report["errors"]) == 2 and not report["warnings"]
    level = rows(**ir_scope, tree=True, keyword="层级验证")
    assert level["groups"] == 1 and level["total"] == 4
    top = level["rows"][0]
    mid = top["children"][0]
    assert top["fields"][13] == "IR" and len(top["children"]) == 2
    assert mid["parentId"] == top["id"] and mid["children"][0]["parentId"] == mid["id"]
    assert rows(**ir_scope, tree=True, keyword="L-SR")["rows"][0]["fields"][13] == "SR"
    flat = request("export", dict(**ir_scope, mode="filter", keyword="层级验证")).active
    assert flat.max_column == 17 and flat.max_row == 5
    assert {r[2]:r[1] for r in list(flat.values)[1:]} == {
        "L-IR":None, "L-SR":"L-IR", "L-SR2":"L-IR", "L-AR":"L-SR"}
    # Matching is by expected type and local domain. IR is never a cross-domain target.
    ir_fields = ["", "IR-only", "内部需求"] + [""] * 10 + ["IR", "", "", "", ""]
    request("rows", dict(p=2, d="软件领域", s=1, fields=ir_fields))
    add("功能领域", 1, "A-WRONG", "F1", "软件领域", "A", "IR-only")
    add("软件领域", 1, "A-LOCAL", "IR-only")
    for domain, code, parent in [("功能领域", "OTHER-SR", "IR-only"),
                                 ("软件领域", "LOCAL-SR", "IR-only"),
                                 ("软件领域", "BAD-SR", "S2")]:
        fields = ["", code, "父需求匹配"] + [""] * 10 + ["SR", "", "", "", parent]
        request("rows", dict(p=2, d=domain, s=1, fields=fields))
    ir_graph = graph()
    assert not ir_graph["IR-only"]["incoming"]
    assert ir_graph["IR-only"]["children"] == [ir_graph["LOCAL-SR"]["id"]]
    assert "parent" not in ir_graph["OTHER-SR"] and "parent" not in ir_graph["BAD-SR"]
    assert not ir_graph["A-WRONG"]["children"] and ir_graph["A-WRONG"]["issues"]
    assert "parent" not in ir_graph["A-LOCAL"]
    request("rows", dict(p=2, d="软件领域", s=1, fields=ir_fields[:14]+["DevBench","A","D1",""]),400)
    print("PASS: IR hierarchy, filtering, Excel, invalid IR parents and cross-domain isolation")
    # Downstream-side SR declarations must obey the same cardinality as AR edits.
    def receive(domain, code, upstream, status=200):
        fields = [upstream, code, "承接测试"] + [""]*10 + ["SR", "", "", "", ""]
        return request("rows", dict(p=2, d=domain, s=2, fields=fields), status)

    def item(code):
        return request("rows/" + str(graph()[code]["id"]) + "?p=2")

    add("功能领域", 1, "FA-1", "F1")
    add("功能领域", 2, "FA-2", "F1")
    add("软件领域", 1, "SA-1", "S2")
    add("软件领域", 2, "SA-2", "S2")
    receive("运控领域", "MC1", "功能领域|A|FA-1\n功能领域|B2|FA-2")
    receive("运控领域", "MC2", "FA-1")
    g = graph()
    assert g["MC1"]["incoming"] == [g["FA-1"]["id"], g["FA-2"]["id"]]
    assert g["FA-1"]["children"] == [g["MC1"]["id"], g["MC2"]["id"]]
    assert item("FA-1")["fields"][14:17] == ["运控领域","B2","MC1\nMC2"]
    assert set(item("MC1")["fields"][0].splitlines()) == {"功能领域|A|FA-1","功能领域|B2|FA-2"}
    receive("运控领域", "BOTH", "FA-1\nSA-1", 400)
    receive("底软领域", "WRONG", "FA-1", 400)
    receive("DevBench", "NO", "功能领域|A|FA-1", 400)
    receive("DevBench", "NO", "FA-1", 400)
    receive("DevBench", "DB1", "SA-1")
    receive("TestBench", "TB1", "软件领域|A|LATE")
    assert graph()["TB1"]["issues"]
    add("软件领域", 1, "LATE", "S2")
    assert graph()["TB1"]["incoming"] == [graph()["LATE"]["id"]]
    receive("底软领域", "BS1", "SA-2")
    assert graph()["BS1"]["incoming"] == [graph()["SA-2"]["id"]]
    add("软件领域", 1, "FORBIDDEN", "S2", "运控领域", "B2", "MC1", 400)
    assert "FORBIDDEN" not in graph()
    # Remove one SR from the AR side, then remove the other side's declaration.
    ar = item("FA-1")
    ar["fields"][16] = "MC1"
    request("rows", ar)
    assert not graph()["MC2"]["incoming"]
    assert len(graph()["MC1"]["incoming"]) == 2
    sr = item("MC1")
    sr["fields"][0] = "功能领域|B2|FA-2"
    request("rows", sr)
    assert not graph()["FA-1"]["children"] and len(graph()["MC1"]["incoming"]) == 1
    data = request("export", dict(p=2,d="运控领域",mode="selected",ids=[sr["id"]]))
    assert data.active["C2"].value == "功能领域|B2|FA-2"
    data.active["D2"] = "MC3"
    data.active.append(["B2", "", "FA-2\nSA-1", "BAD3"] + [""] * 12 + ["SR"])
    buf = io.BytesIO()
    data.save(buf)
    report = request("import?" + urlencode(dict(p=2,d="运控领域")),buf.getvalue())
    assert report["count"] == 1 and len(report["errors"]) == 1, report
    assert len(graph()["MC3"]["incoming"]) == 1 and "BAD3" not in graph()
    # A previous release allowed mixed sources. Do not silently pick either.
    receive("TestBench", "MIXED", "")
    with app.engine.begin() as c:
        for d, code, parent in [("功能领域","OLD-F","F1"), ("软件领域","OLD-S","S2")]:
            values = ["",code,"历史"] + [""]*10 + ["AR","TestBench","B2","MIXED",parent]
            c.exec_driver_sql("INSERT INTO requirements(p,s,d,fields) VALUES(2,1,?,?)",
                              (d,app.encode(values)))
    assert graph()["MIXED"]["issues"] and not graph()["MIXED"]["incoming"]
    obsolete = item("OLD-F")
    obsolete["fields"][14:17] = ["不涉及","",""]
    request("rows", obsolete)
    assert graph()["MIXED"]["incoming"] == [graph()["OLD-S"]["id"]]
    stale = item("MIXED")
    stale["linkSnapshot"] = [""]
    request("rows", stale, 409)
    request("config", dict(table="subsystems", id=2, name="B3"))
    assert item("MC3")["fields"][0] == "功能领域|B3|FA-2"
    assert len(graph()["MC3"]["incoming"]) == 1
    print("PASS: upstream selection, reciprocal editing, exclusive source, pending links and Excel")
    request("password", {"old": auth["password"], "password": "new-temporary-only"})
    assert not request("meta")["admin"]
    request("login", auth, 401)
    print(
        "PASS: scope, permissions, links, Excel, duplicate IDs, conflicts, delete, password"
    )
finally:
    proc.terminate()
    proc.wait()
    tmp.cleanup()
