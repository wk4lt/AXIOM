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
            assert a["fields"] == json.loads(legacy_rows[a["id"] - 1][2])
    wb = request("export", dict(mode="template"))
    ws = wb.active
    expected = "子系统 父需求编号 需求编号 标题 PI 变更说明 优先级 预估工作量(人天) 设计责任人 特性 合入版本 测试策略 真机验证结果".split()
    assert [a.value for a in ws[1]] == expected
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
                "001",
                "00012",
                "测试",
                "PI1",
                "多行\n文字",
                "高",
                "3.5",
                "李",
                "X",
                "V1",
                "test",
                "通过",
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
            assert request("import?" + urlencode(target), buf.getvalue())["count"] == 2
        exported_rows = request("export", dict(**target, mode="all")).active
        assert exported_rows.max_row == (5 if domain == scope["d"] else 3)
        assert all(a["d"] == domain for a in rows(d=domain)["rows"])
    row = rows()["rows"][0]
    assert row["fields"][4:7] == ["", "多行\n文字", "高"]
    row["fields"][4] = "历史领域值"
    row["fields"][2] = "=1+2"
    request("rows", row)
    request("rows", row, 409)
    assert rows(keyword="=1")["total"] == 1 and rows(pi="PI1")["total"] == 4
    for mode, n in [("selected", 1), ("filter", 2), ("all", 4)]:
        w = request("export", dict(**scope, mode=mode, ids=[row["id"]], s=1))
        assert w.active.max_row == n + 1 and w.active["C2"].value == "00012"
        assert [cell.value for cell in w.active[1]] == expected
        assert [cell.value for cell in w.active[2]][5:] == ["多行\n文字", "高", "3.5", "李", "X", "V1", "test", "通过"]
        if mode == "selected":
            exported = io.BytesIO()
            w.save(exported)
            other = dict(p=2, d="运控领域")
            assert request("import?" + urlencode(other), exported.getvalue())["count"] == 1
            restored = rows(**other)["rows"][0]["fields"]
            assert restored == row["fields"][:4] + [""] + row["fields"][5:]
            assert rows()["rows"][0]["fields"][4] == "历史领域值"
            assert w.active["D2"].data_type == "s"
    url = f"rows/{row['id']}?rev=2"
    request(url, None, 403, "DELETE")
    request("login", auth)
    request("config", dict(table="links", id=1, ids=[]), 409)
    request("config", dict(table="projects", id=1, delete=True), 409)
    request("config", dict(table="subsystems", id=1, delete=True), 409)
    request(url, None, 200, "DELETE")
    assert rows()["total"] == 3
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
