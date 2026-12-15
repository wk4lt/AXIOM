import io, json, os, time, secrets, hashlib, sqlite3, sys, getpass, zipfile
from pathlib import Path
from urllib.parse import quote
from fastapi import FastAPI, Request, HTTPException, Response, Depends
from fastapi.staticfiles import StaticFiles
from fastapi.responses import JSONResponse
from sqlalchemy import create_engine, event
from sqlalchemy.exc import IntegrityError
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

root = Path(__file__).resolve().parent
folder = Path(os.getenv("RD_DATA", root / "data"))
folder.mkdir(exist_ok=True, parents=True, mode=0o700)
dbfile = folder / "rd_platform.db"
engine = create_engine("sqlite:///" + str(dbfile), connect_args={"timeout": 15})


@event.listens_for(engine, "connect")
def setup(conn, _):
    conn.execute("PRAGMA foreign_keys=ON")


schema = """
CREATE TABLE IF NOT EXISTS projects(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS subsystems(id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS links(p INTEGER REFERENCES projects ON DELETE CASCADE,s INTEGER REFERENCES subsystems ON DELETE RESTRICT,PRIMARY KEY(p,s));
CREATE TABLE IF NOT EXISTS requirements(
 id INTEGER PRIMARY KEY AUTOINCREMENT,p INTEGER NOT NULL,s INTEGER NOT NULL,d TEXT NOT NULL,
 fields TEXT NOT NULL,rev INTEGER DEFAULT 1,FOREIGN KEY(p,s) REFERENCES links(p,s) ON DELETE RESTRICT);
CREATE INDEX IF NOT EXISTS scope ON requirements(p,d,s);
CREATE TABLE IF NOT EXISTS administrators(name TEXT PRIMARY KEY,salt TEXT,hash TEXT);
"""
with engine.begin() as c:
    c.connection.driver_connection.executescript(schema)

    # Rename legacy tabs in place. Existing target rows and record IDs stay intact.
    c.exec_driver_sql(
        "UPDATE requirements SET d=? WHERE d=?",
        [("软件领域", "软件"), ("底软领域", "HELF领域")],
    )

domains = ["功能领域", "软件领域", "运控领域", "底软领域", "TestBench", "DevBench"]
headers = "子系统 父需求编号 需求编号 标题 PI 领域 变更说明 优先级 预估工作量(人天) 设计责任人 特性 合入版本 测试策略 真机验证结果".split()
# The API keeps the legacy field position so existing database rows stay intact.
excel_indices = [i for i, name in enumerate(headers) if name != "领域"]
excel_headers = [headers[i] for i in excel_indices]

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
sessions = {}
attempts = {}


def check(ok, msg="参数有误", code=400):
    if not ok:
        raise HTTPException(code, msg)


def digest(password, salt):
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode(), bytes.fromhex(salt), 600000
    ).hex()


def setpass(pw):
    check(isinstance(pw, str) and 10 <= len(pw) <= 128, "密码长度应为 10 至 128 位")
    salt = secrets.token_hex(16)
    with engine.begin() as c:
        c.exec_driver_sql(
            "INSERT OR REPLACE INTO administrators VALUES('admin',?,?)",
            (salt, digest(pw, salt)),
        )
    sessions.clear()


def verify(pw):
    with engine.connect() as c:
        row = c.exec_driver_sql(
            "SELECT salt,hash FROM administrators WHERE name='admin'"
        ).first()
    return (
        row
        and isinstance(pw, str)
        and secrets.compare_digest(row.hash, digest(pw, row.salt))
    )


def admin(r: Request):
    return sessions.get(r.cookies.get("rd_session"), 0) > time.time()


def require(r: Request):
    check(admin(r), "请先登录管理员账号", 403)


@app.middleware("http")
async def guard(r, call_next):
    if r.method not in ("GET", "HEAD"):
        if r.headers.get("x-rd") != "1" or r.headers.get(
            "origin", str(r.base_url).rstrip("/")
        ) != str(r.base_url).rstrip("/"):
            return JSONResponse({"detail": "请求来源不匹配"}, 403)
        if int(r.headers.get("content-length", 0)) > 10 * 1024**2:
            return JSONResponse({"detail": "文件超过 10 MB"}, 413)
    res = await call_next(r)
    res.headers["X-Frame-Options"] = "DENY"
    res.headers["X-Content-Type-Options"] = "nosniff"
    if r.url.path.startswith("/api"):
        res.headers["Cache-Control"] = "no-store"
    return res


@app.exception_handler(IntegrityError)
async def integrity(r, e):
    return JSONResponse(
        {"detail": "名称重复，或项目、子系统仍有关联数据，请先检查。"}, 409
    )


@app.post("/api/login")
def login(r: Request, x: dict, res: Response):
    now = time.time()
    key = r.client.host
    attempts[key] = [t for t in attempts.get(key, []) if t > now - 60]
    check(len(attempts[key]) < 6, "请稍后再试", 429)
    attempts[key].append(now)
    check(x.get("name") == "admin" and verify(x.get("password")), "账号或密码错误", 401)
    attempts[key] = []
    token = secrets.token_urlsafe(32)
    sessions[token] = now + 28800
    res.set_cookie(
        "rd_session",
        token,
        httponly=True,
        samesite="strict",
        secure=r.url.scheme == "https",
        max_age=28800,
    )
    return True


@app.post("/api/logout")
def logout(r: Request, res: Response):
    sessions.pop(r.cookies.get("rd_session"), None)
    res.delete_cookie("rd_session")
    return True


@app.post("/api/password", dependencies=[Depends(require)])
def password(x: dict):
    check(verify(x.get("old")), "原密码不正确")
    setpass(x.get("password"))
    return True


@app.get("/api/meta")
def meta(r: Request):
    with engine.connect() as c:
        tables = {
            t: [
                dict(a)
                for a in c.exec_driver_sql(
                    "SELECT * FROM " + t + " ORDER BY 1"
                ).mappings()
            ]
            for t in ["projects", "subsystems", "links"]
        }
    return dict(**tables, domains=domains, headers=headers, admin=admin(r))


@app.post("/api/config", dependencies=[Depends(require)])
def config(x: dict):
    table = x.get("table")
    ident = x.get("id")
    with engine.begin() as c:
        q = c.exec_driver_sql
        if table == "links":
            check(isinstance(x.get("ids"), list))
            q("BEGIN IMMEDIATE")
            was = {a.s for a in q("SELECT s FROM links WHERE p=?", (ident,))}
            new = set(x["ids"])
            for s in was - new:
                q("DELETE FROM links WHERE p=? AND s=?", (ident, s))
            for s in new - was:
                q("INSERT INTO links VALUES(?,?)", (ident, s))
        else:
            check(table in ("projects", "subsystems"))
            if x.get("delete") is True:
                q("DELETE FROM " + table + " WHERE id=?", (ident,))
            else:
                name = str(x.get("name", "")).strip()
                check(
                    0 < len(name) <= 80 and not ILLEGAL_CHARACTERS_RE.search(name),
                    "名称应为 1 至 80 个字符",
                )
                if ident:
                    q("UPDATE " + table + " SET name=? WHERE id=?", (name, ident))
                else:
                    return q(
                        "INSERT INTO " + table + "(name) VALUES(?)", (name,)
                    ).lastrowid
    return True


def encode(fields):
    check(
        isinstance(fields, list)
        and len(fields) == 13
        and all(
            isinstance(v, str)
            and len(v) <= 32767
            and not ILLEGAL_CHARACTERS_RE.search(v)
            for v in fields
        ),
        "请检查字段长度或控制字符",
    )
    check(any(v.strip() for v in fields), "请至少填写一项需求内容")
    return json.dumps(fields, ensure_ascii=False)


@app.post("/api/rows")
def save(x: dict):
    check(x.get("d") in domains)
    args = (x.get("s"), encode(x.get("fields")), x.get("p"), x["d"])
    with engine.begin() as c:
        if x.get("id"):
            result = c.exec_driver_sql(
                "UPDATE requirements SET s=?,fields=?,rev=rev+1 WHERE p=? AND d=? AND id=? AND rev=?",
                args + (x["id"], x.get("rev")),
            )
            check(result.rowcount, "记录已更新或删除，请刷新后重试", 409)
        else:
            c.exec_driver_sql(
                "INSERT INTO requirements(s,fields,p,d) VALUES(?,?,?,?)", args
            )
    return True


@app.delete("/api/rows/{ident}", dependencies=[Depends(require)])
def delete(ident: int, rev: int):
    with engine.begin() as c:
        check(
            c.exec_driver_sql(
                "DELETE FROM requirements WHERE id=? AND rev=?", (ident, rev)
            ).rowcount,
            "记录已变更，请刷新",
            409,
        )
    return True


def query(p, d, s=0, keyword="", pi="", ids=None, page=0, size=20):
    check(d in domains)
    where = " FROM requirements r JOIN subsystems t ON t.id=r.s WHERE r.p=? AND r.d=?"
    args = [p, d]
    if s:
        where += " AND r.s=?"
        args.append(s)
    if pi:
        where += " AND json_extract(fields,'$[3]')=?"
        args.append(pi)
    if keyword:
        where += " AND (instr(lower(json_extract(fields,'$[1]')),lower(?)) OR instr(lower(json_extract(fields,'$[2]')),lower(?)))"
        args.extend([keyword, keyword])
    if ids is not None:
        where += " AND r.id IN (SELECT value FROM json_each(?))"
        args.append(json.dumps(ids))
    with engine.connect() as c:
        total = c.exec_driver_sql("SELECT count(*)" + where, tuple(args)).scalar()
        sql = "SELECT r.*,t.name AS sub" + where + " ORDER BY r.id DESC"
        if page:
            sql += " LIMIT ? OFFSET ?"
            args.extend([size, (page - 1) * size])
        rows = [dict(a) for a in c.exec_driver_sql(sql, tuple(args)).mappings()]
        for a in rows:
            a["fields"] = json.loads(a["fields"])
        pis = [
            a[0]
            for a in c.exec_driver_sql(
                "SELECT DISTINCT json_extract(fields,'$[3]') FROM requirements WHERE p=? AND d=? ORDER BY 1",
                (p, d),
            )
            if a[0]
        ]
    return dict(rows=rows, total=total, pis=pis)


@app.get("/api/rows")
def listing(
    p: int,
    d: str,
    s: int = 0,
    keyword: str = "",
    pi: str = "",
    page: int = 1,
    size: int = 20,
):
    check(page > 0 and size in (10, 20, 50, 100))
    return query(p, d, s, keyword, pi, page=page, size=size)


@app.post("/api/export")
def export(x: dict):
    mode = x.get("mode")
    check(mode in ["template", "all", "filter", "selected"])
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(excel_headers)
    if mode != "template":
        if mode == "selected":
            check(x.get("ids"), "请勾选记录")
        f = x if mode == "filter" else {}
        rows = query(
            x["p"],
            x["d"],
            f.get("s", 0),
            f.get("keyword", ""),
            f.get("pi", ""),
            x.get("ids") if mode == "selected" else None,
        )["rows"]
        for rownum, a in enumerate(rows, 2):
            values = [a["sub"]] + a["fields"]
            ws.append([values[i] for i in excel_indices])
            for colidx in range(1, len(excel_headers) + 1):
                cell = ws.cell(rownum, colidx)
                cell.data_type = "s"
                cell.alignment = Alignment(wrap_text=True, vertical="center")
    for i, w in enumerate([20, 20, 20, 38, 14, 48, 12, 24, 18, 24, 18, 40, 40], 1):
        col = ws.column_dimensions[get_column_letter(i)]
        col.width = w
        col.number_format = "@"
        h = ws.cell(1, i)
        h.fill = PatternFill("solid", fgColor="1558C6")
        h.font = Font(bold=True, color="FFFFFF")
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 24
    data = io.BytesIO()
    wb.save(data)
    return Response(
        data.getvalue(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


from fastapi import Body


@app.post("/api/import")
def ingest(
    p: int, d: str, content: bytes = Body(media_type="application/octet-stream")
):
    check(d in domains)
    errors = []
    valid = []
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as z:
            check(
                sum(i.file_size for i in z.infolist()) <= 48 * 1024**2,
                "工作簿解压后过大",
            )
        wb = load_workbook(io.BytesIO(content), read_only=True, keep_links=False)
        ws = wb.worksheets[0]
        ws.reset_dimensions()
        rows = ws.iter_rows(max_col=len(excel_headers) + 1, max_row=5002)
        head = [v.value for v in next(rows)]
        check("领域" not in head, "请删除旧表中的「领域」整列后再导入，或下载新版 13 列模板")
        check(head == excel_headers + [None], "表头与模板不一致，请按模板的 13 列顺序填写")
        with engine.begin() as c:
            names = {
                a.name: a.id
                for a in c.exec_driver_sql(
                    "SELECT id,name FROM subsystems JOIN links ON s=id WHERE p=?", (p,)
                )
            }
            for n, cells in enumerate(rows, 2):
                check(n <= 5001, "每次最多 5000 行，请拆分文件")
                if all(a.value is None for a in cells):
                    continue
                try:
                    check(
                        not any(a.data_type in ("f", "e") for a in cells),
                        "请将公式或错误单元格转换为值",
                    )
                    vals = ["" if a.value is None else str(a.value) for a in cells]
                    check(not vals[-1], "超出 13 列")
                    name = vals[0].strip()
                    check(name in names, "子系统为空或未关联到当前项目")
                    fields = [""] * (len(headers) - 1)
                    for index, value in zip(excel_indices[1:], vals[1:-1]):
                        fields[index - 1] = value
                    valid.append((p, names[name], d, encode(fields)))
                except HTTPException as e:
                    errors.append(f"第 {n} 行：{e.detail}")
            if valid:
                c.exec_driver_sql(
                    "INSERT INTO requirements(p,s,d,fields) VALUES(?,?,?,?)", valid
                )
        wb.close()
    except (HTTPException, IntegrityError):
        raise
    except Exception as e:
        import logging

        logging.exception("Import failed")
        raise HTTPException(400, "导入已回滚，请检查工作簿格式和数据库状态") from e
    return {"count": len(valid), "errors": errors}


app.mount("/", StaticFiles(directory=root / "static", html=True))
if __name__ == "__main__":
    if sys.argv[1] == "backup":
        dest = root / "backup"
        dest.mkdir(exist_ok=True)
        path = dest / time.strftime("rd-%Y%m%d-%H%M%S.db")
        with sqlite3.connect(dbfile) as src, sqlite3.connect(path) as dst:
            src.backup(dst)
            assert dst.execute("pragma integrity_check").fetchone()[0] == "ok"
        print(path)
    else:
        with engine.connect() as c:
            if (
                sys.argv[1] == "init"
                and c.exec_driver_sql("SELECT count(*) FROM administrators").scalar()
            ):
                print("已保留现有账号与数据")
                sys.exit()
        pw = getpass.getpass("设置 admin 密码（10 至 128 位）：")
        if not 10 <= len(pw) <= 128 or pw != getpass.getpass("再次输入："):
            sys.exit("密码不一致或长度不符")
        setpass(pw)
        print("管理员账号 admin 已配置")
