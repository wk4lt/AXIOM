import io, json, os, time, secrets, hashlib, sqlite3, sys, getpass, zipfile
from collections import defaultdict
from pathlib import Path
from urllib.parse import quote
from fastapi import FastAPI, Request, HTTPException, Response, Depends
from fastapi.staticfiles import StaticFiles
from fastapi.responses import JSONResponse
from sqlalchemy import create_engine, event
from sqlalchemy.exc import IntegrityError
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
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

    # Only legacy typed ARs stored the tree key in slot 0. Never backfill
    # again after slot 17 exists, even if the user explicitly cleared it.
    c.exec_driver_sql("""
        UPDATE requirements
        SET fields=json_insert(fields,'$[17]',json_extract(fields,'$[0]')), rev=rev+1
        WHERE json_array_length(fields)=17 AND json_extract(fields,'$[13]')='AR'
    """)

domains = ["功能领域", "软件领域", "运控领域", "底软领域", "TestBench", "DevBench"]
# Preserve the first 13 stored fields, including the retired domain slot.
headers = "子系统 协同上游需求 需求编号 标题 PI 领域 变更说明 优先级 预估工作量(人天) 设计责任人 特性 合入版本 测试策略 真机验证结果 需求类型 协同下游领域 协同下游子系统 协同下游SR编号 父需求编号".split()
# Display and Excel share one projection without moving persisted field slots.
column_order = [0, 18, 1, 2, 15, 16, 17, 3, 4, 7, 8, 9, 10, 11, 12, 13, 14, 6]
upstream_only = {"底软领域", "TestBench", "DevBench"}
orders = {
    d: [i for i in column_order
        if not (i == 1 and d == "功能领域")
        and not (i in (15, 16, 17) and d in upstream_only)]
    for d in domains
}
legacy_order = [0, 18, 1, 2, 3, 4, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 6]
legacy_headers = [headers[i] for i in legacy_order]
legacy_headers[14:17] = ["目标领域", "目标子系统", "目标SR编号"]
parent_types = {"SR": "IR", "AR": "SR"}
targets = {
    "功能领域": ["软件领域", "运控领域", "底软领域", "TestBench"],
    "软件领域": ["运控领域", "底软领域", "TestBench", "DevBench"],
}


sources = {d: [src for src in targets if d in targets[src]]
           for d in ("运控领域", "底软领域", "TestBench", "DevBench")}


def unpack(raw):
    fields = json.loads(raw)
    return fields + [""] * (18 - len(fields))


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
    return dict(**tables, domains=domains, headers=headers, order=column_order[1:], orders=orders, targets=targets, sources=sources, admin=admin(r))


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
                if table == "subsystems":
                    check("\n" not in name and "\r" not in name, "子系统名称不能含换行")
                if ident:
                    if table == "subsystems":
                        q("BEGIN IMMEDIATE")
                        old = q("SELECT name FROM subsystems WHERE id=?", (ident,)).scalar()
                        updates = []
                        for rid, domain, raw in q("""SELECT id,d,fields FROM requirements
                                WHERE instr(json_extract(fields,'$[15]'), ?) > 0
                                   OR instr(json_extract(fields,'$[0]'), ?) > 0""", (old,old)):
                            fields = unpack(raw)
                            parts = fields[15].split("\n")
                            if old in parts:
                                fields[15] = "\n".join(name if x == old else x for x in parts)
                            if domain in sources and fields[13] == "SR":
                                lines = []
                                for line in fields[0].splitlines():
                                    parts = line.split("|", 2)
                                    if len(parts) == 3 and parts[1].strip() == old:
                                        line = "|".join([parts[0], name, parts[2]])
                                    lines.append(line)
                                fields[0] = "\n".join(lines)
                            if fields != unpack(raw):
                                updates.append((encode(fields), rid))
                        if updates:
                            q("UPDATE requirements SET fields=?,rev=rev+1 WHERE id=?", updates)
                    q("UPDATE " + table + " SET name=? WHERE id=?", (name, ident))
                else:
                    return q(
                        "INSERT INTO " + table + "(name) VALUES(?)", (name,)
                    ).lastrowid
    return True


def encode(fields):
    check(
        isinstance(fields, list)
        and len(fields) in (13, 17, 18)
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


def target_pairs(sub, number):
    """One shared subsystem or one subsystem per SR, in Excel line order."""
    subs = [v.strip() for v in sub.replace("\r\n", "\n").split("\n")]
    codes = [v.strip() for v in number.replace("\r\n", "\n").split("\n")]
    if len(subs) == 1:
        subs *= len(codes)
    check(len(subs) == len(codes), "协同下游子系统请填一个共用值，或与协同下游SR编号逐行对应")
    return list(zip(subs, codes))


def upstream_refs(text):
    """One reference per line: code, domain|code, or domain|subsystem|code."""
    for line in text.splitlines():
        line = line.strip()
        if not line or line == "不涉及":
            continue
        parts = [v.strip() for v in line.split("|", 2)]
        yield (parts[0] if len(parts) > 1 else "",
               parts[1] if len(parts) == 3 else "", parts[-1])


def reference(a):
    return "|".join((a["d"], a["sub"], a["code"]))


def downstream_fields(dest, pairs):
    if not pairs:
        return ["不涉及", "", ""]
    systems, codes = zip(*pairs)
    return [dest, systems[0] if len(set(systems)) == 1 else "\n".join(systems), "\n".join(codes)]


def validate(fields, domain, names):
    raw = encode(fields)
    check(len(fields) == 18, "请刷新页面后使用新版表单")
    if not any(fields[13:]):
        return raw  # Keep legacy text unchanged until a type is assigned.
    for i in (1, 13, 14, 15, 16, 17):
        fields[i] = fields[i].strip()
    kind, dest, sub, number = fields[13:17]
    check(kind in ("IR", "SR", "AR") and fields[1], "请填写需求类型和需求编号")
    if kind == "SR" and domain in sources:
        refs = list(upstream_refs(fields[0]))
        check(len(set(refs)) == len(refs), "协同上游 AR 不能重复")
        check(len({d for d, _, _ in refs if d}) <= 1, "同一条 SR 的上游只能来自一个领域")
        for d, source_sub, code in refs:
            check(not d or d in sources[domain], f"{domain}上游只允许选择" + "或".join(sources[domain]))
            check(not source_sub or source_sub in names, "上游子系统未关联到当前项目")
            check(code, "请填写上游 AR 编号")
    if kind == "IR":
        check(not fields[17], "IR 是顶层需求，父需求编号应留空")
    else:
        check(not any(c in fields[17] for c in ",，;；、\n\r"),
              f"父需求编号只能填写一个本领域 {parent_types[kind]} 编号")
    if kind in ("IR", "SR"):
        check(not any(c in fields[1] for c in ",，;；、\n\r"), f"请填写一个 {kind} 编号")
        check(dest in ("", "不涉及") and not sub and not number,
              "IR 不允许跨领域协同，协同下游信息应留空" if kind == "IR" else "SR 的协同下游信息应留空")
        fields[14] = ""
    else:
        if dest in ("", "不涉及"):
            check(not sub and not number, "不涉及跨域时请清空协同下游子系统和协同下游SR编号")
            fields[14] = "不涉及"
        else:
            check(dest in targets.get(domain, []), "协同下游领域不允许或选择了多个领域")
            pairs = target_pairs(sub, number)
            for system, code in pairs:
                check(system in names, "请选择当前项目中的协同下游子系统")
                check(code and not any(c in code for c in ",，;；、\r"), "协同下游SR编号每行填写一个，不能留空行")
            check(len(set(pairs)) == len(pairs), "同一子系统的协同下游SR编号不能重复")
            fields[14:17] = downstream_fields(dest, pairs)
    return encode(fields)


def project_names(c, p):
    return {a.name: a.id for a in c.exec_driver_sql(
        "SELECT id,name FROM subsystems JOIN links ON s=id WHERE p=?", (p,)
    )}


def upstream_links(nodes, local):
    """Combine the two entry directions without creating duplicate graph edges."""
    index = defaultdict(list)
    origins = defaultdict(set)
    routes = defaultdict(set)
    proposals = []
    linked = set()
    resolved = defaultdict(set)
    for ar in nodes.values():
        if ar["kind"] != "AR" or ar["d"] not in targets:
            continue
        for key in [("", "", ar["code"]), (ar["d"], "", ar["code"]),
                    (ar["d"], ar["sub"], ar["code"])]:
            index[key].append(ar)
        for link in ar["links"]:
            routes[ar["id"]].add(ar["dest"])
            origins[ar["dest"], link["sub"], link["code"]].add(ar["d"])

    for sr in nodes.values():
        if sr["kind"] != "SR" or sr["d"] not in sources:
            continue
        key = sr["d"], sr["sub"], sr["code"]
        allowed = sources[sr["d"]]
        for ref in upstream_refs(sr["rawUpstream"]):
            d, sub, code = ref
            if d and d not in allowed:
                sr["conflict"] = "上游只允许选择" + "或".join(allowed)
                continue
            matches = index[ref]
            candidates = [a for a in matches if a["d"] in allowed]
            if not candidates and matches:
                sr["conflict"] = "上游只允许选择" + "或".join(allowed)
                continue
            if d:
                origins[key].add(d)
            if len(candidates) != 1 or len(local[key]) != 1:
                sr["issues"].append(f"上游 AR {code} " + ("重号" if candidates else "未找到"))
                continue
            ar = candidates[0]
            origins[key].add(ar["d"])
            routes[ar["id"]].add(sr["d"])
            proposals.append((ar, sr, ref))

    # A conflicting legacy reference stays visible for correction; never pick a side silently.
    for sr in nodes.values():
        if sr["kind"] == "SR" and len(origins[sr["d"], sr["sub"], sr["code"]]) > 1:
            sr["conflict"] = "同一条 SR 的上游只能来自一个领域"
    for ar in nodes.values():
        if ar["kind"] != "AR":
            continue
        for link in ar["links"]:
            if len(origins[ar["dest"], link["sub"], link["code"]]) > 1:
                ar["conflict"] = "该 SR 已有其他领域的上游 AR"
                link["id"] = None
            elif link["id"]:
                linked.add((ar["id"], link["id"]))
    for ar, sr, ref in proposals:
        if len(routes[ar["id"]]) > 1:
            sr["conflict"] = f'{ar["code"]} 已关联其他下游领域'
            ar["conflict"] = "同一条 AR 只能关联一个下游领域"
            continue
        if sr.get("conflict"):
            continue
        edge = (ar["id"], sr["id"])
        if edge not in linked:
            linked.add(edge)
            ar["dest"] = sr["d"]
            ar["links"].append(dict(sub=sr["sub"], code=sr["code"], id=sr["id"]))
        resolved[sr["id"]].add(ref)
    for n in nodes.values():
        if n.get("conflict"):
            n["issues"].append(n["conflict"])
        if n["kind"] == "AR":
            for link in n["links"]:
                if link["id"]:
                    n["children"].append(link["id"])
                    nodes[link["id"]]["incoming"].append(n["id"])
    for sr in nodes.values():
        if sr["kind"] == "SR" and sr["d"] in sources:
            lines = []
            for ref in upstream_refs(sr["rawUpstream"]):
                if ref in resolved[sr["id"]]:
                    continue
                lines.append("|".join(v for v in ref if v))
            sr["pending"] = lines
            sr["upstream"] = "\n".join(lines + [reference(nodes[i]) for i in sr["incoming"]])
        sr.pop("rawUpstream", None)


def display_fields(raw, node):
    fields = unpack(raw)
    if node and "upstream" in node:
        fields[0] = node["upstream"]
    if node and node["kind"] == "AR" and node["links"]:
        fields[14:17] = downstream_fields(node["dest"], [(t["sub"], t["code"]) for t in node["links"]])
    return fields


def trace_rows(c, p):
    # Resolve against the entire project, independent of list filters and import order.
    nodes, local, by_domain = {}, {}, {}
    sql = """SELECT r.id,r.s,r.d,t.name, json_extract(fields,'$[17]'),
        json_extract(fields,'$[1]'),json_extract(fields,'$[2]'),
        json_extract(fields,'$[13]'),json_extract(fields,'$[14]'),
        json_extract(fields,'$[15]'),json_extract(fields,'$[16]'),json_extract(fields,'$[0]')
        FROM requirements r JOIN subsystems t ON t.id=r.s
        WHERE r.p=? AND json_extract(fields,'$[13]') IN ('IR','SR','AR') ORDER BY r.id"""
    for ident, sid, d, sub, parent_code, code, title, kind, dest, target_sub, number, upstream in c.exec_driver_sql(sql, (p,)):
        nodes[ident] = dict(id=ident, s=sid, d=d, sub=sub, code=code, title=title,
                            kind=kind, parentCode=parent_code, dest=dest, targetSub=target_sub,
                            number=number, rawUpstream=upstream, links=[], issues=[], children=[], incoming=[])
        if kind == "SR":
            local.setdefault((d, sub, code), []).append(ident)
        if kind in ("IR", "SR"):
            by_domain.setdefault((d, kind, code), []).append(ident)
    for a in nodes.values():
        if a["kind"] not in parent_types:
            continue
        def resolve(matches, label):
            if len(matches) == 1:
                return matches[0]
            a["issues"].append(label + (" 重号" if matches else " 未找到"))
        parent = None
        if a["parentCode"]:
            expected = parent_types[a["kind"]]
            parent = resolve(by_domain.get((a["d"], expected, a["parentCode"]), []),
                             f"父需求 {expected}")
        if parent:
            nodes[parent]["children"].append(a["id"])
            a["parent"] = parent
        if a["kind"] == "AR" and a["number"]:
            pairs = target_pairs(a["targetSub"], a["number"])
            for sub, code in pairs:
                label = "协同下游 SR" if len(pairs) == 1 else f"协同下游 SR {sub} / {code}"
                target = resolve(local.get((a["dest"], sub, code), []), label)
                a["links"].append(dict(sub=sub, code=code, id=target))
    upstream_links(nodes, local)
    return list(nodes.values())


@app.get("/api/trace")
def trace(p: int):
    with engine.connect() as c:
        return trace_rows(c, p)


@app.get("/api/rows/{ident}")
def detail(ident: int, p: int):
    with engine.connect() as c:
        c.exec_driver_sql("BEGIN")
        row = c.exec_driver_sql("SELECT * FROM requirements WHERE p=? AND id=?", (p, ident)).mappings().first()
        check(row, "需求已删除，请刷新", 404)
        node = next((n for n in trace_rows(c, p) if n["id"] == ident), None)
        return {**row, "fields": display_fields(row["fields"], node)}


def edit_links(c, p, ident, fields, sid, snapshot):
    """On explicit relinking, remove reverse declarations inside the same transaction."""
    q = c.exec_driver_sql
    before = {n["id"]: n for n in trace_rows(c, p)}
    node = before.get(ident)
    if not node:
        return fields
    raw = q("SELECT fields FROM requirements WHERE id=?", (ident,)).scalar()
    previous = unpack(raw)
    visible = display_fields(raw, node)
    source = node["kind"] == "AR" and node["d"] in targets
    sink = node["kind"] == "SR" and node["d"] in sources
    if not source and not sink:
        return fields
    pos = slice(14, 17) if source else slice(0, 1)
    check(snapshot is None or snapshot == visible[pos], "协同关系已更新，请刷新后重试", 409)
    if fields[13] == node["kind"] and fields[pos] == visible[pos] and (
        fields[1] == previous[1] and sid == node["s"]
    ):
        fields[pos] = previous[pos]
        return fields
    related = node["children"] if source else node["incoming"]
    for other_id in related:
        other = before[other_id]
        other_raw = q("SELECT fields FROM requirements WHERE id=?", (other_id,)).scalar()
        values = unpack(other_raw)
        if source:
            if other["d"] not in sources:
                continue
            # Keep unresolvable lines and the declarations of other ARs.
            keep = []
            for line in values[0].splitlines():
                refs = list(upstream_refs(line))
                if refs:
                    d, sub, code = refs[0]
                    if (not d or d == node["d"]) and (not sub or sub == node["sub"]) and code == node["code"]:
                        continue
                keep.append(line)
            values[0] = "\n".join(keep)
        elif values[14] == node["d"] and values[16]:
            keep = [pair for pair in target_pairs(values[15], values[16])
                    if pair != (node["sub"], node["code"])]
            values[14:17] = downstream_fields(values[14], keep)
        if values != unpack(other_raw):
            q("UPDATE requirements SET fields=?,rev=rev+1 WHERE id=?", (encode(values), other_id))
    return fields


@app.post("/api/rows")
def save(x: dict):
    check(x.get("d") in domains)
    with engine.begin() as c:
        c.exec_driver_sql("BEGIN IMMEDIATE")
        fields = validate(x.get("fields"), x["d"], project_names(c, x.get("p")))
        if x.get("id"):
            fields = encode(edit_links(c, x.get("p"), x["id"], unpack(fields),
                                       x.get("s"), x.get("linkSnapshot")))
        args = (x.get("s"), fields, x.get("p"), x["d"])
        if x.get("id"):
            result = c.exec_driver_sql(
                "UPDATE requirements SET s=?,fields=?,rev=rev+1 WHERE p=? AND d=? AND id=? AND rev=?",
                args + (x["id"], x.get("rev")),
            )
            check(result.rowcount, "记录已更新或删除，请刷新后重试", 409)
        else:
            result = c.exec_driver_sql(
                "INSERT INTO requirements(s,fields,p,d) VALUES(?,?,?,?)", args
            )
        ident = x.get("id") or result.lastrowid
        node = next((n for n in trace_rows(c, x["p"]) if n["id"] == ident), {})
        check(not node.get("conflict"), node.get("conflict", "协同关系冲突"))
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


def tree_page(c, p, matches, page, size):
    """Page by root, preserving all matching children even across page boundaries."""
    nodes = {n["id"]: n for n in trace_rows(c, p)}
    matched = set(matches)
    roots = [i for i in matches if nodes.get(i, {}).get("parent") not in matched]
    # Page complete local subtrees. Cross-domain AR links belong only in the trace.
    page_roots = roots[(page - 1) * size:page * size]
    groups = {}
    pending = list(page_roots)
    while pending:
        ident = pending.pop()
        node = nodes.get(ident)
        children = []
        if node and node["kind"] in ("IR", "SR"):
            children = [k for k in node["children"] if k in matched]
        groups[ident] = children
        pending.extend(children)
    page_ids = list(groups)
    records = {}
    for item in c.exec_driver_sql(
        """SELECT r.*,t.name AS sub FROM requirements r JOIN subsystems t ON t.id=r.s
           WHERE r.p=? AND r.id IN (SELECT value FROM json_each(?))""",
        (p, json.dumps(page_ids)),
    ).mappings():
        ident = item["id"]
        node = nodes.get(ident, {})
        row = dict(item)
        row["fields"] = display_fields(row["fields"], node)
        row["pending"] = node.get("pending", [])
        row["issues"] = node.get("issues", [])
        row["incoming"] = [
            {k: nodes[i][k] for k in ("id", "d", "sub", "code", "title")}
            for i in node.get("incoming", [])
        ]
        if node.get("kind") == "AR":
            row["targets"] = node["links"]
            row["targetId"] = node["links"][0]["id"] if len(node["links"]) == 1 else None
        row["parentId"] = node.get("parent")
        records[ident] = row
    for ident, children in groups.items():
        if children:
            records[ident]["children"] = [records[i] for i in children]
    return [records[i] for i in page_roots], len(roots)


def query(p, d, s=0, keyword="", pi="", ids=None, page=0, size=20, tree=False):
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
        c.exec_driver_sql("BEGIN")
        if tree:
            matches = c.exec_driver_sql("SELECT r.id" + where + " ORDER BY r.id DESC", tuple(args)).scalars().all()
            rows, groups = tree_page(c, p, matches, page, size)
            total = len(matches)
        else:
            total = c.exec_driver_sql("SELECT count(*)" + where, tuple(args)).scalar()
            sql = "SELECT r.*,t.name AS sub" + where + " ORDER BY r.id DESC"
            if page:
                sql += " LIMIT ? OFFSET ?"
                args.extend([size, (page - 1) * size])
            rows = [dict(a) for a in c.exec_driver_sql(sql, tuple(args)).mappings()]
            nodes = {n["id"]: n for n in trace_rows(c, p)}
            for a in rows:
                a["fields"] = display_fields(a["fields"], nodes.get(a["id"]))
            groups = total
        pis = [
            a[0]
            for a in c.exec_driver_sql(
                "SELECT DISTINCT json_extract(fields,'$[3]') FROM requirements WHERE p=? AND d=? ORDER BY 1",
                (p, d),
            )
            if a[0]
        ]
    return dict(rows=rows, total=total, groups=groups, pis=pis)


@app.get("/api/rows")
def listing(
    p: int,
    d: str,
    s: int = 0,
    keyword: str = "",
    pi: str = "",
    page: int = 1,
    size: int = 20,
    tree: bool = False,
):
    check(page > 0 and size in (10, 20, 50, 100))
    return query(p, d, s, keyword, pi, page=page, size=size, tree=tree)


@app.post("/api/export")
def export(x: dict):
    mode = x.get("mode")
    check(mode in ["template", "all", "filter", "selected"])
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    domain = x.get("d", "软件领域")
    check(domain in domains)
    excel_indices = orders[domain]
    ws.append([headers[i] for i in excel_indices])
    letters = {key: get_column_letter(col) for col, key in enumerate(excel_indices, 1)}
    notes = {
        18: "IR 留空。SR 可填本领域 IR 编号，AR 可填本领域 SR 编号。留空时独立显示。",
        1: "可选的协同信息，不参与树形分组。",
        14: "本领域层级为 IR → SR → AR。IR 不参与跨领域协同。",
        15: "仅 AR 可填。每条 AR 只选一个协同下游领域，可在该领域内关联多个 SR。",
        16: "共用一个子系统时只填一次。跨子系统用 Alt+Enter 换行，与协同下游SR编号逐行对应。",
        17: "多个协同下游SR编号用 Alt+Enter 换行，每行一个编号。每条 AR 只占一行。",
    }
    if domain in sources:
        notes[1] = ("SR 填写上游 AR，每行一个编号，或 领域|子系统|AR编号。"
                    "同一 SR 只允许一个来源领域：" + "、".join(sources[domain]))
    for key, note in notes.items():
        if key in letters:
            ws[letters[key] + "1"].comment = Comment(note, "AXIOM")
    dropdowns = [(letters[14], ["IR", "SR", "AR"])]
    if 15 in letters:
        dropdowns.append((letters[15], targets.get(domain, []) + ["不涉及"]))
    for col, options in dropdowns:
        rule = DataValidation(type="list", formula1='"' + ",".join(options) + '"',
                              allow_blank=True, showErrorMessage=True, error="请从下拉列表中单选")
        ws.add_data_validation(rule)
        rule.add(f"{col}2:{col}5001")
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
            for colidx in range(1, len(excel_indices) + 1):
                cell = ws.cell(rownum, colidx)
                cell.data_type = "s"
                cell.alignment = Alignment(wrap_text=True, vertical="center")
    widths = {1:24, 3:38, 4:14, 6:48, 7:12, 8:24, 10:24, 12:40, 13:40, 14:14, 15:22, 16:24, 17:26}
    for i, key in enumerate(excel_indices, 1):
        col = ws.column_dimensions[get_column_letter(i)]
        col.width = widths.get(key, 20)
        col.number_format = "@"
        h = ws.cell(1, i)
        h.fill = PatternFill("solid", fgColor="1558C6")
        h.font = Font(bold=True, color="FFFFFF")
    ws.freeze_panes = get_column_letter(excel_indices.index(2) + 2) + "2"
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
        rows = ws.iter_rows(max_col=len(column_order) + 1, max_row=5002)
        head = [v.value for v in next(rows)]
        excel_indices = orders[d]
        expected = [headers[i] for i in excel_indices]
        if head == legacy_headers + [None]:
            excel_indices = legacy_order
        elif d in upstream_only and head == [headers[i] for i in column_order] + [None]:
            # Accept the preceding release's exact 18-column layout.
            excel_indices = column_order
        else:
            check("领域" not in head, "旧表包含「领域」，请下载当前领域的新版模板")
            check(head[:len(expected)] == expected and not any(head[len(expected):]),
                  f"表头与{d}模板不一致，请使用当前页签的 {len(expected)} 列模板")
        with engine.begin() as c:
            c.exec_driver_sql("BEGIN IMMEDIATE")
            names = project_names(c, p)
            lines = []
            warnings = []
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
                    check(not any(vals[len(excel_indices):]), f"超出 {len(excel_indices)} 列")
                    name = vals[0].strip()
                    check(name in names, "子系统为空或未关联到当前项目")
                    fields = [""] * (len(headers) - 1)
                    for index, value in zip(excel_indices[1:], vals[1:]):
                        fields[index - 1] = value
                    valid.append((p, names[name], d, validate(fields, d, names)))
                    lines.append(n)
                except HTTPException as e:
                    errors.append(f"第 {n} 行：{e.detail}")
            if valid:
                imported = {}
                for line, args in zip(lines, valid):
                    ident = c.exec_driver_sql(
                        "INSERT INTO requirements(p,s,d,fields) VALUES(?,?,?,?)", args
                    ).lastrowid
                    imported[ident] = line
                graph = trace_rows(c, p)
                rejected = [n for n in graph if n["id"] in imported and n.get("conflict")]
                for node in rejected:
                    line = imported.pop(node["id"])
                    errors.append(f"第 {line} 行：{node['conflict']}")
                    c.exec_driver_sql("DELETE FROM requirements WHERE id=?", (node["id"],))
                if rejected:
                    graph = trace_rows(c, p)
                for node in graph:
                    if node["id"] in imported and node["issues"]:
                        line = imported[node["id"]]
                        warnings.append(f"第 {line} 行已导入，待关联：" + "、".join(node["issues"]))
        wb.close()
    except (HTTPException, IntegrityError):
        raise
    except Exception as e:
        import logging

        logging.exception("Import failed")
        raise HTTPException(400, "导入已回滚，请检查工作簿格式和数据库状态") from e
    return {"count": len(imported) if valid else 0, "errors": errors, "warnings": warnings}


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
