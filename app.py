import os, re, io, copy, json, time, uuid, shutil, secrets, subprocess, tempfile
from functools import wraps
from pathlib import Path
import openpyxl, docx
from docx.oxml.ns import qn
from flask import Flask, request, session, redirect, abort, send_file, render_template_string

ADMIN_USER = "admin"
ADMIN_PASSWORD = "123456"  # change before using real student data
SOFFICE = os.environ.get("SOFFICE") or shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"
DATA = Path(__file__).parent / "data"; DATA.mkdir(exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(32)
app.config.update(MAX_CONTENT_LENGTH=20*1024*1024, SESSION_COOKIE_SAMESITE="Lax",
                  SESSION_COOKIE_SECURE=os.environ.get("HTTPS") == "1")

def load(name):
    p = DATA / name
    return json.loads(p.read_text("utf-8")) if p.exists() else {}

def save(name, value):
    tmp = DATA / (name + ".tmp")
    tmp.write_text(json.dumps(value), "utf-8"); tmp.replace(DATA / name)

def norm(v):
    if isinstance(v, float) and v.is_integer(): v = int(v)
    return re.sub(r"\s", "", str(v or "")).upper()

def num(v):  # Excel may drop the leading zero of a DEB ID
    return norm(v).lstrip("0")

PAGE = """<!doctype html><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>{{title}}</title><style>
body{font:16px system-ui;margin:0;background:#f2f7f4;color:#10231a}
main{max-width:640px;margin:32px auto;padding:24px;background:#fff;border-radius:12px}
input,select,button{font:inherit;padding:10px;margin:4px 0 12px;width:100%;box-sizing:border-box}
button{background:#0b6b3a;color:#fff;border:0;border-radius:8px;cursor:pointer}a{color:#0b6b3a}
</style><main><h2>{{title}}</h2>{% if msg %}<p><b>{{msg}}</b></p>{% endif %}""" 

def page(title, body, msg="", **kw):
    session.setdefault("csrf", secrets.token_hex(16))
    return render_template_string(PAGE + body + "</main>", title=title, msg=msg, csrf=session["csrf"], **kw)

@app.before_request
def csrf_check():
    if request.method == "POST" and (not session.get("csrf") or request.form.get("csrf") != session["csrf"]):
        abort(400, "Form expired. Reload the page and try again.")

@app.after_request
def no_cache(r):
    r.headers["Cache-Control"] = "no-store"
    return r

fails = {}
def locked():
    fails[request.remote_addr] = [t for t in fails.get(request.remote_addr, []) if time.time()-t < 900]
    return len(fails[request.remote_addr]) >= 8

def need(role):
    def deco(f):
        @wraps(f)
        def inner(*a, **k):
            return f(*a, **k) if session.get("role") == role else redirect(f"/{role}/login")
        return inner
    return deco

HIDDEN = "<input type=hidden name=csrf value='{{csrf}}'>"

@app.route("/")
def home():
    return redirect("/student/login")

@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    msg = ""
    if request.method == "POST":
        f = request.form
        if locked(): msg = "Too many attempts. Try again in 15 minutes."
        elif secrets.compare_digest(f["user"].strip().lower().encode(), ADMIN_USER.encode()) & secrets.compare_digest(f["password"].strip().encode(), ADMIN_PASSWORD.encode()):
            session.clear(); session["role"] = "admin"
            return redirect("/admin")
        else:
            fails[request.remote_addr].append(time.time()); msg = "Wrong username or password."
    return page("Admin login", "<form method=post>"+HIDDEN+"<label>Username<input name=user required></label><label>Password<input type=password name=password required></label><button>Log in</button></form>", msg)

def import_students(file):
    fid = uuid.uuid4().hex
    (DATA / "excel").mkdir(exist_ok=True)
    path = DATA / "excel" / (fid + ".xlsx")
    file.save(path); file.stream.seek(0)
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    head = [re.sub(r"[^a-z]", "", str(h).lower()) for h in next(rows)]
    cols = {"fac": "facultyno", "enr": "enrolno", "deb": "debid", "name": "nameofthestudents"}
    missing = [v for v in cols.values() if v not in head]
    if missing: raise ValueError("Excel columns not found: " + ", ".join(missing))
    students, n = load("students.json"), 0
    for r in rows:
        s = {k: r[head.index(v)] for k, v in cols.items()}
        if s["fac"] and s["enr"] and s["deb"]:
            students[norm(s["fac"])] = {"enr": norm(s["enr"]), "deb": num(s["deb"]), "name": str(s["name"] or ""), "file": fid}
            n += 1
    save("students.json", students)
    files = load("excel.json")
    files[fid] = {"name": file.filename, "date": time.strftime("%d-%m-%Y %H:%M")}
    save("excel.json", files)
    return f"{n} students imported."

def text(el):
    return "\n".join("".join(t.text or "" for t in p.iter(qn("w:t"))) for p in el.iter(qn("w:p")))

def convert(folder, files, fmt):
    subprocess.run([SOFFICE, "--headless", "--convert-to", fmt, "--outdir", str(folder), *map(str, files)],
                   check=True, timeout=240, capture_output=True)

def import_results(file, course, sem, year):
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        src = td / ("source" + Path(file.filename).suffix.lower())
        file.save(src)
        if src.suffix == ".doc": convert(td, [src], "docx")
        data = (td / "source.docx").read_bytes()
        kids = [c for c in docx.Document(io.BytesIO(data)).element.body if c.tag != qn("w:sectPr")]
        tables = [i for i, c in enumerate(kids) if c.tag == qn("w:tbl") and re.search(r"Faculty\s*No", text(c))]
        if not tables: raise ValueError("No student result tables found in the Word file.")
        header = list(range(tables[0]))
        footer = []
        start = next((i for i, c in enumerate(kids) if i > tables[0] and "Processed by" in text(c)), None)
        if start is not None:
            for i in range(start, min(start+8, len(kids))):
                if kids[i].tag == qn("w:tbl"): break
                footer.append(i)
                if "Centre for Distance" in text(kids[i]): break
        found, parts = [], []
        for n, t in enumerate(tables):
            block = text(kids[t])
            fac = re.search(r"Faculty\s*No\s*\.?\s*:\s*([^\n]+)", block)
            enr = re.search(r"Enrol+ment\s*No\s*\.?\s*:\s*([^\n]+)", block)
            if not (fac and enr): raise ValueError(f"Table {n+1}: faculty or enrolment number is missing.")
            d = docx.Document(io.BytesIO(data))
            body = d.element.body
            all_kids = [c for c in body if c.tag != qn("w:sectPr")]
            keep = set(header + [t] + footer)
            for i, c in enumerate(all_kids):
                if i not in keep: body.remove(c)
            for br in list(body.iter(qn("w:br"))):
                if br.get(qn("w:type")) == "page": br.getparent().remove(br)
            for tag in ("w:pageBreakBefore", "w:lastRenderedPageBreak"):
                for x in list(body.iter(qn(tag))): x.getparent().remove(x)
            for p in body.findall(qn("w:p")):
                for x in p.findall(qn("w:pPr") + "/" + qn("w:sectPr")): x.getparent().remove(x)
            part = td / f"{n}.docx"; d.save(part); parts.append(part)
            found.append({"fac": norm(fac[1]), "enr": norm(enr[1])})
        convert(td, parts, "pdf")
        rid = uuid.uuid4().hex
        out = DATA / rid; out.mkdir()
        shutil.copy(src, out / ("original" + src.suffix))
        for n in range(len(parts)): shutil.move(str(td / f"{n}.pdf"), out / f"{n}.pdf")
    results = load("results.json")
    for old, r in list(results.items()):
        if (r["course"], r["sem"], r.get("session", "")) == (course, sem, year):
            shutil.rmtree(DATA / old, ignore_errors=True); del results[old]
    results[rid] = {"course": course, "sem": sem, "session": year, "rows": found, "name": file.filename}
    save("results.json", results)
    students = load("students.json")
    bad = [x["fac"] for x in found if students.get(x["fac"], {}).get("enr") != x["enr"]]
    return f"{len(found)} results published." + (" Not matching the Excel data: " + ", ".join(bad) if bad else "")

@app.route("/admin", methods=["GET", "POST"])
@need("admin")
def admin():
    msg = ""
    if request.method == "POST":
        try:
            f, form = request.files.get("file"), request.form
            if form["action"] == "delete":
                results = load("results.json")
                if results.pop(form["id"], None):
                    save("results.json", results); shutil.rmtree(DATA / form["id"], ignore_errors=True)
                    msg = "Result deleted."
            elif form["action"] == "delete_excel":
                files = load("excel.json")
                if files.pop(form["id"], None):
                    save("students.json", {k: v for k, v in load("students.json").items() if v.get("file") != form["id"]})
                    save("excel.json", files); (DATA / "excel" / (form["id"] + ".xlsx")).unlink(missing_ok=True)
                    msg = "Excel file and its student records deleted."
            elif form["action"] == "students":
                if not f or not f.filename.lower().endswith(".xlsx"): raise ValueError("Choose an .xlsx file.")
                msg = import_students(f)
            else:
                if not f or not f.filename.lower().endswith((".doc", ".docx")): raise ValueError("Choose a Word file.")
                course = " ".join(form["course"].split()).upper()
                year = "".join(form["year"].split())
                if not re.fullmatch(r"20\d\d-(20)?\d\d", year): raise ValueError("Enter the session like 2025-2026.")
                msg = import_results(f, course, form["sem"], year)
        except ValueError as e: msg = str(e)
        except Exception:
            app.logger.exception("upload failed"); msg = "Upload failed. Check the file and that LibreOffice is installed."
    body = ("<h3>1. Student details (Excel)</h3><form method=post enctype=multipart/form-data>" + HIDDEN +
      "<input type=file name=file accept=.xlsx required><button name=action value=students>Upload students</button></form>"
      "{% for id,x in excel.items() %}<form method=post onsubmit=\"return confirm('Delete this file and its students?')\">" + HIDDEN +
      "<input type=hidden name=id value='{{id}}'><a href='/admin/file/{{id}}'>{{x.name}}</a> ({{x.date}})<button name=action value=delete_excel>Delete</button></form>{% endfor %}"
      "<h3>2. Results (Word)</h3><form method=post enctype=multipart/form-data>" + HIDDEN +
      "<label>Course<input name=course value=MLIS required></label><label>Semester<select name=sem>{% for n in range(1,9) %}<option>{{n}}</option>{% endfor %}</select></label>"
      "<label>Session<input name=year placeholder=2025-2026 required></label>"
      "<input type=file name=file accept=.doc,.docx required><button name=action value=results>Upload results</button></form>"
      "<h3>Published</h3>{% for id,r in results.items() %}<form method=post onsubmit=\"return confirm('Delete this result and its file?')\">" + HIDDEN +
      "<input type=hidden name=id value='{{id}}'>{{r.course}}, semester {{r.sem}}, {{r.session}} ({{r.rows|length}} students) <a href='/admin/file/{{id}}'>{{r.name or 'file'}}</a><button name=action value=delete>Delete</button></form>{% else %}<p>Nothing yet.</p>{% endfor %}<a href=/logout>Log out</a>")
    return page("Admin: upload results", body, msg, results=load("results.json"), excel=load("excel.json"))

@app.route("/admin/file/<fid>")
@need("admin")
def admin_file(fid):
    if fid in load("excel.json"):
        return send_file(DATA / "excel" / (fid + ".xlsx"), as_attachment=True)
    if fid in load("results.json"):
        for p in (DATA / fid).glob("original.*"):
            return send_file(p, as_attachment=True)
    abort(404)

@app.route("/student/login", methods=["GET", "POST"])
def student_login():
    msg = ""
    if request.method == "POST":
        f = request.form
        s = load("students.json").get(norm(f["fac"]))
        if locked(): msg = "Too many attempts. Try again in 15 minutes."
        elif s and s["enr"] == norm(f["enr"]) and s["deb"] == num(f["deb"]):
            session.clear(); session.update(role="student", fac=norm(f["fac"]))
            return redirect("/student")
        else:
            fails[request.remote_addr].append(time.time()); msg = "Details do not match our records."
    return page("Student result login", "<form method=post>"+HIDDEN+"<label>Enrolment number<input name=enr required></label><label>Faculty number<input name=fac required></label><label>DEB ID<input name=deb required inputmode=numeric></label><button>View result</button></form>", msg)

def mine():
    s = load("students.json").get(session["fac"])
    out = []
    for rid, r in load("results.json").items():
        for i, x in enumerate(r["rows"]):
            if s and x["fac"] == session["fac"] and x["enr"] == s["enr"]:
                out.append((rid, i, r["course"], r["sem"], r.get("session", "")))
    return s, out

@app.route("/student")
@need("student")
def student():
    s, out = mine()
    return page("Your results", "<p>{{s.name if s else ''}}</p>{% for id,i,c,n,y in out %}<p><a href='/student/result/{{id}}/{{i}}' target=_blank>{{c}}, semester {{n}}, {{y}}: view result</a></p>{% else %}<p>Your result has not been uploaded yet.</p>{% endfor %}<a href=/logout>Log out</a>", s=s, out=out)

@app.route("/student/result/<rid>/<int:i>")
@need("student")
def result(rid, i):
    if not any(o[:2] == (rid, i) for o in mine()[1]): abort(404)
    return send_file(DATA / rid / f"{i}.pdf", mimetype="application/pdf")

@app.route("/logout")
def logout():
    session.clear()
    return redirect("/")

if __name__ == "__main__":
    from waitress import serve
    print("Student: http://localhost:8000/student/login\nAdmin:   http://localhost:8000/admin/login")
    serve(app, host="127.0.0.1", port=8000, threads=1)
