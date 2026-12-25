import os, re, io, copy, json, time, uuid, shutil, secrets, subprocess, tempfile
from functools import wraps
from pathlib import Path
import openpyxl, pdfplumber, pypdfium2
from PIL import Image
from werkzeug.utils import secure_filename
from flask import Flask, request, session, redirect, abort, send_file, render_template_string

ADMIN_USER = "admin"
ADMIN_PASSWORD = "123456"  # change before using real student data
BASE = Path(__file__).resolve().parent  # uploaded Excel and PDF files are saved here
if not (BASE / ".gitignore").exists():
    (BASE / ".gitignore").write_text("*.pdf\n*.xlsx\ndata/\n")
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

def read_students(path):
    """Read every sheet of the Excel file; the sheet name is the course."""
    cols = {"fac": "facultyno", "enr": "enrolno", "deb": "debid", "name": "nameofthestudents"}
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    found = []
    for ws in book.worksheets:
        head = None
        for r in ws.iter_rows(values_only=True):
            if head is None:
                if not any(v not in (None, "") for v in r): continue
                clean = [re.sub(r"[^a-z]", "", str(v).lower()) for v in r]
                if "facultyno" in clean:
                    missing = [v for v in cols.values() if v not in clean]
                    if missing: raise ValueError(f"Sheet {ws.title}: column missing: " + ", ".join(missing))
                    head = clean
                continue
            x = {k: r[head.index(v)] if head.index(v) < len(r) else None for k, v in cols.items()}
            if x["fac"] and x["enr"] and x["deb"]: found.append(dict(x, course=ws.title.strip()))
        if head is None and (ws.max_row or 0) > 1: raise ValueError(f"Sheet {ws.title}: no Faculty No column.")
    book.close()
    return found

def import_students(file, admission):
    fid = uuid.uuid4().hex
    stored = stored_name(file.filename, fid, ".xlsx")
    path = BASE / stored
    file.save(path)
    try:
        rows = read_students(path)
        if not rows: raise ValueError("No students found in the Excel file.")
        files = load("excel.json")
        old = [k for k, v in files.items() if v.get("session") == admission]
        students = {k: v for k, v in load("students.json").items() if v.get("file") not in old}
        for x in rows:
            fac = norm(x["fac"])
            if fac in students: raise ValueError(f"Faculty number {fac} appears twice. Nothing was changed.")
            students[fac] = {"enr": norm(x["enr"]), "deb": num(x["deb"]), "name": str(x["name"] or ""),
                             "course": x["course"], "session": admission, "file": fid}
    except Exception:
        path.unlink(missing_ok=True)
        raise
    for k in old: remove_upload(files.pop(k))
    files[fid] = {"name": file.filename, "stored": stored, "session": admission, "date": time.strftime("%d-%m-%Y %H:%M")}
    save("students.json", students); save("excel.json", files)
    return f"{len(rows)} students imported for {admission}."

def stored_name(filename, fid, ext):
    return (Path(secure_filename(filename)).stem or "upload") + "_" + fid[:8] + ext

def remove_upload(entry):
    if entry.get("stored"): (BASE / entry["stored"]).unlink(missing_ok=True)

def squash(t):
    return re.sub(r"\s", "", t).lower()

def student_areas(page):
    """For each student: the page heading, own table and signature lines, as (top, bottom) strips."""
    lines = page.extract_text_lines()
    starts = [i for i, l in enumerate(lines) if re.search(r"nameof(the)?candidate", squash(l["text"]))]
    ends = []
    for n, i in enumerate(starts):
        limit = starts[n+1] if n+1 < len(starts) else len(lines)
        end = next((j for j in range(i, limit) if re.match(r"\W*Result\b", lines[j]["text"])), None)
        if end is None: raise ValueError("A student's table has no Result line on the same page.")
        ends.append(end)
    numbers = squash(page.extract_text() or "").count("facultyno")
    if numbers != len(starts):
        raise ValueError(f"Page {page.page_number}: found {len(starts)} 'Name of the Candidate' and {numbers} 'Faculty No'. "
                         "Each student needs both, with the whole table on one page.")
    if not starts: return []
    sign = next((l["top"] for l in lines[ends[-1]+1:] if "processedby" in squash(l["text"])), None)
    areas = []
    for i, j in zip(starts, ends):
        strips = [(0, lines[starts[0]]["top"] - 3),
                  (lines[i]["top"] - 3, lines[j]["bottom"] + 4)]
        if sign is not None: strips.append((sign - 20, page.height))
        areas.append((strips, "\n".join(l["text"] for l in lines[i:j+1])))
    return areas

def import_results(file, course, sem, year):
    rid = uuid.uuid4().hex
    out = DATA / rid; out.mkdir()
    stored = stored_name(file.filename, rid, ".pdf")
    try:
        file.save(BASE / stored)
        found, scale = [], 2.5
        pdf = pypdfium2.PdfDocument(str(BASE / stored))
        with pdfplumber.open(BASE / stored) as doc:
            for p, page in enumerate(doc.pages):
                areas = student_areas(page)
                if not areas: continue
                # Saved as pictures, so no hidden text of another student remains
                image = pdf[p].render(scale=scale).to_pil().convert("RGB")
                for strips, body in areas:
                    fac = re.search(r"Faculty\s*No\s*\.?\s*:\s*(\S+)", body)
                    enr = re.search(r"Enrol+ment\s*No\s*\.?\s*:\s*(\S+)", body)
                    if not (fac and enr): raise ValueError(f"Page {p+1}: faculty or enrolment number is missing.")
                    cuts = [image.crop((0, int(max(t, 0)*scale), image.width, int(b*scale))) for t, b in strips]
                    sheet = Image.new("RGB", (image.width, sum(c.height for c in cuts)), "white")
                    y = 0
                    for c in cuts:
                        sheet.paste(c, (0, y)); y += c.height
                    sheet.save(out / f"{len(found)}.pdf", resolution=72*scale)
                    found.append({"fac": norm(fac[1]), "enr": norm(enr[1])})
        pdf.close()
        if not found: raise ValueError("No students found. Upload a text PDF, not a scanned one.")
    except Exception:
        shutil.rmtree(out, ignore_errors=True); (BASE / stored).unlink(missing_ok=True)
        raise
    results = load("results.json")
    for old, r in list(results.items()):
        if (r["course"], r["sem"], r.get("session", "")) == (course, sem, year):
            shutil.rmtree(DATA / old, ignore_errors=True); remove_upload(r); del results[old]
    results[rid] = {"course": course, "sem": sem, "session": year, "rows": found, "name": file.filename, "stored": stored}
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
                old = results.pop(form["id"], None)
                if old:
                    remove_upload(old)
                    save("results.json", results); shutil.rmtree(DATA / form["id"], ignore_errors=True)
                    msg = "Result deleted."
            elif form["action"] == "delete_excel":
                files = load("excel.json")
                old = files.pop(form["id"], None)
                if old:
                    remove_upload(old)
                    save("students.json", {k: v for k, v in load("students.json").items() if v.get("file") != form["id"]})
                    save("excel.json", files)
                    msg = "Excel file and its student records deleted."
            elif form["action"] == "students":
                if not f or not f.filename.lower().endswith(".xlsx"): raise ValueError("Choose an .xlsx file.")
                admission = " ".join(form["admission"].split()).upper()
                if not admission: raise ValueError("Enter the admission session.")
                msg = import_students(f, admission)
            else:
                if not f or not f.filename.lower().endswith(".pdf"): raise ValueError("Choose a PDF file.")
                course = " ".join(form["course"].split()).upper()
                year = "".join(form["year"].split())
                if not re.fullmatch(r"20\d\d-(20)?\d\d", year): raise ValueError("Enter the session like 2025-2026.")
                msg = import_results(f, course, form["sem"], year)
        except ValueError as e: msg = str(e)
        except Exception:
            app.logger.exception("upload failed"); msg = "Upload failed. Check the file and see the terminal for details."
    body = ("<h3>1. Student details (Excel, one sheet per course)</h3><form method=post enctype=multipart/form-data>" + HIDDEN +
      "<input name=admission list=adm placeholder='Admission session' required><datalist id=adm><option value='2025-26'><option value='January 2026'></datalist>"
      "<input type=file name=file accept=.xlsx required><button name=action value=students>Upload students</button></form>"
      "<h3>2. Results (PDF)</h3><form method=post enctype=multipart/form-data>" + HIDDEN +
      "<label>Course<input name=course value=MLIS required></label><label>Semester<select name=sem>{% for n in range(1,9) %}<option>{{n}}</option>{% endfor %}</select></label>"
      "<label>Exam session<input name=year placeholder=2025-2026 required></label>"
      "<input type=file name=file accept=.pdf required><button name=action value=results>Upload results</button></form>"
      "<hr><h3>Uploaded files</h3>"
      "{% for id,x in excel.items() %}<form method=post onsubmit=\"return confirm('Delete this file and its students?')\">" + HIDDEN +
      "<input type=hidden name=id value='{{id}}'>Excel: <a href='/admin/file/{{id}}'>{{x.name}}</a> ({{x.session}}, {{x.date}})<button name=action value=delete_excel>Delete</button></form>{% endfor %}"
      "{% for id,r in results.items() %}<form method=post onsubmit=\"return confirm('Delete this result and its file?')\">" + HIDDEN +
      "<input type=hidden name=id value='{{id}}'>Result: <a href='/admin/file/{{id}}'>{{r.name or 'file'}}</a> ({{r.course}}, semester {{r.sem}}, {{r.session}}, {{r.rows|length}} students)<button name=action value=delete>Delete</button></form>{% endfor %}"
      "{% if not excel and not results %}<p>No files yet.</p>{% endif %}<a href=/logout>Log out</a>")
    return page("Admin: upload results", body, msg, results=load("results.json"), excel=load("excel.json"))

@app.route("/admin/file/<fid>")
@need("admin")
def admin_file(fid):
    entry = load("excel.json").get(fid) or load("results.json").get(fid)
    if entry and entry.get("stored"):
        return send_file(BASE / entry["stored"], as_attachment=True)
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
    return page("Your results", "<p>{{s.name if s else ''}}{% if s and s.course %}: {{s.course}}, admission {{s.session}}{% endif %}</p>{% for id,i,c,n,y in out %}<p><a href='/student/result/{{id}}/{{i}}' target=_blank>{{c}}, semester {{n}}, {{y}}: view result</a></p>{% else %}<p>Your result has not been uploaded yet.</p>{% endfor %}<a href=/logout>Log out</a>", s=s, out=out)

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
