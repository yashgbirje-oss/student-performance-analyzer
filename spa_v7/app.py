from flask import Flask, render_template, request, jsonify
import pandas as pd
import os
import analysis
import json
import time
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

app = Flask(__name__)

BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(os.path.join(BASE_DIR, "static", "graphs"), exist_ok=True)


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    file     = request.files["file"]
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], file.filename)
    file.save(filepath)
    stats = analysis.generate_graphs(filepath)
    return render_template("dashboard.html", stats=stats, ts=int(time.time()))


@app.route("/compare", methods=["POST"])
def compare():
    file1 = request.files.get("file1")
    file2 = request.files.get("file2")
    if not file1 or not file2:
        return "Both files are required", 400
    path1 = os.path.join(app.config["UPLOAD_FOLDER"], "cmp1_" + file1.filename)
    path2 = os.path.join(app.config["UPLOAD_FOLDER"], "cmp2_" + file2.filename)
    file1.save(path1)
    file2.save(path2)
    stats1 = analysis.generate_graphs(path1, suffix="_cmp1")
    stats2 = analysis.generate_graphs(path2, suffix="_cmp2")
    return render_template(
        "compare.html",
        stats1=stats1, label1=file1.filename,
        stats2=stats2, label2=file2.filename,
        ts=int(time.time())
    )


@app.route("/send-email", methods=["POST"])
def send_email():
    data        = request.get_json()
    recipient   = data.get("email", "").strip()
    smtp_user   = data.get("smtp_user", "").strip()
    smtp_pass   = data.get("smtp_pass", "").strip()
    at_risk     = data.get("at_risk", [])
    class_label = data.get("class_label", "Your Class")

    if not recipient or not smtp_user or not smtp_pass:
        return jsonify({"success": False, "error": "Email, SMTP user and app-password are required."}), 400

    try:
        rows = "".join(
            f"<tr style='border-bottom:1px solid #1e2a44'>"
            f"<td style='padding:8px 12px'>{s['name']}</td>"
            f"<td style='padding:8px 12px;color:#e2e8f0'>{s['total']}</td>"
            f"<td style='padding:8px 12px;color:#e2e8f0'>{s.get('attendance','N/A')}</td>"
            f"<td style='padding:8px 12px;color:#f87171'>{s['reason']}</td>"
            f"</tr>"
            for s in at_risk
        )
        html_body = f"""
<div style="font-family:sans-serif;background:#0a0e1a;color:#e2e8f0;padding:32px;border-radius:12px;max-width:680px">
  <h2 style="color:#4f8ef7;margin-bottom:8px">&#9888;&#65039; At-Risk Student Alert</h2>
  <p style="color:#64748b;margin-bottom:24px">Class: <strong style="color:#e2e8f0">{class_label}</strong> — {len(at_risk)} student(s) require immediate attention.</p>
  <table style="width:100%;border-collapse:collapse;background:#141c30;border-radius:10px;overflow:hidden">
    <thead>
      <tr style="background:#0f1526">
        <th style="padding:10px 12px;text-align:left;color:#4f8ef7">Name</th>
        <th style="padding:10px 12px;text-align:left;color:#4f8ef7">Total</th>
        <th style="padding:10px 12px;text-align:left;color:#4f8ef7">SGPI / Attendance</th>
        <th style="padding:10px 12px;text-align:left;color:#4f8ef7">Risk Reason</th>
      </tr>
    </thead>
    <tbody>{rows}</tbody>
  </table>
  <p style="margin-top:24px;font-size:13px;color:#64748b">Sent by Student Performance Analyzer</p>
</div>"""

        msg            = MIMEMultipart("alternative")
        msg["Subject"] = f"At-Risk Alert — {len(at_risk)} Students Need Attention"
        msg["From"]    = smtp_user
        msg["To"]      = recipient
        msg.attach(MIMEText(html_body, "html"))

        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(smtp_user, smtp_pass)
            server.sendmail(smtp_user, recipient, msg.as_string())

        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/report-card/<student_name>")
def report_card(student_name):
    files = [f for f in os.listdir(app.config["UPLOAD_FOLDER"]) if not f.startswith("cmp")]
    if not files:
        return "No data file found. Please upload a file first.", 404

    latest   = max(files, key=lambda f: os.path.getmtime(os.path.join(app.config["UPLOAD_FOLDER"], f)))
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], latest)

    # ── Complex university result sheet format ────────────────────
    if analysis._is_complex_format(filepath):
        students, subject_map, max_marks_map = analysis._parse_complex_excel(filepath)
        if not students:
            return "Could not parse data file.", 500

        match = next((s for s in students if s["name"].lower() == student_name.lower()), None)
        if not match:
            return f"Student '{student_name}' not found.", 404

        all_totals = sorted([s["total"] for s in students if s["total"] is not None], reverse=True)
        avg_total  = round(sum(all_totals) / len(all_totals), 1) if all_totals else None
        class_rank = (all_totals.index(match["total"]) + 1) if match["total"] in all_totals else None

        subjects_detail = []
        for sub in subject_map:
            mark = match.get(sub)
            if mark is None:
                continue
            all_marks = [s[sub] for s in students if s.get(sub) is not None]
            avg       = round(sum(all_marks) / len(all_marks), 1) if all_marks else 0
            rank      = sorted(all_marks, reverse=True).index(mark) + 1 if mark in all_marks else None
            max_poss  = max_marks_map.get(sub, 100)
            pct       = round(mark / max_poss * 100) if max_poss else 0
            subjects_detail.append({
                "name": sub, "mark": mark, "avg": avg,
                "rank": rank, "max": max_poss, "pct": pct
            })

        student_card = {
            "name":       match["name"],
            "total":      match["total"],
            "attendance": match["sgpi"],
            "grade":      match["result"],
            "class_rank": class_rank,
            "total_stu":  len(students),
            "avg_total":  avg_total,
            "subjects":   subjects_detail,
            "pass":       match["result"] == "P",
        }
        return render_template("report_card.html", student=student_card,
                               ts=int(time.time()), is_complex=True)

    # ── Simple flat format ─────────────────────────────────────────
    try:
        data = pd.read_excel(filepath)
        data.dropna(inplace=True)
    except Exception:
        return "Could not read data file.", 500

    if "Name" not in data.columns:
        return "Dataset must have a 'Name' column.", 400

    row = data[data["Name"].astype(str) == student_name]
    if row.empty:
        return f"Student '{student_name}' not found.", 404

    row          = row.iloc[0]
    exclude      = {"Total", "Attendance (%)", "Name", "Grade", "Roll No", "Roll", "Rank"}
    num_cols     = [c for c in data.select_dtypes(include="number").columns if c not in exclude]
    subject_cols = [c for c in num_cols if any(x in c.lower() for x in ["subject", "sub", "marks"])]
    if not subject_cols:
        subject_cols = num_cols[:3]

    subjects = []
    for sub in subject_cols:
        if sub in row.index:
            mark = int(row[sub])
            avg  = round(float(data[sub].mean()), 1)
            rank = int(data[sub].rank(ascending=False)[row.name])
            pct  = round(mark / 100 * 100)
            subjects.append({"name": sub, "mark": mark, "avg": avg, "rank": rank, "max": 100, "pct": pct})

    total      = int(row["Total"])            if "Total"          in row.index else None
    attendance = float(row["Attendance (%)"])  if "Attendance (%)" in row.index else None
    grade      = str(row["Grade"])             if "Grade"          in row.index else None
    class_rank = int(data["Total"].rank(ascending=False)[row.name]) if "Total" in data.columns else None
    total_stu  = len(data)
    avg_total  = round(float(data["Total"].mean()), 1) if "Total" in data.columns else None

    student_card = {
        "name": str(row["Name"]), "total": total, "attendance": attendance,
        "grade": grade, "class_rank": class_rank, "total_stu": total_stu,
        "avg_total": avg_total, "subjects": subjects,
        "pass": total is not None and total >= 40,
    }
    return render_template("report_card.html", student=student_card,
                           ts=int(time.time()), is_complex=False)


@app.route("/api/students")
def api_students():
    files = [f for f in os.listdir(app.config["UPLOAD_FOLDER"]) if not f.startswith("cmp")]
    if not files:
        return jsonify([])
    latest   = max(files, key=lambda f: os.path.getmtime(os.path.join(app.config["UPLOAD_FOLDER"], f)))
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], latest)
    try:
        if analysis._is_complex_format(filepath):
            students, _, _ = analysis._parse_complex_excel(filepath)
            return jsonify([s["name"] for s in students])
        else:
            data = pd.read_excel(filepath)
            data.dropna(inplace=True)
            if "Name" in data.columns:
                return jsonify(data["Name"].astype(str).tolist())
    except Exception:
        pass
    return jsonify([])


if __name__ == "__main__":
    app.run(debug=True)
