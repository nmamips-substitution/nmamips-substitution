import re
from datetime import date
from io import BytesIO

import pdfplumber
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet

DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
PERIODS = {
    1: "09:45–10:30", 2: "10:30–11:10", 3: "11:10–11:50",
    4: "12:00–12:45", 5: "12:45–13:25", 6: "13:55–14:40",
    7: "14:40–15:20", 8: "15:20–16:00",
}
X_CENTRES = [134, 208, 281, 428, 502, 650, 723, 797]
ROW_TOPS = [108, 184, 260, 336, 412, 488]
CELL_HALF_WIDTH = 35.5


def clean_name(page):
    lines = [x.strip() for x in (page.extract_text() or "").splitlines() if x.strip()]
    for line in lines:
        if re.match(r"^(Ms\.?|Mrs\.?|Mr\.?)\s", line, re.I):
            return re.sub(r"\s+", " ", line)
    return f"Teacher on page {page.page_number}"


def parse_timetable(pdf_file):
    result = {}
    with pdfplumber.open(pdf_file) as pdf:
        for page in pdf.pages:
            teacher = clean_name(page)
            words = page.extract_words(x_tolerance=2, y_tolerance=3, keep_blank_chars=False)
            schedule = {}
            for day_index, row_top in enumerate(ROW_TOPS):
                row_bottom = row_top + 70
                for period, xcentre in enumerate(X_CENTRES, start=1):
                    in_cell = [
                        w for w in words
                        if xcentre-CELL_HALF_WIDTH <= (w["x0"]+w["x1"])/2 <= xcentre+CELL_HALF_WIDTH
                        and row_top <= (w["top"]+w["bottom"])/2 <= row_bottom
                    ]
                    subject_words, class_words = [], []
                    for w in sorted(in_cell, key=lambda z: (z["top"], z["x0"])):
                        ymid = (w["top"] + w["bottom"]) / 2
                        (subject_words if ymid < row_top + 29 else class_words).append(w["text"])
                    subject = " ".join(subject_words).strip()
                    class_name = " ".join(class_words).strip()
                    if class_name:
                        schedule[(day_index, period)] = {"subject": subject, "class": class_name}
            if teacher.lower().replace(".", "") == "mr md nizamuddin":
                schedule = {
                    (0, 8): {"subject": "Kar", "class": "1 Pinn / 1 Apex / 2 Pinn / 2 Apex"},
                    (1, 8): {"subject": "Kar", "class": "3 Pinn / 4 Pinn / 4 Apex / 3 Apex"},
                    (2, 8): {"subject": "Kar", "class": "5/6"},
                    (3, 8): {"subject": "Kar", "class": "7/8"},
                    (4, 8): {"subject": "Kar", "class": "5/6/7/8 – verify additional merged labels"},
                }
            result[teacher] = schedule
    if not result:
        raise ValueError("No teacher pages could be read from this PDF.")
    return result


def subject_match(a, b):
    a, b = a.lower().strip(), b.lower().strip()
    if not a or not b:
        return False
    aliases = {"eng": "english", "sci": "science", "kan": "kannada",
               "hin": "hindi", "maths": "math", "com": "computer", "ss": "social science"}
    a, b = aliases.get(a, a), aliases.get(b, b)
    return a == b or a in b or b in a


def grades_from_class(class_text):
    return {int(x) for x in re.findall(r"(?<!\d)(\d{1,2})(?!\d)", class_text or "")
            if 1 <= int(x) <= 12}


def normalise_name(name):
    return " ".join(re.sub(r"[^a-z0-9 ]", " ", (name or "").lower()).split())


def is_excluded_teacher(name):
    n = normalise_name(name)
    return ("rayees fathima" in n or "rayess fathima" in n
            or "syed sajjad" in n or "nizamuddin" in n)


def period_minutes(period, which="start"):
    start_text, end_text = [x.strip() for x in PERIODS[period].split("–", 1)]
    hour, minute = map(int, (start_text if which == "start" else end_text).split(":"))
    return hour * 60 + minute


def teacher_can_cover_grade(teacher_grades, target_grade):
    if not teacher_grades or target_grade is None:
        return False
    has_primary = any(g <= 5 for g in teacher_grades)
    has_high = any(6 <= g <= 10 for g in teacher_grades)
    return has_primary if target_grade <= 5 else (has_high if target_grade <= 10 else False)


def allocate_substitutions(timetable, day_index, absent_names, max_extra=2):
    tasks = []
    for absent_teacher in absent_names:
        for (d, p), info in timetable.get(absent_teacher, {}).items():
            if d == day_index:
                tasks.append({"period": p, "time": PERIODS[p], "class": info["class"],
                              "subject": info["subject"], "absent": absent_teacher})
    tasks.sort(key=lambda t: (t["period"], t["class"], t["absent"]))

    weekly_load = {teacher: len(schedule) for teacher, schedule in timetable.items()}
    weekly_free_periods = {teacher: max(0, 48-len(schedule)) for teacher, schedule in timetable.items()}
    teacher_grades = {
        teacher: set().union(*(grades_from_class(v.get("class", "")) for v in schedule.values()))
        if schedule else set() for teacher, schedule in timetable.items()
    }
    added_load = {teacher: 0 for teacher in timetable}
    period_assignments, allocations = {}, []

    for task in tasks:
        candidates = []
        target_grades = grades_from_class(task["class"])
        target_grade = min(target_grades) if target_grades else None
        p = task["period"]

        for teacher, sched in timetable.items():
            if teacher in absent_names or is_excluded_teacher(teacher):
                continue
            if (day_index, p) in sched:
                continue
            if weekly_load.get(teacher, 0) > 32 or weekly_free_periods.get(teacher, 0) <= 1:
                continue
            if added_load[teacher] >= max_extra:
                continue
            if not teacher_can_cover_grade(teacher_grades.get(teacher, set()), target_grade):
                continue

            n = normalise_name(teacher)
            if "mazhar hussain" in n and period_minutes(p, "start") < 12*60:
                continue
            if "jabir ali" in n:
                cutoff = 12*60 if day_index == 5 else 13*60+30
                if period_minutes(p, "end") > cutoff:
                    continue

            simultaneous = period_assignments.get((teacher, p), 0)
            may_pair = ("md zakriya" in n or "ashis kumar" in n) and simultaneous < 2
            if simultaneous and not may_pair:
                continue

            subjects = [v.get("subject", "") for v in sched.values()]
            grades = set().union(*(grades_from_class(v.get("class", "")) for v in sched.values())) if sched else set()
            same_subject = any(subject_match(task["subject"], s) for s in subjects)
            same_grade = target_grade is not None and target_grade in grades
            score = (5 if same_subject else 0) + (2 if same_grade else 0)
            score -= 0.65 * weekly_load.get(teacher, 0) + 1.25 * added_load[teacher]
            if simultaneous:
                score += 4
            candidates.append((score, teacher, same_subject, same_grade))

        if candidates:
            candidates.sort(key=lambda x: (-x[0], x[1]))
            _, chosen, same_subject, same_grade = candidates[0]
            key = (chosen, p)
            period_assignments[key] = period_assignments.get(key, 0) + 1
            added_load[chosen] += 1
            reason = ("Combined classes (Zakriya/Ashis)" if period_assignments[key] == 2
                      else "Subject match" if same_subject
                      else "Grade-band experience" if same_grade
                      else "Eligible free period / workload")
            status = "Allocated"
        else:
            chosen, status = "UNASSIGNED", "Needs manual allocation"
            reason = "No eligible free teacher found under the set rules"
        allocations.append({**task, "substitute": chosen, "status": status, "reason": reason})
    return allocations


def make_excel(allocations, day, chosen_date):
    wb = Workbook()
    ws = wb.active
    ws.title = "Substitution Duty"
    ws.append(["NEW M.A.M INTERNATIONAL PUBLIC SCHOOL"])
    ws.append([f"Substitution Chart – {day} – {chosen_date}"])
    ws.append(["Period", "Time", "Class / Section", "Subject", "Absent Teacher",
               "Substitute Teacher", "Allocation Basis", "Status"])
    for a in allocations:
        ws.append([a["period"], a["time"], a["class"], a["subject"], a["absent"],
                   a["substitute"], a["reason"], a["status"]])
    ws.merge_cells("A1:H1"); ws.merge_cells("A2:H2")
    for row in (ws[1], ws[2]):
        for cell in row:
            cell.font = Font(bold=True, color="FFFFFF", size=14 if cell.row == 1 else 12)
            cell.fill = PatternFill("solid", fgColor="123B63")
            cell.alignment = Alignment(horizontal="center")
    for cell in ws[3]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2877A8")
    for col, width in zip("ABCDEFGH", [10, 17, 20, 16, 25, 25, 34, 22]):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A4"
    out = BytesIO(); wb.save(out); out.seek(0)
    return out.getvalue()


def make_pdf(allocations, day, chosen_date):
    out = BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(A4), rightMargin=12*mm,
                            leftMargin=12*mm, topMargin=12*mm, bottomMargin=12*mm)
    styles = getSampleStyleSheet()
    data = [["Period", "Time", "Class / Section", "Subject", "Absent Teacher",
             "Substitute Teacher", "Allocation Basis"]]
    for a in allocations:
        data.append([str(a[k]) for k in ("period", "time", "class", "subject",
                                         "absent", "substitute", "reason")])
    table = Table(data, repeatRows=1, colWidths=[15*mm, 25*mm, 32*mm, 25*mm, 42*mm, 42*mm, 65*mm])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#123B63")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("GRID", (0,0), (-1,-1), 0.4, colors.grey), ("FONTSIZE", (0,0), (-1,-1), 8),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#EEF4F8")]),
    ]))
    story = [Paragraph("NEW M.A.M INTERNATIONAL PUBLIC SCHOOL", styles["Title"]),
             Paragraph(f"Teacher Substitution Chart – {day} – {chosen_date}", styles["Heading2"]),
             Spacer(1, 8), table]
    doc.build(story); out.seek(0)
    return out.getvalue()


st.set_page_config(page_title="NMAMIPS Substitution Manager", page_icon="🏫", layout="wide")
st.title("NEW M.A.M INTERNATIONAL PUBLIC SCHOOL")
st.subheader("Teacher Substitution Manager")
st.caption("Mobile-friendly timetable substitution planner")

with st.expander("Active allocation rules", expanded=False):
    st.markdown("""
    - Exclude Rayees/Rayess Fathima, Mr. Nizamuddin and Syed Sajjad.
    - Do not assign teachers with more than 32 weekly classes.
    - Do not assign teachers with only one weekly free period.
    - Assign only during genuine free periods; no timetable clashes.
    - Mr. Mazhar Hussain: periods starting at/after 12:00 noon only.
    - Mr. Jabir Ali: periods ending by 1:30 PM weekdays / 12:00 noon Saturday.
    - Mr. Md Zakriya and Mr. Ashis Kumar may each take two simultaneous classes.
    - Primary teachers cover primary grades; high-school teachers cover high-school grades.
    """)

uploaded = st.file_uploader("Upload teacher-wise timetable PDF", type=["pdf"])
if uploaded:
    try:
        timetable = parse_timetable(uploaded)
        st.success(f"Timetable read: {len(timetable)} teacher pages.")
        names = list(timetable.keys())
        c1, c2 = st.columns(2)
        with c1:
            chosen_date = st.date_input("Date", value=date.today())
        with c2:
            day = st.selectbox("Day", DAYS, index=min(chosen_date.weekday(), 5))
        absent = st.multiselect("Select absent teacher(s)", names)
        if st.button("Generate substitution", type="primary", use_container_width=True):
            if not absent:
                st.warning("Select at least one absent teacher.")
            else:
                allocations = allocate_substitutions(timetable, DAYS.index(day), absent)
                st.session_state["allocations"] = allocations
                st.session_state["chart_day"] = day
                st.session_state["chart_date"] = chosen_date.strftime("%d-%m-%Y")

        if "allocations" in st.session_state:
            allocations = st.session_state["allocations"]
            day_out = st.session_state["chart_day"]
            date_out = st.session_state["chart_date"]
            assigned = sum(a["status"] == "Allocated" for a in allocations)
            unassigned = len(allocations) - assigned
            a, b = st.columns(2)
            a.metric("Allocated", assigned)
            b.metric("Unassigned", unassigned)
            st.dataframe(allocations, use_container_width=True, hide_index=True)
            st.download_button("Download Excel chart",
                data=make_excel(allocations, day_out, date_out),
                file_name="NMAMIPS_Substitution.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True)
            st.download_button("Download PDF chart",
                data=make_pdf(allocations, day_out, date_out),
                file_name="NMAMIPS_Substitution.pdf", mime="application/pdf",
                use_container_width=True)
    except Exception as exc:
        st.error(f"Could not process this timetable PDF: {exc}")
else:
    st.info("Upload your teacher-wise timetable PDF to begin.")
