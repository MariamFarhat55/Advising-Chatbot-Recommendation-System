import re
import pdfplumber
import openpyxl
from openpyxl.styles import PatternFill
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors

# Normalize course codes
def normalize_course_code(code):
    code = code.replace("001", "101").replace("-", "").replace("_", "").replace("/", "").upper()
    if code in {"ARTS201", "ARTS205"}:
        code = "HUMA103"
    return code

# Extract student name from transcript PDF
def extract_student_name(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        first_page = pdf.pages[0]
        text = first_page.extract_text()
        name_match = re.search(r"(?:Name|Student Name)[^\n:]*[:\-]?\s*(\w+\s\w+)", text)
        return name_match.group(1).replace(" ", "_") if name_match else "Student"

# Extract finished courses and their grades from transcript PDF
def extract_courses_from_transcript(pdf_path):
    courses = {}
    valid_grades = {"A", "A+", "A-", "B+", "B", "B-", "C+", "C", "C-", "D+", "D", "P"}

    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                print(f"🔍 Scanning Page {page_num}...")
                text = page.extract_text()

                if not text:
                    print(f"⚠️ No text found on page {page_num}")
                    continue

                for line in text.split("\n"):
                    course_matches = re.findall(r"([A-Z]{4}[-_/]?\d{3}[A-Z]?)", line)
                    grade_matches = re.findall(r"(A\+|A\-|A|B\+|B\-|B|C\+|C\-|C|D\+|D|P)", line)

                    if course_matches and grade_matches:
                        course_code = normalize_course_code(course_matches[0])
                        grade = grade_matches[0]
                        print(f"📌 Found course: {course_code}, Grade: {grade}")
                        if grade in valid_grades:
                            courses[course_code] = grade
                            print(f"✅ Accepted as finished: {course_code}")
                        else:
                            print(f"❌ Skipped (failed or incomplete): {course_code}")
    except Exception as e:
        print(f"❌ Error extracting courses: {e}")

    print(f"🎯 Finished courses extracted: {courses}")
    return set(courses.keys())

# Color Excel sheet and return course data
def color_study_plan(excel_path, completed_courses, output_path, max_recommend=7):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    green_fill = PatternFill(start_color="00FF00", end_color="00FF00", fill_type="solid")
    orange_fill = PatternFill(start_color="FFA500", end_color="FFA500", fill_type="solid")

    matched_courses = set()
    all_possible_courses = set()

    # Match based on logical equivalencies
    if "HUMA101" in completed_courses: matched_courses.add("HUMA101")
    if "HUMA102" in completed_courses: matched_courses.add("HUMA102")
    if "NSCI102" in completed_courses: matched_courses.add("NSCI102")
    if "SSCI101" in completed_courses: matched_courses.add("SSCI101")
    if "SSCI102" in completed_courses or "PSCI201" in completed_courses:
        matched_courses.add("SSCI102")
        if "SSCI102" in completed_courses and "PSCI201" in completed_courses:
            matched_courses.add("XXXX XXX")
    if "ARTS201" in completed_courses or "ARTS205" in completed_courses:
        matched_courses.add("HUMA103")
        if "ARTS201" in completed_courses and "ARTS205" in completed_courses:
            matched_courses.add("XXXX XXX")

    for row in ws.iter_rows():
        for cell in row:
            if cell.value:
                val = normalize_course_code(str(cell.value).strip())
                if re.match(r"[A-Z]{4}\d{3}|CSCI4XX|XXXX XXX", val):
                    all_possible_courses.add(val)

    completed_all = completed_courses.union(matched_courses)
    remaining_courses = sorted(list(all_possible_courses - completed_all))
    recommended_courses = remaining_courses[:max_recommend]

    for row in ws.iter_rows():
        for cell in row:
            if cell.value:
                val = normalize_course_code(str(cell.value).strip())
                if val in completed_all:
                    cell.fill = green_fill
                elif val in recommended_courses:
                    cell.fill = orange_fill

    wb.save(output_path)

    return {
        "completed_courses": completed_courses,
        "matched_courses": matched_courses,
        "remaining_courses": remaining_courses,
        "recommended_courses": recommended_courses
    }

# Generate PDF summary report
def generate_pdf_report(student_name, course_data, output_pdf_path, course_name_map):
    doc = SimpleDocTemplate(output_pdf_path, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    styles = getSampleStyleSheet()
    elements = []

    title_style = ParagraphStyle('Title', fontSize=20, alignment=1, spaceAfter=24, textColor=colors.HexColor("#003366"), fontName="Helvetica-Bold")
    header_style = ParagraphStyle('Header', fontSize=14, leading=18, spaceBefore=14, spaceAfter=10, textColor=colors.black, fontName="Helvetica-Bold")

    def format_entry(code):
        name = course_name_map.get(code, "Unknown Course")
        return f"{code} → {name}"

    def format_table(items, cols=2):
        formatted = [format_entry(code) for code in sorted(items)]
        rows = [formatted[i:i+cols] for i in range(0, len(formatted), cols)]
        for r in rows:
            while len(r) < cols:
                r.append("")
        table = Table(rows, colWidths=[275]*cols, hAlign='LEFT')
        table.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
            ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
            ("FONTSIZE", (0, 0), (-1, -1), 10),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        return table

    elements.append(Paragraph(f"Study Plan Summary Report for {student_name.replace('_', ' ')}", title_style))
    elements.append(Spacer(1, 12))

    sections = [
        ("✅✅ Finished Courses", course_data["completed_courses"]),
        ("📋📋 Recommended Courses to Register", course_data["recommended_courses"]),
        ("🌟🌟 Remaining Courses", course_data["remaining_courses"])
    ]

    for title, items in sections:
        elements.append(Paragraph(title, header_style))
        elements.append(format_table(items))
        elements.append(Spacer(1, 18))

    doc.build(elements)
    print(f"✅ Enhanced PDF summary saved to: {output_pdf_path}")


















