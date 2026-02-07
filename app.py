from flask import Flask, render_template, request, jsonify, send_from_directory
import os
import openpyxl
import transcript_mapping
import time  # ⏱️ Import time for execution measurement

app = Flask(__name__)

UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

# Ensure necessary folders exist
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

@app.route('/')
def index():
    return render_template('index.html')  # You need a templates/chat.html file

@app.route('/recommend', methods=['POST'])
def get_recommendations():
    print("Entering get_recommendations endpoint...")
    start_time = time.time()  # ⏱️ Start timing

    if 'transcript' not in request.files:
        print("No file part in request")
        return jsonify({"error": "No file part"}), 400

    file = request.files['transcript']
    if file.filename == '':
        print("No selected file")
        return jsonify({"error": "No selected file"}), 400

    if file:
        print(f"Processing file: {file.filename}")
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], file.filename)
        file.save(file_path)

        study_plan = request.form.get('study_plan')
        interests = request.form.get('interests')
        print(f"Study plan: {study_plan}, Interests: {interests}")

        try:
            completed_courses = transcript_mapping.extract_courses_from_transcript(file_path)
            if not completed_courses:
                print("Warning: No courses extracted from transcript. Check table structure.")
                return jsonify({"error": "No courses extracted. Ensure transcript has a valid table format."}), 400

            print(f"Extracted courses: {completed_courses}")

            # Study plan file paths
            study_plan_map = {
                "1": "study_plans/Math_ENGL1_Bigdata.xlsx",
                "2": "study_plans/Math_ENGL1_Media.xlsx",
                "3": "study_plans/Math_Intensive_Bigdata.xlsx",
                "4": "study_plans/Math_Intensive_Media.xlsx",
                "5": "study_plans/Science_ENGL1_Bigdata.xlsx",
                "6": "study_plans/Science_ENGL1_Media.xlsx",
                "7": "study_plans/Science_Intensive_bigdata.xlsx",
                "8": "study_plans/Science_Intensive_Media.xlsx"
            }

            if study_plan not in study_plan_map:
                return jsonify({"error": "Invalid study plan selected."}), 400

            study_plan_path = study_plan_map[study_plan]
            student_name = transcript_mapping.extract_student_name(file_path)
            excel_output_path = f"{OUTPUT_FOLDER}/{student_name}_Final_Study_Plan_YES.xlsx"
            pdf_output_path = f"{OUTPUT_FOLDER}/{student_name}_Final_Study_Plan_YES.pdf"

            try:
                course_data = transcript_mapping.color_study_plan(study_plan_path, completed_courses, excel_output_path)
            except PermissionError:
                return jsonify({"error": "Excel file is open. Please close it and try again."}), 500

            # Build course name map from Excel
            course_name_map = {}
            wb = openpyxl.load_workbook(study_plan_path)
            ws = wb.active
            for row in ws.iter_rows(min_row=5, values_only=True):
                if row[1] and row[2]:
                    code = transcript_mapping.normalize_course_code(row[1])
                    course_name_map[code] = row[2].strip()
                if len(row) > 8 and row[7] and row[8]:
                    code = transcript_mapping.normalize_course_code(row[7])
                    course_name_map[code] = row[8].strip()

            # Generate PDF report
            transcript_mapping.generate_pdf_report(student_name, course_data, pdf_output_path, course_name_map)

            # ⏱️ Calculate and print execution time
            execution_time = round(time.time() - start_time, 2)
            print(f"⏱️ Total execution time: {execution_time} seconds")

            return jsonify({
                "student_name": student_name,
                "execution_time_seconds": execution_time,
                "recommended_courses": [
                    {"code": c, "name": course_name_map.get(c, "Unknown Course")}
                    for c in course_data["recommended_courses"]
                ]
            })

        except Exception as e:
            print(f"Exception in recommendation process: {str(e)}")
            return jsonify({"error": f"Server error: {str(e)}"}), 500

@app.route('/uploads/<filename>')
def uploaded_file(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/outputs/<filename>')
def downloaded_file(filename):
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename)

@app.route('/send', methods=['POST'])
def send_message():
    print("Entering send endpoint... (This should handle chatbot messages)")
    return jsonify({"reply": "Chatbot functionality not implemented yet."})

if __name__ == '__main__':
    app.run(debug=True)


