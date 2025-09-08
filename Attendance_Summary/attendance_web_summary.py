import pandas as pd
import os
import re
from flask import Flask, request, send_file, render_template_string
from werkzeug.utils import secure_filename
import tempfile
import traceback
import sys
import pdfplumber
import re
import os
import pandas as pd

def normalize_course_name(name):
    # Remove extra spaces, newlines, and trim
    name = str(name)
    name = re.sub(r'\s+', ' ', name)
    name = name.strip()
    return name

def summarize_attendance_df(df):
    # Clean up column names
    df.columns = [str(col).replace('\n', ' ').replace('Attenda nce', 'Attendance').replace('Sr No.', 'Sr No').replace('Course Name', 'Course Name').strip() for col in df.columns]

    # Remove rows that are header rows (where 'Sr No' is 'Sr No.' or 'Course Name' is 'Course Name')
    if 'Sr No' in df.columns and 'Course Name' in df.columns:
        df = df[~((df['Sr No'] == 'Sr No') | (df['Course Name'] == 'Course Name'))]

    # Only keep rows with a valid course name and attendance value
    df = df[df['Course Name'].notna() & df['Attendance'].notna()]

    # Normalize attendance values
    df['Attendance'] = df['Attendance'].astype(str).str.strip().str.upper()

    # Remove rows where Attendance is 'NU' (Not Updated)
    df = df[df['Attendance'] != 'NU']

    # Normalize course names
    df['Course Name'] = df['Course Name'].apply(normalize_course_name)

    # Count 'P' and 'AG' as present
    df['Present'] = df['Attendance'].isin(['P', 'AG']).astype(int)

    # Group by Course Name and count presents
    summary = df.groupby('Course Name').agg(
        Total_Present=('Present', 'sum'),
        Total_Lectures=('Attendance', 'count')
    ).reset_index()
    summary['Attendance_Percentage'] = (summary['Total_Present'] / summary['Total_Lectures'] * 100).round(2)

    # Dynamically extract the true subject name for averaging (remove all trailing batch/section/semester/practical/theory suffixes)
    def extract_base_subject(name):
        # Remove trailing info: look for the first occurrence of a digit or 'T'/'P' followed by a digit (for theory/practical)
        # e.g., 'Cloud ComputingP1 MBA Tech Div.E B1' -> 'Cloud Computing'
        # e.g., 'Deep LearningT1 MBAT Comp B2' -> 'Deep Learning'
        # e.g., 'Natural Language ProcessingT1MBT Comp B2' -> 'Natural Language Processing'
        # e.g., 'Business StatisticsT1 Div.E' -> 'Business Statistics'
        # e.g., 'Spreadsheet Modelling P1 Div.E B1' -> 'Spreadsheet Modelling'
        # Remove trailing 'T1', 'P1', 'T2', 'P2', etc. and anything after
        # Also handle cases with/without spaces
        match = re.match(r'^(.*?)(?:T\d+|P\d+|\d+|\sT\d+|\sP\d+|\s\d+).*', name)
        if match:
            return match.group(1).strip()
        return name.strip()

    summary['Base_Subject'] = summary['Course Name'].apply(extract_base_subject)

    # Average attendance percentage for each base subject
    avg_summary = summary.groupby('Base_Subject').agg(
        Final_Avg_Percentage=('Attendance_Percentage', 'mean')
    ).reset_index()
    avg_summary['Final_Avg_Percentage'] = avg_summary['Final_Avg_Percentage'].round(2)

    # Merge back to show both details and final average
    summary = pd.merge(summary, avg_summary, on='Base_Subject', how='left')

    # Reorder columns
    summary = summary[['Course Name', 'Total_Present', 'Total_Lectures', 'Attendance_Percentage', 'Base_Subject', 'Final_Avg_Percentage']]
    return summary

def extract_attendance_from_pdf(pdf_path):
    """
    Extracts attendance table from PDF and returns a DataFrame with relevant columns.
    Only keeps columns: Sr No, Course Name, Date, Start Time, End Time, Attendance
    """
    import pdfplumber
    import pandas as pd
    import re
    all_rows = []
    columns = None
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables()
            for table in tables:
                if not table or len(table) < 1:
                    continue
                # Find header row
                for i, row in enumerate(table):
                    if row and any('Course Name' in str(cell) for cell in row):
                        columns = [str(cell).replace('\n', ' ').replace('Attenda nce', 'Attendance').replace('Sr No.', 'Sr No').replace('Course Name', 'Course Name').strip() if cell else '' for cell in row]
                        start_row = i + 1
                        break
                else:
                    continue
                # Collect data rows
                for row in table[start_row:]:
                    if not row or all(cell is None or str(cell).strip() == '' for cell in row):
                        continue
                    all_rows.append(row)
    if not columns or not all_rows:
        raise ValueError("No attendance table found in PDF.")
    # Build DataFrame
    df = pd.DataFrame(all_rows, columns=columns)
    # Only keep relevant columns if present
    keep_cols = [c for c in ['Sr No', 'Course Name', 'Date', 'Start Time', 'End Time', 'Attendance'] if c in df.columns]
    df = df[keep_cols]
    return df

# Flask app for online hosting
app = Flask(__name__)
UPLOAD_FOLDER = 'uploads'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

@app.route('/', methods=['GET', 'POST'])
def upload_file():
    error = None
    if request.method == 'POST':
        if 'file' not in request.files:
            error = 'No file part'
        else:
            file = request.files['file']
            if file.filename == '':
                error = 'No selected file'
            else:
                filename = secure_filename(file.filename)
                ext = os.path.splitext(filename)[1].lower()
                with tempfile.TemporaryDirectory() as tmpdir:
                    filepath = os.path.join(tmpdir, filename)
                    file.save(filepath)
                    try:
                        if ext == '.pdf':
                            # Extract attendance table from PDF
                            df = extract_attendance_from_pdf(filepath)
                        elif ext in ['.xlsx', '.xls']:
                            df = pd.read_excel(filepath)
                        elif ext == '.csv':
                            df = pd.read_csv(filepath)
                        else:
                            raise ValueError('Unsupported file type. Please upload PDF, XLSX, XLS, or CSV.')
                        summary = summarize_attendance_df(df)
                        # Save summary
                        summary_path = os.path.join(tmpdir, 'attendance_summary.xlsx')
                        summary.to_excel(summary_path, index=False)
                        return send_file(summary_path, as_attachment=True)
                    except Exception as e:
                        error = f"Error: {str(e)}\n{traceback.format_exc()}"
    # Simple HTML form
    return render_template_string('''
    <!doctype html>
    <title>Attendance Summary Uploader</title>
    <h2>Upload your attendance PDF or Excel file</h2>
    <form method=post enctype=multipart/form-data>
      <input type=file name=file>
      <input type=submit value=Upload>
    </form>
    <p>After upload, you will get a summary Excel file with attendance percentages and subject-wise averages.<br>
    <b>Accepted formats:</b> PDF, XLSX, XLS, CSV</p>
    {% if error %}<div style="color:red;">{{error}}</div>{% endif %}
    ''', error=error)

if __name__ == '__main__':
    app.run(debug=True, port=5000)
