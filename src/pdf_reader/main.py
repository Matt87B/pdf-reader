import glob
import os
from concurrent.futures import ProcessPoolExecutor
from utils.file_handler import FileHandler

FIELDS = {
    "First name": r"First\s*name:\s*([A-Za-z'-]+)",
    "Last name": r"Last\s*name:\s*([A-Za-z'-]+)",
    "Student number": r"Student\s*number:\s*(\d+)",
    "Email": r"Email:\s*([\w\.-]+@[\w\.-]+)",
    "Program": r"Program:\s*([A-Za-z]+\s[A-Za-z]+\s)",
    "Program level": r"Program\s*level:\s*(\d+)"
}

PDF_DIR = "C:/Users/Matt/Desktop/Test" #Replace with your directory
EXCEL_PATH = "C:/Users/Matt/Desktop/Test/ACR.xlsx" #Give path for excel file
SHEET_NAME = "ACR Info"


def process_pdf(path):
    handler = FileHandler()
    text = handler.extract_text(path)
    fields = handler.extract_fields(text, FIELDS)
    missed_work = handler.extract_missed_work(text)
    rows = []

    for work in missed_work:
        rows.append([
            fields["First name"],
            fields["Last name"],
            fields["Student number"],
            fields["Email"],
            fields["Program"],
            fields["Program level"],
            work["Course Code"],
            work["Course Name"],
            work["Section"],
            work["Semester"],
            work["Instructor"],
            work["Work Missed"],
            work["Date Missed"]
        ])
    return rows


def main():

    files = glob.glob(os.path.join(PDF_DIR, "*.pdf"))
    handler = FileHandler()
    headers = [
        "First name",
        "Last name",
        "Student number",
        "Email",
        "Program",
        "Program level",
        "Course Code",
        "Course Name",
        "Section",
        "Semester",
        "Instructor",
        "Work Missed",
        "Date Missed"
    ]

    workbook, worksheet = handler.create_new(EXCEL_PATH, SHEET_NAME, headers)
    with ProcessPoolExecutor() as executor:
        results = executor.map(process_pdf, files)
        for pdf_rows in results:
            for row in pdf_rows:
                worksheet.append(row)

    handler.save(workbook, EXCEL_PATH)


if __name__ == "__main__":
    main()