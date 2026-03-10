from pypdf import PdfReader
from openpyxl import Workbook
import re
import os


class FileHandler:
    def extract_text(self, pdf_path):
        reader = PdfReader(pdf_path)

        text = ""

        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text
        text = re.sub(r'\s+', ' ', text)

        return text


    def extract_fields(self, text, fields):
        results = {}
        for field, pattern in fields.items():
            match = re.search(pattern, text)
            results[field] = match.group(1).strip() if match else None

        return results


    def extract_missed_work(self, text):
        pattern = re.compile(
            r'([A-Z]{3}\d{3})\s+'             #course code
            r'(.+?)\s+'                       #course name
            r'(\d{3})\s+'                     #section
            r'(Fall|Winter|Summer)\s+\d{4}\s+'#semester
            r'([A-Za-z]+\s[A-Za-z]+?)\s+'     #instructor
            r'(.+?)\s+'                       #work missed
            r'(\d{1,2}-\d{1,2}-\d{4})'        #date missed
        )

        rows = []

        for match in pattern.finditer(text):
            rows.append({
                "Course Code": match.group(1),
                "Course Name": match.group(2),
                "Section": match.group(3),
                "Semester": match.group(4),
                "Instructor": match.group(5),
                "Work Missed": match.group(6),
                "Date Missed": match.group(7)
            })

        return rows


    def create_new(self, excel_path, sheet_name, headers):
        if os.path.exists(excel_path):
            os.remove(excel_path)

        workbook = Workbook()

        ws = workbook.active
        ws.title = sheet_name
        ws.append(headers)

        return workbook, ws


    def save(self, workbook, excel_path):
        workbook.save(excel_path)

        print("Saved:", os.path.abspath(excel_path))