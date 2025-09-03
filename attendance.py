import cv2
from pyzbar.pyzbar import decode
from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from datetime import datetime
import os
import numpy as np

# Excel file name
excel_file = "student_attendance.xlsx"

# Load or create Excel file
try:
    if os.path.exists(excel_file):
        wb = load_workbook(excel_file)
        sheet = wb.active
    else:
        raise FileNotFoundError
except (InvalidFileException, FileNotFoundError):
    wb = Workbook()
    sheet = wb.active
    sheet.append(["Name", "Department", "Scan Time"])

# ✅ Create set of already scanned names
scanned_names = set()
for row in sheet.iter_rows(min_row=2, values_only=True):  # skip header
    if row[0]:
        scanned_names.add(row[0].strip().lower())

# Start webcam
cap = cv2.VideoCapture(0)
print("📸 Scanning... Show QR code. Press 'q' to quit.")

while True:
    ret, frame = cap.read()
    decoded_objects = decode(frame)

    for obj in decoded_objects:
        data = obj.data.decode('utf-8')
        print("🔍 Scanned Data:\n", data)

        # Parse QR content
        info = {}
        for line in data.split('\n'):
            if ':' in line:
                key, value = line.split(':', 1)
                info[key.strip()] = value.strip()

        name = info.get("Name", "Unknown").strip()
        dept = info.get("Department", "Unknown").strip()
        scan_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # Check for duplicates
        if name.lower() in scanned_names:
            print(f"⚠️ Already scanned: {name}. Skipping entry.")
        else:
            sheet.append([name, dept, scan_time])
            wb.save(excel_file)
            scanned_names.add(name.lower())
            print(f"✅ Stored: {name}, {dept}, {scan_time}")

        # Draw green rectangle around QR code
        pts = obj.polygon
        if pts:
            pts = [(pt.x, pt.y) for pt in pts]
            cv2.polylines(frame, [np.array(pts, dtype=np.int32)], True, (0, 255, 0), 2)

    cv2.imshow("QR Scanner", frame)

    if cv2.waitKey(1) & 0xFF == ord('q'):
        break

    try:
        wb.save(excel_file)
    except PermissionError:
         print("❌ Cannot save. Please close 'student_attendance.xlsx' and try again.")


cap.release()
cv2.destroyAllWindows()
