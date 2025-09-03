import qrcode
from openpyxl import Workbook, load_workbook
from datetime import datetime
import os

# 🔹 Student details
name = "Vengatesh Kumar"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name = "VK"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name = "vengat"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name = "Kumar"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name = "vl"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name="vengatesh"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name="Annalakshmi"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name="Bhavani"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
name="sir"
department = "CSE"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# 🔹 Data to store in QR
data = f"Name: {name}\nDepartment: {department}\nTime: {timestamp}"

# 🔹 Generate QR code
qr = qrcode.QRCode(
    version=1,
    box_size=10,
    border=5
)
qr.add_data(data)
qr.make(fit=True)
img = qr.make_image(fill_color="black", back_color="white")

# 🔹 Save QR image
img_file = f"{name.replace(' ', '_')}_QR.png"
img.save(img_file)

print(f"QR code saved as: {img_file}")

# 🔹 Store in Excel
excel_file = "student_attendance.xlsx"

# Check if Excel file exists
if os.path.exists(excel_file):
    wb = load_workbook(excel_file)
    sheet = wb.active
else:
    wb = Workbook()
    sheet = wb.active
    sheet.append(["Name", "Department", "Timestamp"])  # Header row

# Add student record
sheet.append([name, department, timestamp])
wb.save(excel_file)

print(f"Student info saved in: {excel_file}")
