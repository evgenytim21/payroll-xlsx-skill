"""
Builds a small synthetic two-snapshot payroll workbook to demo the
composite-key matching technique from SKILL.md. All names and numbers
below are fake, generated for demonstration only.
"""
import openpyxl

wb = openpyxl.Workbook()

# --- Sheet: Previous (December snapshot) ---
prev = wb.active
prev.title = "Previous"
prev.append(["Key", "Department", "Subdivision", "Employee", "Position", "Rate"])
demo_prev = [
    ("Alpha", "Team A", "Alice Smith", "Analyst", 1000),
    ("Alpha", "Team A", "Bob Jones", "Analyst", 1000),
    ("Beta", "Team B", "Carol White", "Lead", 1500),
    ("Beta", "Team B", "Dan Brown", "Analyst", 1000),
    ("Beta", "Team B", "Dan Brown", "Contractor", 500),  # multi-position
]
for dept, sub, name, pos, rate in demo_prev:
    prev.append([f"{sub}{name}", dept, sub, name, pos, rate])

# --- Sheet: Current (March snapshot) ---
cur = wb.create_sheet("Current")
cur.append(["Key", "Department", "Subdivision", "Employee", "Position", "Rate"])
demo_cur = [
    ("Alpha", "Team A", "Alice Smith", "Analyst", 1100),      # active, raise
    # Bob Jones left -> not present
    ("Beta", "Team C", "Carol White", "Lead", 1500),          # transferred Team B -> Team C
    ("Beta", "Team B", "Dan Brown", "Analyst", 1050),
    ("Beta", "Team B", "Dan Brown", "Contractor", 550),
    ("Gamma", "Team D", "Eve Green", "Analyst", 900),          # new hire
]
for dept, sub, name, pos, rate in demo_cur:
    cur.append([f"{sub}{name}", dept, sub, name, pos, rate])

wb.save("demo_payroll.xlsx")
print("wrote demo_payroll.xlsx")
