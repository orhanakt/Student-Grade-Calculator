import pandas as pd
from openpyxl import load_workbook

file_name = input("Enter file name: ")

df = pd.read_excel(file_name+".xlsx")

# Calculate weighted average: 40% Midterm + 60% Final
df["Average"] = round((df["Midterm"] * 4 + df["Final"] * 6) / 10, 2)

lecture_number = int(input("Enter your lecture number: "))

print()

# Calculate attendance percentage based on total lectures
df["Attendance Rate"] = round((df["Attendance"] / lecture_number) * 100 , 2)

# Define a function to determine the letter grade
def letter_grade(row, ln):
    
    ave = row["Average"]
    att_rate = row["Attendance Rate"]    
    
    if att_rate < 70:
        return "FX"
    
    elif ave >= 95: return "A"
    elif ave >= 85: return "A-"      
    elif ave >= 80: return "B+"
    elif ave >= 75: return "B"
    elif ave >= 65: return "B-"
    elif ave >= 60: return "C+"
    elif ave >= 55: return "C"
    elif ave >= 50: return "C-"
    elif ave >= 45: return "D+"
    elif ave >= 40: return "D"
    else: return "F"    

# Apply the grading function row by row (axis=1)
df["Grade"] = df.apply(letter_grade, axis=1, args=(lecture_number,))

# Sort the data by Average score (High to Low)
df = df.sort_values(by="Average", ascending=False)

new_fn = file_name + "_updated.xlsx"

# Save the DataFrame to a new Excel file (without the index numbers)
df.to_excel(new_fn, index=False)

#Formatting Section using openpyxl

wb = load_workbook(new_fn)
ws = wb.active

for column in ws.columns:
    max_length = 0
    column_letter = column[0].column_letter

    for cell in column:
        if cell.value:
            max_length = max(max_length, len(str(cell.value)))

    ws.column_dimensions[column_letter].width = max_length + 2

wb.save(new_fn)