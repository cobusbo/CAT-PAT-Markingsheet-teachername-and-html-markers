import os
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

# Text to replace in Fase 3 C111 and C112
new_text = "Geskikte merker/aspek buite kurrikulum gespesifiseer, bygevoeg\n(Spesifiseer): Meta Tag, Charset, Marquee, Division, CSS"

# Current folder
folder_path = os.getcwd()

# Loop through files starting with "."
for file_name in os.listdir(folder_path):
    if file_name.startswith(".") and file_name.lower().endswith((".xlsx", ".xlsm")) and not file_name.startswith("~$"):
        file_path = os.path.join(folder_path, file_name)

        try:
            wb = load_workbook(file_path)
            
            # Apply to Fase 1 sheet
            if "Fase 1" in wb.sheetnames:
                ws1 = wb["Fase 1"]
                ws1["E77"] = "Teacher name"
            
            # Apply to Fase 2 sheet
            if "Fase 2" in wb.sheetnames:
                ws2 = wb["Fase 2"]
                ws2["E78"] = "=tname"
            
            # Apply to Fase 3 sheet
            if "Fase 3" in wb.sheetnames:
                ws3 = wb["Fase 3"]
                ws3["E129"] = "=tname"
                ws3["C111"] = new_text
                ws3["C112"] = new_text

            # Apply to Opsomming sheet
            if "Opsomming" in wb.sheetnames:
                ws4 = wb["Opsomming"]
                ws4["B18"] = "=tname"

            # Save changes
            wb.save(file_path)
            print(f"✅ Updated: {file_name}")

        except InvalidFileException:
            print(f"❌ Invalid file: {file_name}")
        except Exception as e:
            print(f"❌ Error updating {file_name}: {e}")
