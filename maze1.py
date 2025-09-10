import pandas as pd
import os
from datetime import datetime

# ===========================================
# Configuration
# ===========================================
input_folder = "C:/Users/User252/Desktop/All Report/Latest_Radet File"
output_folder = "C:/Users/User252/Desktop/Files/"
report_date = datetime.today().date()
os.makedirs(output_folder, exist_ok=True)
radet_file = os.path.join(input_folder, "Radet Report.xlsx")
df = pd.read_excel(radet_file)

# Output workbook path
output_file = os.path.join(output_folder, f"All_LGA_Report_{report_date}.xlsx")

with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    for LGA in df['L.G.A'].unique():
        # print(LGA)
        lga_data = df[df['L.G.A'] == LGA]
        # Each LGA gets its own worksheet
        lga_data.to_excel(writer, sheet_name=str(LGA)[:31], index=False)  # Excel sheet names max 31 chars
        print(f"Added worksheet for {LGA}")

print(f"All LGA reports saved to {output_file}")