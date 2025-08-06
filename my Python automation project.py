import pandas as pd
from datetime import datetime
import os
from openpyxl import load_workbook

def information():
    print("\n\t\t\t\t\t\tEligiblity Form") 
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    while True:
        try:
            agent = input("Enter Your Name, please: ")
            break
        except Exception as e:
            print("Error: Please enter a valid name.")

    while True:
        try:
            name = input("Enter the Patient Name, please: ").strip()
            if not name.replace(" ", "").isalpha() or len(name) < 2:
                raise ValueError("Please enter a correct name.")
            break
        except Exception as e:
            print("Error:", e)

    while True:
        try:
            phone = input("Enter Your Phone Number (11 digits): ")
            if not phone.isdigit() or len(phone) != 11:
                raise ValueError("Phone number must be 11 digits and numeric.")
            break
        except ValueError as e:
            print(f"Error: {e}")

    while True:
        try:
            dob = input("Enter the Patient Date of Birth (e.g., YYYY-MM-DD): ")
            break
        except Exception as e:
            print("Error: Please enter a valid date.")

    while True:
        try:
            medicare = input("Enter Patient Medicare Number (11 digits): ")       
            break
        except Exception as e:
            print(f"Error: {e} Please enter a valid Medicare number.")

    return {
        "Time & Date": timestamp,
        "Agent Name": agent.upper(),
        "Patient Name": name.upper(),
        "Phone Number": phone,
        "Date of Birth": dob,
        "Medicare Number": medicare.upper()
    }

# Collect and convert data
data = information()
df = pd.DataFrame([data])

print("\nCollected Data:")
print(df)

# ✅ Save to Excel
excel_file = "text.xlsx"

if os.path.exists(excel_file):
    with pd.ExcelWriter(excel_file, engine="openpyxl", mode='a', if_sheet_exists="overlay") as writer:
        start_row = writer.sheets["Sheet1"].max_row
        df.to_excel(writer, index=False, header=False, startrow=start_row)
else:
    df.to_excel(excel_file, index=False)

# ✅ Function to check missing values
def information_2(df):
    null_info = df.isnull().sum().reset_index()
    null_info.columns = ["Column", "Missing Values"]
    null_info["Report Time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    return null_info

# Generate missing data report
detail = information_2(df)

print("\nMissing Data Report:")
print(detail)

# ✅ Save missing data report
missing_file = "null_missing_data.xlsx"

if os.path.exists(missing_file):
    with pd.ExcelWriter(missing_file, engine="openpyxl", mode='a', if_sheet_exists="overlay") as writer:
        start_row = writer.sheets["Sheet1"].max_row
        detail.to_excel(writer, index=False, header=False, startrow=start_row)
else:
    detail.to_excel(missing_file, index=False)
