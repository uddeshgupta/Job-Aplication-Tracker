import pandas as pd
from datetime import datetime, timedelta
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import tkinter as tk
from tkinter import simpledialog, messagebox

# Excel file
file_name = "uddresh_4_0_tracker.xlsx"
columns = ["Company", "Role", "Apply_Link", "Status", 
           "Referral_Name", "Referral_Contact", 
           "Apply_Date", "Last_Followup", "Notes", "Priority_Score"]

# Load or create Excel
try:
    df = pd.read_excel(file_name)
except FileNotFoundError:
    df = pd.DataFrame(columns=columns)
    df.to_excel(file_name, index=False)

# Priority calculation
def calculate_priority(status, referral_available, apply_date):
    score = 0
    if status == "Offer":
        score += 10
    elif status == "Interview":
        score += 7
    elif status == "Applied":
        score += 5
    elif status == "Referred":
        score += 8
    if referral_available:
        score += 5
    days_since_apply = (datetime.today() - datetime.strptime(apply_date, "%Y-%m-%d")).days
    if days_since_apply > 7:
        score += 3
    return score

# Add Job
def add_job():
    company = simpledialog.askstring("Input", "Company Name:")
    role = simpledialog.askstring("Input", "Role/Designation:")
    link = simpledialog.askstring("Input", "Apply Link:")
    status = simpledialog.askstring("Input", "Status (Finding/Applied/In Process/Referred/Interview/Reject/Offer):")
    referral_name = simpledialog.askstring("Input", "Referral Name (if any):")
    referral_contact = simpledialog.askstring("Input", "Referral Contact:")
    apply_date = simpledialog.askstring("Input", "Apply Date (YYYY-MM-DD):")
    last_followup = simpledialog.askstring("Input", "Last Followup Date (YYYY-MM-DD):")
    notes = simpledialog.askstring("Input", "Notes:")
    
    referral_available = True if referral_name else False
    priority = calculate_priority(status, referral_available, apply_date)
    
    global df
    df.loc[len(df)] = [company, role, link, status, referral_name, referral_contact, apply_date, last_followup, notes, priority]
    df.to_excel(file_name, index=False)
    apply_color_coding()
    messagebox.showinfo("Success", f"Job added for {company} with Priority {priority}!")

# Update Status
def update_status():
    company = simpledialog.askstring("Input", "Enter Company Name to update:")
    role = simpledialog.askstring("Input", "Enter Role:")
    status = simpledialog.askstring("Input", "New Status:")
    global df
    idx = df[(df["Company"]==company) & (df["Role"]==role)].index
    if len(idx) > 0:
        df.loc[idx, "Status"] = status
        df.loc[idx, "Last_Followup"] = datetime.today().strftime("%Y-%m-%d")
        referral_available = True if df.loc[idx, "Referral_Name"].values[0] else False
        apply_date = df.loc[idx, "Apply_Date"].values[0]
        df.loc[idx, "Priority_Score"] = calculate_priority(status, referral_available, apply_date)
        df.to_excel(file_name, index=False)
        apply_color_coding()
        messagebox.showinfo("Success", "Status updated!")
    else:
        messagebox.showwarning("Error", "Job not found!")

# Follow-up Alerts
def followup_alerts():
    today = datetime.today()
    alert_text = ""
    for i, row in df.iterrows():
        if pd.notna(row["Last_Followup"]):
            last_date = datetime.strptime(str(row["Last_Followup"]), "%Y-%m-%d")
            if today - last_date > timedelta(days=7):
                alert_text += f"{row['Company']} - {row['Role']} (Last Follow-up: {row['Last_Followup']})\n"
    if alert_text:
        messagebox.showinfo("Follow-up Alerts", alert_text)
    else:
        messagebox.showinfo("Follow-up Alerts", "No follow-ups pending!")

# Dashboard
def show_dashboard():
    status_counts = df["Status"].value_counts()
    plt.figure(figsize=(8,5))
    status_counts.plot(kind="bar", color="skyblue")
    plt.title("Applications by Status")
    plt.xlabel("Status")
    plt.ylabel("Count")
    plt.show()
    
    top_priority = df.sort_values(by="Priority_Score", ascending=False).head(5)
    messagebox.showinfo("Top Priority Applications", top_priority[["Company","Role","Status","Priority_Score"]].to_string(index=False))

# Color Coding in Excel
def apply_color_coding():
    wb = load_workbook(file_name)
    sheet = wb.active
    status_col = 4  # Status column
    for row in range(2, sheet.max_row + 1):
        status = sheet.cell(row=row, column=status_col).value
        if status == "Offer":
            fill = PatternFill(start_color='00FF00', end_color='00FF00', fill_type='solid')  # Green
        elif status == "Interview":
            fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')  # Yellow
        elif status == "Reject":
            fill = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')  # Red
        elif status in ["Applied","In Process","Referred"]:
            fill = PatternFill(start_color='87CEEB', end_color='87CEEB', fill_type='solid')  # Blue
        else:
            fill = PatternFill(fill_type=None)
        sheet.cell(row=row, column=status_col).fill = fill
    wb.save(file_name)

# GUI Setup
root = tk.Tk()
root.title("Uddesh 4.0 Ultimate Tracker")
root.geometry("400x350")

tk.Button(root, text="Add Job", width=30, command=add_job).pack(pady=10)
tk.Button(root, text="Update Status", width=30, command=update_status).pack(pady=10)
tk.Button(root, text="Show Follow-up Alerts", width=30, command=followup_alerts).pack(pady=10)
tk.Button(root, text="Show Dashboard", width=30, command=show_dashboard).pack(pady=10)
tk.Button(root, text="Exit", width=30, command=root.destroy).pack(pady=10)

root.mainloop()
