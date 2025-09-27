from flask import Flask, render_template, request, redirect
import pandas as pd
import os
from datetime import datetime
import matplotlib.pyplot as plt

app = Flask(__name__)
file_path = "data/tracker.xlsx"

if not os.path.exists("data"):
    os.mkdir("data")

# Load or create Excel
columns = ["Company","Role","Job_Link","Status","Apply_Date",
           "Referral_Name","Contact_Number","Email","LinkedIn","Last_Followup"]

if os.path.exists(file_path):
    df = pd.read_excel(file_path, engine="openpyxl")
else:
    df = pd.DataFrame(columns=columns)
    df.to_excel(file_path, index=False, engine="openpyxl")

# Function to create bar chart
def create_chart(df):
    status_counts = df['Status'].value_counts()
    plt.figure(figsize=(6,4))
    status_counts.plot(kind='bar', color='skyblue')
    plt.title("Applications Status")
    plt.ylabel("Count")
    plt.tight_layout()
    chart_path = "static/status_chart.png"
    plt.savefig(chart_path)
    plt.close()
    return chart_path

@app.route("/", methods=["GET","POST"])
def index():
    global df
    if request.method == "POST":
        company = request.form["company"]
        role = request.form["role"]
        job_link = request.form["job_link"]
        status = request.form["status"]
        apply_date = request.form["apply_date"]
        referral_name = request.form["referral_name"]
        contact_number = request.form["contact_number"]
        email = request.form["email"]
        linkedin = request.form["linkedin"]
        last_followup = request.form["last_followup"]
        
        df.loc[len(df)] = [company, role, job_link, status, apply_date,
                            referral_name, contact_number, email, linkedin, last_followup]
        df.to_excel(file_path, index=False, engine="openpyxl")
        return redirect("/")

    display_data = df.copy()
    today = datetime.today()
    def pending_flag(x):
        if pd.isna(x) or x == "":
            return 0
        try:
            date_val = datetime.strptime(str(x), "%Y-%m-%d")
            return 1 if date_val < today else 0
        except:
            return 0
    display_data["pending"] = display_data["Last_Followup"].apply(pending_flag)
    display_data = display_data.fillna("")

    chart_path = create_chart(df)
    return render_template("index.html", data=display_data.to_dict(orient="records"), chart=chart_path)

if __name__ == "__main__":
    app.run(debug=True)
