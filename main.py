import pandas as pd
import matplotlib.pyplot as plt
from tkinter import Tk, filedialog, Button, Label
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

# ---------------- GUI Setup ---------------- #
root = Tk()
root.title("Excel Report Generator")
root.geometry("450x220")

label = Label(root, text="Upload a CSV file to generate Excel report", wraplength=400)
label.pack(pady=10)

# ---------------- Functions ---------------- #
def generate_report():
    # Open file dialog to select CSV
    file_path = filedialog.askopenfilename(filetypes=[("CSV Files", "*.csv")])
    if not file_path:
        return

    # Load CSV
    df = pd.read_csv(file_path)
    
    # ---------------- Summary Stats ---------------- #
    summary = df.groupby('Category')['Amount'].sum().reset_index()
    summary['Percentage'] = (summary['Amount'] / summary['Amount'].sum() * 100).round(2)
    
    # ---------------- Pivot Table ---------------- #
    pivot = pd.pivot_table(df, values='Amount', index='Category', columns='Region', aggfunc='sum', fill_value=0)
    
    # ---------------- Create Excel ---------------- #
    wb = Workbook()
    
    # --- Summary Sheet --- #
    ws1 = wb.active
    ws1.title = "Summary"
    ws1.append(["Category", "Total Amount", "Percentage"])
    for row in summary.itertuples(index=False):
        ws1.append(row)
    
    # Style header
    for cell in ws1["1:1"]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4F81BD")
        cell.alignment = Alignment(horizontal="center")
    
    # --- Pivot Sheet --- #
    ws2 = wb.create_sheet(title="Pivot")
    ws2.append(["Category"] + list(pivot.columns))
    for row in pivot.itertuples(index=True):
        ws2.append([row[0]] + list(row[1:]))
    
    # Add Bar Chart
    chart = BarChart()
    data = Reference(ws2, min_col=2, max_col=len(pivot.columns)+1, min_row=1, max_row=len(pivot)+1)
    cats = Reference(ws2, min_col=1, min_row=2, max_row=len(pivot)+1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.title = "Category vs Amount by Region"
    chart.height = 10
    chart.width = 20
    ws2.add_chart(chart, "E5")
    
    # ---------------- Save Excel ---------------- #
    save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
    if save_path:
        wb.save(save_path)
        label.config(text=f"Report saved successfully at:\n{save_path}")

# ---------------- Buttons ---------------- #
upload_btn = Button(root, text="Generate Excel Report", command=generate_report, width=30, height=2, bg="#4F81BD", fg="white")
upload_btn.pack(pady=20)

# Run GUI
root.mainloop()
