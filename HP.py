import os
import sys
import re
import datetime
import uuid
import webbrowser
import urllib.parse
import time
from tkinter import messagebox
import traceback
import tkinter as tk

import customtkinter as ctk

# Note: pyautogui is a desktop automation tool and may not work in a sandboxed environment.
# It is included here as per the original script.
try:
    import pyautogui
except ImportError:
    pyautogui = None
    print("Warning: pyautogui library not found. WhatsApp automation will not work.")

# ----------------------------
# ReportLab Dependencies
# ----------------------------
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle, Paragraph, Spacer, SimpleDocTemplate, Image
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

# ----------------------------
# Branding / Config
# ----------------------------
LAB_NAME = "HealthPlus Pathology Laboratory"
LAB_PHONE = "+91-9876543210"
LAB_ADDRESS = "Mumbai, India"
LAB_FOOTNOTE = "This is a computer generated report. Consult your physician for interpretation."

REPORTS_DIR = "reports"
os.makedirs(REPORTS_DIR, exist_ok=True)

# ----------------------------
# Helper function for resource paths
# ----------------------------
def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

# ----------------------------
# Test catalog (units + ranges)
# Ranges can be: tuple(low, high) or dict {"M": (low,high), "F": (low,high)}
# ----------------------------
TESTS = {
    "CBC": {
        "Hemoglobin": {"unit": "g/dL", "range": {"M": (13.0, 17.0), "F": (12.0, 16.0)}},
        "WBC Count": {"unit": "/µL", "range": (4000, 11000)},
        "Platelet Count": {"unit": "/µL", "range": (150000, 450000)},
        "RBC Count": {"unit": "million/µL", "range": {"M": (4.7, 6.1), "F": (4.2, 5.4)}},
    },
    "Sugar": {
        "Fasting Blood Sugar": {"unit": "mg/dL", "range": (70, 110)},
        "PP Blood Sugar": {"unit": "mg/dL", "range": (0, 140)},  # <140
        "HbA1c": {"unit": "%", "range": (4.0, 6.0)},
    },
    "Lipid Profile": {
        "Total Cholesterol": {"unit": "mg/dL", "range": (125, 200)},
        "HDL": {"unit": "mg/dL", "range": {"M": (40, 200), "F": (50, 200)}},
        "LDL": {"unit": "mg/dL", "range": (0, 100)},
        "Triglycerides": {"unit": "mg/dL", "range": (0, 150)},
    },
    "LFT": {
        "SGPT (ALT)": {"unit": "U/L", "range": (7, 56)},
        "SGOT (AST)": {"unit": "U/L", "range": (10, 40)},
        "Alkaline Phosphatase": {"unit": "U/L", "range": (44, 147)},
        "Bilirubin (Total)": {"unit": "mg/dL", "range": (0.1, 1.2)},
    },
    "KFT": {
        "Creatinine": {"unit": "mg/dL", "range": {"M": (0.7, 1.3), "F": (0.6, 1.1)}},
        "Urea": {"unit": "mg/dL", "range": (7, 20)},
        "Uric Acid": {"unit": "mg/dL", "range": {"M": (3.4, 7.0), "F": (2.4, 6.0)}},
    },
    "Thyroid": {
        "TSH": {"unit": "µIU/mL", "range": (0.5, 5.0)},
        "T3": {"unit": "ng/dL", "range": (80, 200)},
        "T4": {"unit": "µg/dL", "range": (5, 12)},
    },
}

ALL_PANEL = {}
for d in TESTS.values():
    ALL_PANEL.update(d)

PANEL_NAMES = list(TESTS.keys())

# ----------------------------
# Helper functions from original lab_manager.py
# ----------------------------

def sanitize_mobile(mobile):
    """Sanitizes a mobile number to a standard international format."""
    digits = ''.join(filter(str.isdigit, mobile))
    if len(digits) == 10:
        return f"+91{digits}"
    raise ValueError("Invalid mobile number")

def evaluate_value(value_str: str, rng, sex: str):
    """Evaluates a test value against a range to determine status."""
    if value_str is None or value_str.strip() == "":
        return "-", "Not Entered"
    try:
        v = float(value_str)
    except ValueError:
        return value_str, "Invalid"

    if isinstance(rng, dict):
        bounds = rng.get(sex.upper(), rng.get("M") or rng.get("F"))
        if bounds is None:
            return f"{v}", "Unknown"
        low, high = bounds
    else:
        low, high = rng
    
    if v < low:
        return f"{v}", "Low"
    if v > high:
        return f"{v}", "High"
    return f"{v}", "Normal"

def get_range_text(rng, sex: str):
    """Returns the formatted range string for display."""
    if isinstance(rng, dict):
        bounds = rng.get(sex.upper(), rng.get("M") or rng.get("F"))
        low, high = bounds
    else:
        low, high = rng
    return f"{low} – {high}"
    
def _all_pages_canvas(canvas_obj, doc):
    canvas_obj.saveState()
    
    # Draw border
    canvas_obj.setStrokeColorRGB(0.5, 0.5, 0.5)  # Gray color
    canvas_obj.setLineWidth(2)
    canvas_obj.rect(20, 20, A4[0] - 40, A4[1] - 40)
    
    # Draw watermark
    try:
        logo_icon_path = resource_path('assets/logo_icon.png')
        canvas_obj.setFillAlpha(0.1)
        
        img_width, img_height = 500, 500
        x_pos = (A4[0] - img_width) / 2
        y_pos = (A4[1] - img_height) / 2
        
        canvas_obj.drawImage(logo_icon_path, x_pos, y_pos, width=img_width, height=img_height, mask='auto')
    except Exception:
        pass
        
    canvas_obj.restoreState()

def build_pdf(patient, rows):
    
    reports_dir = os.path.join(os.getcwd(), 'HealthPlus', 'reports')
    os.makedirs(reports_dir, exist_ok=True)
    
    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", patient['name'])
    filename = f"{safe_name}_{patient['report_id']}.pdf"
    
    filepath = os.path.join(reports_dir, filename)
    doc = SimpleDocTemplate(filepath, pagesize=A4, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    
    styles = getSampleStyleSheet()
    title_style = styles["Title"]
    normal = styles["Normal"]
    
    story = []
    
    # Header with logo and details
    try:
        logo_path = resource_path('assets/logo_full.png')
        img = Image(logo_path, width=200, height=80) # Increased height
        img.hAlign = 'CENTER'
        story.append(img)
    except Exception as e:
        messagebox.showerror("Error", f"Failed to load logo_full.png. Make sure it's in the 'assets' folder.")
        return None
        
    lab_details = [
        Paragraph(f"<b>{LAB_NAME}</b>", ParagraphStyle("title", parent=title_style, alignment=1)),
        Paragraph(f"{LAB_ADDRESS} • Contact: {LAB_PHONE}", ParagraphStyle("small", parent=normal, fontSize=9, alignment=1)),
        Spacer(1, 12)
    ]
    story.extend(lab_details)

    # Patient Info Table
    patient_data = [
        ["Patient Name:", patient['name'], "Age:", patient['age'], "Sex:", patient['sex']],
        ["Mobile:", patient['mobile'], "ID:", patient['report_id'], "Date:", patient['date']]
    ]
    patient_table = Table(patient_data, colWidths=[80, 150, 40, 60, 40, 60])
    patient_table.setStyle(TableStyle([
        ('FONTNAME', (0,0), (-1,-1), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('LEFTPADDING', (0,0), (-1,-1), 6)
    ]))
    story.append(patient_table)
    story.append(Spacer(1, 12))
    
    # Test Results Table with the new column order and no grid lines
    data = [["Test", "Result", "Units", "Normal Range", "Status"]] # Reordered headers
    for r in rows:
        # Reordered data to match the new headers
        data.append([r["test"], r["value"], r["unit"], r["range"], r["status"]])
    
    test_table = Table(data, colWidths=[150, 70, 70, 100, 80])
    test_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#FFFFFF")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.black),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("ALIGN", (0,0), (-1,-1), "CENTER"),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        # No grid lines
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
        ('RIGHTPADDING', (0, 0), (-1, -1), 6),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
    ]))
    
    # Check for alert status and apply colors
    for i in range(1, len(data)):
        status = data[i][4] # Status is now the 4th column (index 4)
        if status == "High" or status == "Low":
            test_table.setStyle(TableStyle([('BACKGROUND', (0, i), (-1, i), colors.HexColor("#FFCCCC"))]))
        elif status == "Normal":
            test_table.setStyle(TableStyle([('BACKGROUND', (0, i), (-1, i), colors.HexColor("#D4F4D3"))]))

    story.append(test_table)
    story.append(Spacer(1, 12))
    
    # Footer
    footer = Paragraph(LAB_FOOTNOTE, ParagraphStyle("foot", parent=normal, fontSize=8, textColor=colors.grey, alignment=1))
    story.append(footer)
    
    doc.build(story, onFirstPage=_all_pages_canvas, onLaterPages=_all_pages_canvas)
    
    return os.path.abspath(filepath)

def send_whatsapp_with_attachment(patient_name, mobile, filepath):
    """Sends a message with an attachment via WhatsApp Web (requires pyautogui)."""
    
    message = (
        f"Dear {patient_name}, your lab report is ready.\n"
        f"Please find the attached PDF: {os.path.basename(filepath)}"
    )
    encoded_msg = urllib.parse.quote(message)
    try:
        mobile = sanitize_mobile(mobile)
        url = f"https://web.whatsapp.com/send?phone={mobile}&text={encoded_msg}"
    except ValueError as e:
        messagebox.showerror("Error", str(e))
        return

    print(f"\n📤 Message Preview:\n{message}")
    print(f"🌐 WhatsApp URL: {url}")
    
    # Ask the user for confirmation before opening the browser tab.
    if messagebox.askyesno("Open WhatsApp Web", "Do you want to open WhatsApp Web to send this report?\n\nFile: " + filepath):
        webbrowser.open_new_tab(url)
        # Give the user time to navigate and attach the file manually
        time.sleep(2)
        messagebox.showinfo(
            "Manual Step Required",
            "The WhatsApp tab has opened in your browser. Please manually attach the PDF file and send the message.\n\n"
            "File path:\n"
            f"{filepath}"
        )

# ----------------------------
# UI: CustomTkinter
# ----------------------------
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

app = ctk.CTk()
app.title("🧪 HealthPlus - Laboratory Manager (Multi-panel)")
app.geometry("980x720")
app.minsize(900, 600)

# Header
header = ctk.CTkFrame(app, corner_radius=0)
header.pack(fill="x", padx=10, pady=8)
ctk.CTkLabel(header, text=LAB_NAME, font=("Segoe UI", 22, "bold")).pack(side="left", padx=12)
ctk.CTkLabel(header, text=f"{LAB_ADDRESS} • Contact: {LAB_PHONE}", font=("Segoe UI", 11)).pack(side="left", padx=10)

# Patient info frame
pframe = ctk.CTkFrame(app)
pframe.pack(fill="x", padx=12, pady=(6, 8))
pframe.grid_columnconfigure((0,1,2,3,4,5), weight=1)

ctk.CTkLabel(pframe, text="Patient Name").grid(row=0, column=0, padx=6, pady=6, sticky="w")
name_entry = ctk.CTkEntry(pframe, placeholder_text="e.g., Rahul Sharma")
name_entry.grid(row=0, column=1, padx=6, pady=6, sticky="ew")

ctk.CTkLabel(pframe, text="Age").grid(row=0, column=2, padx=6, pady=6, sticky="w")
age_entry = ctk.CTkEntry(pframe, placeholder_text="e.g., 32")
age_entry.grid(row=0, column=3, padx=6, pady=6, sticky="ew")

ctk.CTkLabel(pframe, text="Sex (M/F)").grid(row=0, column=4, padx=6, pady=6, sticky="w")
sex_entry = ctk.CTkEntry(pframe, placeholder_text="M / F")
sex_entry.grid(row=0, column=5, padx=6, pady=6, sticky="ew")

ctk.CTkLabel(pframe, text="Mobile").grid(row=1, column=0, padx=6, pady=6, sticky="w")
mobile_entry = ctk.CTkEntry(pframe, placeholder_text="+91XXXXXXXXXX or 10 digits")
mobile_entry.grid(row=1, column=1, padx=6, pady=6, sticky="ew")

# Panels selection (checkboxes)
panel_frame = ctk.CTkFrame(app)
panel_frame.pack(fill="x", padx=12, pady=(0,8))
ctk.CTkLabel(panel_frame, text="Select Panels (tick one or more):", font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=8, pady=6)

panel_vars = {}
for name in PANEL_NAMES + ["All"]:
    var = ctk.BooleanVar(value=False)
    # I have added a command to the checkbox to trigger the refresh
    cb = ctk.CTkCheckBox(panel_frame, text=name, variable=var, command=lambda: refresh_test_fields())
    cb.pack(side="left", padx=8)
    panel_vars[name] = var

# Dynamic tests area (scrollable)
tests_container = ctk.CTkScrollableFrame(app, label_text="Enter Test Values for Selected Panels")
tests_container.pack(fill="both", expand=True, padx=12, pady=8)
tests_container.grid_columnconfigure((0,1,2,3), weight=1)

entry_widgets = {}  # test_name -> entry widget

def refresh_test_fields():
    # Clear children
    for w in tests_container.winfo_children():
        w.destroy()
    entry_widgets.clear()

    # Decide selected panels
    selected = [p for p, v in panel_vars.items() if v.get()]
    if not selected:
        ctk.CTkLabel(tests_container, text="No panels selected. Tick panel checkboxes above to show fields.").grid(row=0, column=0, padx=8, pady=8)
        return

    # If 'All' selected, ignore others and use ALL_PANEL
    if panel_vars.get("All").get():
        selected_panels = ["All Tests"]
        tests_to_show = ALL_PANEL
    else:
        selected_panels = selected
        tests_to_show = {}
        for p in selected:
            if p in TESTS:
                tests_to_show.update(TESTS[p])
    
    # Header labels
    ctk.CTkLabel(tests_container, text="Test Name", anchor="w", width=250, font=("Segoe UI", 11, "bold")).grid(row=0, column=0, padx=6, pady=6, sticky="w")
    ctk.CTkLabel(tests_container, text="Value", anchor="w", font=("Segoe UI", 11, "bold")).grid(row=0, column=1, padx=6, pady=6, sticky="w")
    ctk.CTkLabel(tests_container, text="Unit", anchor="w", font=("Segoe UI", 11, "bold")).grid(row=0, column=2, padx=6, pady=6, sticky="w")
    ctk.CTkLabel(tests_container, text="Normal Range", anchor="w", font=("Segoe UI", 11, "bold")).grid(row=0, column=3, padx=6, pady=6, sticky="w")

    sex = (sex_entry.get() or "M").strip().upper()
    row = 1
    for test_name, meta in tests_to_show.items():
        unit = meta["unit"]
        rng = meta["range"]
        rng_text = get_range_text(rng, sex)

        ctk.CTkLabel(tests_container, text=test_name, anchor="w").grid(row=row, column=0, padx=6, pady=4, sticky="w")
        e = ctk.CTkEntry(tests_container, placeholder_text="Enter value")
        e.grid(row=row, column=1, padx=6, pady=4, sticky="ew")
        ctk.CTkLabel(tests_container, text=unit).grid(row=row, column=2, padx=6, pady=4, sticky="w")
        ctk.CTkLabel(tests_container, text=rng_text).grid(row=row, column=3, padx=6, pady=4, sticky="w")

        entry_widgets[test_name] = e
        row += 1

# Buttons
btn_frame = ctk.CTkFrame(app)
btn_frame.pack(fill="x", padx=12, pady=8)
btn_frame.grid_columnconfigure((0,1,2,3), weight=1)

def on_refresh():
    # This button now just exists for clarity and doesn't do the same as refresh_test_fields() anymore
    pass

def on_generate():
    name = name_entry.get().strip()
    age = age_entry.get().strip()
    sex = (sex_entry.get().strip() or "M").upper()
    mobile = mobile_entry.get().strip()
    if not name:
        messagebox.showerror("Missing", "Please enter patient name.")
        return
    if sex not in ("M", "F"):
        messagebox.showerror("Invalid Sex", "Enter Sex as M or F.")
        return
    if not mobile:
        messagebox.showerror("Missing", "Please enter mobile number.")
        return

    # Determine panels selected
    selected = [p for p, v in panel_vars.items() if v.get()]
    if not selected:
        messagebox.showerror("No Panels", "Select at least one panel.")
        return

    # Build rows for the new build_pdf function
    tests_to_use = ALL_PANEL if panel_vars.get("All").get() else {}
    if not panel_vars.get("All").get():
        for p in selected:
            if p in TESTS:
                tests_to_use.update(TESTS[p])
    
    rows = []
    for test_name, meta in tests_to_use.items():
        val_str = entry_widgets.get(test_name, tk.StringVar()).get()
        val, status = evaluate_value(val_str, meta["range"], sex)
        rows.append({
            "test": test_name,
            "value": val,
            "unit": meta["unit"],
            "range": get_range_text(meta["range"], sex),
            "status": status
        })

    # patient meta for the new build_pdf function
    patient = {
        "name": name,
        "age": age,
        "sex": sex,
        "mobile": mobile,
        "date": datetime.datetime.now().strftime("%Y-%m-%d"),
        "report_id": str(uuid.uuid4())[:8],
        "panels": selected
    }

    try:
        filepath = build_pdf(patient, rows)
        if filepath:
            messagebox.showinfo("Report Generated", f"Report saved successfully!\nFile: {filepath}")
        
            # Attempt to send via WhatsApp
            send_whatsapp_with_attachment(patient['name'], patient['mobile'], filepath)

    except Exception as e:
        messagebox.showerror("Error", f"An error occurred: {e}")
        
def on_toggle_theme():
    ctk.set_appearance_mode("Dark" if ctk.get_appearance_mode() == "Light" else "Light")

refresh_btn = ctk.CTkButton(btn_frame, text="Refresh Fields", command=on_refresh)
refresh_btn.grid(row=0, column=0, padx=8, pady=8, sticky="ew")

generate_btn = ctk.CTkButton(btn_frame, text="Generate PDF & Notify", command=on_generate)
generate_btn.grid(row=0, column=1, padx=8, pady=8, sticky="ew")

theme_btn = ctk.CTkButton(btn_frame, text="Toggle Theme", command=on_toggle_theme)
theme_btn.grid(row=0, column=2, padx=8, pady=8, sticky="ew")

open_reports_btn = ctk.CTkButton(btn_frame, text="Open Reports Folder", command=lambda: webbrowser.open(os.path.abspath(REPORTS_DIR)))
open_reports_btn.grid(row=0, column=3, padx=8, pady=8, sticky="ew")

# Initial load for fields
refresh_test_fields()

app.mainloop()
