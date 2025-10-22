import ttkbootstrap as ttkb
from ttkbootstrap.widgets import DateEntry
import sqlite3 as sq
from tkinter import BOTTOM, CENTER, NO, RIGHT, W, X, Scrollbar, Y, ttk
from tkinter import END, messagebox
from tkinter import Toplevel, filedialog
import datetime
import pandas as pd
from dateutil import parser
from ttkbootstrap.constants import *
from tkinter import StringVar
from datetime import date
import os
import zipfile
import tempfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from docx import Document
import re

conn = sq.connect("SSPEvidencija.db")

headers = '''CREATE TABLE IF NOT EXISTS Klijenti
                   (ID INT, klijent TEXT, mesto TEXT, adresa TEXT, invoice TEXT, kontakt_osoba TEXT, MKL_Z_akt DATE, MKL_Z_sl DATE, 
                    dok_MKLz TEXT, napomena_MKLz TEXT, MKLz_ver DATE, MKL_L_akt DATE, MKL_L_sl DATE, 
                    dok_MKLl TEXT, napomena_MKLl TEXT, MKLl_ver DATE) 
                  ''' # xxx_ver je datum kada stručno lice koje vodi firmu dobije potpisan i overen izveštaj/ispravu
conn.execute(headers)

root =ttkb.Window(themename="solar")
root.title("SSP EVIDENCIJA")

def _convert_docm_to_docx_temp(docm_path):
    """
    Create a temporary .docx package from a .docm by rewriting
    [Content_Types].xml to use the non-macro content-type.
    Returns path to the temporary .docx file.
    """
    tmpf = tempfile.NamedTemporaryFile(delete=False, suffix=".docx")
    tmpf.close()
    with zipfile.ZipFile(docm_path, 'r') as zin, \
         zipfile.ZipFile(tmpf.name, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                # Replace the macro-enabled document content-type with the regular docx one
                data = data.replace(
                    b"application/vnd.ms-word.document.macroEnabled.main+xml",
                    b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
                )
            zout.writestr(item, data)
    return tmpf.name

def load_docx_or_docm(filepath):
    """
    Returns a python-docx Document object for both .docx and .docm files.
    If .docm, creates a temporary .docx package with corrected content types.
    """
    if filepath.lower().endswith(".docm"):
        tmp_docx = _convert_docm_to_docx_temp(filepath)
        try:
            doc = Document(tmp_docx)
        finally:
            # remove temp file - python-docx reads the file during Document(...) call
            try:
                os.remove(tmp_docx)
            except Exception:
                pass
        return doc
    else:
        return Document(filepath)
    
def extract_report_info(filepath):
    """
    Extract report number, date, and title from the 2nd table in a DOCX file.
    
    Args:
        docx_path: Path to the DOCX file
        
    Returns:
        dict: Dictionary containing 'report_number', 'date', and 'title'
    """
    doc = Document(filepath)
    global report_number, date, title
    # Get the second table (index 1)
    if len(doc.tables) < 2:
        return {"error": "Document doesn't have at least 2 tables"}
    
    table = doc.tables[1]
    
    report_number = None
    date = None
    title = None
    
    # Extract the second line from the first cell (merged cell)
    first_cell = table.rows[0].cells[0]
    first_cell_text = first_cell.text.strip()
    lines = first_cell_text.split('\n')
    if len(lines) >= 2:
        title = lines[1].strip()
    
    # Pattern for report number: xxxx.AAA.YY
    report_pattern = r'\d{1,4}\.[A-Z]{2,3}\.\d{1,2}'
    
    # Pattern for date: DD.MM.YYYY
    date_pattern = r'\d{2}\.\d{2}\.\d{4}'
    
    # Iterate through all cells in the table
    for row in table.rows:
        for cell in row.cells:
            text = cell.text.strip()
            
            # Search for report number
            if not report_number:
                match = re.search(report_pattern, text)
                if match:
                    report_number = match.group()
            
            # Search for date
            if not date:
                match = re.search(date_pattern, text)
                if match:
                    date = match.group()
            
            # Break early if both found
            if report_number and date:
                break
        
        if report_number and date:
            break
    
    return {
        "report_number": report_number,
        "date": date,
        "title": title
    }


def extract_data_from_report(filepath, client_name_cb, adresa_cb, mesto_cb, br_ug_cb):
    """
    Reads all tables and expects relevant fields to be in 2-column tables:
    column 0 = label, column 1 = value.
    Fills the provided combobox/entry widgets.
    """
    try:
        doc = load_docx_or_docm(filepath)
    except Exception as e:
        messagebox.showerror("Error opening file", f"Could not open Word file:\n{e}")
        return

    # results
    client_name_val = ""
    adresa_val = ""
    mesto_val = ""
    br_ug_val = ""
    
    # Normalize helper
    def norm(s):
        return " ".join(s.replace("\xa0", " ").split()).strip()

    # iterate all tables, check first two columns only
    for table in doc.tables:
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            label = norm(row.cells[0].text).lower()
            value = norm(row.cells[1].text)

            if not label:
                continue

            # Matching permutations to be a bit tolerant to small differences
            if ("naziv i adresa sedišta korisnika" in label) or ("naziv i adresa sedišta" in label) or ("naziv i adresa" in label and "korisnik" in label):
                client_name_val = value

            elif ("adresa i mesto kontrolisanja" in label) or ("adresa i mesto" in label and "kontrol" in label) or ("adresa i mesto" in label):
                # split on first comma: left -> adresa, right -> mesto (trim)
                if "," in value:
                    parts = [p.strip() for p in value.split(",", 1)]
                    adresa_val, mesto_val = parts[0], parts[1]
                else:
                    # fallback: if there is a newline, sometimes place and city on next line
                    if "\n" in value:
                        parts = [p.strip() for p in value.split("\n", 1)]
                        adresa_val = parts[0]
                        mesto_val = parts[1] if len(parts) > 1 else ""
                    else:
                        adresa_val = value

            elif ("br. ugovora" in label) or ("ugovora / ponude" in label) or ("br ugovora" in label):
                br_ug_val = value

    # Populate the widgets (only set when we found something)
    if client_name_val:
        try:
            client_name_cb.set(client_name_val)
        except Exception:
            # if it's an Entry rather than combobox
            try:
                client_name_cb.delete(0, END); client_name_cb.insert(0, client_name_val)
            except Exception:
                pass

    if adresa_val:
        try:
            adresa_cb.set(adresa_val)
        except Exception:
            try:
                adresa_cb.delete(0, END); adresa_cb.insert(0, adresa_val)
            except Exception:
                pass

    if mesto_val:
        try:
            mesto_cb.set(mesto_val)
        except Exception:
            try:
                mesto_cb.delete(0, END); mesto_cb.insert(0, mesto_val)
            except Exception:
                pass

    if br_ug_val:
        try:
            br_ug_cb.delete(0, END); br_ug_cb.insert(0, br_ug_val)
        except Exception:
            try:
                br_ug_cb.set(br_ug_val)
            except Exception:
                pass
def fill_report_data():
    if report_number:
        try:
            activity_one_br_E.delete(0, END); activity_one_br_E.insert(0, report_number)
        except Exception:
            try:
                activity_one_br_E.set(report_number)
            except Exception:
                pass
   
def on_button_click():
    filepath = filedialog.askopenfilename(
        title="Izaberi Ispravu ili Stručni nalaz",
        filetypes=[("Word Documents", "*.docx *.docm")]
    )
    if not filepath:
        return
    extract_data_from_report(filepath, client_name, adresa_cb, mesto_cb, br_ug_cb)
    extract_report_info(filepath)
    fill_report_data()


 # v 0.1 GUI sređen, čita samo prvu tabelu sa podacima klijenta   

    


# main window
    
client_frame = ttkb.LabelFrame(root, text="PODACI O KLIJENTU")
client_frame.grid(row=0, column=0, padx=5, pady=5, sticky="s")

act_frame = ttkb.Notebook(root, bootstyle="secondary")
act_frame.grid(row=0, column=1, padx=5, pady=5, sticky="n")

act_frame_mkll = ttkb.Frame(act_frame)  # 1
act_frame_mklz = ttkb.Frame(act_frame)  # 2
act_frame_ppr = ttkb.Frame(act_frame)   # 3
act_frame_ppa = ttkb.Frame(act_frame)   # 4
act_frame_h = ttkb.Frame(act_frame)     # 5
act_frame_dp = ttkb.Frame(act_frame)    # 6
act_frame_det = ttkb.Frame(act_frame)   # 7
act_frame_gp = ttkb.Frame(act_frame)    # 8
act_frame_odm = ttkb.Frame(act_frame)   # 9
act_frame_Ex = ttkb.Frame(act_frame)    # 10

    # widgets for client frame
        # labels
client_label = ttkb.Label(client_frame, text="NAZIV KLIJENTA", width=25)
client_label.grid(row=0, column=0, columnspan=2, sticky=W)
mesto_label = ttkb.Label(client_frame, text="MESTO", width=25)
mesto_label.grid(row=2, column=0, columnspan=2, sticky=W)
adresa_label = ttkb.Label(client_frame, text="ADRESA", width=25)
adresa_label.grid(row=4, column=0, columnspan=2, sticky=W)
br_ug_label = ttkb.Label(client_frame, text="Br. Ugovora", width=20)
br_ug_label.grid(row=6, column=0, sticky=W)

        # comboboxes
client_name = ttkb.Combobox(client_frame, width=50)
client_name.grid(row=1, column=0, columnspan=2, padx=5, pady=5)

mesto_cb = ttkb.Combobox(client_frame, width=50)
mesto_cb.grid(row=3, column=0, columnspan=2, padx=5, pady=5)

adresa_cb = ttkb.Combobox(client_frame, width=50)
adresa_cb.grid(row=5, column=0, columnspan=2, padx=5, pady=5)

br_ug_cb = ttkb.Entry(client_frame, width=25)
br_ug_cb.grid(row=7, column=0, padx=5, pady=5, sticky="w")


    # widgets for activitie frame
        # labels
activity_one_pos = ttkb.Label(act_frame_mkll, text="POSLEDNJE", width=20)
activity_one_pos.grid(row=0, column=0, sticky="news")
activity_one_nxt = ttkb.Label(act_frame_mkll, text="SLEDEĆE", width=20)
activity_one_nxt.grid(row=0, column=1, sticky="news")
activity_one_br = ttkb.Label(act_frame_mkll, text="Br. Isprave", width=20)
activity_one_br.grid(row=0, column=2, sticky="news")
activity_one_prim = ttkb.Label(act_frame_mkll, text="NAPOMENE:")
activity_one_prim.grid(row=2, column=0, columnspan=3, sticky="w")

activity_two_pos = ttkb.Label(act_frame_mklz, text="POSLEDNJE", width=20)
activity_two_pos.grid(row=0, column=0, sticky="news")
activity_two_nxt = ttkb.Label(act_frame_mklz, text="SLEDEĆE", width=20)
activity_two_nxt.grid(row=0, column=1, sticky="news")
activity_two_br = ttkb.Label(act_frame_mklz, text="Br. Isprave", width=20)
activity_two_br.grid(row=0, column=2, sticky="news")
activity_two_prim = ttkb.Label(act_frame_mklz, text="NAPOMENE:")
activity_two_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_3_pos = ttkb.Label(act_frame_ppr, text="POSLEDNJE", width=20)
activity_3_pos.grid(row=0, column=0, sticky="news")
activity_3_nxt = ttkb.Label(act_frame_ppr, text="SLEDEĆE", width=20)
activity_3_nxt.grid(row=0, column=1, sticky="news")
activity_3_br = ttkb.Label(act_frame_ppr, text="Br. Isprave", width=20)
activity_3_br.grid(row=0, column=2, sticky="news")
activity_3_prim = ttkb.Label(act_frame_ppr, text="NAPOMENE:")
activity_3_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_4_pos = ttkb.Label(act_frame_ppa, text="POSLEDNJE", width=20)
activity_4_pos.grid(row=0, column=0, sticky="news")
activity_4_nxt = ttkb.Label(act_frame_ppa, text="SLEDEĆE", width=20)
activity_4_nxt.grid(row=0, column=1, sticky="news")
activity_4_br = ttkb.Label(act_frame_ppa, text="Br. Isprave", width=20)
activity_4_br.grid(row=0, column=2, sticky="news")
activity_4_prim = ttkb.Label(act_frame_ppa, text="NAPOMENE:")
activity_4_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_5_pos = ttkb.Label(act_frame_h, text="POSLEDNJE", width=20)
activity_5_pos.grid(row=0, column=0, sticky="news")
activity_5_nxt = ttkb.Label(act_frame_h, text="SLEDEĆE", width=20)
activity_5_nxt.grid(row=0, column=1, sticky="news")
activity_5_br = ttkb.Label(act_frame_h, text="Br. Isprave", width=20)
activity_5_br.grid(row=0, column=2, sticky="news")
activity_5_prim = ttkb.Label(act_frame_h, text="NAPOMENE:")
activity_5_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_6_pos = ttkb.Label(act_frame_dp, text="POSLEDNJE", width=20)
activity_6_pos.grid(row=0, column=0, sticky="news")
activity_6_nxt = ttkb.Label(act_frame_dp, text="SLEDEĆE", width=20)
activity_6_nxt.grid(row=0, column=1, sticky="news")
activity_6_br = ttkb.Label(act_frame_dp, text="Br. Isprave", width=20)
activity_6_br.grid(row=0, column=2, sticky="news")
activity_6_prim = ttkb.Label(act_frame_dp, text="NAPOMENE:")
activity_6_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_7_pos = ttkb.Label(act_frame_det, text="POSLEDNJE", width=20)
activity_7_pos.grid(row=0, column=0, sticky="news")
activity_7_nxt = ttkb.Label(act_frame_det, text="SLEDEĆE", width=20)
activity_7_nxt.grid(row=0, column=1, sticky="news")
activity_7_br = ttkb.Label(act_frame_det, text="Br. Isprave", width=20)
activity_7_br.grid(row=0, column=2, sticky="news")
activity_7_prim = ttkb.Label(act_frame_det, text="NAPOMENE:")
activity_7_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_8_pos = ttkb.Label(act_frame_gp, text="POSLEDNJE", width=20)
activity_8_pos.grid(row=0, column=0, sticky="news")
activity_8_nxt = ttkb.Label(act_frame_gp, text="SLEDEĆE", width=20)
activity_8_nxt.grid(row=0, column=1, sticky="news")
activity_8_br = ttkb.Label(act_frame_gp, text="Br. Isprave", width=20)
activity_8_br.grid(row=0, column=2, sticky="news")
activity_8_prim = ttkb.Label(act_frame_gp, text="NAPOMENE:")
activity_8_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_9_pos = ttkb.Label(act_frame_odm, text="POSLEDNJE", width=20)
activity_9_pos.grid(row=0, column=0, sticky="news")
activity_9_nxt = ttkb.Label(act_frame_odm, text="SLEDEĆE", width=20)
activity_9_nxt.grid(row=0, column=1, sticky="news")
activity_9_br = ttkb.Label(act_frame_odm, text="Br. Isprave", width=20)
activity_9_br.grid(row=0, column=2, sticky="news")
activity_9_prim = ttkb.Label(act_frame_odm, text="NAPOMENE:")
activity_9_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_10_pos = ttkb.Label(act_frame_Ex, text="POSLEDNJE", width=20)
activity_10_pos.grid(row=0, column=0, sticky="news")
activity_10_nxt = ttkb.Label(act_frame_Ex, text="SLEDEĆE", width=20)
activity_10_nxt.grid(row=0, column=1, sticky="news")
activity_10_br = ttkb.Label(act_frame_Ex, text="Br. Isprave", width=20)
activity_10_br.grid(row=0, column=2, sticky="news")
activity_10_prim = ttkb.Label(act_frame_Ex, text="NAPOMENE:")
activity_10_prim.grid(row=2, column=0, columnspan=2, sticky="w")

        # Entry
activity_one_POS_E = ttkb.Entry(act_frame_mkll, width=20, bootstyle="primary")
activity_one_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_one_NXT_E = ttkb.Entry(act_frame_mkll, width=20, bootstyle="primary")
activity_one_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_one_br_E = ttkb.Entry(act_frame_mkll, width=20, bootstyle="primary")
activity_one_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_one_nap = ttkb.Text(act_frame_mkll, width=70, height=6)
activity_one_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_two_POS_E = ttkb.Entry(act_frame_mklz, width=20, bootstyle="primary")
activity_two_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_two_NXT_E = ttkb.Entry(act_frame_mklz, width=20, bootstyle="primary")
activity_two_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_two_br_E = ttkb.Entry(act_frame_mklz, width=20, bootstyle="primary")
activity_two_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_two_nap = ttkb.Text(act_frame_mklz, width=70, height=6)
activity_two_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_3_POS_E = ttkb.Entry(act_frame_ppr, width=20, bootstyle="primary")
activity_3_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_3_NXT_E = ttkb.Entry(act_frame_ppr, width=20, bootstyle="primary")
activity_3_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_3_br_E = ttkb.Entry(act_frame_ppr, width=20, bootstyle="primary")
activity_3_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_3_nap = ttkb.Text(act_frame_ppr, width=70, height=6)
activity_3_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_4_POS_E = ttkb.Entry(act_frame_ppa, width=20, bootstyle="primary")
activity_4_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_4_NXT_E = ttkb.Entry(act_frame_ppa, width=20, bootstyle="primary")
activity_4_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_4_br_E = ttkb.Entry(act_frame_ppa, width=20, bootstyle="primary")
activity_4_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_4_nap = ttkb.Text(act_frame_ppa, width=70, height=6)
activity_4_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_5_POS_E = ttkb.Entry(act_frame_h, width=20, bootstyle="primary")
activity_5_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_5_NXT_E = ttkb.Entry(act_frame_h, width=20, bootstyle="primary")
activity_5_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_5_br_E = ttkb.Entry(act_frame_h, width=20, bootstyle="primary")
activity_5_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_5_nap = ttkb.Text(act_frame_h, width=70, height=6)
activity_5_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_6_POS_E = ttkb.Entry(act_frame_dp, width=20, bootstyle="primary")
activity_6_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_6_NXT_E = ttkb.Entry(act_frame_dp, width=20, bootstyle="primary")
activity_6_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_6_br_E = ttkb.Entry(act_frame_dp, width=20, bootstyle="primary")
activity_6_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_6_nap = ttkb.Text(act_frame_dp, width=70, height=6)
activity_6_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_7_POS_E = ttkb.Entry(act_frame_det, width=20, bootstyle="primary")
activity_7_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_7_NXT_E = ttkb.Entry(act_frame_det, width=20, bootstyle="primary")
activity_7_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_7_br_E = ttkb.Entry(act_frame_det, width=20, bootstyle="primary")
activity_7_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_7_nap = ttkb.Text(act_frame_det, width=70, height=6)
activity_7_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_8_POS_E = ttkb.Entry(act_frame_gp, width=20, bootstyle="primary")
activity_8_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_8_NXT_E = ttkb.Entry(act_frame_gp, width=20, bootstyle="primary")
activity_8_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_8_br_E = ttkb.Entry(act_frame_gp, width=20, bootstyle="primary")
activity_8_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_8_nap = ttkb.Text(act_frame_gp, width=70, height=6)
activity_8_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_9_POS_E = ttkb.Entry(act_frame_odm, width=20, bootstyle="primary")
activity_9_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_9_NXT_E = ttkb.Entry(act_frame_odm, width=20, bootstyle="primary")
activity_9_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_9_br_E = ttkb.Entry(act_frame_odm, width=20, bootstyle="primary")
activity_9_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_9_nap = ttkb.Text(act_frame_odm, width=70, height=6)
activity_9_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_10_POS_E = ttkb.Entry(act_frame_Ex, width=20, bootstyle="primary")
activity_10_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_10_NXT_E = ttkb.Entry(act_frame_Ex, width=20, bootstyle="primary")
activity_10_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_10_br_E = ttkb.Entry(act_frame_Ex, width=20, bootstyle="primary")
activity_10_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_10_nap = ttkb.Text(act_frame_Ex, width=70, height=6)
activity_10_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

        # buttons
                # komanda za ažuriranje treba da izabrani stručni nalaz/ispravu, 
                # isčita i upiše podatke u odgovarajuća polja i zatim zapamti u bazi nove unose
update_btn = ttkb.Button(act_frame_mkll, width=10, text="AŽURIRAJ", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_mklz, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_ppr, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_ppa, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_h, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_dp, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_det, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_gp, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_odm, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")          
update_btn = ttkb.Button(act_frame_Ex, width=10, text="AŽURIRAJ")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
u_listu_btn = ttkb.Button(client_frame, width=20, text="ZAPAMTI", bootstyle="outline toolbutton")
u_listu_btn.grid(row=7, column=1, padx=10, pady=10, sticky="e")  

# adding frames to tabs
act_frame.add(act_frame_mkll, text="MKL L")
act_frame.add(act_frame_mklz, text="MKL Z")
act_frame.add(act_frame_ppr, text="P P R")
act_frame.add(act_frame_ppa, text="P P A")
act_frame.add(act_frame_h, text="  H  ")
act_frame.add(act_frame_dp, text="  DP  ")
act_frame.add(act_frame_det, text=" DET ")
act_frame.add(act_frame_gp, text="  GP  ")
act_frame.add(act_frame_odm, text=" ODM ")
act_frame.add(act_frame_Ex, text="  Ex  ")


root.mainloop()