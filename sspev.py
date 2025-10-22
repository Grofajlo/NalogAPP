import ttkbootstrap as ttkb
from ttkbootstrap.widgets import DateEntry
import sqlite3 as sq
from tkinter import BOTTOM, CENTER, NO, RIGHT, W, X, Scrollbar, Y
from tkinter import END, messagebox, Toplevel, Listbox, Button, Label, END, SINGLE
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
from dateutil.relativedelta import relativedelta
import calendar
from datetime import datetime
from difflib import SequenceMatcher
import unicodedata

conn = sq.connect("SSPEvidencija.db")
headers = '''CREATE TABLE IF NOT EXISTS Klijenti
                   (
                   ID INT, klijent TEXT, mesto TEXT, adresa TEXT, invoice TEXT, kontakt_osoba TEXT, 
                   MKL_Z_akt DATE, MKL_Z_sl DATE, MKLz_dok TEXT, MKLz_napomena TEXT, MKLz_ver DATE, 
                   MKL_L_akt DATE, MKL_L_sl DATE, MKLl_dok TEXT, MKLl_napomena TEXT, MKLl_ver DATE,
                   ppr_akt DATE, ppr_sl DATE, ppr_dok TEXT, ppr_napomena TEXT, ppr_ver DATE, 
                   ppa_akt DATE, ppa_sl DATE, ppa_dok TEXT, ppa_napomena TEXT, ppa_ver DATE, 
                   h_akt DATE, h_sl DATE, h_dok TEXT, h_napomena TEXT, h_ver DATE,
                   dp_akt DATE, dp_sl DATE, dp_dok TEXT, dp_napomena TEXT, dp_ver DATE,
                   det_akt DATE, det_sl DATE, det_dok TEXT, det_napomena TEXT, det_ver DATE,
                   gp_akt DATE, gp_sl DATE, gp_dok TEXT, gp_napomena TEXT, gp_ver DATE,
                   odm_akt DATE, odm_sl DATE, odm_dok TEXT, odm_napomena TEXT, odm_ver DATE,
                   ex_akt DATE, ex_sl DATE, ex_dok TEXT, ex_napomena TEXT, ex_ver DATE)
                  '''
conn.execute(headers)
c = conn.cursor()


root = ttkb.Window(themename="solar")
root.title("SSP EVIDENCIJA")
root.maxsize(width=root.winfo_screenwidth(), height=root.winfo_screenheight())

BASE_COLUMNS = [
    "ID", "klijent", "mesto", "adresa", "invoice", "kontakt_osoba"
]

def update_tree_columns(tree, tab_prefix):
    """
    Rebuild Treeview columns based on selected tab prefix.
    """
    # Clear current columns
    for col in tree["columns"]:
        tree.heading(col, text="")
        tree.column(col, width=0)

    # Define new column list
    new_columns = BASE_COLUMNS + ACTIVITY_COLUMNS.get(tab_prefix, [])
    tree["columns"] = new_columns

    # Width presets
    narrow_cols = {"ID", "mesto", "invoice", "h_akt", "h_sl", "ppa_akt", "ppa_sl", "ppr_akt", "ppr_sl"}
    medium_cols = {"adresa", "kontakt_osoba", "dok", "ver"}
    wide_cols = {"klijent", "napomena"}

    # Build headers and widths
    for col in new_columns:
        tree.heading(col, text=col)

        if col in narrow_cols:
            width = 50
        elif any(word in col for word in wide_cols):
            width = 110
        elif col in medium_cols or any(word in col for word in medium_cols):
            width = 100
        else:
            width = 100

        tree.column(col, width=width, anchor="w", stretch=False)

    # Define new column list
    new_columns = BASE_COLUMNS + ACTIVITY_COLUMNS.get(tab_prefix, [])
    tree["columns"] = new_columns

    # Rebuild headers
    for col in new_columns:
        tree.heading(col, text=col)
        tree.column(col, width=50, anchor="w")

def populate_tree(tree, tab_prefix):
    """
    Populate the Treeview with data from the Klijenti table.
    Always sorted alphabetically by client name (klijent).
    """
    conn = sq.connect("SSPEvidencija.db")
    cur = conn.cursor()

    cols = BASE_COLUMNS + ACTIVITY_COLUMNS.get(tab_prefix, [])
    query = f"SELECT {', '.join(cols)} FROM Klijenti ORDER BY LOWER(klijent) ASC"
    cur.execute(query)
    rows = cur.fetchall()
    conn.close()

    # Clear old rows
    for item in tree.get_children():
        tree.delete(item)

    # Insert new rows
    for row in rows:
        tree.insert("", "end", values=row)


def create_dynamic_tree(tree_frame):
    """
    Creates a responsive, scrollable Treeview inside tree_frame.
    - Fits to window size (resizes automatically)
    - Scrolls horizontally and vertically
    - Prevents columns from overflowing the window
    """

    # --- Container to hold Treeview + scrollbars ---
    container = ttk.Frame(tree_frame)
    container.pack(fill="both", expand=True)

    tree = ttkb.Treeview(container, show="headings", bootstyle="success")

    y_scroll = ttk.Scrollbar(container, orient="vertical", command=tree.yview)
    x_scroll = ttk.Scrollbar(container, orient="horizontal", command=tree.xview)
    tree.configure(yscroll=y_scroll.set, xscroll=x_scroll.set)

    tree.grid(row=0, column=0, sticky="nsew")
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")

    container.rowconfigure(0, weight=1)
    container.columnconfigure(0, weight=1)

    tree["columns"] = []
    tree.column("#0", width=0, stretch=False)

    def on_resize(event):
        total_width = event.width
        cols = tree["columns"]
        if not cols:
            return
        for col in cols:
            if col in ("klijent", "adresa"):
                tree.column(col, width=int(total_width * 0.25))
            elif col in ("mesto", "invoice", "ID"):
                tree.column(col, width=80)
            else:
                tree.column(col, width=110)

    tree.bind("<Configure>", on_resize)

    return tree

def auto_resize_columns(event):
    total_width = event.width
    col_count = len(tree["columns"])
    if col_count > 0:
        avg_width = max(50, total_width // col_count)
        for col in tree["columns"]:
            tree.column(col, width=avg_width)

def resize_main_columns(event):
    total_width = event.width
    base_cols = ["klijent", "adresa"]
    for col in tree["columns"]:
        if col in base_cols:
            tree.column(col, width=int(total_width * 0.25))  # 25% of window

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
        filepath: Path to the DOCX file
        
    Returns:
        dict: Dictionary containing 'report_number', 'date', and 'title'
    """
    try:
        doc = load_docx_or_docm(filepath)
    except Exception as e:
        messagebox.showerror("Error", f"Could not open file:\n{e}")
        return {"report_number": None, "date": None, "title": None}
    
    # Get the second table (index 1)
    if len(doc.tables) < 2:
        return {"report_number": None, "date": None, "title": None}
    
    table = doc.tables[1]
    
    report_number = None
    date_val = None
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
            if not date_val:
                match = re.search(date_pattern, text)
                if match:
                    date_val = match.group()
            
            # Break early if both found
            if report_number and date_val:
                break
        
        if report_number and date_val:
            break
    
    return {
        "report_number": report_number,
        "date": date_val,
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

def adjust_weekend(date_obj):
    """If date falls on Saturday or Sunday, move it to Friday or Monday."""
    if date_obj.weekday() == 5:  # Saturday
        return date_obj - relativedelta(days=1)
    elif date_obj.weekday() == 6:  # Sunday
        return date_obj + relativedelta(days=1)
    return date_obj

def fill_report_data(report_info):
    """
    Fill the appropriate widgets based on the title extracted from the report.
    Also auto-fills *_NXT_E with +6 months from *_POS_E.
    """
    report_number = report_info.get("report_number")
    date_val = report_info.get("date")
    title = report_info.get("title")

    if not title:
        messagebox.showwarning("Warning", "Could not determine report type from title.")
        return

    # Normalize title for comparison
    title_lower = title.lower()

    # Map titles to the correct activity frame widgets
    br_widget = None
    pos_widget = None
    nxt_widget = None

    if "mobilnih uređaja za gašenje požara" in title_lower:  # tab 4
        br_widget = activity_4_br_E
        pos_widget = activity_4_POS_E
        nxt_widget = activity_4_NXT_E
    elif "hidrantske mreže za gašenje požara" in title_lower:  # tab 5
        br_widget = activity_5_br_E
        pos_widget = activity_5_POS_E
        nxt_widget = activity_5_NXT_E
    elif "automatsko otkrivanje i dojavu požara" in title_lower:  # tab 6
        br_widget = activity_6_br_E
        pos_widget = activity_6_POS_E
        nxt_widget = activity_6_NXT_E
    elif "detekciju eksplozivnih i zapaljivih gasova" in title_lower:  # tab 7
        br_widget = activity_7_br_E
        pos_widget = activity_7_POS_E
        nxt_widget = activity_7_NXT_E
    elif "instalacija i uređaja za gašenje požara" in title_lower and "mobilnih" not in title_lower:  # tab 8
        br_widget = activity_8_br_E
        pos_widget = activity_8_POS_E
        nxt_widget = activity_8_NXT_E
    elif "odvođenje dima i toplote" in title_lower:  # tab 9
        br_widget = activity_9_br_E
        pos_widget = activity_9_POS_E
        nxt_widget = activity_9_NXT_E
    elif "zonama opasnosti od eksplozija" in title_lower:  # tab 10
        br_widget = activity_10_br_E
        pos_widget = activity_10_POS_E
        nxt_widget = activity_10_NXT_E
    else:
        messagebox.showinfo("Info", f"Report title not recognized:\n{title}")
        return

    # Fill the widgets
    if br_widget and report_number:
        try:
            br_widget.delete(0, END)
            br_widget.insert(0, report_number)
        except Exception as e:
            print(f"Error filling report number: {e}")

    if pos_widget and date_val:
        try:
            pos_widget.delete(0, END)
            pos_widget.insert(0, date_val)

            # --- Auto-fill NXT_E (+6 months, adjust weekend) ---
            try:
                pos_date = datetime.strptime(date_val, "%d.%m.%Y")
                nxt_date = pos_date + relativedelta(months=+6)
                nxt_date = adjust_weekend(nxt_date)
                nxt_val = nxt_date.strftime("%d.%m.%Y")

                if nxt_widget:
                    nxt_widget.delete(0, END)
                    nxt_widget.insert(0, nxt_val)
            except ValueError:
                pass  # date format invalid, ignore
        except Exception as e:
            print(f"Error filling date: {e}")

# sve što se dešava pri učitavanju izveštaja
def on_button_click():
    """
    Opens a Word report, extracts client info, fills widgets,
    and automatically fills kontakt osoba.
    Prefers contact from the first matching name (≥0.85) that has kontakt_osoba filled;
    if none have contact, uses the most similar one overall.
    """

    filepath = filedialog.askopenfilename(
        title="Izaberi Ispravu ili Stručni nalaz",
        filetypes=[("Word Documents", "*.docx *.docm")]
    )
    if not filepath:
        return

    try:
        extract_data_from_report(filepath, client_name, adresa_cb, mesto_cb, br_ug_cb)
        klijent_val = client_name.get().strip()
        if not klijent_val:
            return

        short_name = klijent_val.split(",")[0].strip()

        # --- Strong normalization ---
        import unicodedata, re
        def strong_normalize(text):
            if not text:
                return ""
            text = unicodedata.normalize("NFKD", text)
            text = text.lower()
            trans = str.maketrans("абвгдезиклмнопрстуфхј", "abvgdeziklmnoprstufhj")
            text = text.translate(trans)
            text = re.sub(r"[^a-z0-9\s]", " ", text)
            text = re.sub(r"\s+", " ", text).strip()
            return text

        def ratio(a, b):
            a_n = strong_normalize(a)
            b_n = strong_normalize(b)
            if not a_n and not b_n:
                return 1.0
            if not a_n or not b_n:
                return 0.0
            return SequenceMatcher(None, a_n, b_n).ratio()

        conn = sq.connect("SSPEvidencija.db")
        cur = conn.cursor()
        cur.execute("SELECT klijent, kontakt_osoba FROM Klijenti")
        rows = cur.fetchall()

        best_contact = None
        best_ratio = 0.0
        best_name = ""

        # first pass: try to find filled kontakt_osoba
        for db_name, db_contact in rows:
            if not db_name:
                continue
            db_short = db_name.split(",")[0].strip()
            sim = ratio(short_name, db_short)
            if sim >= 0.85 and db_contact and db_contact.strip():
                best_contact = db_contact.strip()
                best_ratio = sim
                best_name = db_short
                break
            if sim > best_ratio:  # remember highest ratio overall
                best_ratio = sim
                best_name = db_short
                best_contact = db_contact.strip() if db_contact else None

        print(f"[DEBUG] Short name='{short_name}' → Best match='{best_name}' (ratio={best_ratio:.2f}) contact='{best_contact}'")

        if best_contact:
            kontakt_E.delete(0, "end")
            kontakt_E.insert(0, best_contact)

        # Set next available ID
        cur.execute("SELECT MAX(ID) FROM Klijenti")
        max_id = cur.fetchone()[0]
        next_id = (max_id + 1) if max_id else 1
        id_klijent_E.delete(0, "end")
        id_klijent_E.insert(0, str(next_id))

        conn.close()

        try:
            report_info = extract_report_info(filepath)
            fill_report_data(report_info)
        except Exception:
            pass

    except Exception as e:
        messagebox.showerror("Greška", f"Greška prilikom učitavanja izveštaja:\n{e}")
    finally:
        try:
            conn.close()
        except Exception:
            pass


def normalize_text(text):
    """Cleans and normalizes text for fuzzy comparison."""
    if not text:
        return ""
    text = text.lower().strip()
    # remove punctuation, 'doo', 'd.o.o.', 'br', etc.
    text = re.sub(r"[^a-z0-9šđčćž\s]", "", text)
    text = re.sub(r"\b(d\.?o\.?o\.?|doo|br|broj|ulica|ul\.)\b", "", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()

def similar(a, b):
    """Returns True if two strings are similar enough."""
    if not a or not b:
        return False
    return normalize_text(a) in normalize_text(b) or normalize_text(b) in normalize_text(a)

def choose_duplicate_popup(matches):
    popup = Toplevel()
    popup.title("Mogući duplikati")
    popup.geometry("1200x600")
    popup.grab_set()

    Label(popup, text="Odaberite klijenta za ažuriranje ili kliknite 'Novi klijent':",
          font=("Segoe UI", 10, "bold")).pack(pady=5)

    listbox = Listbox(popup, selectmode=SINGLE, width=300, height=10)
    listbox.pack(pady=10)

    for rid, name, city, addr, sim in matches:
        listbox.insert(END, f"{name} | {city} | {addr} | Sličnost: {round(sim * 100)}%")

    selected = {"rowid": None}

    def select_existing():
        try:
            idx = listbox.curselection()[0]
            selected["rowid"] = matches[idx][0]
        except IndexError:
            selected["rowid"] = None
        popup.destroy()

    def insert_new():
        selected["rowid"] = None
        popup.destroy()

    Button(popup, text="Ažuriraj odabranog", command=select_existing, width=20).pack(side="left", padx=20, pady=10)
    Button(popup, text="Novi klijent", command=insert_new, width=20).pack(side="right", padx=20, pady=10)

    popup.wait_window()
    return selected["rowid"]

def insert_or_update_client(activity_prefix: str):
    """
    Final insert/update logic:
    - Uses fuzzy matching (name/address/city weighted) to find existing client rows.
    - If multiple matches -> opens choose_duplicate_popup for selection.
    - If single high-confidence match -> auto-update.
    - If single medium-confidence match -> asks yes/no.
    - If no match or user chooses "Novi klijent" -> inserts new row with next free ID.
    - Always attaches activity data to the chosen client row (one row per client/location).
    - Refreshes tree and focuses the affected row, then sets id_klijent_E to next free ID.
    """
    try:
        conn = sq.connect("SSPEvidencija.db")
        cur = conn.cursor()

        # --- Read form values ---
        klijent_val = client_name.get().strip()
        mesto_val = mesto_cb.get().strip()
        adresa_val = adresa_cb.get().strip()
        invoice_val = br_ug_cb.get().strip()
        kontakt_val = kontakt_E.get().strip() if 'kontakt_E' in globals() else ""

        # Map activity widgets
        widgets = activity_widgets.get(activity_prefix)
        if not widgets:
            messagebox.showerror("Greška", f"Nema definisanih widgeta za prefiks '{activity_prefix}'.")
            return

        def safe_get(widget):
            if widget is None:
                return ""
            if isinstance(widget, tk.Text):
                return widget.get("1.0", "end-1c").strip()
            # DateEntry in your code exposes .entry
            if hasattr(widget, "entry"):
                try:
                    return widget.entry.get().strip()
                except Exception:
                    pass
            try:
                return widget.get().strip()
            except Exception:
                return ""

        act_akt = safe_get(widgets.get("POS"))
        act_sl = safe_get(widgets.get("NXT"))
        act_dok = safe_get(widgets.get("BR"))
        act_nap = safe_get(widgets.get("NAP"))
        act_ver = safe_get(widgets.get("VER"))

        # --- Fuzzy matching helper (use SequenceMatcher ratio) ---
        def sim_ratio(a, b):
            a_n = normalize_text(a or "")
            b_n = normalize_text(b or "")
            if not a_n and not b_n:
                return 1.0
            if not a_n or not b_n:
                return 0.0
            return SequenceMatcher(None, a_n, b_n).ratio()

        # --- Collect candidate matches from DB ---
        cur.execute("SELECT ID, klijent, mesto, adresa FROM Klijenti")
        rows = cur.fetchall()

        matches = []
        for db_id, db_name, db_city, db_addr in rows:
            name_sim = sim_ratio(db_name, klijent_val)
            city_sim = sim_ratio(db_city, mesto_val)
            addr_sim = sim_ratio(db_addr, adresa_val)
            overall = (name_sim * 0.5) + (addr_sim * 0.3) + (city_sim * 0.2)
            # only consider if some similarity exists
            if overall >= 0.60:
                matches.append((db_id, db_name, db_city, db_addr, overall, name_sim, addr_sim, city_sim))

        # --- Decide which ID to use ---
        chosen_id = None
        if not matches:
            chosen_id = None  # means create new
        elif len(matches) == 1:
            db_id, db_name, db_city, db_addr, overall, ns, adrs, cs = matches[0]
            if overall >= 0.85:
                chosen_id = db_id        # very confident -> auto use
            elif overall >= 0.75:
                # medium confidence -> ask yes/no
                ans = messagebox.askyesno(
                    "Mogući duplikat",
                    f"Pronađen je sličan zapis:\n\n"
                    f"'{db_name}' | {db_city} | {db_addr}\n\n"
                    f"Sličnost: {round(overall*100)}%\n\n"
                    "Da li želite da ažurirate taj zapis?"
                )
                if ans:
                    chosen_id = db_id
                else:
                    chosen_id = None
            else:
                chosen_id = None
        else:
            # multiple candidates -> show chooser popup
            # prepare matches list in format expected by choose_duplicate_popup
            popup_matches = [(m[0], m[1], m[2], m[3], m[4]) for m in matches]
            sel = choose_duplicate_popup(popup_matches)
            # choose_duplicate_popup returns selected rowid or None for new
            chosen_id = sel

        # --- If no chosen existing ID -> allocate next free ID ---
        if chosen_id is None:
            cur.execute("SELECT MAX(ID) FROM Klijenti")
            max_id = cur.fetchone()[0]
            target_id = int((max_id + 1) if max_id else 1)
            is_update = False
        else:
            target_id = int(chosen_id)
            is_update = True

        # --- Perform update or insert ---
        if is_update:
            # Update only client basic info and the activity columns for this prefix
            cur.execute(f"""
                UPDATE Klijenti SET
                    klijent=?, mesto=?, adresa=?, invoice=?, kontakt_osoba=?,
                    {activity_prefix}_akt=?, {activity_prefix}_sl=?, {activity_prefix}_dok=?,
                    {activity_prefix}_napomena=?, {activity_prefix}_ver=?
                WHERE ID=?
            """, (
                klijent_val, mesto_val, adresa_val, invoice_val, kontakt_val,
                act_akt, act_sl, act_dok, act_nap, act_ver, target_id
            ))
            conn.commit()
            msg = f"Ažuriran postojeći klijent (ID {target_id})."
        else:
            cur.execute(f"""
                INSERT INTO Klijenti (
                    ID, klijent, mesto, adresa, invoice, kontakt_osoba,
                    {activity_prefix}_akt, {activity_prefix}_sl,
                    {activity_prefix}_dok, {activity_prefix}_napomena, {activity_prefix}_ver
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                target_id, klijent_val, mesto_val, adresa_val,
                invoice_val, kontakt_val,
                act_akt, act_sl, act_dok, act_nap, act_ver
            ))
            conn.commit()
            msg = f"Dodat novi klijent (ID {target_id})."

        # --- Refresh tree and focus the affected row ---
        update_tree_columns(tree, activity_prefix)
        populate_tree(tree, activity_prefix)

        for item in tree.get_children():
            vals = tree.item(item, "values")
            if vals and str(vals[0]) == str(target_id):
                tree.selection_set(item)
                tree.focus(item)
                tree.see(item)
                break

        # --- Show feedback ---
        messagebox.showinfo("Uspeh", msg)

        # --- Set ID input to next free for the next new entry ---
        cur.execute("SELECT MAX(ID) FROM Klijenti")
        max_id2 = cur.fetchone()[0]
        next_id = int((max_id2 + 1) if max_id2 else 1)
        id_klijent_E.delete(0, "end")
        id_klijent_E.insert(0, str(next_id))

    except Exception as e:
        messagebox.showerror("Greška", f"Greška prilikom čuvanja klijenta:\n{e}")
    finally:
        try:
            conn.close()
        except Exception:
            pass

def on_tree_select(event, tree, client_name, mesto_cb, adresa_cb, br_ug_cb, kontakt_E, conn, notebook=None):
    """
    Populate all widgets when a tree row is selected and auto-switch to the
    tab whose activity column contains data (if any).
    Accepts optional 'notebook' (ttk.Notebook/ttkbootstrap.Notebook) to switch tabs.
    """

    selected = tree.focus()
    if not selected:
        return

    vals = tree.item(selected, "values")
    if not vals or len(vals) < 6:
        return

    ID_val, klijent_val, mesto_val, adresa_val, invoice_val, kontakt_val = vals[:6]

    # fill base widgets
    id_klijent_E.delete(0, "end")
    id_klijent_E.insert(0, ID_val)
    try:
        client_name.set(klijent_val)
    except Exception:
        try:
            client_name.delete(0, END); client_name.insert(0, klijent_val)
        except Exception:
            pass
    try:
        mesto_cb.set(mesto_val)
    except Exception:
        try:
            mesto_cb.delete(0, END); mesto_cb.insert(0, mesto_val)
        except Exception:
            pass
    try:
        adresa_cb.set(adresa_val)
    except Exception:
        try:
            adresa_cb.delete(0, END); adresa_cb.insert(0, adresa_val)
        except Exception:
            pass

    br_ug_cb.delete(0, "end"); br_ug_cb.insert(0, invoice_val)
    kontakt_E.delete(0, "end"); kontakt_E.insert(0, kontakt_val)

    # fetch full DB record
    c = conn.cursor()
    c.execute("SELECT * FROM Klijenti WHERE ID=?", (ID_val,))
    row = c.fetchone()
    if not row:
        return
    col_names = [d[0] for d in c.description]
    row_dict = dict(zip(col_names, row))

    # update all tab widgets from tab_widgets mapping
    for prefix, widgets in tab_widgets.items():
        for col_name, widget in widgets.items():
            if col_name not in row_dict or widget is None:
                continue
            val = row_dict[col_name] or ""

            # Text (napomena)
            if isinstance(widget, tk.Text):
                widget.delete("1.0", "end")
                if val:
                    widget.insert("1.0", val)

            # DateEntry (has .entry)
            elif hasattr(widget, "entry"):
                try:
                    widget.entry.delete(0, "end")
                    if val:
                        widget.entry.insert(0, val)
                except Exception:
                    # fallback: try .set
                    try:
                        widget.set(val)
                    except Exception:
                        pass

            # Entry / Combobox
            else:
                try:
                    widget.delete(0, "end")
                    widget.insert(0, val)
                except Exception:
                    try:
                        widget.set(val)
                    except Exception:
                        pass

    # update global verifikovano_E with first available _ver field
    ver_val = ""
    for col in row_dict:
        if col.endswith("_ver") and row_dict[col]:
            ver_val = row_dict[col]
            break
    if ver_val and isinstance(verifikovano_E, ttkb.DateEntry):
        try:
            verifikovano_E.entry.delete(0, "end")
            verifikovano_E.entry.insert(0, ver_val)
        except Exception:
            pass

    # Auto-switch tab: prefer the tab equal to activity_prefix that has data
    # We check activity columns for presence and switch to the first matching prefix/tab
    active_prefix = None
    for prefix in ACTIVITY_COLUMNS.keys():
        first_col = ACTIVITY_COLUMNS[prefix][0]
        # normalize to compare keys
        if first_col in row_dict and row_dict[first_col]:
            active_prefix = prefix
            break

    # If a notebook was passed, try to find and select the tab with matching mapping in TAB_TO_PREFIX
    if notebook is not None and active_prefix:
        # find matching tab index (TAB_TO_PREFIX maps tab text -> prefix)
        # build reversed mapping prefix -> tab_text
        rev_map = {v.lower(): k for k, v in TAB_TO_PREFIX.items()}
        tab_text = rev_map.get(active_prefix.lower())
        if tab_text:
            # find the tab index with that text (tab text may have spaces)
            for i in range(notebook.index("end")):
                try:
                    if notebook.tab(i, "text").strip().lower() == tab_text.strip().lower():
                        notebook.select(i)
                        break
                except Exception:
                    pass

def on_tab_change(event):

    selected_tab = event.widget.tab(event.widget.select(), "text").strip().replace(" ", "").replace(" ", "")
    tab_map = {k.replace(" ", "").replace(" ", "").upper(): v for k, v in TAB_TO_PREFIX.items()}
    prefix = tab_map.get(selected_tab.upper(), None)

    if prefix:
        update_tree_columns(tree, prefix)
        populate_tree(tree, prefix)

def setup_search_filters(client_name, mesto_cb, adresa_cb, tree, conn, parent_frame):
    """
    Enables live filtering of clients, cities, and addresses.
    Also adds a Clear button next to client_name.
    """

    # --- Helper: Refresh Treeview ---
    def refresh_tree(rows):
        for r in tree.get_children():
            tree.delete(r)
        for row in rows:
            tree.insert("", "end", values=row)

    # --- Helper: Load all rows ---
    def load_all():
        c = conn.cursor()
        c.execute("SELECT ID, klijent, mesto, adresa, invoice, kontakt_osoba FROM Klijenti")
        rows = c.fetchall()
        refresh_tree(rows)
        mesto_cb["values"] = []
        adresa_cb["values"] = []
        client_name["values"] = [r[1] for r in rows]

    # --- Helper: Case-insensitive LIKE ---
    def like_query(value):
        return f"%{value.lower()}%"

    # --- Search logic ---
    def on_client_search(*args):
        query = client_name.get().strip()
        c = conn.cursor()

        if not query:
            load_all()
            return

        # --- Fetch all matching clients (case-insensitive) ---
        c.execute("""
            SELECT DISTINCT klijent FROM Klijenti
            WHERE LOWER(klijent) LIKE ?
        """, (like_query(query),))
        clients = [r[0] for r in c.fetchall()]

        # --- Make client list unique (case-insensitive) ---
        unique_clients = []
        seen = set()
        for client in clients:
            key = client.lower().strip()
            if key not in seen:
                seen.add(key)
                unique_clients.append(client)

        # --- Update dropdown values dynamically ---
        client_name["values"] = unique_clients

        # --- Automatically open dropdown if there are matches ---
        if unique_clients:
            try:
                # Works in ttkbootstrap and ttk Combobox
                client_name.tk.eval(f'event generate {str(client_name)} <<ComboboxPopdown>>')
                client_name.tk.eval(f'event generate {str(client_name)} <<ComboboxDropdown>>')
            except Exception:
                pass

        # --- Populate tree with all matching rows ---
        c.execute("""
            SELECT ID, klijent, mesto, adresa, invoice, kontakt_osoba
            FROM Klijenti
            WHERE LOWER(klijent) LIKE ?
        """, (like_query(query),))
        rows = c.fetchall()
        refresh_tree(rows)

        # --- Populate cities from filtered results ---
        c.execute("""
            SELECT DISTINCT mesto FROM Klijenti
            WHERE LOWER(klijent) LIKE ?
        """, (like_query(query),))
        cities = [r[0] for r in c.fetchall()]
        mesto_cb["values"] = cities
        adresa_cb["values"] = []

    def on_city_selected(event=None):
        query = client_name.get().strip()
        city = mesto_cb.get().strip()
        if not query or not city:
            return

        c = conn.cursor()
        c.execute("""
            SELECT DISTINCT adresa FROM Klijenti
            WHERE LOWER(klijent) LIKE ? AND mesto=?
        """, (like_query(query), city))
        addresses = [r[0] for r in c.fetchall()]
        adresa_cb["values"] = addresses

        c.execute("""
            SELECT ID, klijent, mesto, adresa, invoice, kontakt_osoba
            FROM Klijenti
            WHERE LOWER(klijent) LIKE ? AND mesto=?
        """, (like_query(query), city))
        refresh_tree(c.fetchall())

    def on_address_selected(event=None):
        query = client_name.get().strip()
        city = mesto_cb.get().strip()
        address = adresa_cb.get().strip()
        if not query or not city or not address:
            return

        c = conn.cursor()
        c.execute("""
            SELECT ID, klijent, mesto, adresa, invoice, kontakt_osoba
            FROM Klijenti
            WHERE LOWER(klijent) LIKE ? AND mesto=? AND adresa=?
        """, (like_query(query), city, address))
        refresh_tree(c.fetchall())

    # --- Reset (clear) button ---
    def clear_filters():
        client_name.set("")
        mesto_cb.set("")
        adresa_cb.set("")
        load_all()

    # --- Bindings ---
    client_name.bind("<KeyRelease>", on_client_search)
    mesto_cb.bind("<<ComboboxSelected>>", on_city_selected)
    adresa_cb.bind("<<ComboboxSelected>>", on_address_selected)

    # --- Add Clear Button next to client_name ---
    info = client_name.grid_info()
    row = int(info.get("row", 0))
    col = int(info.get("column", 0))
    col_span = int(info.get("columnspan", 1))

    clear_btn = ttk.Button(parent_frame, text="⟲", width=3, command=clear_filters)
    clear_btn.grid(row=row, column=col + col_span, padx=(5, 0), sticky="w")


    # --- Initialize ---
    load_all()

def clean():
    # --- Helper to clear a single widget ---
    def clear_widget(widget):
        if widget is None:
            return
        try:
            if isinstance(widget, tk.Text):
                widget.delete("1.0", "end")
            elif hasattr(widget, "entry"):  # DateEntry
                widget.entry.delete(0, "end")
            elif isinstance(widget, (ttk.Entry, ttkb.Entry, ttk.Combobox, ttkb.Combobox)):
                widget.delete(0, "end")
            elif hasattr(widget, "set"):
                widget.set("")
        except Exception:
            pass

    # --- Clear all known client section widgets ---
    for w in [client_name, id_klijent_E, mesto_cb, adresa_cb, br_ug_cb, kontakt_E, verifikovano_E]:
        clear_widget(w)

    # --- Clear all widgets from activity_widgets mapping ---
    for prefix, widgets in activity_widgets.items():
        for key, widget in widgets.items():
            clear_widget(widget)

    # --- Clear any widgets defined in tab_widgets mapping (if present) ---
    if "tab_widgets" in globals():
        for prefix, widgets in tab_widgets.items():
            for col_name, widget in widgets.items():
                clear_widget(widget)

    # --- Reset focus to client name for convenience ---
    try:
        client_name.focus_set()
    except Exception:
        pass

def edit_record(tree):
    """Open a popup window to edit selected client record."""
    selected = tree.focus()
    if not selected:
        messagebox.showwarning("Upozorenje", "Molimo izaberite klijenta koji želite da izmenite.")
        return

    vals = tree.item(selected, "values")
    if not vals:
        messagebox.showwarning("Greška", "Nema podataka za izabrani red.")
        return

    client_id = vals[0]

    # --- Fetch current record from DB ---
    conn = sq.connect("SSPEvidencija.db")
    cur = conn.cursor()
    cur.execute("SELECT * FROM Klijenti WHERE ID=?", (client_id,))
    row = cur.fetchone()
    if not row:
        messagebox.showerror("Greška", f"Nije pronađen klijent sa ID {client_id}.")
        conn.close()
        return

    col_names = [d[0] for d in cur.description]
    record = dict(zip(col_names, row))

    # --- Create edit popup ---
    popup = ttkb.Toplevel()
    popup.title(f"Izmena klijenta (ID {client_id})")

    popup.geometry("750x400")
    popup.grab_set()

    edit_frame = ttkb.LabelFrame(popup, text="Izmeni podatke o klijentu")
    edit_frame.pack(fill="both", expand=True, padx=10, pady=10)

    # --- Create fields (same layout as client_frame) ---
    labels = [
        ("NAZIV KLIJENTA", "klijent"),
        ("MESTO", "mesto"),
        ("ADRESA", "adresa"),
        ("Br. UGOVORA", "invoice"),
        ("KONTAKT OSOBA", "kontakt_osoba"),
    ]

    entries = {}
    for i, (label_text, field) in enumerate(labels):
        ttkb.Label(edit_frame, text=label_text, width=20).grid(row=i, column=0, padx=5, pady=5, sticky="w")
        e = ttkb.Entry(edit_frame, width=60)
        e.grid(row=i, column=1, padx=5, pady=5, sticky="w")
        e.insert(0, record.get(field, "") or "")
        entries[field] = e

    # --- Confirm and Close buttons ---
    btn_frame = ttkb.Frame(popup)
    btn_frame.pack(fill="x", padx=10, pady=10)

    def on_confirm():
        """Compare and apply changes."""
        new_data = {field: e.get().strip() for field, e in entries.items()}
        changes = []
        for key, new_val in new_data.items():
            old_val = str(record.get(key, "") or "")
            if new_val != old_val:
                changes.append(f"{key}: '{old_val}' → '{new_val}'")

        if not changes:
            messagebox.showinfo("Info", "Nema promena za čuvanje.")
            return

        summary = "\n".join(changes)
        if not messagebox.askyesno("Potvrda izmene", f"Potvrdi sledeće izmene?\n\n{summary}"):
            return

        # --- Update database ---
        try:
            cur.execute("""
                UPDATE Klijenti
                SET klijent=?, mesto=?, adresa=?, invoice=?, kontakt_osoba=?
                WHERE ID=?
            """, (
                new_data["klijent"], new_data["mesto"], new_data["adresa"],
                new_data["invoice"], new_data["kontakt_osoba"], client_id
            ))
            conn.commit()
            messagebox.showinfo("Uspeh", "Podaci su uspešno ažurirani.")
            popup.destroy()
        except Exception as e:
            messagebox.showerror("Greška", f"Neuspešno ažuriranje:\n{e}")
        finally:
            conn.close()

        # --- Refresh Treeview immediately ---
        # Determine current tab prefix from tree columns
        if tree["columns"]:
            for prefix, cols in ACTIVITY_COLUMNS.items():
                if any(c in tree["columns"] for c in cols):
                    update_tree_columns(tree, prefix)
                    populate_tree(tree, prefix)
                    break
        else:
            populate_tree(tree, "h")

    def on_close():
        popup.destroy()

    ttkb.Button(btn_frame, text="POTVRDI IZMENE", bootstyle="success", command=on_confirm, width=40).pack(side="left", padx=5)
    ttkb.Button(btn_frame, text="ZATVORI", bootstyle="secondary", command=on_close, width=40).pack(side="right", padx=5)




# main window

client_frame = ttkb.LabelFrame(root, text="PODACI O KLIJENTU")
client_frame.grid(row=0, column=0, padx=5, pady=5, sticky="news")

act_frame = ttkb.Notebook(root, bootstyle="secondary")
act_frame.grid(row=0, column=1, padx=5, pady=5, sticky="news")

btn_frame = ttkb.Notebook(root, bootstyle="secondary")
btn_frame.grid(row=0, column=2, padx=5, pady=5, sticky="news")

tree_frame = ttkb.Frame(root)
tree_frame.grid(row=1, column=0, columnspan=3, padx=5, pady=5, sticky="news")
root.rowconfigure(1, weight=1)
root.columnconfigure(0, weight=1)
# Activity-specific columns (per tab)
ACTIVITY_COLUMNS = {
    "h":     ["h_akt", "h_sl", "h_dok", "h_napomena", "h_ver"],
    "ppa":   ["ppa_akt", "ppa_sl", "ppa_dok", "ppa_napomena", "ppa_ver"],
    "ppr":   ["ppr_akt", "ppr_sl", "ppr_dok", "ppr_napomena", "ppr_ver"],
    "mkl_z": ["MKL_Z_akt", "MKL_Z_sl", "MKLz_dok", "MKLz_napomena", "MKLz_ver"],
    "mkl_l": ["MKL_L_akt", "MKL_L_sl", "MKLl_dok", "MKLl_napomena", "MKLl_ver"],
    "dp":    ["dp_akt", "dp_sl", "dp_dok", "dp_napomena", "dp_ver"],
    "det":   ["det_akt", "det_sl", "det_dok", "det_napomena", "det_ver"],
    "gp":    ["gp_akt", "gp_sl", "gp_dok", "gp_napomena", "gp_ver"],
    "odm":   ["odm_akt", "odm_sl", "odm_dok", "odm_napomena", "odm_ver"],
    "ex":    ["ex_akt", "ex_sl", "ex_dok", "ex_napomena", "ex_ver"]
}

act_frame_mkll = ttkb.Frame(act_frame)  # 1
act_frame_mklz = ttkb.Frame(act_frame)  # 2
act_frame_el =ttkb.Frame(act_frame)     # 11
act_frame_gr =ttkb.Frame(act_frame)     # 12
act_frame_opr =ttkb.Frame(act_frame)    # 13
act_frame_ppr = ttkb.Frame(act_frame)   # 3
act_frame_ppa = ttkb.Frame(act_frame)   # 4
act_frame_h = ttkb.Frame(act_frame)     # 5
act_frame_dp = ttkb.Frame(act_frame)    # 6
act_frame_det = ttkb.Frame(act_frame)   # 7
act_frame_gp = ttkb.Frame(act_frame)    # 8
act_frame_odm = ttkb.Frame(act_frame)   # 9
act_frame_Ex = ttkb.Frame(act_frame)    # 10

TAB_TO_PREFIX = {
    " H ": "h",
    "P P A": "ppa",
    "P P R": "ppr",
    "MKL Z": "mkl_z",
    "MKL L": "mkl_l",
    "  DP  ": "dp",
    " DET ": "det",
    "  GP  ": "gp",
    " ODM ": "odm",
    "  Ex  ": "ex"
}


    # widgets for client frame
        # labels
id_label = ttkb.Label(client_frame, text="ID KLIJENTA", width=10)
id_label.grid(row=0, column=0, sticky=W)

client_label = ttkb.Label(client_frame, text="NAZIV KLIJENTA", width=25)
client_label.grid(row=2, column=0, columnspan=3, sticky=W)

mesto_label = ttkb.Label(client_frame, text="MESTO", width=25)
mesto_label.grid(row=4, column=0, columnspan=3, sticky=W)

adresa_label = ttkb.Label(client_frame, text="ADRESA", width=25)
adresa_label.grid(row=6, column=0, columnspan=3, sticky=W)

br_ug_label = ttkb.Label(client_frame, text="Br. Ugovora", width=20)
br_ug_label.grid(row=8, column=0, sticky=W)

kontakt_label = ttkb.Label(client_frame, text="KONTAKT LICE", width=20)
kontakt_label.grid(row=0, column=1, sticky=W)

ver_label = ttkb.Label(client_frame, text="VERIFIKOVANO", width=15)
ver_label.grid(row=0, column=2, sticky=W)

        # comboboxes
id_klijent_E = ttkb.Entry(client_frame, width=10)
id_klijent_E.grid(row=1, column=0, padx=5, pady=5, sticky="w")
c.execute(f"SELECT MAX(ID) FROM Klijenti")
maxid = c.fetchone()[0]

if maxid == 0 or maxid is None:
    id_klijent_E.insert(0, 1)
else:
    id_klijent_E.insert(0, int(maxid) + 1)

client_name = ttkb.Combobox(client_frame, width=90)
client_name.grid(row=3, column=0, columnspan=3, padx=5, pady=5, sticky="w")

mesto_cb = ttkb.Combobox(client_frame, width=90)
mesto_cb.grid(row=5, column=0, columnspan=3, padx=5, pady=5, sticky="w")

adresa_cb = ttkb.Combobox(client_frame, width=90)
adresa_cb.grid(row=7, column=0, columnspan=3, padx=5, pady=5, sticky="w")

br_ug_cb = ttkb.Entry(client_frame, width=25)
br_ug_cb.grid(row=9, column=0, padx=5, pady=5, sticky="w")

kontakt_E = ttkb.Entry(client_frame, width=30)
kontakt_E.grid(row=1, column=1, padx=5, pady=5, sticky="w")

verifikovano_E = ttkb.DateEntry(client_frame, width=20)
verifikovano_E.grid(row=1, column=2, padx=5, pady=5, sticky="w")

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

activity_11_pos = ttkb.Label(act_frame_el, text="POSLEDNJE", width=20)
activity_11_pos.grid(row=0, column=0, sticky="news")
activity_11_nxt = ttkb.Label(act_frame_el, text="SLEDEĆE", width=20)
activity_11_nxt.grid(row=0, column=1, sticky="news")
activity_11_br = ttkb.Label(act_frame_el, text="Br. Isprave", width=20)
activity_11_br.grid(row=0, column=2, sticky="news")
activity_11_prim = ttkb.Label(act_frame_el, text="NAPOMENE:")
activity_11_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_12_pos = ttkb.Label(act_frame_gr, text="POSLEDNJE", width=20)
activity_12_pos.grid(row=0, column=0, sticky="news")
activity_12_nxt = ttkb.Label(act_frame_gr, text="SLEDEĆE", width=20)
activity_12_nxt.grid(row=0, column=1, sticky="news")
activity_12_br = ttkb.Label(act_frame_gr, text="Br. Isprave", width=20)
activity_12_br.grid(row=0, column=2, sticky="news")
activity_12_prim = ttkb.Label(act_frame_gr, text="NAPOMENE:")
activity_12_prim.grid(row=2, column=0, columnspan=2, sticky="w")

activity_13_pos = ttkb.Label(act_frame_opr, text="POSLEDNJE", width=20)
activity_13_pos.grid(row=0, column=0, sticky="news")
activity_13_nxt = ttkb.Label(act_frame_opr, text="SLEDEĆE", width=20)
activity_13_nxt.grid(row=0, column=1, sticky="news")
activity_13_br = ttkb.Label(act_frame_opr, text="Br. Isprave", width=20)
activity_13_br.grid(row=0, column=2, sticky="news")
activity_13_prim = ttkb.Label(act_frame_opr, text="NAPOMENE:")
activity_13_prim.grid(row=2, column=0, columnspan=2, sticky="w")

        # Entry
activity_one_POS_E = ttkb.Entry(act_frame_mkll, width=20, bootstyle="primary")
activity_one_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_one_NXT_E = ttkb.Entry(act_frame_mkll, width=20, bootstyle="primary")
activity_one_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_one_NXT_E.insert(0, activity_one_POS_E.get())
activity_one_br_E = ttkb.Entry(act_frame_mkll, width=20, bootstyle="primary")
activity_one_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_one_nap = ttkb.Text(act_frame_mkll, height=6)
activity_one_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_two_POS_E = ttkb.Entry(act_frame_mklz, width=20, bootstyle="primary")
activity_two_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_two_NXT_E = ttkb.Entry(act_frame_mklz, width=20, bootstyle="primary")
activity_two_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_two_br_E = ttkb.Entry(act_frame_mklz, width=20, bootstyle="primary")
activity_two_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_two_nap = ttkb.Text(act_frame_mklz, height=6)
activity_two_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_3_POS_E = ttkb.Entry(act_frame_ppr, width=20, bootstyle="primary")
activity_3_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_3_NXT_E = ttkb.Entry(act_frame_ppr, width=20, bootstyle="primary")
activity_3_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_3_br_E = ttkb.Entry(act_frame_ppr, width=20, bootstyle="primary")
activity_3_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_3_nap = ttkb.Text(act_frame_ppr, height=6)
activity_3_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_4_POS_E = ttkb.Entry(act_frame_ppa, width=20, bootstyle="primary")
activity_4_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_4_NXT_E = ttkb.Entry(act_frame_ppa, width=20, bootstyle="primary")
activity_4_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_4_br_E = ttkb.Entry(act_frame_ppa, width=20, bootstyle="primary")
activity_4_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_4_nap = ttkb.Text(act_frame_ppa, height=6)
activity_4_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_5_POS_E = ttkb.Entry(act_frame_h, width=20, bootstyle="primary")
activity_5_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_5_NXT_E = ttkb.Entry(act_frame_h, width=20, bootstyle="primary")
activity_5_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_5_br_E = ttkb.Entry(act_frame_h, width=20, bootstyle="primary")
activity_5_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_5_nap = ttkb.Text(act_frame_h, height=6)
activity_5_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_6_POS_E = ttkb.Entry(act_frame_dp, width=20, bootstyle="primary")
activity_6_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_6_NXT_E = ttkb.Entry(act_frame_dp, width=20, bootstyle="primary")
activity_6_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_6_br_E = ttkb.Entry(act_frame_dp, width=20, bootstyle="primary")
activity_6_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_6_nap = ttkb.Text(act_frame_dp, height=6)
activity_6_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_7_POS_E = ttkb.Entry(act_frame_det, width=20, bootstyle="primary")
activity_7_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_7_NXT_E = ttkb.Entry(act_frame_det, width=20, bootstyle="primary")
activity_7_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_7_br_E = ttkb.Entry(act_frame_det, width=20, bootstyle="primary")
activity_7_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_7_nap = ttkb.Text(act_frame_det, height=6)
activity_7_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_8_POS_E = ttkb.Entry(act_frame_gp, width=20, bootstyle="primary")
activity_8_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_8_NXT_E = ttkb.Entry(act_frame_gp, width=20, bootstyle="primary")
activity_8_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_8_br_E = ttkb.Entry(act_frame_gp, width=20, bootstyle="primary")
activity_8_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_8_nap = ttkb.Text(act_frame_gp, height=6)
activity_8_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_9_POS_E = ttkb.Entry(act_frame_odm, width=20, bootstyle="primary")
activity_9_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_9_NXT_E = ttkb.Entry(act_frame_odm, width=20, bootstyle="primary")
activity_9_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_9_br_E = ttkb.Entry(act_frame_odm, width=20, bootstyle="primary")
activity_9_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_9_nap = ttkb.Text(act_frame_odm, height=6)
activity_9_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_10_POS_E = ttkb.Entry(act_frame_Ex, width=20, bootstyle="primary")
activity_10_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_10_NXT_E = ttkb.Entry(act_frame_Ex, width=20, bootstyle="primary")
activity_10_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_10_br_E = ttkb.Entry(act_frame_Ex, width=20, bootstyle="primary")
activity_10_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_10_nap = ttkb.Text(act_frame_Ex, height=6)
activity_10_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_11_POS_E = ttkb.Entry(act_frame_el, width=20, bootstyle="primary")
activity_11_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_11_NXT_E = ttkb.Entry(act_frame_el, width=20, bootstyle="primary")
activity_11_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_11_br_E = ttkb.Entry(act_frame_el, width=20, bootstyle="primary")
activity_11_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_11_nap = ttkb.Text(act_frame_el, height=6)
activity_11_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_12_POS_E = ttkb.Entry(act_frame_gr, width=20, bootstyle="primary")
activity_12_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_12_NXT_E = ttkb.Entry(act_frame_gr, width=20, bootstyle="primary")
activity_12_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_12_br_E = ttkb.Entry(act_frame_gr, width=20, bootstyle="primary")
activity_12_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_12_nap = ttkb.Text(act_frame_gr, height=6)
activity_12_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_13_POS_E = ttkb.Entry(act_frame_opr, width=20, bootstyle="primary")
activity_13_POS_E.grid(row=1, column=0, padx=5, pady=5, sticky="news" )
activity_13_NXT_E = ttkb.Entry(act_frame_opr, width=20, bootstyle="primary")
activity_13_NXT_E.grid(row=1, column=1, padx=5, pady=5, sticky="news" )
activity_13_br_E = ttkb.Entry(act_frame_opr, width=20, bootstyle="primary")
activity_13_br_E.grid(row=1, column=2, padx=5, pady=5, sticky="news" )
activity_13_nap = ttkb.Text(act_frame_opr, height=6)
activity_13_nap.grid(row=3, column=0, columnspan=3, padx= 5, pady= 5, sticky="news")

activity_widgets = {
    "opr": {
        "POS": activity_13_POS_E,
        "NXT": activity_13_NXT_E,
        "BR":  activity_13_br_E,
        "NAP": activity_13_nap,
        "VER": verifikovano_E
    },
    "gr": {
        "POS": activity_12_POS_E,
        "NXT": activity_12_NXT_E,
        "BR":  activity_12_br_E,
        "NAP": activity_12_nap,
        "VER": verifikovano_E
    },
    "el": {
        "POS": activity_11_POS_E,
        "NXT": activity_11_NXT_E,
        "BR":  activity_11_br_E,
        "NAP": activity_11_nap,
        "VER": verifikovano_E
    },
    "ex": {
        "POS": activity_10_POS_E,
        "NXT": activity_10_NXT_E,
        "BR":  activity_10_br_E,
        "NAP": activity_10_nap,
        "VER": verifikovano_E
    },
    "odm": {
        "POS": activity_9_POS_E,
        "NXT": activity_9_NXT_E,
        "BR":  activity_9_br_E,
        "NAP": activity_9_nap,
        "VER": verifikovano_E
    },
    "gp": {
        "POS": activity_8_POS_E,
        "NXT": activity_8_NXT_E,
        "BR":  activity_8_br_E,
        "NAP": activity_8_nap,
        "VER": verifikovano_E
    },
    "det": {
        "POS": activity_7_POS_E,
        "NXT": activity_7_NXT_E,
        "BR":  activity_7_br_E,
        "NAP": activity_7_nap,
        "VER": verifikovano_E
    },
    
    "dp": {
        "POS": activity_6_POS_E,
        "NXT": activity_6_NXT_E,
        "BR":  activity_6_br_E,
        "NAP": activity_6_nap,
        "VER": verifikovano_E
    },
    "h": {
        "POS": activity_5_POS_E,
        "NXT": activity_5_NXT_E,
        "BR":  activity_5_br_E,
        "NAP": activity_5_nap,
        "VER": verifikovano_E
    },
    "ppa": {
        "POS": activity_4_POS_E,
        "NXT": activity_4_NXT_E,
        "BR":  activity_4_br_E,
        "NAP": activity_4_nap,
        "VER": verifikovano_E
    },
    "ppr": {
        "POS": activity_3_POS_E,
        "NXT": activity_3_NXT_E,
        "BR":  activity_3_br_E,
        "NAP": activity_3_nap,
        "VER": verifikovano_E
    },
      "MKLZ": {
        "POS": activity_two_POS_E,
        "NXT": activity_two_NXT_E,
        "BR":  activity_two_br_E,
        "NAP": activity_two_nap,
        "VER": verifikovano_E
    },
      "MKLL": {
        "POS": activity_one_POS_E,
        "NXT": activity_one_NXT_E,
        "BR":  activity_one_br_E,
        "NAP": activity_one_nap,
        "VER": verifikovano_E
    },
}

tab_widgets = {
    "opr": {
        "opr_akt": activity_13_POS_E,
        "opr_sl": activity_13_NXT_E,
        "opr_dok":  activity_13_br_E,
        "opr_napomena": activity_13_nap,
        "opr_ver": verifikovano_E
    },
    "gr": {
        "gr_akt": activity_12_POS_E,
        "gr_sl": activity_12_NXT_E,
        "gr_dok":  activity_12_br_E,
        "gr_napomena": activity_12_nap,
        "gr_ver": verifikovano_E
    },
    "el": {
        "el_akt": activity_11_POS_E,
        "el_sl": activity_11_NXT_E,
        "el_dok":  activity_11_br_E,
        "el_napomena": activity_11_nap,
        "el_ver": verifikovano_E
    },
    "ex": {
        "ex_akt": activity_10_POS_E,
        "ex_sl": activity_10_NXT_E,
        "ex_dok":  activity_10_br_E,
        "ex_napomena": activity_10_nap,
        "ex_ver": verifikovano_E
    },
    "odm": {
        "odm_akt": activity_9_POS_E,
        "odm_sl": activity_9_NXT_E,
        "odm_dok":  activity_9_br_E,
        "odm_napomena": activity_9_nap,
        "odm_ver": verifikovano_E
    },
    "gp": {
        "gp_akt": activity_8_POS_E,
        "gp_sl": activity_8_NXT_E,
        "gp_dok":  activity_8_br_E,
        "gp_napomena": activity_8_nap,
        "gp_ver": verifikovano_E
    },
    "det": {
        "det_akt": activity_7_POS_E,
        "det_sl": activity_7_NXT_E,
        "det_dok":  activity_7_br_E,
        "det_napomena": activity_7_nap,
        "det_ver": verifikovano_E
    },
    
    "dp": {
        "dp_akt": activity_6_POS_E,
        "dp_sl": activity_6_NXT_E,
        "dp_dok":  activity_6_br_E,
        "dp_napomena": activity_6_nap,
        "dp_ver": verifikovano_E
    },
    "h": {
        "h_akt": activity_5_POS_E,
        "h_sl": activity_5_NXT_E,
        "h_dok":  activity_5_br_E,
        "h_napomena": activity_5_nap,
        "h_ver": verifikovano_E
    },
    "ppa": {
        "ppa_akt": activity_4_POS_E,
        "ppa_sl": activity_4_NXT_E,
        "ppa_dok":  activity_4_br_E,
        "ppa_napomena": activity_4_nap,
        "ppa_ver": verifikovano_E
    },
    "ppr": {
        "ppr_akt": activity_3_POS_E,
        "ppr_sl": activity_3_NXT_E,
        "ppr_dok":  activity_3_br_E,
        "ppr_napomena": activity_3_nap,
        "ppr_ver": verifikovano_E
    },
      "mklz": {
        "mklz_akt": activity_two_POS_E,
        "mklz_sl": activity_two_NXT_E,
        "mklz_dok":  activity_two_br_E,
        "mklz_napomena": activity_two_nap,
        "mklz_ver": verifikovano_E
    },
      "mkll": {
        "mkll_akt": activity_one_POS_E,
        "mkll_sl": activity_one_NXT_E,
        "mkll_dok":  activity_one_br_E,
        "mkll_napomena": activity_one_nap,
        "mkll_ver": verifikovano_E
    },
}

        # buttons

# letnja mikroklima i osvetljenost
update_btn = ttkb.Button(act_frame_mkll, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_mkll, width=20, text="SAČUVAJ", command=on_button_click)
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")
# zimska mikroklima i osvetljenost
update_btn = ttkb.Button(act_frame_mklz, width=20, text="UČITAJ ISPRAVU")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_mklz, width=20, text="SAČUVAJ", command=on_button_click)
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")
# ispitivanje elektro instalacija
update_btn = ttkb.Button(act_frame_el, width=20, text="UČITAJ ISPRAVU")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_el, width=20, text="SAČUVAJ", command=on_button_click)
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")
# ispitivanje gromobranskih instalacija
update_btn = ttkb.Button(act_frame_gr, width=20, text="UČITAJ ISPRAVU")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_gr, width=20, text="SAČUVAJ", command=on_button_click)
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")
# ispitivanje opreme
update_btn = ttkb.Button(act_frame_opr, width=20, text="UČITAJ ISPRAVU")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_opr, width=20, text="SAČUVAJ", command=on_button_click)
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")
# RASVETA
update_btn = ttkb.Button(act_frame_ppr, width=20, text="UČITAJ ISPRAVU")
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_ppr, width=20, text="SAČUVAJ", command=on_button_click)
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")  
# APARATI
update_btn = ttkb.Button(act_frame_ppa, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_ppa, width=20, text="SAČUVAJ", command=lambda: insert_or_update_client("ppa"))
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")  
# HIDRANTI
update_btn = ttkb.Button(act_frame_h, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_h, width=20, text="SAČUVAJ", command=lambda: insert_or_update_client("h"))
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")  
# DOJAVA
update_btn = ttkb.Button(act_frame_dp, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_dp, width=20, text="SAČUVAJ", command=lambda: insert_or_update_client("dp"))
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")
# DETEKCIJA
update_btn = ttkb.Button(act_frame_det, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w") 
update_btn = ttkb.Button(act_frame_det, width=20, text="SAČUVAJ", command=lambda: insert_or_update_client("det"))
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w") 
# GAŠENJE
update_btn = ttkb.Button(act_frame_gp, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w") 
update_btn = ttkb.Button(act_frame_gp, width=20, text="SAČUVAJ", command=lambda: insert_or_update_client("gp"))
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w") 
# ODIMJAVANJE
update_btn = ttkb.Button(act_frame_odm, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")  
update_btn = ttkb.Button(act_frame_odm, width=20, text="SAČUVAJ", command=lambda: insert_or_update_client("odm"))
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")      
# Ex
update_btn = ttkb.Button(act_frame_Ex, width=20, text="UČITAJ ISPRAVU", command=on_button_click)
update_btn.grid(row=4, column=0, padx=5, pady=10, sticky="w")
update_btn = ttkb.Button(act_frame_Ex, width=20, text="SAČUVAJ", command=lambda: insert_or_update_client("ex"))
update_btn.grid(row=4, column=1, padx=5, pady=10, sticky="w")
# 
u_listu_btn = ttkb.Button(btn_frame, width=30, text="IZBRIŠI UNOS", bootstyle="solid toolbutton")
u_listu_btn.grid(row=0, column=0, padx=10, pady=10, sticky="e") 
clear_btn = ttkb.Button(btn_frame, width=30, text="UREDI UNOS", bootstyle="solid toolbutton", command=lambda: edit_record(tree))
clear_btn.grid(row=1, column=0, padx=10, pady=10, sticky="e") 
exit_btn = ttkb.Button(btn_frame, width=30, text="RESETUJ SVA POLJA", bootstyle="solid toolbutton", command=clean)
exit_btn.grid(row=2, column=0, padx=10, pady=10, sticky="e")
exit_btn = ttkb.Button(btn_frame, width=30, text="IZVEŠTAJ 1", bootstyle="solid toolbutton")
exit_btn.grid(row=3, column=0, padx=10, pady=10, sticky="e")
exit_btn = ttkb.Button(btn_frame, width=30, text="IZVEŠTAJ 2", bootstyle="solid toolbutton")
exit_btn.grid(row=4, column=0, padx=10, pady=10, sticky="e")
exit_btn = ttkb.Button(btn_frame, width=30, text="IZVEŠTAJ 3", bootstyle="solid toolbutton")
exit_btn.grid(row=5, column=0, padx=10, pady=10, sticky="e")
exit_btn = ttkb.Button(btn_frame, width=30, text="IZAĐI", bootstyle="solid toolbutton")
exit_btn.grid(row=6, column=0, padx=10, pady=10, sticky="e")


# Merge all tab widgets into one dict for easier lookup
all_widgets = {}
for tab in tab_widgets.values():
    all_widgets.update(tab)

# adding frames to tabs
act_frame.add(act_frame_mkll, text="MKL L")
act_frame.add(act_frame_mklz, text="MKL Z")
act_frame.add(act_frame_el, text=" EL ")
act_frame.add(act_frame_gr, text=" GR ")
act_frame.add(act_frame_opr, text=" OPR ")
act_frame.add(act_frame_ppr, text="P P R")
act_frame.add(act_frame_ppa, text="P P A")
act_frame.add(act_frame_h, text="  H  ")
act_frame.add(act_frame_dp, text="  DP  ")
act_frame.add(act_frame_det, text=" DET ")
act_frame.add(act_frame_gp, text="  GP  ")
act_frame.add(act_frame_odm, text=" ODM ")
act_frame.add(act_frame_Ex, text="  Ex  ")

tree = create_dynamic_tree(tree_frame)
tree.bind("<<TreeviewSelect>>", lambda e: on_tree_select(e, tree, client_name, mesto_cb, adresa_cb, br_ug_cb, kontakt_E, conn))


# Default view (e.g. "h" tab active)
update_tree_columns(tree, "h")
populate_tree(tree, "h")
setup_search_filters(client_name, mesto_cb, adresa_cb, tree, conn, client_frame)

tree.bind("<Configure>", auto_resize_columns)
act_frame.bind("<<NotebookTabChanged>>", on_tab_change)
tree.bind("<Configure>", resize_main_columns)



root.mainloop()