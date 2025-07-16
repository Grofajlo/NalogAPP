import sqlite3 as sq
import ttkbootstrap as ttkb
from tkinter import END, messagebox, filedialog
from datetime import datetime
import docx as doc
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENTATION
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml.ns import qn 
from docx.oxml import OxmlElement 
from docx.shared import RGBColor
from docxtpl import DocxTemplate
import os

# GLAVNI PROGRAM ZA GENERISANJE ISPRAVA

dokument = Document()

root = ttkb.Window(themename="morph")
root.title("ISPRAVA O KONTROLISANJU")
root.grid_rowconfigure(4, weight=1)
root.grid_columnconfigure(0, weight=1)
root.iconbitmap(r"IMAGES\LOGO_TP.ico")

godina_label = ttkb.Label(root, text="Evidencija za godinu", width=30)
godina_label.grid(row=0, column=0, sticky="w", padx=10)

br_isprave_label = ttkb.Label(root, text="broj isprave", width=30)
br_isprave_label.grid(row=0, column=1, sticky="w", padx=10)

godina_entry = ttkb.Entry(root, width=15)
godina_entry.insert(0, "2025")
godina_entry.grid(row=1, column=0, padx=10, pady=10, sticky="w")

oblasti = "PPA H DP GP Ex DetP"
godina = godina_entry.get()

br_isprave_entry = ttkb.Entry(root, width=15)
br_isprave_entry.grid(row=1, column=1, padx=10, pady=10, sticky="w")
br_isprave_entry.focus()

datum_label = ttkb.Label(root, text="Datum isprave", width=30)
datum_label.grid(row=0, column=2, sticky="w", padx=10)

datum_entry = ttkb.Entry(root, width=15)
datum_entry.grid(row=1, column=2, padx=10, pady=10, sticky="w")

oblast_label = ttkb.Label(root, text="Datum isprave", width=30)
oblast_label.grid(row=0, column=3, sticky="w", padx=10)

oblast_combo = ttkb.Combobox(root, width=15, values=oblasti)
oblast_combo.grid(row=1, column=3, padx=10, pady=10, sticky="w")

frame_klijent = ttkb.LabelFrame(root, text="PODACI O KLIJENTU")
frame_klijent.grid(row=3, column=0, columnspan=4, sticky="ew", padx=10, pady=20)

klijent_label = ttkb.Label(frame_klijent, text="Naziv klijenta:", width=20)
klijent_label.grid(row=0, column=0, sticky="w")

klijent_entry = ttkb.Entry(frame_klijent, width=60)
klijent_entry.grid(row=0, column=1, padx=5, pady=5, sticky="w")

mesto_label = ttkb.Label(frame_klijent, text="Mesto:", width=20)
mesto_label.grid(row=1, column=0, sticky="w")

mesto_entry = ttkb.Entry(frame_klijent, width=60)
mesto_entry.grid(row=1, column=1, padx=5, pady=5, sticky="w")

adresa_label = ttkb.Label(frame_klijent, text="Adresa:", width=20)
adresa_label.grid(row=2, column=0, sticky="w")

adresa_entry = ttkb.Entry(frame_klijent, width=60)
adresa_entry.grid(row=2, column=1, padx=5, pady=5, sticky="w")

br_ugovora_label = ttkb.Label(frame_klijent, text="Broj ugovora/ponude:", width=20)
br_ugovora_label.grid(row=3, column=0, sticky="w")

br_ugovora_entry = ttkb.Entry(frame_klijent, width=60)
br_ugovora_entry.grid(row=3, column=1, padx=5, pady=5, sticky="w")

# NEW FUNCTIONS FOR TABLE HANDLING

def fix_docm_content_type(file_path):
    """
    Fix the content type of .docm file to make it readable by python-docx
    """
    import zipfile
    import tempfile
    import shutil
    import xml.etree.ElementTree as ET
    
    # Create temporary directory
    temp_dir = tempfile.mkdtemp()
    temp_docx = os.path.join(temp_dir, "fixed_document.docx")
    
    try:
        # Extract all files from the .docm
        with zipfile.ZipFile(file_path, 'r') as docm_zip:
            docm_zip.extractall(temp_dir)
        
        # Path to [Content_Types].xml
        content_types_path = os.path.join(temp_dir, '[Content_Types].xml')
        
        if os.path.exists(content_types_path):
            # Read and modify [Content_Types].xml
            tree = ET.parse(content_types_path)
            root = tree.getroot()
            
            # Find and update the main document content type
            for override in root.findall('.//{http://schemas.openxmlformats.org/package/2006/content-types}Override'):
                if override.get('PartName') == '/word/document.xml':
                    # Change from macro-enabled to regular document
                    override.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
            
            # Save the modified content types
            tree.write(content_types_path, encoding='utf-8', xml_declaration=True)
        
        # Create new .docx file with corrected content type
        with zipfile.ZipFile(temp_docx, 'w', zipfile.ZIP_DEFLATED) as new_zip:
            for root_dir, dirs, files in os.walk(temp_dir):
                for file in files:
                    if file != "fixed_document.docx":
                        file_path_full = os.path.join(root_dir, file)
                        arc_name = os.path.relpath(file_path_full, temp_dir)
                        new_zip.write(file_path_full, arc_name)
        
        return temp_docx
        
    except Exception as e:
        # Clean up and re-raise
        shutil.rmtree(temp_dir, ignore_errors=True)
        raise e

def read_docm_tables(file_path):
    """
    Read all tables from a .docm file and return them as a list
    """
    temp_file = None
    try:
        if file_path.lower().endswith('.docm'):
            # Fix the content type and create a working .docx file
            temp_file = fix_docm_content_type(file_path)
            doc = Document(temp_file)
        else:
            # Regular .docx file
            doc = Document(file_path)
        
        tables_data = []
        
        for i, table in enumerate(doc.tables):
            table_data = []
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    row_data.append(cell.text.strip())
                table_data.append(row_data)
            tables_data.append({
                'index': i,
                'data': table_data,
                'rows': len(table_data),
                'cols': len(table_data[0]) if table_data else 0
            })
        
        return tables_data
        
    except Exception as e:
        messagebox.showerror("Greška", f"Greška pri čitanju fajla: {str(e)}")
        return []
        
    finally:
        # Clean up temporary file and directory
        if temp_file and os.path.exists(temp_file):
            try:
                temp_dir = os.path.dirname(temp_file)
                import shutil
                shutil.rmtree(temp_dir, ignore_errors=True)
            except:
                pass

def find_table_by_content(tables_data, search_text):
    """
    Find table by searching for specific text in any cell
    """
    for table_info in tables_data:
        for row in table_info['data']:
            for cell in row:
                if search_text.lower() in cell.lower():
                    return table_info
    return None

def modify_table_cell(doc, table_index, row_index, col_index, new_value):
    """
    Modify a specific cell in a table
    """
    try:
        table = doc.tables[table_index]
        cell = table.rows[row_index].cells[col_index]
        cell.text = str(new_value)
        return True
    except Exception as e:
        messagebox.showerror("Greška", f"Greška pri izmeni ćelije: {str(e)}")
        return False

def modify_table_row(doc, table_index, row_index, new_row_data):
    """
    Modify an entire row in a table
    """
    try:
        table = doc.tables[table_index]
        row = table.rows[row_index]
        for i, cell_value in enumerate(new_row_data):
            if i < len(row.cells):
                row.cells[i].text = str(cell_value)
        return True
    except Exception as e:
        messagebox.showerror("Greška", f"Greška pri izmeni reda: {str(e)}")
        return False

def add_table_row(doc, table_index, new_row_data):
    """
    Add a new row to a table
    """
    try:
        table = doc.tables[table_index]
        new_row = table.add_row()
        for i, cell_value in enumerate(new_row_data):
            if i < len(new_row.cells):
                new_row.cells[i].text = str(cell_value)
        return True
    except Exception as e:
        messagebox.showerror("Greška", f"Greška pri dodavanju reda: {str(e)}")
        return False

def process_docm_file():
    """
    Main function to process .docm file - read, modify, and save
    """
    # Select input file
    input_file = filedialog.askopenfilename(
        title="Izaberite .docm fajl",
        filetypes=[("Word documents", "*.docm"), ("Word documents", "*.docx"), ("All files", "*.*")]
    )
    
    if not input_file:
        return
    
    temp_file = None
    try:
        # Handle .docm files specially
        if input_file.lower().endswith('.docm'):
            # Fix the content type and create a working document
            temp_file = fix_docm_content_type(input_file)
            doc = Document(temp_file)
        else:
            # Regular .docx file
            doc = Document(input_file)
        
        # Read all tables
        tables_data = read_docm_tables(input_file)
        
        if not tables_data:
            messagebox.showinfo("Info", "Nema tabela u dokumentu.")
            return
        
        # Display table information
        table_info = "Pronađene tabele:\n\n"
        for i, table in enumerate(tables_data):
            table_info += f"Tabela {i+1}: {table['rows']} redova, {table['cols']} kolona\n"
            # Show first few cells as preview
            if table['data']:
                preview = " | ".join(table['data'][0][:3])  # First 3 cells of first row
                if len(table['data'][0]) > 3:
                    preview += "..."
                table_info += f"Preview: {preview}\n\n"
        
        # Show table information to user
        messagebox.showinfo("Tabele u dokumentu", table_info)
        
        # Example modifications - you can customize this part
        # Let's say we want to modify the first table (index 0)
        if len(tables_data) > 0:
            # Example 1: Modify a specific cell (row 1, column 1)
            # modify_table_cell(doc, 0, 1, 1, "Nova vrednost")
            
            # Example 2: Modify an entire row
            new_data = [klijent, mesto, adresa]
            modify_table_row(doc, 0, 1, new_data)
            
            # Example 3: Add a new row
            # new_row = ["Dodato 1", "Dodato 2", "Dodato 3"]
            # add_table_row(doc, 0, new_row)
            
            # You can add your specific modifications here based on your needs
            # For example, integrate with your database data:
            
            # Get data from your form
            klijent = klijent_entry.get()
            mesto = mesto_entry.get()
            adresa = adresa_entry.get()
            
            # Example: Add client data to first table
            if klijent and mesto and adresa:
                client_row = [klijent, mesto, adresa]
                add_table_row(doc, 0, client_row)
        
        # Save the modified document
        output_file = filedialog.asksaveasfilename(
            title="Sačuvaj izmenjeni dokument",
            defaultextension=".docx",
            filetypes=[("Word documents", "*.docx"), ("All files", "*.*")]
        )
        
        if output_file:
            doc.save(output_file)
            messagebox.showinfo("Uspeh", f"Dokument je sačuvan kao: {output_file}")
    
    except Exception as e:
        messagebox.showerror("Greška", f"Greška pri obradi dokumenta: {str(e)}")
    
    finally:
        # Clean up temporary files
        if temp_file and os.path.exists(temp_file):
            try:
                temp_dir = os.path.dirname(temp_file)
                import shutil
                shutil.rmtree(temp_dir, ignore_errors=True)
            except:
                pass

# EXISTING FUNCTIONS (unchanged)
def uvezi_podatke_o_klijentu():
    global klijent, mesto, adresa, invoice, rok, br_isprave
    con = sq.connect("Evidencija.db")
    c = con.cursor()
    br_isprave = br_isprave_entry.get()
    godina = godina_entry.get()
    
    # Execute the query
    c.execute(f"SELECT klijent, mesto, adresa, invoice, rok FROM Evidencija{godina} WHERE broj_dokumenta = ?", (br_isprave,))
    result = c.fetchone()
    
    if result:
        klijent, mesto, adresa, invoice, rok = result
        
        klijent_entry.delete(0, END)
        mesto_entry.delete(0, END)
        adresa_entry.delete(0, END)
        br_ugovora_entry.delete(0, END)
        datum_entry.delete(0, END)
        
        klijent_entry.insert(0, klijent)
        mesto_entry.insert(0, mesto)
        adresa_entry.insert(0, adresa)
        br_ugovora_entry.insert(0, invoice)
        datum_entry.insert(0, rok)
    else:
        messagebox.showinfo("OBAVEŠTENJE", f"Ne postoji nalog sa brojem {br_isprave}!!!")
    con.close()

def uvezi_prethodnu_ispravu():
    pass

def isprava_maker():
    global klijent, mesto, adresa, invoice, rok, br_isprave
    forma = DocxTemplate('isprava_test.docx')
    klijent = klijent_entry.get()
    mesto = mesto_entry.get()
    adresa = adresa_entry.get()
    invoice = br_ugovora_entry.get()
    rok = datum_entry.get()
    br_isprave = br_isprave_entry.get()
    
    context = {
        # kada bude proširena baza osoblja sa licencama dodati i ta polja da se odmah generišu
        "klijent": klijent,
        "mesto": mesto,
        "adresa": adresa,
        "invoice": invoice,
        "rok": rok,
        "br_dokumenta": br_isprave
    }
    forma.render(context)    

    forma.save(rf"Nove_isprave/{klijent}_{rok}.docx")
    messagebox.showinfo("OBAVEŠTENJE", f"Isprava broj {br_isprave}, za {klijent}, je uspešno sačuvana!")


kreiraj_ispravu_btn = ttkb.Button(root, text="KREIRAJ\nISPRAVU", width=10, command=isprava_maker)
kreiraj_ispravu_btn.grid(row=2, column=0, padx=10, pady=10, sticky="w")

klijent_data = ttkb.Button(root, text="PODACI\nO KLIJENTU", width=10, command=uvezi_podatke_o_klijentu)
klijent_data.grid(row=2, column=1, padx=10, pady=10, sticky="w")

uvezi_ispravu_btn = ttkb.Button(root, text="UVEZI PRETHODNU\nISPRAVU", width=15)
uvezi_ispravu_btn.grid(row=2, column=2, padx=10, pady=10, sticky="w")

# NEW BUTTON FOR TABLE PROCESSING
process_docm_btn = ttkb.Button(root, text="OBRADI\nDOCM FAJL", width=15, command=process_docm_file)
process_docm_btn.grid(row=2, column=3, padx=10, pady=10, sticky="w")

root.mainloop()