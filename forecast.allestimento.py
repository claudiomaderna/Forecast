import os
import pandas as pd
import yaml
from datetime import datetime
from dateutil.relativedelta import relativedelta
from openpyxl import load_workbook

# ----------------- FUNZIONE UTILE -----------------
def pausa(msg="Push enter to continue..."):
    input(f"\n=== {msg} ===\n")

# ===== LETTURA CONFIG =====
with open("config.yaml", "r") as f:
    config = yaml.safe_load(f)

input_file = config["input_file"]
sheet_name = config["sheet_name"]  # può essere int o str
header_row = config["header_row"]
rows_to_skip = config["rows_to_skip"]
output_folder = config.get("output_folder", ".")
usecols = config.get("usecols", None)   

#output_file_name = config.get("output_file_name", "Forecast_HT.xlsx")
printable_columns = config.get("printable_columns", [
    "Item Name *", "Vendor", "Catalog #", "Location", "Sub-location",
    "Amount in Stock", "Amount in Stock Units", "Unit Size"
])

# ===== CONTROLLO FILE INPUT =====
if not os.path.exists(input_file):
    raise FileNotFoundError(f"❌ File not found: {input_file}")
if not os.path.exists(output_folder):
    os.makedirs(output_folder)

# ===== INTERAZIONE UTENTE PER OUTPUT =====
#output_folder = input(f"Insert or confirm the output folder path [{default_output_folder}]: ").strip() or default_output_folder
#output_file_name = input(f"Insert the output file name [{default_output_file_name}]: ").strip() or default_output_file_name
#if not os.path.exists(output_folder):
#    os.makedirs(output_folder)

# ===== CONTROLLO FOGLIO =====
xls = pd.ExcelFile(input_file)
print("sheets present in excel:", xls.sheet_names)

if isinstance(sheet_name, int):
    if sheet_name < 0 or sheet_name >= len(xls.sheet_names):
        raise ValueError(f"❌ sheet index {sheet_name} out of range. Available sheets: {xls.sheet_names}")
    active_sheet_name = xls.sheet_names[sheet_name]
    print(f"✅ I'm reading sheet called {sheet_name}: '{active_sheet_name}'")
else:
    if sheet_name not in xls.sheet_names:
        raise ValueError(f"❌ Sheet '{sheet_name}' does not exist. Available sheets: {xls.sheet_names}")
    active_sheet_name = sheet_name
    print(f"✅ reading: '{active_sheet_name}'")

# ===== LETTURA DATAFRAME =====
df = pd.read_excel(input_file, sheet_name=active_sheet_name, header=header_row, skiprows=rows_to_skip,usecols=usecols)

# Rimuove colonne duplicate (stesso nome)
df = df.loc[:, ~df.columns.duplicated()]


# Normalizzazione colonne
df.columns = df.columns.str.strip().str.replace('\n', ' ').str.replace('\r', '').str.lower()
printable_columns_lower = [c.lower() for c in printable_columns]

# Controllo colonne mancanti
missing_cols = [c for c in printable_columns_lower if c not in df.columns]
if missing_cols:
    raise KeyError(f"❌ following columns are missing : {missing_cols}")


# ===== VERSIONE STAMPABILE =====
today = datetime.now().strftime("%Y%m%d")
df_printable = df[printable_columns_lower].sort_values(by=["location", "sub-location", "item name *"])
printable_file_name = os.path.join(output_folder, f"Inventory_{today}_printable.xlsx")
df_printable.to_excel(printable_file_name, index=False)

print(f"💾 saved printable version: {printable_file_name}")


pausa("Open editable Inventory_printable version from output folder. Update stock and save it before to continue")

# ================= STEP 2: UPDATE INVENTORY =================
print("=== STEP 2: Update Inventory ===")

"""""
inventory_files = [
    f for f in os.listdir(output_folder)
    if f.endswith(".xlsx") and "Updated" in f and "Inventory" in f
]
if not inventory_files:
    raise FileNotFoundError("❌ Nessun file 'Updated Inventory' trovato.")

latest_inventory = max(inventory_files, key=lambda f: os.path.getmtime(os.path.join(output_folder, f)))
inventory_path = os.path.join(output_folder, latest_inventory)
print(f"📄 Ultimo Updated Inventory trovato: {inventory_path}")
"""

df_update_inventory = pd.read_excel(printable_file_name)

df_update_inventory.columns = df_update_inventory.columns.str.strip().str.lower()
required_cols = ["catalog #", "amount in stock"]
for col in required_cols:
    if col not in df_update_inventory.columns:
        raise KeyError(f"❌ Column '{col}' missing in Inventory_printable")

inventory_map = df_update_inventory.set_index("catalog #")["amount in stock"].to_dict()

xls_template = pd.ExcelFile(input_file)
sheet_names = xls_template.sheet_names
df_template_sheet1 = pd.read_excel(input_file, sheet_name=1)
df_template_sheet1.columns = df_template_sheet1.columns.str.strip().str.lower()

for col in required_cols:
    if col not in df_template_sheet1.columns:
        raise KeyError(f"❌ Column '{col}' missing in Template sheet[1]")

df_template_sheet1["amount in stock"] = df_template_sheet1["catalog #"].map(inventory_map)

# Costruisci il nuovo nome file
updated_inventory = os.path.join(output_folder, f"Updated_Inventory_{today}.xlsx")



# Salva il foglio aggiornato in un nuovo file
with pd.ExcelWriter(updated_inventory, engine="openpyxl", mode="w") as writer:
    df_template_sheet1.to_excel(writer, sheet_name=sheet_names[1], index=False)
    
'''
print(f"DEBUG: Ho salvato questo file → {updated_inventory}")
print("DEBUG: File realmente presenti nella cartella output:")
print(os.listdir(output_folder))
'''

print(f"✅ File input updated: {updated_inventory} (sheet '{sheet_names[1]}' updated)")
#pausa("Fine STEP 2. check update_inventory file, copy the amounts and paste on input file to import in quartzy")




# === STEP 3: Forecast Preparation ===
import glob, os, re
from openpyxl import load_workbook
import pandas as pd

print("\n=== STEP 3: Forecast Preparation ===")

def normalize_code(code):
    """Normalizza un codice articolo rimuovendo spazi, trattini e trasformando in maiuscolo."""
    if not isinstance(code, str):
        code = str(code) if code is not None else ""
    return re.sub(r"[^A-Za-z0-9]", "", code).upper().strip()


def fuzzy_match_code(cat_number, inventory_codes):
    """Trova la prima corrispondenza fuzzy tra il codice del check file e i codici di Updated Inventory."""
    if not cat_number:  # se è None o stringa vuota
        return None
    cat_norm = normalize_code(cat_number)
    if not cat_norm:  # se dopo la normalizzazione non resta nulla
        return None

    for inv_code in inventory_codes:
        if not inv_code:  # salta valori vuoti
            continue
        inv_norm = normalize_code(inv_code)
        if not inv_norm:
            continue

        # match se uno è contenuto nell'altro
        if cat_norm in inv_norm or inv_norm in cat_norm:
            return inv_code  # restituisce il codice originale trovato

    return None



# --- Trova ultimo Updated Inventory valido ---
inventory_files = [
    f for f in glob.glob(os.path.join(output_folder, "Updated_Inventory_*.xlsx"))
    if not os.path.basename(f).startswith("~$")
]

if not inventory_files:
    raise FileNotFoundError("❌ No file Updated_Inventory_*.xlsx found")

inventory_path = max(inventory_files, key=os.path.getmtime)
print(f"📄 Last Updated Inventory found: {inventory_path}")

# Leggi il file Updated Inventory
df_inventory = pd.read_excel(inventory_path, sheet_name=0, engine="openpyxl")

# Normalizza nomi colonne: minuscolo + rimuove spazi iniziali/finali
df_inventory.columns = df_inventory.columns.str.strip().str.lower()
print("📊 Columns normalized in Updated Inventory:", df_inventory.columns.tolist())

# Ora usa i nomi normalizzati
expected_cols = ["catalog #", "amount in stock"]
for col in expected_cols:
    if col not in df_inventory.columns:
        raise KeyError(f"❌ Column '{col}' not found in Updated Inventory")

# Normalizza anche la colonna per la mappa
df_inventory["catalog #"] = df_inventory["catalog #"].apply(normalize_code)
inventory_map = df_inventory.set_index("catalog #")["amount in stock"].to_dict()


# --- Check config.yaml ---
check_file = config.get("check_file")
if not check_file or not os.path.exists(check_file):
    raise FileNotFoundError(f"❌ check file not found: {check_file}")

# --- Apri il file check ---
wb_check = load_workbook(check_file)
ws_check = wb_check.worksheets[0]  # usa sempre il primo foglio

# Trova colonna "Cat Number" nel check file
col_cat_check = None
for col in range(1, ws_check.max_column + 1):
    val = ws_check.cell(row=1, column=col).value
    if val and str(val).strip().lower() == "cat number":
        col_cat_check = col
        break

if not col_cat_check:
    raise KeyError("❌ No column 'Cat Number' found in check_file")

# Colonne E-G
col_e = 5  # Inventory
col_f = 6  # Forecast + mese corrente
col_g = 7  # Forecast +1 mese

# Calcola le date relative
inventory_date = datetime.now()
prev_month = inventory_date - relativedelta(months=1)  # mese precedente
next_month = inventory_date + relativedelta(months=1)  # mese successivo

# Aggiorna intestazioni
ws_check.cell(row=1, column=col_e).value = f"{prev_month.strftime('%B')}_Inventory"
ws_check.cell(row=1, column=col_f).value = f"{inventory_date.strftime('%B')}_Forecast"
ws_check.cell(row=1, column=col_g).value = f"{next_month.strftime('%B')}_Forecast"

# --- Popola colonna E + debug riga per riga ---
missing = []
for r in range(2, ws_check.max_row + 1):
    cat_value = ws_check.cell(row=r, column=col_cat_check).value
    cat_norm = normalize_code(cat_value)

    if cat_norm and cat_norm in inventory_map:
        stock_val = inventory_map[cat_norm]
        ws_check.cell(row=r, column=col_e).value = stock_val
        print(f"✔ Row {r}: Cat Number = {cat_value} → found {stock_val}")
    else:
        ws_check.cell(row=r, column=col_e).value = None
        if cat_value:
            missing.append(cat_value)
            print(f"✘ Riga {r}: Cat Number = {cat_value} → no match")

# --- Shift forecast: copia G → F, pulisci G ---
for r in range(2, ws_check.max_row + 1):
    ws_check.cell(row=r, column=col_f).value = ws_check.cell(row=r, column=col_g).value
    ws_check.cell(row=r, column=col_g).value = None

# --- Salva file aggiornato ---
check_out = os.path.join(output_folder, f"Forecast_Prepared_{inventory_date.strftime('%Y%m%d')}.xlsx")
wb_check.save(check_out)

print(f"\n✅ Column is filled with value 'Amount in Stock' da {os.path.basename(inventory_path)}")
if missing:
    print(f"⚠️ No match found for {len(missing)} codes ( max 10):")
    print(missing[:10])
print(f"💾 Saved file: {check_out}")

# === STEP 3: Copia colonna TOT in Forecast_Prepared ===

# Recupero percorso del file da config.yaml
forecast_request_file = config.get("forecast_request")
if not forecast_request_file or not os.path.exists(forecast_request_file):
    raise FileNotFoundError(f"❌ File forecast_request not found: {forecast_request_file}")

# Leggo forecast_request (foglio 0)
df_request = pd.read_excel(forecast_request_file, sheet_name=0)

if "TOT" not in df_request.columns:
    raise ValueError("❌ Column 'TOT' not found in forecast_request")

tot_values = df_request["TOT"].tolist()

# Apro Forecast_Prepared (foglio 0)
wb = load_workbook(check_out)
ws = wb.worksheets[0]

# Scrivo in colonna G a partire da riga 2 (per non sovrascrivere l'intestazione)
for i, value in enumerate(tot_values, start=2):
    ws[f"G{i}"] = value

# Salvo modifiche
wb.save(check_out)

#cancella printable file
os.remove(printable_file_name)

print(f"✅ Pasted {len(tot_values)} values from 'TOT' in column G of Forecast_Prepared")
print("\n🎉 Pipeline successfully complete!")

import shutil

# === FINE PIPELINE: sposta i file in "history forecast" ===
history_folder = os.path.join(output_folder, "history_forecast")
os.makedirs(history_folder, exist_ok=True)  # crea la cartella se non esiste

# 4) Prima di spostare, salva anche una copia come Forecast_HT.xlsx (check_file)
if os.path.exists(check_out):
    try:
        shutil.copy2(check_out, check_file)  # check_file = percorso Forecast_HT.xlsx
        print(f"📑 Copy saved as {check_file}")
    except PermissionError:
        print(f"❌ Impossibil overwrite {check_file}")
else:
    print(f"⚠️ File Forecast_Prepared not found: {check_out}")
    
# Poi sposta Forecast_Prepared e Updated_Inventory in history_forecast
files_to_move = [check_out, updated_inventory]
for f in files_to_move:
    if os.path.exists(f):
        dest = os.path.join(history_folder, os.path.basename(f))
        shutil.move(f, dest)
        print(f"📦 moved {f} → {dest}")
    else:
        print(f"⚠️ File not found, not moved: {f}")
        
# === Salva una copia dell'input file ===
if os.path.exists(input_file):
    input_base = os.path.splitext(os.path.basename(input_file))[0]
    input_ext = os.path.splitext(input_file)[1]
    archived_input = os.path.join(history_folder, f"{input_base}_{today}{input_ext}")
    shutil.copy2(input_file, archived_input)  # copy2 mantiene metadati
    print(f"🗂️ Copy input saved as: {archived_input}")
else:
    print(f"⚠️ Input file not found, no copies saved.")




print(f"📂 old file are registered in : {history_folder}")
print("\n🎉 Pipeline successfully completed!")