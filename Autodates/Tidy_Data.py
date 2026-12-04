import pandas as pd
from pathlib import Path

# 1. Definir la ruta de la carpeta con los archivos sucios
Inbox = Path(__file__).resolve().parent / "Messy_Data"
list_tables = []

# 2. Recorrer todos los archivos .csv dentro de carpeta_entrada
for file in Inbox.glob("*.csv"):
    try:
        df = pd.read_csv(file)
    except Exception as e:
        print(f"error processing file {file.name}: {e}")
        continue

    if df.empty:
        print(f"The file {file.name} is empty and will be ignored.")
        continue

    list_tables.append(df)

# 3. Unir todas las tablas de la lista en una sola tabla maestra
if list_tables:
    master_table = pd.concat(list_tables, ignore_index=True)

    # 4. Limpiar los datos
    master_table = master_table.dropna(how="all")

    if "client" in master_table.columns:
        master_table["client"] = master_table["client"].astype(str).str.strip().str.title()

    if "product" in master_table.columns:
        master_table["product"] = master_table["product"].astype(str).str.strip().str.title()

    if "cost" in master_table.columns:
        master_table["cost"] = pd.to_numeric(master_table["cost"], errors="coerce")

    if "date" in master_table.columns:
        master_table["date"] = pd.to_datetime(master_table["date"], errors='coerce')

    master_table = master_table.drop_duplicates()

    # 5. Guardar el resultado final en Excel
    try:
        master_table.to_excel("Final_Report.xlsx", index=False)
        print("¡Report generated successfully!")
    except PermissionError:
        print("Error: file locked or open.")
    except Exception as e:
        print(f"Error while saving the Excel file: {e}")

else:
    print("No files found to process.")