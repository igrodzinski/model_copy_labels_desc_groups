import pandas as pd
import os

# === 1. Wczytywanie plików ===
file1_path = input("Podaj pełną ścieżkę do pierwszego pliku .xlsx: ")
sheet1 = input("Podaj nazwę arkusza w pierwszym pliku: ")
file2_path = input("Podaj pełną ścieżkę do drugiego pliku .xlsx: ")
sheet2 = input("Podaj nazwę arkusza w drugim pliku: ")

# wczytanie do DataFrame
df1 = pd.read_excel(file1_path, sheet_name=sheet1)
df2 = pd.read_excel(file2_path, sheet_name=sheet2)

# === 2. Utworzenie klucza w obu df ===
df1["KEY"] = df1["TABLE_NAME"].astype(str) + "_" + df1["COLUMN_NAME"].astype(str)
df2["KEY"] = df2["TABLE_NAME"].astype(str) + "_" + df2["COLUMN_NAME"].astype(str)

# === 3. Dołączenie danych z df1 do df2 ===
# bierzemy tylko potrzebne kolumny z df1
merge_cols = ["KEY", "LABEL", "DESCRIPTION", "GROUP_LABEL"]

if not set(["LABEL", "DESCRIPTION", "GROUP_LABEL"]).issubset(df1.columns):
    raise ValueError("Brakuje jednej z kolumn: LABEL, DESCRIPTION, GROUP_LABEL w pierwszym pliku")

# merge
merged = df2.merge(df1[merge_cols], on="KEY", how="left", suffixes=("", "_df1"))

# === 4. Zapis do nowego pliku ===
output_file = input("Podaj nazwę pliku wynikowego (bez .xlsx): ")
output_path = os.path.join(os.path.dirname(file2_path), output_file + ".xlsx")

merged.to_excel(output_path, index=False)

print(f"Plik wynikowy zapisany jako: {output_path}")
