# -*- coding: utf-8 -*-
"""
Finder lærepladser baseret på:
1. Uddannelse (Datatekniker / Elektriker)
2. Speciale (kun hvis Datatekniker)
3. Region (Sjælland / Fyn / Jylland)

Henter data fra:
  - C:\laereplads_finder\data.xlsx  (Datatekniker)
  - C:\laereplads_finder\elektriker.xlsx  (Elektriker)

Gemmer resultat i:
  - C:\laereplads_finder\søge_redsultater.txt

Ekstra funktion:
  - Filtrerer virksomheder uden email fra
  - Tilbyder at oprette en ansøgning baseret på skabelon.txt
  - Udskifter "netIP" med virksomhedens navn
  - Tilføjer virksomhedens email nederst
  - Gemmer resultat i "C:\laereplads_finder\skabelon done.txt"
  - Husker hvilke virksomheder der allerede er brugt
"""

import pandas as pd
import os

# === FILE PATHS ===
DATA_FILE = r"C:\laereplads_finder\data.xlsx"
ELEK_FILE = r"C:\laereplads_finder\elektriker.xlsx"
OUTPUT_FILE = r"C:\laereplads_finder\søge_redsultater.txt"
SKABELON_FILE = r"C:\laereplads_finder\skabelon.txt"
SKABELON_DONE_FILE = r"C:\laereplads_finder\skabelon done.txt"
USED_FILE = r"C:\laereplads_finder\brugte_virksomheder.txt"

# === TRIN 1: VÆLG UDDANNELSE ===
print("Vælg din uddannelse:")
print("1 - Datatekniker")
print("2 - Elektriker")
udd_choice = input("Skriv 1 eller 2: ").strip()

if udd_choice == "1":
    input_file = DATA_FILE
    udd_text = "Datatekniker"

    # === VÆLG SPECIALE ===
    print("\nVælg dit speciale:")
    print("1 - Datatekniker med speciale i programmering")
    print("2 - Datatekniker med speciale i infrastruktur")
    print("3 - It-supporter")
    speciale_choice = input("Skriv 1, 2 eller 3: ").strip()

    if speciale_choice == "1":
        search_terms = ["programmering", "programør", "developer", "software"]
        speciale_text = "Programmering"
    elif speciale_choice == "2":
        search_terms = ["infrastruktur", "netværk", "server", "it drift", "network"]
        speciale_text = "Infrastruktur"
    elif speciale_choice == "3":
        search_terms = ["it-support", "support", "helpdesk", "it supporter"]
        speciale_text = "IT Support"
    else:
        print("⚠️ Ugyldigt valg — skriv kun 1, 2 eller 3.")
        exit()

elif udd_choice == "2":
    input_file = ELEK_FILE
    udd_text = "Elektriker"
    speciale_text = ""
    search_terms = ["elektriker", "elinstallatør", "installation", "automation"]

else:
    print("⚠️ Ugyldigt valg — skriv kun 1 eller 2.")
    exit()

# === TRIN 2: VÆLG REGION ===
print("\nVælg din region:")
print("1 - Sjælland (1000–4999)")
print("2 - Fyn (5000–5999)")
print("3 - Jylland (6000–9999)")
region_choice = input("Skriv 1, 2 eller 3: ").strip()

if region_choice == "1":
    region_min, region_max, region_text = 1000, 4999, "Sjælland"
elif region_choice == "2":
    region_min, region_max, region_text = 5000, 5999, "Fyn"
elif region_choice == "3":
    region_min, region_max, region_text = 6000, 9999, "Jylland"
else:
    print("⚠️ Ugyldigt valg — skriv kun 1, 2 eller 3.")
    exit()

print(f"\n🔍 Søger efter {udd_text} {speciale_text} i region: {region_text}")

# === LÆS EXCEL ===
try:
    df = pd.read_excel(input_file)
except FileNotFoundError:
    print(f"⚠️ Filen blev ikke fundet: {input_file}")
    exit()
except Exception as e:
    print("⚠️ Fejl ved indlæsning af Excel-fil:", e)
    exit()

# === NORMALISER KOLONNER ===
df.columns = [str(c).strip().lower() for c in df.columns]

# === FIND KOLONNER ===
name_col = next((c for c in df.columns if "navn" in c or "firma" in c or "name" in c), None)
mail_col = next((c for c in df.columns if "mail" in c or "email" in c), None)
phone_col = next((c for c in df.columns if "telefon" in c or "phone" in c or "tlf" in c), None)
post_col = next((c for c in df.columns if "post" in c or "by" in c or "distrikt" in c), None)

if not name_col:
    name_col = df.columns[0]
if not mail_col and len(df.columns) > 1:
    mail_col = df.columns[1]
if not phone_col and len(df.columns) > 2:
    phone_col = df.columns[2]

cols_to_use = [c for c in [name_col, mail_col, phone_col, post_col] if c]

# === FILTER EFTER SPECIALE ===
def matches_speciale(row):
    row_str = " ".join(map(str, row)).lower()
    return any(term in row_str for term in search_terms)

filtered_df = df[df.apply(matches_speciale, axis=1)]

# === FILTER EFTER REGION ===
if post_col:
    def in_region(value):
        try:
            num = int(str(value)[:4])
            return region_min <= num <= region_max
        except:
            return False
    filtered_df = filtered_df[filtered_df[post_col].apply(in_region)]
else:
    print("⚠️ Ingen postdistrikt-kolonne fundet — viser alle resultater.")

# === FILTER FRA VIRKSOMHEDER UDEN EMAIL ===
if mail_col:
    filtered_df = filtered_df[filtered_df[mail_col].notna() & (filtered_df[mail_col].astype(str).str.strip() != "")]
else:
    print("⚠️ Ingen email-kolonne fundet — kan ikke filtrere efter email.")

if filtered_df.empty:
    print("⚠️ Ingen resultater fundet for dit valg.")
    exit()

# === GEM RESULTATER ===
os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
    header = f"Uddannelse: {udd_text} {speciale_text} | Region: {region_text}\n"
    f.write(header + "=" * len(header) + "\n\n")
    for idx, row in enumerate(filtered_df[cols_to_use].itertuples(index=False), start=1):
        line_parts = []
        for col, value in zip(cols_to_use, row):
            if pd.notna(value) and str(value).strip():
                line_parts.append(f"{col.capitalize()}: {value}")
        if line_parts:
            f.write(f"{idx}. " + " | ".join(line_parts) + "\n")

print(f"\n✅ Færdig! {len(filtered_df)} virksomheder gemt i '{OUTPUT_FILE}'")

# === EKSTRA FUNKTION: SEND ANSØGNING ===

def load_used_companies():
    if os.path.exists(USED_FILE):
        with open(USED_FILE, "r", encoding="utf-8") as f:
            return set(line.strip() for line in f if line.strip())
    return set()

def save_used_company(name):
    with open(USED_FILE, "a", encoding="utf-8") as f:
        f.write(name + "\n")

def generate_application(company_name, email):
    try:
        with open(SKABELON_FILE, "r", encoding="utf-8") as f:
            content = f.read()
    except FileNotFoundError:
        print(f"⚠️ Skabelonfilen blev ikke fundet: {SKABELON_FILE}")
        return

    # Replace company name and add email
    new_content = content.replace("netIP", company_name)
    new_content += f"\n\nKontakt: {email}"

    # Save into the fixed output file
    with open(SKABELON_DONE_FILE, "w", encoding="utf-8") as f:
        f.write(new_content)

    print(f"📄 Skabelon opdateret og gemt i: {SKABELON_DONE_FILE}")

# === START ANSØGNINGSLOOP ===
used_companies = load_used_companies()
available = filtered_df[~filtered_df[name_col].isin(used_companies)]

if available.empty:
    print("⚠️ Alle virksomheder i denne søgning er allerede brugt.")
else:
    while True:
        ans = input("\nVil du sende en ansøgning nu? (ja/nej): ").strip().lower()
        if ans != "ja":
            break

        for _, row in available.iterrows():
            company_name = str(row[name_col]).strip()
            if company_name in used_companies:
                continue
            email = str(row[mail_col]).strip() if mail_col and pd.notna(row[mail_col]) else "(ingen email)"
            generate_application(company_name, email)
            save_used_company(company_name)
            used_companies.add(company_name)
            break
        else:
            print("⚠️ Ingen flere nye virksomheder tilbage.")
            break

        again = input("Vil du sende en ny ansøgning til en anden virksomhed? (ja/nej): ").strip().lower()
        if again != "ja":
            break

print("\n✅ Program afsluttet.")
