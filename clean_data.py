# Clean and format each sheet for consistent analysis

def clean_sheet(df):
    # Drop rows that seem to be headers repeated or empty
    df = df.dropna(how='all')
    # Drop first row if it repeats headers
    if df.iloc[0].astype(str).str.contains("Date|Montant|Type|Produit", case=False).any():
        df = df.iloc[1:]
    # Reset index
    df = df.reset_index(drop=True)
    return df

# Clean each sheet
ventes_df = clean_sheet(pd.read_excel(file_path, sheet_name="Ventes_Recettes"))
depenses_df = clean_sheet(pd.read_excel(file_path, sheet_name="Depenses_Charges"))
credits_df = clean_sheet(pd.read_excel(file_path, sheet_name="Credits"))
tableau_df = clean_sheet(pd.read_excel(file_path, sheet_name="Tableau_de_bord"))

# Format date columns properly
for df in [ventes_df, depenses_df, credits_df]:
    for col in df.columns:
        if "Date" in col:
            df[col] = pd.to_datetime(df[col], errors="coerce")

# Convert monetary columns to numeric
def convert_monetary(df):
    for col in df.columns:
        if "FCFA" in col or "Montant" in col or "Total" in col or "Avance" in col or "Acompte" in col or "payer" in col:
            df[col] = (
                df[col]
                .astype(str)
                .str.replace(r"[^\d.-]", "", regex=True)
                .replace("", None)
                .astype(float)
            )
    return df

ventes_df = convert_monetary(ventes_df)
depenses_df = convert_monetary(depenses_df)
credits_df = convert_monetary(credits_df)

# Save cleaned file
cleaned_path = "/mnt/data/INANA_TEXTILE_Finances_Pro_CLEANED.xlsx"
with pd.ExcelWriter(cleaned_path) as writer:
    ventes_df.to_excel(writer, sheet_name="Ventes_Recettes_Clean", index=False)
    depenses_df.to_excel(writer, sheet_name="Depenses_Charges_Clean", index=False)
    credits_df.to_excel(writer, sheet_name="Credits_Clean", index=False)
    tableau_df.to_excel(writer, sheet_name="Tableau_de_bord_Clean", index=False)

cleaned_path
