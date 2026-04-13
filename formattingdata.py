import pandas as pd

def clean_excel(pnlforanalysis: str, output_file: str) -> None:
    # Load Excel file
    df = pd.read_excel("pnlforanalysis.xlsx", engine="openpyxl")

    # 1. Clean column names
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_", regex=False)
    )

    # 2. Drop fully empty rows
    df = df.dropna(how="all")

    # 3. Remove duplicate rows
    df = df.drop_duplicates()

    # 4. Strip whitespace from all string columns
    string_cols = df.select_dtypes(include="object").columns

    for col in string_cols:
        df[col] = df[col].astype(str).str.strip()

    # 5. Convert empty strings to NaN
    df = df.replace(r"^\s*$", pd.NA, regex=True)

    # 6. Drop fully empty columns
    df = df.dropna(axis=1, how="all")

    # 7. Save cleaned Excel file
    df.to_excel(output_file, index=False, engine="openpyxl")

    print(f"✅ Cleaned file saved to: {output_file}")


# ---------- RUN ----------
if __name__ == "__main__":
    clean_excel("pnlforanalysis.xlsx", "cleaned_output.xlsx")