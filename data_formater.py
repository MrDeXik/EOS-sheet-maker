import conf as config
import pandas as pd
import numpy as np
import glob
from sheet_style import style_excel_file

def build_age_category_lookup(kategorie_section) -> dict:
    """Builds a reverse lookup dictionary mapping individual years to their category."""
    year_to_cat = {}
    for age_cat, age_range_str in kategorie_section.items():
        parts = [p.strip() for p in age_range_str.split(",")]
        
        start_year = int(parts[0])
        end_year = int(parts[1]) if len(parts) > 1 else start_year
        
        for year in range(start_year, end_year + 1):
            year_to_cat[str(year)] = age_cat
            
    return year_to_cat

def find_age_category(age_str: str, sex: str, year_to_cat: dict[str, str]) -> str:
    birth_year = age_str.split('-')[0].strip()
    age_cat = year_to_cat.get(birth_year)
    print(f"Age: {age_str}, Sex: {sex}, Birth Year: {birth_year}, Age Category: {age_cat}")
    
    if not age_cat:
        return "muži" if sex[0].lower() == 'm' else "ženy"
        
    age_cat_upper = age_cat.upper()
    if age_cat_upper in ("U8", "U10"):
        return age_cat_upper
    
    prefix = 'M' if sex[0].lower() == 'm' else 'W'
    return prefix + age_cat_upper

def process_transportation(df: pd.DataFrame) -> pd.DataFrame:
    # Create masks to catch variations of "Vlastní" and "Společná" in the "Doprava" column
    mask_own = df["Doprava"].astype("string").str.contains(r"vlastn[íi]?\w*", regex=True, na=False, case=False)
    mask_shared = df["Doprava"].astype("string").str.contains(r"spole[čc]?\w*", regex=True, na=False, case=False)

    conditions = [
        mask_own & mask_shared, # Both present -> leave untouched
        mask_own,
        mask_shared,
    ]

    choices = [df["Doprava"], "Vlastní", "Společná"]
    df["Doprava"] = np.select(conditions, choices, default=df["Doprava"])
    return df

def process_data(competition_name: str):
    if competition_name is None or competition_name.strip() == "":
        raise ValueError("Competition name cannot be empty or None.")

    conf = config.readConfig()
    year_to_cat = build_age_category_lookup(conf["kategorie"])

    for file in glob.glob("./dochazka-udalosti-*.xlsx"):
        print(f"Processing file: {file}")
        xls = pd.ExcelFile(file)
        df = pd.read_excel(file, index_col=None, header=0, usecols="B,C,D,I,J,R,Y", sheet_name=xls.sheet_names[0])

        # Filter out only participants who are attending the event
        # Rename columns to match the expected format for further processing
        attendKey = "Účastní se?"
        filt = (df[attendKey] == "ne")
        df = df.drop(df[filt].index)
        df = df.reset_index(drop=True)
        df = df.drop(columns=[attendKey])
        df.rename(columns={"Omluvenka/Poznámka": "Doprava", "Telefon": "Telefon rodičů"}, inplace=True)

        # Combine first name and last name into a single column
        df["Jméno"] = (df["Příjmení"].astype(str) + " " + df["Jméno"].astype(str))
        df = df.drop(columns=["Příjmení"])

        df = process_transportation(df)

        # Add age category based on birth date and sex
        ageKey = "Datum narození"
        sexKey = "Pohlaví"
        agecatKey = "Věková kategorie"
        for index, row in df.iterrows():
            age = row[ageKey]
            sex = row[sexKey]
            df.at[index, ageKey] = find_age_category(age, sex, year_to_cat)
        df.rename(columns={ageKey: agecatKey}, inplace=True)
        df = df.drop(columns=[sexKey])

        # Add weight category and weight columns next to the age category column
        col_index = df.columns.tolist().index(agecatKey)
        df.insert(loc=col_index + 1, column="Váhová kategorie", value="")
        df.insert(loc=col_index + 2, column="Váha", value="")

        # Add blank column for entry fee. There will be checkboxes added in the Excel file for this column
        last_col_index = df.columns.tolist().index("Telefon rodičů")
        df.insert(loc=last_col_index + 1, column="Startovné zaplaceno", value="")

        # Sort the DataFrame by age category, sex, transportation, name, and group
        df["_sort_age"] = df[agecatKey].str.extract(r"U(\d+)")[0].fillna(99).astype(int)
        df["_sort_sex"] = df[agecatKey].str.extract(r"^([A-Z])")[0]
        df = df.sort_values(
            by=["_sort_age", "_sort_sex", "Doprava", "Jméno"],
            ascending=[True, True, True, True]
        )
        df = df.drop(columns=["_sort_sex", "_sort_age"])
        df = df.reset_index(drop=True)

        print(df)

        output_filename = f"Soupiska {competition_name}.xlsx"
        df.to_excel(output_filename, index=False)

        # --- STYLING WITH OPENPYXL ---
        style_excel_file(output_filename, agecatKey)
        print(f"File saved as: {output_filename}")