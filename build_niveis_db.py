import argparse
import os
import shutil
import sqlite3
import pandas as pd

def map_area(area_val):
    if pd.isna(area_val):
        return "Desconhecido"
    return str(area_val).strip()

def clean_registro(reg_val, ident_val):
    reg_str = str(reg_val).strip() if not pd.isna(reg_val) else ""
    ident_str = str(ident_val).strip() if not pd.isna(ident_val) else ""
    
    # Se registro termina com .0, remove
    if reg_str.endswith(".0"):
        reg_str = reg_str[:-2]
        
    if reg_str != "":
        return reg_str
    elif ident_str != "":
        return ident_str
    else:
        return "N/A"

def main():
    parser = argparse.ArgumentParser(description="Build a SQLite database from a generic levels workbook.")
    parser.add_argument("--input", default="levels.xlsx", help="Input workbook path.")
    parser.add_argument("--sheet", default="Levels", help="Worksheet name.")
    parser.add_argument("--output-db", default="levels_database.db", help="SQLite output path.")
    parser.add_argument("--output-excel", default="levels_consolidated.xlsx", help="Excel output path.")
    parser.add_argument("--area-column", type=int, default=1, help="Zero-based area column.")
    parser.add_argument("--identifier-column", type=int, default=2, help="Zero-based primary identifier column.")
    parser.add_argument("--fallback-identifier-column", type=int, default=3, help="Zero-based fallback identifier column.")
    parser.add_argument("--entity-column", type=int, default=4, help="Zero-based entity column.")
    parser.add_argument(
        "--level-columns",
        default="8,7,9",
        help="Comma-separated zero-based columns for Level_1, Level_2, Level_3.",
    )
    args = parser.parse_args()

    file_path = args.input
    temp_path = os.path.join(os.path.dirname(os.path.abspath(file_path)), "_levels_build.xlsx")
    db_path = args.output_db
    excel_out_path = args.output_excel
    level_columns = [int(value.strip()) for value in args.level_columns.split(",") if value.strip()]
    if len(level_columns) != 3:
        parser.error("--level-columns must contain exactly three column indexes")

    print("Starting level extraction...")
    
    # 1. Copia o arquivo para evitar locks
    if not os.path.exists(file_path):
        print(f"Input file not found: {file_path}")
        return
        
    shutil.copy2(file_path, temp_path)
    
    try:
        # 2. Carrega a aba correspondente
        df = pd.read_excel(temp_path, sheet_name=args.sheet, header=None)
        print(f"Loaded sheet '{args.sheet}'. Rows read: {len(df)}")
        
        parsed_records = []
        
        for idx, row in df.iterrows():
            area_raw = row.iloc[args.area_column]
            ident_raw = row.iloc[args.identifier_column]
            reg_raw = row.iloc[args.fallback_identifier_column]
            entity_raw = row.iloc[args.entity_column]
            level_1_raw = row.iloc[level_columns[0]]
            level_2_raw = row.iloc[level_columns[1]]
            level_3_raw = row.iloc[level_columns[2]]
            
            # Pula linhas de cabeçalho e linhas vazias
            if pd.isna(entity_raw) or str(entity_raw).strip().lower() in ["entity", "name", ""]:
                continue
                
            if pd.isna(area_raw) or str(area_raw).strip().lower() in ["area", "area / sector", ""]:
                continue
                
            # Mapeamentos e limpezas
            entity = str(entity_raw).strip()
            area = map_area(area_raw)
            identifier = clean_registro(reg_raw, ident_raw)
            
            level_2 = str(level_2_raw).strip() if not pd.isna(level_2_raw) else ""
            level_1 = str(level_1_raw).strip() if not pd.isna(level_1_raw) else ""
            level_3 = str(level_3_raw).strip() if not pd.isna(level_3_raw) else ""
            
            parsed_records.append({
                "Entity": entity,
                "Area": area,
                "Identifier": identifier,
                "Level_1": level_1,
                "Level_2": level_2,
                "Level_3": level_3
            })
            
        print(f"Total of records processed: {len(parsed_records)}")
        
        # 3. Cria o DataFrame final
        df_final = pd.DataFrame(parsed_records)
        
        # 4. Salva no banco de dados SQLite
        print(f"Saving SQLite database: {db_path}")
        conn = sqlite3.connect(db_path)
        df_final.to_sql("levels", conn, if_exists="replace", index=False)
        conn.close()
        print("[OK] SQLite database updated.")
        
        # 5. Salva em arquivo Excel
        print(f"Saving Excel workbook: {excel_out_path}")
        df_final.to_excel(excel_out_path, sheet_name="Levels", index=False)
        print("[OK] Excel workbook updated.")
        
    except Exception as e:
        print("Processing error:", e)
    finally:
        if os.path.exists(temp_path):
            os.remove(temp_path)
            print("Temporary file removed.")
            
if __name__ == "__main__":
    main()
