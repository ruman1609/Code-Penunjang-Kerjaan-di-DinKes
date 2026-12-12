import pandas as pd
import glob
from datetime import datetime
import numpy as np
from tqdm import tqdm


def process_stunting_data(source_dir="./source", output_file="results.xlsx"):
    """
    Process Excel files to count stunted balita per Desa/Kel
    """
    # Collect all Excel files
    excel_files = glob.glob(f"{source_dir}/*.xlsx")
    
    if not excel_files:
        print("No Excel files found in source directory")
        return
    
    # List to store processed dataframes
    all_dataframes = []
    
    for file_path in tqdm(excel_files, desc="Reading Excel Files", unit="file"):
        try:
            xls = pd.ExcelFile(file_path)
            for sheet_name in tqdm(xls.sheet_names, desc=f"  Sheets in {file_path}", unit="sheet"):
                df = pd.read_excel(xls, sheet_name=sheet_name, skiprows=1)
                all_dataframes.append(df)
        except Exception as e:
            print(f"Error reading {file_path}: {e}")
            continue
    
    # Combine all dataframes
    combined_df = pd.concat(all_dataframes, ignore_index=True)
    
    # Convert date columns
    print("\nConverting dates...")
    combined_df['Tgl Lahir'] = pd.to_datetime(combined_df['Tgl Lahir'], errors='coerce')
    combined_df['Tanggal Pengukuran'] = pd.to_datetime(combined_df['Tanggal Pengukuran'], errors='coerce')
    
    # Calculate age in years
    combined_df['Age'] = (combined_df['Tanggal Pengukuran'] - combined_df['Tgl Lahir']).dt.days / 365.25
    
    # Filter for balita (0-4 years old)
    balita_df = combined_df[(combined_df['Age'] >= 0) & (combined_df['Age'] <= 4)]
    print(f"\nFiltered to {len(balita_df)} balita records")
    
    # Remove outliers: ZS TB/U < -6.00 or > 6.00
    balita_df = balita_df[(balita_df['ZS TB/U'] >= -6.00) & (balita_df['ZS TB/U'] <= 6.00)]
    print(f"After outlier removal: {len(balita_df)} records")
    
    # Keep only latest record per (Nama, Tgl Lahir, Nama Ortu) across all months
    # Sort by Tanggal Pengukuran descending, then drop duplicates keeping last (most recent)
    balita_df = balita_df.sort_values(['Nama', 'Tgl Lahir', 'Nama Ortu', 'Tanggal Pengukuran'], ascending=[True, True, True, False])
    balita_df = balita_df.drop_duplicates(subset=['Nama', 'Tgl Lahir', 'Nama Ortu'], keep='last')
    print(f"After deduplication (latest across all months): {len(balita_df)} records")
    
    # Identify stunted children (ZS TB/U < -2.00)
    balita_df['Is_Stunted'] = balita_df['ZS TB/U'] < -2.00
    
    # Group by Desa/Kel only (no monthly grouping)
    final_results = balita_df.groupby('Desa/Kel')['Is_Stunted'].sum().reset_index()
    final_results.columns = ['Desa/Kel', 'Stunted_Count']
    
    # Before saving:
    print(f"\nFinal results:")
    print(f"  Total Desa/Kel: {len(final_results)}")
    print(f"  Total stunted children: {final_results['Stunted_Count'].sum()}")
    
    # Save to Excel
    final_results.to_excel(output_file, index=False)
    print(f"Results saved to {output_file}")
    print(final_results)


if __name__ == "__main__":
    process_stunting_data()
