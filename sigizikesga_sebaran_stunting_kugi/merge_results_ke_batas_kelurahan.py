import pandas as pd
import json
import glob

def normalize_name(name):
    """
    Normalize a name for case-insensitive comparison.
    - Convert to lowercase
    - Strip leading/trailing whitespace
    - Replace multiple spaces with single space
    """
    if pd.isna(name):
        return None
    return str(name).lower().strip().replace('  ', ' ')

def merge_stunting_data_with_geojson(results_file="results.xlsx", 
                                     geojson_file="kelurahan_2025.geojson",
                                     output_file="stunted_2026.geojson"):
    """
    Merge stunting count data from results.xlsx into kelurahan_2025_small.geojson
    by matching Desa/Kel with NAMOBJ attribute.
    """
    # Read the results.xlsx file
    try:
        results_df = pd.read_excel(results_file)
        print(f"Loaded {len(results_df)} Desa/Kel from {results_file}")
        print(f"Columns: {results_df.columns.tolist()}")
    except Exception as e:
        print(f"Error reading {results_file}: {e}")
        return
    
    # Read the geojson file
    try:
        with open(geojson_file, 'r', encoding='utf-8') as f:
            geojson_data = json.load(f)
        print(f"Loaded {len(geojson_data['features'])} features from {geojson_file}")
    except Exception as e:
        print(f"Error reading {geojson_file}: {e}")
        return
    
    # Normalize both sides for matching
    results_normalized = results_df.copy()
    results_normalized['Desa_Kel_Normalized'] = results_normalized['Desa/Kel'].apply(normalize_name)
    
    # Create lookup dictionary with normalized keys
    results_dict = dict(zip(results_normalized['Desa_Kel_Normalized'], results_normalized['Stunted_Count']))
    
    # Merge data into geojson features
    for feature in geojson_data['features']:
        namobj = feature['properties'].get('NAMOBJ', '')
        namobj_normalized = normalize_name(namobj)
        
        if namobj_normalized in results_dict:
            feature['properties']['stunted_count'] = results_dict[namobj_normalized]
            print(f"  Added stunted_count to {namobj}: {results_dict[namobj_normalized]}")
        else:
            feature['properties']['stunted_count'] = None
            print(f"  No match for {namobj}, setting stunted_count to None")
    
    # Save the merged geojson
    with open(output_file, 'w', encoding='utf-8') as f:
        json.dump(geojson_data, f, indent=2, ensure_ascii=False)
    
    print(f"\nMerged data saved to {output_file}")
    print(f"Features with stunted_count: {sum(1 for f in geojson_data['features'] if f['properties'].get('stunted_count') is not None)}")
    print(f"Features without match: {sum(1 for f in geojson_data['features'] if f['properties'].get('stunted_count') is None)}")

if __name__ == "__main__":
    merge_stunting_data_with_geojson()
