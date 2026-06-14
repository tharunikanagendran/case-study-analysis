import pandas as pd
import numpy as np
import hashlib

def get_stable_price(sku):
    # Use MD5 hash of SKU to generate a stable, realistic price between $5 and $500
    h = hashlib.md5(str(sku).encode('utf-8')).hexdigest()
    val = int(h[:4], 16)  # convert first 4 hex characters to integer
    price = 5.0 + (val % 495) + (val % 100) / 100.0
    return round(price, 2)

def main():
    print("Loading dimension tables...")
    
    # 1. Load Calendar Date Keys
    calendar_path = "d:/Case Study 1_Supporting Files/Calendar Tbl.xlsx"
    df_cal = pd.read_excel(calendar_path)
    valid_dates = df_cal['CLNDR_DT_KEY'].dropna().unique().tolist()
    print(f"Loaded {len(valid_dates)} valid date keys.")
    
    # 2. Load Entity Codes
    entity_path = "d:/Case Study 1_Supporting Files/Entity Mapping.xlsx"
    df_ent = pd.read_excel(entity_path)
    valid_entities = df_ent['Entity Code'].dropna().unique().tolist()
    print(f"Loaded {len(valid_entities)} valid entity codes.")
    
    # 3. Load SKUs (large file, read only SKU column to save memory)
    product_path = "d:/Case Study 1_Supporting Files/Product Hierarchy.xlsb"
    df_prod = pd.read_excel(product_path, usecols=['SKU'], engine='pyxlsb')
    valid_skus = df_prod['SKU'].dropna().unique().tolist()
    print(f"Loaded {len(valid_skus)} valid SKUs.")
    
    print("\nGenerating 100,000 synthetic transactions...")
    np.random.seed(42)  # for reproducibility
    
    num_rows = 100000
    
    # Randomly sample keys with replacement
    sampled_dates = np.random.choice(valid_dates, size=num_rows)
    sampled_entities = np.random.choice(valid_entities, size=num_rows)
    sampled_skus = np.random.choice(valid_skus, size=num_rows)
    sampled_units = np.random.randint(1, 50, size=num_rows)  # 1 to 49 units
    
    # Create DataFrame
    df_tx = pd.DataFrame({
        'CLNDR_DT_KEY': sampled_dates,
        'Entity Code': sampled_entities,
        'SKU': sampled_skus,
        'Units': sampled_units
    })
    
    # Assign stable prices based on SKU hash
    print("Assigning prices based on SKU...")
    unique_skus_in_tx = df_tx['SKU'].unique()
    price_map = {sku: get_stable_price(sku) for sku in unique_skus_in_tx}
    df_tx['Unit Price'] = df_tx['SKU'].map(price_map)
    df_tx['Revenue'] = round(df_tx['Units'] * df_tx['Unit Price'], 2)
    
    # Inject intentional inconsistencies for verification
    print("Injecting intentional data quality issues...")
    
    # 1. 50 rows with an invalid SKU
    invalid_sku_indices = np.random.choice(df_tx.index, size=50, replace=False)
    df_tx.loc[invalid_sku_indices, 'SKU'] = 'SKU_MISMATCH_999'
    
    # 2. 50 rows with an invalid Entity Code
    invalid_entity_indices = np.random.choice(df_tx.index, size=50, replace=False)
    df_tx.loc[invalid_entity_indices, 'Entity Code'] = 'ENT_MISMATCH_ZZZ'
    
    # 3. 50 rows with an invalid Date Key (outside 2024)
    invalid_date_indices = np.random.choice(df_tx.index, size=50, replace=False)
    df_tx.loc[invalid_date_indices, 'CLNDR_DT_KEY'] = 20250101
    
    # Recalculate price/revenue for invalid items (mismatched SKU gets $0 price)
    for idx in invalid_sku_indices:
        df_tx.loc[idx, 'Unit Price'] = 99.99  # assign a default price
        df_tx.loc[idx, 'Revenue'] = round(df_tx.loc[idx, 'Units'] * 99.99, 2)
        
    # Save output
    output_path = "d:/Case Study 1_Supporting Files/synthetic_transactions.csv"
    print(f"\nSaving synthetic transactions to {output_path}...")
    df_tx.to_csv(output_path, index=False)
    print("Generation complete!")

if __name__ == '__main__':
    main()
