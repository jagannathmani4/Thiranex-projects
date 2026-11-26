import pandas as pd
import matplotlib.pyplot as plt

def run_automation(input_file):
    print("Starting Data Cleaning & Reporting Automation...")
    
    # 1. LOAD DATA
    df = pd.read_csv(input_file)
    initial_rows = len(df)
    
    # 2. DATA CLEANING
    # Remove exact duplicate rows
    df = df.drop_duplicates()
    duplicates_removed = initial_rows - len(df)
    
    # Standardize text formatting (strip whitespace & fix capitalization)
    df['Customer_Name'] = df['Customer_Name'].fillna('Unknown Customer').str.strip().str.title()
    df['Region'] = df['Region'].str.strip().str.title()
    df['Product'] = df['Product'].str.strip().str.title()
    
    # Standardize mixed date formats
    df['Date'] = pd.to_datetime(df['Date'], format='mixed').dt.strftime('%Y-%m-%d')
    
    # Handle missing numeric values
    # Fill missing Quantity with median (1.0)
    df['Quantity'] = df['Quantity'].fillna(df['Quantity'].median())
    
    # Fill missing Unit_Price using the average price of that specific product
    df['Unit_Price'] = df['Unit_Price'].fillna(
        df.groupby('Product')['Unit_Price'].transform('mean')
    )
    
    # Feature Engineering: Calculate Total Revenue per order
    df['Total_Revenue'] = df['Quantity'] * df['Unit_Price']
    
    # 3. GENERATE AUTOMATED REPORTS
    # Save cleaned dataset
    df.to_csv('cleaned_sales_data.csv', index=False)
    
    # Create summary tables
    region_summary = df.groupby('Region', as_index=False)['Total_Revenue'].sum().sort_values(by='Total_Revenue', ascending=False)
    product_summary = df.groupby('Product', as_index=False).agg(
        Total_Units=('Quantity', 'sum'),
        Total_Revenue=('Total_Revenue', 'sum')
    ).sort_values(by='Total_Revenue', ascending=False)
    
    # Export multi-sheet Excel report
    with pd.ExcelWriter('Automated_Sales_Report.xlsx', engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Cleaned_Data', index=False)
        region_summary.to_excel(writer, sheet_name='Revenue_by_Region', index=False)
        product_summary.to_excel(writer, sheet_name='Product_Performance', index=False)
        
    # 4. GENERATE VISUAL SUMMARY
    fig, axes = plt.subplots(1, 2, figsize=(12, 5))
    
    # Chart 1: Revenue by Region
    axes[0].bar(region_summary['Region'], region_summary['Total_Revenue'], color='#4C72B0')
    axes[0].set_title('Total Revenue by Region', fontsize=12, fontweight='bold')
    axes[0].set_xlabel('Region')
    axes[0].set_ylabel('Revenue ($)')
    axes[0].grid(axis='y', linestyle='--', alpha=0.7)
    
    # Chart 2: Revenue by Product
    axes[1].bar(product_summary['Product'], product_summary['Total_Revenue'], color='#55A868')
    axes[1].set_title('Total Revenue by Product', fontsize=12, fontweight='bold')
    axes[1].set_xlabel('Product')
    axes[1].set_ylabel('Revenue ($)')
    axes[1].grid(axis='y', linestyle='--', alpha=0.7)
    
    plt.tight_layout()
    plt.savefig('Sales_Visual_Summary.png', dpi=300)
    plt.close()
    
    # Print console summary
    print(f"Done! Removed {duplicates_removed} duplicate(s).")
    print("Generated files:")
    print(" - cleaned_sales_data.csv")
    print(" - Automated_Sales_Report.xlsx (3 tabs)")
    print(" - Sales_Visual_Summary.png")

if __name__ == "__main__":
    run_automation('raw_sales_data.csv')
