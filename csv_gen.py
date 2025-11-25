import pandas as pd
import random

def generate_sample_csv(filename="sales_data.csv", rows=100):
    regions = ['North', 'South', 'East', 'West']
    products = ['Laptop', 'Mouse', 'Keyboard', 'Monitor', 'Printer']
    
    data = []
    
    for i in range(rows):
        data.append({
            'Transaction ID': i + 1000,
            'Date': pd.Timestamp('2023-01-01') + pd.Timedelta(days=random.randint(0, 365)),
            'Region': random.choice(regions),
            'Product': random.choice(products),
            'Quantity': random.randint(1, 20),
            'Unit Price': random.randint(20, 1500),
            'Discount': round(random.uniform(0, 0.3), 2)
        })
    
    df = pd.DataFrame(data)
    
    # Calculated columns
    df['Total Sales'] = df['Quantity'] * df['Unit Price']
    df['Net Sales'] = df['Total Sales'] * (1 - df['Discount'])
    
    df.to_csv(filename, index=False)
    print(f"Sample data created: {filename}")

if __name__ == "__main__":
    generate_sample_csv()