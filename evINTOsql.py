import sqlite3
import pandas as pd
import numpy as np

def ev():
    # Load the Excel file into a DataFrame
    df = pd.read_excel('Evid.xlsx')
    
    # Replace all NaN values with empty strings
    df = df.replace(np.nan, '')
    
    # Convert the 13th and 14th columns (index 12 and 13) to 'DD.MM.YYYY' format
    df[df.columns[12]] = pd.to_datetime(df[df.columns[12]], format='%d.%m.%Y', errors='coerce').dt.strftime('%d.%m.%Y')
    df[df.columns[13]] = pd.to_datetime(df[df.columns[13]], format='%d.%m.%Y', errors='coerce').dt.strftime('%d.%m.%Y')
    
    # Connect to the SQLite3 database (creates it if it doesn't exist)
    conn = sqlite3.connect('Evidencija.db')
    cursor = conn.cursor()
    
    # Define column types: INT for the first column, TEXT for the dates in DD.MM.YYYY format
    table_name = 'Evidencija2025'
    df_columns = df.columns
    
    column_types = []
    for i, col in enumerate(df_columns):
        if i == 0 or i == 18:
            column_types.append(f'"{col}" INTEGER')
        elif i == 12 or i == 13:  # 13th and 14th columns (index 12 and 13)
            column_types.append(f'"{col}" TEXT')  # Store dates as TEXT in DD.MM.YYYY format
        else:
            column_types.append(f'"{col}" TEXT')
    
    columns_with_types = ', '.join(column_types)
    
    # Create the table with specified types
    cursor.execute(f'DROP TABLE IF EXISTS {table_name}')
    cursor.execute(f'CREATE TABLE {table_name} ({columns_with_types})')
    
    # Insert the DataFrame data into the SQLite table
    for row in df.itertuples(index=False, name=None):
        placeholders = ', '.join('?' * len(df_columns))
        cursor.execute(f'INSERT INTO {table_name} VALUES ({placeholders})', row)
    
    # Commit changes and close the connection
    conn.commit()
    conn.close()

# Example usage
ev()