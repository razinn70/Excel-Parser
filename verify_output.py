import pandas as pd

# Verify the executive template output
df = pd.read_excel('Annexure_H_Executive_Engine_Population.xlsx', sheet_name='Engine Population Data')

print('EXECUTIVE TEMPLATE VERIFICATION')
print('=' * 50)
print(f'Total Records: {len(df)}')
print(f'Columns: {len(df.columns)}')

print('\nTemplate Column Structure:')
for i, col in enumerate(df.columns, 1):
    print(f'{i:2d}. {col}')

print('\nSample Data Preview:')
print(df[['S. N.', 'ESN', 'Customer', 'Application', 'Rating']].head())

print('\nData Quality Summary:')
print(f"Records with Customer data: {(df['Customer'] != '[TO BE CONFIRMED]').sum()}")
print(f"Records with ESN data: {(df['ESN'] != '[TO BE CONFIRMED]').sum()}")
print(f"Records with Rating data: {(df['Rating'] != '[TO BE CONFIRMED]').sum()}")
