import pandas as pd
file = 'c:/Users/88691/Desktop/0301/Fianl_Yield.xlsx'
xl = pd.ExcelFile(file)
df1 = xl.parse('by Series', header=None)
df2 = xl.parse('by Family', header=None)

with open('pivots.txt', 'w', encoding='utf-8') as f:
    f.write('by Series:\n')
    f.write(df1.head(15).to_string())
    f.write('\n\nby Family:\n')
    f.write(df2.head(15).to_string())
