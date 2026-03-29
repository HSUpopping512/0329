import pandas as pd

file_path = r'c:\Users\88691\Desktop\0301\Fianl_Yield.xlsx'

def format_pct(val):
    try:
        if pd.isna(val): return "0.00%"
        return f"{val*100:.2f}%"
    except:
        return "0.00%"

def create_pivot_with_subtotals(df, sub_index_name):
    """
    這是一個能自動幫忙產生「工程批」和「量產批」小計 (Subtotals) 以及總計的函數
    """
    # 1. 產生原始詳細樞紐分析
    pivot = pd.pivot_table(df, 
                           index=['LotType', sub_index_name], 
                           values=['First Pass Qty', 'PassQty', 'TestQty'], 
                           aggfunc='sum')
    
    # 2. 獨立產生群組小計 (各 LotType 的總和)
    subtotals = pd.pivot_table(df, 
                               index=['LotType'], 
                               values=['First Pass Qty', 'PassQty', 'TestQty'], 
                               aggfunc='sum')
    # 把這個小計的第二層 Index 取名為 'ZZZ_總計' (讓它在排序時永遠墊在該群組的最後一行)
    subtotals[sub_index_name] = 'ZZZ_總計'
    subtotals = subtotals.set_index(sub_index_name, append=True)
    
    # 3. 獨立產生所有資料的大總計 (Grand Total)
    grand_total = pd.DataFrame(df[['First Pass Qty', 'PassQty', 'TestQty']].sum()).T
    grand_total['LotType'] = 'ZZZZ_所有批次大總計'
    grand_total[sub_index_name] = ''
    grand_total = grand_total.set_index(['LotType', sub_index_name])
    
    # 4. 把詳細資料、群組小計、大總計合併在一起，並依照名稱排序
    combined = pd.concat([pivot, subtotals, grand_total])
    combined = combined.sort_index(level=[0, 1])
    
    # 5. 美化文字：把剛剛的 'ZZZ_總計' 等用來排序的字眼，換成好看的中文字
    combined = combined.reset_index()
    combined[sub_index_name] = combined[sub_index_name].replace('ZZZ_總計', '📌 該批次加總')
    combined['LotType'] = combined['LotType'].replace('ZZZZ_所有批次大總計', '📌 大總計 (Grand Total)')
    combined = combined.set_index(['LotType', sub_index_name])
    
    # 6. 配置最終的欄位順序與名稱
    combined = combined[['First Pass Qty', 'PassQty', 'TestQty']]
    combined.columns = ['加總 - First Pass Qty', '加總 - PassQty', '加總 - TestQty']

    # 7. 現在才開始做運算！確保不管是小計還是大總計的 Yield，都是拿計算後的數值相除，而不是把百分比相加
    first_yield_val = combined['加總 - First Pass Qty'] / combined['加總 - TestQty']
    final_yield_val = combined['加總 - PassQty'] / combined['加總 - TestQty']
    yield_gap_val = final_yield_val - first_yield_val

    # 轉為百分比字串格式
    combined['First Yield'] = first_yield_val.apply(format_pct)
    combined['Final Yield'] = final_yield_val.apply(format_pct)
    combined['Yield Gap'] = yield_gap_val.apply(format_pct)
    
    return combined.fillna(0)

def main():
    print("正在讀取 change 分頁最新的資料...")
    try:
        df = pd.read_excel(file_path, sheet_name='change')
    except Exception as e:
        print(f"檔案讀取失敗: {e}")
        return

    # 確保數值欄位是數字
    for col in ['First Pass Qty', 'PassQty', 'TestQty']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    # 丟進函數，自動生成帶有各別小計的 by Series 與 by Family 表格
    print("正在計算 by Series...")
    pivot_series = create_pivot_with_subtotals(df, 'Series')

    print("正在計算 by Family...")
    pivot_family = create_pivot_with_subtotals(df, 'Product Family')
    
    # 準備寫入原本的 Excel
    print("準備將統計與加總結果寫入 Excel 的 'by Series' 跟 'by Family' 分頁...")
    try:
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            pivot_series.to_excel(writer, sheet_name='by Series')
            pivot_family.to_excel(writer, sheet_name='by Family')
        print("🎉 成功！您指定的百分比格式以及「群組小計加總」功能已全部更新完成！")
    except PermissionError:
        print("\n[錯誤] 無法寫入檔案。請先確認已「關閉」Fianl_Yield.xlsx，然後再試一次。")
    except Exception as e:
        print(f"寫入失敗: {e}")

if __name__ == "__main__":
    main()
