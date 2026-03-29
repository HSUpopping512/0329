import pandas as pd
import re

file_path = r'c:\Users\88691\Desktop\0301\Fianl_Yield.xlsx'

def extract_series(family):
    """
    從 Product Family 自動萃取出 Series (提取字首的英文字母)
    """
    if pd.isna(family):
        return ""
    match = re.match(r'^([A-Za-z]+)', str(family))
    if match:
        return match.group(1).upper()
    return str(family)[:2].upper()

def format_pct(val):
    try:
        if pd.isna(val): return "0.00%"
        return f"{val*100:.2f}%"
    except:
        return "0.00%"

def create_pivot_with_subtotals(df, sub_index_name):
    """
    產生「工程批」和「量產批」小計與總計大表的函數
    """
    pivot = pd.pivot_table(df, 
                           index=['LotType', sub_index_name], 
                           values=['First Pass Qty', 'PassQty', 'TestQty'], 
                           aggfunc='sum')
    
    subtotals = pd.pivot_table(df, 
                               index=['LotType'], 
                               values=['First Pass Qty', 'PassQty', 'TestQty'], 
                               aggfunc='sum')
    subtotals[sub_index_name] = 'ZZZ_總計'
    subtotals = subtotals.set_index(sub_index_name, append=True)
    
    grand_total = pd.DataFrame(df[['First Pass Qty', 'PassQty', 'TestQty']].sum()).T
    grand_total['LotType'] = 'ZZZZ_所有批次大總計'
    grand_total[sub_index_name] = ''
    grand_total = grand_total.set_index(['LotType', sub_index_name])
    
    combined = pd.concat([pivot, subtotals, grand_total])
    combined = combined.sort_index(level=[0, 1])
    
    combined = combined.reset_index()
    combined[sub_index_name] = combined[sub_index_name].replace('ZZZ_總計', '📌 該批次加總')
    combined['LotType'] = combined['LotType'].replace('ZZZZ_所有批次大總計', '📌 大總計 (Grand Total)')
    combined = combined.set_index(['LotType', sub_index_name])
    
    combined = combined[['First Pass Qty', 'PassQty', 'TestQty']]
    combined.columns = ['加總 - First Pass Qty', '加總 - PassQty', '加總 - TestQty']

    first_yield_val = combined['加總 - First Pass Qty'] / combined['加總 - TestQty']
    final_yield_val = combined['加總 - PassQty'] / combined['加總 - TestQty']
    yield_gap_val = final_yield_val - first_yield_val

    combined['First Yield'] = first_yield_val.apply(format_pct)
    combined['Final Yield'] = final_yield_val.apply(format_pct)
    combined['Yield Gap'] = yield_gap_val.apply(format_pct)
    
    return combined.fillna(0)

def main():
    print(f"步驟 1/4: 從 {file_path} 讀取原始的 'sheet1' 資料...")
    try:
        df_sheet1 = pd.read_excel(file_path, sheet_name='sheet1')
    except Exception as e:
        print(f"讀取檔案發生錯誤: {e}")
        return

    # ==========================================
    # 步驟 1: 轉換為 'change' 分頁需要的資料格式
    # ==========================================
    print("步驟 2/4: 整理與萃取，準備生成 'change' 分頁內容...")
    target_columns = ['Product Family', 'PassQty', 'First Pass Qty', 'TestQty', 'LotType', 'CheckOutTime']
    available_cols = [col for col in target_columns if col in df_sheet1.columns]
    
    df_change = df_sheet1[available_cols].copy()

    # 自動擷取前贅詞當 Series
    if 'Product Family' in df_change.columns:
        df_change['Series'] = df_change['Product Family'].apply(extract_series)
    else:
        df_change['Series'] = ""

    # 排序讓 Series 在第一欄
    final_cols = ['Series'] + available_cols
    df_change = df_change[final_cols]
    
    # 確保接下來要計算的數值欄位轉成數字格式
    for col in ['First Pass Qty', 'PassQty', 'TestQty']:
        if col in df_change.columns:
            df_change[col] = pd.to_numeric(df_change[col], errors='coerce').fillna(0)

    # ==========================================
    # 步驟 2: 計算兩個樞紐分析的資料表
    # ==========================================
    print("步驟 3/4: 分析計算 'by Series' 與 'by Family' 的群組加總與良率...")
    pivot_series = create_pivot_with_subtotals(df_change, 'Series')
    pivot_family = create_pivot_with_subtotals(df_change, 'Product Family')

    # ==========================================
    # 步驟 3: 一次性寫回全部的 Excel 分頁中
    # ==========================================
    print("步驟 4/4: 準備發佈並覆寫這三個分頁回 Excel 當中...")
    try:
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            # 依序覆寫三個分頁
            df_change.to_excel(writer, sheet_name='change', index=False)
            pivot_series.to_excel(writer, sheet_name='by Series')
            pivot_family.to_excel(writer, sheet_name='by Family')
            
        print("\n🎉 大功告成！已經一鍵同步完成 `change`、`by Series` 與 `by Family` 三個分頁的轉換囉！")
    except PermissionError:
        print("\n[錯誤] 寫入遭遇被您的電腦阻擋。請先確認「關閉」在任何軟體 (含 Excel、VS Code) 開啟中的 Fianl_Yield.xlsx，然後再試一次。")
    except Exception as e:
        print(f"\n[錯誤] 寫入失敗: {e}")

if __name__ == "__main__":
    main()
