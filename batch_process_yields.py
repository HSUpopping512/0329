import pandas as pd
import re
import os
import tkinter as tk
from tkinter import filedialog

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

def process_single_file(file_path):
    filename = os.path.basename(file_path)
    print(f"\n=============================================")
    print(f"正在處理: {filename}")
    
    try:
        # 避免去處理已經開啟的暫存檔案 (通常以 ~$ 開頭)
        if filename.startswith('~$'):
            print("  [提示] 略過 Excel 系統站存檔。")
            return

        xls = pd.ExcelFile(file_path)
        # 測試目標檔案是否帶有我們需要處理的 'sheet1'
        if 'sheet1' not in xls.sheet_names:
            print(f"  [跳過] 該檔案中找不到 'sheet1' 分頁，不執行轉換。")
            return
            
        df_sheet1 = pd.read_excel(xls, sheet_name='sheet1')
    except Exception as e:
        print(f"  [錯誤] 讀取檔案 {filename} 失敗: {e}")
        return

    # ==========================================
    # 步驟 1: 轉換為 'change' 分頁需要的資料格式
    # ==========================================
    target_columns = ['Product Family', 'PassQty', 'First Pass Qty', 'TestQty', 'LotType', 'CheckOutTime']
    available_cols = [col for col in target_columns if col in df_sheet1.columns]
    
    if not available_cols:
        print("  [跳過] 該檔案缺少所需的關鍵統計欄位。")
        return
        
    df_change = df_sheet1[available_cols].copy()

    # 自動擷取前贅詞當 Series
    if 'Product Family' in df_change.columns:
        df_change['Series'] = df_change['Product Family'].apply(extract_series)
    else:
        df_change['Series'] = ""

    # 排序讓 Series 在第一欄
    final_cols = ['Series'] + available_cols
    df_change = df_change[final_cols]
    
    # 確保數值欄位轉成數字格式
    for col in ['First Pass Qty', 'PassQty', 'TestQty']:
        if col in df_change.columns:
            df_change[col] = pd.to_numeric(df_change[col], errors='coerce').fillna(0)

    # ==========================================
    # 步驟 2: 計算兩個樞紐分析的資料表
    # ==========================================
    try:
        pivot_series = create_pivot_with_subtotals(df_change, 'Series')
        pivot_family = create_pivot_with_subtotals(df_change, 'Product Family')
    except Exception as e:
        print(f"  [錯誤] 計算樞紐報表與良率時發生錯誤: {e}")
        return

    # ==========================================
    # 步驟 3: 一次性寫回全部的 Excel 分頁中
    # ==========================================
    try:
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_change.to_excel(writer, sheet_name='change', index=False)
            pivot_series.to_excel(writer, sheet_name='by Series')
            pivot_family.to_excel(writer, sheet_name='by Family')
            
        print("  🎉 處理完成！三個分頁已成功更新。")
    except PermissionError:
        print("  [警告] 檔案可能正在被開啟中，寫入權限遭受阻擋！請先將其關閉再重新執行。")
    except Exception as e:
        print(f"  [錯誤] 寫回 Excel 時發生錯誤: {e}")

def main():
    # 建立一個隱藏的 Tkinter 父視窗，用來呼叫資料夾選擇對話框
    root = tk.Tk()
    root.withdraw()
    
    print("請在彈出的視窗中，選擇包含報表 Excel 檔案的「資料夾」...")
    
    # 呼叫出選擇資料夾的系統視窗 (彈出在最上層)
    root.attributes('-topmost', True)
    folder_path = filedialog.askdirectory(title="請選擇要進行批量處理的資料夾")
    
    if not folder_path:
        print("您取消了選擇資料夾。程式已結束。")
        return
        
    print(f"您選擇了資料夾: {folder_path}")
    
    # 取得資料夾內所有的 .xlsx 檔案
    excel_files = [os.path.join(folder_path, f) for f in os.listdir(folder_path) if f.endswith('.xlsx')]
    
    if not excel_files:
        print("該資料夾下找不到任何 .xlsx 副檔名的檔案！")
        return
        
    print(f"找到 {len(excel_files)} 個 Excel 檔案準備進行分析與修改...")
    
    for file in excel_files:
        process_single_file(file)
        
    print("\n=============================================")
    print("🎯 所有檔案批量處理完畢！")

if __name__ == "__main__":
    main()
