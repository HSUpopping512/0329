import pandas as pd
import re

file_path = r'c:\Users\88691\Desktop\0301\Fianl_Yield.xlsx'

def extract_series(family):
    """
    從 Product Family 自動萃取出 Series (提取字首的英文字母)
    例如 'PS8581' 會變成 'PS', 'TT7000' 會變成 'TT'
    """
    if pd.isna(family):
        return ""
    match = re.match(r'^([A-Za-z]+)', str(family))
    if match:
        return match.group(1).upper()
    return str(family)[:2].upper()

def main():
    print(f"讀取 {file_path} 中的 'sheet1'...")
    try:
        df_sheet1 = pd.read_excel(file_path, sheet_name='sheet1')
    except Exception as e:
        print(f"讀取檔案發生錯誤: {e}")
        return

    # 1. 準備目標欄位
    target_columns = ['Product Family', 'PassQty', 'First Pass Qty', 'TestQty', 'LotType', 'CheckOutTime']
    available_cols = [col for col in target_columns if col in df_sheet1.columns]
    
    # 擷取對應的欄位資料
    df_change = df_sheet1[available_cols].copy()

    # 2. 自動產生 'Series' 欄位
    if 'Product Family' in df_change.columns:
        df_change['Series'] = df_change['Product Family'].apply(extract_series)
    else:
        df_change['Series'] = ""

    # 3. 欄位重新排序 (與 change 的格式一致: Series 放在最前面)
    final_cols = ['Series'] + available_cols
    df_change = df_change[final_cols]

    # 4. 把更新後的結果寫回原本 Excel 中的 'change' 分頁
    print(f"轉換完成！準備覆寫 Excel 內的 'change' 分頁資料...")
    try:
        # 使用 append 模式，並設定如果 sheet 存在就 replace
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_change.to_excel(writer, sheet_name='change', index=False)
        print("🎉 成功！已自動將 sheet1 的資料轉換並覆寫進 'change' 分頁中。")
    except PermissionError:
        print("\n[錯誤] 無法寫入檔案。請確認您是否正在使用 Excel 打開 Fianl_Yield.xlsx？\n請先將其「關閉」，然後再重新執行本程式一次。")
    except Exception as e:
        print(f"寫入檔案時發生錯誤: {e}")

if __name__ == "__main__":
    main()
