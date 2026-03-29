import pandas as pd
import matplotlib.pyplot as plt
import matplotlib

# 若系統顯示中文有亂碼，可嘗試設定字體
matplotlib.rcParams['font.sans-serif'] = ['Microsoft JhengHei']  # 設定微軟正黑體
matplotlib.rcParams['axes.unicode_minus'] = False # 解決負號顯示問題

FILE_PATH = 'test.xlsx'

def generate_report(file_path):
    print(f"讀取資料中: {file_path} ...")
    try:
        df = pd.read_excel(file_path)
    except Exception as e:
        print(f"讀取檔案失敗，請確認檔案存在且未被鎖定: {e}")
        return

    # 確認必要的統計欄位皆存在
    required_cols = ['Total_Units', 'First_Pass_Units', 'Final_Pass_Units', 'Final_Fail_Units']
    missing_cols = [col for col in required_cols if col not in df.columns]
    if missing_cols:
        print(f"錯誤: 找不到以下指定的欄位: {missing_cols}")
        print(f"目前 Excel 檔案中的欄位有: {df.columns.tolist()}")
        return

    print("計算統計數據中...")
    
    # 針對這些欄位進行加總
    total_tests = df['Total_Units'].sum()
    first_pass_count = df['First_Pass_Units'].sum()
    final_pass_count = df['Final_Pass_Units'].sum()
    final_fail_count = df['Final_Fail_Units'].sum()

    # 建立統計結果表格 (Dataframe)
    summary_data = {
        '指標項目 (Metrics)': ['總測試數量 (Total Units)', 'First Pass (首次通過)', 'Final Pass (最終通過)', 'Final Fail (最終失敗)'],
        '加總數量 (Total Count)': [total_tests, first_pass_count, final_pass_count, final_fail_count],
        '佔比 (Ratio)': [
            '-',
            f"{(first_pass_count/total_tests)*100:.1f}%" if total_tests else "0%",
            f"{(final_pass_count/total_tests)*100:.1f}%" if total_tests else "0%",
            f"{(final_fail_count/total_tests)*100:.1f}%" if total_tests else "0%"
        ]
    }
    summary_df = pd.DataFrame(summary_data)
    
    # 終端機顯示文字表格
    print("\n========================= 測試統計總表 =========================")
    print(summary_df.to_markdown(index=False))
    print("================================================================\n")
    
    # ==========================================
    # 繪製圖表與表格
    # ==========================================
    fig, ax = plt.subplots(figsize=(10, 7))
    
    categories = ['First Pass', 'Final Pass', 'Final Fail']
    counts = [first_pass_count, final_pass_count, final_fail_count]
    
    # 設定柱狀圖的顏色
    bars = ax.bar(categories, counts, color=['#4CAF50', '#8BC34A', '#F44336'], width=0.5)
    
    # 在柱子上加上數值標籤
    for bar in bars:
        yval = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, yval + (max(counts if counts else [1])*0.01), 
                int(yval), ha='center', va='bottom', fontsize=12, fontweight='bold')

    # 設定標題與軸標籤
    ax.set_title('測試數據總結圖表 (Test Result Analysis)', fontsize=18, fontweight='bold', pad=20)
    ax.set_ylabel('數量總和 (Total Count)', fontsize=12)
    
    # 隱藏右側與上方的邊框線
    ax.spines['right'].set_visible(False)
    ax.spines['top'].set_visible(False)
    
    # 在圖片下方加上表格
    table = plt.table(cellText=summary_df.values, 
                      colLabels=summary_df.columns, 
                      loc='bottom', 
                      cellLoc='center',
                      bbox=[0.1, -0.45, 0.8, 0.3]) # [x, y, width, height]
    
    table.auto_set_font_size(False)
    table.set_fontsize(11)
    table.scale(1, 1.5)
    
    # 調整圖表版面以容納表格
    plt.subplots_adjust(bottom=0.35)
    
    # 儲存與顯示結果
    save_filename = '測試統計圖表.png'
    plt.savefig(save_filename, bbox_inches='tight', dpi=300)
    print(f"已生成圖表並儲存為: {save_filename}")
    
    plt.show()

if __name__ == '__main__':
    generate_report(FILE_PATH)
