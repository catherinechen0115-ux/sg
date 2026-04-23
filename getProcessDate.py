import json
import argparse
import shutil
import sys # 用於處理命令列參數 (Arguments)
from openpyxl import load_workbook
from datetime import datetime, timedelta
from pathlib import Path


def keep_specific_columns(targetFile):
    workbook = load_workbook(targetFile)

    for worksheet in workbook.worksheets:
    #for i in range(5):
        #worksheet = workbook.worksheets[i]
    
        # 1. 取得目前的總欄數
        max_col = worksheet.max_column
        
        # 2. 定義我們要保留的欄位索引 (1-based)
        # A=1, B=2, C=3, 最後一欄=max_col
        keep_indices = {1, 2, 3, max_col}
        
        #print(f"原始總欄數: {max_col}, 將保留索引為 {keep_indices} 的欄位")

        # 3. 從最後一欄開始往回遍歷到第一欄
        for col_idx in range(max_col, 0, -1):
            if col_idx not in keep_indices:
                worksheet.delete_cols(col_idx)
            
    workbook.save(targetFile)


# 讀取月報檔案中最後欄位處理日期
def main():
    excel_file = "人力月報"
    file_exists = True
    filePath = ""
    filePath = "/data/"

    try:
        process_YMD = sys.argv[1]      #YYYYMMDD
        process_YM  = sys.argv[1][0:6] #YYYYMM
        process_M  =  sys.argv[1][4:6] #YYYYMM

        try:
            # 目標檔案/data/YYYYMM/人力月報YYYMM.xlsx
            excel_file = filePath + process_YM + "/" +excel_file + process_YM + ".xlsx"

            # 跨月/年(目錄)檢查
            file_path = Path(excel_file)

            # 上個月的年份與月份
            date_obj = datetime.strptime(process_YM, "%Y%m")
            # 減去一個月
            last_month_str = date_obj - timedelta(days=30)
            last_month_str = last_month_str.strftime("%Y%m")
            if not file_path.exists():
                file_exists = False

                src_file = filePath + last_month_str + "/人力月報" + last_month_str + ".xlsx"
                target_file = filePath + process_YM + "/人力月報" + process_YM + ".xlsx"
                # 複製月報檔
                shutil.copy(src_file, target_file)
                # 月報中刪除除最後一日外的日期欄
                keep_specific_columns(target_file)

            workbook = load_workbook(excel_file)
            worksheet = workbook.worksheets[0]

            last_col_idx = worksheet.max_column
            date_value = worksheet.cell(row=1, column=last_col_idx).value #月報中最後處理日期

            if date_value[0:2] == process_M:
                returnDate = process_YM + date_value[3:5]
            else:
                returnDate = last_month_str + date_value[3:5]

            file_path = Path(filePath + process_YM + "/人力日報" + returnDate + ".xlsx")
            if not file_path.exists():
                # 複製上一處理日日報檔
                src_file = filePath + last_month_str + "/人力日報" + returnDate + ".xlsx"
                target_file = filePath + process_YM + "/人力日報" + returnDate + ".xlsx"
                shutil.copy(src_file, target_file)

            print(returnDate)

            return returnDate
        except FileNotFoundError:
            print(f"❌ 錯誤: 找不到 Excel 檔案: {excel_file}")
            return
        
    except Exception as e:
        print(f"程式執行失敗！錯誤: {e}")


if __name__ == "__main__":
    date = main()
    
