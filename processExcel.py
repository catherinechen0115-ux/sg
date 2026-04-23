import json
import argparse
import sys # 用於處理命令列參數 (Arguments)
from openpyxl import load_workbook
from copy import copy
from datetime import datetime

def update_DailyReport(excel_filename, json_string, match_key, update_fields, sheet_name):
    """
    讀取 Excel 檔案，比對 JSON 資料，並將 JSON 中的新資料填入 Excel 欄位。

    Args:
        excel_filename (str): 要讀取和更新的 Excel 檔案路徑。
        json_string (str): 包含更新資料的 JSON 字串 (期望是 List[Dict])。
        match_key (str): 用於比對的欄位名稱 (例如: '產品ID')。
        update_fields (list): 要從 JSON 更新到 Excel 的欄位名稱列表 (例如: ['價格', '庫存'])。
        sheet_name (str, optional): 指定要操作的工作表名稱。如果為 None，則使用第一個工作表。
    """
    
    try:
        # --- 1. 解析 JSON 字串並轉換為字典以便快速查詢 ---
        json_data_list = json.loads(json_string)
        if not isinstance(json_data_list, list) or len(json_data_list) == 0:
            print("❌ JSON 必須為非空陣列")
            return

        # 取得第一筆 item 的 keys
        json_keys = list(json_data_list[0]["json"].keys())
        #print(json_data_list[0]["json"].keys())

        update_fields[0] = list(json_data_list[0]["json"].keys())[3]  #前一日
        update_fields[3] = list(json_data_list[0]["json"].keys())[6]  #處理日
        update_fields[4] = list(json_data_list[0]["json"].keys())[7]  #身障


        # 將 JSON 列表轉換為字典，key 是比對鍵的值 (e.g., ID)，value 是完整的資料字典
        # 這樣可以 O(1) 的時間複雜度查找資料，而不是 O(N)
        #json_lookup = {item.get(match_key): item for item["json"] in json_data_list if item.get(match_key) is not None}
        json_lookup = {
            # Key: 從巢狀字典中取得比對鍵的值
            item["json"].get(match_key): item["json"] 
            
            # 迴圈：遍歷頂層列表
            for item in json_data_list 
            
            # 條件：確保 item["json"] 存在，並且比對鍵的值不為空
            if item.get("json") and item["json"].get(match_key) is not None
        }
        
        if not json_lookup:
            print("⚠️ 警告: JSON 資料解析後沒有有效的比對鍵 (match_key)。")
            return

        # --- 2. 讀取 Excel 檔案 ---
        try:
            workbook = load_workbook(excel_filename)
        except FileNotFoundError:
            print(f"❌ 錯誤: 找不到 Excel 檔案: {excel_filename}")
            return
            
        # 選擇工作表
        if sheet_name:
            if sheet_name in workbook.sheetnames:
                worksheet = workbook[sheet_name]
            else:
                print(f"❌ 錯誤: 找不到工作表: {sheet_name}")
                return
        else:
            # 預設使用第一個工作表
            #worksheet = workbook.worksheets[0]
            print(f"❌ 錯誤: 找不到工作表: {sheet_name}")
            return

        #清除欄位內資料
        target_columns = ['F', 'I', 'J']

        for row in range(1, worksheet.max_row + 1):
            for col_letter in target_columns:
                worksheet[f"{col_letter}{row}"].value = 0

        # --- 3. 確定欄位標題與索引 ---
        #更新欄位名
        update_column1 = update_fields[0] #前一日日期標題
        update_column2 = update_fields[3] #日期標題
        update_column3 = update_fields[4] #身障
        update_index1 = 6                 #F欄
        update_index2 = 9                 #I欄
        update_index3 = 10                #J欄
        worksheet.cell(row=1, column=update_index1, value=update_column1)
        worksheet.cell(row=1, column=update_index2, value=update_column2)
        worksheet.cell(row=1, column=update_index3, value=update_column3)
        
        # 標題列
        header_row = [cell.value for cell in worksheet[1]]
        
        # 取得比對鍵的欄位索引 (例如 '產品ID' 在 B 欄，索引為 2)
        try:
            match_col_index = header_row.index(match_key) + 1 # openpyxl 索引從 1 開始
        except ValueError:
            print(f"❌ 錯誤: Excel 標題列中找不到比對鍵欄位: {match_key}")
            return
            
        # 取得要更新欄位的索引
        update_col_indices = {}
        for field in update_fields:
            try:
                # 欄位索引從 1 開始 (A=1, B=2...)
                update_col_indices[field] = header_row.index(field) + 1
            except ValueError:
                print(f"⚠️ 警告: Excel 標題列中找不到要更新的欄位: {field}，將忽略此欄位。")
                
        if not update_col_indices:
            print("❌ 錯誤: 沒有找到任何有效的更新欄位。")
            return

        # --- 4. 逐行比對和更新 ---
        
        # 從第二行開始 (i=2) 迭代所有資料行
        updated_count = 0
        for row_index in range(2, worksheet.max_row + 1):
            
            # 獲取當前行比對鍵的值 (e.g., 產品ID)
            match_value_cell = worksheet.cell(row=row_index, column=match_col_index)
            match_value = match_value_cell.value
            
            # 查找 JSON 資料
            if match_value in json_lookup:
                json_item = json_lookup[match_value]
                
                # 更新 Excel 欄位
                for field, col_index in update_col_indices.items():
                    # 從 JSON 中取得新值
                    new_value = int(json_item.get(field))
                    
                    if new_value is not None:
                        # 寫入 Excel 欄位
                        
                        worksheet.cell(row=row_index, column=col_index, value=new_value)
                        updated_count += 1

        #清除所有公式儲存格的快取值
        #def remove_cached_values(worksheet):
        #    for row in worksheet.iter_rows():
        #        for cell in row:
        #            # 檢查儲存格的資料類型是否為 'f' (Formula)
        #            if cell.data_type == 'f':
        #                cell.value = None # 刪除快取值
        #                # 由於我們設定了 value = None，openpyxl 有時會將 data_type 設為 None，
        #                # 為了保險起見，我們手動將它設回 'f'
        #                cell.data_type = 'f'
        #remove_cached_values(worksheet)

        # --- 5. 儲存檔案 ---
        workbook.save(excel_filename)
        print(f"\n✅ 檔案儲存成功: {excel_filename}")
        print(f"✨ 總共更新了 {updated_count} 個儲存格 (Cells)。")
        
    except json.JSONDecodeError as e:
        print("❌ 錯誤: JSON 字串格式不正確，無法解析。")
        print(f"發生錯誤: {e}") 
    except Exception as e:
        print(f"❌ 發生未知錯誤: {e}")

def store_MonthlyReport(excel_filename, json_string, match_key, sheet_name):

    try:
        # --- 1. 解析 JSON 字串並轉換為字典以便快速查詢 ---
        json_data_list = json.loads(json_string)
        if not isinstance(json_data_list, list) or len(json_data_list) == 0:
            print("❌ JSON 必須為非空陣列")
            return

        # 取得第一筆 item 的 keys
        json_keys = list(json_data_list[0]["json"].keys())
        #print(json_data_list[0]["json"].keys())
        storeColumn = list(json_data_list[0]["json"].keys())[6] #processDate

        # 將 JSON 列表轉換為字典，key 是比對鍵的值 (e.g., ID)，value 是完整的資料字典
        # 這樣可以 O(1) 的時間複雜度查找資料，而不是 O(N)
        #json_lookup = {item.get(match_key): item for item["json"] in json_data_list if item.get(match_key) is not None}
        json_lookup = {
            # Key: 從巢狀字典中取得比對鍵的值
            item["json"].get(match_key): item["json"] 
            
            # 迴圈：遍歷頂層列表
            for item in json_data_list 
            
            # 條件：確保 item["json"] 存在，並且比對鍵的值不為空
            if item.get("json") and item["json"].get(match_key) is not None
        }
        
        if not json_lookup:
            print("⚠️ 警告: JSON 資料解析後沒有有效的比對鍵 (match_key)。")
            return

        # --- 2. 讀取 Excel 檔案 ---
        try:
            workbook = load_workbook(excel_filename)
        except FileNotFoundError:
            print(f"❌ 錯誤: 找不到 Excel 檔案: {excel_filename}")
            return
            
        # 選擇工作表
        if sheet_name:
            if sheet_name in workbook.sheetnames:
                worksheet = workbook[sheet_name]
            else:
                print(f"❌ 錯誤: 找不到工作表: {sheet_name}")
                return
        else:
            # 預設使用第一個工作表
            #worksheet = workbook.worksheets[0]
            print(f"❌ 錯誤: 找不到工作表: {sheet_name}")
            return


        # --- 3. 取得最後一欄Index後寫入後一欄標題 ---
        last_col_idx = worksheet.max_column
        last_col_idx = last_col_idx+1
        worksheet.cell(row=1, column=last_col_idx, value=storeColumn)
        last_cell = worksheet.cell(row=1, column=last_col_idx)
        pre_cell = worksheet.cell(row=1, column=last_col_idx-1)
        
        # 複製Header樣式屬性
        if pre_cell.has_style:
            last_cell.font = copy(pre_cell.font)
            last_cell.border = copy(pre_cell.border)
            last_cell.fill = copy(pre_cell.fill)
            last_cell.number_format = pre_cell.number_format
            last_cell.protection = copy(pre_cell.protection)
            last_cell.alignment = copy(pre_cell.alignment)


        # 標題列
        header_row = [cell.value for cell in worksheet[1]]
        # 取得比對鍵的欄位索引 (例如 '產品ID' 在 B 欄，索引為 2)
        try:
            match_col_index = header_row.index(match_key) + 1 # openpyxl 索引從 1 開始
        except ValueError:
            print(f"❌ 錯誤: Excel 標題列中找不到比對鍵欄位: {match_key}")
            return
        
        # --- 4. 逐行比對和更新 ---
        
        # 從第二行開始 (i=2) 迭代所有資料行
        updated_count = 0
        for row_index in range(2, worksheet.max_row + 1):
            
            # 獲取當前行比對鍵的值 (e.g., 產品ID)
            match_value_cell = worksheet.cell(row=row_index, column=match_col_index)
            match_value = match_value_cell.value

            
            # 查找 JSON 資料
            if match_value in json_lookup:
                json_item = json_lookup[match_value]

                # 從 JSON 中取得新值
                new_value = int(json_item.get(storeColumn))
                    
                if new_value is not None:
                    # 寫入 Excel 欄位
                    
                    worksheet.cell(row=row_index, column=last_col_idx, value=new_value)
                    updated_count += 1

            new_value_cell = worksheet.cell(row=row_index, column=last_col_idx)
            pre_cell = worksheet.cell(row=row_index, column=last_col_idx-1)
            
            # 複製樣式屬性
            if pre_cell.has_style:
                new_value_cell.font = copy(pre_cell.font)
                new_value_cell.border = copy(pre_cell.border)
                new_value_cell.fill = copy(pre_cell.fill)
                new_value_cell.number_format = pre_cell.number_format
                new_value_cell.protection = copy(pre_cell.protection)
                new_value_cell.alignment = copy(pre_cell.alignment)

        # --- 5. 儲存檔案 ---
        workbook.save(excel_filename)
        print(f"\n✅ 檔案儲存成功: {excel_filename}")
        print(f"✨ 總共更新了 {updated_count} 個儲存格 (Cells)。")
        
    except json.JSONDecodeError as e:
        print("❌ 錯誤: JSON 字串格式不正確，無法解析。")
        print(f"發生錯誤: {e}") 
    except Exception as e:
        print(f"❌ 發生未知錯誤: {e}")



def main():
    # 假設欲更新 "10/8"、"IN"、"OUT"、"10/7","身障" 欄人
    DailyReport_file = "人力日報"    #更新日報
    MonthlyReport_file = "人力月報"  #備份月報
    match_key_column = "部門別"
    fields_to_update = ["", "IN", "OUT", "", ""]
    sheet_name = "北興廠各部門人力"
    DATA_JSON_PATH = "/data/data.json"
    try:
        file_date = sys.argv[2]
        obj_date = datetime.strptime(file_date, "%Y%m%d")
        year_month = obj_date.strftime("%Y%m")
        DailyReport_file = "/data/" + year_month + "/" + DailyReport_file + file_date + ".xlsx"
        MonthlyReport_file = "/data/" + year_month + "/" + MonthlyReport_file + file_date[0:6] + ".xlsx"
        sheet_name = sys.argv[1]
        json_updates = "" #讀 data.json
        #print("json string:" json_updates)

        # 呼叫函式
        # 比對鍵是 "部門別"
        try:
            with open(DATA_JSON_PATH, "r", encoding="utf-8") as f:
                json_updates = f.read()
        except Exception as e:
            print(json.dumps({"status": "error", "message": f"Failed to read data.json: {e}"}))
            sys.exit(1)

        if sheet_name:
            update_DailyReport(DailyReport_file, json_updates, match_key_column, fields_to_update, sheet_name)
            store_MonthlyReport(MonthlyReport_file, json_updates, match_key_column, sheet_name)

        else:
            # 預設使用第一個工作表
            #worksheet = workbook.worksheets[0]
            print(f"❌ 錯誤: 找不到工作表: {sheet_name}")
            return
        

    except Exception as e:
        print(f"程式執行失敗！錯誤: {e}")


if __name__ == "__main__":
    main()

