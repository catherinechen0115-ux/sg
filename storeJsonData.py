import sys
import json
import os

# 定義檔案路徑，確保 n8n 容器有權限寫入此路徑
OUTPUT_FILE_PATH = "/data/data.json" 

# 1. 檢查是否接收到 JSON 參數
if len(sys.argv) < 2:
    error_output = {"status": "error", "message": "Missing JSON string argument."}
    print(json.dumps(error_output))
    sys.exit(1)

json_string = sys.argv[1]

try:
    # 2. 將 JSON 字串反序列化為 Python 物件
    data_to_write = json.loads(json_string)
    
    # 3. 序列化並寫入檔案
    # 使用 'w' 模式開啟檔案 (覆蓋寫入)
    # indent=4 使 JSON 格式化，易於閱讀
    with open(OUTPUT_FILE_PATH, 'w', encoding='utf-8') as f:
        json.dump(data_to_write, f, indent=4, ensure_ascii=False)
        
    # 4. 輸出成功的 JSON 回應給 n8n
    success_output = {
        "status": "success",
        "action": "write_file",
        "path": OUTPUT_FILE_PATH,
        "size_bytes": os.path.getsize(OUTPUT_FILE_PATH)
    }
    print(json.dumps(success_output))
    
except json.JSONDecodeError as e:
    error_output = {"status": "error", "message": f"JSON Decode Failed: {e}", "input_snippet": json_string[:50] + "..."}
    print(json.dumps(error_output))
    sys.exit(1)
except Exception as e:
    error_output = {"status": "error", "message": f"File write failed: {e}"}
    print(json.dumps(error_output))
    sys.exit(1)