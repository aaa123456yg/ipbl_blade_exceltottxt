import os
import json
import traceback
from openpyxl import load_workbook
CONFIG_PATH = "path.json"

def create_output_folder(base_name):
    desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
    base_output_folder = os.path.join(desktop_path, base_name)
    output_folder = base_output_folder
    counter = 1
    while os.path.exists(output_folder):
        output_folder = f"{base_output_folder}_{counter}"
        counter += 1
    os.makedirs(output_folder)
    return output_folder

naca_name = input("naca number is :")



if not os.path.exists(CONFIG_PATH):
    print(f"not find path：{CONFIG_PATH}")
    

try:
    with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
        config = json.load(f)
    excel_path = os.path.abspath(config.get("excel_path", ""))
    print(f"excel_path: {excel_path}")
    print(f"naca_name: {naca_name}")
        

except json.JSONDecodeError:
    print("json error")
    print(traceback.format_exc())
except Exception as e:
        print(f"other error: {str(e)}")
        print(traceback.format_exc())

mod = input("save for Qblade(Q) or soildworks(S)? :").strip().upper()
while mod not in ("Q", "S"):
    mod = input("enter Q or S：").strip().upper()
    
if (mod == "Q"):
    

    sheet_names = ['work1']

    output_folder = create_output_folder(f"{naca_name}_Q")

    
    wb = load_workbook(excel_path, data_only=True)

    # 處理每個分頁
    for sheet_name in sheet_names:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            output_path = os.path.join(output_folder, f"{sheet_name}.txt")

            with open(output_path, "w", encoding="utf-8") as f:
                for row in ws.iter_rows(min_row=3, max_row=10, min_col=3, max_col=7, values_only=True):
                    if all(cell is not None for cell in row):
                        a,b,x, y, z = row
                        try:
                            f.write(f"{a:>12.3f} {z:>12.3f} {y:>12.3f}\n")
                        except Exception as e:
                            print(f"資料轉換錯誤於分頁「{sheet_name}」: {e}")
        else:
            print(f"工作表「{sheet_name}」不存在，略過。")

    print(naca_name,"file in the Desktop")
elif(mod == "S"):
    # Excel 路徑與工作表名稱

    sheet_names = ['Hub', '2', '3', '4', '5', '6', '7', 'Tip']

    output_folder = create_output_folder(f"{naca_name}_S")

    # 讀取 Excel
    wb = load_workbook(excel_path, data_only=True)

    # 處理每個分頁
    for sheet_name in sheet_names:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            output_path = os.path.join(output_folder, f"{sheet_name}.txt")

            with open(output_path, "w", encoding="utf-8") as f:
                for row in ws.iter_rows(min_row=2, max_row=100, min_col=1, max_col=3, values_only=True):
                    if all(cell is not None for cell in row):
                        x, y, z = row
                        try:
                            f.write(f"{x:>12.9f} {y:>12.9f} {z:>12.9f}\n")
                        except Exception as e:
                            print(f"資料轉換錯誤於分頁「{sheet_name}」: {e}")
        else:
            print(f"工作表「{sheet_name}」不存在，略過。")

    print(naca_name,"file in the Desktop")