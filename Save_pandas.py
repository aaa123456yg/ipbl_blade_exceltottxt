import os
import json
import traceback
import pandas as pd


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
    mod = input("enter Q(Qblade) or S(soildworks)：").strip().upper()

if mod == "Q":
    sheet_names = ['work1']
    output_folder = create_output_folder(f"{naca_name}_Q")

    for sheet_name in sheet_names:
        try:
            df = pd.read_excel(excel_path, sheet_name=sheet_name, usecols="C,F,G", skiprows=1, nrows=8, engine='openpyxl')
            output_path = os.path.join(output_folder, f"{sheet_name}.txt")

            # 過濾掉有空值的列
            df = df.dropna(how='all')  # 只有整行全是 NaN 才丟掉

            # 寫入 txt
            with open(output_path, "w", encoding="utf-8") as f:
                for idx, row in df.iterrows():
                    Radius_position, Setting_angle, Chord_length = row
                    f.write(f"{Radius_position:>12.3f} {Chord_length:>12.3f} {Setting_angle:>12.3f}\n")
        except Exception as e:
            print(f"資料處理錯誤於分頁「{sheet_name}」: {e}")

    print(naca_name, "file in the Desktop")

elif mod == "S":
    sheet_names = ['Hub', '2', '3', '4', '5', '6', '7', 'Tip']
    output_folder = create_output_folder(f"{naca_name}_S")

    for sheet_name in sheet_names:
        try:
            df = pd.read_excel(excel_path, sheet_name=sheet_name, usecols="A:C", skiprows=0, nrows=99, engine='openpyxl')
            output_path = os.path.join(output_folder, f"{sheet_name}.txt")

            df = df.dropna(how='all')  # 只有整行全是 NaN 才丟掉

            with open(output_path, "w", encoding="utf-8") as f:
                for idx, row in df.iterrows():
                    x, y, z = row
                    f.write(f"{x:>12.9f} {y:>12.9f} {z:>12.9f}\n")
        except Exception as e:
            print(f"資料處理錯誤於分頁「{sheet_name}」: {e}")

    print(naca_name, "file in the Desktop")