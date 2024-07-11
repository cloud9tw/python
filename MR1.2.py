import os
import socket
import shutil
import datetime
import pandas as pd
import pyodbc

import xlwings as xw
from smb.SMBConnection import SMBConnection
#1.1更正公式算法
#1.11修改代號公式
# 將月份的資料庫轉換成EXCEL
#1.12加入自動篩選動作

server_ip = '10.97.1.155'       #RADshareIP
year = 113
direct = r"C:\Users\rad\Downloads"
model_name = ["3T", "1.5T", "360"]  # 儀器名稱
source_file = fr"\\{server_ip}\RADshare\明暉\績效計算\Reference.xlsx"

# Establish SMB connection


def check_inputmonth():
    
        
    while True:
        global month
        
        month = input(f"目前儲存的檔案目錄為 {direct} : 請輸入月份(預設為{year}年)：")
        if not month.isnumeric():
            print("請正確輸入月份：")
    
        elif int(month) > 0 and int(month) <= 12 and month.isnumeric():
            break

        else:
            print("請正確輸入月份")
def check_inputname():
    global name
    while True:
        
        name = input(f'請輸入同仁代號：')
        if len(name) == 2 and name[0].isalpha() and name[1].isnumeric() and int(name[1]) == 1:
            break
        if len(name) == 1 and name[0].isalpha():
            break
        else:
            print("請正確輸入代號")
def RADconnect():

    server_name = 'RADshare'  # 登入機型
    server_ip = '10.97.1.155'  # 帳號
    share_name = 'RADshare'
    username = 'RAD'
    password = 'SHHra1304'
    domain = 'DOMAIN'  # If applicable, otherwise can be None
    remote_name = 'REMOTE_SERVER_NAME'  # NetBIOS name of the remote server

    global conn
    conn = SMBConnection(username, password, '', remote_name,
                         domain=domain, use_ntlm_v2=True)
    try:
        # Connect to the server
        conn.connect(server_ip)

        print(f"連結{server_name}")

    except (socket.error, ConnectionError) as e:
        print(f"連結{server_name}錯誤:", e)

    finally:
        # Close the connection
        # conn.close()
        print("己連結")
def import_accdb():                         # 從accdb匯入檔案

    for a in model_name:
        current_date = datetime.datetime.now()
        current_month = current_date.month
        file_path = fr"\\{
            server_ip}\RADshare\QA-{a} MRI\登記表{a}({year+1911})\MRI電子登記檔{a}({year}年{month}月).accdb"
        if int(month) == current_month:

            file_path = fr"\\{
                server_ip}\RADshare\QA-{a} MRI\MRI電子登記檔{a}({year}年{month}月).accdb"

        # Connect to Access database

        conn_str = (
            r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
            f'DBQ={file_path};'
        )

        conn = pyodbc.connect(conn_str)

    # SQL Query to select data
        sql_query = "SELECT * FROM 磁振造影攝影登記"

    # Execute the query and fetch data
        data = pd.read_sql(sql_query, conn)

    # Close the database connection
        # conn.close()

    # Export data to Excel
        excel_file_path = f"{year}年{month}月{a}.xlsx"
        data.to_excel(excel_file_path, index=False)
    # 寫入儀器欄位
        wb = xw.Book(excel_file_path)

        sheet = wb.sheets["sheet1"]     # 載入sheet1
        info = sheet.used_range         # 取得表單資料
        max_row = info.last_cell.row    # 從表單資料取得行數

        sheet.range("AO1").value = "型號"           # 寫入目前儀器型號
        sheet.range(f'AO2:AO{max_row}').value = a  # 寫入目前儀器型號

        wb.save(excel_file_path)
        wb.close()
    return print(f"匯入{year}年{month}月檔案...")
def combine_data():                         # 合併檔案
    print("合併檔案...")
    # Read both Excel files into separate DataFrames
    excel_file1_path = fr'{year}年{month}月{model_name[0]}.xlsx'
    excel_file2_path = fr'{year}年{month}月{model_name[1]}.xlsx'
    excel_file3_path = fr'{year}年{month}月{model_name[2]}.xlsx'

    df1 = pd.read_excel(excel_file1_path)
    df2 = pd.read_excel(excel_file2_path)
    df3 = pd.read_excel(excel_file3_path)

    # Concatenate both DataFrames along the rows axis (stacking one on top of the other)
    combined_df = pd.concat([df1, df2, df3], ignore_index=True)

    # Write the combined DataFrame to a new Excel file
    output_file_path = f'{year}年{month}月合併檔案.xlsx'
    combined_df.to_excel(output_file_path, index=False)
    return print(f"檔案己成功匯入 {output_file_path} 並刪除中繼檔。")
def delete_file():                          # 刪除中繼檔案...
    print("刪除中繼檔案...")
    for a in model_name:
        file_name = fr'{year}年{month}月{a}.xlsx'
        # Check if file exists before attempting to delete
        if os.path.exists(file_name):
            os.remove(file_name)
            print(f"檔案: '{file_name}' 己刪除.")
        else:
            print(f"檔案: '{file_name}' 未刪除.")
def copy_file_sheet(output_file_path):      # 複製分頁
    # Open source Excel file
    source_wb = xw.Book(output_file_path)

    # Open destination Excel file or create a new one if it doesn't exist
    destination_excel_file_path = file_final_name
    try:
        destination_wb = xw.Book(destination_excel_file_path)
    except:
        destination_wb = xw.Book()  # Create a new workbook if file doesn't exist
    print(f'複製分頁至 {destination_excel_file_path}....')
    # Select the sheet you want to copy
    # Replace Sheet1 with the name of the sheet you want to copy
    sheet_to_copy = source_wb.sheets['Sheet1']

    # Copy the sheet to destination workbook
    sheet_to_copy.api.Copy(Before=destination_wb.sheets[0].api)

    # Save the changes to the destination Excel file
    destination_wb.save(destination_excel_file_path)

    # Close both workbooks
    source_wb.close()
    destination_wb.close()

    return print(f"分頁己從 '{output_file_path}' 複製到 '{destination_excel_file_path}'.")
def input_formula(file_path):               # 代入公式

    wb = xw.Book(file_path)
    # 代入檢查項目並以檢查人員數目平均分配
    """ formular_disAK =
    =(VLOOKUP($J2,項目點值列表!$B:$E,2,0)
    +IFERROR(VLOOKUP($K2,項目點值列表!$B:$E,2,0),0)
    +IFERROR(VLOOKUP($L2,項目點值列表!$B:$E,2,0),0)
    +IF(OR($AE2=TRUE,$E2="4-急診")
    ,項目點值列表!$N$2,0)+IF($AF2=TRUE,項目點值列表!$N$3,0)+$AN2)
    /COUNTA($Q2:$Z2)*IF(AC2="2-失敗",0.5,1)*IF(AG2=TRUE,0.5,1)   """
    
    #積效公式內容
    point_1 = r'=(VLOOKUP($J2,項目點值列表!$B:$E,2,0)'                  #查找檢查項目
    point_2 = r'+IFERROR(VLOOKUP($K2,項目點值列表!$B:$E,2,0),0)'        #查找檢查項目(第二張單)
    point_3 = r'+IF(OR($AE2=TRUE,$E2="4-急診"),項目點值列表!$N$2,0)'     #將急做與急診增加2點 
    point_4 = r'+IF($AF2=TRUE,項目點值列表!$N$3,0)+$AN2)'               #鎮定加成   
    point_5 = r'/COUNTA($Q2:$Z2)*IF(AC2="2-失敗",0.5,1)*IF(AG2=TRUE,0.5,1)' #相除檢查人數及失敗、重做
    formular_disAK =point_1+point_2+point_3+point_4+point_5



    formular_studyAL = r'=VLOOKUP(J2,項目點值列表!$B:$I,8,0)'  # 區分為舊的一般計算或是study項目檢查公式

    formular_studyAM = r'=VLOOKUP(K2,項目點值列表!$B:$I,8,0)'  # 計算舊項目的第二張單

    sheet = wb.sheets["sheet1"]
    sheet2 = wb.sheets["各人積效試算"]
    info = sheet.used_range                     # 取得表單資料
    max_row = info.last_cell.row                # 從表單資料取得行數
    print(f'{year}年{month}月共{max_row}人次')

    print('新增欄位及代入公式...')

    sheet.range("AK1").value = "積效值"
    sheet.range("AL1").value = "舊算法分類"
    sheet.range("AM1").value = "第二張單"
    sheet.range("AN1").value = "額外加成"
    sheet2.range("A3").value = month
    sheet2.range("B1").value = year+1911
    sheet2.range("B2").value = name.upper()  # 代號

    sheet.range("AK2").value = formular_disAK
    sheet.range("AL2").value = formular_studyAL
    sheet.range("AM2").value = formular_studyAM
    formular_disAK2 = sheet.range("AK2").formula
    formular_disAL2 = sheet.range("AL2").formula
    formular_disAM2 = sheet.range("AM2").formula
    sheet.range(f'AK2:AK{max_row}').formula = formular_disAK2
    sheet.range(f'AL2:AL{max_row}').formula = formular_disAL2
    sheet.range(f'AM2:AM{max_row}').formula = formular_disAM2
    sheet.range('A1').expand().api.AutoFilter(1)                #加入自動篩選
    print(f"分頁更名為: {month}....")
    wb.sheets['sheet1'].name = month
     
    wb.save(file_path)  # 保存檔案
    # wb.close()

    return print('己合併及完成公式寫入')


try:
    check_inputmonth()
    check_inputname()
except:
    print("請正確輸入")
RADconnect()                                # 連接RADshare
os.chdir(direct)                            # 更改工作目錄
file_final_name = f"{year}年{month}月績效計算檔案({name.upper()}).xlsx"
import_accdb()                              # 從accdb匯入檔案
print("複製績效EXCEL檔")
shutil.copy(source_file, file_final_name)   # 複製績效EXCEL檔
conn.close()                                # 中斷磁碟連線
combine_data()                              # 合併檔案
delete_file()                               # 刪除中繼檔案...
copy_file_sheet(f'{year}年{month}月合併檔案.xlsx')  # 複製分頁
input_formula(file_final_name)              # 代入公式
os.remove(f'{year}年{month}月合併檔案.xlsx')
