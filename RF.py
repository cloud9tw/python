import os
import socket
import pandas as pd
import pyodbc

import xlwings as xw
from smb.SMBConnection import SMBConnection

server_ip = '10.97.1.155'       #RADshareIP
year = 113
direct = r"C:\Users\rad\Downloads"
server_info = {"ip":'10.97.1.155'}
angio_file_path =fr"\\{server_ip}\RADshare\績效點值計算\\angio&RF登記表\\血管攝影電子登記檔(20240603) 新版.accdb"
rf_file_path =fr"\\{server_ip}\RADshare\績效點值計算\angio&RF登記表\RF電子登記檔.accdb"
ivp_file_path=fr"\\{server_ip}\RADshare\績效點值計算\angio&RF登記表\IVP電子登記檔.accdb"
model_name = ["IVP","RF",  "Angio"]  # 儀器名稱
rf_path_list =[ivp_file_path,rf_file_path,angio_file_path]
reference_file = fr"\\{server_ip}\RADshare\明暉\績效計算\Reference-RF.xlsx"


# Establish SMB connection


def check_inputmonth():                     #確認輸入月份是否小於12及大於等於6
    
        
    while True:
        global month
        
        month = input(f"目前儲存的檔案目錄為 {direct} : 請輸入月份(預設為{year}年)：")
        if not month.isnumeric():
            print("請正確輸入月份：")
    
        elif int(month) >= 1 and int(month) <= 12 and month.isnumeric():
            break

        else:
            print("請正確輸入月份")
def check_inputname():                      #確認是否輸入為只有單一字母或是字母+數字1
    global name
    while True:
        
        name = input(f'請輸入同仁代號：')
        if len(name) == 2 and name[0].isalpha() and name[1].isnumeric() and int(name[1]) == 1:
            break
        if len(name) == 1 and name[0].isalpha():
            break
        else:
            print("請正確輸入代號")
def RADconnect():                           #登入資料庫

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
    ref_wb = xw.Book(reference_file)
    
    
     
    for a in range(len(model_name)):

        # Connect to Access database

        conn_str = (
            r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
            f'DBQ={rf_path_list[a]};'
        )
        
        conn = pyodbc.connect(conn_str)

    # SQL Query to select data
        sql_query = "SELECT * FROM 特殊攝影登記"
        if a ==2:
            sql_query = "SELECT * FROM 血管攝影登記"
    # Execute the query and fetch data
        data = pd.read_sql(sql_query, conn)

    # Close the database connection
        conn.close()

    # Export data to Excel
        excel_file_path = f"{model_name[a]}.xlsx"
        data.to_excel(excel_file_path, index=False)
        #print(f"excel_file_path={excel_file_path}")
        print(f"製成{model_name[a]}")
        
        
        
        wb = xw.Book(excel_file_path)
        sheet = wb.sheets["Sheet1"]     # 載入sheet1

        sheet.range('A1').expand().api.AutoFilter(1) #增加篩選列功能

        wb.sheets['Sheet1'].name = model_name[a]        #Sheet更名為機器名稱
        sheet.api.Copy(Before=ref_wb.sheets[1].api)     #Copy分頁至目標檔案內
        wb.save(excel_file_path)
        wb.close()
       
    
    #寫入計算公式
    
    
    
    
    comm_sheet = ref_wb.sheets["各人積效試算"]
    sheet_RF = ref_wb.sheets["RF"]
    info = sheet_RF.used_range         # 取得表單資料
    max_row = info.last_cell.row                # 從表單資料取得行數
    
            
    sheet_RF.range("AA1").value ="檢查分類"
    formula_AA = r"=VLOOKUP(J2,人員清單!$B:$E,4,0)"
    sheet_RF.range(f'AA2:AA{max_row}').formula = formula_AA
    sheet_RF.range('A1').expand().api.AutoFilter(1) 
    formula_C5=r'=COUNTIFS(Angio!$B:$B,$B$1&"/"&$A$3&"/"&C$4,Angio!$Z:$Z,$B$2,Angio!$AM:$AM,"一般")' #計算Angio公式
    formula_C6 =r'=COUNTIFS(Angio!$B:$B,$B$1&"/"&$A$3&"/"&C$4,Angio!$Z:$Z,$B$2,Angio!$AM:$AM,"Intervention")+COUNTIFS(Angio!$B:$B,$B$1&"/"&$A$3&"/"&C$4,Angio!$AA:$AA,$B$2,Angio!$AM:$AM,"Intervention")'
    formula_C7 =r'=COUNTIFS(RF!$B:$B,$B$1&"/"&$A$3&"/"&C$4,RF!$S:$S,$B$2)-C11'
    formula_C9 = r'=COUNTIFS(IVP!$B:$B,$B$1&"/"&$A$3&"/"&C$4,IVP!$P:$P,$B$2)'
    formula_C11 = r'=COUNTIFS(RF!$B:$B,$B$1&"/"&$A$3&"/"&C$4,RF!$S:$S,$B$2,RF!$AA:$AA,"6")'
    comm_sheet.range("C5:AG5").formula = formula_C5
    comm_sheet.range("C6:AG6").formula = formula_C6
    comm_sheet.range("C7:AG7").formula = formula_C7
    comm_sheet.range("C9:AG9").formula = formula_C9
    comm_sheet.range("C11:AG11").formula = formula_C11
    comm_sheet.range("C1").value = name
    comm_sheet.range("A3").value =month
    comm_sheet.range("A2").value =r"=VLOOKUP($C$1,人員清單!$F:$G,2,0)"
    
    
    final_path =fr"{direct}\特攝統計{month}月({name}).xlsx"
    ref_wb.save(final_path)
    
    
    
    
            
            
            
            
    return print(f"成功匯入{year}年{month}月檔案...")

def delete_file():                          # 刪除中繼檔案...
    print("刪除中繼檔案...")
    for a in model_name:
        file_name = fr'{a}.xlsx'
        # Check if file exists before attempting to delete
        if os.path.exists(file_name):
            os.remove(file_name)
            print(f"檔案: {file_name} 己刪除.")
        else:
            print(f"檔案:{file_name} 未刪除.")




check_inputmonth()
check_inputname()
os.chdir(direct) 
import_accdb()
delete_file()