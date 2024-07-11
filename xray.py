# import pandas as pd
import os 
"""
DR1,DR2,R2:     ExamLog20240201144934.csv
R1,R3,12F:      reject01.csv
ER:             Stats-202411-2024131.xls
"""







year = 113
month =4
direct = r"C:\Users\rad\Downloads"
server_info = {"ip":'10.97.1.155'}
file_path={"DR1" :fr"\\{server_info['ip']}\RADshare\明暉\{year}年-一般X光機器端檔案\2期\DR2-1\\",
           "DR2" :fr"\\{server_info['ip']}\RADshare\明暉\{year}年-一般X光機器端檔案\2期\DR2-1\\",
           "12F" :fr"\\{server_info['ip']}\RADshare\明暉\{year}年-一般X光機器端檔案\12F\\",
           "R1" :fr"\\{server_info['ip']}\RADshare\明暉\{year}年-一般X光機器端檔案\R1\\",
           "R2" :fr"\\{server_info['ip']}\RADshare\明暉\{year}年-一般X光機器端檔案\R2\\",
           "R3" :fr"\\{server_info['ip']}\RADshare\明暉\{year}年-一般X光機器端檔案\R3\\",
           "ER" :fr"\\{server_info['ip']}\RADshare\明暉\{year}年-一般X光機器端檔案\ER\\"}

# 設定檔案目錄和檔案前綴
#directory = './data/'  # 設定CSV檔案所在的目錄路徑
#file_prefix = 'Prefix_'  # 檔案名稱的前綴

# 找出符合檔案名稱模式的所有CSV檔案
#csv_files = [f for f in os.listdir(directory) if f.startswith(file_prefix) and f.endswith('.csv')]


for i in file_path:
    if i == "DR1" or i =="DR2" or i =="R2":
        file_prefix = 'ExamLog'+f"{str(year+1911)}"+"0"+str(month)  # 檔案名稱的前綴
        if month >=10:
                file_prefix = 'ExamLog'+f"{str(year+1911)}"+str(month)
        csv_files = [f for f in os.listdir(file_path[i]) if f.startswith(file_prefix) and f.endswith('.csv')]
        print(file_path[i])
        print(csv_files)
    elif i == "R1" or i =="R3" or i =="12F":
        file_prefix = 'reject0'+str(month)  # 檔案名稱的前綴
        if month >=10:
            file_prefix = 'reject'+str(month) 
        csv_files = [f for f in os.listdir(file_path[i]) if f.startswith(file_prefix) and f.endswith('.csv')]
        print(file_path[i])
        print(csv_files)
    elif i == "ER":
        #Stats-202411-2024131.xls
        file_prefix = 'Stats-'+f"{str(year+1911)}"+str(month)  # 檔案名稱的前綴
        if month >= 10:
             file_prefix = 'Stats-'+f"{str(year+1911)}"+str(month)
        csv_files = [f for f in os.listdir(file_path[i]) if f.startswith(file_prefix) and f.endswith('.xls')]
        print(file_path[i])
        print(csv_files)