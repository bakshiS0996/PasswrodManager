'''
planning: -data will be stored on a excel sheet. 
          -password would be encrypted before adding to the sheet
          and decrypted before shwoing to user
          -aes encryption will be used.
          -for local file storage, try to store it in a hidden admin folder
          inside c drive
          -ability to conect google drive and store the file there.
'''
'''-current plan: check the os, if windows then create the excel file
on  c/programdata else in the file directory. 
-store username and password encrytped with item name non-encrypted.
- show a loader
'''

import os as os
import platform as plt
import openpyxl as opn
import pandas as pd
import uuid
from openpyxl import load_workbook
filename='subject.xlsx'
window_dir=r"C:\ProgramData"
mac_dir='/Users/cepl/Desktop'
os_name = plt.system()

def primary_fileverifier():

    if os_name == "Windows":  #for windows
        try:
            if not os.path.isdir(window_dir):
                print(f"directory not found {window_dir}")
            os.chdir(window_dir)
            if not os.path.isdir(r"C:\ProgramData\pwmgr"):
                os.mkdir('pwmgr')
            os.chdir(window_dir+'/pwmgr')
        except NotADirectoryError as e:
            print(f"error while setting directory {e}")
            
        try:
            if not os.path.exists(filename):
                fm = file_maker()
                if fm:
                    return True
                else:
                    return False
            else:
                return False
        except FileNotFoundError as e:
            print(f"{e}")
    

    if os_name == 'Darwin':
        try:
            if not os.path.isdir(mac_dir):
                print(f"directory not found {mac_dir}")
            os.chdir(mac_dir)
            if not os.path.exists(mac_dir+'/pwmgr'):
                os.mkdir('pwmgr')
                os.chdir(mac_dir+'/pwmgr')
            os.chdir(mac_dir+'/pwmgr')
        except NotADirectoryError as e: print(f"{e}")
        try:
            if not os.path.exists(filename):
                r = file_maker()
                if r: 
                    print("file created")
                return True
            else:
                print("file ready")
                return False
        except FileNotFoundError as e:print(f"{e}")

def file_maker():
    column_names = ["ID","Item","User_Name","Password"]
    df = pd.DataFrame(columns=column_names)
    df.to_excel("subject.xlsx", index=False)
    if os.path.exists(filename):
        return True
    else:
        return False

def write_new_data(item = None, user=None, psw =None ):
    try:
        if os_name == 'Windows': os.chdir(window_dir+'/pwmgr')
        if os_name == 'Darwin': os.chdir(mac_dir+'/pwmgr')
        unique_id = uuid.uuid4()
        df = pd.read_excel(filename, engine='openpyxl')
        new_values = [unique_id,item,user,psw]
        new_row = pd.DataFrame([new_values], columns=['ID','Item','User_Name', 'Password'])
        df = pd.concat([df,new_row], ignore_index=True)
        df.to_excel(filename, index=False, engine='openpyxl')
        print("new data added successfully")
    except Exception as e:
        print(f"caught an error{e}")

def read_file():
    if os_name == 'Windows': os.chdir(window_dir+'/pwmgr')
    if os_name == 'Darwin': os.chdir(mac_dir+'/pwmgr')
    df = pd.read_excel(filename, engine='openpyxl')
    if len(df)<=0:
        print("No Data Stored")
    else:
        print(df)
def read_item(value=None):
    if os_name == 'Windows': os.chdir(window_dir+'/pwmgr')
    if os_name == 'Darwin': os.chdir(mac_dir+'/pwmgr')
    df = pd.read_excel(filename, engine='openpyxl')
    res = df[df['Item'] == value]
    print(res)
    
def delete_items(ID=None,item_name=None, all_items = None):
    if os_name == 'Windows': os.chdir(window_dir+'/pwmgr')
    if os_name == 'Darwin': os.chdir(mac_dir+'/pwmgr')
    df = pd.read_excel(filename, engine='openpyxl')
    if ID is not None:
        try:
            df = df[df["ID"] != ID]
            df.to_excel(filename, index =False)
        except Exception as e:
            print(f"error while delet by ID {e}")
    if item_name is not None:
        try:
            df = df[df["Item"] != item_name]
            df.to_excel(filename, index =False)
        except Exception as e: print(f"error while delete by Item {e}")
    if all_items == "yes" and item_name is None:
        try:
            wb = load_workbook(filename)
            sheet = wb["Sheet1"]
            for row in sheet["A1:Z100"]:
                for cell in row:
                    cell.value = None
            wb.save(filename)
        except Exception as e:
            print(f"error while deleting all items {e}")



write_new_data('web2','subhankar2','test123@')
# write_new_data("web3","subhankar","test123@")
# delete_items("web3")
# delete_items(all_items="yes")
# read_file()
a = primary_fileverifier()