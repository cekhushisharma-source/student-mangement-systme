import pandas as pd   # pandas by default print the data in tabular form

xls = pd.ExcelFile("MayBill.xlsx")
print(xls.sheet_names)              #first get the name of sheets then print a particualr sheet else only the first sheet will be printed

data = pd.read_excel("MayBill.xlsx" , sheet_name = "MESS BILL")
print(data)          
