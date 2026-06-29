from openpyxl import load_workbook          # by using this , it will not print data in tabular form

data = load_workbook("MayBill.xlsx")        # load_workbook() → opens the Excel file
sheet = data.active                         #.active returns the default sheet.

# print(data.active)                        #prints the worksheet object, not the content.

for row in sheet.iter_rows(values_only=True ):                  # values_only=True - gives actual data (not cell objects)
   if not any(row):                                             # skips empty rows , otherwise print a lot of none
        continue                                                # iter_rows() → goes row by row
   print([cell for cell in row if cell is not None])            # since there are many rows and columns are empty            