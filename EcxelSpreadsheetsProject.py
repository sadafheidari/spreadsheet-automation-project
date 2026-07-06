# SPREADSHEET AUTOMATION PROJECT
# This program processes an Excel file using Python.
# It corrects price values, adds the corrected prices to a new column,
# creates a bar chart, and saves the updated workbook.

import openpyxl as  xl
from openpyxl.chart import BarChart, Reference, BarChart

#to make the code automated, we should define a function which all the code should be in that function to define any files' name and reuse thousands of spreadsheets
#name of the file your are working on should be change to the function : process_workbood
def process_workbook(filename):

    wb=xl.load_workbook(filename)
    sheet = wb["Sheet1"]


    #number of the rows & culumns in this sheet:
    print(f' number of rows :{sheet.max_row} ')
    print(f' number of columns :{sheet.max_column} ')

    # first part:                            CORRECT THE WRONG PRICES
    for row in range(2,sheet.max_row +1):
        cell= sheet.cell(row,3)
        corrected_price= 0.9 * cell.value
        print(f' the final price after correction: {corrected_price}')
    # add a new column to our file for new corrected prices
        corrected_price_cell = sheet.cell(row,4)
        corrected_price_cell.value = corrected_price



    #   second part:                                 ADD A CHART
    # select a range of values that we want to have in the chart
    values =  Reference(sheet,
              min_row=2,
              max_row=sheet.max_row,
              min_col=4,
              max_col=4)
    chart = BarChart()
    chart.add_data(values)
    sheet.add_chart(chart,"e5")


    #save the corrections in a new file
    wb.save(filename)

process_workbook("transactions.xlsx")

