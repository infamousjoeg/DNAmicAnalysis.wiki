# Modules of DNAmic Analysis

* database.py
* domaincheck.py
* excel.py
* metrics.py

## database.py

## domaincheck.py

## excel.py

Created to easily deal with xlwt and the creation of Excel workbooks.

### Class

The main class is called Excel and requires initialization.

`variable = Excel()`

#### create Function

This function creates the workbook class in xlwt that will eventually be saved once populated with data.  Returns the workbook object initialized for future use.

`workbook = variable.create()`

#### add Function

This function creates a worksheet (tab) in the workbook for holding data.  Returns the worksheet object initialized for future use.

`worksheet = variable.add(workbook, 'SheetName')`

#### write Function

This function writes a cell of data to a row, column in the worksheet specified.  Returns boolean response (true/false) based on whether it was successfully written or not.

`boolean_response = variable.write(worksheet, row_number, column_number, value, style [header or normal])`

_Example:_

`boolean_response = variable.write(worksheet, 0, 0, 'Value', 'header')`

#### save Function

This function saves the entire workbook into the reports/ folder where DNAmicAnalysis.py was ran from.  The workbook file name follows the following naming convention: `DNAmicAnalysis_dateTtime.xls`.  Returns boolean response (true/false) based on whether or not it was successfully saved to the filesystem.

`boolean_response = variable.save(workbook)`

## metrics.py