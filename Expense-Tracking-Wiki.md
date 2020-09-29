Problems to solve:
1. UI for User to input their {expense}. It captures the following attributes: expenses amount, category, date of transaction and any remarks pertaining to the transaction.
2. The {expense} is then stored in a db/spreadsheet.
3. UI for User to input their {budget}. It captures the following attributes: Monthly Budgeted Amount and Category.
4. Create Master Data Class to store {Category} Attribute

Resources:
1. Adding Forms into Excel using VBA Form:https://www.codementor.io/@joshsnow/how-to-create-user-forms-using-vba-in-excel-ohexf1txo 
2. Adding Calendar into VBA Form: https://www.codementor.io/@joshsnow/how-to-create-user-forms-using-vba-in-excel-ohexf1txo
3. Adding Values to Combo Box:
i) Creating Dynamic Range: https://www.techrepublic.com/blog/microsoft-office/populate-a-userform-combo-box-in-excel-with-a-dynamic-list/  
ii) Linking Form to the Dynamic Range: https://contextures.com/Excel-VBA-ComboBox-Lists.html 
4. Storing Form Data to spreadsheet:

i) Method Example:
Private Sub Submit_Click()
Dim irow As Long
Dim ws As Worksheet
Set ws = Worksheets("Expenselog")
'find first row in database
irow = ws.Cells(Rows.Count, 1).End(xlUp).Offset(1, 0).Row
With ws
.Range("A" & irow) = Transdate.Value 'Transaction Date
.Range("B" & irow) = Expenseamountfield.Value 'Expense Amount
.Range("C" & irow) = ExpenseCategoryfield.Value 'Category
.Range("D" & irow) = RemarksField.Value 'Remarks

End With
Transdate.Value = ""
Expenseamountfield.Value = ""
ExpenseCategoryfield.Value = ""
RemarksField.Value = ""

End Sub