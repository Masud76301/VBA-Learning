Attribute VB_Name = "Module2"
Option Explicit

Sub ReadExcelData()
    
    Dim WS As Worksheet
    Dim WB As Workbook
    Dim LastRow As Long
    Dim EmployeeData As Variant
    Dim i As Long
    Dim RecordData As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day42")
    
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    RecordData = LastRow - 1
    EmployeeData = WS.Range("A2:C" & LastRow).Value
    
    For i = 1 To RecordData
        Debug.Print EmployeeData(i, 1)
    Next i
    
End Sub


Sub CalCulateTotalSalary()
    Dim WS As Worksheet
    Dim WB As Workbook
    Dim LastRow As Long
    Dim RecordData As Long
    Dim EmployeeData As Variant
    Dim TotalSalary As Long
    Dim i As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day42")
    
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    RecordData = LastRow - 1
    EmployeeData = WS.Range("A2:C" & LastRow).Value
    
    For i = 1 To RecordData
        TotalSalary = EmployeeData(i, 3) + TotalSalary
    Next i
 
    Debug.Print "All Employee Total Salary is : " & TotalSalary
    
End Sub

Sub IncreaseSalary()

    Dim WS As Worksheet
    Dim WB As Workbook
    Dim LastRow As Long
    Dim RecordData As Long
    Dim EmployeeData As Variant
    Dim i As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day42")
    
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    RecordData = LastRow - 1
    EmployeeData = WS.Range("A2:C" & LastRow).Value
    
    For i = 1 To RecordData
         EmployeeData(i, 3) = EmployeeData(i, 3) * 1.1
    Next i
    
    WS.Range("A2:C" & LastRow).Value = EmployeeData

End Sub
    
Sub DepartmentWiseProcessing()
    
    Dim WS As Worksheet
    Dim WB As Workbook
    Dim LastRow As Long
    Dim DeptLastRow As Long
    Dim TotalDept As Long
    Dim EmployeeData As Variant
    Dim i As Long
    Dim DeptRng As Range
    Dim SalaryRng As Range
    Dim DeptName As String

    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day42")
        
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    
    Set DeptRng = WS.Range("B2:B" & LastRow)
    Set SalaryRng = WS.Range("C2:C" & LastRow)
    
    WS.Range("H1").Value = "Department Wise Salary"
    WS.Range("H1:I1").Merge
    WS.Range("H1").HorizontalAlignment = xlCenter
    WS.Columns("H").ColumnWidth = 16
    WS.Columns("I").ColumnWidth = 16
    
    WS.Range("H2").Value = "Department"
    WS.Range("I2").Value = "Salary"
    
    WS.Range("H2:I2").Font.Bold = True
    
    
    WS.Range("B1:B" & LastRow).AdvancedFilter _
        Action:=xlFilterCopy, _
        CopyToRange:=WS.Range("H2"), _
        Unique:=True
        
        
    DeptLastRow = WS.Cells(WS.Rows.Count, "H").End(xlUp).Row
    TotalDept = DeptLastRow - 2
    EmployeeData = WS.Range("H3:I" & DeptLastRow).Value
    
    For i = 1 To TotalDept
       DeptName = WS.Range("H" & i + 2).Value
       EmployeeData(i, 2) = Application.WorksheetFunction.SumIfs(SalaryRng, DeptRng, DeptName)
    Next i
    
    WS.Range("H3:I" & DeptLastRow).Value = EmployeeData
    
    
End Sub

Sub DepertmentWiseProcessing2D()
    
    Dim WS As Worksheet
    Dim WB As Workbook
    Dim LastRow As Long
    Dim DeptLastRow As Long
    Dim TotalDept As Long
    Dim EmployeeData As Variant
    Dim i As Long
    Dim DeptRng As Range
    Dim SalaryRng As Range
    Dim DeptName As String

    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day42")
        
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    
    Set DeptRng = WS.Range("B2:B" & LastRow)
    Set SalaryRng = WS.Range("C2:C" & LastRow)
    
    WS.Range("H1").Value = "Department Wise Salary"
    WS.Range("H1:I1").Merge
    WS.Range("H1").HorizontalAlignment = xlCenter
    WS.Columns("H").ColumnWidth = 16
    WS.Columns("I").ColumnWidth = 16
    
    WS.Range("H2").Value = "Department"
    WS.Range("I2").Value = "Salary"
    
    WS.Range("H2:I2").Font.Bold = True
    
    
    WS.Range("B1:B" & LastRow).AdvancedFilter _
        Action:=xlFilterCopy, _
        CopyToRange:=WS.Range("H2"), _
        Unique:=True
        
        
    DeptLastRow = WS.Cells(WS.Rows.Count, "H").End(xlUp).Row
    TotalDept = DeptLastRow - 2
    EmployeeData = WS.Range("H3:I" & DeptLastRow).Value
    
    For i = 1 To TotalDept
       DeptName = WS.Range("H" & i + 2).Value
       EmployeeData(i, 2) = Application.WorksheetFunction.SumIfs(SalaryRng, DeptRng, DeptName)
    Next i
    
    WS.Range("H3:I" & DeptLastRow).Value = EmployeeData
    
End Sub
