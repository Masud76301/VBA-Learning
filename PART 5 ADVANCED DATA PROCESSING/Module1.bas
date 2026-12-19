Attribute VB_Name = "Module1"
Option Explicit

Sub BasicArray()
    Dim EmployeeName(4) As String
    Dim i As Long
    
    For i = LBound(EmployeeName) To UBound(EmployeeName)
        EmployeeName(i) = Range("A" & i + 2).Value
        Debug.Print EmployeeName(i)
    Next i
    
End Sub


Sub RangeToArray()
    
    Dim Data As Variant
    
 
    
    Data = Range("A2:B6").Value
    
    Debug.Print "First Employee Name is :  " & Data(1, 1)
    Debug.Print "Third Employee Production : " & Data(4, 2)
    
    Debug.Print "Lower Bound is :" & LBound(Data, 1)
    Debug.Print "Uper Bound is :" & UBound(Data, 1)
    
    
End Sub


Sub ArrayProcessing()
    
    Dim WS As Worksheet
    Dim WB As Workbook
    Dim PrdData As Variant
    Dim TotalPrdData As Long
    Dim i As Long
    Dim TotalPrd As Double
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day41")
    
    PrdData = WS.Range("B2:B6").Value
    
    For i = LBound(PrdData, 1) To UBound(PrdData, 1)
        TotalPrd = PrdData(i, 1) + TotalPrd
    Next i
    
    TotalPrdData = Application.WorksheetFunction.Count(WS.Range("B2:B6"))
    
    MsgBox "Total Production : " & TotalPrd & vbNewLine & _
           "Average Production : " & TotalPrd / TotalPrdData
    
End Sub


Sub ArrayToRange2()
    Dim WS As Worksheet
    Dim WB As Workbook
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day41")
    
    Dim Result(1 To 5, 1 To 1) As Variant
    Dim PrdData As Variant
    Dim i As Long
    
    PrdData = WS.Range("B2:B6").Value
    
    For i = 1 To 5
        Result(i, 1) = (PrdData(i, 1) * 0.1) + PrdData(i, 1)
    Next i
    
    WS.Range("C2:C6").Value = Result
    
End Sub


Sub DynamicArrayToRange()
    
    Dim WS As Worksheet
    Dim WB As Workbook
    
    Dim PrdData As Variant
    Dim Result() As Variant
    
    Dim LastRow As Long
    Dim RecordCount As Long
    Dim i As Long
    
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day41")
    
    LastRow = WS.Cells(WS.Rows.Count, "B").End(xlUp).Row
    RecordCount = LastRow - 1
    
    If RecordCount <= 0 Then
        MsgBox "No production data found"
        Exit Sub
    End If
    WS.Range("C1").Value = " Final Production"
    PrdData = WS.Range("B2:B" & LastRow).Value
    
    ReDim Result(1 To RecordCount, 1 To 1)
    
    For i = 1 To RecordCount
        
        Result(i, 1) = PrdData(i, 1) * 1.1
    Next i
    
    WS.Range("C2").Resize(RecordCount, 1).Value = Result
    
    MsgBox "Processing Complete"

    
End Sub
