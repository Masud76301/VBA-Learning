Attribute VB_Name = "Module1"
Option Explicit


Sub BasicDataMatching()
    
    Dim WB As Workbook
    Dim EmpWS As Worksheet
    Dim AttWS As Worksheet
    Dim AttData As Variant
    Dim EmpData As Variant
    Dim Dict As Object
    Dim LastRow As Long
    Dim i As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set EmpWS = WB.Worksheets("Day44Employee")
    Set AttWS = WB.Worksheets("Day44Attandance")
    
    Set Dict = CreateObject("Scripting.Dictionary")
    LastRow = AttWS.Cells(AttWS.Rows.Count, "A").End(xlUp).Row
    AttData = AttWS.Range("A2:B" & LastRow).Value
    
    For i = 1 To UBound(AttData, 1)
        Dict(AttData(i, 1)) = AttData(i, 2)
    Next i
    
    LastRow = EmpWS.Cells(EmpWS.Rows.Count, "A").End(xlUp).Row
    EmpData = EmpWS.Range("A2:B" & LastRow).Value
    
    For i = 1 To UBound(EmpData, 1)
         If Dict.Exists(EmpData(i, 1)) Then
            Debug.Print EmpData(i, 1), EmpData(i, 2), Dict(EmpData(i, 1))
         Else
            Debug.Print EmpData(i, 1), EmpData(i, 2), "Not Found"
        End If
         
    Next i

   Debug.Print "-----------------------------"
    
End Sub


Sub BasicDataMatching2()
    
    Dim WB As Workbook
    Dim EmpWS As Worksheet
    Dim AttWS As Worksheet
    Dim EmpData As Variant
    Dim AttData As Variant
    Dim Dict As Object
    Dim i As Long
    Dim LastRow As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set EmpWS = WB.Worksheets("Day44Employee")
    Set AttWS = WB.Worksheets("Day44Attandance")
    
    
    
    Set Dict = CreateObject("Scripting.Dictionary")
    LastRow = AttWS.Cells(AttWS.Rows.Count, "A").End(xlUp).Row
    If LastRow < 2 Then
        MsgBox "No attendance records found"
        Exit Sub
    End If
    AttData = AttWS.Range("A2:B" & LastRow).Value
    
    For i = 1 To UBound(AttData, 1)
        Dict(AttData(i, 1)) = AttData(i, 2)
    Next i
    
    
    LastRow = EmpWS.Cells(EmpWS.Rows.Count, "A").End(xlUp).Row
    If LastRow < 2 Then
        MsgBox "No employee records found"
        Exit Sub
    End If
    
    EmpData = EmpWS.Range("A2:D" & LastRow).Value
    
    For i = 1 To UBound(EmpData, 1)
        If Dict.Exists(EmpData(i, 1)) Then
            EmpData(i, 3) = Dict(EmpData(i, 1))
            EmpData(i, 4) = "Matched"
        Else
            EmpData(i, 3) = Empty
            EmpData(i, 4) = "Not Found"
        End If
    
    Next i
    
    EmpWS.Range("C1").Value = "Present Days"
    EmpWS.Range("D1").Value = "Status"
    EmpWS.Range("A2:D" & LastRow).Value = EmpData
        
    
    
    
End Sub
