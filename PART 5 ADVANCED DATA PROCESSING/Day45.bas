Attribute VB_Name = "Module1"
Option Explicit


Sub GroupingAggregation()
    
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim Dict As Object
    Dim SourceData As Variant
    Dim Department As String
    Dim Sumary As Variant
    Dim Key As Variant
    Dim Production As Long
    Dim LastRow As Long
    Dim i As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day45")
    Set Dict = CreateObject("Scripting.Dictionary")
    
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    
    If LastRow < 2 Then
        MsgBox "No Employee Data Found", vbExclamation
        Exit Sub
    End If
    
    SourceData = WS.Range("A2:C" & LastRow).Value
    
    For i = 1 To UBound(SourceData, 1)
        Department = SourceData(i, 2)
        Production = SourceData(i, 3)
        If Not Dict.Exists(Department) Then
            Dict.Add SourceData(i, 2), Array(1, Production)
            
        Else
            Dict(Department) = Array(Dict(Department)(0) + 1, Dict(Department)(1) + Production)
        End If
    Next i
    
    WS.Range("E:H").Clear
    
    LastRow = Dict.Count + 1
    Sumary = WS.Range("E2:H" & LastRow).Value
    
    WS.Range("E1").Value = "Department"
    WS.Range("F1").Value = "Count"
    WS.Range("G1").Value = "Total"
    WS.Range("H1").Value = "Average"
    
   i = 1
   For Each Key In Dict.Keys
'        Debug.Print Key, Dict(Key)(0), Dict(Key)(1)
        
        Sumary(i, 1) = Key
        Sumary(i, 2) = Dict(Key)(0)
        Sumary(i, 3) = Dict(Key)(1)
        Sumary(i, 4) = Dict(Key)(1) / Dict(Key)(0)
        i = i + 1
        
   Next Key
    
    WS.Range("E2:H" & LastRow).Value = Sumary
End Sub

Sub GroupingAggregationUpdated()
    
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim Dict As Object
    Dim SourceData As Variant
    Dim Department As String
    Dim Summary As Variant
    Dim Key As Variant
    Dim Production As Long
    Dim LastRow As Long
    Dim OutputLastRow As Long
    Dim i As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day45")
    Set Dict = CreateObject("Scripting.Dictionary")
    
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    
    If LastRow < 2 Then
        MsgBox "No Employee Data Found", vbExclamation
        Exit Sub
    End If
    
    SourceData = WS.Range("A2:C" & LastRow).Value
     WS.Range("E:H").ClearContents
    
    
    For i = 1 To UBound(SourceData, 1)
        Department = SourceData(i, 2)
        Production = SourceData(i, 3)
        
        If Not Dict.Exists(Department) Then
            Dict.Add Department, Array(1, Production)
            
        Else
            Summary = Dict(Department)
            Summary(0) = Summary(0) + 1
            Summary(1) = Summary(1) + Production
            Dict(Department) = Summary
        End If
    Next i
    
   ReDim Summary(1 To Dict.Count, 1 To 4)
   
   i = 1
   For Each Key In Dict.Keys
        
        Summary(i, 1) = Key
        Summary(i, 2) = Dict(Key)(0)
        Summary(i, 3) = Dict(Key)(1)
        Summary(i, 4) = Dict(Key)(1) / Dict(Key)(0)
        i = i + 1
        
   Next Key
   
    OutputLastRow = Dict.Count + 1
   
   
    
    WS.Range("E1").Value = "Department"
    WS.Range("F1").Value = "Count"
    WS.Range("G1").Value = "Total"
    WS.Range("H1").Value = "Average"
    
    WS.Columns("E:H").ColumnWidth = 16
    WS.Range("E1:H1").Font.Bold = True
    WS.Range("E1:H" & OutputLastRow).HorizontalAlignment = xlCenter
    WS.Range("E1:H" & OutputLastRow).VerticalAlignment = xlCenter
    WS.Range("H1:H" & OutputLastRow).NumberFormat = "0.00"
    
    WS.Range("E2:H" & OutputLastRow).Value = Summary
    
End Sub
