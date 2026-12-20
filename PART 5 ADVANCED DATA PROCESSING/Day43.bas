Attribute VB_Name = "Module2"
Option Explicit

Sub BasicDictionary()
    
    Dim Dict As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    
    Dict.Add 101, "Rahim"
    Dict.Add 102, "Karim"
    Dict.Add 103, "Hasan"
    
    If Dict.Exists(104) Then
        Debug.Print Dict(101)
    Else
        Debug.Print "Employee Not Found"
    End If
    
    Debug.Print Dict(102)
    Debug.Print Dict(103)
    
    Debug.Print Dict.Count
    
    
End Sub

Sub LoopThroughDictionary()
    
    Dim Dict As Object
    Dim Key As Variant
    Set Dict = CreateObject("Scripting.Dictionary")
    
    Dict.Add 101, "Rahim"
    Dict.Add 102, "Karim"
    Dict.Add 103, "Hasan"
    
    For Each Key In Dict.Keys
        
        Debug.Print Key, Dict(Key)
        
    Next Key
    
    Debug.Print "-----------------------------"
    
End Sub


Sub EmployeeMatching()
    
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim EmpData As Variant
    Dim AttData As Variant
    Dim Dict As Object
    Dim i As Long
    Dim LastRow As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day43")
    Set Dict = CreateObject("Scripting.Dictionary")
    
    LastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    
    EmpData = WS.Range("A2:B" & LastRow).Value
    
    For i = 1 To UBound(EmpData, 1)
        
        Dict.Add EmpData(i, 1), EmpData(i, 2)
'         Dict(EmpData(i, 1)) = EmpData(i, 2)
    
    Next i
    
    AttData = WS.Range("D2:D5").Value
    
    For i = 1 To UBound(AttData, 1)
        If Dict.Exists(AttData(i, 1)) Then
            Debug.Print AttData(i, 1), Dict(AttData(i, 1))
        Else
            Debug.Print AttData(i, 1), "Not Found"
        End If
   
    Next i
    
    Debug.Print "-----------------------------"
    
End Sub


Sub Exercise1_BasicDictionary()
    
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim Key As Variant
    Dim Dict As Object
    
   
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day43")
    Set Dict = CreateObject("Scripting.Dictionary")
    
    Dict.Add "P101", "Shirt"
    Dict.Add "P102", "Pant'"
    Dict.Add "P103", "Jacket"
    Dict.Add "P104", "T-Shirt"
    
    For Each Key In Dict.Keys
        Debug.Print Dict(Key)
    Next Key
    
    If Dict.Exists("P105") Then
        Debug.Print "Employee Found"
    Else
        Debug.Print "Employee Not Found"
    End If
    
    Debug.Print "Total Number of the Product is :", Dict.Count
     
    Debug.Print "-----------------------------"
    
End Sub


Sub Exercise2_DictionaryArray()
    
    Dim WB As Workbook
    Dim WS As Worksheet
    Dim Dict As Object
    
    Dim EmpData As Variant
    Dim AttData As Variant
    Dim EmpLastRow As Long
    Dim AttLastRow As Long
    Dim i As Long
    
    Set WB = Workbooks("VBA 41-50.xlsx")
    Set WS = WB.Worksheets("Day43")
    Set Dict = CreateObject("Scripting.Dictionary")
    
    EmpLastRow = WS.Cells(WS.Rows.Count, "A").End(xlUp).Row
    EmpData = WS.Range("A2:B" & EmpLastRow).Value
    
    For i = 1 To UBound(EmpData, 1)
        Dict(EmpData(i, 1)) = EmpData(i, 2)
    Next i
    
    AttLastRow = WS.Cells(WS.Rows.Count, "D").End(xlUp).Row
    AttData = WS.Range("D2:E" & AttLastRow).Value
    
    For i = 1 To UBound(AttData, 1)
        If Dict.Exists(AttData(i, 1)) Then
            Debug.Print AttData(i, 1), Dict(AttData(i, 1)), AttData(i, 2)
        Else
            Debug.Print AttData(i, 1), "Not Found", AttData(i, 2)
        End If
    Next i
    
    Debug.Print "-----------------------------"
    
    
    
End Sub
