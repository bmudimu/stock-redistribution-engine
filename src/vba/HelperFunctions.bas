Attribute VB_Name = "HelperFunctions"
Function GetGradePriority(Grade As String) As Long
    Select Case UCase(Grade)
        Case "AA": GetGradePriority = 1
        Case "A":  GetGradePriority = 2
        Case "B":  GetGradePriority = 3
        Case "C":  GetGradePriority = 4
        Case "D":  GetGradePriority = 5
        Case Else: GetGradePriority = 99 ' unknown grade gets lowest priority
    End Select
End Function


Function SortStockItemsByPriority(inputCol As Collection, Optional descending As Boolean = False) As Collection
    Dim sortedCol As New Collection
    Dim items() As clsStockItem
    Dim i As Long, j As Long
    
    If inputCol.Count = 0 Then
        Set sortstockitemspriority = sortedCol
        Exit Function
    End If
        
    ' Copy collection to array
    ReDim items(1 To inputCol.Count)
    For i = 1 To inputCol.Count
        Set items(i) = inputCol(i)
    Next i

    ' Bubble sort based on .Priority
    Dim temp As clsStockItem
    For i = 1 To UBound(items) - 1
        For j = i + 1 To UBound(items)
            If descending Then
                If items(i).Priority < items(j).Priority Then
                    Set temp = items(i)
                    Set items(i) = items(j)
                    Set items(j) = temp
                End If
            Else
                If items(i).Priority > items(j).Priority Then
                    Set temp = items(i)
                    Set items(i) = items(j)
                    Set items(j) = temp
                End If
            End If
        Next j
    Next i

    ' Add back to a new collection
    For i = 1 To UBound(items)
        sortedCol.Add items(i)
    Next i

    Set SortStockItemsByPriority = sortedCol
End Function

