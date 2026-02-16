Attribute VB_Name = "modAllocatorMain"
Public Sub RunStockConsolidation()
    Dim allocator As clsAllocator
    Set allocator = New clsAllocator

    ' Step 1: Load all data from Excel
    allocator.LoadStoresAndRequests

    ' Step 2: Run allocation logic
    allocator.AllocateStock

    ' Step 3: Output the packing summary
    allocator.GeneratePackingSummary

    MsgBox "Stock consolidation complete!", vbInformation
End Sub

Public Function GetColumnIndex(ws As Worksheet, headerName As String) As Integer
    Dim cell As Range
    For Each cell In ws.Range("A2: AZ2")
        If Trim(UCase(cell.value)) = Trim(UCase(headerName)) Then
            GetColumnIndex = cell.Column
            Debug.Print "Column found = " & (UCase(cell.value))
            Exit Function
        End If
    Next cell
    GetColumnIndex = -1 ' Not found
End Function

