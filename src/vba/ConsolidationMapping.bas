Attribute VB_Name = "ConsolidationMapping"
Sub ConsolidateStock()
    Dim wsData As Worksheet, wsOutput As Worksheet
    Dim takeStartRow As Long: takeStartRow = 3 ' Assuming headers in row 2
    Dim keyCol As Long: keyCol = 1
    Dim lastRow As Long
    
    Dim consolidationOutput As Variant
    Dim styleDict As Object: Set styleDict = CreateObject("Scripting.Dictionary")
    Dim styleKey As String
    ReDim consolidationOutput(1 To 2000, 1 To 15)
    Dim rowIndex As Long: rowIndex = 1
    Dim outputRow As Long: outputRow = 3 ' Output table can start with headers in row 2
    Dim i As Long
    Dim item As clsStockItem
    
    Dim totalUnallocatedQty As Long
    Dim stylesWithUnallocatedQty As Object
    Set stylesWithUnallocatedQty = CreateObject("Scripting.Dictionary")

    
    Set wsData = ThisWorkbook.Sheets("DATA") ' Sheet with the raw data unallocated
    Set wsOutput = ThisWorkbook.Sheets("PackingSummary") ' Sheet to write the consolidation summary
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    wsOutput.Range("A3").CurrentRegion.Offset(1, 0).ClearContents 'clear old data from the sheet
    lastRow = wsData.Cells(wsData.Rows.Count, keyCol).End(xlUp).Row 'column A should have the key concatenation of style detail
    
    'On Error GoTo CleanUp
    
    'Step 1 Identify unique styles
    For i = takeStartRow To lastRow
        styleKey = wsData.Cells(i, keyCol).value
        If Len(styleKey) > 0 Then
            If Not styleDict.Exists(styleKey) Then styleDict.Add styleKey, True
        End If
    Next i

    ' Step 2: Write headers for Allocation Table
    With wsOutput
        .Cells(2, 1).Resize(1, UBound(consolidationOutput, 2)).value = _
        Array("Style Code", "Style Description", "Colour", "Department", "Range", "SubCategory", _
        "From Store", "Grade", "Sales Qty", "Available Qty", "Send Qty", "To Store", "Grade", "Sales Qty", "Receive Qty")
    End With

    Dim FromStore As Variant, ToStore As Variant
    Dim sendQty As Long, recvQty As Long
    Dim takeList As Collection
    Dim receiveList As Collection
 
    ' Step 3: Distribute take quantities to receivers by style
    For Each s In styleDict.Keys
        Set takeList = New Collection
        Set receiveList = New Collection
        
        'Build take and receive lists for current style key concat
        For i = takeStartRow To lastRow
            If wsData.Cells(i, keyCol).value = s Then
                Set item = New clsStockItem
                item.StoreName = wsData.Cells(i, keyCol + 2).value
                item.storeGrade = wsData.Cells(i, keyCol + 13).value
                item.Department = wsData.Cells(i, keyCol + 3).value
                item.ProductRange = wsData.Cells(i, keyCol + 4).value
                item.SubCategory = wsData.Cells(i, keyCol + 5).value
                item.StyleCode = wsData.Cells(i, keyCol + 6).value
                item.Description = wsData.Cells(i, keyCol + 7).value
                item.Colour = wsData.Cells(i, keyCol + 8).value
                item.SalesQty = Val(wsData.Cells(i, keyCol + 10).value)
                item.AvailableQty = Val(wsData.Cells(i, keyCol + 11).value)
                item.BalanceQty = Val(wsData.Cells(i, keyCol + 24).value)
                item.qty = Val(wsData.Cells(i, keyCol + 16).value)
                item.Priority = GetGradePriority(item.storeGrade)
                
                If IsNumeric(item.qty) And item.qty > 0 Then takeList.Add item

                Set item = New clsStockItem
                item.StoreName = wsData.Cells(i, keyCol + 2).value
                item.storeGrade = wsData.Cells(i, keyCol + 13).value
                item.StyleCode = wsData.Cells(i, keyCol + 6).value
                item.Description = wsData.Cells(i, keyCol + 7).value
                item.Colour = wsData.Cells(i, keyCol + 8).value
                item.SalesQty = Val(wsData.Cells(i, keyCol + 10).value)
                item.qty = Val(wsData.Cells(i, keyCol + 17).value)
                item.Priority = GetGradePriority(item.storeGrade)
                
                If IsNumeric(item.qty) And item.qty > 0 Then receiveList.Add item
                
            End If
        Next i
        
        'sort the lists based on grading
        If takeList.Count = 0 Or receiveList.Count = 0 Then
            Debug.Print "Skipping style " & s & "due to empty take or receive list" & "count=: " & takeList.Count
            GoTo NextStyle
        End If
        
        Set takeList = SortStockItemsByPriority(takeList, True) 'Descending is true to send from bottom stores first
        Set receiveList = SortStockItemsByPriority(receiveList)

        ' Step 3: Allocate take to receive for current style
        Dim allocationSuccess As Boolean
    For Each FromStore In takeList
        Do While FromStore.qty > 0 ' still has stock to send
            allocationSuccess = False
            For Each ToStore In receiveList
                If ToStore.qty > 0 Then
                    sendQty = Application.Min(FromStore.qty, ToStore.qty)
                    
                    ' Create and fill the consolidation output array
                    consolidationOutput(rowIndex, 1) = FromStore.StyleCode
                    consolidationOutput(rowIndex, 2) = FromStore.Description
                    consolidationOutput(rowIndex, 3) = FromStore.Colour
                    consolidationOutput(rowIndex, 4) = FromStore.Department
                    consolidationOutput(rowIndex, 5) = FromStore.ProductRange
                    consolidationOutput(rowIndex, 6) = FromStore.SubCategory
                    consolidationOutput(rowIndex, 7) = FromStore.StoreName
                    consolidationOutput(rowIndex, 8) = FromStore.storeGrade
                    consolidationOutput(rowIndex, 9) = FromStore.SalesQty
                    consolidationOutput(rowIndex, 10) = FromStore.AvailableQty
                    consolidationOutput(rowIndex, 11) = sendQty
                    consolidationOutput(rowIndex, 12) = ToStore.StoreName
                    consolidationOutput(rowIndex, 13) = ToStore.storeGrade
                    consolidationOutput(rowIndex, 14) = ToStore.SalesQty
                    consolidationOutput(rowIndex, 15) = sendQty
                    
                    rowIndex = rowIndex + 1
    
                    ' Update remaining stock
                    FromStore.qty = FromStore.qty - sendQty
                    ToStore.qty = ToStore.qty - sendQty
                    
                    allocationSuccess = True
    
                    Exit For ' move to next fromStore if fully used
                End If
            Next ToStore
            
            If Not allocationSuccess Or FromStore.qty = 0 Then
                Exit Do
            End If
        Loop
    Next FromStore
    ' Check for unallocated in this style
    For Each FromStore In takeList
        If FromStore.qty > 0 Then
            totalUnallocatedQty = totalUnallocatedQty + FromStore.qty
            If Not stylesWithUnallocatedQty.Exists(FromStore.StyleCode) Then
                stylesWithUnallocatedQty.Add FromStore.StyleCode, True
            End If
        End If
    Next FromStore
    
NextStyle:
    
    Next s
    
    ' Write all output to excel sheet at once
    If rowIndex > 1 Then
        wsOutput.Range("A" & outputRow).Resize(rowIndex - 1, UBound(consolidationOutput, 2)).value = consolidationOutput
    End If

    MsgBox "Stock consolidation complete!" & vbNewLine & _
       "Unallocated styles: " & stylesWithUnallocatedQty.Count & vbNewLine & _
       "Total unallocated Qty: " & totalUnallocatedQty, vbInformation

    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub

CleanUp:
    MsgBox "Consolidation failed Something went wrong! ", vbCritical
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Exit Sub
    
End Sub

