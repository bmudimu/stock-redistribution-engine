VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAllocator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Orchestrates the logic using all other classes.
'KEY METHODS:
'LoadStoresAndRequests(): Populate all stores with their respective available stock and receiver requests.

'AllocateStock(): Main orchestration method : drives the allocation logic using fairness, thresholds, and batching logic.

'ApplyFairnessCheck(): Returns the maximum qty this receiver is allowed to receive fairly.

'ShouldAllowDepletion(senderQty As Integer, receiverNeed As Integer, _
 hasOtherHighPriorityReceivers As Boolean) As Boolean: Decides if a full depletion (even if < MinTransferQty) is allowed.
 
'GetBestSender(toStore As clsStore, allSenders As Collection) As clsStore : Select the best sending store for this receiver based on: _
  style coverage, Region/proximity, available stock

'GeneratePackingSummary(): Organize allocations by [FromStore ? ToStore] and list all styles + quantities for each shipment group.


'Flow in Practice:

'Load all data into clsStore objects (stock + requests)
'Instantiate clsAllocator, pass in all stores
'Call AllocateStock(), which:
'Loops through receiver stores
'Matches sender stores
'Allocates based on logic tree
'Creates clsAllocation records
'Output allocation summary + packing slips

'LoadStoresAndRequests
'    Print
'AllocateStock
'    +-- GetBestSender
'    +-- ApplyFairnessCheck
'    +-- ShouldAllowDepletion
'    +-- RecordAllocation
'    +-- AdjustStockLevels
'    Print
'GeneratePackingSummary


Option Explicit

' === Class-level variables ===
Private pStores As Collection ' Collection of clsStore
Private pAllocations As Collection ' Collection of clsAllocation
Private pSettings As Dictionary ' Optional global settings (e.g., min qty, round units)

' === Initialization ===
Private Sub Class_Initialize()
    Set pStores = New Collection
    Set pAllocations = New Collection
    Set pSettings = New Dictionary
    Set pSettings = CreateObject("Scripting.Dictionary")
    
    pSettings.Add "MinTransferQty", 2
    pSettings.Add "RoundToUnit", 1

End Sub

' Load stock and request data into Store objects
Public Sub LoadStoresAndRequests()
    Dim wsStock As Worksheet, wsReq As Worksheet
    Dim lastRow As Long, i As Long
    Dim storeDict As Object
    Dim storeKey As String
    Dim st As clsStore
    Dim si As clsProductItem
    Dim rq As clsRequest
    
    Dim colStoreCode As Integer
    Dim colStyleCode As Integer
    Dim colQtyAvailable As Integer
    Dim colQtyToSend As Integer
    Dim colRegion As Integer
    Dim colArea As Integer
    Dim colGrade As Integer
    Dim colDept As Integer
    Dim colProdRng As Integer
    Dim colSubCategory As Integer
    Dim colColor As Integer
    Dim colDescription As Integer
    Dim colSalesQty As Integer
    Dim colReceive As Integer
    Dim startTime As Variant
    
    startTime = Timer
    
    Set storeDict = CreateObject("Scripting.Dictionary")
    Set wsStock = ThisWorkbook.Sheets("Data")
    Set wsReq = ThisWorkbook.Sheets("Data")
    
'    Dim stockData As Variant
'    stockData = wsStock.Range("A3", wsStock.Cells(lastRow, wsStock.UsedRange.Columns.Count)).value
'
'    For i = 1 To UBound(stockData, 1)
'        storeKey = stockData(i, colStoreCode)
'    Next i
        

    colStoreCode = GetColumnIndex(wsStock, "Location")
    colStyleCode = GetColumnIndex(wsStock, "StyleKey")
    colQtyAvailable = GetColumnIndex(wsStock, "AvailableQty")
    colRegion = GetColumnIndex(wsStock, "Region")
    colArea = GetColumnIndex(wsStock, "Area")
    colDept = GetColumnIndex(wsStock, "Department")
    colProdRng = GetColumnIndex(wsStock, "Category")
    colSubCategory = GetColumnIndex(wsStock, "Gender")
    colColor = GetColumnIndex(wsStock, "Colour")
    colDescription = GetColumnIndex(wsStock, "Style")
    colSalesQty = GetColumnIndex(wsStock, "SalesQty")
    colGrade = GetColumnIndex(wsStock, "storeGrade")
    colQtyToSend = GetColumnIndex(wsStock, "Take")
    colReceive = GetColumnIndex(wsStock, "Receive")

    ' --- Load Stock ---
    Dim storeCol As Long: storeCol = 3
    Dim stockStartRow As Long: stockStartRow = 3 ' Assuming headers in row 2
    
    lastRow = wsStock.Cells(wsStock.Rows.Count, "A").End(xlUp).Row
    
    For i = stockStartRow To lastRow
        storeKey = wsStock.Cells(i, colStoreCode).value
        If Not storeDict.Exists(storeKey) Then
            Set st = New clsStore
            st.StoreCode = storeKey
            st.Region = wsStock.Cells(i, colRegion).value
            st.Grade = CStr(wsStock.Cells(i, colGrade).value)
            st.Priority = CalculateStorePriority(st.Grade)
            st.ProximityGroup = wsStock.Cells(i, colArea).value
            
            storeDict.Add storeKey, st
        End If
        
        Set si = New clsProductItem
        si.FromStore = storeKey
        si.StyleCode = wsStock.Cells(i, colStyleCode).value
        si.QtyAvailable = wsStock.Cells(i, colQtyAvailable).value
        si.QtyToSend = wsStock.Cells(i, colQtyToSend).value
        si.SalesQty = wsStock.Cells(i, colSalesQty).value
        si.Department = wsStock.Cells(i, colDept).value
        si.SubCategory = wsStock.Cells(i, colSubCategory).value
        si.ProductRange = wsStock.Cells(i, colProdRng).value
        si.Description = wsStock.Cells(i, colDescription).value
        si.Colour = wsStock.Cells(i, colColor).value
        
        
        storeDict(storeKey).AddStock si
        
        Set rq = New clsRequest
        rq.StyleCode = wsStock.Cells(i, colStyleCode).value
        rq.RequestedQty = wsStock.Cells(i, colReceive).value
        
        If rq.RequestedQty > 0 Then storeDict(storeKey).AddRequest rq

    Next i

    ' --- Store Final List ---
    Dim key As Variant
    For Each key In storeDict.Keys
        pStores.Add storeDict(key)
    Next key
    Debug.Print "Loading took " & Timer - startTime
    
    Dim stro As clsStore
    For Each stro In pStores
    Debug.Print "==============================CHECK STOCK & REQUESTS==================================="
    Debug.Print "TO STORE: " & stro.StoreCode & " | Requests: " & stro.Requests.Count
Next stro
End Sub

'Load worksheet table into object array only once and use in memory

Private Sub LoadStockData()
    Dim stockData As Variant, i As Long
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Data")
    Dim lastRow As Long: lastRow = GetLastDataRow(ws)
    
    stockData = ws.Range("A2:Z" & lastRow).value ' Adjust range
    
    For i = 1 To UBound(stockData, 1)
        On Error Resume Next
        ProcessStockRow stockData, i
        If Err.Number <> 0 Then
            LogError "Row " & i + 1 & ": " & Err.Description
            Err.Clear
        End If
    Next i
End Sub

Private Sub ProcessStockRow(data As Variant, rowIndex As Long, storeDict As Object, wsRowNumber As Long)
    On Error GoTo ErrorHandler
    Dim storeKey As String
    Dim st As clsStore
    Dim si As clsProductItem
    Dim rq As clsRequest
    Dim receiveQty As Long
    
    ' 1. Extract and Validate Store Key
    storeKey = Trim$(data(rowIndex, colStoreCode))
    If storeKey = "" Then
        Err.Raise vbObjectError + 1001, "ProcessStockRow", "Empty StoreCode in worksheet row " & wsRowNumber
    End If
    
    ' 2. Get/Create Store Object
    If Not storeDict.Exists(storeKey) Then
        Set st = CreateNewStore(data, rowIndex, wsRowNumber)
        storeDict.Add storeKey, st
    Else
        Set st = storeDict(storeKey)
    End If
    
    ' 3. Create and Validate Stock Item
    Set si = CreateStockItem(data, rowIndex, wsRowNumber)
    st.AddStock si
    
    ' 4. Process Request if Applicable
    receiveQty = SafeCLng(data(rowIndex, colReceive), "ReceiveQty", wsRowNumber)
    If receiveQty > 0 Then
        Set rq = New clsRequest
        rq.StyleCode = si.StyleCode
        rq.RequestedQty = receiveQty
        st.AddRequest rq
    End If
    
    Exit Sub

ErrorHandler:
    LogError "Row " & wsRowNumber & " | " & Err.Source & " | " & Err.Description
    Resume Next
End Sub

Private Function CreateNewStore(data As Variant, rowIndex As Long, wsRow As Long) As clsStore
    On Error GoTo StoreError
    Dim st As New clsStore
    
    With st
        .StoreCode = Trim$(data(rowIndex, colStoreCode))
        .Region = SafeString(data(rowIndex, colRegion), "Region", wsRow)
        .Grade = SafeString(data(rowIndex, colGrade), "Grade", wsRow)
        .Priority = CalculateStorePriority(.Grade)
        .ProximityGroup = SafeString(data(rowIndex, colArea), "Area", wsRow)
    End With
    
    Set CreateNewStore = st
    Exit Function

StoreError:
    Err.Raise vbObjectError + 1002, "CreateNewStore", "Error creating store: " & Err.Description
End Function

Private Function CreateStockItem(data As Variant, rowIndex As Long, wsRow As Long) As clsProductItem
    On Error GoTo StockError
    Dim si As New clsProductItem
    
    With si
        .StyleCode = SafeString(data(rowIndex, colStyleCode), "StyleCode", wsRow)
        .QtyAvailable = SafeCLng(data(rowIndex, colQtyAvailable), "QtyAvailable", wsRow)
        .QtyToSend = SafeCLng(data(rowIndex, colQtyToSend), "QtyToSend", wsRow)
        .SalesQty = SafeCLng(data(rowIndex, colSalesQty), "SalesQty", wsRow)
        .Department = SafeString(data(rowIndex, colDept), "Department", wsRow)
        .SubCategory = SafeString(data(rowIndex, colSubCategory), "SubCategory", wsRow)
        .ProductRange = SafeString(data(rowIndex, colProdRng), "ProductRange", wsRow)
        .Description = SafeString(data(rowIndex, colDescription), "Description", wsRow)
        .Colour = SafeString(data(rowIndex, colColor), "Colour", wsRow)
    End With
    
    Set CreateStockItem = si
    Exit Function

StockError:
    Err.Raise vbObjectError + 1003, "CreateStockItem", "Error creating stock item: " & Err.Description
End Function

' Main allocation loop
Public Sub AllocateStock()
    Dim ToStore As clsStore
    Dim FromStore As clsStore
    Dim req As clsRequest
    Dim Stock As clsProductItem
    Dim bestSender As clsStore
    Dim allocationQty As Integer
    Dim totalAvailable As Integer
    Dim totalDemand As Integer
    Dim fairShare As Integer
    Dim startTime As Variant
    
    startTime = Timer
    
    For Each ToStore In pStores
        ' Only process stores with requests
        If ToStore.Requests.Count > 0 Then
            For Each req In ToStore.Requests
                If req.RemainingQty <= 0 Then GoTo NextRequest
                
                ' Calculate global availability and demand for fairness
                totalAvailable = GetTotalAvailableForStyle(req.StyleCode)
                totalDemand = GetTotalDemandForStyle(req.StyleCode, ToStore.Priority)
                fairShare = ApplyFairnessCheck(req, totalAvailable, totalDemand)

                ' Find best sender for this style/request
                Set bestSender = GetBestSender(ToStore, pStores)
                If bestSender Is Nothing Then GoTo NextRequest
                
                ' Look for stock in bestSender
                For Each Stock In bestSender.StockItems
                    If Stock.StyleCode = req.StyleCode Then
                        ' Determine how much to allocate
                        If Stock.QtyToSend < pSettings("MinTransferQty") Then
                            If ShouldAllowDepletion(Stock.QtyToSend, req.RemainingQty, False) Then
                                allocationQty = Stock.QtyToSend
                            Else
                                GoTo NextRequest
                            End If
                        ElseIf req.RemainingQty < pSettings("MinTransferQty") Then
                            If Stock.QtyToSend >= pSettings("MinTransferQty") Then
                                allocationQty = pSettings("MinTransferQty")
                            Else
                                GoTo NextRequest
                            End If
                        Else
                            allocationQty = WorksheetFunction.Min(Stock.QtyToSend, req.RemainingQty, fairShare)
                        End If

                        ' Optional: Apply rounding (e.g., RoundToUnit)
                        If pSettings("RoundToUnit") > 1 Then
                            allocationQty = allocationQty - (allocationQty Mod pSettings("RoundToUnit"))
                        End If
                        
                        If allocationQty <= 0 Then GoTo NextRequest

                        ' Create allocation
                        Call RecordAllocation(bestSender, Stock, ToStore, req, allocationQty)
                        
                        ' Adjust quantities
                        Call AdjustStockLevels(bestSender, req.StyleCode, allocationQty)
                        req.AllocatedQty = req.AllocatedQty + allocationQty
                        
                        Exit For ' Style found and allocated from one sender
                    End If
                    Debug.Print "Allocated Style : " & Stock.StyleCode
                    Debug.Print "Allocating one style took " & Timer - startTime
                Next Stock
NextRequest:
            Next req
        End If
        Debug.Print "Finished with store: " & ToStore.StoreCode
    Next ToStore


End Sub

' Returns fair share qty for this request
Public Function ApplyFairnessCheck(Request As clsRequest, totalAvailable As Integer, totalDemand As Integer) As Integer
    Dim fairShare As Double

    If totalDemand = 0 Then
        ApplyFairnessCheck = Request.RemainingQty ' No competition � give what they need
        Exit Function
    End If

    fairShare = totalAvailable * (Request.RemainingQty / totalDemand)

    ' Round down to nearest whole unit
    ApplyFairnessCheck = Int(fairShare)

End Function

' Returns True if stock can be depleted (even if < MinTransferQty)
Public Function ShouldAllowDepletion(senderQty As Integer, receiverNeed As Integer, hasOtherHighPriorityReceivers As Boolean) As Boolean
    If senderQty <= 0 Then
        ShouldAllowDepletion = False
        Exit Function
    End If

    If senderQty <= receiverNeed And Not hasOtherHighPriorityReceivers Then
        ShouldAllowDepletion = True
    Else
        ShouldAllowDepletion = False
    End If

End Function

' Picks the best sending store for this receiver
Public Function GetBestSender(ToStore As clsStore, allSenders As Collection) As clsStore
    Dim sender As clsStore
    Dim bestMatch As clsStore
    Dim matchCount As Integer
    Dim maxMatchCount As Integer
    Dim req As clsRequest
    Dim Stock As clsProductItem
    Dim styleMatched As Boolean
    
    maxMatchCount = 0

    For Each sender In allSenders
        If sender.StoreCode <> ToStore.StoreCode Then
            matchCount = 0
            
            ' Check how many of toStore's requested styles this sender can supply
            For Each req In ToStore.Requests
                styleMatched = False
                For Each Stock In sender.StockItems
                    If Stock.StyleCode = req.StyleCode And Stock.QtyToSend > 0 And req.RemainingQty > 0 Then
                        styleMatched = True
                        Exit For
                    End If
                Next Stock
                If styleMatched Then matchCount = matchCount + 1
            Next req
            
            ' Optional: add region match bonus here
            ' If sender.Region = toStore.Region Then matchCount = matchCount + 0.5
            
            If matchCount > maxMatchCount Then
                Set bestMatch = sender
                maxMatchCount = matchCount
            End If
        End If
    Next sender

    Set GetBestSender = bestMatch

End Function

' Outputs allocations grouped by [FromStore ? ToStore]
Public Sub GeneratePackingSummary()
    Dim alloc As clsAllocation
    Dim packingDict As Object
    Dim key As String
    Dim msg As Variant
    Dim ws As Worksheet
    Dim r As Long, rowIndex As Long
    Dim consolidationOutput As Variant
    ReDim consolidationOutput(1 To 2000, 1 To 15)
    Dim startTime As Variant
    
    startTime = Timer

    Set packingDict = CreateObject("Scripting.Dictionary")
    
    ' Group allocations by FromStore ? ToStore
    For Each alloc In pAllocations
        key = alloc.FromStore.StoreCode & "?" & alloc.ToStore.StoreCode
        msg = " - " & alloc.Stock.StyleCode & ": " & alloc.QtyAllocated & " units"
        
        If Not packingDict.Exists(key) Then
            packingDict.Add key, New Collection
        End If
        packingDict(key).Add msg
    Next alloc
    
    ' Print to Immediate Window
    Debug.Print "=== Packing Summary ==="
    Dim groupKey As Variant
    For Each groupKey In packingDict.Keys
        Debug.Print groupKey
        For Each msg In packingDict(groupKey)
            Debug.Print msg
        Next msg
        Debug.Print ""
    Next groupKey

    ' Optional: Write to worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("PackingSummary")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add
        ws.Name = "PackingSummary"
    Else
        ws.Cells.ClearContents
    End If
    On Error GoTo 0
        
    With ws
        .Cells(1, 1).Resize(1, 15).value = _
        Array("Style Code", "Style Description", "Colour", "Department", "Range", "SubCategory", _
        "From Store", "Grade", "Sales Qty", "Available Qty", "Send Qty", "To Store", "Grade", "Sales Qty", "Receive Qty")
    End With

    rowIndex = 2
    For Each alloc In pAllocations
        consolidationOutput(rowIndex, 1) = alloc.Stock.StyleCode
        consolidationOutput(rowIndex, 2) = alloc.Stock.Description
        consolidationOutput(rowIndex, 3) = alloc.Stock.Colour
        consolidationOutput(rowIndex, 4) = alloc.Stock.Department
        consolidationOutput(rowIndex, 5) = alloc.Stock.ProductRange
        consolidationOutput(rowIndex, 6) = alloc.Stock.SubCategory
        consolidationOutput(rowIndex, 7) = alloc.FromStore.StoreCode
        consolidationOutput(rowIndex, 8) = alloc.FromStore.Grade
        consolidationOutput(rowIndex, 9) = alloc.Stock.SalesQty
        consolidationOutput(rowIndex, 10) = alloc.Stock.QtyAvailable
        consolidationOutput(rowIndex, 11) = alloc.QtyAllocated
        consolidationOutput(rowIndex, 12) = alloc.ToStore.StoreCode
        consolidationOutput(rowIndex, 13) = alloc.ToStore.Grade
        consolidationOutput(rowIndex, 14) = alloc.Stock.SalesQty
        consolidationOutput(rowIndex, 15) = alloc.QtyAllocated
    rowIndex = rowIndex + 1
    Next alloc
    
    ' Write all output to excel sheet at once
    If rowIndex > 2 Then
        ws.Range("A" & 2).Resize(rowIndex - 1, UBound(consolidationOutput, 2)).value = consolidationOutput
    End If
    'Debug.Print "Packing summary took " & Timer - startTime

End Sub

' Returns total available qty across all stores for a given style
Public Function GetTotalAvailableForStyle(StyleCode As String) As Integer
    Dim st As clsStore
    Dim total As Integer
    total = 0
    
    For Each st In pStores
        total = total + st.GetAvailableQtyForStyle(StyleCode)
    Next st
    
    GetTotalAvailableForStyle = total

End Function

' Returns total demand across all receivers for a given style and priority
Public Function GetTotalDemandForStyle(StyleCode As String, priorityLevel As Integer) As Integer
    Dim st As clsStore
    Dim req As clsRequest
    Dim total As Integer
    total = 0

    For Each st In pStores
        If st.Priority <= priorityLevel Then
            For Each req In st.Requests
                If req.StyleCode = StyleCode Then
                    total = total + req.RemainingQty
                End If
            Next req
        End If
            
    Next st
    
    GetTotalDemandForStyle = total

End Function

' Creates a new allocation and updates internal collection
Public Sub RecordAllocation(froStore As clsStore, itemStock As clsProductItem, ToStore As clsStore, req As clsRequest, qty As Integer, Optional IsFullDepletion As Boolean = False)
    Dim alloc As clsAllocation
    Dim startTime As Variant
    
    If req Is Nothing Then Exit Sub
    
    startTime = Timer
    Set alloc = New clsAllocation
    
    Set alloc.FromStore = froStore
    Set alloc.Stock = itemStock
    Set alloc.ToStore = ToStore
    Set alloc.Request = req
    alloc.QtyAllocated = qty
    alloc.IsFullDepletion = IsFullDepletion
    alloc.IsGroupedShipment = True ' Default to true; update if needed later

    pAllocations.Add alloc

End Sub

' Updates sender stock level after allocation
Public Sub AdjustStockLevels(sender As clsStore, StyleCode As String, QtyAllocated As Integer)
    Dim Stock As clsProductItem
    For Each Stock In sender.StockItems
        If Stock.StyleCode = StyleCode Then
            Stock.QtyToSend = Stock.QtyToSend - QtyAllocated
            Exit For
        End If
    Next Stock

End Sub

' Expose allocations if needed
Public Property Get Allocations() As Collection
    Set Allocations = pAllocations
End Property

Private Function CalculateStorePriority(storeGrade As String) As Integer
    Select Case UCase(Trim(storeGrade))
        Case "AA"
            CalculateStorePriority = 1
        Case "A"
            CalculateStorePriority = 1
        Case "B"
            CalculateStorePriority = 2
        Case "C"
            CalculateStorePriority = 3
        Case Else
            CalculateStorePriority = 3 ' default to low
    End Select
End Function
' Validation Functions ----------------------------------------------

Private Function SafeString(value As Variant, fieldName As String, wsRow As Long) As String
    If IsEmpty(value) Or IsNull(value) Then
        SafeString = ""
    Else
        SafeString = Trim$(CStr(value))
    End If
End Function

Private Function SafeCLng(value As Variant, fieldName As String, wsRow As Long) As Long
    If IsNumeric(value) Then
        SafeCLng = CLng(value)
        If SafeCLng < 0 Then
            Err.Raise vbObjectError + 1004, "SafeCLng", _
                "Negative value in " & fieldName & " (row " & wsRow & ")"
        End If
    Else
        Err.Raise vbObjectError + 1005, "SafeCLng", _
            "Invalid numeric value in " & fieldName & " (row " & wsRow & ")"
    End If
End Function

Private Sub LogError(message As String)
    Debug.Print "ERROR: " & message
    ' Example: Write to error worksheet
    ' ThisWorkbook.Sheets("Errors").Cells(Rows.Count, 1).End(xlUp).Offset(1) = message
End Sub
