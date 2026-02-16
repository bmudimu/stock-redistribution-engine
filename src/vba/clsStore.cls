VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsStore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents either a sending or receiving store.
Option Explicit

Private pStoreCode As String
Private pRegion As String
Private pProximityGroup As String
Private pPriority As Integer ' Only relevant for receivers
'Private pRequests As Collection ' Of clsRequest
Private pRequests As Object ' Scripting.Dictionary
Private pStockItems As Collection ' Of clsProductItem
Private pGrade As String


Private Sub Class_Initialize()
    Set pRequests = CreateObject("Scripting.Dictionary")
    Set pStockItems = New Collection
End Sub

' === Properties ===
Public Property Get StoreCode() As String
    StoreCode = pStoreCode
End Property
Public Property Let StoreCode(value As String)
    pStoreCode = value
End Property

Public Property Get Region() As String
    Region = pRegion
End Property
Public Property Let Region(value As String)
    pRegion = value
End Property

Public Property Get ProximityGroup() As String
    ProximityGroup = pProximityGroup
End Property
Public Property Let ProximityGroup(value As String)
    pProximityGroup = value
End Property

Public Property Get Priority() As Integer
    Priority = pPriority
End Property
Public Property Let Priority(value As Integer)
    If value < 0 Then Err.Raise 5, "clsStore.Priority", "Property cannot be negative"
    pPriority = value
End Property

'Public Property Get Requests() As Collection
'    Set Requests = pRequests
'End Property
Public Property Get Requests() As Collection
    Dim coll As New Collection
    Dim key As Variant
    For Each key In pRequests.Keys
        coll.Add pRequests(key)
    Next key
    Set Requests = coll
End Property

Public Property Get StockItems() As Collection
    Set StockItems = pStockItems
End Property

' === Methods ===
'Public Sub AddRequest(req As clsRequest)
'    pRequests.Add req
'End Sub
Public Sub AddRequest(req As clsRequest)
    If pRequests.Exists(req.StyleCode) Then
        ' Aggregate quantities for existing requests
        Dim existingReq As clsRequest
        Set existingReq = pRequests(req.StyleCode)
        existingReq.RequestedQty = existingReq.RequestedQty + req.RequestedQty
    Else
        pRequests.Add req.StyleCode, req
    End If
End Sub

Public Sub AddStock(StockItem As clsProductItem)
    pStockItems.Add StockItem
End Sub

Public Property Get Grade() As String
    Grade = pGrade
End Property

Public Property Let Grade(value As String)
    pGrade = value
End Property


' Return available stock qty for a given style
Public Function GetAvailableQtyForStyle(StyleCode As String) As Integer
    Dim item As clsProductItem
    For Each item In pStockItems
        If item.StyleCode = StyleCode Then
            GetAvailableQtyForStyle = item.QtyToSend
            Exit Function
        End If
    Next item
    GetAvailableQtyForStyle = 0
End Function

' True if this store can supply the style
Public Function CanSupplyStyle(StyleCode As String) As Boolean
    CanSupplyStyle = (GetAvailableQtyForStyle(StyleCode) > 0)
End Function

' Returns list of styles this store can supply from a given list
Public Function MatchableStyles(receiverNeeds As Collection) As Collection
    Dim matched As New Collection
    Dim req As clsRequest
    
    If Not receiverNeeds Is Nothing Then
        For Each req In receiverNeeds
            If CanSupplyStyle(req.StyleCode) Then matched.Add req.StyleCode
        Next req
    End If
    
    Set MatchableStyles = matched
End Function

