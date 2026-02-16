VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAllocation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents a confirmed allocation (from ? to for a style).
Option Explicit

Private pFromStore As clsStore
Private pToStore As clsStore
Private pStockItem As clsProductItem
Private pRequest As clsRequest
Private pQtyAllocated As Long
Private pIsFullDepletion As Boolean
Private pIsGroupedShipment As Boolean
Private Sub Class_Initialize()
    Set pFromStore = Nothing
    Set pToStore = Nothing
    Set pStockItem = Nothing
    Set pRequest = Nothing
    pQtyAllocated = 0
    pIsFullDepletion = False
    pIsGroupedShipment = False
End Sub
' === Properties ===
Public Property Get FromStore() As clsStore
    Set FromStore = pFromStore
End Property
Public Property Set FromStore(value As clsStore)
    If value Is Nothing Then Err.Raise 91, "clsAllocation.FromStore", "FromStore cannot be Nothing"
    Set pFromStore = value
End Property

Public Property Get ToStore() As clsStore
    Set ToStore = pToStore
End Property
Public Property Set ToStore(value As clsStore)
    If value Is Nothing Then Err.Raise 91, "clsAllocation.ToStore", "ToStore cannot be Nothing"
    Set pToStore = value
End Property

Public Property Get StockItem() As clsProductItem
    Set StockItem = pStockItem
End Property
Public Property Set StockItem(value As clsProductItem)
    If value Is Nothing Then Err.Raise 91, "clsAllocation.StockItem", "Stock cannot be Nothing"
    Set pStockItem = value
End Property
Public Property Get Request() As clsRequest
    Set Request = pRequest
End Property
Public Property Set Request(value As clsRequest)
    If value Is Nothing Then Err.Raise 91, "clsAllocation.Request", "Request cannot be Nothing"
    Set pRequest = value
End Property

Public Property Get QtyAllocated() As Long
    QtyAllocated = pQtyAllocated
End Property
Public Property Let QtyAllocated(value As Long)
    If value < 0 Then Err.Raise 5, "clsAllocation.QtyAllocated", "Quantity cannot be negative"
    pQtyAllocated = value
End Property

Public Property Get IsFullDepletion() As Boolean
    IsFullDepletion = pIsFullDepletion
End Property
Public Property Let IsFullDepletion(value As Boolean)
    pIsFullDepletion = value
End Property

Public Property Get IsGroupedShipment() As Boolean
    IsGroupedShipment = pIsGroupedShipment
End Property
Public Property Let IsGroupedShipment(value As Boolean)
    pIsGroupedShipment = value
End Property

