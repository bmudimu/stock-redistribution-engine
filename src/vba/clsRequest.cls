VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRequest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents a receiver's request for a style
Option Explicit

Private pStyleCode As String
Private pRequestedQty As Long
Private pAllocatedQty As Long
Private Sub Class_Initialize()
    pRequestedQty = 0
    pAllocatedQty = 0
    pStyleCode = ""
End Sub

' === Properties ===
Public Property Get StyleCode() As String
    StyleCode = pStyleCode
End Property
Public Property Let StyleCode(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsRequest.StyleCode", "Style required"
    pStyleCode = value
End Property

Public Property Get RequestedQty() As Long
    RequestedQty = pRequestedQty
End Property
Public Property Let RequestedQty(value As Long)
    pRequestedQty = value
End Property

Public Property Get AllocatedQty() As Long
    AllocatedQty = pAllocatedQty
End Property
Public Property Let AllocatedQty(value As Long)
    pAllocatedQty = value
End Property

Public Property Get RemainingQty() As Long
    RemainingQty = pRequestedQty - pAllocatedQty
End Property

' === Method ===
Public Function CanBeAllocated(qty As Long) As Boolean
    If qty <= 0 Then Err.Raise 5, "clsRequest.CanBeAllocated", "qty must be positive"
    CanBeAllocated = (RemainingQty >= qty)
End Function

' True if the request still needs stock
Public Function IsOpen() As Boolean
    IsOpen = (RemainingQty > 0)
End Function


