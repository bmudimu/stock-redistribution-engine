VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "tem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents available stock of a style in a sender store.
Option Explicit
Public qty As Long
Public AvailableQty As Long
Public BalanceQty As Long
Public Priority As Long


Private pQtyAvailable As Integer
Private pGrade As String
Private pFromStore As String


' === Properties ===
Public Property Get StyleCode() As String
    StyleCode = pStyleCode
End Property
Public Property Let StyleCode(value As String)
    pStyleCode = value
End Property

Public Property Get QtyAvailable() As Integer
    QtyAvailable = pQtyAvailable
End Property
Public Property Let QtyAvailable(value As Integer)
    pQtyAvailable = value
End Property

Public Property Get Grade() As String
    Grade = pGrade
End Property
Public Property Let Grade(value As String)
    pGrade = value
End Property

Public Property Get FromStore() As String
    FromStore = pFromStore
End Property
Public Property Let FromStore(value As String)
    pFromStore = value
End Property


