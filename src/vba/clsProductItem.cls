VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsProductItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private pStyleCode As String
Private pFromStore As String
Private pDepartment As String
Private pCategory As String
Private pProductRange As String
Private pSubCategory As String
Private pDescription As String
Private pColour As String
Private pSalesQty As Long
Private pQtyAvailable As Long
Private pQtyToSend As Long

Private Sub Class_Initialize()
    'String properties
    pStyleCode = ""
    pFromStore = ""
    pDepartment = ""
    pCategory = ""
    pProductRange = ""
    pSubCategory = ""
    pDescription = ""
    pColour = ""
    
    'Numeric properties
    pSalesQty = 0
    pQtyAvailable = 0
    pQtyToSend = 0
End Sub

' === Properties ===
Public Property Get StyleCode() As String
    StyleCode = pStyleCode
End Property
Public Property Let StyleCode(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.StyleCode", "StyleCode cannot be empty"
    pStyleCode = value
End Property

Public Property Get QtyAvailable() As Long
    QtyAvailable = pQtyAvailable
End Property
Public Property Let QtyAvailable(value As Long)
        
    If value < 0 Then
        Err.Raise 5, "clsProductItem.QtyAvailable", "Quantity cannot be negative"
        ElseIf value < pQtyToSend Then
            Err.Raise 5, "clsProductItem.QtyAvailable", "QtyAvailable (" & value & ") cannot be less than QtyToSend (" & pQtyToSend & ")"
        End If
        
    pQtyAvailable = value
End Property
Public Property Get FromStore() As String
    FromStore = pFromStore
End Property
Public Property Let FromStore(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.FromStore", "Store cannot be empty"
    pFromStore = value
End Property

Public Property Get Department() As String
    Department = pDepartment
End Property
Public Property Let Department(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.Department", "Department cannot be empty"
    pDepartment = value
End Property

Public Property Get Category() As String
    Category = pCategory
End Property
Public Property Let Category(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.Category", "Category cannot be empty"
    pCategory = value
End Property

Public Property Get SubCategory() As String
    SubCategory = pSubCategory
End Property
Public Property Let SubCategory(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.StyleCode", "StyleCode cannot be empty"
    pSubCategory = value
End Property

Public Property Get ProductRange() As String
    ProductRange = pProductRange
End Property
Public Property Let ProductRange(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.ProductRange", "StyleCode cannot be empty"
    pProductRange = value
End Property

Public Property Get Description() As String
    Description = pDescription
End Property
Public Property Let Description(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.Description", "Description cannot be empty"
    pDescription = value
End Property

Public Property Get Colour() As String
    Colour = pColour
End Property
Public Property Let Colour(value As String)
    If Trim(value) = "" Then Err.Raise 5, "clsProductItem.Colour", "Colour cannot be empty"
    pColour = value
End Property

Public Property Get SalesQty() As Long
    SalesQty = pSalesQty
End Property
Public Property Let SalesQty(value As Long)
    If value < 0 Then Err.Raise 5, "clsProductItem.SalesQty", "Quantity cannot be negative"
    pSalesQty = value
End Property
Public Property Get QtyToSend() As Long
    QtyToSend = pQtyToSend
End Property
Public Property Let QtyToSend(value As Long)
    
    If value < 0 Then
        Err.Raise 5, "clsProductItem.QtyToSend", "Quantity cannot be negative"
        ElseIf value > pQtyAvailable Then
            Err.Raise 5, "clsProductItem.QtyToSend", "QtyToSend exceeds QtyAvailable (" & pQtyAvailable & ")"
        End If
            
    pQtyToSend = value
End Property
