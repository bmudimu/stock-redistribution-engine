VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsStockItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents available stock of a style in a sender store.
Option Explicit
Public StoreName As String
Public storeGrade As String
Public Department As String
Public Category As String
Public ProductRange As String
Public SubCategory As String
Public StyleCode As String
Public Description As String
Public Colour As String
Public SalesQty As Long
Public qty As Long
Public AvailableQty As Long
Public BalanceQty As Long
Public Priority As Long


