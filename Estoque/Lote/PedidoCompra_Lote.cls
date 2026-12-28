VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "pc_LoteProdutoVO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvaridProduto As Long 'local copy
Private mvaridLote As String 'local copy
Private mvarQtLoteProduto As Currency 'local copy
Public Property Let QtLoteProduto(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.QtLoteProduto = 5
    mvarQtLoteProduto = vData
End Property


Public Property Get QtLoteProduto() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.QtLoteProduto
    QtLoteProduto = mvarQtLoteProduto
End Property



Public Property Let idLote(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.idLote = 5
    mvaridLote = vData
End Property


Public Property Get idLote() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.idLote
    idLote = mvaridLote
End Property



Public Property Let idProduto(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.idProduto = 5
    mvaridProduto = vData
End Property


Public Property Get idProduto() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.idProduto
    idProduto = mvaridProduto
End Property




