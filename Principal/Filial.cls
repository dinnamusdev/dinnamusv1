VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Filial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigoFilial As Integer 'local copy
Private mvarCaixaIntegracao As Integer 'local copy
Private mvarLojaIntegracao As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarCodigoLoja As Integer 'local copy
Private mvarNomeFilial As String 'local copy
Public Property Let NomeFilial(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeFilial = 5
    mvarNomeFilial = vData
End Property


Public Property Get NomeFilial() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeFilial
    NomeFilial = mvarNomeFilial
End Property



Public Property Let CODIGOLOJA(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoLoja = 5
    mvarCodigoLoja = vData
End Property


Public Property Get CODIGOLOJA() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoLoja
    CODIGOLOJA = mvarCodigoLoja
End Property



Public Property Let LojaIntegracao(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.LojaIntegracao = 5
    mvarLojaIntegracao = vData
End Property


Public Property Get LojaIntegracao() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.LojaIntegracao
    LojaIntegracao = mvarLojaIntegracao
End Property



Public Property Let CaixaIntegracao(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CaixaIntegracao = 5
    mvarCaixaIntegracao = vData
End Property


Public Property Get CaixaIntegracao() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CaixaIntegracao
    CaixaIntegracao = mvarCaixaIntegracao
End Property



Public Property Let CodigoFilial(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoFilial = 5
    mvarCodigoFilial = vData
End Property


Public Property Get CodigoFilial() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoFilial
    CodigoFilial = mvarCodigoFilial
End Property



