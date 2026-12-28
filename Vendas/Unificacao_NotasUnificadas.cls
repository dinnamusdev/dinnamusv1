VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Unificacao_NotasUnificadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigoNota As Long 'local copy
Private mvarVendedor As String 'local copy
Private mvarValorBruto As Currency 'local copy
Private mvarDesconto As Currency 'local copy
Private mvarValorLiquido As Currency 'local copy
Public Property Let ValorLiquido(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorLiquido = 5
    mvarValorLiquido = vData
End Property


Public Property Get ValorLiquido() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorLiquido
    ValorLiquido = mvarValorLiquido
End Property



Public Property Let Desconto(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Desconto = 5
    mvarDesconto = vData
End Property


Public Property Get Desconto() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Desconto
    Desconto = mvarDesconto
End Property



Public Property Let ValorBruto(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorBruto = 5
    mvarValorBruto = vData
End Property


Public Property Get ValorBruto() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorBruto
    ValorBruto = mvarValorBruto
End Property



Public Property Let Vendedor(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Vendedor = 5
    mvarVendedor = vData
End Property


Public Property Get Vendedor() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Vendedor
    Vendedor = mvarVendedor
End Property



Public Property Let CodigoNota(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoNota = 5
    mvarCodigoNota = vData
End Property


Public Property Get CodigoNota() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoNota
    CodigoNota = mvarCodigoNota
End Property



