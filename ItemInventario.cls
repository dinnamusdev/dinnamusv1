VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ItemInventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigoInventario As Long 'local copy
Private mvarCodigo As Long 'local copy
Private mvarDescricao As String 'local copy
Private mvarCodigoBarra As String 'local copy
Private mvarCor As String 'local copy
Private mvarTam As String 'local copy
Private mvarComputador As Integer 'local copy
Private mvarQt As Currency 'local copy
Private mvarLoja As Integer 'local copy
Public Property Let loja(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Loja = 5
    mvarLoja = vData
End Property


Public Property Get loja() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Loja
    loja = mvarLoja
End Property



Public Property Let qt(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Qt = 5
    mvarQt = vData
End Property


Public Property Get qt() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Qt
    qt = mvarQt
End Property



Public Property Let computador(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Computador = 5
    mvarComputador = vData
End Property


Public Property Get computador() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Computador
    computador = mvarComputador
End Property



Public Property Let Tam(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Tam = 5
    mvarTam = vData
End Property


Public Property Get Tam() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Tam
    Tam = mvarTam
End Property



Public Property Let COR(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Cor = 5
    mvarCor = vData
End Property


Public Property Get COR() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Cor
    COR = mvarCor
End Property



Public Property Let CodigoBarra(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoBarra = 5
    mvarCodigoBarra = vData
End Property


Public Property Get CodigoBarra() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoBarra
    CodigoBarra = mvarCodigoBarra
End Property



Public Property Let descricao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Descricao = 5
    mvarDescricao = vData
End Property


Public Property Get descricao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Descricao
    descricao = mvarDescricao
End Property



Public Property Let codigo(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigo = 5
    mvarCodigo = vData
End Property


Public Property Get codigo() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigo
    codigo = mvarCodigo
End Property



Public Property Let CodigoInventario(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoInventario = 5
    mvarCodigoInventario = vData
End Property


Public Property Get CodigoInventario() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoInventario
    CodigoInventario = mvarCodigoInventario
End Property



