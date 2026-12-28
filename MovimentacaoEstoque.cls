VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MovimentacaoEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"Filial"
'local variable(s) to hold property value(s)
Private mvarCodigo As Double 'local copy
'local variable(s) to hold property value(s)
Private mvarData As Date 'local copy
Private mvarCodigoTipoMovimentacao As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarNomeMovimentacao As String 'local copy
Private mvarTipoMovimentacao As String 'local copy
'local variable(s) to hold property value(s)
Private mvarLoja As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarFilial As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarOBS As String 'local copy
Public Property Let obs(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.OBS = 5
    mvarOBS = vData
End Property


Public Property Get obs() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.OBS
    obs = mvarOBS
End Property



Public Property Let Filial(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Filial = 5
    mvarFilial = vData
End Property


Public Property Get Filial() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Filial
    Filial = mvarFilial
End Property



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



Public Property Let TipoMovimentacao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoMovimentacao = 5
    mvarTipoMovimentacao = vData
End Property


Public Property Get TipoMovimentacao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoMovimentacao
    TipoMovimentacao = mvarTipoMovimentacao
End Property



Public Property Let NomeMovimentacao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeMovimentacao = 5
    mvarNomeMovimentacao = vData
End Property


Public Property Get NomeMovimentacao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeMovimentacao
    NomeMovimentacao = mvarNomeMovimentacao
End Property



Public Property Let CodigoTipoMovimentacao(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoTipoMovimentacao = 5
    mvarCodigoTipoMovimentacao = vData
End Property


Public Property Get CodigoTipoMovimentacao() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoTipoMovimentacao
    CodigoTipoMovimentacao = mvarCodigoTipoMovimentacao
End Property



Public Property Let Data(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Data = 5
    mvarData = vData
End Property


Public Property Get Data() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Data
    Data = mvarData
End Property



Public Property Let Codigo(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigo = 5
    mvarCodigo = vData
End Property


Public Property Get Codigo() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigo
    Codigo = mvarCodigo
End Property



