VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Caixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"clCaixa"
'local variable(s) to hold property value(s)
Private mvarDescricao As String 'local copy
Private mvarTipo As String 'local copy
Private mvarInicio As String 'local copy
Private mvarConta As String 'local copy
Private mvarLoja As Integer 'local copy
Private mvarData As Date 'local copy
Private mvarValor As Currency 'local copy
Private mvarCodigoorc As String 'local copy
Private mvarCodCaixa As Integer 'local copy
Private mvarObjetoCaixa As Integer 'local copy
Private mvarControleCx As String 'local copy
'local variable(s) to hold property value(s)
Private mvarHistorico As String 'local copy
Public Property Let historico(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Historico = 5
    mvarHistorico = vData
End Property


Public Property Get historico() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Historico
    historico = mvarHistorico
End Property




Public Property Let ControleCx(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Controlecx = 5
    mvarControleCx = vData
End Property


Public Property Get ControleCx() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Controlecx
    ControleCx = mvarControleCx
End Property



Public Property Let ObjetoCaixa(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ObjetoCaixa = 5
    mvarObjetoCaixa = vData
End Property


Public Property Get ObjetoCaixa() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ObjetoCaixa
    ObjetoCaixa = mvarObjetoCaixa
End Property



Public Property Let CODCAIXA(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodCaixa = 5
    mvarCodCaixa = vData
End Property


Public Property Get CODCAIXA() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodCaixa
    CODCAIXA = mvarCodCaixa
End Property



Public Property Let Codigoorc(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigoorc = 5
    mvarCodigoorc = vData
End Property


Public Property Get Codigoorc() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigoorc
    Codigoorc = mvarCodigoorc
End Property



Public Property Let valor(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Valor = 5
    mvarValor = vData
End Property


Public Property Get valor() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Valor
    valor = mvarValor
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



Public Property Let Conta(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Conta = 5
    mvarConta = vData
End Property


Public Property Get Conta() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Conta
    Conta = mvarConta
End Property



Public Property Let inicio(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Inicio = 5
    mvarInicio = vData
End Property


Public Property Get inicio() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Inicio
    inicio = mvarInicio
End Property



Public Property Let tipo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Tipo = 5
    mvarTipo = vData
End Property


Public Property Get tipo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Tipo
    tipo = mvarTipo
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



