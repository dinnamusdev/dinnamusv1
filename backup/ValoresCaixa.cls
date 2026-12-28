VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ValoresCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigo As Integer 'local copy
Private mvarNomeCaixa As String 'local copy
Private mvarNomeOperador As String 'local copy
Private mvarControleCx As String 'local copy
Private mvarValor As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarCodOperadorCaixa As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarConta As String 'local copy
Private mvarDescricaoConta As String 'local copy
Public Property Let DescricaoConta(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DescricaoConta = 5
    mvarDescricaoConta = vData
End Property


Public Property Get DescricaoConta() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DescricaoConta
    DescricaoConta = mvarDescricaoConta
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



Public Property Let CodOperadorCaixa(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodOperadorCaixa = 5
    mvarCodOperadorCaixa = vData
End Property


Public Property Get CodOperadorCaixa() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodOperadorCaixa
    CodOperadorCaixa = mvarCodOperadorCaixa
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



Public Property Let ControleCx(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ControleCx = 5
    mvarControleCx = vData
End Property


Public Property Get ControleCx() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ControleCx
    ControleCx = mvarControleCx
End Property



Public Property Let NomeOperador(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeOperador = 5
    mvarNomeOperador = vData
End Property


Public Property Get NomeOperador() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeOperador
    NomeOperador = mvarNomeOperador
End Property



Public Property Let NomeCaixa(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeCaixa = 5
    mvarNomeCaixa = vData
End Property


Public Property Get NomeCaixa() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeCaixa
    NomeCaixa = mvarNomeCaixa
End Property



Public Property Let codigo(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigo = 5
    mvarCodigo = vData
End Property


Public Property Get codigo() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigo
    codigo = mvarCodigo
End Property



