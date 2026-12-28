VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cheques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarNumero As String 'local copy
Private mvarOrc As String 'local copy
Private mvarParcela As String 'local copy
Private mvarDepositar As Date 'local copy
Private mvarEmissao As Date 'local copy
Private mvarValor As Currency 'local copy
Private mvarBanco As String 'local copy
Private mvarConta As String 'local copy
Private mvarAgencia1 As String 'local copy
Private mvarNumeroCheque As String 'local copy
Private mvarCodSituacao As String 'local copy
Private mvarLoja As Integer 'local copy
Private mvarSituacao As String 'local copy
Private mvarDataMov As Date 'local copy
Private mvarCodCliente As String 'local copy
Private mvarCPFCliente As String 'local copy
Private mvarNomeCliente As String 'local copy
Public Property Let NomeCliente(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeCliente = 5
    mvarNomeCliente = vData
End Property


Public Property Get NomeCliente() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeCliente
    NomeCliente = mvarNomeCliente
End Property



Public Property Let CPFCliente(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CPFCliente = 5
    mvarCPFCliente = vData
End Property


Public Property Get CPFCliente() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CPFCliente
    CPFCliente = mvarCPFCliente
End Property



Public Property Let CodCliente(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodCliente = 5
    mvarCodCliente = vData
End Property


Public Property Get CodCliente() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodCliente
    CodCliente = mvarCodCliente
End Property



Public Property Let DataMov(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataMov = 5
    mvarDataMov = vData
End Property


Public Property Get DataMov() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataMov
    DataMov = mvarDataMov
End Property



Public Property Let Situacao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Situacao = 5
    mvarSituacao = vData
End Property


Public Property Get Situacao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Situacao
    Situacao = mvarSituacao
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



Public Property Let CodSituacao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodSituacao = 5
    mvarCodSituacao = vData
End Property


Public Property Get CodSituacao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodSituacao
    CodSituacao = mvarCodSituacao
End Property



Public Property Let NumeroCheque(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NumeroCheque = 5
    mvarNumeroCheque = vData
End Property


Public Property Get NumeroCheque() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NumeroCheque
    NumeroCheque = mvarNumeroCheque
End Property



Public Property Let Agencia1(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Agencia1 = 5
    mvarAgencia1 = vData
End Property


Public Property Get Agencia1() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Agencia1
    Agencia1 = mvarAgencia1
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



Public Property Let Banco(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Banco = 5
    mvarBanco = vData
End Property


Public Property Get Banco() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Banco
    Banco = mvarBanco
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



Public Property Let Emissao(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Emissao = 5
    mvarEmissao = vData
End Property


Public Property Get Emissao() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Emissao
    Emissao = mvarEmissao
End Property



Public Property Let Depositar(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Depositar = 5
    mvarDepositar = vData
End Property


Public Property Get Depositar() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Depositar
    Depositar = mvarDepositar
End Property



Public Property Let Parcela(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Parcela = 5
    mvarParcela = vData
End Property


Public Property Get Parcela() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Parcela
    Parcela = mvarParcela
End Property



Public Property Let Orc(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Orc = 5
    mvarOrc = vData
End Property


Public Property Get Orc() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Orc
    Orc = mvarOrc
End Property



Public Property Let Numero(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Numero = 5
    mvarNumero = vData
End Property


Public Property Get Numero() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Numero
    Numero = mvarNumero
End Property



