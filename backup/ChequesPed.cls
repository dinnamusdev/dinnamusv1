VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ChequesPed"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"FormaDePagamento_Pedido2"
'local variable(s) to hold property value(s)
Private mvarOrc As String 'local copy
Private mvarParcela As String 'local copy
Private mvarEmissao As Date 'local copy
Private mvarVencimento As Date 'local copy
Private mvarValor As Currency 'local copy
Private mvarTitular As String 'local copy
Private mvarControle As String 'local copy
 

Public Property Let Controle(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Controle = 5
    mvarControle = vData
End Property


Public Property Get Controle() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Controle
    Controle = mvarControle
End Property



Public Property Let Titular(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Titular = 5
    mvarTitular = vData
End Property


Public Property Get Titular() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Titular
    Titular = mvarTitular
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



Public Property Let Vencimento(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Vencimento = 5
    mvarVencimento = vData
End Property


Public Property Get Vencimento() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Vencimento
    Vencimento = mvarVencimento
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



