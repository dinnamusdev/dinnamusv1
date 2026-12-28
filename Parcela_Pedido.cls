VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Parcela_Pedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigo As Long 'local copy
Private mvarParcela As String 'local copy
Private mvarData As Date 'local copy
Private mvarValor As Currency 'local copy
Private mvarControle As String 'local copy
Private mvarTipo As String 'local copy
Private mvarTipoDoc As String 'local copy
Private mvarDestino As String 'local copy
Private mvarCartao As String 'local copy
Private mvarAvista As String 'local copy
'local variable(s) to hold property value(s)
Private mvarTipoRecebimento As Integer 'local copy
Public Property Let TipoRecebimento(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoRecebimento = 5
    mvarTipoRecebimento = vData
End Property


Public Property Get TipoRecebimento() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoRecebimento
    TipoRecebimento = mvarTipoRecebimento
End Property



Public Property Let Avista(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Avista = 5
    mvarAvista = vData
End Property


Public Property Get Avista() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Avista
    Avista = mvarAvista
End Property



Public Property Let Cartao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Cartao = 5
    mvarCartao = vData
End Property


Public Property Get Cartao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Cartao
    Cartao = mvarCartao
End Property



Public Property Let destino(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Destino = 5
    mvarDestino = vData
End Property


Public Property Get destino() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Destino
    destino = mvarDestino
End Property



Public Property Let TipoDoc(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoDoc = 5
    mvarTipoDoc = vData
End Property


Public Property Get TipoDoc() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoDoc
    TipoDoc = mvarTipoDoc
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



