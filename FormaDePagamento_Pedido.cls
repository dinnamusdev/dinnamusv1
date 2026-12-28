VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormaDePagamento_Pedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigo As Long 'local copy
Private mvarCodForma As String 'local copy
Private mvarForma As String 'local copy
Private mvarGrupoForma As String 'local copy
Private mvarValor As Currency 'local copy
Private mvarDataFat As Date 'local copy
Private mvarDestino As String 'local copy
Private mvarCartao As String 'local copy
Private mvarAvista As String 'local copy
Private mvarDias As Integer 'local copy
Private mvarControle As String 'local copy
'local variable(s) to hold property value(s)
Private mvarIdForma As Long 'local copy
'local variable(s) to hold property value(s)
Private mvarTipoDoc As String 'local copy
'local variable(s) to hold property value(s)
Private mvarIntervaloEntreParcela As Integer 'local copy
Private mvarVencimentoInicial As Date 'local copy
'local variable(s) to hold property value(s)
Private mvarNumeroDeParcelas As Integer 'local copy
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



Public Property Let NumeroDeParcelas(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NumeroDeParcelas = 5
    mvarNumeroDeParcelas = vData
End Property


Public Property Get NumeroDeParcelas() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NumeroDeParcelas
    NumeroDeParcelas = mvarNumeroDeParcelas
End Property



Public Property Let VencimentoInicial(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.VencimentoInicial = 5
    mvarVencimentoInicial = vData
End Property


Public Property Get VencimentoInicial() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.VencimentoInicial
    VencimentoInicial = mvarVencimentoInicial
End Property



Public Property Let IntervaloEntreParcela(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IntervaloEntreParcela = 5
    mvarIntervaloEntreParcela = vData
End Property


Public Property Get IntervaloEntreParcela() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IntervaloEntreParcela
    IntervaloEntreParcela = mvarIntervaloEntreParcela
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



Public Property Let loja(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IdForma = 5
    mvarIdForma = vData
End Property


Public Property Get loja() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IdForma
    loja = mvarIdForma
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



Public Property Let Dias(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Dias = 5
    mvarDias = vData
End Property


Public Property Get Dias() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Dias
    Dias = mvarDias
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



Public Property Let DataFat(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataFat = 5
    mvarDataFat = vData
End Property


Public Property Get DataFat() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataFat
    DataFat = mvarDataFat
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



Public Property Let GrupoForma(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.GrupoForma = 5
    mvarGrupoForma = vData
End Property


Public Property Get GrupoForma() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.GrupoForma
    GrupoForma = mvarGrupoForma
End Property



Public Property Let Forma(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Forma = 5
    mvarForma = vData
End Property


Public Property Get Forma() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Forma
    Forma = mvarForma
End Property



Public Property Let CodForma(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodForma = 5
    mvarCodForma = vData
End Property


Public Property Get CodForma() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodForma
    CodForma = mvarCodForma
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



