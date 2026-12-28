VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DuplicatasApagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarTitulo As String 'local copy
Private mvarDigito As String 'local copy
Private mvarCodCliente As String 'local copy
Private mvarCodForma As String 'local copy
Private mvarForma As String 'local copy
Private mvarValor As Currency 'local copy
Private mvarValorRestante As Currency 'local copy
Private mvarNotaFiscal As String 'local copy
Private mvarDataEntrega As Date 'local copy
Private mvarEmissao As Date 'local copy
Private mvarVencimento As Date 'local copy
Private mvarDataResto As Date 'local copy
Private mvarTipoJuros As Integer 'local copy
Private mvarIncidencia As Integer 'local copy
Private mvarLoja As Integer 'local copy
Private mvarSituacao As String 'local copy
'local variable(s) to hold property value(s)
Private mvarNome As String 'local copy
'local variable(s) to hold property value(s)
Private mvarJuros As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarCodigoOrc_BaixaMultipla As Double 'local copy
'local variable(s) to hold property value(s)
Private mvarCCusto As String 'local copy
'local variable(s) to hold property value(s)
Private mvarSituacaoDuplicata As Integer 'local copy
Public Property Let SituacaoDuplicata(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.SituacaoDuplicata = 5
    mvarSituacaoDuplicata = vData
End Property


Public Property Get SituacaoDuplicata() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.SituacaoDuplicata
    SituacaoDuplicata = mvarSituacaoDuplicata
End Property



Public Property Let CCusto(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CCusto = 5
    mvarCCusto = vData
End Property


Public Property Get CCusto() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CCusto
    CCusto = mvarCCusto
End Property



Public Property Let CodigoOrc_BaixaMultipla(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoOrc_BaixaMultipla = 5
    mvarCodigoOrc_BaixaMultipla = vData
End Property


Public Property Get CodigoOrc_BaixaMultipla() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoOrc_BaixaMultipla
    CodigoOrc_BaixaMultipla = mvarCodigoOrc_BaixaMultipla
End Property



Public Property Let Juros(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Juros = 5
    mvarJuros = vData
End Property


Public Property Get Juros() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Juros
    Juros = mvarJuros
End Property



Public Property Let Nome(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Nome = 5
    mvarNome = vData
End Property


Public Property Get Nome() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Nome
    Nome = mvarNome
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



Public Property Let Loja(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Loja = 5
    mvarLoja = vData
End Property


Public Property Get Loja() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Loja
    Loja = mvarLoja
End Property



Public Property Let Incidencia(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Incidencia = 5
    mvarIncidencia = vData
End Property


Public Property Get Incidencia() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Incidencia
    Incidencia = mvarIncidencia
End Property



Public Property Let TipoJuros(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoJuros = 5
    mvarTipoJuros = vData
End Property


Public Property Get TipoJuros() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoJuros
    TipoJuros = mvarTipoJuros
End Property



Public Property Let DataResto(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataResto = 5
    mvarDataResto = vData
End Property


Public Property Get DataResto() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataResto
    DataResto = mvarDataResto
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



Public Property Let DataEntrega(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataEntrega = 5
    mvarDataEntrega = vData
End Property


Public Property Get DataEntrega() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataEntrega
    DataEntrega = mvarDataEntrega
End Property



Public Property Let NotaFiscal(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NotaFiscal = 5
    mvarNotaFiscal = vData
End Property


Public Property Get NotaFiscal() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NotaFiscal
    NotaFiscal = mvarNotaFiscal
End Property



Public Property Let Valorrestante(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Valorrestante = 5
    mvarValorRestante = vData
End Property


Public Property Get Valorrestante() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Valorrestante
    Valorrestante = mvarValorRestante
End Property



Public Property Let VALOR(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Valor = 5
    mvarValor = vData
End Property


Public Property Get VALOR() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Valor
    VALOR = mvarValor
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



Public Property Let digito(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Digito = 5
    mvarDigito = vData
End Property


Public Property Get digito() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Digito
    digito = mvarDigito
End Property



Public Property Let TITULO(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Titulo = 5
    mvarTitulo = vData
End Property


Public Property Get TITULO() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Titulo
    TITULO = mvarTitulo
End Property



