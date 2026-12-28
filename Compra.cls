VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Compra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarCodigo As Long 'local copy
Private mvarFeito As String 'local copy
Private mvarRecebido As String 'local copy
Private mvarCodVendedor As String 'local copy
Private mvarCliente As String 'local copy
Private mvarCodCliente As String 'local copy
Private mvarValorIPI As Currency 'local copy
Private mvarVlrTotalnr As Currency 'local copy
Private mvarEntrega As String 'local copy
Private mvarDesconto As Currency 'local copy
Private mvarPercDesc As Currency 'local copy
Private mvarDescontoPed As Currency 'local copy
Private mvarPercDescPEd As Currency 'local copy
Private mvarTotalBruto As Currency 'local copy
Private mvarDaataPrevDevol As Date 'local copy
'local variable(s) to hold property value(s)
Private mvarICMS As Currency 'local copy
Private mvarvlrDesconto As Currency 'local copy
Private mvarvlricmsub As Currency 'local copy
Private mvarvlSeguro As Currency 'local copy
Private mvarvlOut As Currency 'local copy
Private mvarvlFrete As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarDataDevolucao As Date 'local copy
'local variable(s) to hold property value(s)
Private mvarnrNota As String 'local copy
'local variable(s) to hold property value(s)
Private mvarLoja As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarVendedor As String 'local copy
'local variable(s) to hold property value(s)
Private mvarFilial As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarTipoFrete As Integer 'local copy
Private mvarCredorFrete As Integer 'local copy
Public Property Let CredorFrete(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CredorFrete = 5
    mvarCredorFrete = vData
End Property


Public Property Get CredorFrete() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CredorFrete
    CredorFrete = mvarCredorFrete
End Property



Public Property Let TipoFrete(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoFrete = 5
    mvarTipoFrete = vData
End Property


Public Property Get TipoFrete() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoFrete
    TipoFrete = mvarTipoFrete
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



Public Property Let nrNota(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.nrNota = 5
    mvarnrNota = vData
End Property


Public Property Get nrNota() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.nrNota
    nrNota = mvarnrNota
End Property



Public Property Let DataDevolucao(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataDevolucao = 5
    mvarDataDevolucao = vData
End Property


Public Property Get DataDevolucao() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataDevolucao
    DataDevolucao = mvarDataDevolucao
End Property



Public Property Let vlFrete(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.vlFrete = 5
    mvarvlFrete = vData
End Property


Public Property Get vlFrete() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.vlFrete
    vlFrete = mvarvlFrete
End Property



Public Property Let vlOut(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.vlOut = 5
    mvarvlOut = vData
End Property


Public Property Get vlOut() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.vlOut
    vlOut = mvarvlOut
End Property



Public Property Let vlSeguro(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.vlSeguro = 5
    mvarvlSeguro = vData
End Property


Public Property Get vlSeguro() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.vlSeguro
    vlSeguro = mvarvlSeguro
End Property



Public Property Let vlricmsub(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.vlricmsub = 5
    mvarvlricmsub = vData
End Property


Public Property Get vlricmsub() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.vlricmsub
    vlricmsub = mvarvlricmsub
End Property



Public Property Let vlrDesconto(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.vlrDesconto = 5
    mvarvlrDesconto = vData
End Property


Public Property Get vlrDesconto() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.vlrDesconto
    vlrDesconto = mvarvlrDesconto
End Property



Public Property Let ICMS(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ICMS = 5
    mvarICMS = vData
End Property


Public Property Get ICMS() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ICMS
    ICMS = mvarICMS
End Property



Public Property Let DataPrevDevol(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DaataPrevDevol = 5
    mvarDaataPrevDevol = vData
End Property


Public Property Get DataPrevDevol() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DaataPrevDevol
    DataPrevDevol = mvarDaataPrevDevol
End Property



Public Property Let totalbruto(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TotalBruto = 5
    mvarTotalBruto = vData
End Property


Public Property Get totalbruto() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TotalBruto
    totalbruto = mvarTotalBruto
End Property



Public Property Let PercDescPEd(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.PercDescPEd = 5
    mvarPercDescPEd = vData
End Property


Public Property Get PercDescPEd() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.PercDescPEd
    PercDescPEd = mvarPercDescPEd
End Property



Public Property Let DescontoPed(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DescontoPed = 5
    mvarDescontoPed = vData
End Property


Public Property Get DescontoPed() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DescontoPed
    DescontoPed = mvarDescontoPed
End Property



Public Property Let PercDesc(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.PercDesc = 5
    mvarPercDesc = vData
End Property


Public Property Get PercDesc() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.PercDesc
    PercDesc = mvarPercDesc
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



Public Property Let Entrega(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Entrega = 5
    mvarEntrega = vData
End Property


Public Property Get Entrega() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Entrega
    Entrega = mvarEntrega
End Property



Public Property Let VlrTotalnr(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.VlrTotalnr = 5
    mvarVlrTotalnr = vData
End Property


Public Property Get VlrTotalnr() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.VlrTotalnr
    VlrTotalnr = mvarVlrTotalnr
End Property



Public Property Let ValorIPI(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorIPI = 5
    mvarValorIPI = vData
End Property


Public Property Get ValorIPI() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorIPI
    ValorIPI = mvarValorIPI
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



Public Property Let cliente(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Cliente = 5
    mvarCliente = vData
End Property


Public Property Get cliente() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Cliente
    cliente = mvarCliente
End Property



Public Property Let CodVendedor(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodVendedor = 5
    mvarCodVendedor = vData
End Property


Public Property Get CodVendedor() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodVendedor
    CodVendedor = mvarCodVendedor
End Property



Public Property Let Recebido(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Recebido = 5
    mvarRecebido = vData
End Property


Public Property Get Recebido() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Recebido
    Recebido = mvarRecebido
End Property



Public Property Let Feito(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Feito = 5
    mvarFeito = vData
End Property


Public Property Get Feito() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Feito
    Feito = mvarFeito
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




