VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Produto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
'local variable(s) to hold property value(s)
Private mvarIG_ChaveUnica As Double 'local copy
Private mvarCP_TributacaoIcms As String 'local copy
Private mvarCP_UltimoPreco As Currency 'local copy
Private mvarIG_NomeCor As String 'local copy
Private mvarIG_CodCor As String 'local copy
Private mvarIG_CodTam As String 'local copy
Private mvarCP_Nome As String 'local copy
Private mvarCP_PercentualdeIcms As Integer 'local copy
Private mvarCP_PermitirDesconto As Boolean 'local copy
Private mvarCP_descPermitido As Currency 'local copy
Private mvarIGL_idLote As String 'local copy
Private mvarCP_unidade As String 'local copy
Private mvarITP_PrecoVenda As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarCP_Nome_Impresso As String 'local copy
'local variable(s) to hold property value(s)
Private mvarLocalEstoque As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarCP_Codigo As Double 'local copy
Private mvarCP_Chaveunica As Double 'local copy
'local variable(s) to hold property value(s)
Private mvarIG_CodBarraInt As String 'local copy
Private mvarIG_Referencia As String 'local copy
Private mvarIG_CodBarraForn As String 'local copy
'local variable(s) to hold property value(s)
Private mvarIG_QuantidadeInformada As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarPercIPI As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarCP_NCM As String 'local copy
Public Property Let CP_NCM(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_NCM = 5
    mvarCP_NCM = vData
End Property


Public Property Get CP_NCM() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_NCM
    CP_NCM = mvarCP_NCM
End Property



Public Property Let CP_PercIPI(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.PercIPI = 5
    mvarPercIPI = vData
End Property


Public Property Get CP_PercIPI() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.PercIPI
    CP_PercIPI = mvarPercIPI
End Property



Public Property Let IG_QuantidadeInformada(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_QuantidadeInformada = 5
    mvarIG_QuantidadeInformada = vData
End Property


Public Property Get IG_QuantidadeInformada() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_QuantidadeInformada
    IG_QuantidadeInformada = mvarIG_QuantidadeInformada
End Property



Public Property Let IG_CodBarraForn(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_CodBarraForn = 5
    mvarIG_CodBarraForn = vData
End Property


Public Property Get IG_CodBarraForn() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_CodBarraForn
    IG_CodBarraForn = mvarIG_CodBarraForn
End Property



Public Property Let IG_Referencia(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_Referencia = 5
    mvarIG_Referencia = vData
End Property


Public Property Get IG_Referencia() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_Referencia
    IG_Referencia = mvarIG_Referencia
End Property



Public Property Let IG_CodBarraInt(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_CodBarraInt = 5
    mvarIG_CodBarraInt = vData
End Property


Public Property Get IG_CodBarraInt() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_CodBarraInt
    IG_CodBarraInt = mvarIG_CodBarraInt
End Property



Public Property Let CP_Chaveunica(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_Chaveunica = 5
    mvarCP_Chaveunica = vData
End Property


Public Property Get CP_Chaveunica() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_Chaveunica
    CP_Chaveunica = mvarCP_Chaveunica
End Property



Public Property Let CP_Codigo(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_Codigo = 5
    mvarCP_Codigo = vData
End Property


Public Property Get CP_Codigo() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_Codigo
    CP_Codigo = mvarCP_Codigo
End Property



Public Property Let EF_CodigoFilial(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.LocalEstoque = 5
    mvarLocalEstoque = vData
End Property


Public Property Get EF_CodigoFilial() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.LocalEstoque
    EF_CodigoFilial = mvarLocalEstoque
End Property



Public Property Let CP_Nome_Impresso(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_Nome_Impresso = 5
    mvarCP_Nome_Impresso = vData
End Property


Public Property Get CP_Nome_Impresso() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_Nome_Impresso
    CP_Nome_Impresso = mvarCP_Nome_Impresso
End Property



Public Property Let ITP_PrecoVenda(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ITP_PrecoVenda = 5
    mvarITP_PrecoVenda = vData
End Property


Public Property Get ITP_PrecoVenda() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ITP_PrecoVenda
    ITP_PrecoVenda = mvarITP_PrecoVenda
End Property



Public Property Let CP_unidade(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_unidade = 5
    mvarCP_unidade = vData
End Property


Public Property Get CP_unidade() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_unidade
    CP_unidade = mvarCP_unidade
End Property



Public Property Let IGL_idLote(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IGL_idLote = 5
    mvarIGL_idLote = vData
End Property


Public Property Get IGL_idLote() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IGL_idLote
    IGL_idLote = mvarIGL_idLote
End Property



Public Property Let CP_descPermitido(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_descPermitido = 5
    mvarCP_descPermitido = vData
End Property


Public Property Get CP_descPermitido() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_descPermitido
    CP_descPermitido = mvarCP_descPermitido
End Property



Public Property Let CP_PermitirDesconto(ByVal vData As Boolean)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_PermitirDesconto = 5
    mvarCP_PermitirDesconto = vData
End Property


Public Property Get CP_PermitirDesconto() As Boolean
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_PermitirDesconto
    CP_PermitirDesconto = mvarCP_PermitirDesconto
End Property



Public Property Let CP_PercentualdeIcms(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_PercentualdeIcms = 5
    mvarCP_PercentualdeIcms = vData
End Property


Public Property Get CP_PercentualdeIcms() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_PercentualdeIcms
    CP_PercentualdeIcms = mvarCP_PercentualdeIcms
End Property




Public Property Let CP_Nome(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_Nome = 5
    mvarCP_Nome = vData
End Property


Public Property Get CP_Nome() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_Nome
    CP_Nome = mvarCP_Nome
End Property



Public Property Let IG_CodTam(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_CodTam = 5
    mvarIG_CodTam = vData
End Property


Public Property Get IG_CodTam() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_CodTam
    IG_CodTam = mvarIG_CodTam
End Property

Public Property Let IG_CodCor(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_NomeCor = 5
    mvarIG_CodCor = vData
End Property


Public Property Get IG_CodCor() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_NomeCor
    IG_CodCor = mvarIG_CodCor
End Property


Public Property Let IG_NomeCor(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_NomeCor = 5
    mvarIG_NomeCor = vData
End Property


Public Property Get IG_NomeCor() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_NomeCor
    IG_NomeCor = mvarIG_NomeCor
End Property



Public Property Let CP_UltimoPreco(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_UltimoPreco = 5
    mvarCP_UltimoPreco = vData
End Property


Public Property Get CP_UltimoPreco() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_UltimoPreco
    CP_UltimoPreco = mvarCP_UltimoPreco
End Property



Public Property Let CP_TributacaoIcms(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CP_TributacaoIcms = 5
    mvarCP_TributacaoIcms = vData
End Property


Public Property Get CP_TributacaoIcms() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CP_TributacaoIcms
    CP_TributacaoIcms = mvarCP_TributacaoIcms
End Property



Public Property Let IG_ChaveUnica(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.IG_ChaveUnica = 5
    mvarIG_ChaveUnica = vData
End Property


Public Property Get IG_ChaveUnica() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.IG_ChaveUnica
    IG_ChaveUnica = mvarIG_ChaveUnica
End Property



