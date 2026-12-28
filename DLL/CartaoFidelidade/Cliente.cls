VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"cartaofidelidade"
'local variable(s) to hold property value(s)
Private mvarCodigo As Double 'local copy
Private mvarNome As String 'local copy
'local variable(s) to hold property value(s)
Private mvarcartaofidelidade As String 'local copy
'local variable(s) to hold property value(s)
Private mvarPontuacao As Currency 'local copy
'local variable(s) to hold property value(s)
Private mvarStatusCartao As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarObsStatusCartao As String 'local copy
'local variable(s) to hold property value(s)
Private mvarCPF As String 'local copy
Private mvarRG As String 'local copy
Private mvarEndereco As String 'local copy
Private mvarBairro As String 'local copy
Private mvarCidade As String 'local copy
Private mvarCep As String 'local copy
Private mvarFone As String 'local copy
Private mvarCelular As String 'local copy
Private mvarDataAniversario As Date 'local copy
'local variable(s) to hold property value(s)
Private mvarChaveUnica As Double 'local copy
'local variable(s) to hold property value(s)
Private mvarSenha As String 'local copy
'local variable(s) to hold property value(s)
Private mvarCodigoClienteResp As Double 'local copy
Public Property Let CodigoClienteResp(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoClienteResp = 5
    mvarCodigoClienteResp = vData
End Property


Public Property Get CodigoClienteResp() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoClienteResp
    CodigoClienteResp = mvarCodigoClienteResp
End Property



Public Property Let Senha(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Senha = 5
    mvarSenha = vData
End Property


Public Property Get Senha() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Senha
    Senha = mvarSenha
End Property



Public Property Let ChaveUnica(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ChaveUnica = 5
    mvarChaveUnica = vData
End Property


Public Property Get ChaveUnica() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ChaveUnica
    ChaveUnica = mvarChaveUnica


End Property



Public Property Let DataAniversario(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataAniversario = 5
    mvarDataAniversario = vData
End Property


Public Property Get DataAniversario() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataAniversario
    DataAniversario = mvarDataAniversario
End Property



Public Property Let Celular(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Celular = 5
    mvarCelular = vData
End Property


Public Property Get Celular() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Celular
    Celular = mvarCelular
End Property



Public Property Let Fone(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Fone = 5
    mvarFone = vData
End Property


Public Property Get Fone() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Fone
    Fone = mvarFone
End Property



Public Property Let Cep(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Cep = 5
    mvarCep = vData
End Property


Public Property Get Cep() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Cep
    Cep = mvarCep
End Property



Public Property Let Cidade(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Cidade = 5
    mvarCidade = vData
End Property


Public Property Get Cidade() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Cidade
    Cidade = mvarCidade
End Property



Public Property Let Bairro(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Bairro = 5
    mvarBairro = vData
End Property


Public Property Get Bairro() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Bairro
    Bairro = mvarBairro
End Property



Public Property Let Endereco(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Endereco = 5
    mvarEndereco = vData
End Property


Public Property Get Endereco() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Endereco
    Endereco = mvarEndereco
End Property



Public Property Let RG(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.RG = 5
    mvarRG = vData
End Property


Public Property Get RG() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.RG
    RG = mvarRG
End Property



Public Property Let CPF(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CPF = 5
    mvarCPF = vData
End Property


Public Property Get CPF() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CPF
    CPF = mvarCPF
End Property



Public Property Let ObsStatusCartao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ObsStatusCartao = 5
    mvarObsStatusCartao = vData
End Property


Public Property Get ObsStatusCartao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ObsStatusCartao
    ObsStatusCartao = mvarObsStatusCartao
End Property



Public Property Let StatusCartao(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.StatusCartao = 5
    mvarStatusCartao = vData
End Property


Public Property Get StatusCartao() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.StatusCartao
    StatusCartao = mvarStatusCartao
End Property








Public Property Let Pontuacao(ByVal vData As Currency)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Pontuacao = 5
    mvarPontuacao = vData
End Property


Public Property Get Pontuacao() As Currency
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Pontuacao
    Pontuacao = mvarPontuacao
End Property



Public Property Let cartaofidelidade(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.cartaofidelidade = 5
    mvarcartaofidelidade = vData
End Property


Public Property Get cartaofidelidade() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.cartaofidelidade
    cartaofidelidade = mvarcartaofidelidade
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



