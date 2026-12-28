VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TransferenciaEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private nCodigoTransf As Double
Private dData As Date
Private cResp As String
Private cMotorista As String
Private cCarro As String
Private nLojaOrigem As Integer
Private nLojaDestino As Integer
'local variable(s) to hold property value(s)
Private mvarLocalEstoqueOrigem As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarTipoTrans As Integer 'local copy
'local variable(s) to hold property value(s)
Private mvarTabelaPreco As String 'local copy
Public Property Let TABELAPRECO(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TabelaPreco = 5
    mvarTabelaPreco = vData
End Property


Public Property Get TABELAPRECO() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TabelaPreco
    TABELAPRECO = mvarTabelaPreco
End Property



Public Property Let TipoTrans(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoTrans = 5
    mvarTipoTrans = vData
End Property


Public Property Get TipoTrans() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoTrans
    TipoTrans = mvarTipoTrans
End Property



Public Property Let LocalEstoqueOrigem(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.LocalEstoqueOrigem = 5
    mvarLocalEstoqueOrigem = vData
End Property


Public Property Get LocalEstoqueOrigem() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.LocalEstoqueOrigem
    LocalEstoqueOrigem = mvarLocalEstoqueOrigem
End Property




Public Property Get Codigo() As Double
    Codigo = nCodigoTransf
End Property

Public Property Let Codigo(n_CodigoTransf As Double)
    nCodigoTransf = n_CodigoTransf
End Property

Public Property Get Data() As Date
    Data = dData
End Property

Public Property Let Data(d_Data As Date)
    dData = d_Data
End Property

Public Property Get Responsavel() As String
    Responsavel = cResp
End Property

Public Property Let Responsavel(c_Resp As String)
    cResp = c_Resp
End Property

Public Property Get Motorista() As String
    Motorista = cMotorista
End Property

Public Property Let Motorista(c_Motorista As String)
    cMotorista = c_Motorista
End Property

Public Property Get Carro() As String
    Carro = cCarro
End Property

Public Property Let Carro(c_Carro As String)
    cCarro = c_Carro
End Property

Public Property Get LOJAORIGEM() As Integer
    LOJAORIGEM = nLojaOrigem
End Property

Public Property Let LOJAORIGEM(n_LojaOrigem As Integer)
    nLojaOrigem = n_LojaOrigem
End Property

Public Property Get LojaDestino() As Integer
    LojaDestino = nLojaDestino
End Property

Public Property Let LojaDestino(n_LojaDestino As Integer)
    nLojaDestino = n_LojaDestino
End Property


