VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Solicitacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Public MensagemUsuario As String
Public Function SolicitarTransmissaoEnvio(nCodigoLojas As Integer, nUsuario As Double) As Boolean
On Error GoTo kjfdkj

SolicitarTransmissaoEnvio = SolicitarTransmissao(nCodigoLojas, nUsuario)

Exit Function
kjfdkj:
MsgBox Err.Description
End Function


Public Function Consultar_SolicitacaoTransmissaoEnvio(nCodigoLojas As Integer, nUsuario As Double) As Boolean
On Error GoTo kjfdkj
Solicitacao_CodigoLoja = nCodigoLojas
Solicitacao_Usuario = nUsuario

frmSolicitarTransmissao.Show 1



Exit Function
kjfdkj:
MsgBox Err.Description
End Function





