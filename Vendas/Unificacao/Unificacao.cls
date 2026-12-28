VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UnificacaoVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Private ui_UnificacaoUI As New Unificacao.UI
Public Function Inicializar(nCodigoLojaUnificacao As Integer, cControleCxUnificacao As String, nCodigoCaixaUnificacao As Integer, nObjetoCaixaUnificacao As Integer) As Boolean
On Error GoTo skdjskj

n_CodigoLoja = nCodigoLojaUnificacao
n_CodigoCaixa = nCodigoCaixaUnificacao
n_ObjetoCaixa = nObjetoCaixaUnificacao
c_ControleCx = cControleCxUnificacao

Inicializar = ui_UnificacaoUI.Inicializar_UI(nCodigoLojaUnificacao)

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Public Function Exibir() As Boolean
On Error GoTo skdjskj

Exibir = ui_UnificacaoUI.Exibir_UI()



Exit Function
skdjskj:
MsgBox Err.Description
End Function
