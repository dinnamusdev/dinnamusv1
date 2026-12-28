VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False


Private Function Inicializar_Unificacao() As Boolean
On Error GoTo wkjewkjk

Set ueUnificacao_Entidade = New Unificacao.Entidade

Set urUnificacao_RegrasDeNegocio = New Unificacao.RegrasDeNegocio

If Not urUnificacao_RegrasDeNegocio.Inicializar_Class() Then Exit Function

Inicializar_Unificacao = True

Exit Function
wkjewkjk:
MsgBox Err.Description
End Function

Public Function Finalizar_UI() As Boolean
On Error GoTo wkjewkjk

Set ueUnificacao_Entidade = Nothing

Set urUnificacao_RegrasDeNegocio = Nothing

dDaoUnificacao_Obj().TerminaConexao , True

Set dDaoUnificacao_Obj() = Nothing


Finalizar_Unificacao = True

Exit Function
wkjewkjk:
MsgBox Err.Description
End Function
Public Function Inicializar_UI(nCodigoLoja As Integer) As Boolean
On Error GoTo skdjskj

If Not Inicializar_Unificacao() Then
   MsgBox "Não foi possível iniciar as regras de negócio", vbExclamation
   Exit Function
End If

'n_CodigoLoja = nCodigoLoja

Inicializar_UI = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Public Function Exibir_UI() As Boolean
On Error GoTo skdjskj

Unificacao2.Show 1

Exibir_UI = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function
