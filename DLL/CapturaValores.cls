VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CapturaValores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Private c_Titulo As String
Private n_Top As Long
Private n_Left As Long
Private clCamposCapturar As New Collection

Public Enum TipoCampo
      eValor = 0
      eData = 1
      eSemValidacao = 9
End Enum

Public Function Exibir() As Collection
On Error GoTo aasjdkasj

Set cl_CamposCapturar = clCamposCapturar

With frmCapturaValores
    .lblTitulo = c_Titulo
    .Left = n_Left
    .Top = n_Top
    .Show 1
End With

Set Exibir = cl_CamposCapturados

Exit Function
aasjdkasj:
MsgBox Err.Description
End Function

Public Function Iniciar(cTitulo As String, nTop As Long, nLeft As Long) As Boolean
On Error GoTo skdjskj
Set clCamposCapturar = New Collection
Set cl_CamposCapturar = New Collection
Set cl_TiposCampos = New Collection

n_Top = nTop
n_Left = nLeft
c_Titulo = cTitulo

Iniciar = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function AddCampo(cDescricaoCampo As String, cMascaraCampo As String, cFormatoCampo As String, cValorInicial As String, tTipo As TipoCampo) As Boolean
On Error GoTo dskjskdjs

With clCamposCapturar
    .Add cDescricaoCampo
    .Add "%" & cFormatoCampo & "%" & cMascaraCampo & "%" & cValorInicial & "%" & IIf(tTipo = eData, "DATA", IIf(tTipo = eValor, "VALOR", "SEMVALIDACAO")) & "%"
End With

AddCampo = True

Exit Function
dskjskdjs:
MsgBox Err.Description

End Function

Public Function AddNovaLinha() As Boolean
On Error GoTo dskjskdjs

With clCamposCapturar
    .Add vbCrLf
End With

Exit Function
dskjskdjs:
MsgBox Err.Description

End Function


