Attribute VB_Name = "Mod_FormIdentificacao"

Public uUsuarioIdentificado As Usuario
Public Function Operador_Form_Identificacao(cTituloForm As String) As Usuario
On Error GoTo kdjskdjk

Set uUsuarioIdentificado = New Usuario
frmIdentificarUsuario.lblTituloForm = cTituloForm
'frmIdentificarUsuario.Visible = True
frmIdentificarUsuario.Show 1

Set Operador_Form_Identificacao = uUsuarioIdentificado

Exit Function
kdjskdjk:
MsgBox Err.Description
End Function

