Attribute VB_Name = "Module1"
Function Checkout_InicializarCamposRegistros() As Boolean
On Error GoTo skdjk
Dim cChave As String
Dim cChave2 As String

cChave = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV", "PDVNotaAberta")
If Len(Trim(cChave)) = 0 Then

   CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV"
   
   If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV", "PDVNotaAberta", "0") Then Exit Function

   If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV", "PDVTipoNotaAberta", "0") Then Exit Function
   
End If



Checkout_InicializarCamposRegistros = True

Exit Function
skdjk:
MsgBox Err.Description

End Function

Function CheckOut_RegistrarNotaEmEdicao(nCodigoNota As Long, cTipoNota As String) As Boolean
On Error GoTo skdjk

'0 - N IMPRIMIU
'1 - N FISCAL
'2 - FISCAL

If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV", "PDVNotaAberta", CStr(nCodigoNota)) Then Exit Function

If Not SetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV", "PDVTipoNotaAberta", cTipoNota) Then Exit Function

CheckOut_RegistrarNotaEmEdicao = True

Exit Function
skdjk:
MsgBox Err.Description

End Function

Function Checkout_VerificarSeExisteNotaInterrompida() As Collection
On Error GoTo skdjk

Dim cCodigoNota As String
Dim cTipoNota As String
Dim clColecao As New Collection
cCodigoNota = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV", "PDVNotaAberta")

cTipoNota = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\PDV", "PDVTipoNotaAberta")


If Trim(cCodigoNota) <> "0" Then
   clColecao.Add cCodigoNota, "Nota"
   clColecao.Add cTipoNota, "TipoNota"
End If

Set Checkout_VerificarSeExisteNotaInterrompida = clColecao

Exit Function
skdjk:
Set clColecao = New Collection
MsgBox Err.Description
Resume Next

End Function

