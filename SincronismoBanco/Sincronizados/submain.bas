Attribute VB_Name = "SubMain"
Sub Main()
On Error GoTo skdjskj

If App.PrevInstance = True Then
   MsgBox "Foi identificado que já existe um instância do Replicador em Execução.", vbExclamation
   End
End If



While Not Editor_VerificarParametrosDoEditor()
      If MsgBox("Os parâmetros de config. do EDITOR não poderam ser validados" & String(2, vbCrLf) & "Deseja realizar o processo de configuração ?", vbInformation + vbYesNo) = vbYes Then
         frmConfiguracaoEditor.Show 1
      Else
          End
      End If
Wend

If Not InicializarConexaoEditor Then
   MsgBox "Não foi possível conectat o repositório", vbExclamation
   End
End If

If Operadores_Listar.RecordCount = 0 Then
   frmOperadores.Show 1
End If

Set uUsuarioAtivo = Operador_Form_Identificacao("Acesso ao Replicador DinnamuS 1.0")
If Len(Trim(uUsuarioAtivo.Nome)) > 0 Then
   frmPrincipal.Show 1
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
