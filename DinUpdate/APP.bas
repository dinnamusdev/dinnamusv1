Attribute VB_Name = "modulo_inicializacao"
Public CFG_ModoTrabalho As String
Public CFG_Servidor As String, CFG_Usuario As String, CFG_Senha As String, CFG_Banco As String
Public CFG_PastaDeTrabalhoDinnamuS As String
Public CFG_PastaDeTrabalhoSistema As String
Public CFG_PastaDeTrabalhoFramework As String
Public CFG_PastaDeTrabalho As String
Public Const CFG_UsuarioPadraoWindows_Login As String = "dinupdate"
Public Const CFG_UsuarioPadraoWindows_Descricao As String = "DinnamuS Update"
Public Const CFG_UsuarioPadraoWindows_Senha As String = "dinnamus180"

Sub Main()

   '= CurDir & "\DinUpdate\temp"
   App.Title = "DinnamuS Update 1.0"
   AppActivate "DinnamuS Update 1.0"
   'app.StartMode=
   If Not Iniciar Then
      End
   End If
End Sub
Function Iniciar() As Boolean
On Error GoTo kfjskdjk

If Not VerificarCFG() Then
    If Not CriarCFG Then
        MsgBox "Não foi possivel cria a config", vbExclamation, "INICIANDO UPDATE"
        Exit Function
    End If
End If

'Dim Servidor As String, Usuario As String, Senha As String, Banco As String

Dim LinhaDeComando As Variant
If Len(Trim(Command)) > 0 Then
  LinhaDeComando = Split(Command, "|")
End If
'MsgBox "1 " & Time
If Len(Command) > 0 Then
   If UBound(LinhaDeComando) = 0 Then
       CFG_PastaDeTrabalhoDinnamuS = LocalizarPastaDinnamuS()
       CFG_PastaDeTrabalho = CurDir
   Else
      CFG_PastaDeTrabalhoDinnamuS = LinhaDeComando(1)
      CFG_PastaDeTrabalho = LinhaDeComando(1)
   End If
   
   CurDir CFG_PastaDeTrabalho
   ChDir CFG_PastaDeTrabalho
   
Else
   CFG_PastaDeTrabalhoDinnamuS = LocalizarPastaDinnamuS()
   CFG_PastaDeTrabalho = CurDir
End If

'MsgBox CFG_PastaDeTrabalhoDinnamuS

If Len(Trim(CFG_PastaDeTrabalhoDinnamuS)) = 0 Then
   If MsgBox("NÃO FOI LOCALIZADA A PASTA DO DINNAMUS. PARA PROSSEGUIR COM O DINNAMUS UPDATE E NECESSÁRIO CRIA-LA." & vbCrLf & vbCrLf & "DESEJA CRIAR A PASTA AGORA ?", vbQuestion + vbYesNo, "PASTA DINNAMUS NÃO LOCALIZADA") = vbYes Then
      frmCriarPastaDinnamuS.Show 1
      If frmCriarPastaDinnamuS.OK Then
         CFG_PastaDeTrabalhoDinnamuS = LocalizarPastaDinnamuS()
         If Len(Trim(CFG_PastaDeTrabalhoDinnamuS)) = 0 Then
            MsgBox "NÃO FOI POSSÍVEL IDENTIFICAR A PASTA DINNAMUS", vbExclamation
            Exit Function
         End If
      Else
          Exit Function
      End If
   Else
       Exit Function
   End If
   
End If

If Not IniciarConexao() Then
    MsgBox "NÃO FOI POSSIVEL COMUNICAR COM O SERVIDOR", vbExclamation, "INICIANDO UPDATE"
    Exit Function
End If

If Trim(Dir(Environ("windir") & "\syswow64", vbDirectory)) = "" Then
   CFG_PastaDeTrabalhoSistema = Environ("windir") & "\SYSTEM32"
Else
   CFG_PastaDeTrabalhoSistema = Environ("windir") & "\SYSWOW64"
End If

If Trim(Dir(Environ("windir") & "\Microsoft.NET\Framework\v4.0.30319", vbDirectory)) <> "" Then
    CFG_PastaDeTrabalhoFramework = Environ("windir") & "\Microsoft.NET\Framework\v4.0.30319"
End If

Iniciar = True
Exit Function
kfjskdjk:
MsgBox Err.Description, vbExclamation, "Iniciar"
End Function

Function LocalizarPastaDinnamuS() As String
On Error GoTo dkfjdkfj
Dim cPastaDinnamuS As String
Dim clDrivers As New Collection

Set clDrivers = ListarDriver(True)

For i = 1 To clDrivers.count
   cPastaDinnamuS = clDrivers(i) & "DinnamuS"
   
   If Trim(Dir(cPastaDinnamuS, vbDirectory)) <> "" Then
      LocalizarPastaDinnamuS = cPastaDinnamuS
      Exit Function
   End If
Next


Exit Function
dkfjdkfj:
MsgBox Err.Description
End Function
Function VerificarCFG() As Boolean
On Error GoTo kfjskdjk
Dim Servidor As String

Servidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1"))
If Len(Trim(Servidor)) > 0 Then

   CFG_Servidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1"))
   CFG_Usuario = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Login"))
   CFG_Senha = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Senha"))
   CFG_Banco = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\Serv1", "Banco"))
    
   VerificarCFG = True
End If

Exit Function
kfjskdjk:
MsgBox Err.Description, vbExclamation, "VerificarCFG"
End Function

Function CriarCFG() As Boolean
On Error GoTo skdjsk

If MsgBox("NÃO FORAM IDENTIFICADOS NESTE COMPUTADOR OS PARAMETROS NECESSÁRIO PARA ESTABELECER UMA CONEXÃO COM O SERVIDOR" & vbCrLf & vbCrLf & "DESEJA DEFINIR OS PARAMETROS DE CONEXÃO?", vbQuestion + vbYesNo, "SEM CONEXÃO COM O SERVIDOR") = vbYes Then
   frmUpdateCFG.Show 1
   If frmUpdateCFG.OK Then
        
        If Not IniciarConexao(frmUpdateCFG.txtServidor, frmUpdateCFG.txtUsuario, frmUpdateCFG.txtSenha, frmUpdateCFG.txtBanco) Then
             MsgBox "NÃO FOI POSSÍVEL ESTABELECER COMUNICAÇÃO COM O SERVIDOR", vbExclamation, "CONFIGURANDO"
        Else
           Conexao.Close
          
           CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG"
           CreateRegistryKey HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1"
           
           SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1", CStr(frmUpdateCFG.txtServidor)
           SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo", CStr(frmUpdateCFG.txtServidor)
           SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Banco", CStr(frmUpdateCFG.txtBanco)
           SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Login", CStr(frmUpdateCFG.txtUsuario)
           SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\SERV1", "Senha", CStr(frmUpdateCFG.txtSenha)

           CriarCFG = True
        End If
   End If
End If

Exit Function
skdjsk:
MsgBox Err.Description, vbExclamation, "CriarCFG"
End Function

Function CarregarBLV() As String
On Error GoTo dasdsa

Dim Retorno As String
Dim NomeArquivo As String

NomeArquivo = CFG_PastaDeTrabalho & "\blv.txt"

Retorno = LerArquivo_FSO(NomeArquivo)

CarregarBLV = Retorno

Exit Function

dasdsa:
MsgBox Err.Description, vbExclamation, "CriarCFG"
End Function


