VERSION 5.00
Begin VB.Form frmCarrConfig 
   BackColor       =   &H00000000&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   975
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   5490
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmCarrConfig.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   975
   ScaleWidth      =   5490
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Label lbMensagem 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   720
      TabIndex        =   0
      Top             =   360
      Width           =   3975
   End
   Begin VB.Image Image3 
      Height          =   615
      Left            =   4800
      Picture         =   "frmCarrConfig.frx":1E5A
      Stretch         =   -1  'True
      Top             =   360
      Width           =   675
   End
   Begin VB.Image Image2 
      Height          =   615
      Left            =   0
      Picture         =   "frmCarrConfig.frx":469E
      Stretch         =   -1  'True
      Top             =   360
      Width           =   675
   End
   Begin VB.Image Image1 
      Height          =   525
      Left            =   0
      Picture         =   "frmCarrConfig.frx":6EE2
      Stretch         =   -1  'True
      Top             =   -200
      Width           =   5490
   End
End
Attribute VB_Name = "frmCarrConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private clDadosSuperUsuario As New Collection
Private bForm As Boolean
Private Sub Form_Activate()
On Error GoTo FalhaInici
     
    If Not bForm Then
       While Inicia_Sistema = False
           If MsgBox("Não foi possível iniciar o sistema DinnamuS." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
               End
           End If
       Wend
    
       
       
       Unload Me
       
       bForm = True
    End If
    

Exit Sub
FalhaInici:
MsgBox Err.Description
Resume Next
End Sub

       
Public Function Inicia_Sistema() As Boolean
On Error GoTo FalhaStr

Dim MeuLocal
Dim DadosConfiguracao As Variant
Dim vContador, nRet, nRet2 As Integer
Dim System_Windows, MinhaLinha, Caracter, Local_UDL As String
Dim vPassword As String
Dim vID As String
Dim vCatalog As String
Dim vSource As String
Dim vStringConect As String

    

    lbMensagem.Caption = "Localiçando arquivos de configurações."
    vExecs1 = Dir(CurDir & "\pdrconexao.din")
    While Len(Trim(vExecs1)) <= 0
        If MsgBox("Não foi possível localizar os arquivos de configurações do DinnamuS." & vbCrLf & "Você deseja tentar novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        vExecs1 = Dir(CurDir & "\pdrconexao.din")
    Wend

    vExecs1 = Dir(CurDir & "\cnxdinnamus.cnx")
    If vExecs1 <> Empty And Len(Trim(vExecs1)) > 0 Then
        nRet2 = ExcluirTemporario(CurDir & "\cnxdinnamus.cnx")
    End If
    lbMensagem.Caption = "Localizando Servidor"
    DoEvents
    DadosConfiguracao = BuscaStringConexao
    While DadosConfiguracao(0) = False
        If MsgBox("Não foi possível iniciar o sistema DinnamuS." & vbCrLf & "Você deseja tentar novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        DoEvents
        DadosConfiguracao = BuscaStringConexao
    Wend
    vSource = DadosConfiguracao(1)
    If Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServidorCentral")) = "1" Then
        vCatalog = cBancoDinnamus
    Else
        vCatalog = DadosConfiguracao(2)
    End If
    vID = DadosConfiguracao(3)
    vPassword = DadosConfiguracao(4)
    

    Local_UDL = CurDir & "\pdrconexao.din"
    vStringConect = "Provider=SQLOLEDB.1;Password=" & vPassword & _
                    ";Persist Security Info=True;User ID=" & vID & _
                    ";Initial Catalog=" & vCatalog & _
                    ";Data Source=" & vSource
    DoEvents
    Open Local_UDL For Binary As #1
        vezes = 0
        Do While MeuLocal < LOF(1)
            DoEvents
            Caracter = Input(1, #1)
            If vezes = 2 Then
                For i = 1 To Len(vStringConect)
                    MinhaLinha = MinhaLinha & Caracter & Mid(vStringConect, i, 1)
                Next
                MinhaLinha = MinhaLinha & Caracter & vbCr
                MeuLocal = LOF(1)
            Else
                If Caracter = vbLf Then
                    vezes = vezes + 1
                End If
                MinhaLinha = MinhaLinha & Caracter
                MeuLocal = Loc(1)
            End If
        Loop
    Close #1
    DoEvents
    nRet = CriarArquivo(CurDir & "\cnxdinnamus.cnx")
    While nRet = 0
        If MsgBox("Erro ao criar as conexões do DinnamuS." & vbCrLf & "Você deseja tentar novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        nRet = CriarArquivo(CurDir & "\cnxdinnamus.cnx")
    Wend
    DoEvents
    nRet2 = GravaLinhaNoArquivo(nRet, MinhaLinha)
    While nRet2 = 0
        If MsgBox("Erro ao gravar as conexões do do DinnamuS." & vbCrLf & "Você deseja tentar novamente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        nRet2 = GravaLinhaNoArquivo(nRet, MinhaLinha)
    Wend
    Close nRet
    
    Inicia_Sistema = True
    
Exit Function
FalhaStr:
MsgBox Err.Description
Inicia_Sistema = False
End Function

Public Function BuscaStringConexao() As Variant
On Error GoTo Erro
Dim vContador As Integer
Dim vResultado As Variant
Dim vConectado As Boolean
Dim vServidorAtivo As String
Dim vServPrincipal As String
Dim vServidor As String
    
    vServidorAtivo = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo"))
    lbMensagem.Caption = "Servidor Ativo: " & vServidorAtivo
    If Len(Trim(vServidorAtivo)) <= 0 Then
        MsgBox "Realize o processo de [re]configuração do sistema.", vbCritical, "Automação DinnamuS"
        If Not SolicitaAutorizacao_Reconfiguracao() Then End
        frmConfig.vOperação = "Reparar"
        frmConfig.Show 1
        End
    Else
        If vServidorAtivo <> Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1")) Then
            If MsgBox("O sistema está utilizando o servidor secundário" & vServidorAtivo & "." & vbCrLf & "Você deseja continuar trabalhando com este servidor?", vbQuestion + vbYesNo, "Automação Comercial") = vbYes Then
                vResultado = TestaServidor(vServidorAtivo)
                If vResultado(0) = True Then
                    BuscaStringConexao = Array(True, vResultado(1), vResultado(2), vResultado(3), vResultado(4))
                    Exit Function
                Else
                    If MsgBox("ERRO AO ACESSAR O SERVIDOR ATIVO." & vbCrLf & "Você deseja trabalhar com os servidores principal?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                        End
                    Else
                        vContador = 0
                    End If
                End If
            End If
        Else
            vResultado = TestaServidor(vServidorAtivo)
            If vResultado(0) = True Then
                BuscaStringConexao = Array(True, vResultado(1), vResultado(2), vResultado(3), vResultado(4))
                Exit Function
            Else
                If MsgBox("ERRO AO ACESSAR O SERVIDOR PRINCIPAL." & vbCrLf & "Você deseja trabalhar com os servidores secundários cadastrádos?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                    End
                Else
                    vContador = 1
                End If
            End If
        End If
    End If
    
    While Len(Trim(vServidor)) <= 0 Or vContador = 0 Or vServidor = "Erro"
        Select Case vContador
            Case 0
                vServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1"))
                vContador = vContador + 1
                If Len(Trim(vServidor)) <= 0 Then
                    frmConfig.vOperação = "Iniciar"
                    frmConfig.vConfigurarSistema = True
                    frmConfig.Show 1
                End If
                lbMensagem.Caption = "Servidor : " & vServidor
                vResultado = TestaServidor(vServidor)
                If vResultado(0) = False Then
                    If MsgBox("ERRO AO ACESSAR O SERVIDOR PRINCIPAL." & vbCrLf & "Você deseja trabalhar com os servidores secundários cadastrádos?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
                        End
                    End If
                    vServidor = "Erro"
                Else
                    If MsgBox("O Servidor Principal está ATIVO." & vbCrLf & "Você deseja trabalhar com este servidor?", vbQuestion + vbYesNo, "Automação Comercial") = vbNo Then
                        vServidor = "Erro"
                    End If
                End If
            Case 1
                vServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv2"))
                vContador = vContador + 1
                If Len(Trim(vServidor)) > 0 Then
                    lbMensagem.Caption = "Servidor : " & vServidor
                    vResultado = TestaServidor(vServidor)
                    If vResultado(0) = False Then
                        vServidor = "Erro"
                    Else
                        If MsgBox("O servidor secundário <<" & vServidor & ">> está ativo." & vbCrLf & "Você deseja trabalhar com este servidor?", vbQuestion + vbYesNo, "Automação Comercial") = vbNo Then
                            vServidor = "Erro"
                        End If
                    End If
                Else
                    vServidor = "Erro"
                End If
            Case 2
                vServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv3"))
                vContador = vContador + 1
                If Len(Trim(vServidor)) > 0 Then
                    lbMensagem.Caption = "Servidor : " & vServidor
                    vResultado = TestaServidor(vServidor)
                    If vResultado(0) = False Then
                        vServidor = "Erro"
                    Else
                        If MsgBox("O servidor secundário <<" & vServidor & ">> está ativo." & vbCrLf & "Você deseja trabalhar com este servidor?", vbQuestion + vbYesNo, "Automação Comercial") = vbNo Then
                            vServidor = "Erro"
                        End If
                    End If
                Else
                    vServidor = "Erro"
                End If
            Case 3
                vServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv4"))
                vContador = vContador + 1
                If Len(Trim(vServidor)) > 0 Then
                    lbMensagem.Caption = "Servidor : " & vServidor
                    vResultado = TestaServidor(vServidor)
                    If vResultado(0) = False Then
                        vServidor = "Erro"
                    Else
                        If MsgBox("O servidor secundário <<" & vServidor & ">> está ativo." & vbCrLf & "Você deseja trabalhar com este servidor?", vbQuestion + vbYesNo, "Automação Comercial") = vbNo Then
                            vServidor = "Erro"
                        End If
                    End If
                Else
                    vServidor = "Erro"
                End If
            Case Else
                If vServidor = "Erro" Then
                    MsgBox "Não foi encontrado nem um Servidor de Banco de Dados ativo." & vbCrLf & "Verifique o funcionamento de seu gerenciador de Banco de Dados.", vbCritical, "Automação DinnamuS"
                    BuscaStringConexao = Array(False)
                    Exit Function
                Else
                    MsgBox "Não existe servidores configurados no DinnamuS." & vbCrLf & "Realize o processo de configuração do sistema.", vbCritical, "Automação DinnamuS"
                    frmConfig.vOperação = "Iniciar"
                    frmConfig.vConfigurarSistema = True
                    frmConfig.Show 1
                    End
                End If
        End Select
    Wend
    
    SetRegValue HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "ServAtivo", CStr(vResultado(1))
    
    BuscaStringConexao = Array(True, CStr(vResultado(1)), CStr(vResultado(2)), CStr(vResultado(3)), CStr(vResultado(4)))

Exit Function
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS"
BuscaStringConexao = Array(False)
End Function

Private Function TestaServidor(tsNomeDoServidor As String) As Variant
On Error GoTo ErroConfg
Dim vNumeroServidor As String
Dim vBancoServ As String
Dim vUsuarioServ As String
Dim vSenhaServ As String
        
        DoEvents
        If tsNomeDoServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv1")) Then
            vNumeroServidor = "Serv1"
        ElseIf tsNomeDoServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv2")) Then
            vNumeroServidor = "Serv2"
        ElseIf tsNomeDoServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv3")) Then
            vNumeroServidor = "Serv3"
        ElseIf tsNomeDoServidor = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "Serv4")) Then
            vNumeroServidor = "Serv4"
        Else
            MsgBox "Erro nos parâmetros de configuração do DinnamuS." & vbCrLf & "Realize o processo de configuração do sistema.", vbCritical, "Automação DinnamuS"
            frmConfig.vOperação = "Reparar"
            frmConfig.Show 1
            End
        End If
        
        vBancoServ = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\" & vNumeroServidor, "Banco")
        vUsuarioServ = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\" & vNumeroServidor, "Login")
        vSenhaServ = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\" & vNumeroServidor, "Senha")
        If Len(Trim(vBancoServ)) <= 0 Or Len(Trim(vUsuarioServ)) <= 0 Then
            MsgBox "Erro nos parâmetros de configuração do DinnamuS." & vbCrLf & "Realize o processo de configuração do sistema.", vbCritical, "Automação DinnamuS"
            frmConfig.vOperação = "Reparar"
            frmConfig.Show 1
            End
        End If
        DoEvents
        
        lbMensagem.Caption = "Testando Banco ..." & vbCrLf & "Servidor " & tsNomeDoServidor
        'VERIFICA SE O BANCO JÁ ESTA REGISTRADO
        If TestaBanco(tsNomeDoServidor, vBancoServ) = True Then
            lbMensagem.Caption = "Testando Banco ... OK!" & vbCrLf & "Servidor " & tsNomeDoServidor
        Else
            If Not SolicitaAutorizacao_Reconfiguracao() Then End
            
            MsgBox "Erro nos parâmetros de configuração do DinnamuS." & vbCrLf & "Realize o processo de configuração do sistema.", vbCritical, "Automação DinnamuS"
            frmConfig.vOperação = "Reparar"
            frmConfig.Show 1
            End
        End If
        
        lbMensagem.Caption = "Testando Usuário ..." & vbCrLf & "Servidor " & tsNomeDoServidor
        'VERIFICA SE O BANCO E O USUÁRIO ESTÃO CADASTRADOS
        If TestaUsuario(tsNomeDoServidor, vBancoServ, vUsuarioServ) = True Then
            lbMensagem.Caption = "Testando Usuário ... OK!" & vbCrLf & "Servidor " & tsNomeDoServidor
        Else
            lbMensagem.Caption = "Testando Usuário ... ERRO!" & vbCrLf & "Servidor " & tsNomeDoServidor
            MsgBox "Erro nos parâmetros de configuração do DinnamuS." & vbCrLf & "Realize o processo de configuração do sistema.", vbCritical, "Automação DinnamuS"
            If SolicitaAutorizacao_Reconfiguracao() Then
               frmConfig.vOperação = "Reparar"
               frmConfig.Show 1
            End If
            End
        End If
        
        lbMensagem.Caption = "Testando Conexão ..." & vbCrLf & "Servidor " & tsNomeDoServidor
        'TESTA SERVIDOR
        If TestaConexao(tsNomeDoServidor, vUsuarioServ, vSenhaServ, vBancoServ) = True Then
            lbMensagem.Caption = "Testando Conexão ... OK!" & vbCrLf & "Servidor " & tsNomeDoServidor
            TestaServidor = Array(True, tsNomeDoServidor, vBancoServ, vUsuarioServ, vSenhaServ)
        Else
            lbMensagem.Caption = "Testando Conexão ... ERRO!" & vbCrLf & "Servidor " & tsNomeDoServidor
            TestaServidor = Array(False)
        End If
    
Exit Function
ErroConfg:
TestaServidor = False
End Function
Function SolicitaAutorizacao_Reconfiguracao() As Boolean
On Error GoTo dkjdkjs
Dim cLiberacaoSenha As String
Dim cContraSenha As String
cContraSenha = GerarContraSenha()
cLiberacaoSenha = InputBox("Informe este código ao SUPORTE DTI." & vbCrLf & vbCrLf & "Código : " & cContraSenha & " ", "Autorização de Reconfiguração")
If cLiberacaoSenha <> SenhaDeLiberacao(cContraSenha) Then
   MsgBox "A senha de liberação não confere" & vbCrLf & vbCrLf & "Entre em contato com o suporte DTI", vbInformation, "Senha Inválida"
   Exit Function
Else
   'If Not RegistraLiberacao(cLiberacaoSenha) Then Exit Function
   
   If MsgBox(UCase("É fundamental que você entre em contato com o suporte DTI") & vbCrLf & UCase("============================================") & vbCrLf & vbCrLf & vbCrLf & "Para receber as instruções adequadas de como efetuar esta procedimento" & vbCrLf & vbCrLf & "Caso contrario a Dinnamus Tecnologia < < ISENTA-SE > > " & vbCrLf & vbCrLf & "de qualquer problema que este procedimento venha causar." & vbCrLf & vbCrLf & UCase("Agradecemos antecipadamente a sua compreessão. ") & vbCrLf & vbCrLf & vbCrLf & "Deseja prosseguir com o processo de CONFIGURAÇÃO ?", vbInformation + vbYesNo, UCase("Processo de Configuração Autorizado")) = vbNo Then Exit Function
   
End If

SolicitaAutorizacao_Reconfiguracao = True
Exit Function
dkjdkjs:
MsgBox Err.Description
End Function
Private Function RegistraLiberacao(cSenhaLiberacao As String) As Boolean
On Error GoTo kdjsdk
Dim nIdArquivo As Integer

nIdArquivo = CriarArquivo(CurDir & "\RLB" & Format(date, "ddmmyy") & Format(Time, "hhmmss") & ".RPT")

GravaLinhaNoArquivo nIdArquivo, Base64Encode(cSenhaLiberacao)

Close #nIdArquivo

RegistraLiberacao = True
Exit Function
kdjsdk:
MsgBox Err.Description
End Function
Private Function TestaConexao(tsNomeDoServidor As String, tsLogim As String, tsSenha As String, vBancoRegistrado As String) As Boolean
On Error GoTo ErroConfg
Dim conexao As New ADODB.Connection

    conexao.CommandTimeout = 1
    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=true;" & IIf(Len(Trim(vBancoRegistrado)) <= 0, "", "Initial Catalog=" & Trim(vBancoRegistrado)) & ";Data Source=" & tsNomeDoServidor, tsLogim, tsSenha
    
    TestaConexao = True
    
Exit Function
ErroConfg:
TestaConexao = False
End Function

Private Function TestaBanco(tsNomeDoServidor As String, tsBanco As String) As Boolean
On Error GoTo ErroConfg
Dim rs As New ADODB.Recordset
Dim cmd As New ADODB.Command
Dim conexao As New ADODB.Connection
    
    TestaBanco = False

    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=true; Data Source=" & tsNomeDoServidor, clDadosSuperUsuario("UserID"), clDadosSuperUsuario("Password")  '"ROUPANOVA"
    cmd.ActiveConnection = conexao.ConnectionString
    cmd.CommandText = "SELECT * FROM sysdatabases WHERE name = '" & tsBanco & "'"
    If rs.State = 1 Then
        rs.Close
    End If
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rs.RecordCount > 0 Then
        TestaBanco = True
    End If
    If rs.State = 1 Then
        rs.Close
    End If
    conexao.Close
    
Exit Function
ErroConfg:
If conexao.State = 1 Then
    conexao.Close
End If
TestaBanco = False
End Function

Private Function TestaUsuario(tsNomeDoServidor As String, tsBanco As String, tsUsuario As String) As Boolean
On Error GoTo ErroConfg
Dim rs As New ADODB.Recordset
Dim rs2 As New ADODB.Recordset
Dim cmd As New ADODB.Command
Dim conexao As New ADODB.Connection
    
    TestaUsuario = False

    conexao.Open "Provider=SQLOLEDB.1;Persist Security Info=true;Initial Catalog=" & Trim(tsBanco) & "; Data Source=" & tsNomeDoServidor, clDadosSuperUsuario("UserID"), clDadosSuperUsuario("Password") '"ROUPANOVA"
    cmd.ActiveConnection = conexao.ConnectionString
    cmd.CommandText = "sp_helprolemember 'Usuario_DinnamuS'"
    If rs.State = 1 Then
        rs.Close
    End If
    If rs2.State = 1 Then
        rs2.Close
    End If
    rs.CursorLocation = adUseClient
    rs.Open cmd, , adOpenDynamic, adLockBatchOptimistic
    If rs.RecordCount > 0 Then
        cmd.CommandText = "SELECT * FROM sysusers WHERE name = '" & tsUsuario & "'"
        rs2.CursorLocation = adUseClient
        rs2.Open cmd, , adOpenDynamic, adLockBatchOptimistic
        If rs2.RecordCount > 0 Then
            TestaUsuario = True
        End If
    End If
    If rs.State = 1 Then
        rs.Close
    End If
    conexao.Close
    
Exit Function
ErroConfg:
If Err.Number <> -2147217900 Then
   MsgBox Err.Description
End If
 
If conexao.State = 1 Then
    conexao.Close
End If
TestaUsuario = False
End Function

Private Sub Form_Load()
Set clDadosSuperUsuario = PegarDadosSuperUsuario()
If clDadosSuperUsuario.Count = 0 Then
    MsgBox "Não foi localizado o arquivo <userpwdsa.txt> . O sistema será finalizado ", vbExclamation
    End
End If

 

End Sub
