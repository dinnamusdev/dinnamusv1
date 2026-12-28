VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form SincInicial 
   Caption         =   "Configurações do MODO OFFLine"
   ClientHeight    =   8475
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11040
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   FontTransparent =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8475
   ScaleWidth      =   11040
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txAndamento 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2655
      Left            =   60
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   12
      Top             =   5160
      Width           =   10920
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   9435
      TabIndex        =   8
      Top             =   7950
      Width           =   1350
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4665
      Left            =   105
      TabIndex        =   7
      Top             =   105
      Width           =   10920
      _ExtentX        =   19262
      _ExtentY        =   8229
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Configurações do Servidor / Repositório Local de Dados (RLD)"
      TabPicture(0)   =   "SincInicial.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "FrameRLD"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Repositório Local de Dados (RLD)"
      TabPicture(1)   =   "SincInicial.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Text1"
      Tab(1).Control(1)=   "Command2"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Tab 2"
      TabPicture(2)   =   "SincInicial.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).ControlCount=   0
      Begin VB.Frame FrameRLD 
         Caption         =   "Parametros de Configuração RLD"
         Enabled         =   0   'False
         Height          =   3615
         Left            =   5295
         TabIndex        =   27
         Top             =   465
         Width           =   5505
         Begin VB.CommandButton cmdMontarRepositorio 
            Caption         =   "&Montar Repositorio Local"
            Enabled         =   0   'False
            Height          =   615
            Left            =   840
            TabIndex        =   34
            Top             =   1725
            Width           =   3495
         End
         Begin VB.CommandButton cmdListaPastaServArq 
            Caption         =   "..."
            Height          =   300
            Left            =   5055
            TabIndex        =   33
            Top             =   630
            Width           =   315
         End
         Begin VB.TextBox txtPastaServArquivo 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   75
            TabIndex        =   31
            Top             =   630
            Width           =   4965
         End
         Begin VB.CommandButton cmdBuscarPastaRLD 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   300
            Left            =   5070
            TabIndex        =   29
            Top             =   1290
            Width           =   315
         End
         Begin VB.TextBox txtPastaRLD 
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   90
            TabIndex        =   28
            Top             =   1290
            Width           =   4965
         End
         Begin VB.Label Label8 
            Caption         =   "(4) Servidor\Pasta de Arquivos DinnamuS"
            Height          =   240
            Left            =   90
            TabIndex        =   32
            Top             =   360
            Width           =   4620
         End
         Begin VB.Label Label5 
            Caption         =   "(5) Definir Pasta do RLD"
            Height          =   240
            Left            =   105
            TabIndex        =   30
            Top             =   1020
            Width           =   2790
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "(1) Servidor do Banco de Dados"
         Height          =   3615
         Left            =   180
         TabIndex        =   15
         Top             =   465
         Width           =   5055
         Begin VB.Frame Frame2 
            Height          =   45
            Left            =   30
            TabIndex        =   25
            Top             =   765
            Width           =   4995
         End
         Begin VB.CommandButton cmdSalvarUserDBA 
            Caption         =   "&Definir Usuario Dinnamus"
            Enabled         =   0   'False
            Height          =   315
            Left            =   2295
            TabIndex        =   24
            Top             =   2985
            Width           =   2685
         End
         Begin VB.TextBox txtLoginDnnamuS 
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   885
            TabIndex        =   4
            Top             =   2625
            Width           =   1395
         End
         Begin VB.Frame Frame1 
            Height          =   45
            Left            =   30
            TabIndex        =   22
            Top             =   2085
            Width           =   4995
         End
         Begin VB.TextBox txtSenhaDinnamuS 
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            IMEMode         =   3  'DISABLE
            Left            =   885
            PasswordChar    =   "#"
            TabIndex        =   5
            Top             =   2985
            Width           =   1395
         End
         Begin VB.CommandButton cmdSalvaServidor 
            Caption         =   "&Verificar Servidor"
            Height          =   360
            Left            =   2475
            TabIndex        =   3
            Top             =   1605
            Width           =   2520
         End
         Begin VB.TextBox txtUsuarioDBA 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   855
            TabIndex        =   1
            Top             =   1275
            Width           =   1590
         End
         Begin VB.TextBox txtSenhaDBA 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            IMEMode         =   3  'DISABLE
            Left            =   855
            PasswordChar    =   "#"
            TabIndex        =   2
            Top             =   1635
            Width           =   1590
         End
         Begin VB.CommandButton Command4 
            Caption         =   "&Procurar Serv. SQL"
            Height          =   300
            Left            =   615
            TabIndex        =   17
            Top             =   375
            Width           =   2025
         End
         Begin VB.ComboBox cbServidores 
            Height          =   315
            Left            =   2655
            TabIndex        =   0
            Top             =   375
            Width           =   2160
         End
         Begin VB.Label Label4 
            Caption         =   "(2) Usuario DBA"
            Height          =   240
            Left            =   75
            TabIndex        =   26
            Top             =   900
            Width           =   2085
         End
         Begin VB.Label Label7 
            Caption         =   "(3) Usuario DinnamuS"
            Height          =   240
            Left            =   90
            TabIndex        =   23
            Top             =   2280
            Width           =   2085
         End
         Begin VB.Label lblSenha 
            Caption         =   "Senha"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   150
            TabIndex        =   21
            Top             =   3060
            Width           =   1305
         End
         Begin VB.Label lblLogin 
            Caption         =   "Login"
            Enabled         =   0   'False
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   150
            TabIndex        =   20
            Top             =   2700
            Width           =   1305
         End
         Begin VB.Label Label1 
            Caption         =   "Login"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   135
            TabIndex        =   19
            Top             =   1290
            Width           =   1305
         End
         Begin VB.Label Label3 
            Caption         =   "Senha"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   135
            TabIndex        =   18
            Top             =   1650
            Width           =   1305
         End
         Begin VB.Label Label6 
            Caption         =   "Host"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   135
            TabIndex        =   16
            Top             =   420
            Width           =   735
         End
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Atualizar Repositorio Local"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   -74715
         TabIndex        =   13
         Top             =   630
         Width           =   3615
      End
      Begin VB.TextBox Text1 
         BackColor       =   &H80000001&
         Height          =   675
         Left            =   -74850
         TabIndex        =   14
         Top             =   555
         Width           =   10620
      End
   End
   Begin VB.ListBox lstDisponiveis 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      ItemData        =   "SincInicial.frx":0054
      Left            =   5490
      List            =   "SincInicial.frx":0056
      TabIndex        =   6
      Top             =   3960
      Visible         =   0   'False
      Width           =   705
   End
   Begin MSComctlLib.ProgressBar pbProgresso 
      Height          =   525
      Left            =   90
      TabIndex        =   9
      Top             =   7860
      Width           =   8880
      _ExtentX        =   15663
      _ExtentY        =   926
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00C0FFFF&
      Height          =   570
      Left            =   60
      TabIndex        =   10
      Top             =   7845
      Width           =   10905
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Status dos Processos Executados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   345
      Left            =   75
      TabIndex        =   11
      Top             =   4815
      Width           =   10890
   End
End
Attribute VB_Name = "SincInicial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bUsuarioDinnamusCriado As Boolean

Private Sub cmdBuscarPastaRLD_Click()
On Error GoTo sdhsjdhsj

cmdMontarRepositorio.Enabled = False

txtPastaRLD = BuscaDiretorioCPU(Me.hwnd)
If Len(Trim(txtPastaRLD)) > 0 Then
   If Not UCase(txtPastaRLD) Like "*DINNAMUS*" Then
      txtPastaRLD = txtPastaRLD & "DinnamuS"
   End If
End If
If UCase(Trim(txtPastaRLD)) = UCase(Trim(txtPastaServArquivo)) Then
   MsgBox "As pasta do RLD não pode ser a mesma do Servidor de Arquivos" & vbCrLf & vbCrLf & "INFORME OUTRO LOCAL", vbInformation, "Pasta Inválida"
   txtPastaRLD = ""
   Exit Sub
End If

cmdMontarRepositorio.Enabled = True
  

Exit Sub
sdhsjdhsj:
MsgBox Err.Description

End Sub
Function MontarRepositorioLocal() As Boolean
On Error GoTo kdjsdkjsk

Dim cpServidor As New Computador
Dim cRetornoFuncao As String
cpServidor.nome = cbServidores
cpServidor.Usuario = txtUsuarioDBA
cpServidor.senha = txtSenhaDBA

If Not InicializaConexaoMaster_Principal(cpServidor.nome, cpServidor.Usuario, cpServidor.senha, "principal") Then Exit Function
If Not PreparaPastaBancoDados(txtPastaRLD) Then Exit Function
cRetornoFuncao = CopiaDeArquivosDoServArquivoDinnamus_a_RLD(cpServidor, txtPastaServArquivo, txtPastaRLD, Me.hwnd)

If Len(Trim(cRetornoFuncao)) > 0 Then
   MsgBox "O(s) seguinte(s) arquivo(s) não foi(ram) localizado(s): " & vbCrLf & vbCrLf & cRetornoFuncao & vbCrLf & vbCrLf & "Não será possivel continuar o procedimento de configuração" & vbCrLf & cMensagemContateOSuporte, vbInformation, "Arquivos Essenciais não localizados !!!"
   Exit Function
End If

FinalizaConexaoMasterPrincipal "principal"

Dim cpEstacaoLocal As New Computador
Dim cNomeHostLocal As String
cNomeHostLocal = cGetComputerName()
cpEstacaoLocal.nome = Left(cNomeHostLocal, Len(Trim(cNomeHostLocal)) - 1)
cpEstacaoLocal.Usuario = txtUsuarioDBA
cpEstacaoLocal.senha = txtSenhaDBA
cpEstacaoLocal.LocalFisicoBanco = txtPastaRLD

If SincronizaEstacao(cpEstacaoLocal, cpServidor) Then
   If Not ConfiguraServidorOFFLine(cpEstacaoLocal.nome, txtLoginDnnamuS, txtSenhaDinnamuS, "PRINCIPAL", txtUsuarioDBA, txtSenhaDBA, False) Then
      MsgBox "Não foi possivel montar Repositório Local de Dados " & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "FALHA NA MONTAGEM DO RLD"
   Else
      MsgBox "Repositório Local de Dados montado com SUCESSO." & vbCrLf & vbCrLf & "BOM TRABALHO!!!!!", vbInformation, "RLD OK"
      MontarRepositorioLocal = True
   End If
Else
   MsgBox "Não foi possivel montar Repositório Local de Dados " & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "FALHA NA MONTAGEM DO RLD"
End If



Exit Function
kdjsdkjsk:
MsgBox Err.Description


End Function
Private Sub cmdListaPastaServArq_Click()
On Error Resume Next


txtPastaServArquivo = BuscaDiretorioCPU(Me.hwnd)

If Len(Trim(txtPastaServArquivo)) > 0 Then
   Dim cpServidor As New Computador
   Dim cArquivoNaoEncontrados As String
   cpServidor.nome = cbServidores
   cpServidor.Usuario = txtUsuarioDBA
   cpServidor.senha = txtSenhaDBA
   
   If Not ValidarPastaServArquivo(txtPastaServArquivo, cpServidor) Then Exit Sub
   
Else
   MsgBox "Informe uma pasta valida !!!", vbInformation, "Dados Inconsistentes"
End If



End Sub

Private Sub cmdMontarRepositorio_Click()
On Error GoTo SHDSJHDJS
                        
    Montar_Configura_RLD
    
Exit Sub
SHDSJHDJS:
MsgBox Err.Description
    
End Sub
Function Montar_Configura_RLD() As Boolean
On Error GoTo KSDJSKJDS


If Not MontarRepositorioLocal() Then
   Exit Function
End If


Montar_Configura_RLD = True

Exit Function
KSDJSKJDS:
MsgBox Err.Description & "-Montar_Configura_RLD"
Resume Next

End Function
Private Sub cmdSalvarUserDBA_Click()
On Error GoTo dksjdks

If Len(Trim(txtLoginDinnamuS)) > 0 Or Len(Trim(txtSenhaDinnamuS)) > 0 Then
    If UCase(cmdSalvarUserDBA.Caption) = UCase("&Redefinir Usuario Dinnamus") Then
       SendKeys "{right}"
       If MsgBox(PadC("A T E N Ç Ã O", 50) & vbCrLf & PadC("= = = = = = = ", 50) & vbCrLf & vbCrLf & "O PROCEDIMENTO DE REDEFINIÇÃO DO USUARIO DINNAMUS" & vbCrLf & vbCrLf & "CAUSARA PARALIZAÇÃO DAS ESTAÇÕES QUE UTILIZAM ESTE USUARIO" & vbCrLf & vbCrLf & "NECESSITANDO UMA RECONFIGURAÇÃO DAS MESMAS" & vbCrLf & vbCrLf & vbCrLf & vbCrLf & "DESEJA REALIZAR ESTA OPERAÇÃO ASSIM MESMO ?", vbYesNo + vbInformation, "PROCEDIMENTO DE RISCO") = vbNo Then
          Exit Sub
       End If
    End If

    MensagemStatus "", True
    If ConfiguraServidorOFFLine(cbServidores, txtLoginDnnamuS, txtSenhaDinnamuS, "PRINCIPAL", txtUsuarioDBA, txtSenhaDBA, bUsuarioDinnamusCriado) Then
        If OFFLine_SalvarConfiguracaoDBA(txtUsuarioDBA, txtSenhaDBA, txtLoginDnnamuS, txtSenhaDinnamuS) Then
           MsgBox "Configurações salvas com sucesso !!", vbInformation, "DinnamuS OFFLine"
           cmdSalvarUserDBA.Caption = "&Redefinir Usuario DinnamuS"
           FrameRLD.Enabled = True
        Else
           MsgBox "Não foi possivel salvar as configurações. " & cMensagemProcedimentoNaoConcluido, vbInformation, "DinnamuS OFFLine"
           FrameRLD.Enabled = False
        End If
    Else
       MsgBox "Não foi possivel configurar o servidor" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "Falha no procedimento"
    End If
Else
   MsgBox "Informe usuario/senha validos para realizar este procedimento", vbInformation, "Dados Inválidos"
   
   
End If

Exit Sub
dksjdks:
MsgBox Err.Description

End Sub

Private Sub cmdSalvarUserDinnamus_Click()

End Sub

Private Sub cmdSalvaServidor_Click()
On Error Resume Next

If VerificarServidor_Offline Then
    AtivaControles True
Else
    AtivaControles False
End If

End Sub
Sub AtivaControles(bSituacao As Boolean)
On Error Resume Next

cmdSalvarUserDBA.Enabled = bSituacao
txtLoginDnnamuS.Enabled = bSituacao
txtSenhaDinnamuS.Enabled = bSituacao
lblLogin.Enabled = bSituacao
lblSenha.Enabled = bSituacao

End Sub


Function ValidarPastaServArquivo(cPastaServArquivo As String, cpServidor As Computador) As Boolean
On Error GoTo kdjskdsk
 
If Not InicializaConexaoMaster_Principal(cpServidor.nome, cpServidor.Usuario, cpServidor.senha, "principal") Then Exit Function

cArquivoNaoEncontrados = VerificarPastaServArquivo(txtPastaServArquivo, cpServidor)

FinalizaConexaoMasterPrincipal "principal"

If Trim(cArquivoNaoEncontrados) <> "OK" Then
   cmdBuscarPastaRLD.Enabled = False
   txtPastaRLD.Enabled = False
   If Len(Trim(cArquivoNaoEncontrados)) = 0 Then
      MsgBox "Não foi possivel validar os arquivos" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "Falha na Validação dos Arquivos"
   Else
       MsgBox "O(s) seguinte(s) arquivo(s) não foi(ram) localizado(s): " & vbCrLf & vbCrLf & cArquivoNaoEncontrados & vbCrLf & vbCrLf & "Não será possivel continuar o procedimento de configuração" & vbCrLf & cMensagemContateOSuporte, vbInformation, "Arquivos Essenciais não localizados !!!"
   End If
Else
   MsgBox "Validação realizada com sucesso." & vbCrLf & vbCrLf & "Agora você precisa informar a pasta onde será montado o RLD", vbInformation, "Procedimento OK"
   cmdBuscarPastaRLD.Enabled = True
   txtPastaRLD.Enabled = True
   txtPastaRLD.SetFocus
End If

ValidarPastaServArquivo = True
Exit Function

kdjskdsk:
MsgBox Err.Description & "-ValidarPastaServArquivo"

End Function



Private Sub Command2_Click()
On Error GoTo skdjskjdk
Dim cpServidor As New Computador
Dim cpEstacao  As New Computador
cpServidor.nome = cbServidores
cpServidor.Usuario = txtUsuarioDBA
cpServidor.senha = txtSenhaDBA

cpEstacao.nome = cbServidores
cpEstacao.Usuario = txtUsuarioDBA
cpEstacao.senha = txtSenhaDBA

If RDP_Atualizacao_RLD(cpServidor, cpEstacao, 1) Then
    MsgBox "Repositório Local de Dados atualizado com sucesso !!", vbInformation, "RLD Atualizado OK"
Else
    MsgBox "Não foi possivel Atualizar o RLD" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "RLD Não Atualizado"
End If

Exit Sub
skdjskjdk:
MsgBox Err.Description

End Sub

Private Sub Command3_Click()
Unload Me
End Sub

Function AtualizaComboServidores()
On Error GoTo sdksdkjs

Dim clServidoresSQL As Collection

MensagemStatus "Localizando Servidore(s) SQL ... Aguarde" & vbCrLf, True

Set clServidoresSQL = ListaServidoresSQLServer()
cbServidores.Clear
For i = 1 To clServidoresSQL.Count
    cbServidores.AddItem clServidoresSQL(i)
Next
 
MensagemStatus "Localizado " & clServidoresSQL.Count & " Servidore(s) SQL"


Exit Function
sdksdkjs:
MsgBox Err.Description & "-AtualizaComboServidores"
 

End Function

Private Sub Command4_Click()

AtualizaComboServidores
End Sub
 
Function VerificarServidor_Offline() As Boolean
On Error GoTo DKJFKJDK
Dim cpServidorOFFLine As New Computador
Dim cpServidor As New Computador
Dim cNomeHostLocal As String
cpServidor.nome = cbServidores
cpServidor.Usuario = txtUsuarioDBA
cpServidor.senha = txtSenhaDBA

'Bloqueia configurações posteriores
bUsuarioDinnamusCriado = False
FrameRLD.Enabled = False

MensagemStatus "Verificando servidor " & cbServidores & "...Aguarde" & vbCrLf, True
If OFFLine_VerificarServidorCentral(cpServidor) Then
   MensagemStatus "- SERVIDOR OK" & vbCrLf
Else
   MensagemStatus "< < < SERVIDOR NÃO RESPONDE > > >" & vbCrLf & vbCrLf
   MensagemStatus cMensagemContateOSuporte & vbCrLf
   Exit Function
End If
MensagemStatus vbCrLf
cNomeHostLocal = cGetComputerName
cpServidorOFFLine.nome = Left(cNomeHostLocal, Len(cNomeHostLocal) - 1) & "\central"
cpServidorOFFLine.Usuario = txtUsuarioDBA
cpServidorOFFLine.senha = txtSenhaDBA

MensagemStatus "Verificando Repositório Local de Dados " & cpServidorOFFLine.nome & "...Aguarde" & vbCrLf

If OFFLine_VerificarServidorCentral(cpServidorOFFLine) Then
   MensagemStatus "- RLD OK" & vbCrLf
   VerificarServidor_Offline = True
Else
   MensagemStatus "< < < RLD NÃO RESPONDE > > >" & vbCrLf & vbCrLf
   MensagemStatus cMensagemContateOSuporte & vbCrLf
   Exit Function
End If
MensagemStatus vbCrLf & vbCrLf

txtLoginDnnamuS = VerificaUsuarioDinnamus(cpServidor)
If Len(Trim(txtLoginDnnamuS)) > 0 Then
   bUsuarioDinnamusCriado = True
   FrameRLD.Enabled = True
Else
  bUsuarioDinnamusCriado = False
  FrameRLD.Enabled = False
End If

Exit Function
DKJFKJDK:
MsgBox Err.Description

End Function
Function VerificaUsuarioDinnamus(cpComputador As Computador) As String
On Error GoTo dfkjdkj
Dim cStringConn  As String
Dim cNomeUsuarioDinnamuS As String
Dim bRetorno As Boolean
cStringConn = "Provider=SQLOLEDB.1;Password=" & cpComputador.senha & ";Initial Catalog=PRINCIPAL;Persist Security Info=True;User ID=" & cpComputador.Usuario & ";Data Source=" & cpComputador.nome
MensagemStatus "Procurando usuario da regra DINNAMUS...Aguarde" & vbCrLf


cnConexaoPrincipal.Open cStringConn

bRetorno = VerificaRegraDinnamuS()

If Not bRetorno Then
   MensagemStatus "Regra DinnamuS não localizada" & vbCrLf & vbCrLf
   MensagemStatus "<<< FAVOR CRIAR O USUARIO DINNAMUS >>>" & vbCrLf
   txtLoginDnnamuS = ""
   txtSenhaDinnamuS = ""
   txtLoginDnnamuS.Locked = False
   txtLoginDnnamuS.SetFocus
Else
    cNomeUsuarioDinnamuS = VerificaUsuarioDinnamus_OFFline()
    If Len(Trim(cNomeUsuarioDinnamuS)) = 0 Then
       MensagemStatus "Usuario da regra DinnamuS não localizado" & vbCrLf & vbCrLf
       MensagemStatus "<<< FAVOR CRIAR O USUARIO DINNAMUS >>>" & vbCrLf
       txtLoginDnnamuS.Locked = False
       txtLoginDnnamuS.Enabled = True
       txtSenhaDinnamuS.Enabled = True
       cmdSalvarUserDBA.Enabled = True
       
       txtSenhaDinnamuS = ""
       txtLoginDnnamuS.SetFocus
       cmdSalvarUserDBA.Caption = "&Definir Usuario Dinnamus"
       
    Else
       MensagemStatus "Usuario da regra DinnamuS localizado [" & cNomeUsuarioDinnamuS & "]" & vbCrLf
       cmdSalvarUserDBA.Caption = "&Redefinir Usuario Dinnamus"
       txtLoginDnnamuS.Locked = True
    End If
End If

cnConexaoPrincipal.Close
Set cnConexaoPrincipal = Nothing

VerificaUsuarioDinnamus = cNomeUsuarioDinnamuS

Exit Function
dfkjdkj:
MsgBox Err.Description & "-VerificaUsuarioDinnamus"
Resume Next
 
End Function

Private Sub Command5_Click()

End Sub

Private Sub Form_Activate()
    
    lstDisponiveis.AddItem ListaEstacoesOffDisponiveis()
    
End Sub

Function ListaEstacoesOffDisponiveis() As String
On Error GoTo dskdjskj
'Implementa codigo de localizacao de estaçoes offline respondendo

ListaEstacoesOffDisponiveis = "matriz\central"

Exit Function
dskdjskj:
MsgBox Err.Description & "-ListaEstacoesOffDisponiveis"

End Function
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

    lbMensagem.Caption = "Localizando arquivos de configurações."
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
        If MsgBox("Não foi possível iniciar o sistema DinnamuS." & vbCrLf & "Você deseja tentar nomavente?", vbQuestion + vbYesNo, "Automação DinnamuS") = vbNo Then
            End
        End If
        DoEvents
        DadosConfiguracao = BuscaStringConexao
    Wend
    vSource = DadosConfiguracao(1)
    vCatalog = DadosConfiguracao(2)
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


Private Sub txtPastaServArquivo_LostFocus()

If Len(Trim(txtPastaServArquivo)) > 0 Then cmdListaPastaServArq_Click
   
End Sub
