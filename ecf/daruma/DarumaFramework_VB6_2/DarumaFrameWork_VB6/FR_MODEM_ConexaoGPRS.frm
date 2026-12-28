VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form FR_MODEM_ConexaoGPRS 
   Caption         =   "Conexão GPRS"
   ClientHeight    =   9840
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9855
   LinkTopic       =   "Form1"
   ScaleHeight     =   9840
   ScaleWidth      =   9855
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox TB_senha 
      Height          =   375
      Left            =   4800
      TabIndex        =   38
      Text            =   "XXXXXXX.XXX.XXX"
      Top             =   840
      Width           =   2655
   End
   Begin VB.TextBox TB_usuario 
      Height          =   375
      Left            =   4800
      TabIndex        =   37
      Text            =   "XXXXXXX.XXX.XXX"
      Top             =   360
      Width           =   2655
   End
   Begin VB.TextBox TB_ipcliente 
      Height          =   375
      Left            =   1200
      TabIndex        =   36
      Text            =   "XXX.XXX.XXX.XXX"
      Top             =   1320
      Width           =   2535
   End
   Begin VB.TextBox TB_ipservidor 
      Height          =   375
      Left            =   1200
      TabIndex        =   35
      Text            =   "XXX.XXX.XXX.XXX"
      Top             =   840
      Width           =   2535
   End
   Begin VB.TextBox TX_msg 
      Height          =   4695
      Left            =   5040
      ScrollBars      =   2  'Vertical
      TabIndex        =   23
      Top             =   2400
      Width           =   4455
   End
   Begin VB.Frame Frame3 
      Height          =   4935
      Left            =   240
      TabIndex        =   22
      Top             =   2280
      Width           =   4695
      Begin VB.CommandButton BT_eConfigurarClienteGprs 
         Caption         =   "eConfigurarClienteGprs_MODEM_DarumaFramework"
         Height          =   615
         Left            =   120
         TabIndex        =   28
         Top             =   1320
         Width           =   4455
      End
      Begin VB.CommandButton BT_eRealizarConexaoClienteGprs 
         Caption         =   "eRealizarConexaoClienteGprs_MODEM_DarumaFramework"
         Height          =   615
         Left            =   120
         TabIndex        =   27
         Top             =   2040
         Width           =   4455
      End
      Begin VB.CommandButton BT_tEnviarDadosGprs2 
         Caption         =   "tEnviarDadosGprs_MODEM_DarumaFramework"
         Height          =   615
         Left            =   120
         TabIndex        =   26
         Top             =   2760
         Width           =   4455
      End
      Begin VB.CommandButton BT_rReceberDadosGprs2 
         Caption         =   "rReceberDadosGprs_MODEM_DarumaFramework"
         Height          =   615
         Index           =   1
         Left            =   120
         TabIndex        =   25
         Top             =   3480
         Width           =   4455
      End
      Begin VB.CommandButton BT_Limpar2 
         Caption         =   "Limpar"
         Height          =   615
         Index           =   1
         Left            =   120
         TabIndex        =   24
         Top             =   4200
         Width           =   4455
      End
      Begin VB.Label LB_conectado2 
         Caption         =   "MODEM2 conectado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   495
         Left            =   120
         TabIndex        =   33
         Top             =   840
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.Label LB_nconectado2 
         Caption         =   "MODEM2 não conectado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   480
         Width           =   2655
      End
   End
   Begin VB.CommandButton BT_rObterConexaoGprs 
      Caption         =   "rObterConexaoGprs_MODEM_DarumaFramework"
      Height          =   615
      Index           =   3
      Left            =   5160
      TabIndex        =   21
      Top             =   7680
      Width           =   4455
   End
   Begin VB.CommandButton BT_rObterStatusConexaoGprs 
      Caption         =   "rObterStatusConexaoGprs_MODEM_DarumaFramework"
      Height          =   615
      Index           =   2
      Left            =   240
      TabIndex        =   20
      Top             =   7680
      Width           =   4575
   End
   Begin VB.Frame Frame2 
      Height          =   4935
      Left            =   240
      TabIndex        =   12
      Top             =   2280
      Width           =   4695
      Begin VB.CommandButton BT_Limpar 
         Caption         =   "Limpar"
         Height          =   615
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   4200
         Width           =   4455
      End
      Begin VB.CommandButton BT_rReceberDadosGprs 
         Caption         =   "rReceberDadosGprs_MODEM_DarumaFramework"
         Height          =   615
         Index           =   0
         Left            =   120
         TabIndex        =   17
         Top             =   3480
         Width           =   4455
      End
      Begin VB.CommandButton BT_tEnviarDadosGprs 
         Caption         =   "tEnviarDadosGprs_MODEM_DarumaFramework"
         Height          =   615
         Left            =   120
         TabIndex        =   16
         Top             =   2760
         Width           =   4455
      End
      Begin VB.CommandButton BT_eAguardarConexaoGprs 
         Caption         =   "eAguardarConexaoGprs_MODEM_DarumaFramework"
         Height          =   615
         Left            =   120
         TabIndex        =   15
         Top             =   2040
         Width           =   4455
      End
      Begin VB.CommandButton BT_eAtivarServidorGprs 
         Caption         =   "eAtivarServidorGprs_MODEM_DarumaFramework"
         Height          =   615
         Left            =   120
         TabIndex        =   14
         Top             =   1320
         Width           =   4455
      End
      Begin VB.CommandButton BT_eConfigurarServidorGprs 
         Caption         =   "eConfigurarServidorGprs_MODEM_DarumaFramework"
         Height          =   615
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   600
         Width           =   4455
      End
      Begin VB.Label LB_conectado1 
         Caption         =   "MODEM1 conectado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   360
         TabIndex        =   32
         Top             =   240
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.Label LB_nconectado1 
         Caption         =   "MODEM1 não conectado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   240
         Width           =   2655
      End
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   8040
      TabIndex        =   11
      Top             =   9240
      Width           =   1695
   End
   Begin ComctlLib.TabStrip TabStrip2 
      Height          =   5415
      Left            =   120
      TabIndex        =   10
      Top             =   1920
      Width           =   9615
      _ExtentX        =   16960
      _ExtentY        =   9551
      _Version        =   327682
      BeginProperty Tabs {0713E432-850A-101B-AFC0-4210102A8DA7} 
         NumTabs         =   2
         BeginProperty Tab1 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "(Servidor) MODEM1"
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {0713F341-850A-101B-AFC0-4210102A8DA7} 
            Caption         =   "(Cliente) MODEM2"
            Object.Tag             =   ""
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Frame Gerais 
      Caption         =   "Gerais"
      Height          =   1695
      Left            =   120
      TabIndex        =   9
      Top             =   7440
      Width           =   9615
      Begin VB.CommandButton BT_eFinalizarConexaoGprs 
         Caption         =   "eFinalizarConexaoGprs_MODEM_DarumaFramework"
         Height          =   615
         Index           =   1
         Left            =   120
         TabIndex        =   19
         Top             =   960
         Width           =   4575
      End
   End
   Begin VB.CommandButton BT_limparconf 
      Caption         =   "Limpar Configurações"
      Height          =   375
      Index           =   2
      Left            =   7680
      TabIndex        =   8
      Top             =   1320
      Width           =   1935
   End
   Begin VB.CommandButton BT_enviarconf 
      Caption         =   "Enviar Configurações"
      Height          =   375
      Index           =   1
      Left            =   7680
      TabIndex        =   7
      Top             =   840
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      Caption         =   "Configuração (no XML/Registry)"
      Height          =   1695
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9615
      Begin VB.TextBox TB_apn 
         Height          =   375
         Left            =   1080
         TabIndex        =   34
         Text            =   "XXXXX"
         Top             =   240
         Width           =   2535
      End
      Begin VB.CommandButton BT_lerconf 
         Caption         =   "Ler Configurações"
         Height          =   375
         Index           =   0
         Left            =   7560
         TabIndex        =   6
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label5 
         Caption         =   "<Senha>"
         Height          =   375
         Left            =   3840
         TabIndex        =   5
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label4 
         Caption         =   "<Usuario>"
         Height          =   255
         Left            =   3840
         TabIndex        =   4
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "<IpCliente>"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label2 
         Caption         =   "<IpServidor>"
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "<Apn>"
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.Label Label6 
      Caption         =   "MODEM1 não conectado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   255
      Left            =   480
      TabIndex        =   31
      Top             =   2520
      Width           =   2655
   End
End
Attribute VB_Name = "FR_MODEM_ConexaoGPRS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_eAguardarConexaoGprs_Click()
iRetorno = eAguardarConexaoGprs_MODEM_DarumaFramework()
If iRetorno = 1 Then
MsgBox "Conexão realizada com sucesso!", vbInformation, "Daruma DLL Framework"
Else
MsgBox "Erro na configuração de Servidor! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_eAtivarServidorGprs_Click()
iRetorno = eAtivarServidorGprs_MODEM_DarumaFramework()
If iRetorno = 1 Then
MsgBox "Configuração Servidor realizada com sucesso!", vbInformation, "Daruma DLL Framework"
LB_conectado1.Visible = True
LB_nconectado1.Visible = False
Else
MsgBox "Erro na configuração de Servidor! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_eConfigurarClienteGprs_Click()
iRetorno = eConfigurarClienteGprs_MODEM_DarumaFramework()
If iRetorno = 1 Then
MsgBox "Configuração Cliente realizada com sucesso! ", vbInformation, "Daruma DLL Framework"
Else
MsgBox "Erro na Configuração do Cliente! " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_eConfigurarServidorGprs_Click(Index As Integer)
iRetorno = eConfigurarServidorGprs_MODEM_DarumaFramework()
If iRetorno = 1 Then
MsgBox "Configuração Servidor realizada com sucesso!", vbInformation, "Daruma DLL Framework"
Else
MsgBox "Erro na configuração de Servidor! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_eFinalizarConexaoGprs_Click(Index As Integer)
iRetorno = eFinalizarConexaoGprs_MODEM_DarumaFramework()
If iRetorno = 1 Then
MsgBox "Conexão finalizada com Sucesso!", vbInformation, "Daruma DLL Framework"
LB_conectado1.Visible = False
LB_conectado2.Visible = False
LB_nconectado1.Visible = True
LB_nconectado2.Visible = True
Else
MsgBox "Erro do método! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_enviarconf_Click(Index As Integer)
Dim sApn As String
Dim sIpCliente As String
Dim sIpServidor As String
Dim sSenha As String
Dim sUsuario As String

sApn = TB_apn.Text
sIpCliente = TB_ipcliente.Text
sIpServidor = TB_ipservidor.Text
sSenha = TB_senha.Text
sUsuario = TB_usuario.Text

iRetorno = regAlterarValor_Daruma("MODEM\Apn", sApn)
iRetorno = regAlterarValor_Daruma("MODEM\IpCliente", sIpCliente)
iRetorno = regAlterarValor_Daruma("MODEM\IpServidor", sIpServidor)
iRetorno = regAlterarValor_Daruma("MODEM\Senha", sSenha)
iRetorno = regAlterarValor_Daruma("MODEM\Usuario", sUsuario)

MsgBox "Configuração Realizada! ", vbInformation, "Daruma DLL Framework"
End Sub

Private Sub BT_eRealizarConexaoClienteGprs_Click()
iRetorno = eRealizarConexaoClienteGprs_MODEM_DarumaFramework()
If iRetorno = 1 Then
MsgBox "Configuração Cliente realizada com sucesso! ", vbInformation, "Daruma DLL Framework"
LB_conectado2.Visible = True
LB_nconectado2.Visible = False
Else
MsgBox "Erro na Configuração do Cliente! ", vbInformation, "Daruma DLL Framework"
End If

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_lerconf_Click(Index As Integer)
Dim sApn As String
Dim sIpCliente As String
Dim sIpServidor As String
Dim sSenha As String
Dim sUsuario As String

sApn = Space(100)
sIpCliente = Space(100)
sIpServidor = Space(100)
sSenha = Space(100)
sUsuario = Space(100)

iRetorno = regRetornaValorChave_DarumaFramework("MODEM", "Apn", sApn)
TB_apn.Text = sApn
iRetorno = regRetornaValorChave_DarumaFramework("MODEM", "IpCliente", sIpCliente)
TB_ipcliente.Text = sIpCliente
iRetorno = regRetornaValorChave_DarumaFramework("MODEM", "IpServidor", sIpServidor)
TB_ipservidor.Text = sIpServidor
iRetorno = regRetornaValorChave_DarumaFramework("MODEM", "Senha", sSenha)
TB_senha.Text = sSenha
iRetorno = regRetornaValorChave_DarumaFramework("MODEM", "Usuario", sUsuario)
TB_usuario.Text = sUsuario

MsgBox "Leitura Realizada! ", vbInformation, "Daruma DLL Framework"

End Sub

Private Sub BT_Limpar_Click(Index As Integer)
TX_msg.Text = ""
End Sub

Private Sub BT_Limpar2_Click(Index As Integer)
TX_msg.Text = ""
End Sub

Private Sub BT_limparconf_Click(Index As Integer)
TB_apn.Text = ""
TB_ipcliente.Text = ""
TB_ipservidor.Text = ""
TB_senha.Text = ""
TB_usuario.Text = ""
End Sub

Private Sub BT_rObterConexaoGprs_Click(Index As Integer)
 Dim sIpConexao As String
 sIpConexao = Space(15)
iRetorno = rObterIpConexaoGprs_MODEM_DarumaFramework(sIpConexao)
If iRetorno = 1 Then
MsgBox "IP detectado: " + sIpConexao, vbInformation, "Daruma DLL Framework"
Else
MsgBox "Erro do método! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_rObterStatusConexaoGprs_Click(Index As Integer)
iRetorno = rObterStatusConexaoGprs_MODEM_DarumaFramework()
If iRetorno = 1 Then
MsgBox "Status ok!", vbInformation, "Daruma DLL Framework"
Else
MsgBox "Erro do método! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_rReceberDadosGprs_Click(Index As Integer)
Dim sDados As String
sDados = Space(1000)
iRetorno = rReceberDadosGprs_MODEM_DarumaFramework(sDados)
If iRetorno = 1 Then
MsgBox "Dados recebido com sucesso!", vbInformation, "Daruma DLL Framework"
TB_msg.Text = TB_msg.Text + "Recebendo.. " + sDados
Else
MsgBox "Erro no recebimento! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_rReceberDadosGprs2_Click(Index As Integer)
Dim sDados As String
sDados = Space(1000)
iRetorno = rReceberDadosGprs_MODEM_DarumaFramework(sDados)
If iRetorno = 1 Then
MsgBox "Dados recebido com sucesso!", vbInformation, "Daruma DLL Framework"
TB_msg.Text = TB_msg.Text + "Recebendo.. " + sDados
Else
MsgBox "Erro no recebimento! Retorno: " + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_tEnviarDadosGprs_Click()
Dim sDados As String
sDados = InputBox("DarumaFramework", "Texto que será enviado: ", "Digite aqui...")
iRetorno = tEnviarDadosGprs_MODEM_DarumaFramework(sDados)

If iRetorno = 1 Then
MsgBox "Envio de Dados realizado com sucesso!", vbInformation, "Daruma DLL Framework"
TB_msg.Text = TB_msg.Text + "Enviando.. " + sDados
Else
MsgBox "Erro no envio!" + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub BT_tEnviarDadosGprs2_Click()
Dim sDados As String
sDados = InputBox("DarumaFramework", "Texto que será enviado: ", "Digite aqui...")
iRetorno = tEnviarDadosGprs_MODEM_DarumaFramework(sDados)

If iRetorno = 1 Then
MsgBox "Envio de Dados realizado com sucesso!", vbInformation, "Daruma DLL Framework"
TB_msg.Text = TB_msg.Text + "Enviando.. " + sDados
Else
MsgBox "Erro no envio!" + Conversion.CStr(iRetorno), vbInformation, "Daruma DLL Framework"
End If
End Sub

Private Sub Form_Load()
Frame2.Visible = True
Frame3.Visible = False
End Sub

Private Sub TabStrip2_Click()
If TabStrip2.SelectedItem.Index = 1 Then
Frame2.Visible = True
Frame3.Visible = False
ElseIf TabStrip2.SelectedItem.Index = 2 Then
Frame2.Visible = False
Frame3.Visible = True
End If
End Sub
