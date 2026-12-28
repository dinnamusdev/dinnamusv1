VERSION 5.00
Begin VB.Form frmPrincipal 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Transmissor & Receptor"
   ClientHeight    =   2085
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10470
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2085
   ScaleWidth      =   10470
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer TimerEnvio 
      Enabled         =   0   'False
      Interval        =   1
      Left            =   0
      Top             =   0
   End
   Begin VB.CommandButton cmdIniciarServico 
      BackColor       =   &H00FFFFFF&
      Caption         =   "INICIAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   6345
      Picture         =   "Transmissor.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   945
      Width           =   1425
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   10485
      Begin VB.CommandButton cmdLog 
         Caption         =   "Log"
         Height          =   315
         Left            =   150
         TabIndex        =   11
         Top             =   1650
         Width           =   600
      End
      Begin VB.CommandButton cmdGerenciarReceber 
         BackColor       =   &H00FFFFFF&
         Caption         =   "RECEBER"
         DisabledPicture =   "Transmissor.frx":03CE
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   9090
         Picture         =   "Transmissor.frx":0A96
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1035
         Width           =   1305
      End
      Begin VB.CommandButton cmdGerenciarEnvio 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ENVIAR"
         DisabledPicture =   "Transmissor.frx":0F05
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   7770
         Picture         =   "Transmissor.frx":15CD
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1035
         Width           =   1305
      End
      Begin VB.CommandButton cmdPararServico 
         BackColor       =   &H00FFFFFF&
         Caption         =   "PARAR"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   4935
         Picture         =   "Transmissor.frx":19F9
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1035
         Width           =   1380
      End
      Begin VB.CommandButton cmdConfig 
         BackColor       =   &H00FFFFFF&
         Caption         =   "CONFIGURAR"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Left            =   3555
         Picture         =   "Transmissor.frx":1DB5
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1035
         Width           =   1380
      End
      Begin VB.CommandButton cmdMinimizar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "_"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   9555
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   180
         Width           =   435
      End
      Begin VB.CommandButton cmdFechar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "X"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   9990
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   180
         Width           =   435
      End
      Begin VB.Label lblStatus 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "STATUS:  INICIANDO...."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   7935
         TabIndex        =   5
         Top             =   630
         Width           =   2520
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1800
         Left            =   120
         Picture         =   "Transmissor.frx":205B
         Stretch         =   -1  'True
         Top             =   195
         Width           =   3435
      End
      Begin VB.Label lblLoja 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "LOJA:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   3570
         TabIndex        =   3
         Top             =   630
         Width           =   4350
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "INTEGRADOR DINNAMUS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3570
         TabIndex        =   1
         Top             =   195
         Width           =   6015
      End
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bFormActive As Boolean
Public nCodigoLoja As Integer

Private Sub cmdConfig_Click()
Timer_Status False
Me.Enabled = False

frmConfig.nCodigoLoja = nCodigoLoja


frmConfig.Show , Me



Timer_Status True
End Sub
Function Timer_Status(bStatus As Boolean)
TimerEnvio.Enabled = bStatus
frmEnviar.TimerEnvio.Enabled = bStatus
End Function
Private Sub cmdFechar_Click()

End

End Sub

Private Sub cmdGerenciarEnvio_Click()
On Error GoTo kdjskdjsk
    
Set frmEnviar.dbgEnvio.DataSource = ListarFilaEnvio("", nCodigoLoja)

Set frmEnviar.dbgEnviando_Arquivos.DataSource = ListarFilaEnvio("ENVIADO", nCodigoLoja)
    
frmEnviar.Show , Me

Exit Sub
kdjskdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdGerenciarReceber_Click()
frmReceber.Show , Me
End Sub
Private Function IniciarServidores() As Boolean

If Not POP_Conectado Then
   If Not Transmissor_IniciarServidoresDeConectividade_POP Then
       'MsgBox "O(s) servidores de recepção(pop) não estão respondendo. A Recepção está interrompida", vbExclamation
       Log_Gravar "ERRO: O(s) servidores de recepção(pop) não estão respondendo. A Recepção está interrompida"
       cmdGerenciarReceber.Enabled = False
       frmReceber.TimerEnvio.Enabled = False
       POP_Conectado = False
       'Exit Function
   Else
      Log_Gravar "INFO: Servidor POP iniciado com sucesso"
      cmdGerenciarReceber.Enabled = True
      POP_Conectado = True
   End If
       
End If
   
If Not SMTP_OK Then
   If Not Transmissor_IniciarServidoresDeConectividade_SMTP(True) Then
      Log_Gravar "ERRO: O(s) servidores de envio(smtp) não estão respondendo. A Transmissão está interrompida"
      cmdGerenciarEnvio.Enabled = False
      TimerEnvio.Enabled = False
      frmEnviar.TimerEnvio.Enabled = False
      SMTP_OK = False
      'Exit Function
   Else
      Log_Gravar "INFO: Servidor SMTP iniciado com sucesso"
      cmdGerenciarEnvio.Enabled = True
      SMTP_OK = True
   End If
End If

If SMTP_OK = False And POP_Conectado = False Then
   TimerEnvio.Enabled = False
Else
  TimerEnvio.Enabled = True
End If


IniciarServidores = True

End Function
Private Sub cmdIniciarServico_Click()
On Error GoTo kjdksjk
If Not IniciarServidores Then Exit Sub

If Not SMTP_OK And Not POP_Conectado Then
   TimerEnvio.Enabled = False
   Exit Sub
End If

TimerEnvio.Interval = 1
TimerEnvio.Enabled = True
TimerEnvio.Interval = 5000
cmdPararServico.Enabled = True
cmdIniciarServico.Enabled = False
lblStatus = "STATUS : " & IIf(TimerEnvio.Enabled, "INICIADO", "PARADO")
Bloquear_LiberarComponentes True
frmEnviar.TimerEnvio = TimerEnvio
frmReceber.TimerEnvio = TimerEnvio
Exit Sub
kjdksjk:
MsgBox Err.Description
End Sub

Private Sub cmdLog_Click()
frmLogAtividades.Show , Me
End Sub

Private Sub cmdMinimizar_Click()
Me.WindowState = 1
End Sub

Private Sub cmdPararServico_Click()
TimerEnvio.Enabled = False
frmEnviar.TimerEnvio = TimerEnvio
frmReceber.TimerEnvio = TimerEnvio
cmdPararServico.Enabled = False
cmdIniciarServico.Enabled = True
lblStatus = "STATUS : " & IIf(TimerEnvio.Enabled, "INICIADO", "PARADO")
Bloquear_LiberarComponentes False
POP_DesLigarServidor
SMTP_DesligarServidor
End Sub


Private Sub Form_Activate()
On Error GoTo jasdkajsk


If Not bFormActive Then
    
    bFormActive = True
    
    If Not IniciarUI Then Unload Me
    
    Log_Iniciar Date
        
    
    If Not Transmissor_CarregarCFG(nCodigoLoja) Then Unload Me
    
    If rstCFG.RecordCount > 0 Then
        IniciarServidores
    Else
        If MsgBox("O(s) servidores de conectividade não estão configurados. Deseja iniciar a configuração do transmissor ?", vbQuestion + vbYesNo) = vbYes Then
          cmdConfig_Click
        Else
           End
        End If
    End If
            
    Bloquear_LiberarComponentes False
    If TimerEnvio.Enabled Then
       TimerEnvio.Enabled = True
    
       cmdPararServico.Enabled = True
       cmdIniciarServico.Enabled = False
       'cmdIniciarServico_Click
       
    Else
        lblStatus = "STATUS : PARADO(LOG)"
        cmdPararServico.Enabled = False
        cmdIniciarServico.Enabled = True
    End If

    
    bFormActive = True
Else
    bFormActive = True
End If
    

Exit Sub
jasdkajsk:
MsgBox Err.Description

End Sub


Private Sub Frame2_DragDrop(Source As Control, X As Single, y As Single)

End Sub

Private Sub Timer1_Timer()
Debug.Print "Timer1 " & Time
End Sub

Private Sub Form_Unload(Cancel As Integer)
POP_DesLigarServidor
End Sub

Private Sub TimerEnvio_Timer()
On Error GoTo skdjskjk
Dim rstTmpEnviar As New ADODB.Recordset
lblStatus = "STATUS : " & IIf(TimerEnvio.Enabled, "INICIADO", "PARADO")


If Not frmEnviar.Visible Then
    Set rstTmpEnviar = ListarFilaEnvio("", nCodigoLoja)

    Set frmEnviar.dbgEnvio.DataSource = rstTmpEnviar

    Set frmEnviar.dbgEnviando_Arquivos.DataSource = ListarFilaEnvio("ENVIADO", nCodigoLoja)
End If

If Not cmdConfig.Enabled Then

    Bloquear_LiberarComponentes True
    
End If
frmEnviar.TimerEnvio.Interval = TimerEnvio.Interval
frmEnviar.TimerEnvio.Enabled = TimerEnvio.Enabled
frmReceber.TimerEnvio.Interval = TimerEnvio.Interval
frmReceber.TimerEnvio.Enabled = TimerEnvio.Enabled

'TimerEnvio.Enabled = 5000


Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Function IniciarUI() As Boolean
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset


nCodigoLoja = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva")

Set rstTmp = getDao.GerarResultSet("select nome from lojas where codigo=" & nCodigoLoja)

If rstTmp.RecordCount > 0 Then
   lblLoja = "LOJA: (" & nCodigoLoja & ") " & rstTmp.Fields("nome").Value
Else
    MsgBox "Os paramêtros de configuração do sistema não estão corretos[Loja Atual]", vbExclamation
    End
End If


IniciarUI = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function Bloquear_LiberarComponentes(bStatus As Boolean)
On Error GoTo skdjskj

cmdConfig.Enabled = bStatus
If SMTP_OK Then
    cmdGerenciarEnvio.Enabled = bStatus
End If
If POP_Conectado Then
    cmdGerenciarReceber.Enabled = bStatus
End If


Exit Function
skdjskj:
MsgBox Err.Description

End Function

