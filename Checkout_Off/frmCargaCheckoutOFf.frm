VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form off_frmCargaCheckout 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   3285
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4845
   LinkTopic       =   "Form2"
   ScaleHeight     =   3285
   ScaleWidth      =   4845
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   300
      Left            =   1200
      TabIndex        =   1
      Top             =   2220
      Width           =   3510
      _ExtentX        =   6191
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComctlLib.ProgressBar ProgressBar2 
      Height          =   300
      Left            =   120
      TabIndex        =   2
      Top             =   2850
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.Label lblTabela 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   165
      Left            =   165
      TabIndex        =   4
      Top             =   2595
      Width           =   4380
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Tarefa Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   165
      Left            =   90
      TabIndex        =   3
      Top             =   2280
      Width           =   1350
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Carregando CheckOut...Aguarde"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   210
      TabIndex        =   0
      Top             =   1620
      Width           =   4305
   End
   Begin VB.Image Image1 
      Height          =   1260
      Left            =   0
      Picture         =   "frmCargaCheckoutOFf.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   4560
   End
End
Attribute VB_Name = "off_frmCargaCheckout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Activate()
On Error GoTo sdkjskj

Dim bModoTrabalho As Boolean
Dim bIniciarOK As Boolean
Dim bForcaEntradaModoOff As Boolean

bForcaEntradaModoOff = False

While Not bIniciarOK
      
      If IniciarAppOff(ProgressBar1, ProgressBar2, lblTabela, bForcaEntradaModoOff) Then
         bModoTrabalho = CheckOut_Off_ModoTrabalho()
         bIniciarOK = True
      Else
         MsgBox Checkout_OFF_MensagemUsuario, vbExclamation, "SERVIDOR NÃO RESPONDE"
         Dim dDataUltimoSinc As Date
         dDataUltimoSinc = Checkout_OFF_UltimoSincronismosRealizados()
         If dDataUltimoSinc <> CDate("01/01/01") Then
            If MsgBox("O último sincronismo desta estação foi realizada em " & dDataUltimoSinc & vbCrLf & vbCrLf & "Deseja continuar?", vbInformation + vbYesNo, "Servidor OFF-LINE") = vbYes Then
               bForcaEntradaModoOff = True
            Else
                Unload Me
                End
            End If
         Else
            MsgBox "Ainda não foi realizado nenhum sincronismo com o servidor. O Sistema será encerrado", vbExclamation
            Unload Me
            End
         End If
      End If
Wend
Unload Me
off_frmLogin.Show
        
Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub



