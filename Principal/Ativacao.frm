VERSION 5.00
Begin VB.Form Ativacao 
   BackColor       =   &H80000007&
   BorderStyle     =   0  'None
   Caption         =   "Ativação"
   ClientHeight    =   2730
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   LinkTopic       =   "Form2"
   ScaleHeight     =   2730
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Fechar"
      Height          =   435
      Left            =   420
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1905
      Width           =   1635
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H0000FFFF&
      Caption         =   "&Ativar"
      Height          =   435
      Left            =   2820
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1890
      Width           =   1635
   End
   Begin VB.ComboBox CDROM 
      Height          =   315
      ItemData        =   "Ativacao.frx":0000
      Left            =   3345
      List            =   "Ativacao.frx":001C
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1185
      Width           =   1005
   End
   Begin VB.ComboBox DISQUETE 
      Height          =   315
      ItemData        =   "Ativacao.frx":0049
      Left            =   3360
      List            =   "Ativacao.frx":0053
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   615
      Width           =   1005
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   15
      X2              =   4635
      Y1              =   2550
      Y2              =   2550
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      Caption         =   "Informe a Letra da Unidade De CD-ROM"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   165
      TabIndex        =   4
      Top             =   1200
      Width           =   3135
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      Caption         =   "Informe a Letra do Disco Flexivel"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   165
      TabIndex        =   3
      Top             =   615
      Width           =   3135
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   30
      X2              =   4650
      Y1              =   390
      Y2              =   390
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "SUA INSTALAÇÃO PRECISA SER ATIVADA."
      ForeColor       =   &H0000FFFF&
      Height          =   255
      Left            =   15
      TabIndex        =   0
      Top             =   75
      Width           =   4650
   End
End
Attribute VB_Name = "Ativacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
On Error GoTo skjdsdksj
If Len(Trim(CDROM)) = 0 Then
   MsgBox "Informe a unidade de CD"
   Exit Sub
End If

If Len(Trim(DISQUETE)) = 0 Then
   MsgBox "Informe a unidade de Disquete"
   Exit Sub
End If
cSerialCD = GetSerialNumber(CDROM)
cSerialDisquete = GetSerialNumber(DISQUETE)
If cSerialDisquete = "0-0" Then
    MsgBox "Insira o disquete na unidade Selecionada!"
    Exit Sub
End If

If cSerialCD = "0-0" Then
    MsgBox "Insira o CDROM na unidade Selecionada!"
    Exit Sub
End If
If MsgBox("Confirma a ATIVAÇÃO da Instalação ?", vbYesNo + vbInformation) = vbNo Then
   Exit Sub
End If
bInstalacaoValida = VerificaValidadeDaInstalacao(DISQUETE, CDROM, cSerialDisquete, cSerialCD)
If bInstalacaoValida Then
   Unload Me
End If

Exit Sub
skjdsdksj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
    Unload Me
End
End Sub

