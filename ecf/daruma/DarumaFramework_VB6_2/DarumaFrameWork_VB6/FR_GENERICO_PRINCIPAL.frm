VERSION 5.00
Begin VB.Form FR_GENERICO_PRINCIPAL 
   Caption         =   "DarumaFramework - Generico"
   ClientHeight    =   4320
   ClientLeft      =   225
   ClientTop       =   855
   ClientWidth     =   10710
   LinkTopic       =   "Form1"
   ScaleHeight     =   4320
   ScaleWidth      =   10710
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   9600
      TabIndex        =   4
      Top             =   2160
      Width           =   975
   End
   Begin VB.PictureBox Pic_Painel 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      DrawStyle       =   5  'Transparent
      ForeColor       =   &H80000008&
      Height          =   1695
      Left            =   0
      ScaleHeight     =   1665
      ScaleWidth      =   10905
      TabIndex        =   0
      Top             =   2640
      Width           =   10935
      Begin VB.Label LB_DLL_Dual 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DLL: DarumaFramework.dll"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   240
         TabIndex        =   2
         Top             =   1080
         Width           =   3600
      End
      Begin VB.Label LB_INFiscal 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Generico"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   1425
      End
      Begin VB.Image I_DDC_Dual 
         Height          =   1200
         Left            =   7920
         Picture         =   "FR_GENERICO_PRINCIPAL.frx":0000
         Top             =   360
         Width           =   2790
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Duvidas? Ligue Gratuito! - 0800 770 33 20"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   240
      TabIndex        =   3
      Top             =   2280
      Width           =   5520
   End
   Begin VB.Menu Abrir_porta 
      Caption         =   "Abrir Porta de Comunicação "
      Begin VB.Menu eAbrirSerial_Daruma 
         Caption         =   "eAbrirSerial_Daruma"
      End
   End
   Begin VB.Menu enviar_dados 
      Caption         =   "Enviar Dados "
      Begin VB.Menu tenviar 
         Caption         =   "tEnviarDados_Daruma"
      End
   End
   Begin VB.Menu receber_dados 
      Caption         =   "Receber Dados "
      Begin VB.Menu rreceber_dados 
         Caption         =   "rReceberDados_Daruma"
      End
   End
   Begin VB.Menu fechar_porta 
      Caption         =   "Fechar Porta de Comunicação"
      Begin VB.Menu fechar_serial 
         Caption         =   "eFecharSerial_Daruma"
      End
   End
End
Attribute VB_Name = "FR_GENERICO_PRINCIPAL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me

End Sub

Private Sub eAbrirSerial_Daruma_Click()
Dim i_Retorno As Integer
Dim Srt_Porta As String
Dim Str_Velocidade As String

'Str_Porta = Space(5)
'Str_Velocidade = Space(6)

Str_Porta = InputBox("DarumaFramework", "Entre com o nome da porta", "COM1")
Str_Velocidade = InputBox("DarumaFramework", "Entre com a velocidade da porta", "9600")

'i_Retorno = eAbrirSerial_Daruma(Str_Porta, Str_Velocidade)


If (i_Retorno = 1) Then
MsgBox (" Retorno do Método = 1, executado com Sucesso!")

Else

MsgBox (" Erro executar função, Erro = " = CStr(i_Retorno))

End If

End Sub

Private Sub fechar_serial_Click()
Dim iRetorno As Integer

iRetorno = eFecharSerial_Daruma()

If (iRetorno <> 1) Then

MsgBox ("Erro ao executar função, Erro = " + CStr(iRetorno))

Else

MsgBox ("Executado com Sucesso!")

End If

End Sub

Private Sub rreceber_dados_Click()
Dim iRetorno As Integer
Dim Buffer As String

Buffer = Space(100)



iRetorno = rReceberDados_Daruma(Buffer)

If (iRetorno <> 1) Then

MsgBox ("Erro ao executar função, Erro = " + CStr(iRetorno))

Else

MsgBox ("Executado com Sucesso!")

End If

End Sub

Private Sub tenviar_Click()

FR_GENERICO_tEnviarDados_Daruma.Show


End Sub
