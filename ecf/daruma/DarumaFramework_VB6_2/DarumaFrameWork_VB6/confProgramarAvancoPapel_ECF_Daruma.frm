VERSION 5.00
Begin VB.Form FR_FISCAL_confProgramarAvancoPapel_ECF_Daruma 
   Caption         =   "Método confProgramarAvancoPapel_ECF_Daruma"
   ClientHeight    =   2445
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13395
   LinkTopic       =   "Form1"
   ScaleHeight     =   2445
   ScaleWidth      =   13395
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command2 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   10800
      TabIndex        =   9
      Top             =   1920
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   12000
      TabIndex        =   8
      Top             =   1920
      Width           =   975
   End
   Begin VB.Frame Frame2 
      Caption         =   "Clichê"
      Height          =   1455
      Left            =   9360
      TabIndex        =   7
      Top             =   240
      Width           =   3735
      Begin VB.OptionButton Option4 
         Caption         =   "1 - Sem impressão antecipada do clichê"
         Height          =   375
         Left            =   120
         TabIndex        =   13
         Top             =   960
         Width           =   3375
      End
      Begin VB.OptionButton gui1 
         Caption         =   "0 - Impressão antecipada do clichê"
         Height          =   375
         Left            =   120
         TabIndex        =   12
         Top             =   360
         Width           =   3375
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Guilhotina"
      Height          =   1455
      Left            =   5640
      TabIndex        =   6
      Top             =   240
      Width           =   3375
      Begin VB.OptionButton Option2 
         Caption         =   "1 - Guilhotina habilitada"
         Height          =   375
         Left            =   120
         TabIndex        =   11
         Top             =   960
         Width           =   3135
      End
      Begin VB.OptionButton gui0 
         Caption         =   "0 - Guilhotina desabilitada"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   480
         Width           =   3135
      End
   End
   Begin VB.TextBox txt_gui 
      Height          =   375
      Left            =   3840
      TabIndex        =   5
      Text            =   "5"
      Top             =   1200
      Width           =   1455
   End
   Begin VB.TextBox txt_docs 
      Height          =   375
      Left            =   3840
      TabIndex        =   4
      Text            =   "5"
      Top             =   720
      Width           =   1455
   End
   Begin VB.TextBox txt_linha 
      Height          =   375
      Left            =   3840
      TabIndex        =   3
      Text            =   "25"
      Top             =   240
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Linha de acionamento da guilhotina (em linhas):"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   3495
   End
   Begin VB.Label Label2 
      Caption         =   "Separação entre documento s ( em linhas ) :"
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Top             =   720
      Width           =   3255
   End
   Begin VB.Label Label1 
      Caption         =   "Separação entre linhas( Em dots de 25/216) :"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   3255
   End
End
Attribute VB_Name = "FR_FISCAL_confProgramarAvancoPapel_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me

End Sub

Private Sub Command2_Click()
Dim str_linha, str_doc, str_lgui, str_gui, str_cliche As String

str_linha = txt_linha.Text
str_doc = txt_docs.Text
str_lgui = txt_gui.Text

If gui0.Value = True Then

str_gui = "0"

    Else
    str_gui = "1"

End If

If gui1.Value = True Then

str_cliche = "0"

Else

str_cliche = "1"

End If








iRetorno = confProgramarAvancoPapel_ECF_Daruma(str_linha, str_doc, str_lgui, str_gui, str_cliche)
DarumaFramework_Mostrar_Retorno_ECF (iRetorno)

End Sub

