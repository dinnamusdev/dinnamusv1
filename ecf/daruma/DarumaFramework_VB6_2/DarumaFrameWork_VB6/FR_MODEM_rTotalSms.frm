VERSION 5.00
Begin VB.Form FR_MODEM_rTotalSms 
   Caption         =   "Método rTotalSms_MODEM_DarumaFramework"
   ClientHeight    =   2970
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   5745
   LinkTopic       =   "Form1"
   ScaleHeight     =   2970
   ScaleWidth      =   5745
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   2400
      Width           =   975
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   4560
      TabIndex        =   11
      Top             =   2400
      Width           =   975
   End
   Begin VB.CommandButton BT_Limpar 
      Caption         =   "Limpar"
      Height          =   375
      Left            =   1200
      TabIndex        =   10
      Top             =   2400
      Width           =   975
   End
   Begin VB.TextBox TB_Retorno 
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   1800
      Width           =   5415
   End
   Begin VB.TextBox TB_total 
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   1080
      Width           =   2535
   End
   Begin VB.TextBox TB_tipoSMS 
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   360
      Width           =   2535
   End
   Begin VB.Frame Frame1 
      Caption         =   "Total SMS - tipos:"
      Height          =   1455
      Left            =   3360
      TabIndex        =   3
      Top             =   120
      Width           =   2175
      Begin VB.Label Label4 
         Caption         =   "2 - Mensagens Não Lidas"
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   1080
         Width           =   1935
      End
      Begin VB.Label Label3 
         Caption         =   "1 - Mensagens Lidas"
         Height          =   495
         Left            =   120
         TabIndex        =   5
         Top             =   720
         Width           =   1695
      End
      Begin VB.Label Label2 
         Caption         =   "0 - Todas as mensagens"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   1935
      End
   End
   Begin VB.Label Label1 
      Caption         =   "Retorno do Método:"
      Height          =   375
      Index           =   2
      Left            =   120
      TabIndex        =   2
      Top             =   1560
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Total Recebido:"
      Height          =   375
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   2055
   End
   Begin VB.Label Label1 
      Caption         =   "Entre com o tipo de SMS:"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2055
   End
End
Attribute VB_Name = "FR_MODEM_rTotalSms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
Dim iRetorno As Integer
Dim iTipoSMS As Integer
Dim iTotalSms As Integer

If TB_tipoSMS.Text = "" Then
MsgBox "Método não executado, preencha o tipo do SMS!", vbInformation, "Daruma DLL Framework"
Else
iTipoSMS = Conversion.CInt(TB_tipoSMS.Text)
iTotalSms = 0
iRetorno = rTotalSms_MODEM_DarumaFramework(iTipoSMS, iTotalSms)

If iRetorno = 1 Then
    MsgBox "Mensagens Listadas com sucesso!", vbInformation, "Daruma DLL Framework"
    TB_Total.Text = Conversion.CStr(iTotalSms)
    TB_Retorno.Text = Conversion.CStr(iRetorno)
Else
Select Case (iRetorno)
    Case "-3":     TB_Retorno.Text = "[-3] - Modem retornou caractere(s) inválido(s)"
    Case "-2":     TB_Retorno.Text = "[-2] - Modem retornou erro"
    Case "-1":     TB_Retorno.Text = "[-1] - Erro de comunicação serial"
    Case "0":      TB_Retorno.Text = "[0] - Não tem mensagem para ser lida"
End Select
End If
End If
End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub BT_Limpar_Click()
TB_Retorno.Text = ""
TB_tipoSMS.Text = ""
TB_Total.Text = ""
End Sub

