VERSION 5.00
Begin VB.Form FR_DUAL_iAutenticarDocumento_DUAL_DarumaFramework 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Método iAutenticarDocumento_DUAL_DarumaFramework                                  Daruma DDC"
   ClientHeight    =   2910
   ClientLeft      =   6480
   ClientTop       =   2130
   ClientWidth     =   8730
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2910
   ScaleWidth      =   8730
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   375
      Left            =   6960
      TabIndex        =   9
      Top             =   2400
      Width           =   1215
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   375
      Left            =   5520
      TabIndex        =   8
      Top             =   2400
      Width           =   1215
   End
   Begin VB.TextBox TB_TimeOut 
      Height          =   285
      Left            =   3960
      TabIndex        =   6
      Text            =   "10"
      Top             =   1750
      Width           =   615
   End
   Begin VB.TextBox TB_Texto 
      Height          =   285
      Left            =   2040
      TabIndex        =   4
      Text            =   "<sn><c>DARUMA AUTENTICAÇÃO</c> (D:<dt></dt> H:<hr></hr>)</sn>"
      Top             =   1050
      Width           =   5655
   End
   Begin VB.TextBox TB_Local 
      Height          =   285
      Left            =   1320
      TabIndex        =   1
      Text            =   "1"
      Top             =   330
      Width           =   375
   End
   Begin VB.Label LB_SegundosEtiqueta 
      AutoSize        =   -1  'True
      Caption         =   "Segundos"
      Height          =   195
      Left            =   4800
      TabIndex        =   7
      Top             =   1800
      Width           =   720
   End
   Begin VB.Label LB_TempoEtiqueta 
      AutoSize        =   -1  'True
      Caption         =   "Tempo de espera para o posicionamento do doc:"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   1800
      Width           =   3480
   End
   Begin VB.Label LB_Texto 
      AutoSize        =   -1  'True
      Caption         =   "Texto da Autenticacao:"
      Height          =   195
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   1665
   End
   Begin VB.Label LB_Etiqueta 
      AutoSize        =   -1  'True
      Caption         =   "1(um somente no doc) 0 (no doc e na bobina)"
      Height          =   195
      Left            =   1920
      TabIndex        =   2
      Top             =   360
      Width           =   3225
   End
   Begin VB.Label LB_Local 
      AutoSize        =   -1  'True
      Caption         =   "Local:"
      Height          =   195
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   435
   End
End
Attribute VB_Name = "FR_DUAL_iAutenticarDocumento_DUAL_DarumaFramework"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub BT_Enviar_Click()
 
Dim iRetorno As Integer

  iRetorno = iAutenticarDocumento_DUAL_DarumaFramework(TB_Texto.Text, TB_Local.Text, TB_TimeOut.Text)

  If (iRetorno = 1) Then
    
      MsgBox "Autenticação realizada com sucesso.", vbInformation, "Daruma DLL Framework"
    
  Else
    
      MsgBox "Erro ao Autenticar Documento", vbInformation, "Daruma DLL Framework"
  
  End If
  


End Sub

Private Sub BT_Fechar_Click()

Unload Me

End Sub

