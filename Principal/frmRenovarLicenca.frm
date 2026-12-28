VERSION 5.00
Begin VB.Form frmRenovarLicenca 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cadastramento de Licença"
   ClientHeight    =   2385
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4605
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2385
   ScaleWidth      =   4605
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   2370
      TabIndex        =   2
      Top             =   1545
      Width           =   1995
   End
   Begin VB.Frame Frame1 
      Height          =   1080
      Left            =   120
      TabIndex        =   3
      Top             =   195
      Width           =   4335
      Begin VB.TextBox txtLicenca 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   2115
         MaxLength       =   8
         TabIndex        =   0
         Top             =   270
         Width           =   1965
      End
      Begin VB.Label Label1 
         Caption         =   "DIGITE A LICENÇA"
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
         Left            =   270
         TabIndex        =   4
         Top             =   345
         Width           =   1680
      End
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Gravar Licença"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   135
      TabIndex        =   1
      Top             =   1530
      Width           =   1995
   End
End
Attribute VB_Name = "frmRenovarLicenca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bNaoFecharAuto As Boolean
Private Sub cmdFechar_Click()
Unload Me
If Not bNaoFecharAuto Then
    End
End If
End Sub

Private Sub cmdGravar_Click()
On Error GoTo sdjsjkj
If Len(Trim(txtLicenca)) = 6 Then
    
    Dim dDataValidade As Date
    Licenca_LimparPastaTmp True
    dDataValidade = Licenca_ValidarLiberacao_DataExpirar(txtLicenca)
     Licenca_LimparPastaTmp True
    If dDataValidade <> "00:00:00" Then
        If dDataValidade > Licenca_DataServidor Then
           If Licenca_Atualizar(txtLicenca) Then
               MsgBox "LIBERAÇÃO CADASTRADA COM SUCESSO. SISTEMA VÁLIDO ATÉ [" & dDataValidade & "]", vbInformation, "**** LIBERAÇÃO OK ****"
           End If
           Unload Me
        Else
            MsgBox "A LIBERAÇÃO INFORMADA EXPIROU EM :[" & dDataValidade & "]", vbExclamation, "**** FALHA NA LIBERAÇÃO ****"
        End If
    Else
        MsgBox "A LIBERAÇÃO INFORMADA INVÁLIDA", vbExclamation, "**** FALHA NA LIBERAÇÃO ****"
    End If
    
     

Else
    MsgBox "O CÓDIGO DE LIBERAÇÃO POSSUE 6 DIGITOS", vbExclamation, "**** FALHA NA LIBERAÇÃO ****"
End If
Exit Sub
sdjsjkj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtLicenca_KeyPress(KeyAscii As Integer)
KeyAscii = asc(UCase(Chr(KeyAscii)))
End Sub
