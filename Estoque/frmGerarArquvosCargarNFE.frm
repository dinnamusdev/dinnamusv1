VERSION 5.00
Begin VB.Form frmGerarArquvosCargarNFE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Nota Fiscal Eletronica - Emissor Gratuito"
   ClientHeight    =   2115
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4680
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBuscarLocal 
      Caption         =   "..."
      Height          =   600
      Left            =   4290
      TabIndex        =   3
      Top             =   435
      Width           =   330
   End
   Begin VB.CommandButton cmdGerar 
      Caption         =   "Gerar Arquivos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   1290
      TabIndex        =   2
      Top             =   1230
      Width           =   2085
   End
   Begin VB.TextBox txtLocal 
      Height          =   615
      Left            =   30
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   405
      Width           =   4245
   End
   Begin VB.Label Local 
      Caption         =   "Local de Gravação"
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
      Left            =   45
      TabIndex        =   0
      Top             =   150
      Width           =   3000
   End
End
Attribute VB_Name = "frmGerarArquvosCargarNFE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command2_Click()

End Sub

Private Sub cmdBuscarLocal_Click()
On Error GoTo skdjskj

txtLocal = BuscaDiretorioCPU(Me.hwnd, "Local de Gravação NFE")

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdGerar_Click()
On Error GoTo skdjskj

If Len(Trim(txtLocal)) > 0 Then
   
   If GerarArquivosNFE(txtLocal, Form1.lojaAtual.Recordset.Fields("codigo").Value) Then
      MsgBox "Arquivos de carga gerados com sucesso", vbInformation
      Unload Me
   Else
      MsgBox "Não foi possível gerar os Arquivos de carga", vbExclamation
   End If
Else
    MsgBox "Não foi informado um local válido", vbExclamation
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
End
End Sub
