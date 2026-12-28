VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmProgresso 
   BorderStyle     =   0  'None
   Caption         =   "Transferencia em andamento....Aguarde"
   ClientHeight    =   1440
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   1440
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   1020
      Left            =   15
      TabIndex        =   1
      Top             =   345
      Width           =   4620
      Begin MSComctlLib.ProgressBar Barra 
         Height          =   525
         Left            =   135
         TabIndex        =   2
         Top             =   300
         Width           =   4350
         _ExtentX        =   7673
         _ExtentY        =   926
         _Version        =   393216
         Appearance      =   0
         Scrolling       =   1
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FFC0C0&
      Caption         =   "Progresso da Transferência...Aguarde"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   0
      TabIndex        =   0
      Top             =   15
      Width           =   4695
   End
End
Attribute VB_Name = "frmProgresso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nComando As Integer

Private Sub Form_Load()
If nComando = 1 Then 'Upload

Else
End If
End Sub

Public Function Upload_Arquivo(cCaminhoOrigem As String, clArquivos As Collection, cDestino As String) As Boolean
On Error GoTo skdjsk

IniciarBarra clArquivos.Count

For i = 1 To clArquivos.Count
        
    ExecutarComandoFTP "SEND " & cCaminhoOrigem & clArquivos(i) & " " & cDestino & clArquivos(i)
    ModificaBarra CInt(i)
    
Next

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function IniciarBarra(nTotal As Integer)
On Error Resume Next
frmProgresso.Barra.Value = 1
frmProgresso.Barra.Max = nTotal
End Function
Function ModificarBarra(nValor As Integer)
On Error Resume Next

frmProgresso.Barra.Value = nValor

End Function


