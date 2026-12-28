VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "parar"
      Height          =   735
      Left            =   2400
      TabIndex        =   1
      Top             =   1680
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "iniciar"
      Height          =   735
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1935
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dftFtpDinnamus As New FtpDinnamuS.ftp_Dinnamus
Private clLista As New Collection

Sub teste()


If Not dftFtpDinnamus.ConectarFTP("ftp://ftp.dinnamus.com.br", "administrador", "123") Then
    MsgBox "Não foi possivel conectar"
    
Else
   MsgBox "Conectado ao ftp com sucesso !!!"
   Debug.Print dftFtpDinnamus.Iniciar_MonitordeArquivos("ARQUIVOS/", "*.bak")
End If





    
End Sub
Sub dftFtpDinnamus_ArquivoEncontrado(clArquivos As Collection)
For i = 1 To clArquivos.Count
    Debug.Print clArquivos(i)
Next
End Sub

Private Sub Command1_Click()
teste
End Sub

Private Sub Command2_Click()
dftFtpDinnamus.Parar_MonitordeArquivos
End Sub

Private Sub Form_Unload(Cancel As Integer)

dftFtpDinnamus.FecharFTP
Set dftFtpDinnamus = Nothing


End Sub
