VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5805
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   5805
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command7 
      Caption         =   "parar servico"
      Height          =   405
      Left            =   2850
      TabIndex        =   7
      Top             =   1590
      Width           =   1695
   End
   Begin VB.CommandButton Command6 
      Caption         =   "status"
      Height          =   405
      Left            =   2850
      TabIndex        =   6
      Top             =   855
      Width           =   1695
   End
   Begin VB.CommandButton Command5 
      Caption         =   "iniciar monitor"
      Height          =   405
      Left            =   2865
      TabIndex        =   5
      Top             =   225
      Width           =   1695
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Download"
      Height          =   405
      Left            =   465
      TabIndex        =   4
      Top             =   1320
      Width           =   1695
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Desconectar"
      Height          =   405
      Left            =   480
      TabIndex        =   3
      Top             =   2445
      Width           =   1695
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Listar Arquivos"
      Height          =   405
      Left            =   480
      TabIndex        =   2
      Top             =   1920
      Width           =   1695
   End
   Begin VB.CommandButton conectar 
      Caption         =   "conectar"
      Height          =   405
      Left            =   480
      TabIndex        =   1
      Top             =   135
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Upload"
      Height          =   405
      Left            =   480
      TabIndex        =   0
      Top             =   735
      Width           =   1695
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public clLista As New Collection
Private WithEvents dftFtpDinnamus As FtpDinnamuS.ftp_Dinnamus
Attribute dftFtpDinnamus.VB_VarHelpID = -1


Private Sub Command1_Click()

Dim cArquivo As String
cArquivo = Dir("c:\FTPTESTE\*.*")

While Len(Trim(cArquivo)) > 0
      clLista.Add cArquivo
      cArquivo = Dir
Wend

If dftFtpDinnamus.Upload_Arquivo("c:\FTPTESTE\", clLista, "ARQUIVOS/") Then
   MsgBox "Carga concluida com sucesso !!!", vbInformation
Else
   MsgBox "Não foi possível realizar a operaçao requisitada"
End If

End Sub

Private Sub Command2_Click()
Dim clDados2 As New Collection
Set clDados2 = dftFtpDinnamus.VerificaDadosRetornados("TESTE/*.TXT")
For i = 1 To clDados2.Count
    Debug.Print clDados2(i)
Next
End Sub

Private Sub Command3_Click()

        dftFtpDinnamus.FecharFTP
        
        Set dftFtpDinnamus = Nothing
        
        
End Sub

Private Sub Command4_Click()
  
Dim clListaArquivosDownload As New Collection

Set clListaArquivosDownload = dftFtpDinnamus.VerificaDadosRetornados("TESTE/*.TXT")

If dftFtpDinnamus.Download_Arquivo("ARQUIVOS/", clListaArquivosDownload, "C:\FTPTESTE\") Then
   MsgBox "DOWNLOAD realizado com sucesso !!!"
Else
   MsgBox "Não foi possível realizar a operação solicitada"
End If


End Sub

Private Sub Command5_Click()
Debug.Print "INICIANDO MONITORAMENTO"
Debug.Print dftFtpDinnamus.Iniciar_MonitordeArquivos("ARQUIVOS/", "*.BAK")
End Sub

Private Sub Command6_Click()
            MsgBox dftFtpDinnamus.Status_MonitordeArquivos
End Sub

Private Sub Command7_Click()
dftFtpDinnamus.Parar_MonitordeArquivos
End Sub

Private Sub conectar_Click()

Set dftFtpDinnamus = New FtpDinnamuS.ftp_Dinnamus

If Not dftFtpDinnamus.ConectarFTP("ftp://ftp.dinnamus.com.br", "administrador", "123") Then
    MsgBox "Não foi possivel conectar"
Else
   MsgBox "Conectado ao ftp com sucesso !!!"
    End If

End Sub

Sub dftFtpDinnamus_ArquivoProcessado(nIndice As Integer, cStatus As String)
       DoEvents
       Debug.Print clLista(nIndice)
End Sub
Sub dftFtpDinnamus_ArquivoEncontrado(clListaArquivoEncontrados As Collection)

Debug.Print "Arquivos recebidos"
For i = 1 To clListaArquivoEncontrados.Count
    Debug.Print clListaArquivoEncontrados(i)
Next

End Sub

