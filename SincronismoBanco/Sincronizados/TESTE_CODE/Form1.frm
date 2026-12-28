VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   9720
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12255
   LinkTopic       =   "Form1"
   ScaleHeight     =   9720
   ScaleWidth      =   12255
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   450
      Left            =   4215
      TabIndex        =   2
      Top             =   8985
      Width           =   1620
   End
   Begin VB.TextBox Text1 
      Height          =   360
      Left            =   120
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   9030
      Width           =   4050
   End
   Begin RichTextLib.RichTextBox RichTextBox1 
      Height          =   8640
      Left            =   90
      TabIndex        =   0
      Top             =   150
      Width           =   11970
      _ExtentX        =   21114
      _ExtentY        =   15240
      _Version        =   393217
      Enabled         =   -1  'True
      ScrollBars      =   3
      TextRTF         =   $"Form1.frx":0000
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim fso As New FileSystemObject
Dim arqtxt As TextStream
Dim arq1 As TextStream
Dim arq3 As TextStream
Dim arq2 As TextStream
Dim texto As String


Private Sub Command1_Click()
'Lendo o arquivo criado

On Error GoTo trataerro
Set arq2 = fso.OpenTextFile(Text1.Text, ForReading, True)
texto = arq2.ReadAll

'mostrando o conteúdo do arquivo
RichTextBox1 = texto

arq2.Close
Set fso = Nothing
Exit Sub

trataerro:
If Err.Number = 53 Then
   MsgBox "Arquivo <<" & Text1.Text & ">> não encontrado !", vbCritical
Else
   MsgBox Err.Description & " - " & Err.Number, vbCritical
End If

End Sub

 
