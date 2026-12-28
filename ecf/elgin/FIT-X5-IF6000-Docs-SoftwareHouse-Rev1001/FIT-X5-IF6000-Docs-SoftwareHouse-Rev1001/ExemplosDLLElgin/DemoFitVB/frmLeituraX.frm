VERSION 5.00
Begin VB.Form frmLeituraX 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Leitura X"
   ClientHeight    =   7095
   ClientLeft      =   6555
   ClientTop       =   4320
   ClientWidth     =   5670
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7095
   ScaleWidth      =   5670
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtLeituraX 
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4815
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   2040
      Width           =   5415
   End
   Begin VB.Frame Frame1 
      Caption         =   "Destino"
      Height          =   975
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   5415
      Begin VB.OptionButton rbSerial 
         Caption         =   "Porta Serial (S)"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   600
         Width           =   1575
      End
      Begin VB.OptionButton rbImpressora 
         Caption         =   "Impressora (I)"
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Value           =   -1  'True
         Width           =   1455
      End
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   4560
      TabIndex        =   1
      Top             =   1320
      Width           =   975
   End
   Begin VB.CommandButton btnImpLeituraX 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Leitura X:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   1800
      Width           =   735
   End
End
Attribute VB_Name = "frmLeituraX"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnImpLeituraX_Click()
    Dim iRetorno As Integer
    Dim iDestino As Integer
    Dim bResultado As Boolean
    Dim strLeituraX As String
    Dim iNumFile As Integer
    
    iDestino = 0
    
    If (rbSerial.Value = True) Then
        iDestino = 1 'Leitura X Serial
    End If
    
    iRetorno = Elgin.EmiteLeituraX(iDestino)
    bResultado = TrataRetorno(iRetorno)
    
    If (bResultado And (iDestino = 1)) Then
        iNumFile = FreeFile
        Open "IMPR2.txt" For Input Access Read As #iNumFile
        strLeituraX = Input(LOF(iNumFile), 1)
        Close #iNumFile
        edtLeituraX.Text = strLeituraX
    End If
    
    
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
