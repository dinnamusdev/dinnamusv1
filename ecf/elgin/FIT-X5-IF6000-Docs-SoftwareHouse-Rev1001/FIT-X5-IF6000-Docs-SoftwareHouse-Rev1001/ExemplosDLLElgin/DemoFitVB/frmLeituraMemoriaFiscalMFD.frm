VERSION 5.00
Begin VB.Form frmLeituraMemoriaFiscalMFD 
   Caption         =   "Leitura da Memória Fiscal MFD"
   ClientHeight    =   9330
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5655
   LinkTopic       =   "Form1"
   ScaleHeight     =   9330
   ScaleWidth      =   5655
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox edtDadoFinal 
      Height          =   285
      Left            =   1200
      TabIndex        =   3
      Top             =   1320
      Width           =   855
   End
   Begin VB.TextBox edtDadoInicial 
      Height          =   285
      Left            =   1200
      TabIndex        =   2
      Top             =   960
      Width           =   855
   End
   Begin VB.TextBox edtLeituraMF 
      BeginProperty Font 
         Name            =   "Lucida Console"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5295
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   10
      Top             =   3840
      Width           =   5415
   End
   Begin VB.CheckBox cbLeituraCompleta 
      Caption         =   "Leitura Completa"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "Leitura por:"
      Height          =   615
      Left            =   120
      TabIndex        =   11
      Top             =   120
      Width           =   5415
      Begin VB.OptionButton rbData 
         Caption         =   "Data"
         Height          =   255
         Left            =   240
         TabIndex        =   0
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton rbReducao 
         Caption         =   "Redução"
         Height          =   195
         Left            =   1440
         TabIndex        =   1
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Destino:"
      Height          =   615
      Left            =   120
      TabIndex        =   8
      Top             =   2280
      Width           =   5415
      Begin VB.OptionButton rbImpressora 
         Caption         =   "Impressora"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton rbPortaSerial 
         Caption         =   "Porta Serial"
         Height          =   255
         Left            =   1320
         TabIndex        =   6
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   4560
      TabIndex        =   9
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   3000
      Width           =   975
   End
   Begin VB.Label lblDadoFinal 
      Caption         =   "DD/MM/AA"
      Height          =   255
      Left            =   2160
      TabIndex        =   16
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label lblDadoInicial 
      Caption         =   "DD/MM/AA"
      Height          =   255
      Left            =   2160
      TabIndex        =   15
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "Leitura da Memória Fiscal"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   3600
      Width           =   1935
   End
   Begin VB.Label Label1 
      Caption         =   "Dado Inicial:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label2 
      Caption         =   "Dado Final:"
      Height          =   255
      Left            =   120
      TabIndex        =   12
      Top             =   1440
      Width           =   855
   End
End
Attribute VB_Name = "frmLeituraMemoriaFiscalMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnImprimir_Click()
    Dim iRetorno As Integer
    Dim iTipoLeitura As Integer
    Dim iDestino As Integer
    Dim strFlagLeitura As String
    Dim bResultado As Boolean
    Dim strLeituraMF As String
    Dim iNumFile As Integer
    
    strFlagLeitura = "s" 'Leitura simplificada
    iTipoLeitura = 1 'Leitura por data
    iDestino = 0 'Destino impressora
    
    If (rbReducao.Value) Then
        iTipoLeitura = 0
    End If
    
    If (rbPortaSerial.Value) Then
        iDestino = 1 'Destino serial
    End If
    
    If (cbLeituraCompleta.Value) Then
        strFlagLeitura = "c"
    End If
          
    iRetorno = Elgin.LeituraMemoriaFiscal(iTipoLeitura, edtDadoInicial.Text, edtDadoFinal.Text, strFlagLeitura, iDestino)
    bResultado = TrataRetorno(iRetorno)
    
    If (bResultado And (iDestino = 1)) Then
        iNumFile = FreeFile
        Open "IMPR2.txt" For Input Access Read As #iNumFile
        strLeituraMF = Input(LOF(iNumFile), 1)
        Close #iNumFile
        edtLeituraMF.Text = strLeituraMF
    End If
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub rbData_Click()
    lblDadoFinal.Caption = "dd/mm/aa"
    lblDadoInicial.Caption = "dd/mm/aa"
End Sub


Private Sub rbReducao_Click()
    lblDadoFinal.Caption = "000000"
    lblDadoInicial.Caption = "000000"
End Sub
