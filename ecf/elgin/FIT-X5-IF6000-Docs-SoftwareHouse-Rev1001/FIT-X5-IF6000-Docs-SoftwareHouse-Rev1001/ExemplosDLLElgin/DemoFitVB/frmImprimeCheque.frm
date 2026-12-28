VERSION 5.00
Begin VB.Form frmImprimeCheque 
   Caption         =   "Imprime Cheque"
   ClientHeight    =   4950
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   4950
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox dtpData 
      Height          =   375
      Left            =   1200
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   2520
      Width           =   2055
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2760
      TabIndex        =   12
      Top             =   4320
      Width           =   1455
   End
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   480
      TabIndex        =   11
      Top             =   4320
      Width           =   1215
   End
   Begin VB.TextBox edtTexo 
      Height          =   855
      Left            =   1200
      MultiLine       =   -1  'True
      TabIndex        =   10
      Text            =   "frmImprimeCheque.frx":0000
      Top             =   3120
      Width           =   3135
   End
   Begin VB.TextBox edtCidade 
      Height          =   375
      Left            =   1200
      TabIndex        =   9
      Text            =   "Manaus"
      Top             =   1920
      Width           =   2055
   End
   Begin VB.TextBox edtFavorecido 
      Height          =   375
      Left            =   1200
      TabIndex        =   8
      Text            =   "Elgin S.A."
      Top             =   1320
      Width           =   2055
   End
   Begin VB.TextBox edtValor 
      Height          =   405
      Left            =   1200
      TabIndex        =   7
      Text            =   "50,00"
      Top             =   720
      Width           =   2055
   End
   Begin VB.ComboBox cbBancos 
      Height          =   315
      Left            =   1200
      TabIndex        =   6
      Text            =   "Bancos"
      Top             =   240
      Width           =   975
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Mensagem:"
      Height          =   195
      Left            =   240
      TabIndex        =   5
      Top             =   3120
      Width           =   825
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Data:"
      Height          =   195
      Left            =   240
      TabIndex        =   4
      Top             =   2640
      Width           =   390
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Cidade:"
      Height          =   195
      Left            =   240
      TabIndex        =   3
      Top             =   2040
      Width           =   540
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Favorecido:"
      Height          =   195
      Left            =   240
      TabIndex        =   2
      Top             =   1440
      Width           =   840
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Valor:"
      Height          =   195
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Width           =   405
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Banco:"
      Height          =   195
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   510
   End
End
Attribute VB_Name = "frmImprimeCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
    Dim iRetorno As Integer
    
    iRetorno = Elgin.ImprimeCheque(cbBancos.Text, edtValor.Text, edtFavorecido.Text, _
                                    edtCidade.Text, dtpData.Text, edtTexo.Text)
    TrataRetorno (iRetorno)
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Dim strChequesINI As String
    Dim strNumBanco As String
    Dim iNumFile As Integer
    Dim iPos As Integer
    Dim lPosTagInicial As Long
    Dim lPosTagFinal As Long
    iNumFile = FreeFile
    
    'Carrega leiaute dos cheques do arquivo Cheques.ini
    Open "Cheques.ini" For Input Access Read As #iNumFile
    strChequesINI = Input(LOF(iNumFile), 1)
    Close #iNumFile
    
    lPosTagInicial = 1
    iPos = 1
    lPosTagInicial = InStr(lPosTagInicial, strChequesINI, "[")
    lPosTagFinal = lPosTagInicial
    While (lPosTagInicial <> 0)
        lPosTagFinal = InStr(lPosTagFinal + 1, strChequesINI, "]")
        strNumBanco = Mid(strChequesINI, lPosTagInicial + 1, lPosTagFinal - lPosTagInicial - 1)
        cbBancos.AddItem (strNumBanco)
        lPosTagInicial = InStr(lPosTagInicial + 1, strChequesINI, "[")
    Wend
    
    'Carrega data atual no componente de Data
    dtpData.Text = Date
End Sub
