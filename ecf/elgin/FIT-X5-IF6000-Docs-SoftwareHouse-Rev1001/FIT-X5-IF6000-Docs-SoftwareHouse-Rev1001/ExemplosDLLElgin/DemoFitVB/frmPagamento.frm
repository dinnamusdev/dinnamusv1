VERSION 5.00
Begin VB.Form frmPagamento 
   Caption         =   "Pagamento"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2520
      TabIndex        =   7
      Top             =   2520
      Width           =   1455
   End
   Begin VB.CommandButton btnPagar 
      Caption         =   "Pagar"
      Height          =   375
      Left            =   600
      TabIndex        =   6
      Top             =   2520
      Width           =   1455
   End
   Begin VB.TextBox edtValorPagamento 
      Height          =   375
      Left            =   1920
      TabIndex        =   5
      Top             =   1800
      Width           =   1695
   End
   Begin VB.TextBox edtMeioPagamento 
      Height          =   375
      Left            =   1920
      TabIndex        =   4
      Top             =   1200
      Width           =   2415
   End
   Begin VB.TextBox edtValorTotal 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   480
      TabIndex        =   3
      Text            =   "0,00"
      Top             =   480
      Width           =   3855
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Ex.: 1,00"
      Height          =   195
      Left            =   3720
      TabIndex        =   8
      Top             =   1920
      Width           =   630
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Valor:"
      Height          =   195
      Left            =   480
      TabIndex        =   2
      Top             =   1920
      Width           =   405
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Meio pagamento:"
      Height          =   195
      Left            =   480
      TabIndex        =   1
      Top             =   1320
      Width           =   1230
   End
   Begin VB.Label Label1 
      Caption         =   "Valor a ser pago"
      Height          =   255
      Left            =   480
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmPagamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cTotal As Currency
Private Sub btnPagar_Click()
    Dim iRetorno As Integer
    Dim strValorPago As String
    Dim strValorInteiro, strValorDecimal As String
    Dim cSubTotal As Currency
    Dim cTotalPago As Currency
    
    iRetorno = Elgin.PagaCupom(edtMeioPagamento.Text, edtValorPagamento.Text)
    TrataRetorno (iRetorno)
    
    AtualizaSubtotal
End Sub

Private Sub btnSair_Click()
    Unload Me
    
End Sub

Private Sub Form_Load()
    Dim strValorInteiro, strValorDecimal, strSubtotal As String
    Dim iRetorno As Integer
    strSubtotal = Space(14)
    iRetorno = Elgin.CapturaSubTotal(strSubtotal)
    strValorInteiro = Mid(strSubtotal, 1, Len(strSubtotal) - 2)
    strValorDecimal = Mid(strSubtotal, Len(strSubtotal) - 1, 2)
    strSubtotal = strValorInteiro & "," & strValorDecimal
    edtValorTotal.Text = strSubtotal
    cTotal = CCur(strSubtotal)
    AtualizaSubtotal
End Sub

Private Sub AtualizaSubtotal()
    Dim iPos As Integer
    Dim strValorPago As String
    Dim strValorInteiro, strValorDecimal As String
    Dim cSubTotal As Currency
    Dim cTotalPago As Currency
    
    strValorPago = Space(14)
    Elgin.ValorPago strValorPago
    strValorPago = Trim(strValorPago)
    strValorPago = Mid(strValorPago, 1, Len(strValorPago) - 1)
    strValorInteiro = Mid(strValorPago, 1, Len(strValorPago) - 2)
    strValorDecimal = Mid(strValorPago, Len(strValorPago) - 1, 2)
    strValorPago = strValorInteiro & "," & strValorDecimal
    
    cTotalPago = CCur(strValorPago)
    
    cSubTotal = cTotal - cTotalPago
    If cSubTotal > 0 Then
        edtValorTotal.Text = CStr(cSubTotal)
        iPos = InStr(edtValorTotal.Text, ",")
        If iPos = 0 Then
           edtValorTotal.Text = edtValorTotal.Text & ",00"
        End If
        
    Else
        edtValorTotal.Text = "0,00"
    End If
End Sub
