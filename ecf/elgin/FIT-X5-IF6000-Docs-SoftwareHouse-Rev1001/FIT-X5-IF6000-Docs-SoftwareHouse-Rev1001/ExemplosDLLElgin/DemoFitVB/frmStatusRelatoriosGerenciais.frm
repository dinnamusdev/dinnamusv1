VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmStatusRelatoriosGerenciais 
   Caption         =   "Status dos Relatórios Gerenciais"
   ClientHeight    =   4680
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   4680
   ScaleWidth      =   4680
   StartUpPosition =   1  'CenterOwner
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdRelatorios 
      Height          =   3375
      Left            =   240
      TabIndex        =   3
      Top             =   480
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   5953
      _Version        =   393216
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3120
      TabIndex        =   2
      Top             =   3960
      Width           =   1215
   End
   Begin VB.CommandButton btnCapturar 
      Caption         =   "Capturar"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   3960
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Relatórios Gerenciais:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   1935
   End
End
Attribute VB_Name = "frmStatusRelatoriosGerenciais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturar_Click()
    Dim iRetorno As Integer
    Dim iCodigo As Integer
    Dim strDescricao As String
    Dim iCodErro As Integer
    Dim strErroMsg As String
    
    strErroMsg = Space(1024)
    strDescricao = Space(60)
    iCodErro = 0
    
    For iCodigo = 0 To 19
        iRetorno = Elgin.LeRelatorioGerencial(iCodigo, strDescricao)
        Elgin.RetornoImpressora iCodErro, strErroMsg
        
        If iCodErro <> 0 Then
            strDescricao = "-"
        End If
        
        strDescricao = Trim(strDescricao)
        grdRelatorios.TextMatrix(iCodigo + 1, 0) = CStr(iCodigo)
        grdRelatorios.TextMatrix(iCodigo + 1, 1) = strDescricao
        strDescricao = Space(60)
        strErroMsg = Space(1024)
        iCodErro = 0
    Next
    
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    grdRelatorios.TextMatrix(0, 0) = "Código"
    grdRelatorios.TextMatrix(0, 1) = "Descrição"
    grdRelatorios.ColWidth(1) = 3100
    grdRelatorios.Rows = 21
    grdRelatorios.ColAlignment(1) = flexAlignLeftCenter
End Sub
