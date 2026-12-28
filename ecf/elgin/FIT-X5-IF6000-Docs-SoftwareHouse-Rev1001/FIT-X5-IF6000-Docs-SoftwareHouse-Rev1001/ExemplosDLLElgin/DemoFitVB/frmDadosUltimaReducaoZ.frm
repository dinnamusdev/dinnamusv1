VERSION 5.00
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmDadosUltimaReducaoZ 
   Caption         =   "Dados da Última Redução Z"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10740
   LinkTopic       =   "Form1"
   ScaleHeight     =   8550
   ScaleWidth      =   10740
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   9240
      TabIndex        =   3
      Top             =   7920
      Width           =   1335
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid grdDadosReducao 
      Height          =   7095
      Left            =   240
      TabIndex        =   2
      Top             =   600
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   12515
      _Version        =   393216
      Rows            =   38
      RowHeightMin    =   250
      WordWrap        =   -1  'True
      ScrollTrack     =   -1  'True
      AllowUserResizing=   3
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin VB.CommandButton btnCaptura 
      Caption         =   "Capturar"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   7920
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Dados da Ultima Redução Z:"
      Height          =   255
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   2175
   End
End
Attribute VB_Name = "frmDadosUltimaReducaoZ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCaptura_Click()
    Dim iRetorno As Integer
    Dim strDadosReducao As String
    Dim iPosIni, iPosFim, iTam As Integer
    Dim iCont As Integer
    
    strDadosReducao = Space(1279)
    iRetorno = Elgin.DadosUltimaReducaoZ(strDadosReducao)
    
    iPosIni = 0
    iCont = 1
    
    Do
        iPosFim = InStr(iPosIni + 1, strDadosReducao, ",")
        iPosIni = iPosIni + 1
        If (iPosFim > 0) Then
            iTam = iPosFim - iPosIni
        Else
            iTam = Len(strDadosReducao) - iPosIni
        End If
                
        strValor = Mid(strDadosReducao, iPosIni, iTam)
        iPosIni = iPosFim
        grdDadosReducao.TextMatrix(iCont, 1) = strValor
        iCont = iCont + 1
        
    Loop While (iPosFim > 0)
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    grdDadosReducao.TextMatrix(0, 0) = "Descrição"
    grdDadosReducao.TextMatrix(0, 1) = "Valor"
    grdDadosReducao.ColWidth(0) = 4500
    grdDadosReducao.ColWidth(1) = 5550
    grdDadosReducao.WordWrap = True
       
    grdDadosReducao.TextMatrix(1, 0) = "Modo de redução Z"
    grdDadosReducao.TextMatrix(2, 0) = "Contador de reinício de operação"
    grdDadosReducao.TextMatrix(3, 0) = "Contador de redução z"
    grdDadosReducao.TextMatrix(4, 0) = "Contador de ordem de operação"
    grdDadosReducao.TextMatrix(5, 0) = "Contador Geral de operações não fiscais"
    grdDadosReducao.TextMatrix(6, 0) = "Contador de cupom fiscal"
    grdDadosReducao.TextMatrix(7, 0) = "Contador Geral de relatório gerencial"
    grdDadosReducao.TextMatrix(8, 0) = "Contador de fita detalhe emitida"
    grdDadosReducao.TextMatrix(9, 0) = "Contador de operação não fiscal cancelada"
    grdDadosReducao.TextMatrix(10, 0) = "Contador de cupom fiscal cancelado"
    grdDadosReducao.TextMatrix(11, 0) = "Contadores específicos de operações não fiscais"
    grdDadosReducao.TextMatrix(12, 0) = "Contadores específicos de relatórios gerenciais"
    grdDadosReducao.TextMatrix(13, 0) = "Contador de comprovantes de débito ou crédito"
    grdDadosReducao.TextMatrix(14, 0) = "Contador de comprovantes de débito ou crédito não emitidos"
    grdDadosReducao.TextMatrix(15, 0) = "Contador de comprovantes de débito ou crédito cancelados"
    grdDadosReducao.TextMatrix(16, 0) = "Totalizador Geral"
    grdDadosReducao.TextMatrix(17, 0) = "Totalizadores Parciais Tributados"
    grdDadosReducao.TextMatrix(18, 0) = "Totalizador de isenção de ICMS"
    grdDadosReducao.TextMatrix(19, 0) = "Totalizador de não incidência de ICMS"
    grdDadosReducao.TextMatrix(20, 0) = "Totalizador de substituição tributária de ICMS"
    grdDadosReducao.TextMatrix(21, 0) = "Totalizador de isenção de ISSQN"
    grdDadosReducao.TextMatrix(22, 0) = "Totalizador de não incidência de ISSQN"
    grdDadosReducao.TextMatrix(23, 0) = "Totalizador de substituição tributária de ISSQN"
    grdDadosReducao.TextMatrix(24, 0) = "Totalizador de descontos em ICMS"
    grdDadosReducao.TextMatrix(25, 0) = "Totalizador de descontos em ISSQN"
    grdDadosReducao.TextMatrix(26, 0) = "Totalizador de acréscimos em ICMS"
    grdDadosReducao.TextMatrix(27, 0) = "Totalizador de acréscimos em ISSQN"
    grdDadosReducao.TextMatrix(28, 0) = "Totalizador de cancelamentos em ICMS"
    grdDadosReducao.TextMatrix(29, 0) = "Totalizador de cancelamentos em ISSQN"
    grdDadosReducao.TextMatrix(30, 0) = "Totalizadores parciais não sujeitos ao ICMS"
    grdDadosReducao.TextMatrix(31, 0) = "Totalizador de sangria"
    grdDadosReducao.TextMatrix(32, 0) = "Totalizador de suprimento"
    grdDadosReducao.TextMatrix(33, 0) = "Totalizador de cancelamentos de não fiscais"
    grdDadosReducao.TextMatrix(34, 0) = "Totalizador de descontos de não fiscais"
    grdDadosReducao.TextMatrix(35, 0) = "Totalizador de acréscimos de não fiscais"
    grdDadosReducao.TextMatrix(36, 0) = "Alíquotas tributárias"
    grdDadosReducao.TextMatrix(37, 0) = "Data do movimento"
End Sub

