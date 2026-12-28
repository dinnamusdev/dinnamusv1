VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelComissao 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Comissão - Por Vendedor"
   ClientHeight    =   4305
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5415
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "RelComissaoVendedor.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   5415
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      BackColor       =   &H00DDECEE&
      Caption         =   "Exibir somente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   195
      TabIndex        =   19
      Top             =   2445
      Width           =   5040
      Begin VB.OptionButton OpTodas 
         BackColor       =   &H00DDECEE&
         Caption         =   "Todas"
         Height          =   255
         Left            =   3885
         TabIndex        =   22
         Top             =   285
         Width           =   915
      End
      Begin VB.OptionButton OpEfetivadas 
         BackColor       =   &H00DDECEE&
         Caption         =   "Vendas Efetivadas"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   285
         Value           =   -1  'True
         Width           =   1710
      End
      Begin VB.OptionButton OpVendaCond 
         BackColor       =   &H00DDECEE&
         Caption         =   "Vendas Condicionais"
         Height          =   255
         Left            =   1890
         TabIndex        =   20
         Top             =   285
         Width           =   1980
      End
   End
   Begin VB.CheckBox ckDetalhesProdutos 
      BackColor       =   &H00DDECEE&
      Caption         =   "Detalhar Informações das vendas"
      Height          =   300
      Left            =   240
      TabIndex        =   5
      Top             =   2130
      Width           =   3585
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDECEE&
      Caption         =   "Filial"
      Height          =   670
      Left            =   240
      TabIndex        =   17
      Top             =   1380
      Width           =   4815
      Begin MSDataListLib.DataCombo dcFilial 
         Bindings        =   "RelComissaoVendedor.frx":1CFA
         Height          =   315
         Left            =   690
         TabIndex        =   4
         Top             =   240
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NomeFilial"
         BoundColumn     =   "CodigoFilial"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         Height          =   210
         Left            =   150
         TabIndex        =   18
         Top             =   285
         Width           =   450
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   3000
      Picture         =   "RelComissaoVendedor.frx":1D11
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3315
      Width           =   1060
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   1200
      Picture         =   "RelComissaoVendedor.frx":2913
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3315
      Width           =   1060
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Período"
      Height          =   670
      Left            =   240
      TabIndex        =   13
      Top             =   675
      Width           =   3735
      Begin MSMask.MaskEdBox datai 
         Height          =   300
         Left            =   555
         TabIndex        =   2
         Top             =   240
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   300
         Left            =   2295
         TabIndex        =   3
         Top             =   240
         Width           =   1245
         _ExtentX        =   2196
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "De:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   15
         Top             =   293
         Width           =   315
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Até:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   1860
         TabIndex        =   14
         Top             =   293
         Width           =   360
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Vendedor"
      Height          =   670
      Left            =   240
      TabIndex        =   10
      Top             =   0
      Width           =   4815
      Begin VB.TextBox CODVENDEDOR 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   720
         TabIndex        =   0
         Top             =   240
         Width           =   495
      End
      Begin MSDataListLib.DataCombo nomevendedor 
         Bindings        =   "RelComissaoVendedor.frx":342D
         Height          =   315
         Left            =   1800
         TabIndex        =   1
         Top             =   240
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
         BoundColumn     =   "Codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome:"
         Height          =   210
         Left            =   1320
         TabIndex        =   12
         Top             =   292
         Width           =   450
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
         Height          =   210
         Left            =   120
         TabIndex        =   11
         Top             =   292
         Width           =   495
      End
   End
   Begin Crystal.CrystalReport visao 
      Left            =   4260
      Top             =   3330
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "RelComissao.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.TextBox codproduto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   4365
      TabIndex        =   8
      Text            =   "Text2"
      Top             =   3495
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.TextBox codfornreal 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4080
      TabIndex        =   9
      Top             =   1080
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   16
      Top             =   3195
      Width           =   5175
   End
End
Attribute VB_Name = "RelComissao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cRefaz As String




Private Sub ckDetalhesProdutos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub CODVENDEDOR_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   If Len(Trim(CODVENDEDOR)) = 0 Or Val(CODVENDEDOR) = 0 Then
       nomevendedor.SetFocus
   Else
      With vendedor.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODVENDEDOR) & "'")
                If .EOF Then
                    MsgBox "Vendedor não cadastrado", vbInformation, "Consulta de Vendedores"
                    CODVENDEDOR = ""
                Else
                    nomevendedor = !Nome
                    datai.SetFocus
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
Resume Next
End Sub
Function Relatorios_Parametros_ACAO(nLoja As Integer, dDataInicial As Date, dDataFinal As Date) As Boolean
On Error GoTo sdjskkjs
Dim bRetorno As Boolean

cnConexaoUniversal.BeginTrans
bRetorno = Relatorios_Parametros_SQL(Form1.lojaAtual.Recordset!codigo, datai, dataf)
   
If bRetorno Then
   cnConexaoUniversal.CommitTrans
Else
   cnConexaoUniversal.RollbackTrans
   
End If

Relatorios_Parametros_ACAO = bRetorno

Exit Function
sdjskkjs:
MsgBox Err.Description
End Function

Function Relatorios_Parametros_SQL(nLoja As Integer, dDataInicial As Date, dDataFinal As Date) As Boolean
On Error GoTo sdjskkjs
 
cnConexaoUniversal.Execute "delete from parrelatorios"
cnConexaoUniversal.Execute "insert into parrelatorios (codigo,datai,dataf) values (" & _
                            nLoja & ",'" & Format(dDataInicial, "mm/dd/yy") & "','" & Format(dDataFinal, "mm/dd/yy") & "')"


Relatorios_Parametros_SQL = True

Exit Function
sdjskkjs:
MsgBox Err.Description
End Function
Private Sub Command1_Click()
On Error GoTo dfkjgfkj
Dim nTipoRelatorio  As Integer
If nomevendedor <> "TODOS" And Not IsNumeric(nomevendedor.BoundText) Then
   MsgBox "Informe um vendedor válido !!!", vbInformation, Me.Caption
   Exit Sub
End If
If Not IsDate(datai) Or Not IsDate(dataf) Then
   MsgBox "Informe datas válidas!!!", vbInformation, Me.Caption
   Exit Sub
End If
If dcFilial <> "<< Local Padrão >>" And Not IsNumeric(dcFilial.BoundText) Then
   MsgBox "Informe uma filial válida !!!", vbInformation, Me.Caption
   Exit Sub
End If

If Not Relatorios_Parametros_ACAO(Form1.lojaAtual.Recordset!codigo, datai, dataf) Then
   MsgBox "Não foi possivel informar parâmetros ao relatório", vbInformation, Me.Caption
   Exit Sub
End If
 
If OpVendaCond.Value Then
    nTipoRelatorio = 2
ElseIf OpEfetivadas.Value Then
     nTipoRelatorio = 1
Else
     nTipoRelatorio = 3
End If
 
LogarRelatorio visao

visao.ParameterFields(0) = "NomeFilial;" & dcFilial & ";true"
visao.ParameterFields(1) = "DetalharProdutos;" & IIf(ckDetalhesProdutos.Value = 0, "False", "True") & ";true"
visao.ParameterFields(2) = "@dDataInicial;Date(" & Format(datai, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
visao.ParameterFields(3) = "@dDataFinal;Date(" & Format(dataf, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
visao.ParameterFields(4) = "@cCodVendedor;" & IIf(CODVENDEDOR = "0", "0", CODVENDEDOR) & ";true"
visao.ParameterFields(5) = "@nFilial;" & IIf(dcFilial.BoundText = "<< Local Padrão >>", 0, dcFilial.BoundText) & ";true"
visao.ParameterFields(6) = "@nTipoRelatorioVendaOrc;" & nTipoRelatorio & ";true"

visao.WindowShowPrintSetupBtn = True
visao.WindowState = crptMaximized
visao.Action = 1
      

     Exit Sub
dfkjgfkj:
    MsgBox Err.Description
    Resume Next
End Sub




Private Sub Command2_Click()
Unload Me
End Sub

Private Sub DataCombo1_Click(Area As Integer)

End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
        SendKeys "{tab}"
    End If

End Sub

Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcFilial_LostFocus()
If Len(Trim(dcFilial)) = 0 Then dcFilial = "<< Local Padrão >>"
End Sub

Private Sub Form_Activate()
On Error GoTo djkdfkj

    nRet = VerificaAcesso(Me.Name)
                If nRet = 0 Then
                    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                    Unload Me
                    Exit Sub
                End If
    If cRefaz = "S" Then
         
        Set nomevendedor.RowSource = cnConexaoUniversal.Execute("select codigo,nome from vendedor where loja=" & Form1.lojaAtual.Recordset!codigo)
         
        Set dcFilial.RowSource = cnConexaoUniversal.Execute("select * from filial where codigoloja=" & Form1.lojaAtual.Recordset!codigo)
        If CODVENDEDOR.Enabled = True Then
            CODVENDEDOR.SetFocus
        Else
            datai.SetFocus
        End If
    Else
        cRefaz = "S"
    End If
 
Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
cRefaz = "S"
AbrirConexaoUniversal True
End Sub


Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
End Sub

Private Sub nomevendedor_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then SendKeys "{tab}"
End Sub

Private Sub nomevendedor_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(nomevendedor)) = 0 Or Trim(nomevendedor) = "TODOS" Then
      nomevendedor = "TODOS"
      CODVENDEDOR = 0
   Else
      CODVENDEDOR = nomevendedor.BoundText
   End If
   KeyAscii = 0
  ' SendKeys "{tab}"
   
   
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
 

End Sub

