VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelCurvaABC 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Curva ABC"
   ClientHeight    =   4425
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8415
   Icon            =   "RelCurvaABC.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4425
   ScaleWidth      =   8415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmResultado 
      BackColor       =   &H00DDECEE&
      BorderStyle     =   0  'None
      Height          =   855
      Left            =   4425
      TabIndex        =   5
      Top             =   720
      Visible         =   0   'False
      Width           =   3495
      Begin VB.OptionButton opResultado 
         BackColor       =   &H00DDECEE&
         Caption         =   "Resultado Geral"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   120
         Value           =   -1  'True
         Width           =   3375
      End
      Begin VB.OptionButton opResultado 
         BackColor       =   &H00DDECEE&
         Caption         =   "Resultado por Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   8
         Top             =   480
         Width           =   3375
      End
   End
   Begin VB.CheckBox ckFiltro 
      BackColor       =   &H00DDECEE&
      Caption         =   "Filtrar pelas Aberturas e Encerramentos dos Caixa."
      Height          =   195
      Left            =   4380
      TabIndex        =   4
      Top             =   465
      Value           =   1  'Checked
      Visible         =   0   'False
      Width           =   3855
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   5160
      Picture         =   "RelCurvaABC.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3465
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   2040
      Picture         =   "RelCurvaABC.frx":28FC
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3465
      Width           =   1095
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   4740
      TabIndex        =   2
      Top             =   60
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Tipo de ABC "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   930
      Left            =   120
      TabIndex        =   1
      Top             =   2340
      Width           =   4170
      Begin VB.OptionButton Option2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Quantidade"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   270
         Value           =   -1  'True
         Width           =   2190
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Valor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   19
         Top             =   615
         Width           =   2190
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Tipo de ABC "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2250
      Left            =   135
      TabIndex        =   0
      Top             =   45
      Width           =   4140
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Vendedor/Fornecedor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Index           =   6
         Left            =   105
         TabIndex        =   28
         Top             =   1830
         Width           =   3345
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Fabricante"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   5
         Left            =   1785
         TabIndex        =   27
         Top             =   450
         Width           =   2040
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   1785
         TabIndex        =   17
         Top             =   810
         Width           =   2190
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Fornecedor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   120
         TabIndex        =   16
         Top             =   1500
         Width           =   2190
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Grupo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   2
         Left            =   120
         TabIndex        =   15
         Top             =   1140
         Width           =   2190
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Produto"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   120
         TabIndex        =   14
         Top             =   780
         Width           =   2190
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Por Vendedor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   435
         Value           =   -1  'True
         Width           =   2190
      End
   End
   Begin Crystal.CrystalReport visao 
      Left            =   2955
      Top             =   1470
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "saldoestoque.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowSearchBtn=   -1  'True
   End
   Begin VB.TextBox codproduto 
      Height          =   330
      Left            =   3480
      TabIndex        =   20
      Text            =   "Text2"
      Top             =   1680
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   6990
      TabIndex        =   3
      Top             =   60
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc paramentros 
      Height          =   390
      Left            =   2955
      Top             =   1485
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   688
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   2
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   ""
      OLEDBFile       =   "cnxdinnamus.cnx"
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ParRelatorios"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo dcFilial 
      Height          =   315
      Left            =   5790
      TabIndex        =   9
      Top             =   2160
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   556
      _Version        =   393216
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
   Begin MSDataListLib.DataCombo dcTabelaPreco 
      Height          =   315
      Left            =   5790
      TabIndex        =   10
      Top             =   2520
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   556
      _Version        =   393216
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
   Begin MSDataListLib.DataCombo dcCentroAdm 
      Height          =   315
      Left            =   5790
      TabIndex        =   7
      Top             =   1770
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   556
      _Version        =   393216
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
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Centro Adm."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   4440
      TabIndex        =   26
      Top             =   1800
      Width           =   1050
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Filial"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   4455
      TabIndex        =   25
      Top             =   2190
      Width           =   360
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tabela de Preço"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   4425
      TabIndex        =   24
      Top             =   2580
      Width           =   1320
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   23
      Top             =   3360
      Width           =   8175
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Ate"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Left            =   6540
      TabIndex        =   22
      Top             =   75
      Width           =   1170
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "De"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   225
      Left            =   4335
      TabIndex        =   21
      Top             =   105
      Width           =   1170
   End
End
Attribute VB_Name = "RelCurvaABC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
On Error GoTo dfkjgfkj

   If Not IsNumeric(dcTabelaPreco.BoundText) Then
      MsgBox "Informe uma tabela de preço válida !!!!", vbInformation, Me.Caption
      Exit Sub
   End If
   If dcFilial <> "<< Local Padrão >>" And Not IsNumeric(dcFilial.BoundText) Then
      MsgBox "Informe uma filial válida !!!!", vbInformation, Me.Caption
      Exit Sub
   End If
   
   With cnConexaoUniversal
        .BeginTrans
        .Execute "delete from ParRelatorios"
        .Execute "insert into ParRelatorios(codigo,datai,dataf,partexto1) values (" & cnConexaoUniversal.Execute("select codigoloja from filial where codigofilial=" & dcFilial.BoundText).Fields("CodigoLoja").Value & _
            ",'" & Format(datai, "mm/dd/yy") & "','" & Format(dataf, "mm/dd/yy") & "','" & IIf(opResultado(1).Value, "Detalhado", "") & "')"
        If .Errors.Count > 0 Then
           .RollbackTrans
           Exit Sub
        Else
           .CommitTrans
        End If
   End With
  
    visao.Reset
    If Option1(0).Value = True Then
        If Option2(0).Value = True Then
           cArquivo = "ABCVendedorQuantidade.rpt"
        Else
           cArquivo = "ABCVendedorValor.rpt"
        End If
    ElseIf Option1(1).Value = True Then
           If Option2(0).Value = True Then
              cArquivo = "ABCProdutoQuantidade.rpt"
           Else
              cArquivo = "ABCProdutoValores.rpt"
           End If
    ElseIf Option1(2).Value = True Then
           If Option2(0).Value = True Then
              cArquivo = "ABCGrupoQuantidade.rpt"
           Else
              cArquivo = "ABCGrupoValor.rpt"
           End If
    ElseIf Option1(3).Value = True Then
           If Option2(0).Value = True Then
               cArquivo = "ABCFornecedoresQuantidade.rpt"
           Else
               cArquivo = "ABCFornecedoresValores.rpt"
           End If
    ElseIf Option1(4).Value = True Then
           If Option2(0).Value = True Then
              cArquivo = "ABCClienteQuantidade.rpt"
           Else
              cArquivo = "ABCClienteValores.rpt"
           End If
    ElseIf Option1(5).Value = True Then
           If Option2(0).Value = True Then
              cArquivo = "ABCFabricanteQuantidade.rpt"
           Else
              cArquivo = "ABCFabricanteValores.rpt"
           End If
    ElseIf Option1(6).Value = True Then
           If Option2(0).Value = True Then
              cArquivo = "abcVendedorValorFornecedorQuantidade.rpt"
           Else
              cArquivo = "abcVendedorValorFornecedorValor.rpt"
           End If
    End If
    
    visao.ReportFileName = cArquivo
    
    LogarRelatorio visao
    
    If Option1(1).Value = True Then
        If dcFilial <> "<< Local Padrão >>" Then
           visao.ParameterFields(0) = "Filial;" & cnConexaoUniversal.Execute("select codigoloja from filial where codigofilial=" & dcFilial.BoundText).Fields("CodigoLoja").Value & ";true"
        Else
           visao.ParameterFields(0) = "Filial;0;true"
        End If
        visao.ParameterFields(1) = "TabelaDePreco;" & dcTabelaPreco.BoundText & ";true"
        visao.ParameterFields(2) = "DataInicial;Date(" & Format(datai, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        visao.ParameterFields(3) = "DataFinal;Date(" & Format(dataf, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        visao.ParameterFields(4) = "Loja;" & Form1.lojaAtual.Recordset!codigo & ";true"
        visao.ParameterFields(5) = "CentroAdm;" & IIf(IsNumeric(dcCentroAdm.BoundText), dcCentroAdm.BoundText, 0) & ";true"
    Else
        visao.SelectionFormula = "{dadosorc.data}>=#" & Format(datai, "mm/dd/yy") & "# and {dadosorc.data}<=#" & Format(dataf, "mm/dd/yy") & "#" & IIf(dcFilial <> "<< Local Padrão >>", " and {dadosorc.loja}=" & cnConexaoUniversal.Execute("select codigoloja from filial where codigofilial=" & dcFilial.BoundText).Fields("CodigoLoja").Value, "")
    End If
    'MsgBox visao.SelectionFormula
    
    visao.WindowShowPrintSetupBtn = True
    visao.WindowState = crptMaximized
    visao.WindowShowSearchBtn = True
    visao.Action = 1
    Me.Enabled = True
    Me.Caption = "Curva ABC"
    
Exit Sub
dfkjgfkj:
MsgBox Err.Description
Me.Enabled = True
Resume Next
End Sub


Private Sub Command2_Click()
Unload Me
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

Private Sub dataf_LostFocus()
If Not IsDate(dataf) Then
    MsgBox "Digite um data valida"
    Option2(1).SetFocus
End If

End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub datai_LostFocus()
If Not IsDate(datai) Then
    MsgBox "Digite um data valida"
    dataf.SetFocus
End If
End Sub

Private Sub dcCentroAdm_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcCentroAdm_LostFocus()
If IsNumeric(dcCentroAdm.BoundText) Then
    
    dcFilial = "<< Local Padrão >>"
    dcFilial.Locked = True
Else
   dcCentroAdm = "<< Todos os Centros Adm. >>"
   dcFilial.Locked = False
   dcFilial = ""
End If
End Sub

Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcFilial_LostFocus()
If Len(Trim(dcFilial)) = 0 Then
   dcFilial = "<< Local Padrão >>"
End If
End Sub

Private Sub dcTabelaPreco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
 
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
                
            End If
                
            datai.Mask = ""
            datai = CDate("01/" & Month(Date) & "/" & Year(Date))
            dataf.Mask = ""
            dataf = Date
            datai.Mask = "99/99/99"
            dataf.Mask = "99/99/99"
            Define_DataCombo_CentroADM Me, Form1.lojaAtual.Recordset!codigo
            
            Define_DataCombo_Filial Me, Form1.lojaAtual.Recordset!codigo
            
            Define_DataCombo_TabelaDePreco Me, RetornaCodigoLojaMatriz()
            

'gradeprodutos.Refresh
'VisaoEstoque.Refresh
Option1(1).SetFocus
End Sub


Private Sub Form_Load()

AbrirConexaoUniversal True

End Sub

Private Sub Form_Unload(Cancel As Integer)

FechaConexaoUniversal False, True

End Sub

Private Sub OpEfetivadas_Click()

End Sub

Private Sub OpEfetivadas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If

End Sub

Private Sub opResultado_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub Option1_GotFocus(Index As Integer)

    If Option1(0).Value = True Then
        frmResultado.Visible = True
        opResultado(0).Caption = "Resultado Geral"
        opResultado(1).Caption = "Resultado por Data"
    ElseIf Option1(1).Value = True Then
        frmResultado.Visible = True
        opResultado(0).Caption = "Resultado Geral"
        opResultado(1).Caption = "Resultado pela Grade"
    ElseIf Option1(2).Value = True Then
        frmResultado.Visible = True
        opResultado(0).Caption = "Resultado Geral"
        opResultado(1).Caption = "Resultado com Sub-Grupos"
    Else
        frmResultado.Visible = False
    End If

End Sub

Private Sub Option1_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
SendKeys "{tab}"
End If
End Sub

Private Sub Option2_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub OpTodas_Click()

End Sub

Private Sub OpTodas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If

End Sub

Private Sub OpVendaCond_Click()

End Sub

Private Sub OpVendaCond_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If

End Sub
