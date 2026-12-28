VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form Relatorioapagar 
   BackColor       =   &H00DDECEE&
   Caption         =   "Relatorios de Duplicatas a pagar"
   ClientHeight    =   4755
   ClientLeft      =   6030
   ClientTop       =   5325
   ClientWidth     =   5010
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4755
   ScaleWidth      =   5010
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Parâmetros de Consulta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3150
      Left            =   105
      TabIndex        =   7
      Top             =   0
      Width           =   4815
      Begin VB.CheckBox chkOrdem 
         BackColor       =   &H00DDECEE&
         Caption         =   "Exibir Dados por Ordem de Vencto"
         Height          =   360
         Left            =   75
         TabIndex        =   13
         Top             =   2640
         Width           =   3570
      End
      Begin VB.ComboBox dataCombo1 
         Appearance      =   0  'Flat
         Height          =   315
         ItemData        =   "Relatorioapagar.frx":0000
         Left            =   120
         List            =   "Relatorioapagar.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   1185
         Width           =   4125
      End
      Begin MSMask.MaskEdBox datai 
         Height          =   330
         Left            =   555
         TabIndex        =   3
         Top             =   2310
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox dataf 
         Height          =   330
         Left            =   2250
         TabIndex        =   4
         Top             =   2310
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dcFornecedor 
         Bindings        =   "Relatorioapagar.frx":0035
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   1875
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcCentroDeCusto 
         Bindings        =   "Relatorioapagar.frx":004A
         Height          =   315
         Left            =   90
         TabIndex        =   0
         Top             =   480
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "C.CUSTO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   105
         TabIndex        =   14
         Top             =   210
         Width           =   1965
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "A"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   1980
         TabIndex        =   11
         Top             =   2340
         Width           =   210
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "DE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   105
         TabIndex        =   10
         Top             =   2340
         Width           =   795
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "SITUAÇÃO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   105
         TabIndex        =   9
         Top             =   855
         Width           =   1965
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "FORNECEDOR"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   120
         TabIndex        =   8
         Top             =   1635
         Width           =   2085
      End
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   3420
      Picture         =   "Relatorioapagar.frx":005F
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3795
      Width           =   1060
   End
   Begin VB.CommandButton cmdConsultar 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   810
      Picture         =   "Relatorioapagar.frx":0C61
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3795
      Width           =   1060
   End
   Begin Crystal.CrystalReport Relvenc 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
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
      Caption         =   "Adodc2"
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
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   90
      TabIndex        =   12
      Top             =   3690
      Width           =   4830
   End
End
Attribute VB_Name = "Relatorioapagar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bIgnorarFormActive As Boolean
Private nCodigoCentroCusto As Integer
Private Sub cmdConsultar_Click()
On Error GoTo erororj
            
Adodc1.Refresh
If Adodc1.Recordset.RecordCount > 0 Then
    Adodc1.Recordset.MoveFirst
    While Not Adodc1.Recordset.EOF
                Adodc1.Recordset.Delete
                Adodc1.Recordset.MoveNext
    Wend
End If

nreg = 100
While nreg > -1
      Adodc1.Recordset.AddNew
      Adodc1.Recordset!codigo = nreg
      Adodc1.Recordset!datai = IIf(Not IsDate(datai), CDate("01/01/1901"), datai)
      Adodc1.Recordset!dataf = IIf(Not IsDate(dataf), CDate("01/01/1901"), dataf)
      Adodc1.Recordset!datai2 = IIf(Not IsDate(datai2), CDate("01/01/1901"), datai2)
      Adodc1.Recordset!dataf2 = IIf(Not IsDate(dataf2), CDate("01/01/1901"), dataf2)
      Adodc1.Recordset!PARTEXTO1 = DataCombo2
      Adodc1.Recordset.Update
      nreg = nreg - 1
Wend

Adodc1.Refresh
If chkOrdem.Value <> 1 Then
    Relvenc.ReportFileName = "apagar.rpt"
Else
    Relvenc.ReportFileName = "apagar2.rpt"
End If

LogarRelatorio Relvenc

Relvenc.WindowState = crptMaximized
    
    
    
If DataCombo1 = "Todos" Then
   Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Format(datai, "mm/dd/yy") & "# and {apagar.vencimento}<=#" & Format(dataf, "mm/dd/yy") & "# and {apagar.loja}=" & Form1.lojaAtual.Recordset!codigo
Else
    If DataCombo1 = "Pagos/Amortizados" Then
        Relvenc.SelectionFormula = "{baixapag.datapagamento}>=#" & Format(datai, "mm/dd/yy") & "# and {baixapag.datapagamento}<=#" & Format(dataf, "mm/dd/yy") & "# and {apagar.situacao}='Q' and {apagar.loja}=" & Form1.lojaAtual.Recordset!codigo
    'ElseIf dataCombo1 = "Amortizados" Then
           
       '   Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Format(datai, "mm/dd/yy") & "# and {apagar.vencimento}<=#" & Format(dataf, "mm/dd/yy") & "# and {apagar.situacao}='A' and {apagar.loja}=" & Form1.lojaAtual.Recordset!codigo
    Else
          Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Format(datai, "mm/dd/yy") & "# and {apagar.vencimento}<=#" & Format(dataf, "mm/dd/yy") & "# AND {apagar.SITUACAO}<> 'A' AND {apagar.SITUACAO}<>'Q' and {apagar.loja}=" & Form1.lojaAtual.Recordset!codigo
    End If
   
End If

If IsNumeric(dcFornecedor.BoundText) Then
    Relvenc.SelectionFormula = Relvenc.SelectionFormula & " AND {APAGAR.CODCLIENTE}='" & dcFornecedor.BoundText & "'"
End If

Relvenc.SelectionFormula = Relvenc.SelectionFormula & IIf(nCodigoCentroCusto <> 0, " and {APAGAR.CENTRODECUSTO}=" & nCodigoCentroCusto, "")


Relvenc.Action = 1
   
    
    
    
    Exit Sub
erororj:
    MsgBox Err.Description
    Resume Next
    
End Sub



Private Sub Command3_Click()
Unload Me
End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)

End Sub
Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)

End Sub


Private Sub dcCentroDeCusto_LostFocus()

nCodigoCentroCusto = IIf(dcCentroDeCusto.BoundText = "", 0, dcCentroDeCusto.BoundText)
If nCodigoCentroCusto = 0 Then
    dcCentroDeCusto = "<TODOS>"
End If
End Sub

Private Sub dcFornecedor_LostFocus()
If Len(Trim(dcFornecedor)) = 0 Then
   dcFornecedor = "<< TODOS OS FORNECEDORES >>"
End If
End Sub

Private Sub Form_Activate()
On Error GoTo kdjsk

If Not bIgnorarFormActive Then
bIgnorarFormActive = True
nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

Dim nCodigoCentroDeCustoSelecionado As Integer

'apagar_SelecionarCentroCusto.Show 1
nCodigoCentroDeCustoSelecionado = apagar_SelecionarCentroCusto.nCodigoCentroCustoSelecionado
'If nCodigoCentroDeCustoSelecionado > 0 Then
   'If CentroCusto_VerificarAcessoUsuario(nCodigoCentroDeCustoSelecionado, nCodUsuarioLogado) Then
      nCodigoCentroCusto = nCodigoCentroDeCustoSelecionado
   'Else
   '     MsgBox "Acesso negado ao centro de custo selecionado", vbExclamation
    '    Unload apagar_SelecionarCentroCusto
   '     Unload Me
   ''     Exit Sub
   'End If
'Else
'    MsgBox "É preciso selecionar um centro de custo", vbExclamation
'    Unload apagar_SelecionarCentroCusto
'    Unload Me
'    Exit Sub
'End If

dcCentroDeCusto.SetFocus

End If
Exit Sub
kdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  SendKeys "{TAB}"
End If
End Sub

Private Sub Form_Load()
On Error GoTo sldkjskj

        AbrirConexaoUniversal True
        Set dcFornecedor.RowSource = cnConexaoUniversal.Execute("select codigo,nome from fornecedores where loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome")
        dcFornecedor.ListField = "nome"
        dcFornecedor.BoundColumn = "codigo"
        
        Set dcCentroDeCusto.RowSource = cnConexaoUniversal.Execute("select * from apagar_CentroDeCusto where loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome")
        dcCentroDeCusto.ListField = "nome"
        dcCentroDeCusto.BoundColumn = "codigo"
        
        
        
        
Exit Sub
sldkjskj:
MsgBox Err.Description

End Sub

Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
End Sub
