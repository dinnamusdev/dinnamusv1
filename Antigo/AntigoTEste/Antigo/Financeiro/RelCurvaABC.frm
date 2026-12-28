VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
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
      Left            =   4680
      TabIndex        =   18
      Top             =   2280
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
         TabIndex        =   20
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
         TabIndex        =   19
         Top             =   480
         Width           =   3375
      End
   End
   Begin VB.CheckBox ckFiltro 
      BackColor       =   &H00DDECEE&
      Caption         =   "Filtrar pelas Aberturas e Encerramentos dos Caixa."
      Height          =   195
      Left            =   4440
      TabIndex        =   7
      Top             =   720
      Value           =   1  'Checked
      Width           =   3855
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   5160
      Picture         =   "RelCurvaABC.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3465
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   2040
      Picture         =   "RelCurvaABC.frx":28FC
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3465
      Width           =   1095
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   4800
      TabIndex        =   5
      Top             =   315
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
      Height          =   1050
      Left            =   4680
      TabIndex        =   14
      Top             =   1080
      Width           =   3375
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
         TabIndex        =   8
         Top             =   375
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
         TabIndex        =   9
         Top             =   720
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
      Height          =   2940
      Left            =   120
      TabIndex        =   13
      Top             =   240
      Width           =   4140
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
         Height          =   225
         Index           =   4
         Left            =   150
         TabIndex        =   4
         Top             =   2340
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
         Left            =   135
         TabIndex        =   3
         Top             =   1860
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
         Left            =   150
         TabIndex        =   2
         Top             =   1380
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
         Left            =   135
         TabIndex        =   1
         Top             =   900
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
         TabIndex        =   0
         Top             =   435
         Value           =   -1  'True
         Width           =   2190
      End
   End
   Begin MSAdodcLib.Adodc produtos 
      Height          =   330
      Left            =   3120
      Top             =   2400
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin Crystal.CrystalReport visao 
      Left            =   3960
      Top             =   1560
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "saldoestoque.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox codproduto 
      Height          =   330
      Left            =   3480
      TabIndex        =   12
      Text            =   "Text2"
      Top             =   1680
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   7050
      TabIndex        =   6
      Top             =   315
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
      Left            =   3120
      Top             =   2040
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   330
      Left            =   3120
      Top             =   2640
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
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
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   120
      TabIndex        =   17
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
      Left            =   6600
      TabIndex        =   16
      Top             =   330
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
      Left            =   4395
      TabIndex        =   15
      Top             =   360
      Width           =   1170
   End
End
Attribute VB_Name = "RelCurvaABC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CODFORN_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj

If KeyAscii = 13 Then
   If Len(Trim(CODFORN)) > 0 And Val(CODFORN) <> 0 Then
      fornecedor.RecordSource = "select * from fornecedores where codigo=" & Val(CODFORN) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
      fornecedor.Refresh
      With fornecedor.Recordset
           If .RecordCount = 0 Then
              MsgBox "Fornecedor não encontrado", vbInformation, "Consulta aos Fornecedores"
              CODFORN = ""
           Else
              DataCombo2 = !nome
              codfornreal = !idunico
              Command1.SetFocus
              
           End If
      End With
   Else
      DataCombo2.SetFocus
   End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo DKJGFKJ

If KeyAscii = 13 Then
   If Len(Trim(CODGRUPO)) = 0 Or Val(CODGRUPO) = 0 Then
       grupoatual.SetFocus
   Else
      With grupo.Recordset
                .MoveFirst
                .Find ("CODIGO='" & Trim(CODGRUPO) & "'")
                If .EOF Then
                    MsgBox "Grupo não cadastrado", vbInformation, "Consulta de Grupo"
                    CODGRUPO = ""
                Else
                    grupoatual = !descricao
                    CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
DKJGFKJ:
MsgBox Err.Description
End Sub

Private Sub CODSUBGRUPO_GotFocus()
On Error GoTo dkjfdkjdf
With grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !CHAVEUNICA
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With


Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CODSUBGRUPO_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfgkjdf

If KeyAscii = 13 Then
   If Len(Trim(CODSUBGRUPO)) = 0 Or Val(CODSUBGRUPO) = 0 Then
      DataCombo1.SetFocus
   Else
      With subgrupo.Recordset
               If .RecordCount > 0 Then
                  .MoveFirst
                  .Find ("codigo='" & CODSUBGRUPO & "'")
                  If .EOF Then
                     MsgBox "Sub-Grupo não encontrado", vbInformation, "Consulta do Sub-Grupo"
                     CODSUBGRUPO = ""
                  Else
                    DataCombo1 = !descricao
                    CODFORN.SetFocus
                  End If
               End If
      End With
   End If
End If

Exit Sub
dkjfgkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
On Error GoTo dfkjgfkj
 paramentros.Refresh
    With paramentros.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                      .Delete
                      .MoveFirst
            Wend
        End If
        .AddNew
        !Codigo = Form1.lojaAtual.Recordset!Codigo
        !datai = datai
        !dataf = dataf
        If frmResultado.Visible = True Then
            If opResultado(1).Value = True Then
                !PARTEXTO1 = "Detalhado"
            End If
        End If
        .Update
 
    End With
 
    ret = visao.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    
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
    End If
    
    Dim vDatai, vDataf, vDataLimite, StringControleCX, vControle As String
    If ckFiltro.Value = 1 Then
            If IsDate(datai.Text) = True Then
                vData = CDate(Format(Trim(datai.Text), "d/m/yy"))
                vData = DateAdd("d", -1, vData)
            Else
                MsgBox "Data inválida.", vbInformation, "Automação DinnamuS"
                datai.SetFocus
                datai.SelStart = 0
                datai.SelLength = Len(mkData)
            End If
            
            If IsDate(dataf.Text) = True Then
                vDataf = CDate(Format(Trim(dataf.Text), "d/m/yy"))
            Else
                MsgBox "Data inválida.", vbInformation, "Automação DinnamuS"
                dataf.SetFocus
                dataf.SelStart = 0
                dataf.SelLength = Len(mkData)
            End If
            
            adoConsulta.RecordSource = "SELECT DISTINCT TOP 1 data FROM abrircaixa WHERE (TipoOperacao = 'A') AND (Hora IS NOT NULL) AND (ControleCx IS NOT NULL) AND (Data IS NOT NULL) ORDER BY data"
            adoConsulta.Refresh
            If adoConsulta.Recordset.RecordCount > 0 Then
                vDataLimite = adoConsulta.Recordset!Data
                If CDate(vDataLimite) > CDate(vData) Then
                    vData = vDataLimite
                End If
            Else
                vDataLimite = CDate(Format(Trim(vData), "d/m/yy"))
                vDataLimite = DateAdd("m", -1, vDataLimite)
            End If
            
            StringControleCX = ""
            While Len(StringControleCX) <= 0
                Me.Enabled = False
                adoConsulta.RecordSource = "SELECT DISTINCT ControleCx FROM abrircaixa WHERE data='" & Format(Trim(CDate(vData)), "m/d/yy") & "' AND TipoOperacao = 'A' AND Hora IS NOT NULL"
                adoConsulta.Refresh
                DoEvents
                If adoConsulta.Recordset.RecordCount > 0 Then
                    adoConsulta.Recordset.MoveLast
                    vControle = adoConsulta.Recordset!controlecx
                    StringControleCX = " AND {dadosorc.ControleCx}<>'" & adoConsulta.Recordset!controlecx & "'"
                Else
                    vData = CDate(Format(Trim(vData), "d/m/yy"))
                    vData = DateAdd("d", -1, vData)
                End If
            Wend
            adoConsulta.RecordSource = "SELECT DISTINCT ControleCx FROM abrircaixa WHERE data='" & Format(Trim(CDate(vDataf)), "m/d/yy") & "' AND TipoOperacao = 'A' AND Hora IS NOT NULL"
            adoConsulta.Refresh
            If adoConsulta.Recordset.RecordCount > 0 Then
                adoConsulta.Recordset.MoveLast
                If Trim(adoConsulta.Recordset!controlecx) <> Trim(vControle) Then
                    StringControleCX = StringControleCX & " OR {dadosorc.ControleCx}='" & adoConsulta.Recordset!controlecx & "'"
                End If
            End If
            Me.Enabled = True
    End If
    
    visao.ReportFileName = cArquivo
    visao.SelectionFormula = "{dadosorc.data}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {dadosorc.data}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {dadosorc.loja}=" & Form1.lojaAtual.Recordset!Codigo & StringControleCX
    visao.RetrieveDataFiles
    visao.WindowShowPrintSetupBtn = True
    visao.WindowState = crptMaximized
    visao.Action = 1
    Me.Enabled = True
    Me.Caption = "Curva ABC"
    
Exit Sub
dfkjgfkj:
MsgBox Err.Description
Me.Enabled = True
Resume Next
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo dfkjfkj

If KeyAscii = 13 Then
    If Len(Trim(DataCombo1)) = 0 Or Trim(DataCombo1) = "TODOS" Then
       CODFORN.SetFocus
    Else
      With subgrupo.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("descricao='" & DataCombo1 & "'")
                   If .EOF Then
                      MsgBox "Sub-Grupo não cadastrado", vbInformation, "Consulta do Sub-Grupo"
                      DataCombo1 = ""
                   Else
                      CODSUBGRUPO = !Codigo
                      CODFORN.SetFocus
                   End If
                End If
      End With
    End If
End If


Exit Sub
dfkjfkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo1_LostFocus()
If Len(Trim(DataCombo1)) = 0 Then
    DataCombo1 = "TODOS"
    CODSUBGRUPO = 0
End If
End Sub
Private Sub DataCombo1_GotFocus()
On Error GoTo dkjfdkjdf
With grupo.Recordset
          .Find ("descricao='" & grupoatual & "'")
          If Not .EOF Then
             nCodigoGrupo = !CHAVEUNICA
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=" & nCodigoGrupo
             subgrupo.Refresh
          Else
             subgrupo.RecordSource = "select * from subgrupo where codgrupo=null"
             subgrupo.Refresh
          End If
End With


Exit Sub
dkjfdkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdkj
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Or Trim(DataCombo2) = "TODOS" Then
       DataCombo2 = "TODOS"
       CODFORN = 0
       Command1.SetFocus
    Else
       fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME='" & DataCombo2 & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
       fornecedor.Refresh
       With fornecedor.Recordset
            If .RecordCount = 0 Then
               MsgBox "Fornecedor não cadastrado", vbInformation, "Consulta aos Fornecedores"
               DataCombo2 = ""
            Else
               CODFORN = !Codigo
               codfornreal = !idunico
               Command1.SetFocus
               
            End If
       End With
       
       
    End If
End If

Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjfdkj
If KeyCode >= 32 And KeyCode <> vbKeyDown And KeyCode <> vbKeyUp Then
   
   fornecedor.RecordSource = "SELECT * FROM FORNECEDORES WHERE NOME like '" & DataCombo2 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
   fornecedor.Refresh
   Exit Sub
End If
Exit Sub
dkjfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataCombo2_LostFocus()
If Len(Trim(DataCombo2)) = 0 Then
    DataCombo2 = "TODOS"
End If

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
   Option2(1).SetFocus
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
    dataf.SetFocus
End If

End Sub

Private Sub datai_LostFocus()
If Not IsDate(datai) Then
    MsgBox "Digite um data valida"
    dataf.SetFocus
End If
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
            

'gradeprodutos.Refresh
'VisaoEstoque.Refresh
Option1(1).SetFocus
End Sub

Private Sub grupoatual_KeyPress(KeyAscii As Integer)
On Error GoTo djkdfkj

If KeyAscii = 13 Then
   If Len(Trim(grupoatual)) = 0 Or Trim(grupoatual) = "TODOS" Then
      grupoatual = "TODOS"
      CODGRUPO = 0
      CODSUBGRUPO.SetFocus
   Else
      With grupo.Recordset
                .MoveFirst
                .Find ("DESCRICAO='" & grupoatual & "'")
                If .EOF Then
                   MsgBox "Grupo não encontrado", vbInformation, "Consulta de Grupo"
                   grupoatual = ""
                Else
                   CODGRUPO = !Codigo
                   CODSUBGRUPO.SetFocus
                End If
      End With
   End If
End If

Exit Sub
djkdfkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Text1_GotFocus()
Text1.SelStart = 0
Text1.SelLength = Len(Text1)
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo rrrtkj
If KeyAscii = 13 Then
   If Len(Trim(Text1)) = 0 Or Trim(Text1) = "TODOS" Then
      Text1 = "TODOS"
      CODGRUPO.SetFocus
      Exit Sub
   End If
   produtos.Refresh

                         If Text1 Like "*#*" Then
                                 gradeprodutos.RecordSource = "select * from itensgradeproduto where codbarraint='" & Text1 & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
                                 gradeprodutos.Refresh
                                 If gradeprodutos.Recordset.RecordCount = 0 Then
                                    gradeprodutos.RecordSource = "select * from itensgradeproduto where codbarraforn='" & Text1 & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
                                    gradeprodutos.Refresh
                                    If gradeprodutos.Recordset.RecordCount = 0 Then
                                         gradeprodutos.RecordSource = "select * from itensgradeproduto where REFERENCIA='" & Text1 & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
                                         gradeprodutos.Refresh
                                    End If
                                 End If
                             
                                 If gradeprodutos.Recordset.RecordCount > 0 Then
                                    produtos.RecordSource = "select * from cadproduto where chaveunica=" & gradeprodutos.Recordset!Codigo
                                    produtos.Refresh
                                    
                                    codproduto = gradeprodutos.Recordset!CHAVEUNICA
                                    Text1 = codproduto & " - " & produtos.Recordset!nome & "  " & IIf(IsNull(gradeprodutos.Recordset!COR), "", gradeprodutos.Recordset!COR) & "  " & IIf(IsNull(gradeprodutos.Recordset!tamanho), "", gradeprodutos.Recordset!tamanho)
                                    
                                 Else
                                    produtos.RecordSource = "select * from cadproduto where codigo=" & Val(Text1) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
                                    produtos.Refresh
                                    If produtos.Recordset.RecordCount = 0 Then
                                        MsgBox "Não achou o produto"
                                        Text1 = ""
                                        Exit Sub
                                    Else
                                       produtos.Recordset.MoveFirst
                                       codproduto = produtos.Recordset!Codigo
                                       Text1 = codproduto & " - " & produtos.Recordset!nome & " << GERAL >> "
                                    End If
                                    
                                 End If
                                 
                                 
                                 
                             
                             Else
                             
                             If Len(Trim(Text1)) > 0 Then
                                    ListProdPos.Show 1
                                    Command1.SetFocus
                                    Exit Sub
                              Else
                                  Command1.SetFocus
                              End If
                                    
                                    
                             End If
Command1.SetFocus
End If
Exit Sub
rrrtkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Text1_LostFocus()
    If Len(Trim(Text1)) = 0 Then
        MsgBox "Campo não pode ser vazio"
        Text1.SetFocus
    End If
End Sub


Private Sub opResultado_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
Command1.SetFocus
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
    datai.SetFocus
End If
End Sub

Private Sub Option2_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
opResultado(0).SetFocus
End If
End Sub
