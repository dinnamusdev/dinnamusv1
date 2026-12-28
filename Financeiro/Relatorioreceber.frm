VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form Relatorioreceber 
   BackColor       =   &H00DDECEE&
   Caption         =   "Relatorios de Duplicatas a Receber"
   ClientHeight    =   3615
   ClientLeft      =   6030
   ClientTop       =   5325
   ClientWidth     =   4485
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3615
   ScaleWidth      =   4485
   Begin VB.CommandButton cmdConsultar 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Consultar"
      Height          =   765
      Left            =   630
      Picture         =   "Relatorioreceber.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2760
      Width           =   1060
   End
   Begin VB.CommandButton Command3 
      Caption         =   "&Fechar"
      Height          =   765
      Left            =   2910
      Picture         =   "Relatorioreceber.frx":0B1A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2760
      Width           =   1060
   End
   Begin Crystal.CrystalReport Relvenc 
      Left            =   4605
      Top             =   2880
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "areceber.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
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
      Height          =   2580
      Left            =   60
      TabIndex        =   7
      Top             =   60
      Width           =   4380
      Begin VB.Frame Frame2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Opções do Relatório"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2340
         Left            =   4410
         TabIndex        =   11
         Top             =   165
         Width           =   3015
         Begin VB.CheckBox chkOrdem 
            BackColor       =   &H00DDECEE&
            Caption         =   "Exibir Dados por Ordem de Vencto"
            Height          =   360
            Left            =   165
            TabIndex        =   14
            Top             =   780
            Width           =   2370
         End
         Begin VB.CheckBox chkExibirPagto 
            BackColor       =   &H00DDECEE&
            Caption         =   "Exibir Dados do Pagamento"
            Height          =   360
            Left            =   165
            TabIndex        =   12
            Top             =   360
            Value           =   1  'Checked
            Width           =   2370
         End
      End
      Begin VB.ComboBox dataCombo1 
         Appearance      =   0  'Flat
         Height          =   315
         ItemData        =   "Relatorioreceber.frx":171C
         Left            =   165
         List            =   "Relatorioreceber.frx":172C
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   630
         Width           =   4125
      End
      Begin MSMask.MaskEdBox datai 
         Height          =   330
         Left            =   570
         TabIndex        =   2
         Top             =   1905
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
         Left            =   2265
         TabIndex        =   3
         Top             =   1905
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
      Begin MSDataListLib.DataCombo dcClientes 
         Bindings        =   "Relatorioreceber.frx":1761
         Height          =   315
         Left            =   165
         TabIndex        =   1
         Top             =   1410
         Width           =   4125
         _ExtentX        =   7276
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "CLIENTE"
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
         Left            =   165
         TabIndex        =   13
         Top             =   1170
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
         Left            =   180
         TabIndex        =   10
         Top             =   330
         Width           =   1965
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
         Left            =   120
         TabIndex        =   9
         Top             =   1935
         Width           =   795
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
         Left            =   1995
         TabIndex        =   8
         Top             =   1935
         Width           =   210
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   4410
      Top             =   1950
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
   Begin MSAdodcLib.Adodc tabelach 
      Height          =   330
      Left            =   4140
      Top             =   1635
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
      RecordSource    =   "select * from SituacaoCH"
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
      Left            =   -15
      TabIndex        =   6
      Top             =   2670
      Width           =   4470
   End
End
Attribute VB_Name = "Relatorioreceber"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 

Private Sub admcartao_LostFocus()
On Error GoTo asjkjsk
If Len(Trim(admcartao)) > 0 Then
               With ADM.Recordset
                     .MoveFirst
                     .Find ("nomeadm='" & admcartao & "'")
                     If Not .EOF Then
                        codadm = !codigoadm
                     End If
                     CARTAOCRED.RecordSource = "select * from cartoes where codigoadm=" & Val(codadm)
                     CARTAOCRED.Refresh
               End With
            Else
               admcartao = "TODOS"
               codadm = 999
            End If
           
            Exit Sub
asjkjsk:
            MsgBox Err.Description
            
End Sub

 

Private Sub cartaosele_LostFocus()
On Error GoTo erororj
CARTAOCRED.Refresh
If Len(Trim(cartaosele)) > 0 Then
               With CARTAOCRED.Recordset
                     .MoveFirst
                     .Find ("nome='" & cartaosele & "'")
                     If Not .EOF Then
                        codcartao = !codigocartao
                     End If
               End With
            Else
               cartaosele = "TODOS"
               codcartao = 999
            End If
            
            Exit Sub
erororj:
            MsgBox Err.Description
            
End Sub

Private Sub Combo1_Change()

End Sub

Private Sub cmdConsultar_Click()
   On Error GoTo erororj
            
             Adodc1.Refresh
           ' If Adodc1.Recordset.RecordCount > 0 Then
           '     Adodc1.Recordset.MoveFirst
           '     While Not Adodc1.Recordset.EOF
           '                 Adodc1.Recordset.Delete
           '                 Adodc1.Recordset.MoveNext
           '     Wend
           ' End If
           '
                nreg = 100
           '     While nreg > -1
           '           Adodc1.Recordset.AddNew
            '          Adodc1.Recordset!codigo = nreg
             '         Adodc1.Recordset!datai = IIf(Not IsDate(datai), CDate("01/01/1901"), datai)
            '          Adodc1.Recordset!dataf = IIf(Not IsDate(dataf), CDate("01/01/1901"), dataf)
            '          Adodc1.Recordset!datai2 = IIf(Not IsDate(datai2), CDate("01/01/1901"), datai2)
            '          Adodc1.Recordset!dataf2 = IIf(Not IsDate(dataf2), CDate("01/01/1901"), dataf2)
            '          cSitucao = ""
            '
              '        Adodc1.Recordset!PARTEXTO1 = cSituacao
               '       Adodc1.Recordset.Update
               '       nreg = nreg - 1
               ' Wend
                
            
            
            Adodc1.Refresh
         
         
    If dataCombo1 = "Pagos/Amortizados" Then
       cSituacao = "QA"
    ElseIf dataCombo1 = "Amortizados" Then
           cSituacao = "A"
    ElseIf dataCombo1 = "Cancelados" Then
          cSituacao = "R"
    ElseIf dataCombo1 = "Pendentes" Then
           cSituacao = "NA"
    Else
      cSituacao = "ANCKQ"
    End If
     
    Relvenc.WindowState = crptMaximized
           
    'LogarRelatorio Relvenc
    If chkOrdem.Value <> 1 Then
        Relvenc.ReportFileName = "areceber.rpt"
    Else
        Relvenc.ReportFileName = "areceber2.rpt"
    End If
    
    If UCase(dataCombo1) = "TODOS" Then
       'Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Format(datai, "mm/dd/yy") & "# and {areceber.dataresto}<=#" & Format(dataf, "mm/dd/yy") & "# "
    Else
        If dataCombo1 = "Pagos/Amortizados" Then
        '      Relvenc.SelectionFormula = "{baixarec.datapagamento}>=#" & Format(datai, "mm/dd/yy") & "# and {baixarec.datapagamento}<=#" & Format(dataf, "mm/dd/yy") & "#"
        '      Relvenc.ReportFileName = "areceber.rpt"
        Else
        '      Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Format(datai, "mm/dd/yy") & "# and {areceber.dataresto}<=#" & Format(dataf, "mm/dd/yy") & "# AND {areceber.SITUACAO} IN ('" & cSituacao & "')"
        End If
    End If
    If IsNumeric(dcClientes.BoundText) Then
       'Relvenc.SelectionFormula = Relvenc.SelectionFormula & " AND {ARECEBER.CODCLIENTE}='" & dcClientes.BoundText & "'"
    End If
    Dim CodCliente As Long
    
    If IsNumeric(dcClientes.BoundText) Then
        CodCliente = CDbl(dcClientes.BoundText)
    Else
        CodCliente = 0
    End If
    LogarRelatorio Relvenc
    
    Relvenc.ParameterFields(0) = "@nLojaAtual;" & Form1.lojaAtual.Recordset.Fields("codigo").Value & ";true"
    Relvenc.ParameterFields(1) = "@nCodigoCliente;" & CodCliente & ";true"
    Relvenc.ParameterFields(2) = "@StatusVencimento;;true"
    Relvenc.ParameterFields(3) = "@Situacao;" & cSituacao & ";true"
    If dataCombo1 <> "Pagos/Amortizados" Then
        Relvenc.ParameterFields(4) = "@VencimentoInicial;Date(" & Format(datai, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        Relvenc.ParameterFields(5) = "@VencimentoFinal;Date(" & Format(dataf, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    Else
        Relvenc.ParameterFields(4) = "@VencimentoInicial;Date(" & Format("1900-01-01", "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        Relvenc.ParameterFields(5) = "@VencimentoFinal;Date(" & Format("1900-01-01", "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    End If
    Relvenc.ParameterFields(6) = "@EmissaoInicial;Date(" & Format("1900-01-01", "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    Relvenc.ParameterFields(7) = "@EmissaoFinal;Date(" & Format("1900-01-01", "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    If dataCombo1 = "Pagos/Amortizados" Then
        Relvenc.ParameterFields(8) = "@PagtoInicial;Date(" & Format(datai, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        Relvenc.ParameterFields(9) = "@PagtoFinal;Date(" & Format(dataf, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    Else
        Relvenc.ParameterFields(8) = "@PagtoInicial;Date(" & Format("1900-01-01", "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        Relvenc.ParameterFields(9) = "@PagtoFinal;Date(" & Format("1900-01-01", "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        
    End If
   
    'Relvenc.ParameterFields(8) = "@ExibirInfoPagamento;" & IIf(chkExibirPagto.Value = 1, "true", "false") & ";true"
    
    
    
    'Relvenc.RetrieveStoredProcParams
    
    
    'Relvenc.StoredProcParam(0) = "@nLojaAtual;"Form1.lojaAtual.Recordset.Fields("codigo").Value & "
    'Relvenc.StoredProcParam(1) = dcClientes.BoundText
    'Relvenc.StoredProcParam(2) = ""
    'Relvenc.StoredProcParam(3) = cSituacao
    'Relvenc.StoredProcParam(4) = Format(datai, "yyyy-mm-dd") & " 00:00:00.000"
    'Relvenc.StoredProcParam(5) = Format(dataf, "yyyy-mm-dd") & " 00:00:00.000"
    'Relvenc.StoredProcParam(6) = Format(datai, "yyyy-mm-dd") & " 00:00:00.000"
    'Relvenc.StoredProcParam(7) = Format(datai, "yyyy-mm-dd") & " 00:00:00.000"
    'Relvenc.ParameterFields(0) = "@ExibirInfoPagamento;" & IIf(chkExibirPagto.Value = 1, "true", "false") & ";true"
    
    'vbNull
    
   '
   'Relvenc.SelectionFormula = "{parcvendacartao.vencimento}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {parcvendacartao.vencimento}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "#"
   'MsgBox Relvenc.SelectionFormula & "  -   " & Relvenc.ReportFileName
    
 
    
    Relvenc.Action = 1
   
    
    
    
    Exit Sub
erororj:
    MsgBox Err.Description
    Resume Next
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()
Unload Me
End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo skdjsk

If Len(Trim(dataCombo1)) = 0 Then
    dataCombo1 = "Todos"
End If
 
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
 
End Sub

Private Sub DataCombo2_LostFocus()
On Error GoTo asjkjsk
            If Len(Trim(DataCombo2)) > 0 Then
               With tabelach.Recordset
                     .MoveFirst
                     .Find ("descricao='" & DataCombo2 & "'")
                     If .EOF Then
                        MsgBox "Ocorrência não encontrada"
                     End If
               End With
            Else
               DataCombo2 = "TODAS"
            End If
           
            Exit Sub
asjkjsk:
            MsgBox Err.Description
End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)

End Sub

Private Sub dataf2_GotFocus()
dataf2.SelStart = 0
dataf2.SelLength = Len(dataf2)
End Sub

Private Sub dataf2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Command1.SetFocus
End If
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)

End Sub

Private Sub dtVenCartao_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub

Private Sub datai2_GotFocus()
datai2.SelStart = 0
datai2.SelLength = Len(datai2)

End Sub

Private Sub datai2_KeyPress(KeyAscii As Integer)
 
End Sub

Private Sub dcTiposPagamentos_KeyPress(KeyAscii As Integer)
End Sub

Private Sub dcTiposPagamentos_LostFocus()
On Error GoTo sjdhsj
If Len(Trim(dcTiposPagamentos)) = 0 Then
   dcTiposPagamentos = "<< TODAS >>"
End If
Exit Sub
sjdhsj:
MsgBox Err.Description
End Sub

Private Sub dcClientes_LostFocus()
If Len(Trim(dcClientes)) = 0 Then
   dcClientes = "<< TODOS OS CLIENTES >>"
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
 
 dataCombo1.SetFocus
End Sub

 

Private Sub lojasele_LostFocus()
On Error GoTo eorkr
If Len(Trim(lojasele)) > 0 And Trim(lojasele) <> "TODAS" Then
               With Adodc2.Recordset
                     .MoveFirst
                     .Find ("nome='" & lojasele & "'")
                     If Not .EOF Then
                        codloja2 = !Codigo
                     End If
                     
               End With
            Else
               lojasele = "TODAS"
               codloja2 = 999
            End If
            Exit Sub
eorkr:
            MsgBox Err.Description
            
End Sub

Private Sub SSTab1_DblClick()

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_Load()
On Error GoTo kdskj

        AbrirConexaoUniversal True
        Set dcClientes.RowSource = cnConexaoUniversal.Execute("select codigo,nome from clientes where loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome")
        dcClientes.ListField = "nome"
        dcClientes.BoundColumn = "codigo"
        
Exit Sub
kdskj:
MsgBox Err.Description
            
End Sub

Private Sub Form_Unload(Cancel As Integer)
FechaConexaoUniversal , True
End Sub
