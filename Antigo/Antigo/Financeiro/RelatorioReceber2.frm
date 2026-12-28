VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelatorioReceber2 
   BackColor       =   &H80000007&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Duplicatas a Receber Resumido/Cliente"
   ClientHeight    =   4260
   ClientLeft      =   6015
   ClientTop       =   5310
   ClientWidth     =   5880
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4260
   ScaleWidth      =   5880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      BackColor       =   &H80000007&
      Caption         =   "Resumir por Dia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   270
      Left            =   1695
      TabIndex        =   10
      Top             =   915
      Value           =   1  'Checked
      Width           =   1725
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Bindings        =   "RelatorioReceber2.frx":0000
      Height          =   315
      Left            =   1695
      TabIndex        =   9
      Top             =   615
      Width           =   3480
      _ExtentX        =   6138
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "NOME"
      Text            =   ""
   End
   Begin VB.ComboBox dataCombo1 
      Height          =   315
      ItemData        =   "RelatorioReceber2.frx":0015
      Left            =   1635
      List            =   "RelatorioReceber2.frx":0025
      TabIndex        =   7
      Top             =   1335
      Width           =   3525
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   855
      Left            =   135
      Picture         =   "RelatorioReceber2.frx":004E
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3360
      Width           =   1320
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   855
      Left            =   4485
      Picture         =   "RelatorioReceber2.frx":0150
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3360
      Width           =   1320
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   330
      Left            =   1590
      TabIndex        =   2
      Top             =   2565
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   582
      _Version        =   393216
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
      Left            =   3525
      TabIndex        =   3
      Top             =   2550
      Width           =   1545
      _ExtentX        =   2725
      _ExtentY        =   582
      _Version        =   393216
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
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   4560
      Top             =   3600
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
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
      Left            =   4515
      Top             =   3600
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
   Begin Crystal.CrystalReport Relvenc 
      Left            =   4800
      Top             =   3495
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
   Begin MSAdodcLib.Adodc Adodc2 
      Height          =   330
      Left            =   4530
      Top             =   3645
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=Principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from clientes order by nome"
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      Height          =   675
      Left            =   1620
      TabIndex        =   11
      Top             =   1725
      Width           =   3495
      Begin VB.OptionButton Option2 
         BackColor       =   &H00000000&
         Caption         =   "Emitidas"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1800
         TabIndex        =   13
         Top             =   270
         Width           =   1350
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00000000&
         Caption         =   "Vencidadas"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   165
         TabIndex        =   12
         Top             =   255
         Value           =   -1  'True
         Width           =   1350
      End
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   330
      Left            =   255
      TabIndex        =   8
      Top             =   615
      Width           =   1965
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Ate"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   330
      Left            =   3000
      TabIndex        =   6
      Top             =   2595
      Width           =   1395
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Do Dia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   330
      Left            =   660
      TabIndex        =   5
      Top             =   2595
      Width           =   1965
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Situação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   330
      Left            =   210
      TabIndex        =   4
      Top             =   1305
      Width           =   1965
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      FillColor       =   &H00C0FFFF&
      Height          =   990
      Left            =   -15
      Top             =   3270
      Width           =   6240
   End
End
Attribute VB_Name = "RelatorioReceber2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub admcartao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cartaosele.SetFocus
End If
End Sub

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

Private Sub cartaosele_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   datai.SetFocus
End If
End Sub

Private Sub cartaosele_LostFocus()
'On Error GoTo erororj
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

Private Sub Command1_Click()
   On Error GoTo erororj
            If Trim(DataCombo2) <> "TODOS" Then
            Adodc2.Recordset.MoveFirst
            Adodc2.Recordset.Find ("NOME='" & DataCombo2 & "'")
            
            If Adodc2.Recordset.EOF Then
               Exit Sub
            Else
                nCodigoForn = Adodc2.Recordset!codigo
                CNOME = Adodc2.Recordset!nome
            End If
            End If
            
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
                      Adodc1.Recordset!PARTEXTO1 = DataCombo1
                      If Option1 = True Then
                        ' Adodc1.Recordset!PARTEXTO1 = "V"
                      Else
                         'Adodc1.Recordset!PARTEXTO1 = "E"
                      End If
                      
                      
                      Adodc1.Recordset.Update
                      nreg = nreg - 1
                Wend
            
            
            Adodc1.Refresh
     
    ret = Relvenc.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    Relvenc.WindowState = crptMaximized
    
If Option1 = True Then
    If DataCombo1 = "TODAS" Then
       If DataCombo2 = "TODOS" Then
          If Check1.Value = 1 Then
             Relvenc.ReportFileName = "areceber3.rpt"
          Else
             Relvenc.ReportFileName = "areceber4.rpt"
          End If
          Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# "
       Else
          If Check1.Value = 1 Then
             Relvenc.ReportFileName = "areceber2.rpt"
          Else
             Relvenc.ReportFileName = "areceber4.rpt"
          End If
          Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
       End If
       
    Else
        If DataCombo1 = "Pagos" Then
            If DataCombo2 = "TODOS" Then
               Relvenc.ReportFileName = "areceber3.rpt"
               Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='Q'"
            Else
               If Check1.Value = 1 Then
                  Relvenc.ReportFileName = "areceber2.rpt"
               Else
                  Relvenc.ReportFileName = "areceber4.rpt"
               End If
               Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='Q' AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
            End If
        ElseIf DataCombo1 = "Amortizados" Then
               If DataCombo2 = "TODOS" Then
                  Relvenc.ReportFileName = "areceber3.rpt"
                  Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='A'"
               Else
                  If Check1.Value = 1 Then
                     Relvenc.ReportFileName = "areceber2.rpt"
                  Else
                     Relvenc.ReportFileName = "areceber4.rpt"
                  End If
                  Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='A' AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
               End If
        Else
              If DataCombo2 = "TODOS" Then
                 Relvenc.ReportFileName = "areceber3.rpt"
                 Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {areceber.SITUACAO}<> 'A' AND {areceber.SITUACAO}<>'Q' "
              Else
                 If Check1.Value = 1 Then
                     Relvenc.ReportFileName = "areceber2.rpt"
                 Else
                    Relvenc.ReportFileName = "areceber4.rpt"
                 End If
                 Relvenc.SelectionFormula = "{areceber.dataresto}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.dataresto}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {areceber.SITUACAO}<> 'A' AND {areceber.SITUACAO}<>'Q' AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
              End If
        End If
       
    End If
Else ' Emissao
    
    If DataCombo1 = "TODAS" Then
       If DataCombo2 = "TODOS" Then
          If Check1.Value = 1 Then
             Relvenc.ReportFileName = "areceber3.rpt"
          Else
             Relvenc.ReportFileName = "areceber4.rpt"
          End If
          Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# "
       Else
          If Check1.Value = 1 Then
             Relvenc.ReportFileName = "areceber2.rpt"
          Else
             Relvenc.ReportFileName = "areceber4.rpt"
          End If
          Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
       End If
       
    Else
        If DataCombo1 = "Pagos" Then
            If DataCombo2 = "TODOS" Then
               Relvenc.ReportFileName = "areceber3.rpt"
               Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='Q'"
            Else
               If Check1.Value = 1 Then
                  Relvenc.ReportFileName = "areceber2.rpt"
               Else
                  Relvenc.ReportFileName = "areceber4.rpt"
               End If
               Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='Q' AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
            End If
        ElseIf DataCombo1 = "Amortizados" Then
               If DataCombo2 = "TODOS" Then
                  Relvenc.ReportFileName = "areceber3.rpt"
                  Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='A'"
               Else
                  If Check1.Value = 1 Then
                     Relvenc.ReportFileName = "areceber2.rpt"
                  Else
                     Relvenc.ReportFileName = "areceber4.rpt"
                  End If
                  Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {areceber.situacao}='A' AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
               End If
        Else
              If DataCombo2 = "TODOS" Then
                 Relvenc.ReportFileName = "areceber3.rpt"
                 Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {areceber.SITUACAO}<> 'A' AND {areceber.SITUACAO}<>'Q' "
              Else
                 If Check1.Value = 1 Then
                     Relvenc.ReportFileName = "areceber2.rpt"
                 Else
                    Relvenc.ReportFileName = "areceber4.rpt"
                 End If
                 Relvenc.SelectionFormula = "{areceber.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {areceber.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# AND {areceber.SITUACAO}<> 'A' AND {areceber.SITUACAO}<>'Q' AND {areceber.CODCLIENTE}='" & nCodigoForn & "'"
              End If
        End If
       
    End If
    
    
End If
    
       
   'Relvenc.SelectionFormula = "{parcvendacartao.emissao}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {parcvendacartao.emissao}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "#"
 
    Relvenc.RetrieveDataFiles
    
    Relvenc.Action = 1
   
    
    
    
    Exit Sub
erororj:
    MsgBox Err.Description
    
End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Command3_Click()
 On Error GoTo erororj
            If Len(Trim(DataCombo1)) = 0 Then
               DataCombo1 = "TODAS"
               codloja = 999
               
            End If
            Adodc1.Refresh
            If Adodc1.Recordset.RecordCount > 0 Then
                Adodc1.Recordset.MoveFirst
                While Not Adodc1.Recordset.EOF
                            Adodc1.Recordset.Delete
                            Adodc1.Recordset.MoveNext
                Wend
            End If
            
                nreg = 20
                While nreg > 0
                      
                      Adodc1.Recordset.AddNew
                      Adodc1.Recordset!codigo = nreg
                      Adodc1.Recordset!datai = datai2
                      Adodc1.Recordset!dataf = dataf2
                      Adodc1.Recordset!PARTEXTO1 = codloja
                      
                      Adodc1.Recordset.Update
                      nreg = nreg - 1
                Wend
            
            
            Adodc1.Refresh
            
         
    ret = programacao.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    ret2 = totais.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    
    programacao.WindowState = crptMaximized
    programacao.ReportFileName = "C:\saeg\progcartao.rpt"
   
    
    If codloja <> 999 Then
       programacao.SelectionFormula = "{parcvendacartao.emissao}>=#" & Month(datai2) & "/" & Day(datai2) & "/" & Year(datai2) & "# and {parcvendacartao.emissao}<=#" & Month(dataf2) & "/" & Day(dataf2) & "/" & Year(dataf2) & "# and {vendascartao.loja}=" & Val(codloja)
    Else
      programacao.SelectionFormula = "{parcvendacartao.emissao}>=#" & Month(datai2) & "/" & Day(datai2) & "/" & Year(datai2) & "# and {parcvendacartao.emissao}<=#" & Month(dataf2) & "/" & Day(dataf2) & "/" & Year(dataf2) & "#"
    End If
    programacao.RetrieveDataFiles
    
    programacao.Action = 1
     
    'totais.Action = 1
   
    
    
    
    Exit Sub
erororj:
    MsgBox Err.Description
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Option1.SetFocus
End If
End Sub

Private Sub DataCombo1_LostFocus()
            If Len(Trim(DataCombo1)) = 0 Then
               
               DataCombo1 = "TODAS"
               codloja = 999
            End If
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If Len(Trim(DataCombo2)) = 0 Then
        DataCombo2 = "TODOS"
    End If
    DataCombo1.SetFocus
    
End If

End Sub

Private Sub DataCombo2_LostFocus()
'If Trim(DataCombo2) <> "TODOS" Then
'   Check1.Visible = True
'Else
'   Check1.Visible = False
'End If

End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)

End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   command1.SetFocus
End If

End Sub

Private Sub dataf2_GotFocus()
dataf2.SelStart = 0
dataf2.SelLength = Len(dataf2)
End Sub

Private Sub dataf2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
command1.SetFocus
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

Private Sub dtVenCartao_WillMove(ByVal adReason As ADODB.EventReasonEnum, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)

End Sub

Private Sub datai2_GotFocus()
datai2.SelStart = 0
datai2.SelLength = Len(datai2)

End Sub

Private Sub datai2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dataf2.SetFocus
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)

            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If
 
Adodc2.RecordSource = "select codigo,nome from clientes where loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
Adodc2.Refresh

 DataCombo2.SetFocus
End Sub

Private Sub lojasele_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    admcartao.SetFocus
End If
End Sub

Private Sub lojasele_LostFocus()
On Error GoTo eorkr
If Len(Trim(lojasele)) > 0 And Trim(lojasele) <> "TODAS" Then
               With Adodc2.Recordset
                     .MoveFirst
                     .Find ("nome='" & lojasele & "'")
                     If Not .EOF Then
                        codloja2 = !codigo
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

Private Sub Option1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 datai.SetFocus
End If
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 datai.SetFocus
End If
End Sub
