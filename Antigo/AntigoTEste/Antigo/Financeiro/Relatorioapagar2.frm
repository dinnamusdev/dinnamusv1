VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form Relatorioapagar2 
   BackColor       =   &H80000007&
   Caption         =   "Duplicatas a pagar Resumido/Fornecedor"
   ClientHeight    =   3660
   ClientLeft      =   6030
   ClientTop       =   5325
   ClientWidth     =   5880
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3660
   ScaleWidth      =   5880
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
      Bindings        =   "Relatorioapagar2.frx":0000
      Height          =   315
      Left            =   1695
      TabIndex        =   9
      Top             =   600
      Width           =   3480
      _ExtentX        =   6138
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "NOME"
      Text            =   ""
   End
   Begin VB.ComboBox dataCombo1 
      Height          =   315
      ItemData        =   "Relatorioapagar2.frx":0015
      Left            =   1635
      List            =   "Relatorioapagar2.frx":0025
      TabIndex        =   7
      Top             =   1335
      Width           =   3525
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   855
      Left            =   120
      Picture         =   "Relatorioapagar2.frx":004E
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2715
      Width           =   1320
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   855
      Left            =   4470
      Picture         =   "Relatorioapagar2.frx":0150
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2745
      Width           =   1320
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   330
      Left            =   1590
      TabIndex        =   2
      Top             =   1965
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
      Top             =   1950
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
      Left            =   4545
      Top             =   2985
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
      Left            =   4500
      Top             =   2985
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
      Left            =   4785
      Top             =   2880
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
      Left            =   4515
      Top             =   3030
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
      RecordSource    =   "select * from Fornecedores order by nome"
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
      BackStyle       =   0  'Transparent
      Caption         =   "Fornecedor"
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
      Top             =   1995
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
      Top             =   1995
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
      Left            =   -30
      Top             =   2655
      Width           =   6240
   End
End
Attribute VB_Name = "Relatorioapagar2"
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
   DataI.SetFocus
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
            Adodc2.Recordset.Find ("NOME='" & DataCombo2 & "'")
            If Adodc2.Recordset.EOF Then
               Exit Sub
            Else
                nCodigoForn = Adodc2.Recordset!codigo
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
                      Adodc1.Recordset!DataI = IIf(Not IsDate(DataI), CDate("01/01/1901"), DataI)
                      Adodc1.Recordset!DataF = IIf(Not IsDate(DataF), CDate("01/01/1901"), DataF)
                      Adodc1.Recordset!datai2 = IIf(Not IsDate(datai2), CDate("01/01/1901"), datai2)
                      Adodc1.Recordset!dataf2 = IIf(Not IsDate(dataf2), CDate("01/01/1901"), dataf2)
                      Adodc1.Recordset!PARTEXTO1 = DataCombo2
                      Adodc1.Recordset.Update
                      nreg = nreg - 1
                Wend
            
            
            Adodc1.Refresh
     
    ret = Relvenc.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    Relvenc.WindowState = crptMaximized
    
 
    If DataCombo1 = "TODAS" Then
       If DataCombo2 = "TODOS" Then
          If Check1.Value = 1 Then
             Relvenc.ReportFileName = "apaga3.rpt"
          Else
             Relvenc.ReportFileName = "apaga4.rpt"
          End If
          Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# "
       Else
          If Check1.Value = 1 Then
             Relvenc.ReportFileName = "apaga2.rpt"
          Else
             Relvenc.ReportFileName = "apaga4.rpt"
          End If
          Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# AND {apagar.CODCLIENTE}='" & nCodigoForn & "'"
       End If
       
    Else
        If DataCombo1 = "Pagos" Then
            If DataCombo2 = "TODOS" Then
               Relvenc.ReportFileName = "apaga3.rpt"
               Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {apagar.situacao}='Q'"
            Else
               If Check1.Value = 1 Then
                  Relvenc.ReportFileName = "apaga2.rpt"
               Else
                  Relvenc.ReportFileName = "apaga4.rpt"
               End If
               Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {apagar.situacao}='Q' AND {apagar.CODCLIENTE}='" & nCodigoForn & "'"
            End If
        ElseIf DataCombo1 = "Amortizados" Then
               If DataCombo2 = "TODOS" Then
                  Relvenc.ReportFileName = "apaga3.rpt"
                  Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {apagar.situacao}='A'"
               Else
                  If Check1.Value = 1 Then
                     Relvenc.ReportFileName = "apaga2.rpt"
                  Else
                     Relvenc.ReportFileName = "apaga4.rpt"
                  End If
                  Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(DataF) & "/" & Year(DataF) & "# and {apagar.situacao}='A' AND {apagar.CODCLIENTE}='" & nCodigoForn & "'"
               End If
        Else
              If DataCombo2 = "TODOS" Then
                 Relvenc.ReportFileName = "apaga3.rpt"
                 Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(dataf2) & "/" & Year(DataF) & "# AND {apagar.SITUACAO}<> 'A' AND {apagar.SITUACAO}<>'Q' "
              Else
                 If Check1.Value = 1 Then
                     Relvenc.ReportFileName = "apaga2.rpt"
                 Else
                    Relvenc.ReportFileName = "apaga4.rpt"
                 End If
                 Relvenc.SelectionFormula = "{apagar.vencimento}>=#" & Month(DataI) & "/" & Day(DataI) & "/" & Year(DataI) & "# and {apagar.vencimento}<=#" & Month(DataF) & "/" & Day(dataf2) & "/" & Year(DataF) & "# AND {apagar.SITUACAO}<> 'A' AND {apagar.SITUACAO}<>'Q' AND {apagar.CODCLIENTE}='" & nCodigoForn & "'"
              End If
        End If
       
    End If
    
    
   'Relvenc.SelectionFormula = "{parcvendacartao.vencimento}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {parcvendacartao.vencimento}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "#"
   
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
                      Adodc1.Recordset!DataI = datai2
                      Adodc1.Recordset!DataF = dataf2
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
       programacao.SelectionFormula = "{parcvendacartao.vencimento}>=#" & Month(datai2) & "/" & Day(datai2) & "/" & Year(datai2) & "# and {parcvendacartao.vencimento}<=#" & Month(dataf2) & "/" & Day(dataf2) & "/" & Year(dataf2) & "# and {vendascartao.loja}=" & Val(codloja)
    Else
      programacao.SelectionFormula = "{parcvendacartao.vencimento}>=#" & Month(datai2) & "/" & Day(datai2) & "/" & Year(datai2) & "# and {parcvendacartao.vencimento}<=#" & Month(dataf2) & "/" & Day(dataf2) & "/" & Year(dataf2) & "#"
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
    DataI.SetFocus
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
DataF.SelStart = 0
DataF.SelLength = Len(DataF)

End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Command1.SetFocus
End If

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
DataI.SelStart = 0
DataI.SelLength = Len(DataI)

End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    DataF.SetFocus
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
