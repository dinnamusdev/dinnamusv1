VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form LiquidezCrediario 
   BackColor       =   &H80000004&
   Caption         =   "Relatorio de Liquidez do Crediario"
   ClientHeight    =   2895
   ClientLeft      =   6030
   ClientTop       =   5325
   ClientWidth     =   5865
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2895
   ScaleWidth      =   5865
   Begin VB.Frame Frame1 
      Caption         =   "Período de Analise"
      Height          =   1020
      Left            =   60
      TabIndex        =   2
      Top             =   210
      Width           =   5715
      Begin MSMask.MaskEdBox datai 
         Height          =   330
         Left            =   1125
         TabIndex        =   3
         Top             =   285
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
         Left            =   3555
         TabIndex        =   4
         Top             =   270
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
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Do Dia"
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
         Height          =   330
         Left            =   195
         TabIndex        =   6
         Top             =   315
         Width           =   1965
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "a"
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
         Height          =   330
         Left            =   2535
         TabIndex        =   5
         Top             =   315
         Width           =   720
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   855
      Left            =   240
      Picture         =   "LiquidezCrediario.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1830
      Width           =   1320
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Fechar"
      Height          =   855
      Left            =   4305
      Picture         =   "LiquidezCrediario.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1815
      Width           =   1320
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
      WindowShowSearchBtn=   -1  'True
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.Label Label3 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1065
      Left            =   75
      TabIndex        =   7
      Top             =   1710
      Width           =   5745
   End
End
Attribute VB_Name = "LiquidezCrediario"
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

Private Sub Command1_Click()
   On Error GoTo erororj
            
    Adodc1.Refresh
    If Adodc1.Recordset.RecordCount > 0 Then
        Adodc1.Recordset.MoveFirst
        While Not Adodc1.Recordset.EOF
                    Adodc1.Recordset.Delete
                    Adodc1.Recordset.MoveNext
        Wend
    End If
    
    Adodc1.Recordset.AddNew
    Adodc1.Recordset!codigo = Form1.lojaAtual.Recordset!codigo
    Adodc1.Recordset!datai = IIf(Not IsDate(datai), CDate("01/01/1901"), datai)
    Adodc1.Recordset!dataf = IIf(Not IsDate(dataf), CDate("01/01/1901"), dataf)
    
    Adodc1.Recordset!PARTEXTO1 = cSituacao
    Adodc1.Recordset.Update
            
            
             
         
    ret = Relvenc.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    Relvenc.WindowState = crptMaximized
    
    Relvenc.ReportFileName = "AnaliseDeCrediario.rpt"

    Relvenc.SelectionFormula = "{areceber.vencimento}>=#" & Format(datai, "mm/dd/yy") & "# and {areceber.vencimento}<=#" & Format(dataf, "mm/dd/yy") & "# "
       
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
            If Len(Trim(dataCombo1)) = 0 Then
               dataCombo1 = "TODAS"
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
    datai.SetFocus
End If
End Sub

Private Sub DataCombo1_LostFocus()
            If Len(Trim(dataCombo1)) = 0 Then
               
               dataCombo1 = "TODAS"
               codloja = 999
            End If
End Sub

Private Sub DataCombo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    datai.SetFocus
End If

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
 
 datai.SetFocus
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
