VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form RelVendaCliente 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Relatorio de Venda Por Cliente"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5775
   Icon            =   "RelVendaCliente.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   5775
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      Caption         =   "&Todos"
      Height          =   195
      Left            =   4710
      TabIndex        =   9
      Top             =   195
      Width           =   1095
   End
   Begin MSDataListLib.DataCombo cliente 
      Bindings        =   "RelVendaCliente.frx":1CFA
      Height          =   315
      Left            =   960
      TabIndex        =   7
      Top             =   120
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   945
      TabIndex        =   5
      Top             =   555
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar"
      Height          =   810
      Left            =   3720
      Picture         =   "RelVendaCliente.frx":1D14
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1545
      Width           =   1185
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Consultar"
      Height          =   810
      Left            =   1305
      Picture         =   "RelVendaCliente.frx":2156
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1545
      Width           =   1185
   End
   Begin MSAdodcLib.Adodc produtos 
      Height          =   390
      Left            =   4440
      Top             =   4455
      Visible         =   0   'False
      Width           =   1620
      _ExtentX        =   2858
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
      Left            =   5265
      Top             =   3780
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "VendasPorCliente.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox codproduto 
      Height          =   330
      Left            =   4770
      TabIndex        =   2
      Text            =   "Text2"
      Top             =   3720
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   2730
      TabIndex        =   6
      Top             =   555
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc cadclientes 
      Height          =   390
      Left            =   6000
      Top             =   2160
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
      RecordSource    =   "select * from clientes order by nome"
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
   Begin MSAdodcLib.Adodc paramentros 
      Height          =   390
      Left            =   4080
      Top             =   1800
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
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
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
      Left            =   105
      TabIndex        =   8
      Top             =   150
      Width           =   1170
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
      Left            =   2280
      TabIndex        =   4
      Top             =   570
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
      Left            =   555
      TabIndex        =   3
      Top             =   600
      Width           =   1170
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00C0FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00C0FFFF&
      Height          =   990
      Left            =   -30
      Top             =   1440
      Width           =   8175
   End
End
Attribute VB_Name = "RelVendaCliente"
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

Private Sub Check1_Click()
If Check1.Value = 1 Then
   cliente.Visible = False
   Label3 = "TODOS"
Else
   cliente.Visible = True
   Label3 = "Cliente"
End If
End Sub

Private Sub cliente_KeyPress(KeyAscii As Integer)


If KeyAscii = 13 Then
   datai.SetFocus
End If

End Sub

Private Sub Command1_Click()
On Error GoTo dfkjgfkj
   
   If Check1.Value <> 1 Then
      If Len(Trim(cliente)) = 0 Then
         Exit Sub
      End If
       
      With cadclientes.Recordset
           .MoveFirst
           .Find ("nome='" & cliente & "'")
      End With
      If cadclientes.Recordset.EOF Then
         Exit Sub
      End If
      nCodigoCliente = cadclientes.Recordset!Codigo
   End If
   paramentros.Refresh
  With paramentros.Recordset
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
                    .Delete
                    .MoveNext
          Wend
       End If
        .AddNew
        !Codigo = Form1.lojaAtual.Recordset!Codigo
        !datai = datai
        !dataf = dataf
        
        .Update
        
  End With
 
    ret = visao.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
    
        
    
    
    If Check1.Value <> 1 Then
       visao.SelectionFormula = "{dadosorc.data}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {dadosorc.data}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {dadosorc.loja}=" & Form1.lojaAtual.Recordset!Codigo & "and {clientes.codigo}=" & nCodigoCliente
    Else
       visao.SelectionFormula = "{dadosorc.data}>=#" & Month(datai) & "/" & Day(datai) & "/" & Year(datai) & "# and {dadosorc.data}<=#" & Month(dataf) & "/" & Day(dataf) & "/" & Year(dataf) & "# and {dadosorc.loja}=" & Form1.lojaAtual.Recordset!Codigo
    End If
    visao.RetrieveDataFiles
    

    visao.WindowShowPrintSetupBtn = True
    visao.WindowState = crptMaximized
    
    
    visao.Action = 1
    Exit Sub
dfkjgfkj:
    MsgBox Err.Description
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
   Command1.SetFocus
End If
End Sub

Private Sub dataf_LostFocus()
If Not IsDate(dataf) Then
    MsgBox "Digite um data valida"
    dataf.SetFocus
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
    datai.SetFocus
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso("RelCurvaABC")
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
cliente.SetFocus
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
           Else
                 
                   
                 
                
                
                
           End If
End Sub

Private Sub Option1_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
    datai.SetFocus
End If
End Sub

Private Sub Option2_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
Command1.SetFocus
End If
End Sub
