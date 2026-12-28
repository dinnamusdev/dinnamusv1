VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form off_frmAbrirCaixa 
   BackColor       =   &H00DBEDF2&
   Caption         =   "Abrir Caixa"
   ClientHeight    =   6750
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6735
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   6750
   ScaleWidth      =   6735
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Abrir | F3 |"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   775
      Left            =   240
      Picture         =   "off_frmAbrirCaixa.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   5870
      Width           =   1095
   End
   Begin VB.CommandButton btFechar 
      BackColor       =   &H00DDECEE&
      Caption         =   "&Fechar | F4 |"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   775
      Left            =   1575
      Picture         =   "off_frmAbrirCaixa.frx":0D91
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   5870
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Sair | Esc |"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   775
      Left            =   5400
      Picture         =   "off_frmAbrirCaixa.frx":1BEF
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5870
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Operador"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   4575
      Begin VB.TextBox caixa 
         BackColor       =   &H00FFFFFF&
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
         Height          =   320
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   8
         Top             =   240
         Width           =   4335
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Dia"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4695
      TabIndex        =   5
      Top             =   0
      Width           =   2040
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   315
         Left            =   120
         TabIndex        =   6
         Top             =   240
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "DD/MM/YYYY"
         PromptChar      =   "_"
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DBEDF2&
      Height          =   615
      Left            =   0
      TabIndex        =   1
      Top             =   620
      Width           =   6735
      Begin MSDataListLib.DataCombo ObCaixaAtual 
         Bindings        =   "off_frmAbrirCaixa.frx":27F1
         Height          =   315
         Left            =   1335
         TabIndex        =   2
         Top             =   200
         Width           =   2670
         _ExtentX        =   4710
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lbStatus 
         Alignment       =   2  'Center
         BackColor       =   &H00DFFFFE&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "<<< Caixa Aberto >>>"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   315
         Left            =   4080
         TabIndex        =   4
         Top             =   200
         Visible         =   0   'False
         Width           =   2535
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         BackStyle       =   0  'Transparent
         Caption         =   "Caixa | F2 |"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   270
         Left            =   120
         TabIndex        =   3
         Top             =   200
         Width           =   1140
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "off_frmAbrirCaixa.frx":280D
      Height          =   4365
      Left            =   0
      TabIndex        =   0
      Top             =   1340
      Width           =   6720
      _ExtentX        =   11853
      _ExtentY        =   7699
      _Version        =   393216
      BackColor       =   12648447
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "SALDO ATUAL PARA ABERTURA DO CAIXA << F5 >>"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Tipo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   4545,071
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   1454,74
         EndProperty
      EndProperty
   End
   Begin VB.Label Label5 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   945
      Left            =   0
      TabIndex        =   12
      Top             =   5780
      Width           =   6720
   End
End
Attribute VB_Name = "off_frmAbrirCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private CodObjetoCaixa As Integer
Private vNomeUsuarioCheckout As String
Private PularAtivacao As Boolean
Public LiberaAberturaCaixa As Boolean
Public nCodigoLoja As Integer
Dim rstObjetoscaixas As New ADODB.Recordset
Dim rstdatPrimaryrs As New ADODB.Recordset
Dim rstAbrir As New ADODB.Recordset
Dim rstPlano As New ADODB.Recordset

Private Sub Form_Activate()
On Error GoTo sdskdjsk
    If PularAtivacao <> True Then
        
        Set DataGrid1.DataSource = rstAbrir
        
        'Form1.Caption = Me.Caption
        'Form1.Refresh
        caixa = vNomeUsuario
        
        MaskEdBox1 = Date
        
        Set rstObjetoscaixas = Checkout_Off_GerarResultSet("select * from caixas where loja=" & nCodigoLoja)
                
        Set ObCaixaAtual.RowSource = rstObjetoscaixas
        
        
        With rstObjetoscaixas
            If .RecordCount > 0 Then
                .MoveFirst
                Dim cStatusCaixa As String
                While Not .EOF
                    
                    Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("SELECT * FROM caixas WHERE ControleCx='" & !controlecx & "' and OperadorCX=" & IIf(vTipoUsuario = "Liberado" Or vTipoUsuario = "Caixa_Liberado" Or vTipoUsuario = "Gerente", CodUsuario, CodOperadorCaixa))
                    
                    If rstdatPrimaryrs.RecordCount = 1 Then
                       If cStatusCaixa = rstdatPrimaryrs.Fields("Status").Value = "A" Then
                            cStatusCaixa = rstdatPrimaryrs.Fields("Status").Value
                            CalculaSaldoCaixa CInt(CodOperadorCaixa), !codigo, !controlecx
                            ObCaixaAtual.Text = Trim(rstObjetoscaixas!nome)
                            CodObjetoCaixa = rstObjetoscaixas!codigo
                            If cStatusCaixa = "A" Then
                                 If vTipoUsuario = "Liberado" Or vTipoUsuario = "Caixa_Liberado" Or vTipoUsuario = "Gerente" Then
                                     ObCaixaAtual.Enabled = True
                                 Else
                                     ObCaixaAtual.Enabled = False
                                 End If
                            Else
                                ObCaixaAtual.Enabled = True
                            End If
                       End If
                       DataGrid1.Refresh
                       .MoveLast
                       .MoveNext
                    ElseIf rstdatPrimaryrs.RecordCount > 1 Then
                        MsgBox "O operador de caixa " & CodOperadorCaixa & " possui mais de um caixa aberto. por favor informe o gerente."
                        Unload Me
                    Else
                        .MoveNext
                    End If
                Wend
                btFechar.SetFocus
             End If
        End With

        Set rstObjetoscaixas = Checkout_Off_GerarResultSet("select * from caixas where loja=" & nCodigoLoja)
        
        With rstObjetoscaixas
             If .RecordCount = 0 Then
                 MsgBox "Não Existe nenhum Caixa Cadastrado para executar esta Operação de Abertura." & vbCrLf & "Favor ir em Cadastro/Caixa para efetuar o cadastro. Agradecido", vbInformation
                 Unload Me
                 Exit Sub
             ElseIf .RecordCount > 0 And ObCaixaAtual.Enabled = True Then
                 .MoveFirst
                 ObCaixaAtual = !nome
                 CodObjetoCaixa = !codigo
                 ObCaixaAtual.SelLength = Len(ObCaixaAtual)
                 ObCaixaAtual.SetFocus
             End If
        End With
    End If
Exit Sub
sdskdjsk:
MsgBox Err.Description

End Sub


Private Sub IniciaNovoCaixa()
On Error GoTo sksjdk
    
    Set rstPlano = Checkout_Off_GerarResultSet("select * from planodecontas where conta like '1%' and origem = 'A' AND LOJA=" & nCodigoLoja)

    With rstPlano
         
         If rstPlano.RecordCount > 0 Then
         
            Checkout_Off_GerarResultSet "delete from abrircaixa where codcaixa=" & CodOperadorCaixa & " and objetocaixa=" & CodObjetoCaixa
            
            rstPlano.MoveFirst
            While Not rstPlano.EOF
                     '  abrir.Recordset.AddNew
                     '  abrir.Recordset!Data = Date
                     '  abrir.Recordset!Hora = Time
                     '  abrir.Recordset!conta = plano.Recordset!conta
                     '  abrir.Recordset!descricao = plano.Recordset!descricao
                     '  abrir.Recordset!valor = 0
                     '  abrir.Recordset!confirmado = "N"
                     '  abrir.Recordset!LOJA = Form1.lojaAtual.Recordset!codigo
                     '  abrir.Recordset!CODCAIXA = CodOperadorCaixa
                     '  abrir.Recordset!ObjetoCaixa = CodObjetoCaixa
                    '
                      Checkout_Off_ExecutarSQL "insert into abrircaixa(data,hora,conta,descricao,valor,confirmado,loja,codcaixa,objetocaixa) values " & _
                      "('" & Format(Date, "mm/dd/yy") & "','" & Time & "','" & rstPlano!conta & "','" & rstPlano!descricao & _
                      "',0,'N'," & nCodigoLoja & "," & CodOperadorCaixa & "," & CodObjetoCaixa & ")"
                      
                      rstPlano.MoveNext
            Wend
            
            ObCaixaAtual.Enabled = False
            DataGrid1.Columns(1).Locked = False
            
            Set DataGrid1.DataSource = Checkout_Off_GerarResultSet("select * from abrircaixa where codcaixa=" & CodOperadorCaixa & " and objetocaixa=" & CodObjetoCaixa)
            rstPlano.MoveFirst
            'DataGrid1.SetFocus
         End If
    End With

Exit Sub
sksjdk:
MsgBox Err.Description
Resume Next
End Sub

Function RetornaControleCX(Operador_Caixa As Integer, Obj_Caixa As Integer) As String

On Error GoTo skdjskdjs
    
    Dim vCodigo As String
    vCodigo = CStr(nCodigoLoja) & CStr(Operador_Caixa) & CStr(Obj_Caixa) & CStr(Day(Date)) & CStr(Month(Date)) & Right(CStr(Year(Date)), 2) & CStr(Hour(Time)) & CStr(Minute(Time)) & CStr(Second(Time))
    RetornaControleCX = vCodigo
    
Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next
End Function

Private Sub CalculaSaldoCaixa(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_Controle_Caixa As String)
On Error GoTo sksjdk

           Checkout_Off_ExecutarSQL ("delete from saldocaixa where ControleCx='" & Cod_Controle_Caixa & "'")
           
           
           Set rstPlano = Checkout_Off_GerarResultSet("select * from planodecontas where conta like '1%' and origem = 'A' and loja=" & nCodigoLoja)
           
           With rstPlano
                If .RecordCount > 0 Then
                   .MoveFirst
                   nTotalGeral = 0
                   While Not .EOF
                                                          
                             Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("select sum(valor) as TotalAbertura from caixa where conta='" & rstPlano!conta & "' and tipo='Entrada' and inicio='S' and ControleCx='" & Cod_Controle_Caixa & "'")
                             
                             nTotalAbertura = IIf(IsNull(rstdatPrimaryrs!totalabertura), 0, rstdatPrimaryrs!totalabertura)
                             
                             nTotalSangria = 0
                             nTotalReforco = 0
                             
                             Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("select sum(valor) as TotalRecebimento from Pagtoorc where forma='" & rstPlano!conta & "' and ControleCx='" & Cod_Controle_Caixa & "'")
                             
                             nTotalRecebimento = IIf(IsNull(rstdatPrimaryrs!TotalRecebimento), 0, rstdatPrimaryrs!TotalRecebimento)
                             
                             Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("select sum(valor) as TotalRecebimento from PagtoServico where forma='" & rstPlano!conta & "' and ControleCx='" & Cod_Controle_Caixa & "'")
                             
                             nTotalRecebimentoOS = IIf(IsNull(rstdatPrimaryrs!TotalRecebimento), 0, rstdatPrimaryrs!TotalRecebimento)
                            
                             If rstPlano!conta = "1.1" Then
                             
                                Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("select sum(valor) as Totalsangria from caixa WHERE conta NOT LIKE '1%' AND tipo = 'Saída' AND INICIO = 'P' and ControleCx='" & Cod_Controle_Caixa & "'")
                                
                                nTotalSangria = IIf(IsNull(rstdatPrimaryrs!Totalsangria), 0, rstdatPrimaryrs!Totalsangria)
                                
                                Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("select sum(valor) as Totalreforco from caixa WHERE conta NOT LIKE '1%' AND tipo = 'Entrada' AND INICIO = 'P' and ControleCx='" & Cod_Controle_Caixa & "'")
                                
                                nTotalReforco = IIf(IsNull(rstdatPrimaryrs!Totalreforco), 0, rstdatPrimaryrs!Totalreforco)
                                
                             Else
                             
                                nTotalSangria = 0
                                nTotalReforco = 0
                                
                             End If
                             
                             Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("select sum(valor) as TotalRecebimento from PAGTOORC where FORMA='" & rstPlano!conta & "' and ControleCx='" & Cod_Controle_Caixa & "'")
                             
                             nTotalRecebimento = IIf(IsNull(rstdatPrimaryrs!TotalRecebimento), 0, rstdatPrimaryrs!TotalRecebimento)
                             
                             Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("select sum(valor) as TotalSaidaCx from caixa where conta='" & rstPlano!conta & "' and tipo='Saída' and inicio='P' and ControleCx='" & Cod_Controle_Caixa & "'")
                             
                             nTotalSaidaCX = IIf(IsNull(rstdatPrimaryrs!TotalSaidaCx), 0, rstdatPrimaryrs!TotalSaidaCx)
                             
                             nTotalSCCCX = 0
                             nTotalECCCX = 0
                             
                             
                             nSaldoConta = (nTotalRecebimento + nTotalRecebimentoOS - nTotalSaidaCX) + (nTotalECCCX - nTotalSCCCX)
                              
                             nTotalGeral = nTotalGeral + nTotalRecebimento
                             
                             Checkout_Off_ExecutarSQL "insert into saldocaixa(data,conta,codcaixa,objetocaixa,descricao,controlecx,abertura,sangria,reforco,pagamento,recebimento,fechamento,loja) values " & _
                                                        "('" & Format(MaskEdBox1, "mm/dd/yy") & "','" & rstPlano!conta & _
                                                        "'," & Operador_Caixa & "," & Obj_Caixa & ",'" & rstPlano!descricao & _
                                                        "','" & Cod_Controle_Caixa & "'," & Replace(nTotalAbertura, ",", ".") & _
                                                        "," & Replace(nTotalSangria, ",", ".") & "," & Replace(nTotalReforco, ",", ".") & _
                                                        "," & Replace(nTotalSaidaCX + nTotalSCCCX, ",", ".") & "," & _
                                                        Replace(nTotalRecebimento + nTotalRecebimentoOS - nTotalECCCX, ",", ".") & "," & Replace((nTotalAbertura + nTotalReforco + nSaldoConta) - nTotalSangria, ",", ".") & _
                                                        "," & nCodigoLoja & ")"

                             rstPlano.MoveNext
                   Wend
                   
                   Set rstAbrir = Checkout_Off_GerarResultSet("select * from saldocaixa where ControleCx='" & Cod_Controle_Caixa & "'")
                   
                   rstAbrir.MoveFirst
                   
                   Set DataGrid1.DataSource = rstAbrir
                   
                   Command1.SetFocus
                End If
           End With
Exit Sub
sksjdk:
MsgBox Err.Description
Resume Next
End Sub

Function AbreCaixaNovo(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_ControleCX As String) As Boolean
On Error GoTo skdjskdjs
    AbreCaixaNovo = False
    'datPrimaryrs.RecordSource = "select * from caixa where codigo is null"
    'datPrimaryrs.Refresh
    With rstAbrir
        If .RecordCount > 0 Then
            .MoveFirst
           While Not .EOF
                     If !confirmado = "N" Then
                         'datPrimaryrs.Recordset.AddNew
                         Checkout_Off_ExecutarSQL "insert into caixa(conta,descricao,tipo,data,valor,loja,inicio,objetocaixa,codcaixa,controlecx) values " & _
                         "('" & !conta & "','" & !descricao & "(Abertura)" & "','Entrada','" & Format(Date, "mm/dd/yy") & _
                         "'," & Replace(!valor, ",", ".") & "," & nCodigoLoja & ",'S'," & Obj_Caixa & "," & CodOperadorCaixa & ",'" & Cod_ControleCX & "')"
                         
                     Else
                         Checkout_Off_ExecutarSQL "update caixa set valor=" & Replace(!valor, ",", ".") & ",inicio='S',objetocaixa=" & Obj_Caixa & ",controlecx='" & Cod_ControleCX & "' where conta='" & !conta & "' and inicio='S' and data='" & Format(Date, "mm/dd/yy") & "' and loja=" & nCodigoLoja & " and tipo='Entrada' and codcaixa=" & CodOperadorCaixa
                         
                     End If
                     'datPrimaryrs.Recordset!conta = !conta
                     'datPrimaryrs.Recordset!descricao = !descricao & "(Abertura)"
                     'datPrimaryrs.Recordset!tipo = "Entrada"
                     'datPrimaryrs.Recordset!Data = Date
                     'datPrimaryrs.Recordset!valor = !valor
                     'datPrimaryrs.Recordset!LOJA = Form1.lojaAtual.Recordset!codigo
                     'datPrimaryrs.Recordset!valor = !valor
                     'datPrimaryrs.Recordset!inicio = "S"
                     'datPrimaryrs.Recordset!ObjetoCaixa = Obj_Caixa
                     cCodCaixa = Obj_Caixa 'Torna disponivel para todo o programa
                     'datPrimaryrs.Recordset!CODCAIXA = Operador_Caixa
                     'datPrimaryrs.Recordset!controlecx = Cod_ControleCX
                     'datPrimaryrs.Recordset.Update
                     
                     Checkout_Off_ExecutarSQL "update abrircaixa set confirmado='S',controlecx='" & Cod_ControleCX & "',tipooperacao='A',objetocaixa=" & Obj_Caixa & " where codigo=" & !codigo
                     
                     'abrir.Recordset!confirmado = "S"
                     'abrir.Recordset!controlecx = Cod_ControleCX
                     'abrir.Recordset!TipoOperacao = "A"
                     'abrir.Recordset!ObjetoCaixa = Obj_Caixa
                     'abrir.Recordset.Update
                     
                     
                     '.Update
                     .MoveNext
           Wend
           .MoveFirst
        End If
        Checkout_Off_ExecutarSQL "update caixas set controlecx='" & Cod_ControleCX & "',status='A',operadorcx='" & Operador_Caixa & "' where nome='" & ObCaixaAtual & "'"
        
        
        If vECF = "NCR" Then
            If MsgBox("Você deseja Iniciar o Dia da impressora ECF", vbInformation + vbYesNo, "DinnamuS") = vbYes Then
                nRet2 = NCR_AbrePortaSerial()
                nRet3 = NCR_AbreDia()
            End If
        Else
            Checkout_LeituraX
        End If
    
    End With

    AbreCaixaNovo = True
    
Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next

ErroIF:
MsgBox "Erro ao abrir o dia na impressora fiscal. " & Err.Description
Resume Next
End Function

Function ReabreCaixa(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_ControleCX As String) As Boolean
On Error GoTo skdjskdjs
Dim vUltimaData As Date

    ReabreCaixa = False
    
    With rstAbrir
        If .RecordCount > 0 Then
           .MoveFirst
           vUltimaData = !Data
           While Not .EOF
                     'datPrimaryrs.RecordSource = "select * from caixa where codigo is null"
                     'datPrimaryrs.Refresh
                     'datPrimaryrs.Recordset.AddNew
                     'datPrimaryrs.Recordset!conta = !conta
                     'datPrimaryrs.Recordset!descricao = !descricao & "(Abertura)"
                     'datPrimaryrs.Recordset!tipo = "Entrada"
                     'datPrimaryrs.Recordset!Data = Date
                     'datPrimaryrs.Recordset!valor = !valor
                     'datPrimaryrs.Recordset!LOJA = Form1.lojaAtual.Recordset!codigo
                     'datPrimaryrs.Recordset!valor = !valor
                     'datPrimaryrs.Recordset!inicio = "S"
                     'datPrimaryrs.Recordset!ObjetoCaixa = Obj_Caixa
                     'datPrimaryrs.Recordset!CODCAIXA = Operador_Caixa
                     'datPrimaryrs.Recordset!controlecx = Cod_ControleCX
                     'datPrimaryrs.Recordset.Update
                     Checkout_Off_ExecutarSQL "insert into caixa(conta,descricao,tipo,data,valor,loja,valor,inicio,objetocaixa,codcaixa,controlecx) values" & _
                     "('" & !conta & "','" & !descricao & "(Abertura)" & "','Entrada','" & Format(Date, "mm/dd/yy") & _
                     "'," & Replace(!valor, ",", ".") & "," & nCodigoLoja & ",'S'," & Obj_Caixa & "," & Operador_Caixa & ",'" & Cod_ControleCX & "')"
                     
                     'datPrimaryrs.RecordSource = "select * from abrircaixa where codigo is null"
                     'datPrimaryrs.Refresh
                     'datPrimaryrs.Recordset.AddNew
                     'datPrimaryrs.Recordset!Data = Date
                     'datPrimaryrs.Recordset!Hora = Time
                     'datPrimaryrs.Recordset!conta = !conta
                     'datPrimaryrs.Recordset!descricao = !descricao
                     'datPrimaryrs.Recordset!valor = !valor
                     'datPrimaryrs.Recordset!TipoOperacao = "A"
                     'datPrimaryrs.Recordset!confirmado = "S"
                     'datPrimaryrs.Recordset!LOJA = Form1.lojaAtual.Recordset!codigo
                     'datPrimaryrs.Recordset!CODCAIXA = Operador_Caixa
                     'datPrimaryrs.Recordset!ObjetoCaixa = Obj_Caixa
                     'datPrimaryrs.Recordset!controlecx = Cod_ControleCX
                     'datPrimaryrs.Recordset.Update
                     
                     Checkout_Off_ExecutarSQL "insert into abrircaixa(data,hora,conta,descricao,valor,TipoOperacao,confirmado,loja,codcaixa,objetocaixa,controlecx) values " & _
                     "('" & Format(Date, "mm/dd/yy") & "','& time &','" & !conta & "','" & !descricao & "'," & _
                     Replace(!valor, ",", ".") & ",'A','S'," & nCodigoLoja & "," & Operador_Caixa & "," & Obj_Caixa & ",'" & Cod_ControleCX & "') "
                     .MoveNext
           Wend
           .MoveFirst
        End If
        cCodCaixa = Obj_Caixa 'Torna disponivel para todo o programa
        'Objetoscaixas.Recordset!controlecx = Cod_ControleCX
        'Objetoscaixas.Recordset!status = "A"
        'Objetoscaixas.Recordset!OperadorCx = Operador_Caixa
        'Objetoscaixas.Recordset.Update
        Checkout_Off_ExecutarSQL "update caixas set controlecx='" & Cod_ControleCX & "',status='A',operadorcx='" & Operador_Caixa & "' where nome='" & ObCaixaAtual & "'"
        ReabreCaixa = True
        
        checkout_Carrega_Informacoes_ECF Operador_Caixa, nCodigoLoja
        
        If vECF = "NCR" Then
            If NCR_StatusOperacional("1") Like "*DIA_FECHADO*" Then
                nRet2 = NCR_AbrePortaSerial()
                nRet3 = NCR_AbreDia()
            Else
                Checkout_LeituraX
            End If
        Else
            Checkout_LeituraX
        End If
    
    End With

Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next
ErroIF:
MsgBox "Erro ao abrir o dia na impressora fiscal. " & Err.Description
Resume Next
End Function

Function FechaCaixa(Operador_Caixa As Integer, Obj_Caixa As Integer, Cod_ControleCX As String) As Boolean
On Error GoTo skdjskdjs
    Dim vValorCaixa As Currency

    FechaCaixa = False
    
    If Operador_Caixa <> rstAbrir!CODCAIXA Then
        MsgBox "Apenas o operador que iniciou o caixa " & ObCaixaAtual & " pode encerrar esse caixa.", vbInformation, "DinnamuS - Caixa"
        Exit Function
    End If
    
    'datPrimaryrs.RecordSource = "SELECT * FROM abrircaixa WHERE codigo IS NULL"
    'datPrimaryrs.Refresh
     
    With rstAbrir
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                    vValorCaixa = !valor
                    If Trim(!conta) <> "1.1" And Val(!valor) > 0 Then
                        If MsgBox("Você deseja manter os valores da conta <<" & !descricao & ">> para a PRÓXIMA ABERTURA deste caixa?", vbYesNo, "DinnamuS - caixa") = vbNo Then
                            vValorCaixa = 0
                        End If
                    End If
                    'datPrimaryrs.Recordset.AddNew
                    'datPrimaryrs.Recordset!Data = Date
                    'datPrimaryrs.Recordset!Hora = Time
                    'datPrimaryrs.Recordset!conta = !conta
                    'datPrimaryrs.Recordset!descricao = !descricao
                    'datPrimaryrs.Recordset!valor = vValorCaixa
                    'datPrimaryrs.Recordset!confirmado = "S"
                    'datPrimaryrs.Recordset!TipoOperacao = "F"
                    'datPrimaryrs.Recordset!LOJA = !LOJA
                    'datPrimaryrs.Recordset!CODCAIXA = Operador_Caixa
                    'datPrimaryrs.Recordset!ObjetoCaixa = Obj_Caixa
                    'datPrimaryrs.Recordset!controlecx = Cod_ControleCX
                    'datPrimaryrs.Recordset.Update
                    
                    Checkout_Off_ExecutarSQL "insert into abrircaixa(data,hora,conta,descricao,valor,confirmado,tipooperacao,loja,codcaixa,objetocaixa,controlecx) values " & _
                    "('" & Format(Date, "mm/dd/yy") & "','" & Time & "','" & !conta & "','" & !descricao & "'," & _
                    Replace(valor, ",", ".") & ",'S','F'," & !LOJA & "," & Operador_Caixa & "," & Obj_Caixa & ",'" & Cod_ControleCX & "')"
                    
                   .MoveNext
           Wend
           .MoveFirst
        End If
        cCodCaixa = 0
        'Objetoscaixas.Recordset!controlecx = Cod_ControleCX
        'Objetoscaixas.Recordset!status = "F"
        'Objetoscaixas.Recordset!OperadorCx = Operador_Caixa
        'Objetoscaixas.Recordset.Update
        Checkout_Off_ExecutarSQL "update caixas set controlecx='" & Cod_ControleCX & "',status='F',operadorcx='" & Operador_Caixa & "' where nome='" & ObCaixaAtual & "'"
   
        FechaCaixa = True
        
        checkout_Carrega_Informacoes_ECF Operador_Caixa, nCodigoLoja
        
   End With
Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next
End Function

Private Sub btFechar_Click()
On Error GoTo sksjdk

    PularAtivacao = False
    
    If CodObjetoCaixa = 0 Then
       MsgBox "Não foi informado um caixa valido!!!!", vbInformation, "Abertura do Caixa"
       Exit Sub
    End If
    
    With rstObjetoscaixas
         .MoveFirst
         .Find ("nome='" & ObCaixaAtual & "'")
         If Not .EOF Then
            If !status = "F" Then
               MsgBox "O caixa " & ObCaixaAtual & " já esta FECHADO!!!!", vbInformation, "Caixa DinnamuS"
               Exit Sub
            ElseIf !status = "A" Then
                If CodOperadorCaixa <> !operadorcx Then
                    MsgBox "Apenas o operador que iniciou o caixa " & ObCaixaAtual & " pode encerrar esse caixa.", vbInformation, "DinnamuS - Caixa"
                    Exit Sub
                End If
            End If
         End If
    End With

    If MsgBox("Confirma o fechamento do caixa " & ObCaixaAtual & ", no dia " & Format(MaskEdBox1, "dd/mm/yyyy") & " com os dados Informados ? ", vbYesNo) = vbYes Then
        nRet = VerificaAcesso("FechamentoCaixa", , , "Autorização para Fechamento do Caixa")
        If nRet = 0 Then
            MsgBox "Usuário não possui permissão para fechar o caixa", vbInformation
            Exit Sub
        End If
        ReprocessarValoresCaixa
        'datPrimaryrs.Refresh
        nRet = Auditar("FECHAR CAIXA " & ObCaixaAtual, "CAIXA DIA " & Format(MaskEdBox1, "dd/mm/yyyy") & " ÀS " & Time)
        
        Dim vControleCX As String
        vControleCX = rstObjetoscaixas!controlecx
        
        If rstObjetoscaixas!status = "A" Then
            If FechaCaixa(CInt(CodOperadorCaixa), CodObjetoCaixa, vControleCX) = True Then
                MsgBox "Caixa " & ObCaixaAtual.Text & " FECHADO COM SUCESSO no do Dia " & Format(MaskEdBox1, "dd/mm/yyyy") & ".", vbInformation
                Unload Me
            Else
                MsgBox "Erro ao fhechar o caixa " & ObCaixaAtual, vbInformation, "Caixa DinnamuS"
                ObCaixaAtual.SetFocus
            End If
        End If
    End If

Exit Sub
sksjdk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Command1_Click()
On Error GoTo sksjdk

If CodObjetoCaixa = 0 Then
   MsgBox "Não foi informado um caixa valido!!!!", vbInformation, "Abertura do Caixa"
   Exit Sub
End If

Set rstObjetoscaixas = Checkout_Off_GerarResultSet("select * from caixas where nome='" & ObCaixaAtual & "'")
With rstObjetoscaixas
     If .RecordCount > 0 Then
        If !status = "A" Then
           MsgBox "O caixa " & ObCaixaAtual & " já esta ABERTO!!!!", vbInformation, "Caixa DinnamuS"
           Exit Sub
        End If
     End If
End With

If rstAbrir.RecordCount <= 0 Then
    ObCaixaAtual_KeyPress (13)
End If

If MsgBox("Confirma a abertura do Caixa do dia " & Format(MaskEdBox1, "dd/mm/yyyy") & " com os dados Informados ? ", vbYesNo + vbQuestion) = vbYes Then
    
    nRet = Checkout_Auditar("ABRIR CAIXA " & ObCaixaAtual, "CAIXA DIA" & Format(MaskEdBox1, "dd/mm/yyyy") & " ÀS " & Time)
    
    Dim vControleCX As String
    vControleCX = RetornaControleCX(CInt(CodOperadorCaixa), CodObjetoCaixa)
    If vTipoUsuario = "Liberado" Or vTipoUsuario = "Caixa_Liberado" Or vTipoUsuario = "Gerente" Then
        CodOperadorCaixa = CodUsuario
    End If
    If ObCaixaAtual.Enabled = True And rstObjetoscaixas!status = "F" Then
        If ReabreCaixa(CInt(CodOperadorCaixa), CodObjetoCaixa, vControleCX) = True Then
            MsgBox "Caixa " & ObCaixaAtual.Text & " ABERTO COM SUCESSO no Dia " & Format(MaskEdBox1, "dd/mm/yyyy") & ". Bom trabalho", vbInformation
            cCodCaixa = rstObjetoscaixas!codigo
            Unload Me
        Else
            
        End If
    ElseIf ObCaixaAtual.Enabled = False Then
        If AbreCaixaNovo(CInt(CodOperadorCaixa), CodObjetoCaixa, vControleCX) = True Then
            MsgBox "Caixa << " & ObCaixaAtual.Text & " >> ABERTO COM SUCESSO no  Dia " & Format(MaskEdBox1, "dd/mm/yyyy") & ". Bom trabalho.", vbInformation
            cCodCaixa = rstObjetoscaixas!codigo
            Unload Me
        Else
            MsgBox "Não foi possível abrir o caixa", vbExclamation
        End If
    End If
End If

Exit Sub
sksjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo Erro
    Dim vMensagem As String
    If ObCaixaAtual.Enabled = False Then
    
        If rstObjetoscaixas!status = "A" Then
            vMensagem = "Foi iniciado o processo de fechamento do caixa " & ObCaixaAtual.Text & ". Você deseja cancelalo?"
        ElseIf rstObjetoscaixas!status = "F" Then
            vMensagem = "Foi iniciado o processo de abertura do caixa " & ObCaixaAtual.Text & ". Você deseja cancelalo?"
        End If
        If MsgBox(vMensagem, vbYesNo, "DinnamuS - Caixa") = vbYes Then
            'rstAbrir.MoveFirst
        Else
            Exit Sub
        End If
    End If
    Unload Me
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub




Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo dkjfdjk
            If KeyAscii = 13 Then
                Set rstAbrir = DataGrid1.DataSource
                If rstAbrir.RecordCount = rstAbrir.AbsolutePosition Then
                   KeyAscii = 0
                   Command1.SetFocus
                Else
                   SendKeys "{down}"
                End If
                
            End If
Exit Sub
dkjfdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
           If ObCaixaAtual.Enabled = True Then
           ObCaixaAtual.SetFocus
           End If
    ElseIf KeyCode = vbKeyF3 Then
           Command1_Click
    ElseIf KeyCode = vbKeyF4 Then
           btFechar_Click
    ElseIf KeyCode = vbKeyEscape Then
           Command2_Click
    End If
End Sub

Private Sub Form_Load()
If App.PrevInstance = False Then
    DataGrid1.Enabled = False
Else
    MsgBox "Este módulo já esta em uso.", vbExclamation, "DinnamuS - Caixa"
    End
End If

nRet = Checkout_VerificaAcesso("abrircaixa", , , , nCodigoLoja)

If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
KeyCode = 0
End Sub

Private Sub ObCaixaAtual_Change()
On Error GoTo Erro
With rstObjetoscaixas
     nCodigoCaixaAtual = !codigo
     .MoveFirst
     .Find ("nome='" & ObCaixaAtual & "'")
     If Not .EOF Then
        If IsNull(!status) = True Or !status = "F" Or Len(Trim(!status)) <= 0 Then
            lbStatus.Visible = True
            DataGrid1.Enabled = True
            Set rstAbrir = Checkout_Off_GerarResultSet("Select * from abrircaixa where codigo is null")
            
            lbStatus.ForeColor = &H0&
            lbStatus.Caption = "<<< Caixa Fechado >>>"
        ElseIf !status = "A" Then
            Set rstAbrir = Checkout_Off_GerarResultSet("Select codigo, descricao, data, abertura, sangria, reforco, recebimento, pagamento, fechamento as valor , loja, CONTA, codcaixa, ObjetoCaixa, ControleCx from saldocaixa where loja=" & nCodigoLoja & " and ControleCx='" & !controlecx & "' order by codigo")
            
            'InputBox "", "", abrir.RecordSource
            lbStatus.Visible = True
            DataGrid1.Enabled = False
            lbStatus.ForeColor = &HC0&
            lbStatus.Caption = "<<< Caixa Aberto >>>"
        End If
     Else
        lbStatus.Caption = " "
     End If
     .MoveFirst
     .Find ("Codigo=" & nCodigoCaixaAtual)
End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub ObCaixaAtual_KeyPress(KeyAscii As Integer)
On Error GoTo askdjaskdjak
    If KeyAscii = 13 Then
            Dim CodControleCX As String
            Set rstObjetoscaixas = Checkout_Off_GerarResultSet("select * from caixas where nome='" & ObCaixaAtual & "'")
            With rstObjetoscaixas
                 If .RecordCount > 0 Then
                    If !status = "A" Then
                        MsgBox "O caixa " & ObCaixaAtual & " já esta aberto!!!!", vbInformation, "Caixa DinnamuS"
                        ObCaixaAtual.SetFocus
                        Exit Sub
                    Else
                        If IsNull(!controlecx) = False Then
                            CodControleCX = !controlecx
                            Set rstAbrir = Checkout_Off_GerarResultSet("Select * from abrircaixa where TipoOperacao='F' AND ControleCx='" & CodControleCX & "'")
                            
                            If rstAbrir.RecordCount > 0 Then
                                rstAbrir.MoveFirst
                                Set DataGrid1.DataSource = rstAbrir
                                DataGrid1.Refresh
                                Command1.SetFocus
                            Else
                                IniciaNovoCaixa
                            End If
                            Exit Sub
                        Else
                            IniciaNovoCaixa
                        End If
                    End If
                 End If
            End With
    End If
Exit Sub
askdjaskdjak:
MsgBox Err.Description
Resume Next
End Sub

Private Sub ObCaixaAtual_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
           ObCaixaAtual.SetFocus
    ElseIf KeyCode = vbKeyF3 Then
           Command1_Click
    ElseIf KeyCode = vbKeyF4 Then
           btFechar_Click
    ElseIf KeyCode = vbKeyEscape Then
           Command2_Click
    End If
End Sub

Private Sub ObCaixaAtual_LostFocus()
On Error GoTo askdjaskdjak
With rstObjetoscaixas
     .MoveFirst
     .Find ("nome='" & ObCaixaAtual & "'")
     If Not .EOF Then
        CodObjetoCaixa = !codigo
     Else
        lbStatus.Caption = " "
        ObCaixaAtual = ""
        CodObjetoCaixa = 0
        Exit Sub
     End If
End With
Exit Sub
askdjaskdjak:
MsgBox Err.Description
Resume Next
End Sub

Function RetornaNomeCaixa(nObCaixaSelecionado)
On Error GoTo skdjskdjs

    With Objetoscaixas.Recordset
         .MoveFirst
         .Find ("codigo=" & nObCaixaSelecionado)
         If Not .EOF Then
            RetornaNomeCaixa = !nome
         End If
    End With

Exit Function
skdjskdjs:
MsgBox Err.Description
Resume Next
End Function


Function ReprocessarValoresCaixa()
On Error GoTo adasdjaks
Set rstdatPrimaryrs = Checkout_Off_GerarResultSet("SELECT * FROM caixas WHERE nome='" & ObCaixaAtual & "'")

With rstdatPrimaryrs
    If rstdatPrimaryrs.RecordCount = 1 Then
        CalculaSaldoCaixa CInt(CodOperadorCaixa), !codigo, !controlecx
    End If
End With
Exit Function
adasdjaks:
MsgBox Err.Description
End Function

