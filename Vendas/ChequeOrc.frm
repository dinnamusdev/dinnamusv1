VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ChequesOrc 
   BackColor       =   &H00000000&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Cadastro de Cheques"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   6150
   ClientWidth     =   11805
   Icon            =   "ChequeOrc.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ChequeOrc.frx":1E5A
      Height          =   3495
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   11700
      _ExtentX        =   20638
      _ExtentY        =   6165
      _Version        =   393216
      BackColor       =   15400445
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "depositar"
         Caption         =   "Vencto."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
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
            Format          =   "0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "numerocheque"
         Caption         =   "Nr.Cheque"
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
      BeginProperty Column03 
         DataField       =   "banco"
         Caption         =   "Banco"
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
      BeginProperty Column04 
         DataField       =   "Agencia1"
         Caption         =   "Agencia"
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
      BeginProperty Column05 
         DataField       =   "conta"
         Caption         =   "Conta"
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
      BeginProperty Column06 
         DataField       =   "titular"
         Caption         =   "Titular"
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
      BeginProperty Column07 
         DataField       =   "cpftitular"
         Caption         =   "CPF/CNPJ Titular"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column03 
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column06 
            Button          =   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   3179,906
         EndProperty
         BeginProperty Column07 
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   9000
      Picture         =   "ChequeOrc.frx":1E75
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3690
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   10560
      Picture         =   "ChequeOrc.frx":28E9
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3675
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   330
      Left            =   390
      Top             =   1335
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
      RecordSource    =   "select * from chequesorcamento where orc=null"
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
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Command1"
      Height          =   255
      Left            =   1080
      TabIndex        =   0
      Top             =   1440
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1005
      Left            =   -60
      TabIndex        =   4
      Top             =   3540
      Width           =   11820
   End
End
Attribute VB_Name = "ChequesOrc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Clientes_CodigoTitular As Double
Public Clientes_CPFTitular As String
Public Clientes_NomeTitular As String
Public cCodigoOrc As String
Public vFormulario As String
Public cAnulaLoadEvent As String
Sub cmdAdd_Click()

End Sub
Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
           cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
           cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
           cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
           cmdClose_Click
    End If
End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Then
           cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
           cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
           cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
           cmdClose_Click
    End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
   With datPrimaryRs.Recordset
         If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
            nRet = MsgBox("Confirma exclusão do tipo de documento?", vbYesNo, "Tipos de Documentos")
            If nRet = 6 Then
              .Delete
              .MoveNext
            End If
         End If
    End With
Exit Sub
DeleteErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
       cmdAdd_Click
ElseIf KeyCode = vbKeyF3 Then
       cmdUpdate_Click
ElseIf KeyCode = vbKeyF4 Then
       cmdDelete_Click
ElseIf KeyCode = vbKeyEscape Then
       cmdClose_Click
End If
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

    With datPrimaryRs.Recordset
         If .AbsolutePosition + 1 > 0 Then
             datPrimaryRs.Recordset.Update
         End If
    End With
Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
       cmdAdd_Click
ElseIf KeyCode = vbKeyF3 Then
       cmdUpdate_Click
ElseIf KeyCode = vbKeyF4 Then
       cmdDelete_Click
ElseIf KeyCode = vbKeyEscape Then
       cmdClose_Click
End If
End Sub

Private Sub dbgrid1_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo kjdskdjsk


If dbgrid1.Col = 6 Then
    If Len(Trim(vFormulario)) = 0 Then
        Clientes_CodigoTitular = 0
        Clientes_CPFTitular = ""
        Clientes_NomeTitular = ""
        Set frmAutorizados.dDaoAutorizados = Orcamento.dDaoDinnamus
        frmAutorizados.nCodigoCliente = Orcamento.txtFields(2)
        frmAutorizados.vForm = "Orçamento"
        frmAutorizados.Show 1
        
        If Clientes_CodigoTitular > 0 Then
        
            Dim bTitularParaTodos As Boolean
        
            If MsgBox("Deseja definir esse titular para todos os cheques?", vbQuestion + vbYesNo) = vbYes Then
                bTitularParaTodos = True
            End If
            
            With datPrimaryRs.Recordset
                 If .AbsolutePosition > 0 Then
                    If bTitularParaTodos Then
                        .MoveFirst
                    End If
                    While Not .EOF
                            .Fields("codtitular").Value = Clientes_CodigoTitular
                            .Fields("cpftitular").Value = Clientes_CPFTitular
                            .Fields("titular").Value = Clientes_NomeTitular
                            If Not bTitularParaTodos Then
                                .MoveLast
                            End If
                            .MoveNext
                    Wend
                 End If
            End With
        End If
        
    End If
End If

Exit Sub
kjdskdjsk:
MsgBox Err.Description
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If dbgrid1.Col <= 6 Then
              SendKeys "{right}"
           Else
              SendKeys "{home}" + "{down}"
           End If
           If Len(Trim(dbgrid1.Columns(3))) > 0 And Len(Trim(dbgrid1.Columns(4))) > 0 And Len(Trim(dbgrid1.Columns(5))) > 0 Then
             
              'ConsultaCheques dbgrid1.Columns(3), dbgrid1.Columns(4), dbgrid1.Columns(5)
              
           End If
        End If
       
End Sub
Sub ConsultaCheques(cBanco As String, cAgencia As String, cConta As String)
On Error GoTo skdjsdksjk

    ' verifica titular da conta
        ConsultaChequesNegativa.AdoCheques.RecordSource = "select * from cheques  where ISNULL(REGISTRO_EXCLUIDO,0) = 0 and loja=" & Form1.lojaAtual.Recordset!Codigo & _
          " and  agencia1='" & cAgencia & "' and conta='" & cConta & "' and banco='" & cBanco & "'" & _
          " order by CPFTITULAR"
         ConsultaChequesNegativa.AdoCheques.Refresh
         If ConsultaChequesNegativa.AdoCheques.Recordset.RecordCount > 0 Then
            dbgrid1.Columns(6) = IIf(IsNull(ConsultaChequesNegativa.AdoCheques.Recordset!titular), "", Left(ConsultaChequesNegativa.AdoCheques.Recordset!titular, 50))
            dbgrid1.Columns(7) = IIf(IsNull(ConsultaChequesNegativa.AdoCheques.Recordset!cpftitular), "", ConsultaChequesNegativa.AdoCheques.Recordset!cpftitular)
         End If


        ConsultaChequesNegativa.AdoCheques.RecordSource = "select * from cheques   where  ISNULL(REGISTRO_EXCLUIDO,0) = 0 and loja=" & Form1.lojaAtual.Recordset!Codigo & _
        " and cheques.codsituacao in ( select codigo from situacaoch where devolucao='S')  and agencia1='" & cAgencia & "' and conta='" & cConta & "' and banco='" & cBanco & "'" & _
        " order by depositar"
        ConsultaChequesNegativa.AdoCheques.Refresh
        If ConsultaChequesNegativa.AdoCheques.Recordset.RecordCount > 0 Then
           ConsultaChequesNegativa.cBanco = cBanco
           ConsultaChequesNegativa.cAgencia = cAgencia
           ConsultaChequesNegativa.cConta = cConta
           cAnulaLoadEvent = "S"
           ConsultaChequesNegativa.Show 1
        End If
Exit Sub
skdjsdksjk:
MsgBox Err.Description
Resume Next
      
End Sub
Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyEscape Then
   cmdClose_Click
End If
End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo Erro

    If Len(Trim(vFormulario)) <= 0 Then
        datPrimaryRs.Recordset!orc = Orcamento.txtFields(0)
    ElseIf vFormulario = "FormasPG" Then
        datPrimaryRs.Recordset!orc = vCodigoControle
    End If
Exit Sub
Erro:
MsgBox Err.Descriptio
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo Erro


    If cAnulaLoadEvent = "N" Then
         dbgrid1.SetFocus
        Dim cCodigoOrcamento As String

        If Len(Trim(vFormulario)) <= 0 Then
            cCodigoOrcamento = cCodigoOrc
        ElseIf vFormulario = "Unificacao" Then
            cCodigoOrcamento = unificacao.txtFields(0) & "U-" & unificacao.data5.Recordset!controle
        ElseIf vFormulario = "FormasPG" Then
            cCodigoOrcamento = FormasPG.Cod_Orcamento
        ElseIf vFormulario = "Unificacao" Then
            cCodigoOrcamento = unificacao.txtFields(0) & "U-" & Orcamento.data5.Recordset!controle
                          
        ElseIf vFormulario = "Check-Out" Then
            cCodigoOrcamento = CheckOut.dadosorc.Recordset!Codigo & "-" & FormaPagtoCheckout.data5.Recordset!controle
            
        ElseIf vFormulario = "OS" Then
            cCodigoOrcamento = AtendimentoServicos.datPrimaryRs.Recordset!Codigo & "-" & AtendimentoServicos.data5.Recordset!controle
             
        End If
        datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & cCodigoOrcamento & "'"
        datPrimaryRs.Refresh
        If datPrimaryRs.Recordset.RecordCount = 0 Then
            MsgBox "Não foi possivel gerar os cheques", vbExclamation
            Unload Me
        End If
        'Else
        cAnulaLoadEvent = ""
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyCode = vbKeyF2 Then
           cmdAdd_Click
    ElseIf KeyCode = vbKeyF3 Then
           cmdUpdate_Click
    ElseIf KeyCode = vbKeyF4 Then
           cmdDelete_Click
    ElseIf KeyCode = vbKeyEscape Then
           cmdClose_Click
    End If

End Sub

Private Sub Form_Load()
cAnulaLoadEvent = "N"
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Erro
           
    If Len(Trim(vFormulario)) <= 0 Then
           If datPrimaryRs.Recordset.RecordCount > 0 Then
               datPrimaryRs.Recordset.MoveFirst
               If Orcamento.data7.Recordset.RecordCount > 0 Then
                  Orcamento.data7.Recordset.MoveFirst
                  While Not Orcamento.data7.Recordset.EOF
                        If Orcamento.data7.Recordset!controle = Orcamento.data5.Recordset!controle Then
                           Orcamento.data7.Recordset.Delete
                        End If
                        Orcamento.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If Orcamento.data7.Recordset.RecordCount > 0 Then
               Orcamento.data7.Recordset.MoveLast
               nParcela = Orcamento.data7.Recordset!parcela + 1
            Else
               nParcela = 1
            End If
            nTotalCheques = 0
            datPrimaryRs.Recordset.MoveFirst
            While Not datPrimaryRs.Recordset.EOF
                      Orcamento.data7.Recordset.AddNew
                      Orcamento.data7.Recordset!Idunico = GerarNovoCodigoTabela(Orcamento.dDaoDinnamus.GetObjetoConexao.ConnectionString, "parcorc")
                      Orcamento.data7.Recordset!Codigo = Orcamento.txtFields(0)
                      Orcamento.data7.Recordset!parcela = nParcela
                      Orcamento.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      Orcamento.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      Orcamento.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      Orcamento.data7.Recordset!controle = Orcamento.data5.Recordset!controle
                      Orcamento.data7.Recordset!TIPO = "CH"
                      Orcamento.data7.Recordset!destino = "Cheques Recebidos"
                      Orcamento.data7.Recordset.Update
                      nTotalCheques = nTotalCheques + datPrimaryRs.Recordset!valor
                      nParcela = nParcela + 1
                      datPrimaryRs.Recordset.MoveNext
            Wend
            Orcamento.data5.Recordset!valor = nTotalCheques
            Orcamento.data5.Recordset.Update
            End If
    ElseIf vFormulario = "Unificacao" Then
           If datPrimaryRs.Recordset.RecordCount > 0 Then
               datPrimaryRs.Recordset.MoveFirst
               unificacao.data7.Refresh
               If unificacao.data7.Recordset.RecordCount > 0 Then
                  unificacao.data7.Recordset.MoveFirst
                  While Not unificacao.data7.Recordset.EOF
                        If unificacao.data7.Recordset!controle = unificacao.data5.Recordset!controle Then
                           unificacao.data7.Recordset.Delete
                        End If
                        unificacao.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If unificacao.data7.Recordset.RecordCount > 0 Then
               unificacao.data7.Recordset.MoveLast
               nParcela = unificacao.data7.Recordset!parcela + 1
            Else
               nParcela = 1
            End If
            nTotalCheques = 0
            datPrimaryRs.Recordset.MoveFirst
            While Not datPrimaryRs.Recordset.EOF
                      unificacao.data7.Recordset.AddNew
                      unificacao.data7.Recordset!Idunico = GerarNovoCodigoTabela(unificacao.data7.ConnectionString, "parcorc")
                      unificacao.data7.Recordset!Codigo = unificacao.txtFields(0)
                      unificacao.data7.Recordset!parcela = nParcela
                      unificacao.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      unificacao.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      unificacao.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      unificacao.data7.Recordset!controle = unificacao.data5.Recordset!controle
                      unificacao.data7.Recordset!TIPO = "CH"
                      unificacao.data7.Recordset!destino = "Cheques Recebidos"
                      unificacao.data7.Recordset.Update
                      nTotalCheques = nTotalCheques + datPrimaryRs.Recordset!valor
                      nParcela = nParcela + 1
                      datPrimaryRs.Recordset.MoveNext
            Wend
            unificacao.data5.Recordset!valor = nTotalCheques
            unificacao.data5.Recordset.Update
            End If
    ElseIf vFormulario = "OS" Then
          If datPrimaryRs.Recordset.RecordCount > 0 Then
               datPrimaryRs.Recordset.MoveFirst
               If AtendimentoServicos.data7.Recordset.RecordCount > 0 Then
                  AtendimentoServicos.data7.Recordset.MoveFirst
                  While Not AtendimentoServicos.data7.Recordset.EOF
                        If AtendimentoServicos.data7.Recordset!controle = AtendimentoServicos.data5.Recordset!controle Then
                           AtendimentoServicos.data7.Recordset.Delete
                        End If
                        AtendimentoServicos.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If AtendimentoServicos.data7.Recordset.RecordCount > 0 Then
               AtendimentoServicos.data7.Recordset.MoveLast
               nParcela = AtendimentoServicos.data7.Recordset!parcela + 1
            Else
               nParcela = 1
            End If
            nTotalCheques = 0
            datPrimaryRs.Recordset.MoveFirst
            While Not datPrimaryRs.Recordset.EOF
                      With AtendimentoServicos.data7.Recordset
                             .AddNew
                            !Codigo = AtendimentoServicos.txtFields(0)
                            !parcela = nParcela
                            !Data = datPrimaryRs.Recordset!depositar
                            !valor = datPrimaryRs.Recordset!valor
                            !codcheq = datPrimaryRs.Recordset!parcela
                            !controle = AtendimentoServicos.data5.Recordset!controle
                            !TIPO = "CH"
                            !destino = "Cheques Recebidos"
                            .Update
                      End With
                      nTotalCheques = nTotalCheques + datPrimaryRs.Recordset!valor
                      nParcela = nParcela + 1
                      datPrimaryRs.Recordset.MoveNext
            Wend
            AtendimentoServicos.data5.Recordset!valor = nTotalCheques
            AtendimentoServicos.data5.Recordset.Update
            End If
    ElseIf vFormulario = "FormasPG" Then
           If datPrimaryRs.Recordset.RecordCount > 0 Then
               datPrimaryRs.Recordset.MoveFirst
               If FormasPG.data7.Recordset.RecordCount > 0 Then
                  FormasPG.data7.Recordset.MoveFirst
                  While Not FormasPG.data7.Recordset.EOF
                        If FormasPG.data7.Recordset!controle = FormasPG.data5.Recordset!controle Then
                           FormasPG.data7.Recordset.Delete
                        End If
                        FormasPG.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If FormasPG.data7.Recordset.RecordCount > 0 Then
               FormasPG.data7.Recordset.MoveLast
               nParcela = FormasPG.data7.Recordset!parcela + 1
            Else
               nParcela = 1
            End If
            nTotalCheques = 0
            datPrimaryRs.Recordset.MoveFirst
            While Not datPrimaryRs.Recordset.EOF
                      FormasPG.data7.Recordset.AddNew
                      FormasPG.data7.Recordset!Idunico = GerarNovoCodigoTabela(FormasPG.data7.ConnectionString, "parcorc")
                      FormasPG.data7.Recordset!Codigo = FormasPG.Cod_Orcamento
                      FormasPG.data7.Recordset!parcela = nParcela
                      FormasPG.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      FormasPG.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      FormasPG.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      FormasPG.data7.Recordset!controle = FormasPG.data5.Recordset!controle
                      FormasPG.data7.Recordset!TIPO = "CH"
                      FormasPG.data7.Recordset!destino = "Cheques Recebidos"
                      FormasPG.data7.Recordset.Update
                      nTotalCheques = nTotalCheques + datPrimaryRs.Recordset!valor
                      nParcela = nParcela + 1
                      datPrimaryRs.Recordset.MoveNext
            Wend
            FormasPG.data5.Recordset!valor = nTotalCheques
            FormasPG.data5.Recordset.Update
            End If
    ElseIf vFormulario = "Check-Out" Then
           If datPrimaryRs.Recordset.RecordCount > 0 Then
               datPrimaryRs.Recordset.MoveFirst
               If FormaPagtoCheckout.data7.Recordset.RecordCount > 0 Then
                  FormaPagtoCheckout.data7.Recordset.MoveFirst
                  While Not FormaPagtoCheckout.data7.Recordset.EOF
                        If FormaPagtoCheckout.data7.Recordset!controle = FormaPagtoCheckout.data5.Recordset!controle Then
                           FormaPagtoCheckout.data7.Recordset.Delete
                        End If
                        FormaPagtoCheckout.data7.Recordset.MoveNext
                  Wend
                  
               End If
               If FormaPagtoCheckout.data7.Recordset.RecordCount > 0 Then
                    FormaPagtoCheckout.data7.Recordset.MoveLast
                    nParcela = FormaPagtoCheckout.data7.Recordset!parcela + 1
               Else
                   nParcela = 1
               End If
            nTotalCheques = 0
            datPrimaryRs.Recordset.MoveFirst
            While Not datPrimaryRs.Recordset.EOF
                      FormaPagtoCheckout.data7.Recordset.AddNew
                      FormaPagtoCheckout.data7.Recordset!Idunico = GerarNovoCodigoTabela(FormaPagtoCheckout.data7.ConnectionString, "parcorc")
                      FormaPagtoCheckout.data7.Recordset!Codigo = CheckOut.dadosorc.Recordset!Codigo
                      FormaPagtoCheckout.data7.Recordset!parcela = nParcela
                      FormaPagtoCheckout.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      FormaPagtoCheckout.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      FormaPagtoCheckout.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      FormaPagtoCheckout.data7.Recordset!controle = FormaPagtoCheckout.data5.Recordset!controle
                      FormaPagtoCheckout.data7.Recordset!TIPO = "CH"
                      FormaPagtoCheckout.data7.Recordset!destino = "Cheques Recebidos"
                      FormaPagtoCheckout.data7.Recordset.Update
                      nTotalCheques = nTotalCheques + datPrimaryRs.Recordset!valor
                      nParcela = nParcela + 1
                      datPrimaryRs.Recordset.MoveNext
            Wend
            FormaPagtoCheckout.data5.Recordset!valor = nTotalCheques
            FormaPagtoCheckout.data5.Recordset.Update
            End If
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


