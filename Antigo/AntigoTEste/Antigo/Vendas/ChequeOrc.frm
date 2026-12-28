VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ChequesOrc 
   BackColor       =   &H00000000&
   Caption         =   "Cadastro de Cheques"
   ClientHeight    =   2745
   ClientLeft      =   105
   ClientTop       =   6195
   ClientWidth     =   11040
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2745
   ScaleWidth      =   11040
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ChequeOrc.frx":0000
      Height          =   1710
      Left            =   45
      TabIndex        =   2
      Top             =   165
      Width           =   10830
      _ExtentX        =   19103
      _ExtentY        =   3016
      _Version        =   393216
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
         Caption         =   "CPF Titular"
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
         EndProperty
         BeginProperty Column01 
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
         EndProperty
         BeginProperty Column04 
         EndProperty
         BeginProperty Column05 
         EndProperty
         BeginProperty Column06 
         EndProperty
         BeginProperty Column07 
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryrs 
      Height          =   480
      Left            =   90
      Top             =   2055
      Width           =   3315
      _ExtentX        =   5847
      _ExtentY        =   847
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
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
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Fechar - Esc"
      Height          =   645
      Left            =   9705
      Picture         =   "ChequeOrc.frx":001B
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1980
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   645
      Left            =   8430
      Picture         =   "ChequeOrc.frx":045D
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   1995
      Width           =   1095
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "Command1"
      Height          =   615
      Left            =   3840
      TabIndex        =   3
      Top             =   1560
      Visible         =   0   'False
      Width           =   255
   End
End
Attribute VB_Name = "ChequesOrc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vFormulario As String
Public cAnulaLoadEvent As String

Private Sub cmdAdd_Click()
'''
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

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           If DBGRID1.Col <= 6 Then
              SendKeys "{right}"
           Else
              SendKeys "{home}" + "{down}"
           End If
           If Len(Trim(DBGRID1.Columns(3))) > 0 And Len(Trim(DBGRID1.Columns(4))) > 0 And Len(Trim(DBGRID1.Columns(5))) > 0 Then
             
              ConsultaCheques DBGRID1.Columns(3), DBGRID1.Columns(4), DBGRID1.Columns(5)
              
           End If
        End If
       
End Sub
Sub ConsultaCheques(cBanco As String, cAgencia As String, cConta As String)
On Error GoTo skdjsdksjk

    ' verifica titular da conta
        ConsultaChequesNegativa.AdoCheques.RecordSource = "select * from cheques where loja=" & Form1.lojaAtual.Recordset!Codigo & _
          " and  agencia1='" & cAgencia & "' and conta='" & cConta & "' and banco='" & cBanco & "'" & _
          " order by CPFTITULAR"
         ConsultaChequesNegativa.AdoCheques.Refresh
         If ConsultaChequesNegativa.AdoCheques.Recordset.RecordCount > 0 Then
            DBGRID1.Columns(6) = IIf(IsNull(ConsultaChequesNegativa.AdoCheques.Recordset!titular), "", Left(ConsultaChequesNegativa.AdoCheques.Recordset!titular, 50))
            DBGRID1.Columns(7) = IIf(IsNull(ConsultaChequesNegativa.AdoCheques.Recordset!cpftitular), "", ConsultaChequesNegativa.AdoCheques.Recordset!cpftitular)
         End If


        ConsultaChequesNegativa.AdoCheques.RecordSource = "select * from cheques where loja=" & Form1.lojaAtual.Recordset!Codigo & _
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
Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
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

    DBGRID1.SetFocus
    Dim cCodigoOrcamento As String
    If cAnulaLoadEvent = "N" Then
        If Len(Trim(vFormulario)) <= 0 Then
            cCodigoOrcamento = Orcamento.txtFields(0) & "-" & Orcamento.data5.Recordset!controle
             
        ElseIf vFormulario = "FormasPG" Then
            cCodigoOrcamento = FormasPG.Cod_Orcamento
             
        ElseIf vFormulario = "Check-Out" Then
            cCodigoOrcamento = CheckOut.dadosorc.Recordset!Codigo
            
        ElseIf vFormulario = "OS" Then
            cCodigoOrcamento = AtendimentoServicos.datPrimaryRs.Recordset!Codigo & "-" & AtendimentoServicos.data5.Recordset!controle
             
        End If
        datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & cCodigoOrcamento & "'"
        datPrimaryRs.Refresh
        
    Else
        cAnulaLoadEvent = "N"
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
                      Orcamento.data7.Recordset!Codigo = Orcamento.txtFields(0)
                      Orcamento.data7.Recordset!parcela = nParcela
                      Orcamento.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      Orcamento.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      Orcamento.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      Orcamento.data7.Recordset!controle = Orcamento.data5.Recordset!controle
                      Orcamento.data7.Recordset!TIPO = "CH"
                      Orcamento.data7.Recordset!Destino = "Cheques Recebidos"
                      Orcamento.data7.Recordset.Update
                      nTotalCheques = nTotalCheques + datPrimaryRs.Recordset!valor
                      nParcela = nParcela + 1
                      datPrimaryRs.Recordset.MoveNext
            Wend
            Orcamento.data5.Recordset!valor = nTotalCheques
            Orcamento.data5.Recordset.Update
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
                            !Destino = "Cheques Recebidos"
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
                      FormasPG.data7.Recordset!Codigo = FormasPG.Cod_Orcamento
                      FormasPG.data7.Recordset!parcela = nParcela
                      FormasPG.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      FormasPG.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      FormasPG.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      FormasPG.data7.Recordset!controle = FormasPG.data5.Recordset!controle
                      FormasPG.data7.Recordset!TIPO = "CH"
                      FormasPG.data7.Recordset!Destino = "Cheques Recebidos"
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
                      FormaPagtoCheckout.data7.Recordset!Codigo = CheckOut.dadosorc.Recordset!Codigo
                      FormaPagtoCheckout.data7.Recordset!parcela = nParcela
                      FormaPagtoCheckout.data7.Recordset!Data = datPrimaryRs.Recordset!depositar
                      FormaPagtoCheckout.data7.Recordset!valor = datPrimaryRs.Recordset!valor
                      FormaPagtoCheckout.data7.Recordset!codcheq = datPrimaryRs.Recordset!parcela
                      FormaPagtoCheckout.data7.Recordset!controle = FormaPagtoCheckout.data5.Recordset!controle
                      FormaPagtoCheckout.data7.Recordset!TIPO = "CH"
                      FormaPagtoCheckout.data7.Recordset!Destino = "Cheques Recebidos"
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
