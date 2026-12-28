VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmPagamentoFrete 
   Caption         =   "Pagamento do Frete FOB"
   ClientHeight    =   8115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6675
   ClipControls    =   0   'False
   LinkTopic       =   "Form2"
   ScaleHeight     =   8115
   ScaleWidth      =   6675
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   855
      Left            =   30
      TabIndex        =   11
      Top             =   7125
      Width           =   6600
      Begin VB.CommandButton Command2 
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   4680
         TabIndex        =   6
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Confirmar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frete FOB"
      Height          =   7035
      Left            =   15
      TabIndex        =   8
      Top             =   -15
      Width           =   6540
      Begin TabDlg.SSTab SSTab1 
         Height          =   3045
         Left            =   210
         TabIndex        =   4
         Top             =   3810
         Width           =   6060
         _ExtentX        =   10689
         _ExtentY        =   5371
         _Version        =   393216
         Style           =   1
         Tabs            =   2
         Tab             =   1
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Forma de Pagamento"
         TabPicture(0)   =   "frmPagamentoFrete.frx":0000
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "Frame5"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Parcelas Geradas"
         TabPicture(1)   =   "frmPagamentoFrete.frx":001C
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).Control(0)=   "Frame6"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         Begin VB.Frame Frame6 
            Caption         =   "Parcelas Geradas"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2220
            Left            =   225
            TabIndex        =   15
            Top             =   480
            Width           =   5670
            Begin MSDataGridLib.DataGrid DataGrid2 
               Height          =   1545
               Left            =   150
               TabIndex        =   7
               Top             =   420
               Width           =   5325
               _ExtentX        =   9393
               _ExtentY        =   2725
               _Version        =   393216
               HeadLines       =   1
               RowHeight       =   15
               FormatLocked    =   -1  'True
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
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
               ColumnCount     =   3
               BeginProperty Column00 
                  DataField       =   "Parcela"
                  Caption         =   "Pc"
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
                  DataField       =   "Vencimento"
                  Caption         =   "Vencimento"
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
               BeginProperty Column02 
                  DataField       =   "Valor"
                  Caption         =   "Valor"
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
                     ColumnWidth     =   705,26
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2729,764
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1214,929
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "Formas de Pagamento Escolhida"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2145
            Left            =   -74850
            TabIndex        =   14
            Top             =   570
            Width           =   5790
            Begin VB.CommandButton cmdRemoverForma 
               Caption         =   "&Remover Forma"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   120
               TabIndex        =   17
               Top             =   1755
               Width           =   1590
            End
            Begin MSDataGridLib.DataGrid dbgFormasInformadas 
               Height          =   1380
               Left            =   135
               TabIndex        =   3
               Top             =   330
               Width           =   5445
               _ExtentX        =   9604
               _ExtentY        =   2434
               _Version        =   393216
               HeadLines       =   1
               RowHeight       =   15
               FormatLocked    =   -1  'True
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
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
               ColumnCount     =   3
               BeginProperty Column00 
                  DataField       =   "Codigo"
                  Caption         =   "Codigo"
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
                  DataField       =   "descricao"
                  Caption         =   "Descrição"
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
               BeginProperty Column02 
                  DataField       =   "Valor"
                  Caption         =   "Valor"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   1
                     Format          =   "##,##0.00"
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
                     ColumnWidth     =   705,26
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2819,906
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1214,929
                  EndProperty
               EndProperty
            End
         End
      End
      Begin VB.CommandButton cmdFormFornecedor 
         Caption         =   "..."
         Height          =   270
         Left            =   5895
         TabIndex        =   1
         Top             =   705
         Width           =   360
      End
      Begin MSDataListLib.DataCombo dcCredor 
         Height          =   315
         Left            =   1020
         TabIndex        =   0
         Top             =   690
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.Frame Frame4 
         Caption         =   "Tabela de Pagamento"
         Height          =   2535
         Left            =   165
         TabIndex        =   12
         Top             =   1170
         Width           =   6090
         Begin VB.CommandButton cmdAdicionarForma 
            Caption         =   " &Adicionar Forma"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   165
            TabIndex        =   16
            Top             =   2130
            Width           =   1590
         End
         Begin MSDataGridLib.DataGrid dbgFormas 
            Height          =   1755
            Left            =   165
            TabIndex        =   2
            Top             =   315
            Width           =   5775
            _ExtentX        =   10186
            _ExtentY        =   3096
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   15
            FormatLocked    =   -1  'True
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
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
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   "Codigo"
               Caption         =   "Codigo"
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
               DataField       =   "descricao"
               Caption         =   "Descrição"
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
                  ColumnWidth     =   705,26
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   4380,095
               EndProperty
            EndProperty
         End
      End
      Begin MSMask.MaskEdBox mskFrete 
         Height          =   285
         Left            =   1035
         TabIndex        =   9
         Top             =   315
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Caption         =   "Credor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   930
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Frete"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Index           =   6
         Left            =   105
         TabIndex        =   10
         Top             =   345
         Width           =   915
      End
   End
End
Attribute VB_Name = "frmPagamentoFrete"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private maCapturarValores As New Metodos_Aux.CapturaValores
Private bAnulaFormActive As Boolean
Private rstFormasDePagamento As New ADODB.Recordset
Private rstFormasDePagamento_Parcelas As New ADODB.Recordset
Public nValorFrete As Currency
Public nCodigoLoja As Integer
Public dDaoPagamentoFrete As New DAO_DinnamuS.conexao

Private Sub Command3_Click()

End Sub

Private Sub cmdAdicionarForma_Click()
On Error GoTo skdjsk


Dim nValorCap As Currency
Dim nValorResto As Currency
nValorResto = CCur(mskFrete) - PagamentoFrete_VerificarValorInformado()
If nValorResto > 0 Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgFormas.DataSource
    With rstTmp
        If .AbsolutePosition > 0 Then
           nValorCap = CapturarValorFormaPagamento(nValorResto)
           If nValorCap <= nValorResto Then
              rstFormasDePagamento_Incluir !codigo, !descricao, nValorCap
           Else
               MsgBox "Informe um valor menor ou igual ao saldo restante", vbExclamation
           End If
        End If
    End With
Else
    MsgBox "O valor a receber ja foi informado", vbExclamation
End If
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdFormFornecedor_Click()
On Error GoTo dhsdjh

fornecedores.Show 1

If Not Popular_DCCredor() Then
   MsgBox "Não foi possível popular o combo de fornecedores", vbExclamation
End If
Exit Sub
dhsdjh:
MsgBox Err.Description



End Sub

Private Sub cmdRemoverForma_Click()
On Error GoTo skdjskj

With rstFormasDePagamento
     If .AbsolutePosition > 0 Then
        .Delete
        .MoveNext
        If .EOF And .RecordCount > 0 Then
           .MoveLast
        End If
     End If
End With
  

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub Form_Load()
On Error GoTo sdjskdjk

nCodigoLoja = 1
nValorFrete = 1000
dDaoPagamentoFrete.AbrirConexaoUniversal True

If Not Inicializar_UI() Then
   MsgBox "Não foi possível inicializar a UI", vbInformation
   
End If

Exit Sub
sdjskdjk:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo sdkjsjkd

dDaoPagamentoFrete.FechaConexaoUniversal , True


Exit Sub
sdkjsjkd:
MsgBox Err.Description
End Sub

Function Inicializar_UI() As Boolean
On Error GoTo knksjdk

mskFrete = nValorFrete

If Not Popular_DCCredor() Then Exit Function

If Not Popular_dbgFormas() Then Exit Function

If Not InicializarRstFormasDePagamento() Then Exit Function

If Not InicializarRstFormasDePagamentoParcela() Then Exit Function

If Not Popular_dbgFormasInformadas() Then Exit Function

Inicializar_UI = True
Exit Function
knksjdk:
MsgBox Err.Description
End Function
Function Popular_dbgFormasInformadas() As Boolean
On Error GoTo dfkjdk

Set dbgFormasInformadas.DataSource = rstFormasDePagamento

Popular_dbgFormasInformadas = True

Exit Function
dfkjdk:
MsgBox Err.Description
End Function
Function Popular_dbgFormas() As Boolean
On Error GoTo knksjdk

Set dbgFormas.DataSource = dDaoPagamentoFrete.GerarResultSet("select * from TiposdePagamentos where destino in ('Contas a Pagar', 'Cheques Emitidos' , 'Pagto Cartao' ,'Saida Caixa') and loja=" & nCodigoLoja)

Popular_dbgFormas = True

Exit Function
knksjdk:
MsgBox Err.Description
End Function
Function Popular_DCCredor() As Boolean
On Error GoTo knksjdk

Set dcCredor.RowSource = dDaoPagamentoFrete.GerarResultSet("select codigo,nome from fornecedores where loja=" & nCodigoLoja & " order by Nome")

dcCredor.ListField = "Nome"
dcCredor.BoundColumn = "Codigo"

Popular_DCCredor = True
Exit Function
knksjdk:
MsgBox Err.Description
End Function


Function InicializarRstFormasDePagamento() As Boolean
On Error GoTo sdkskjd


Set rstFormasDePagamento = New ADODB.Recordset
With rstFormasDePagamento.Fields
     .Append "Codigo", adInteger
     .Append "Descricao", adVarChar, 100
     .Append "Valor", adCurrency
End With
rstFormasDePagamento.Open , , adOpenStatic, adLockPessimistic

InicializarRstFormasDePagamento = True

Exit Function
sdkskjd:
MsgBox Err.Description
End Function

Function InicializarRstFormasDePagamentoParcela() As Boolean
On Error GoTo sdkskjd


Set rstFormasDePagamento_Parcelas = New ADODB.Recordset
With rstFormasDePagamento_Parcelas.Fields
     .Append "CodigoForma", adInteger
     .Append "Parcela", adInteger
     .Append "Vencimento", adDBDate
     .Append "Valor", adCurrency
End With
rstFormasDePagamento_Parcelas.Open , , adOpenStatic, adLockPessimistic

InicializarRstFormasDePagamentoParcela = True

Exit Function
sdkskjd:
MsgBox Err.Description
End Function

Function rstFormasDePagamento_Incluir(nCodigoForma As Integer, cNomeForma As String, nValor As Currency) As Boolean
On Error GoTo skdjskdj

With rstFormasDePagamento
        .AddNew
        !codigo = nCodigoForma
        !descricao = cNomeForma
        !valor = nValor
End With



IncluirFormaPagamento = True

Exit Function
skdjskdj:
MsgBox Err.Description
End Function

Private Function CapturarValorFormaPagamento(nValor As Currency) As Currency
On Error GoTo kdjsakdja

Dim nValorCapturado As Currency
Dim clRetorno As New Collection
Set maCapturarValores = New Metodos_Aux.CapturaValores
If Not maCapturarValores.Iniciar("Informe o Valor", Me.Top + 1000, Me.Left + 500) Then
   MsgBox "Não foi possível realizar a captura dos valores", vbExclamation
Else
    If maCapturarValores.AddCampo("Valor", "", "R$ ##,##0.00", CStr(nValor), eValor) Then
       Set clRetorno = maCapturarValores.Exibir()
       If clRetorno.Count > 0 Then
          nValorCapturado = clRetorno(1)
       End If
    End If
End If


CapturarValorFormaPagamento = nValorCapturado

Exit Function
kdjsakdja:
MsgBox Err.Description
End Function


Private Function PagamentoFrete_VerificarValorInformado() As Currency
On Error GoTo kdjskdj
Dim rstTmp As New ADODB.Recordset
Dim nValorReceber As Currency

Set rstTmp = dbgFormasInformadas.DataSource
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              nValorReceber = nValorReceber + !valor
              .MoveNext
        Wend
     End If
End With

PagamentoFrete_VerificarValorInformado = nValorReceber

Exit Function
kdjskdj:
MsgBox Err.Description
End Function


