VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmGerenciarEncomendas 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gerenciamento de Encomendas"
   ClientHeight    =   6765
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9480
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6765
   ScaleWidth      =   9480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   6690
      Left            =   45
      TabIndex        =   0
      Top             =   30
      Width           =   9360
      Begin Crystal.CrystalReport crVisao 
         Left            =   5925
         Top             =   6015
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "relencomendas.rpt"
         PrintFileLinesPerPage=   60
      End
      Begin VB.CheckBox chkSomenteAtual 
         Caption         =   "Somente a OS Atual"
         Height          =   270
         Left            =   3735
         TabIndex        =   18
         Top             =   6345
         Width           =   1785
      End
      Begin VB.CommandButton cmdImprimirOS 
         Caption         =   "Imprimir &OS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   3750
         TabIndex        =   17
         Top             =   5835
         Width           =   1740
      End
      Begin VB.CommandButton cmdFechar 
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
         Height          =   765
         Left            =   7500
         TabIndex        =   12
         Top             =   5835
         Width           =   1740
      End
      Begin VB.CommandButton cmdVisualizar 
         Caption         =   "&Visualizar Itens"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   75
         TabIndex        =   11
         Top             =   5835
         Width           =   1740
      End
      Begin VB.Frame Frame4 
         Caption         =   "Listagem de Encomendas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3570
         Left            =   60
         TabIndex        =   9
         Top             =   2175
         Width           =   9195
         Begin MSDataGridLib.DataGrid dbgEncomendas 
            Height          =   3090
            Left            =   105
            TabIndex        =   10
            Top             =   300
            Width           =   9015
            _ExtentX        =   15901
            _ExtentY        =   5450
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
            ColumnCount     =   5
            BeginProperty Column00 
               DataField       =   "NomeLoja"
               Caption         =   "Loja"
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
            BeginProperty Column02 
               DataField       =   "Vendedor"
               Caption         =   "Vendedor"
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
               DataField       =   "data"
               Caption         =   "Data Venda"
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
               DataField       =   "cliente"
               Caption         =   "Cliente"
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
                  ColumnWidth     =   2340,284
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1184,882
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1695,118
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1110,047
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   2099,906
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Pesquisar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1800
         Left            =   75
         TabIndex        =   1
         Top             =   285
         Width           =   9180
         Begin VB.CheckBox chkTodasAsData 
            Caption         =   "Todos os Dias"
            Height          =   210
            Left            =   705
            TabIndex        =   16
            Top             =   660
            Width           =   1440
         End
         Begin MSComCtl2.DTPicker dtMovimentoInicial 
            Height          =   315
            Left            =   720
            TabIndex        =   15
            Top             =   300
            Width           =   1470
            _ExtentX        =   2593
            _ExtentY        =   556
            _Version        =   393216
            Format          =   59572225
            CurrentDate     =   40525
         End
         Begin VB.CommandButton cmdPesquisar 
            Caption         =   "&Pesquisar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   8100
            TabIndex        =   13
            Top             =   1035
            Width           =   1020
         End
         Begin VB.Frame Frame3 
            Caption         =   "Situação"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   720
            Left            =   60
            TabIndex        =   4
            Top             =   915
            Width           =   7980
            Begin VB.OptionButton opEntregue 
               Caption         =   "E&ntregue"
               Height          =   240
               Left            =   6660
               TabIndex        =   8
               Top             =   300
               Width           =   1020
            End
            Begin VB.OptionButton opConcluida 
               Caption         =   "&Concluída"
               Height          =   240
               Left            =   4635
               TabIndex        =   7
               Top             =   300
               Width           =   1365
            End
            Begin VB.OptionButton opEmExecucao 
               Caption         =   "Em E&xecução"
               Height          =   240
               Left            =   2280
               TabIndex        =   6
               Top             =   300
               Width           =   1365
            End
            Begin VB.OptionButton opEncomendado 
               Caption         =   "&Encomendada"
               Height          =   240
               Left            =   75
               TabIndex        =   5
               Top             =   300
               Value           =   -1  'True
               Width           =   1365
            End
         End
         Begin MSDataListLib.DataCombo dcFilial 
            Height          =   315
            Left            =   4635
            TabIndex        =   2
            Top             =   300
            Width           =   4455
            _ExtentX        =   7858
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin MSComCtl2.DTPicker dtMovimentoFinal 
            Height          =   315
            Left            =   2505
            TabIndex        =   19
            Top             =   330
            Width           =   1470
            _ExtentX        =   2593
            _ExtentY        =   556
            _Version        =   393216
            Format          =   59572225
            CurrentDate     =   40525
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            Caption         =   "A"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   2205
            TabIndex        =   20
            Top             =   375
            Width           =   300
         End
         Begin VB.Label Label2 
            Caption         =   "Data"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   120
            TabIndex        =   14
            Top             =   360
            Width           =   645
         End
         Begin VB.Label Label1 
            Caption         =   "Loja"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   180
            Left            =   4140
            TabIndex        =   3
            Top             =   345
            Width           =   735
         End
      End
   End
End
Attribute VB_Name = "frmGerenciarEncomendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActive As Boolean
Private dDao As New DAO_DinnamuS.conexao

Private Sub chkTodasAsData_Click()
On Error GoTo skdjskj

    If chkTodasAsData.Value = 1 Then
       dtMovimentoInicial.Value = CDate("01/01/01")
       dtMovimentoInicial.Enabled = False
       
       dtMovimentoFinal.Value = CDate("01/01/01")
       dtMovimentoFinal.Enabled = False
    Else
       dtMovimentoInicial.Value = date
       dtMovimentoInicial.Enabled = True
       
       dtMovimentoFinal.Value = date
       dtMovimentoFinal.Enabled = True
       
    End If
    cmdPesquisar_Click
    
Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdImprimirOS_Click()
On Error GoTo djskjd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgEncomendas.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        LogarRelatorio crVisao
        
        crVisao.ParameterFields(0) = "DataInicial;Date(" & Format(dtMovimentoInicial, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        crVisao.ParameterFields(1) = "DataFinal;Date(" & Format(dtMovimentoFinal, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
        crVisao.ParameterFields(2) = "CodigoVenda;" & IIf(chkSomenteAtual.Value = 1, .Fields("Codigo").Value, 0) & ";True"
        crVisao.ParameterFields(3) = "STATUS;" & RetornarSituacao & ";True"
        crVisao.Action = 1
     End If
End With

Exit Sub
djskjd:
MsgBox Err.Description
End Sub

Private Sub cmdPesquisar_Click()
On Error GoTo skdjskj

If Not IsNumeric(dcFilial.BoundText) Then
    MsgBox "Não foi escolhido uma loja", vbExclamation
    Exit Sub
End If
Dim cSituacao As String

cSituacao = RetornarSituacao()

InicializarUI_dbgEncomendas cSituacao, dcFilial.BoundText, IIf(cSituacao = "EXECUCAO", True, False), dtMovimentoInicial.Value, dtMovimentoFinal.Value


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Function RetornarSituacao() As String
On Error GoTo skdjskjd
Dim cSituacao As String

If opConcluida.Value = True Then
   cSituacao = "CONCLUIDO"
ElseIf opEncomendado.Value = True Then
        cSituacao = "ENCOMENDADO"
ElseIf opEmExecucao.Value = True Then
        cSituacao = "EXECUCAO"
ElseIf opEntregue.Value = True Then
        cSituacao = "ENTREGA"
End If
        
        

RetornarSituacao = cSituacao

Exit Function
skdjskjd:
MsgBox Err.Description

End Function

Private Sub cmdVisualizar_Click()
On Error GoTo skjdskdjk
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgEncomendas.DataSource
    With rstTmp
         If .AbsolutePosition > 0 Then
            frmEncomendaItem.nCodigoCliente = rstTmp.Fields("codcliente").Value
            frmEncomendaItem.cNomeCliente = rstTmp.Fields("cliente").Value
            frmEncomendaItem.nCodigoVenda = rstTmp.Fields("codigo").Value
            frmEncomendaItem.dDataVenda = rstTmp.Fields("DATA").Value
            Set frmEncomendaItem.rstTmpItens = dDao.GerarResultSet("select * from itensorc where codigo=" & rstTmp.Fields("codigo").Value)
            Set frmEncomendaItem.dDao = dDao
            frmEncomendaItem.Show 1
            InicializarUI_dbgEncomendas RetornarSituacao, dcFilial.BoundText, IIf(cSituacao = "EXECUCAO", True, False), dtMovimentoInicial.Value, dtMovimentoFinal.Value
         End If
    End With
    
Exit Sub
skjdskdjk:
MsgBox Err.Description
End Sub

Private Sub dcFilial_LostFocus()
cmdPesquisar_Click
End Sub

Private Sub dtMovimentoFinal_LostFocus()
cmdPesquisar_Click
End Sub

Private Sub dtMovimentoInicial_LostFocus()
cmdPesquisar_Click
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskjd

If Not bFormActive Then

    If Not InicializarUI() Then
        Unload Me
    End If
    
    dcFilial.SetFocus
    dcFilial.BoundText = Form1.lojaAtual.Recordset!Codigo
    dtMovimentoInicial.Value = date
    dtMovimentoFinal.Value = date
    
    InicializarUI_dbgEncomendas "ENCOMENDADO", Form1.lojaAtual.Recordset!Codigo, False, dtMovimentoInicial.Value, dtMovimentoFinal.Value
    
    bFormActive = True
    
End If

Exit Sub
skdjskjd:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
    dDao.AbrirConexaoUniversal True
 
End Sub


Function InicializarUI() As Boolean
On Error GoTo skdjsdkjs

If Not InicializarUI_CBFilial() Then Exit Function


InicializarUI = True

Exit Function
skdjsdkjs:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
    dDao.FechaConexaoUniversal , True
End Sub

Function InicializarUI_CBFilial() As Boolean
On Error GoTo skdjsdkjs

Set dcFilial.RowSource = dDao.GerarResultSet("select codigo, nome from lojas")
dcFilial.BoundColumn = "codigo"
dcFilial.ListField = "Nome"

InicializarUI_CBFilial = True

Exit Function
skdjsdkjs:
MsgBox Err.Description
End Function
Function InicializarUI_dbgEncomendas(cSituacao As String, nCodigoLoja As Integer, bEmExecucao As Boolean, dDataInicial As Date, dDataFinal As Date) As Boolean
On Error GoTo skdjsdkjs

Dim rstTmp As New ADODB.Recordset

Dim cStringSQL As String

Dim cStringSQLAdicional As String

If cSituacao = "EXECUCAO" Then
   cStringSQLAdicional = " and isnull(io.em_execucao_encomenda,0)=1 and isnull(io.encomenda_encerrada,0)=0 "
ElseIf cSituacao = "ENCOMENDADO" Or cSituacao = "CONCLUIDO" Then
      cStringSQLAdicional = " and isnull(io.situacaoencomenda,'')='" & cSituacao & "' and isnull(io.encomenda_encerrada,0)=0"
ElseIf cSituacao = "ENTREGA" Then
      cStringSQLAdicional = " and isnull(io.situacaoencomenda,'')='" & cSituacao & "' and isnull(io.encomenda_encerrada,0)=1"
End If
If dDataInicial <> CDate("01/01/01") Then
  cStringSQLAdicional = cStringSQLAdicional & " and do.data='" & Format(dDataInicial, "mm/dd/yy") & "' and do.data <='" & Format(dDataFinal, "mm/dd/yy") & "'"
End If
cStringSQL = "SELECT  distinct do.codcliente, lojas.nome NomeLoja, do.codigo,do.vendedor,do.data,do.cliente FROM DADOSORC do inner join lojas on lojas.codigo=do.loja INNER JOIN ITENSORC IO ON IO.CODIGO=DO.CODIGO WHERE  not IO.situacaoencomenda is null  and do.recebido='S'" & cStringSQLAdicional & IIf(nCodigoLoja > 0, " and do.loja=" & nCodigoLoja, "")

Set dbgEncomendas.DataSource = dDao.GerarResultSet(cStringSQL)

InicializarUI_dbgEncomendas = True

Exit Function
skdjsdkjs:
MsgBox Err.Description
End Function

Private Sub opConcluida_Click()
cmdPesquisar_Click
End Sub

Private Sub opEmExecucao_Click()
cmdPesquisar_Click
End Sub

Private Sub opEncomendado_Click()
cmdPesquisar_Click
End Sub

Private Sub opEntregue_Click()
cmdPesquisar_Click
End Sub
