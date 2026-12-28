VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmNovaUnificacaoPesquisar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pesquisar Unificação"
   ClientHeight    =   8550
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12345
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   12345
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      Caption         =   "Ações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1050
      Left            =   4560
      TabIndex        =   16
      Top             =   7440
      Width           =   6720
      Begin VB.CommandButton cmdImprimir 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   3150
         Picture         =   "frmNovaUnificacaoPesquisar.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   240
         Width           =   1185
      End
      Begin VB.CommandButton cmdPesquisarPeriodo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Filtrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   285
         Picture         =   "frmNovaUnificacaoPesquisar.frx":028D
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   240
         Width           =   1320
      End
      Begin VB.CommandButton cmdSelecionar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Selecionar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   1800
         Picture         =   "frmNovaUnificacaoPesquisar.frx":0FE3
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   240
         Width           =   1185
      End
      Begin VB.CommandButton cmdFechar 
         BackColor       =   &H00FFFFFF&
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
         Height          =   675
         Left            =   4500
         Picture         =   "frmNovaUnificacaoPesquisar.frx":12F5
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   240
         Width           =   1185
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1050
      Left            =   45
      TabIndex        =   11
      Top             =   7425
      Width           =   4365
      Begin MSMask.MaskEdBox mskDataInicial 
         Height          =   300
         Left            =   510
         TabIndex        =   4
         Top             =   435
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   529
         _Version        =   393216
         Format          =   "dd/mm/yy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDataFinal 
         Height          =   300
         Left            =   2205
         TabIndex        =   5
         Top             =   420
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   529
         _Version        =   393216
         Format          =   "dd/mm/yy"
         PromptChar      =   "_"
      End
      Begin VB.Label Label1 
         Caption         =   "A"
         Height          =   285
         Left            =   1890
         TabIndex        =   13
         Top             =   450
         Width           =   1305
      End
      Begin VB.Label De 
         Caption         =   "De"
         Height          =   285
         Left            =   210
         TabIndex        =   12
         Top             =   465
         Width           =   1305
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Notas da Unificação Selecionada"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7275
      Left            =   4515
      TabIndex        =   10
      Top             =   75
      Width           =   7635
      Begin VB.Frame Frame4 
         Caption         =   "Forma de Pagamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   60
         TabIndex        =   15
         Top             =   5100
         Width           =   7455
         Begin MSDataGridLib.DataGrid dbgFormasPagto 
            Height          =   1635
            Left            =   60
            TabIndex        =   3
            Top             =   240
            Width           =   4605
            _ExtentX        =   8123
            _ExtentY        =   2884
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
               DataField       =   "grupoforma"
               Caption         =   "Forma"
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
                  ColumnWidth     =   2775,118
               EndProperty
               BeginProperty Column01 
                  Alignment       =   1
                  ColumnWidth     =   989,858
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Itens da Nota"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2685
         Left            =   60
         TabIndex        =   14
         Top             =   2385
         Width           =   7455
         Begin MSDataGridLib.DataGrid dbgItens 
            Height          =   2310
            Left            =   30
            TabIndex        =   2
            Top             =   270
            Width           =   7245
            _ExtentX        =   12779
            _ExtentY        =   4075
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
               DataField       =   "Descricao"
               Caption         =   "Produto"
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
               DataField       =   "Quantidade"
               Caption         =   "Qtd"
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
            BeginProperty Column02 
               DataField       =   "preco"
               Caption         =   "Preco"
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
            BeginProperty Column03 
               DataField       =   "descv"
               Caption         =   "Desc($)"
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
            BeginProperty Column04 
               DataField       =   "Total"
               Caption         =   "Total"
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
                  ColumnWidth     =   3135,118
               EndProperty
               BeginProperty Column01 
                  Alignment       =   1
                  ColumnWidth     =   599,811
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   750,047
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   1140,095
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnWidth     =   975,118
               EndProperty
            EndProperty
         End
      End
      Begin MSDataGridLib.DataGrid dbgNotasUnificadas 
         Height          =   1995
         Left            =   45
         TabIndex        =   1
         Top             =   300
         Width           =   7425
         _ExtentX        =   13097
         _ExtentY        =   3519
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   19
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
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   8
         BeginProperty Column00 
            DataField       =   "codigo"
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
            DataField       =   "codigocotacao"
            Caption         =   "Sequencia"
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
            DataField       =   "codigoorcamento"
            Caption         =   "Ind.Seq"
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
         BeginProperty Column04 
            DataField       =   "totalbruto"
            Caption         =   "SubTotal"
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
         BeginProperty Column05 
            DataField       =   "desconto"
            Caption         =   "Desc."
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
         BeginProperty Column06 
            DataField       =   "descatacado"
            Caption         =   "Desc. Atacado"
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
         BeginProperty Column07 
            DataField       =   "valor"
            Caption         =   "Total"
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
               ColumnWidth     =   1200,189
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   989,858
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   750,047
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1814,74
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               ColumnWidth     =   1110,047
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               ColumnWidth     =   1049,953
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1275,024
            EndProperty
            BeginProperty Column07 
               Alignment       =   1
               ColumnWidth     =   1065,26
            EndProperty
         EndProperty
      End
   End
   Begin MSDataGridLib.DataGrid dbgUnificacao 
      Height          =   7170
      Left            =   60
      TabIndex        =   0
      Top             =   45
      Width           =   4320
      _ExtentX        =   7620
      _ExtentY        =   12647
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "docgerado"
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
         DataField       =   "data"
         Caption         =   "Data"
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
         DataField       =   "desconto"
         Caption         =   "Desc.Unif"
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
            ColumnWidth     =   1379,906
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1214,929
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmNovaUnificacaoPesquisar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public vForm As String
Public cModoConsulta As String
Private rstTmp As New ADODB.Recordset
Public dDaoPesquisa As DAO_DinnamuS.conexao
Private bActiveForm As Boolean

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdImprimir_Click()
On Error GoTo sdjskj

Dim rsttmpUnificacao As New ADODB.Recordset
Set rsttmpUnificacao = dbgUnificacao.DataSource
With rsttmpUnificacao
     If .AbsolutePosition > 0 Then
     
        frmNovaUnificacao.ImprimeOrcamentoModoTexto 1, .Fields("docgerado").Value
                
     End If
End With


Exit Sub
sdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdPesquisarPeriodo_Click()
On Error GoTo sdjsk

If Not IsDate(mskDataInicial) Then
    MsgBox "Informe uma data valida ", vbExclamation
    mskDataInicial = date
    mskDataInicial.SetFocus
End If

If Not IsDate(mskDataFinal) Then
    MsgBox "Informe uma data valida ", vbExclamation
    mskDataFinal = date
    mskDataFinal.SetFocus
End If


Set rstTmp = dDaoPesquisa.GerarResultSet("select * from dadosunificacao where data >='" & Format(mskDataInicial, "mm/dd/yy") & "'  and data <='" & Format(mskDataFinal, "mm/dd/yy") & "' and feito='S'")

Set dbgUnificacao.DataSource = rstTmp

   dbgUnificacao_RowColChange 0, 0
   
   dbgNotasUnificadas_RowColChange 0, 0

Exit Sub

sdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdSelecionar_Click()
On Error GoTo sdjskj

Dim rsttmpUnificacao As New ADODB.Recordset
Set rsttmpUnificacao = dbgUnificacao.DataSource
With rsttmpUnificacao
     If .AbsolutePosition > 0 Then
        If vForm = "NFE" Then
            frmNotaFiscalEletronica.nCodigoNotaConsulta = .Fields("docgerado").Value
        Else
            frmNovaUnificacao.nConsultaUnificacaoExtorno = .Fields("docgerado").Value
        End If
        Unload Me
     End If
End With


Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Private Sub dbgNotasUnificadas_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdjsk

Dim rstTmpUnif As New ADODB.Recordset
Set rstTmpUnif = dbgNotasUnificadas.DataSource
If rstTmpUnif.State = 1 Then

If rstTmpUnif.AbsolutePosition > 0 Then
    Set dbgItens.DataSource = dDaoPesquisa.GerarResultSet("select * from itensorc where codigo=" & rstTmpUnif.Fields("codigo").Value)
    Set dbgFormasPagto.DataSource = dDaoPesquisa.GerarResultSet("select * from pagtoorc where codigo=" & rstTmpUnif.Fields("codigo").Value)
End If

End If
Exit Sub

sdjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgUnificacao_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdjsk

Dim rstTmpUnif As New ADODB.Recordset
Set rstTmpUnif = dbgUnificacao.DataSource
If rstTmpUnif.AbsolutePosition > 0 Then
    Set dbgNotasUnificadas.DataSource = dDaoPesquisa.GerarResultSet("select do.* from notasunificadas nu inner join dadosorc do on do.codigo=nu.nota where nu.docgerado=" & rstTmpUnif.Fields("docgerado").Value)
End If

Exit Sub

sdjsk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
On Error GoTo sdjsk
If Not bActiveForm Then
   bActiveForm = True
   
   mskDataInicial = date
   mskDataFinal = date
   
   cmdPesquisarPeriodo_Click
   
   If rstTmp.RecordCount > 0 Then
      dbgUnificacao.SetFocus
   Else
      mskDataInicial.SetFocus
   End If
   If cModoConsulta = "Extorno" Then
       cmdSelecionar.Visible = True
   Else
       cmdSelecionar.Visible = False
   End If
   
   
   dbgUnificacao_RowColChange 0, 0
   
   dbgNotasUnificadas_RowColChange 0, 0
End If

Exit Sub

sdjsk:
MsgBox Err.Description
End Sub

Private Sub MaskEdBox1_Change()

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
bActiveForm = False
End Sub

Private Sub mskDataFinal_Change()
mskDataFinal.Mask = "99/99/99"
End Sub

Private Sub mskDataInicial_GotFocus()
mskDataInicial.Mask = "99/99/99"
End Sub
