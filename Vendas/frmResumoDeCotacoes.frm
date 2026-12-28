VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmResumoCotacao 
   Caption         =   "Resumo de Documentos"
   ClientHeight    =   6000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9750
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   6000
   ScaleWidth      =   9750
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Height          =   975
      Left            =   5250
      TabIndex        =   11
      Top             =   4905
      Width           =   4455
      Begin VB.CommandButton cmdAtualizar 
         Caption         =   "&Atualizar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   1665
         TabIndex        =   14
         Top             =   240
         Visible         =   0   'False
         Width           =   1260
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
         Height          =   600
         Left            =   3075
         TabIndex        =   13
         Top             =   240
         Width           =   1260
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4710
      Left            =   45
      TabIndex        =   7
      Top             =   75
      Width           =   9645
      _ExtentX        =   17013
      _ExtentY        =   8308
      _Version        =   393216
      Style           =   1
      Tabs            =   5
      TabsPerRow      =   5
      TabHeight       =   520
      TabCaption(0)   =   "Resumo Geral"
      TabPicture(0)   =   "frmResumoDeCotacoes.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lstResumoGeral"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Cotações Pendentes"
      TabPicture(1)   =   "frmResumoDeCotacoes.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "dbgCotacoesPendentes"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "cmdImprimirPendentes"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Cotações Canceladas"
      TabPicture(2)   =   "frmResumoDeCotacoes.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "dbgCotacoesCanceladas"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Vendas Extornadas"
      TabPicture(3)   =   "frmResumoDeCotacoes.frx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "dbgVendasExtornadas"
      Tab(3).Control(1)=   "ImpressaoA4"
      Tab(3).ControlCount=   2
      TabCaption(4)   =   "Vendas Confirmadas"
      TabPicture(4)   =   "frmResumoDeCotacoes.frx":0070
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "dbgVendasEfetivadas"
      Tab(4).ControlCount=   1
      Begin VB.CommandButton cmdImprimirPendentes 
         Caption         =   "Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   -66795
         TabIndex        =   15
         Top             =   3975
         Width           =   1260
      End
      Begin VB.ListBox lstResumoGeral 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3900
         Left            =   60
         TabIndex        =   0
         Top             =   420
         Width           =   9390
      End
      Begin MSDataGridLib.DataGrid dbgCotacoesPendentes 
         Height          =   3510
         Left            =   -74985
         TabIndex        =   1
         Top             =   420
         Width           =   9450
         _ExtentX        =   16669
         _ExtentY        =   6191
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            DataField       =   "CodigoCotacao"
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
            DataField       =   "totalbruto"
            Caption         =   "Valor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Data"
            Caption         =   "Data"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1260,284
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1275,024
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   3314,835
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
            EndProperty
            BeginProperty Column04 
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgCotacoesCanceladas 
         Height          =   4155
         Left            =   -74910
         TabIndex        =   3
         Top             =   435
         Width           =   9450
         _ExtentX        =   16669
         _ExtentY        =   7329
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            DataField       =   "CodigoCotacao"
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
            DataField       =   "totalbruto"
            Caption         =   "Valor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Data"
            Caption         =   "Data"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1260,284
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1319,811
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   3240
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
            EndProperty
            BeginProperty Column04 
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgVendasExtornadas 
         Height          =   4065
         Left            =   -74925
         TabIndex        =   5
         Top             =   450
         Width           =   9450
         _ExtentX        =   16669
         _ExtentY        =   7170
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            DataField       =   "CodigoCotacao"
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
            DataField       =   "totalbruto"
            Caption         =   "Valor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Data"
            Caption         =   "Data"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1140,095
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1335,118
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   3899,906
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               ColumnWidth     =   1305,071
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1200,189
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgVendasEfetivadas 
         Height          =   4065
         Left            =   -74895
         TabIndex        =   8
         Top             =   450
         Width           =   9450
         _ExtentX        =   16669
         _ExtentY        =   7170
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            DataField       =   "CodigoCotacao"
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
            DataField       =   "totalbruto"
            Caption         =   "Valor"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Data"
            Caption         =   "Data"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1110,047
            EndProperty
            BeginProperty Column01 
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   3660,095
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               ColumnWidth     =   1319,811
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1289,764
            EndProperty
         EndProperty
      End
      Begin Crystal.CrystalReport ImpressaoA4 
         Left            =   -75000
         Top             =   0
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "resumodecotacoes.rpt"
         PrintFileLinesPerPage=   60
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Parâmetros  de Consulta OPCIONAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   960
      Left            =   30
      TabIndex        =   2
      Top             =   4905
      Width           =   5220
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "Consultar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4050
         TabIndex        =   12
         Top             =   405
         Width           =   1065
      End
      Begin MSMask.MaskEdBox mskDataInicial 
         Height          =   315
         Left            =   570
         TabIndex        =   9
         Top             =   420
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDataFinal 
         Height          =   315
         Left            =   2550
         TabIndex        =   10
         Top             =   435
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Caption         =   "Até:"
         Enabled         =   0   'False
         Height          =   270
         Left            =   2145
         TabIndex        =   6
         Top             =   480
         Width           =   1380
      End
      Begin VB.Label Label1 
         Caption         =   "De:"
         Height          =   270
         Left            =   165
         TabIndex        =   4
         Top             =   465
         Width           =   1380
      End
   End
End
Attribute VB_Name = "frmResumoCotacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private clDadosResumo As New Collection

Private Sub cmdAtualizar_Click()
InicializarUI
End Sub

Private Sub cmdConsultar_Click()
On Error GoTo skdjskjk


If Not IsDate(mskDataFinal) Then
   MsgBox "Informe uma data final valida"
   mskDataFinal.SetFocus
ElseIf Not IsDate(mskDataInicial) Then
   MsgBox "Informe uma data inicial valida"
   mskDataInicial.SetFocus
Else
    InicializarUI
End If


Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub dbgCotacoesEmAberto_Click()

End Sub

Private Sub cmdImprimirPendentes_Click()
On Error GoTo skdjskdjsk
LogarRelatorio ImpressaoA4

ImpressaoA4.ParameterFields(0) = "dtinicio;Date(" & Format(mskDataInicial, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
ImpressaoA4.ParameterFields(1) = "dtfinal;Date(" & Format(mskDataFinal, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
ImpressaoA4.ParameterFields(2) = "loja;" & Form1.lojaAtual.Recordset!Codigo & ";True"


ImpressaoA4.WindowShowPrintSetupBtn = True
ImpressaoA4.WindowState = crptMaximized
ImpressaoA4.Action = 1

Exit Sub
skdjskdjsk:
MsgBox Err.Description


End Sub

Private Sub Form_Activate()

On Error GoTo sdkjsk
mskDataInicial = date
mskDataFinal = date


If Not InicializarUI() Then
    MsgBox "Não foi possível inicializar a UI", vbInformation
    Unload Me
End If

Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Form_Load()
On Error GoTo sdkjsk

If Not AbrirConexaoUniversal(True) Then
    MsgBox "Não foi possível abrir a conexão com o banco de dados", vbExclamation
    Unload Me
End If


Exit Sub
sdkjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo skdjskdj

FechaConexaoUniversal , True


Exit Sub
skdjskdj:
MsgBox Err.Description
End Sub

Function InicializarUI() As Boolean
On Error GoTo sdjskj

If Not Preenche_lst_Resumo_Geral(False, mskDataInicial, mskDataFinal, Form1.lojaAtual.Recordset!Codigo) Then Exit Function

If Not Preenche_Grids() Then Exit Function

InicializarUI = True

Exit Function
sdjskj:
MsgBox Err.Description

End Function

Function Preenche_lst_Resumo_Geral(bConsultaGeral As Boolean, dDataInicial As Date, dDataFinal As Date, nLoja As Integer) As Boolean
On Error GoTo sdjskj
Dim clDadosNota As New Collection
Dim rstTmp As ADODB.Recordset

Set clDadosResumo = ResumoCotacoes_ResumoGeral(bConsultaGeral, dDataInicial, dDataFinal, nLoja)

Set clDadosNota = clDadosResumo("PrimeiraUltimaNota")

With clDadosNota
     If .Count > 0 Then
        lstResumoGeral.Clear
        EscreveNoResumoGeral "Resumo Geral de Cotações"
        EscreveNoResumoGeral "========================"
        If Not bConsultaGeral Then
            EscreveNoResumoGeral "De " & mskDataInicial & " A " & mskDataFinal
            EscreveNoResumoGeral ""
        End If
        
        EscreveNoResumoGeral "Primeira Cotação :" & clDadosNota("PrimeiraNota")
        EscreveNoResumoGeral "Ultima   Cotação :" & clDadosNota("UltimaNota")
        EscreveNoResumoGeral "Total de Cotações:" & IIf(clDadosNota("UltimaNota") = 0, 0, clDadosNota("UltimaNota") - clDadosNota("PrimeiraNota") + 1)
        EscreveNoResumoGeral "========================"
        
        
        Set rstTmp = clDadosResumo("CotacoesPendentes")
        EscreveNoResumoGeral "Cotacoes Pendentes   :" & rstTmp.RecordCount
        
        Set rstTmp = clDadosResumo("CotacoesCanceladas")
        EscreveNoResumoGeral "Cotacoes Canceladas  :" & rstTmp.RecordCount
        
        Set rstTmp = clDadosResumo("NotasCanceladas")
        EscreveNoResumoGeral "Notas Extornadas     :" & rstTmp.RecordCount
        
        Set rstTmp = clDadosResumo("NotasEfetivadas")
        EscreveNoResumoGeral "Notas Efetivadas     :" & rstTmp.RecordCount
        EscreveNoResumoGeral "========================"
        
        
     End If
End With

Preenche_lst_Resumo_Geral = True

Exit Function
sdjskj:
MsgBox Err.Description
Resume Next
End Function
Function Preenche_Grids() As Boolean
On Error GoTo sdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = clDadosResumo("CotacoesPendentes")

Set dbgCotacoesPendentes.DataSource = rstTmp
dbgCotacoesPendentes.Refresh


Set rstTmp = clDadosResumo("CotacoesCanceladas")

Set dbgCotacoesCanceladas.DataSource = rstTmp
dbgCotacoesCanceladas.Refresh



Set rstTmp = clDadosResumo("NotasCanceladas")

Set dbgVendasExtornadas.DataSource = rstTmp
dbgVendasExtornadas.Refresh



Set rstTmp = clDadosResumo("NotasEfetivadas")

Set dbgVendasEfetivadas.DataSource = rstTmp
dbgVendasEfetivadas.Refresh




Preenche_Grids = True

Exit Function
sdjskj:
MsgBox Err.Description

End Function

Sub EscreveNoResumoGeral(cTexto As String)
On Error GoTo DKFJDK

lstResumoGeral.AddItem cTexto



Exit Sub
DKFJDK:
MsgBox Err.Description
End Sub

