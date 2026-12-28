VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmComissaoPorFaixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Comissão por Faixa"
   ClientHeight    =   5655
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7605
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5655
   ScaleWidth      =   7605
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Faturamento de Vendas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5415
      Left            =   90
      TabIndex        =   5
      Top             =   120
      Width           =   7440
      Begin Crystal.CrystalReport Visao 
         Left            =   3315
         Top             =   5055
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         ReportFileName  =   "ComissaoPorFaixa.rpt"
         PrintFileLinesPerPage=   60
      End
      Begin VB.CommandButton cmdImprimir 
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
         Height          =   405
         Left            =   150
         TabIndex        =   9
         Top             =   4935
         Width           =   1770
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
         Height          =   405
         Left            =   5445
         TabIndex        =   4
         Top             =   4950
         Width           =   1875
      End
      Begin VB.Frame Frame2 
         Caption         =   "Valores por Vendedor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4140
         Left            =   150
         TabIndex        =   8
         Top             =   780
         Width           =   7170
         Begin MSDataGridLib.DataGrid dbgComissao 
            Height          =   3780
            Left            =   165
            TabIndex        =   3
            Top             =   285
            Width           =   6945
            _ExtentX        =   12250
            _ExtentY        =   6668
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
            ColumnCount     =   4
            BeginProperty Column00 
               DataField       =   "Nome"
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
            BeginProperty Column01 
               DataField       =   "ValorVendido"
               Caption         =   "Valor Vendido"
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
            BeginProperty Column02 
               DataField       =   "PercentualComissao"
               Caption         =   "%Comissão"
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
            BeginProperty Column03 
               DataField       =   "ValorComissao"
               Caption         =   "Comissão"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   2910,047
               EndProperty
               BeginProperty Column01 
                  Alignment       =   1
                  ColumnWidth     =   1319,811
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   959,811
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   1124,787
               EndProperty
            EndProperty
         End
      End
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
         Height          =   345
         Left            =   4500
         TabIndex        =   2
         Top             =   405
         Width           =   1545
      End
      Begin MSMask.MaskEdBox mskDataInicial 
         Height          =   300
         Left            =   1155
         TabIndex        =   0
         Top             =   435
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDataFinal 
         Height          =   300
         Left            =   3315
         TabIndex        =   1
         Top             =   435
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   8
         Format          =   "dd/mm/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         Caption         =   "Data Final"
         Height          =   240
         Left            =   2385
         TabIndex        =   7
         Top             =   465
         Width           =   915
      End
      Begin VB.Label Label1 
         Caption         =   "Data Inicial"
         Height          =   240
         Left            =   225
         TabIndex        =   6
         Top             =   465
         Width           =   915
      End
   End
End
Attribute VB_Name = "frmComissaoPorFaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDao As New DAO_DinnamuS.conexao
Function ValidarDatas() As Boolean
On Error GoTo kajsdka
If Not IsDate(mskDataInicial) Then
   MsgBox "Informe uma data Inicial Válida", vbExclamation
   Exit Function
End If

If Not IsDate(mskDataFinal) Then
   MsgBox "Informe uma data Final Válida", vbExclamation
   Exit Function
End If

ValidarDatas = True

Exit Function
kajsdka:
MsgBox Err.Description
End Function

Private Sub cmdConsultar_Click()
On Error GoTo dksjk

If Not ValidarDatas Then Exit Sub

Set dbgComissao.DataSource = Faixa_ConsultarComissao(mskDataInicial, mskDataFinal)


Exit Sub
dksjk:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdImprimir_Click()
On Error GoTo skdjskj

If Not ValidarDatas Then Exit Sub


LogarRelatorio visao
visao.ParameterFields(0) = "dDataInicial;Date(" & Format(mskDataInicial, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
visao.ParameterFields(1) = "dDataFinal;Date(" & Format(mskDataFinal, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
visao.Action = 1



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Load()
Me.Enabled = dDao.AbrirConexaoUniversal(True)
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDao.FechaConexaoUniversal , True
End Sub

Function Faixa_ConsultarComissao(dDataInicial As Date, dDataFinal As Date) As ADODB.Recordset
On Error GoTo akjsdkajsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("CalcularComissaoPorFaixa '" & Format(dDataInicial, "mm/dd/yy") & "','" & Format(dDataFinal, "mm/dd/yy") & "'")

Set Faixa_ConsultarComissao = rstTmp

Exit Function
akjsdkajsk:
MsgBox Err.Description
End Function
