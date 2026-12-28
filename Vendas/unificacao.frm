VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form unificacao 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   -90
   ClientWidth     =   12000
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H0080FFFF&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtIndiceSequenciamento 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   11220
      TabIndex        =   46
      Top             =   90
      Width           =   540
   End
   Begin VB.TextBox txtSeq 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   10140
      TabIndex        =   45
      Top             =   90
      Width           =   1050
   End
   Begin VB.CommandButton cmdConsultar 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Consultar[P/Entrega]"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2490
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   81
      Top             =   8670
      Width           =   2040
   End
   Begin VB.Frame fraEntrega 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Uso Exclusivo Setor Entrega"
      Enabled         =   0   'False
      Height          =   1170
      Left            =   225
      TabIndex        =   73
      Top             =   6660
      Width           =   6870
      Begin VB.CommandButton cmdEntregarMercadoria 
         Caption         =   "Entregar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5655
         TabIndex        =   75
         Top             =   345
         Width           =   1140
      End
      Begin MSDataListLib.DataList dlRespEntrega 
         DataField       =   "SetorEntrega_Resp"
         DataSource      =   "datPrimaryRs"
         Height          =   300
         Left            =   3990
         TabIndex        =   74
         Top             =   720
         Width           =   2820
         _ExtentX        =   4974
         _ExtentY        =   529
         _Version        =   393216
      End
      Begin MSDataListLib.DataCombo dcConferente 
         DataField       =   "SetorEntrega_Conf"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   1815
         TabIndex        =   76
         Top             =   300
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         ListField       =   ""
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcEntregador 
         DataField       =   "SetorEntrega_Entregador"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   1815
         TabIndex        =   77
         Top             =   705
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         ListField       =   ""
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conferente"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   60
         TabIndex        =   80
         Top             =   330
         Width           =   930
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Entregador(Delivery)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   60
         TabIndex        =   79
         Top             =   720
         Width           =   1740
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Responsável Setor"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   4005
         TabIndex        =   78
         Top             =   405
         Width           =   1620
      End
   End
   Begin VB.TextBox np 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   11025
      TabIndex        =   72
      Top             =   540
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox cfazatualizacao 
      Height          =   360
      Left            =   6555
      Locked          =   -1  'True
      TabIndex        =   71
      Text            =   "S"
      Top             =   585
      Visible         =   0   'False
      Width           =   315
   End
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "unificacao.frx":0000
      Height          =   2520
      Left            =   1665
      TabIndex        =   36
      Top             =   1305
      Visible         =   0   'False
      Width           =   5475
      _ExtentX        =   9657
      _ExtentY        =   4445
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "nome"
         Caption         =   "Listagem de Clientes"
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
            ColumnWidth     =   4860,284
         EndProperty
      EndProperty
   End
   Begin VB.TextBox Text3 
      Height          =   360
      Left            =   2445
      Locked          =   -1  'True
      TabIndex        =   70
      Text            =   "U"
      Top             =   570
      Width           =   315
   End
   Begin VB.TextBox docgerado 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   1680
      TabIndex        =   69
      Top             =   570
      Width           =   750
   End
   Begin VB.CommandButton estorno 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Estorno"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   210
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   65
      Top             =   8670
      Width           =   1140
   End
   Begin VB.CommandButton reimprimir 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Re&imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   1350
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   64
      Top             =   8670
      Width           =   1140
   End
   Begin Crystal.CrystalReport carne 
      Left            =   5280
      Top             =   2640
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "carne.rpt"
      Destination     =   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox CPFCLIENTE 
      Height          =   315
      Left            =   10200
      TabIndex        =   63
      Top             =   975
      Width           =   1515
   End
   Begin MSComDlg.CommonDialog IMPRESSORA 
      Left            =   5205
      Top             =   2550
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox MaskEdBox3 
      DataField       =   "data"
      DataSource      =   "data7"
      Height          =   300
      Left            =   10200
      TabIndex        =   61
      Top             =   3840
      Visible         =   0   'False
      Width           =   1545
      _ExtentX        =   2725
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox vlinformado 
      Height          =   300
      Left            =   5820
      TabIndex        =   56
      Top             =   7995
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox codpg 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10260
      TabIndex        =   53
      Top             =   3825
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "unificacao.frx":0014
      Height          =   2520
      Left            =   7365
      TabIndex        =   49
      Top             =   3825
      Visible         =   0   'False
      Width           =   4365
      _ExtentX        =   7699
      _ExtentY        =   4445
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Opções de Pagamento                "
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
         DataField       =   "Descricao"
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
            ColumnWidth     =   824,882
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2954,835
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Cadastro Clientes - < F8 >"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7125
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   51
      Top             =   975
      Visible         =   0   'False
      Width           =   2370
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "unificacao.frx":0029
      Height          =   2145
      Left            =   255
      TabIndex        =   35
      Top             =   1680
      Width           =   11490
      _ExtentX        =   20267
      _ExtentY        =   3784
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   11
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
         DataField       =   "nomevendedor"
         Caption         =   "Vend."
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
         DataField       =   "descricao"
         Caption         =   "Produto"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   """R$ ""#,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "nomecor"
         Caption         =   "Cor"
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
         DataField       =   "codtam"
         Caption         =   "Tam"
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
         DataField       =   "unidade"
         Caption         =   "U.V."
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
         DataField       =   "quantidade"
         Caption         =   "QT"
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
      BeginProperty Column07 
         DataField       =   "preco"
         Caption         =   "Preço"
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
      BeginProperty Column08 
         DataField       =   "descp"
         Caption         =   "% Desc"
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
      BeginProperty Column09 
         DataField       =   "descv"
         Caption         =   "$ Desc."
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
      BeginProperty Column10 
         DataField       =   "total"
         Caption         =   "Total"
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
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   2849,953
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   840,189
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column08 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   870,236
         EndProperty
         BeginProperty Column09 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   810,142
         EndProperty
         BeginProperty Column10 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   915,024
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Novo - F2"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   7920
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   48
      Top             =   8655
      Width           =   1245
   End
   Begin VB.TextBox Cotacao 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   8025
      TabIndex        =   44
      Top             =   75
      Width           =   1470
   End
   Begin VB.TextBox TECLAENTER 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5130
      TabIndex        =   42
      Text            =   "S"
      Top             =   2505
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   5325
      Top             =   1980
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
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
   Begin MSDataListLib.DataCombo dbcombo3 
      Bindings        =   "unificacao.frx":003D
      DataField       =   "vendedor"
      DataSource      =   "datPrimaryRs"
      Height          =   315
      Left            =   4605
      TabIndex        =   41
      Top             =   2655
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "nome"
      Text            =   "DataCombo1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid2 
      Bindings        =   "unificacao.frx":0051
      Height          =   1200
      Left            =   240
      TabIndex        =   39
      Top             =   5460
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   2117
      _Version        =   393216
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "parcela"
         Caption         =   "Parcela"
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
         DataField       =   "Data"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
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
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2459,906
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2324,977
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid3 
      Bindings        =   "unificacao.frx":0065
      Height          =   1005
      Left            =   240
      TabIndex        =   38
      Top             =   4125
      Width           =   7140
      _ExtentX        =   12594
      _ExtentY        =   1773
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   15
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
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "codforma"
         Caption         =   "Cod"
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
         DataField       =   "grupoforma"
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
         DataField       =   "dias"
         Caption         =   "(+) Dias"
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
         DataField       =   "valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#,##0.00"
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
            Locked          =   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            ColumnWidth     =   3030,236
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1649,764
         EndProperty
      EndProperty
   End
   Begin VB.TextBox consultacliente 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5580
      TabIndex        =   31
      Top             =   2460
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   10425
      Top             =   2970
   End
   Begin VB.TextBox estoque 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2700
      TabIndex        =   30
      Top             =   3000
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.TextBox dbcombo1 
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2355
      TabIndex        =   29
      Top             =   975
      Width           =   4770
   End
   Begin VB.TextBox txtFields 
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   2
      Left            =   1680
      TabIndex        =   28
      Top             =   975
      Width           =   660
   End
   Begin VB.TextBox cPermiteDesconto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5130
      TabIndex        =   27
      Text            =   "Text1"
      Top             =   2445
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox Text2 
      DataField       =   "ENTREGA"
      DataSource      =   "datPrimaryrs"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2670
      TabIndex        =   26
      Text            =   "Text2"
      Top             =   2985
      Visible         =   0   'False
      Width           =   2580
   End
   Begin VB.CommandButton Command10 
      Caption         =   "<F9>- End.Entrega"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   840
      TabIndex        =   25
      Top             =   2970
      Visible         =   0   'False
      Width           =   1830
   End
   Begin VB.CommandButton Command5 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Left            =   7020
      Picture         =   "unificacao.frx":0079
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   5130
      Width           =   360
   End
   Begin VB.CommandButton Command2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7005
      Picture         =   "unificacao.frx":017B
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   3825
      Width           =   345
   End
   Begin MSMask.MaskEdBox Perdescnota 
      DataField       =   "percdesc"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10125
      TabIndex        =   17
      Top             =   5535
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codvendedor"
      DataSource      =   "datPrimaryRS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   3
      Left            =   5025
      TabIndex        =   6
      Top             =   2595
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Apagar - F4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   8820
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   6900
      Visible         =   0   'False
      Width           =   1245
   End
   Begin MSMask.MaskEdBox totalmov 
      Height          =   960
      Left            =   8415
      TabIndex        =   43
      Top             =   7635
      Width           =   3270
      _ExtentX        =   5768
      _ExtentY        =   1693
      _Version        =   393216
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Gravar - F3"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   9150
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8655
      Width           =   1245
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10410
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   8640
      Width           =   1245
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigoorcamento"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   5
      Left            =   525
      TabIndex        =   1
      Top             =   2970
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      DataField       =   "data"
      DataSource      =   "datPrimaryrs"
      Height          =   330
      Left            =   2745
      TabIndex        =   3
      Top             =   105
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   582
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   "dd/mm/yyyy"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "hora"
      DataSource      =   "datPrimaryrs"
      Height          =   345
      Left            =   4800
      TabIndex        =   10
      Top             =   90
      Width           =   720
      _ExtentX        =   1270
      _ExtentY        =   609
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   "hh:mm"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox DescNota 
      DataField       =   "desconto"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10140
      TabIndex        =   18
      Top             =   5970
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox totalbruto 
      DataField       =   "totalbruto"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   10095
      TabIndex        =   20
      Top             =   5085
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.TextBox DescC 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5400
      TabIndex        =   32
      Text            =   "Text3"
      Top             =   2985
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.TextBox DescD 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5445
      TabIndex        =   33
      Text            =   "Text3"
      Top             =   2715
      Visible         =   0   'False
      Width           =   600
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   345
      Left            =   6015
      Top             =   2295
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from itensorc where codigo is null"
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
   Begin MSAdodcLib.Adodc data10 
      Height          =   330
      Left            =   3090
      Top             =   4770
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from cadproduto where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc data4 
      Height          =   330
      Left            =   3960
      Top             =   2910
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from clientes where codigo = null order by nome "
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   4950
      Top             =   2745
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from dadosorc where codigo=null"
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
   Begin VB.TextBox txtFields 
      DataField       =   "codigo"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   0
      Left            =   5025
      TabIndex        =   37
      Top             =   2730
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   345
      Left            =   4260
      Top             =   3420
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from pagtoorc where codigo is null"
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
   Begin MSAdodcLib.Adodc data7 
      Height          =   345
      Left            =   3375
      Top             =   3465
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from parcorc where codigo is null"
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
   Begin VB.TextBox chaveidprod 
      DataField       =   "Codigo"
      DataSource      =   "data10"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4155
      TabIndex        =   40
      Top             =   2445
      Visible         =   0   'False
      Width           =   900
   End
   Begin MSAdodcLib.Adodc data3 
      Height          =   330
      Left            =   4605
      Top             =   1740
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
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
      RecordSource    =   "select * from vendedor order by nome"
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
   Begin MSAdodcLib.Adodc tabela 
      Height          =   360
      Left            =   3060
      Top             =   1875
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from itensorc where codigo=null"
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
   Begin MSAdodcLib.Adodc dadosorc 
      Height          =   345
      Left            =   4740
      Top             =   2595
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from dadosorc where codigo=null"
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
   Begin MSAdodcLib.Adodc data11 
      Height          =   345
      Left            =   4470
      Top             =   2610
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from [TiposdePagamentos] WHERE CODIGO=NULL"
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
   Begin MSAdodcLib.Adodc DadosMov 
      Height          =   360
      Left            =   5460
      Top             =   2580
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from dadosmoviEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc ItensMoviEstoque 
      Height          =   360
      Left            =   5175
      Top             =   2610
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from ItensMovEstoque where codigo=null"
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
   Begin MSAdodcLib.Adodc data6 
      Height          =   360
      Left            =   2235
      Top             =   3000
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from caixa where codigo=null"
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
   Begin MSAdodcLib.Adodc cheques 
      Height          =   360
      Left            =   5040
      Top             =   2715
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from cheques where chaveid=null"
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
   Begin MSAdodcLib.Adodc historico 
      Height          =   360
      Left            =   5460
      Top             =   2925
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from moviSituCH where chaveunica=null"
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
   Begin MSAdodcLib.Adodc Cartoes 
      Height          =   390
      Left            =   5130
      Top             =   2835
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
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
      RecordSource    =   "select * from cartoes"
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
   Begin MSAdodcLib.Adodc DadosCartao 
      Height          =   435
      Left            =   4875
      Top             =   2670
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   767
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
      RecordSource    =   "select * from VendaCartao where idunico=null"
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
   Begin MSAdodcLib.Adodc dtParcelas 
      Height          =   330
      Left            =   2460
      Top             =   3060
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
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
      RecordSource    =   "select * from ParcVendaCartao where CodigoId=null"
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
   Begin MSAdodcLib.Adodc feriados 
      Height          =   345
      Left            =   5220
      Top             =   2805
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from feriados dataferiado=null"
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
   Begin MSAdodcLib.Adodc tabparcelas 
      Height          =   345
      Left            =   6210
      Top             =   2280
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from TabParcPagto where idunico=null"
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
   Begin MSMask.MaskEdBox vlAreceber 
      Height          =   300
      Left            =   5805
      TabIndex        =   57
      Top             =   8310
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   529
      _Version        =   393216
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   7995
      Top             =   1800
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from TabeladePreco"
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
   Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
      Bindings        =   "unificacao.frx":027D
      Height          =   315
      Left            =   9795
      TabIndex        =   58
      Top             =   1365
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   8070
      TabIndex        =   60
      Top             =   2025
      Visible         =   0   'False
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc baixarec 
      Height          =   360
      Left            =   4170
      Top             =   2955
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from baixarec where codigo=null"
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   360
      Left            =   5640
      Top             =   2565
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from abrircaixa where codigo=null"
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
   Begin MSAdodcLib.Adodc aliquotas 
      Height          =   345
      Left            =   6465
      Top             =   1935
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from Aliquotas"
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
   Begin VB.CommandButton Command8 
      Caption         =   "<F7>- Lista formas de Pgto "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   255
      TabIndex        =   15
      Top             =   7830
      Width           =   2580
   End
   Begin MSAdodcLib.Adodc CANCELAMENTO 
      Height          =   360
      Left            =   4350
      Top             =   2835
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from CANCELAMENTO where codigo=null"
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
   Begin VB.TextBox naofaz 
      Height          =   360
      Left            =   4635
      TabIndex        =   66
      Text            =   "Text3"
      Top             =   2265
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigovenda"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   4
      Left            =   6825
      TabIndex        =   52
      Top             =   2790
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.TextBox txtFields 
      DataField       =   "codigocotacao"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   1
      Left            =   6090
      TabIndex        =   50
      Top             =   3045
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSAdodcLib.Adodc notaunificadas 
      Height          =   435
      Left            =   2430
      Top             =   1905
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   767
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
      RecordSource    =   "select * from notasunificadas  where idunico=null"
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
   Begin MSAdodcLib.Adodc dadosunificacao 
      Height          =   435
      Left            =   4560
      Top             =   1995
      Visible         =   0   'False
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   767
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
      RecordSource    =   "select * from dadosunificacao  where docgerado=null"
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
   Begin MSAdodcLib.Adodc dadospgunif 
      Height          =   345
      Left            =   1380
      Top             =   3210
      Width           =   1710
      _ExtentX        =   3016
      _ExtentY        =   609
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
      RecordSource    =   "select * from pagtounif where codigo is null"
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
   Begin MSAdodcLib.Adodc AdoCaixas 
      Height          =   330
      Left            =   840
      Top             =   2520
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
      RecordSource    =   "select * from caixa where 1>2"
      Caption         =   "AdoCaixas"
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   360
      Left            =   2325
      Top             =   3480
      Visible         =   0   'False
      Width           =   1725
      _ExtentX        =   3043
      _ExtentY        =   635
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
      RecordSource    =   "select * from ARECEBER where codigo=null"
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
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Seq"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   9615
      TabIndex        =   82
      Top             =   120
      Width           =   630
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "DOC Gerado"
      Height          =   255
      Index           =   6
      Left            =   255
      TabIndex        =   68
      Top             =   615
      Width           =   1815
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Unificaçao"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   435
      Left            =   195
      TabIndex        =   67
      Top             =   45
      Width           =   1815
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "CPF"
      Height          =   255
      Index           =   3
      Left            =   9690
      TabIndex        =   62
      Top             =   1005
      Width           =   1350
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Tabela de Preço"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   7710
      TabIndex        =   59
      Top             =   1365
      Width           =   2085
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Saldo A Receber"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   4185
      TabIndex        =   55
      Top             =   8340
      Width           =   1620
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Valor Informado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   4200
      TabIndex        =   54
      Top             =   8025
      Width           =   1620
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   " <F12>  - Ler Cotação"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   5520
      TabIndex        =   47
      Top             =   105
      Width           =   2355
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   15
      Top             =   8670
      Width           =   12345
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   9075
      Left            =   11775
      Top             =   495
      Width           =   690
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8445
      Left            =   -840
      Top             =   510
      Width           =   1035
   End
   Begin VB.Label tipodocumento 
      BackStyle       =   0  'Transparent
      Caption         =   "Orçamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   420
      Left            =   1485
      TabIndex        =   34
      Top             =   2730
      Visible         =   0   'False
      Width           =   1995
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackColor       =   &H80000007&
      Caption         =   "Descrição das Parcelas"
      ForeColor       =   &H0000FFFF&
      Height          =   345
      Left            =   240
      TabIndex        =   22
      Top             =   5130
      Width           =   7140
   End
   Begin VB.Label Label6 
      BackColor       =   &H00000000&
      Caption         =   "Total Bruto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8760
      TabIndex        =   21
      Top             =   5100
      Width           =   2175
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      Caption         =   "Vlr. Desconto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8580
      TabIndex        =   19
      Top             =   5985
      Width           =   2175
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      Caption         =   "<F6> % Desconto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8025
      TabIndex        =   16
      Top             =   5550
      Width           =   2520
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Itens Escolhidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   345
      Left            =   255
      TabIndex        =   14
      Top             =   1380
      Width           =   3255
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente - <F10>"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   240
      TabIndex        =   12
      Top             =   1020
      Width           =   1380
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Hora:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   240
      Index           =   2
      Left            =   4155
      TabIndex        =   11
      Top             =   135
      Width           =   510
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
      Height          =   255
      Index           =   4
      Left            =   1065
      TabIndex        =   8
      Top             =   2670
      Visible         =   0   'False
      Width           =   1125
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "TOTAL GERAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   270
      Left            =   8415
      TabIndex        =   4
      Top             =   7365
      Width           =   3240
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   240
      Index           =   1
      Left            =   2130
      TabIndex        =   2
      Top             =   150
      Width           =   495
   End
   Begin VB.Label lblLabels 
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
      Height          =   255
      Index           =   0
      Left            =   3360
      TabIndex        =   0
      Top             =   585
      Visible         =   0   'False
      Width           =   1815
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   630
      Left            =   -210
      Top             =   -105
      Width           =   12345
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H80000012&
      Caption         =   "Forma de Pagamento"
      ForeColor       =   &H0000FFFF&
      Height          =   300
      Left            =   255
      TabIndex        =   13
      Top             =   3825
      Width           =   7125
   End
End
Attribute VB_Name = "unificacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private nIndiceSequenciamentoPadrao As Integer
Private bCancelaBloqueio As Boolean
Private clDadosCliente As Collection
Private dDaoDinnamus As New DAO_DinnamuS.conexao
Public dPrimeiroVencimento As Date
Public nParcelasAReceber As Integer
Private nFilialVenda As Integer
Private saidagrade As Integer
Private GeraPrimeiro As Integer
Private GeraSegundo As Integer
Private naoletecla As Integer
Private NumRegSele As Integer
Public lFazLeitura  As Integer
Public vVaritCotacao As Variant
Public vInicioVenda As Boolean
Public vCodigoControleCX  As String 'Codigo de controle para a identificação dos lançamentos no caixa
Private ccControleConcorrencia As New FUNCOES_EXTRAS.Ctrl_Concorrencia
 
Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                    Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub chaveidprod_Change()
On Error GoTo erkjek
    If Not Form1.lojaAtual.Recordset!ConsultarTodasLojas Then
        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!ChaveUnica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
    Else
        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!ChaveUnica
    End If
    tabeladegrades.Refresh
    gradedeprodutos.Columns(0).Visible = False
    gradedeprodutos.Columns(1).Visible = False
    gradedeprodutos.Columns(2).Visible = False
    gradedeprodutos.Columns(3).Visible = False
    gradedeprodutos.Columns(4).Width = 1200
    gradedeprodutos.Columns(5).Width = 1000
    gradedeprodutos.Columns(6).Width = 1200
    gradedeprodutos.Columns(7).Width = 1200
    gradedeprodutos.Columns(6).NumberFormat = "0.00 "
    gradedeprodutos.Columns(6).Alignment = dbgRight
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

 

Private Sub cmdConsultar_Click()
On Error GoTo eorirk
       nRet = InputBox("Digite o numero da Unificação ", "Consultar Unificação")
       
        If Len(Trim(nRet)) > 0 Then
           nRet = CStr(Val(nRet))
           data1.RecordSource = "select * from Itensorc where docgerado=" & Val(nRet) & "  ORDER BY IDUNICO"
           data1.Refresh
           
           
           If data1.Recordset.RecordCount > 0 Then
              dadosunificacao.RecordSource = "select * from dadosunificacao where docgerado=" & Val(nRet)
              dadosunificacao.Refresh
              docgerado = nRet
              cfazatualizacao = "N"
              
              datPrimaryRs.RecordSource = "select * from dadosorc where CODIGO=" & dadosunificacao.Recordset!notaprincipal & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
              datPrimaryRs.Refresh
                         
              data7.RecordSource = "select * from parcorc where codigo=" & dadosunificacao.Recordset!notaprincipal & "  ORDER BY IDUNICO"
              data7.Refresh
              
              data5.RecordSource = "select * from pagtoorc where codigo=" & dadosunificacao.Recordset!notaprincipal & "  ORDER BY IDUNICO"
              data5.Refresh
            
              If Not IsNull(datPrimaryRs.Recordset!SetorEntrega_Resp) Then
                 cmdEntregarMercadoria.Caption = "ENTREGUE"
              Else
                 cmdEntregarMercadoria.Caption = "Entregar"
              End If
              
              
           Else
              MsgBox "Informação digitada não foi encontrada", vbInformation
           End If
        End If
        
        
   
   Exit Sub
eorirk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub cmdEntregarMercadoria_Click()
On Error GoTo DKFJDKJ



If cmdEntregarMercadoria.Caption = "ENTREGUE" Then
   MsgBox "UNIFICAÇÃO já foi entregue", vbInformation
   Exit Sub
End If

If Not IsNumeric(dcConferente.BoundText) Then
   MsgBox "Informe um conferente para realizar esta operação", vbInformation
   Exit Sub
End If

dlRespEntrega.BoundText = CodUsuario


If Len(Trim(dlRespEntrega)) = 0 Then
   MsgBox "Não existe um resp. pela entrega definido", vbInformation
   Exit Sub
End If
With datPrimaryRs.Recordset
    If .AbsolutePosition > 0 Then
       If MsgBox("Confirma a Entrega da Unificação " & docgerado & " ?", vbInformation + vbYesNo) = vbYes Then
          If ProcessarEntregaUnificacao(docgerado, dlRespEntrega.BoundText, dcConferente.BoundText, IIf(Not IsNumeric(dcEntregador.BoundText), 0, dcEntregador.BoundText)) Then
             MsgBox "Procedimento de entrega realizado com sucesso !!!", vbInformation
             cmdEntregarMercadoria.Caption = "ENTREGUE"
          Else
             MsgBox "Não foi possivel realizar o procedimento solicitado!!!", vbInformation
          End If
       End If
    End If
End With

Exit Sub
DKFJDKJ:
MsgBox Err.Description
End Sub
Function ProcessarEntregaUnificacao(nCodigoOrcEntregue As Double, nCodigoResp As Integer, nCodigoConf As Integer, nCodigoEntregador As Integer)
On Error GoTo KFJDKJ

ProcessarEntregaUnificacao = dDaoDinnamus.ExecutaSQL("update dadosorc set setorEntrega_conf=" & nCodigoConf & ",setorEntrega_resp=" & nCodigoResp & ",setorEntrega_Entregador=" & nCodigoEntregador & " where codigo in (select distinct codigo from itensorc where docgerado='" & nCodigoOrcEntregue & "')")


Exit Function
KFJDKJ:
MsgBox Err.Description


End Function

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

 

Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
   With data11.Recordset
         
        data11.Recordset.MoveFirst
        data11.Recordset.Find ("codigo='" & codpg & "'")
        If Not .EOF Then
           grdDataGrid.SetFocus
           SendKeys "{enter}"
           
        Else
           MsgBox "Codigo não encontrado"
        End If
   End With
End If
Exit Sub
sshsh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub codpg_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjkdfkjdf
If KeyCode = 27 Then
    grdDataGrid.Visible = False
    dbgrid1.SetFocus
    codpg.Visible = False
    Exit Sub
End If
If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
   If data11.Recordset.RecordCount > 0 Then
      data11.Recordset.MoveFirst
   End If
   grdDataGrid.SetFocus
End If


Exit Sub
skjkdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()
Command9_Click

End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub Command11_Click()
        With datPrimaryRs.Recordset
        If .RecordCount > 0 Then
           If Not .BOF Then
            If .AbsolutePosition + 1 > 0 Then
                 cFeito = !Feito
              Else
                 cFeito = "S"
              End If
           If cFeito = "N" Then
              MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
           Else
           If .AbsolutePosition + 1 <> 1 Then
           .MovePrevious
           End If
           End If
           Else
              .MoveFirst
           End If
        End If
        End With
End Sub

Private Sub Command11_KeyUp(KeyCode As Integer, Shift As Integer)
 If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

Private Sub Command12_Click()
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 Then
                    If !Feito = "N" Then
                       MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
                    Else
                      .MoveFirst
                    End If
                 End If
            End With
End Sub

Private Sub Command12_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command13_Click()
With datPrimaryRs.Recordset
                 If .RecordCount > 0 Then
                    If !Feito = "N" Then
                       MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
                    Else
                      .MoveLast
                    End If
                 End If
            End With

End Sub

Private Sub Command13_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command14_Click()
 With datPrimaryRs.Recordset
        If .RecordCount > 0 Then
           If Not .EOF Then
              If .AbsolutePosition + 1 > 0 Then
                 cFeito = !Feito
              Else
                 cFeito = "S"
              End If
              
           If cFeito = "N" Then
              MsgBox "Termine a sua nota antes de efetuar a movimentação", vbCritical, "Orçamento"
           Else
            If .RecordCount <> .AbsolutePosition + 1 Then
             .MoveNext
             End If
           End If
           Else
              .MoveLast
           End If
        End If
        End With
End Sub

Private Sub Command14_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command2_Click()
On Error GoTo sjksjkd
             If data5.Recordset.AbsolutePosition > 0 Then
                
                
                With data7.Recordset
                     If data7.Recordset.AbsolutePosition > 0 Then
                     .MoveFirst
                     While Not .EOF
                     If !controle = data5.Recordset!controle Then
                        If data7.Recordset!destino = "Cheques Recebidos" Then
                          ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & txtFields(0) & "U-" & data5.Recordset.Fields("controle").Value & "'"
                          ChequesOrc.datPrimaryRs.Refresh
                          If ChequesOrc.datPrimaryRs.Recordset.RecordCount > 0 Then
                           
                             ChequesOrc.datPrimaryRs.Recordset.MoveFirst
                             While Not ChequesOrc.datPrimaryRs.Recordset.EOF
                                   ChequesOrc.datPrimaryRs.Recordset.Delete
                                   ChequesOrc.datPrimaryRs.Recordset.MoveNext
                             Wend
                          End If
                        End If
                        .Delete
                     End If
                     .MoveNext
                     Wend
                     
                     If .RecordCount > 0 Then
                        .MoveFirst
                     End If
                     End If
                End With
                data5.Recordset.Delete
                data5.Recordset.MoveNext
                
             End If
             Exit Sub
sjksjkd:
             MsgBox Err.Description
            Resume Next
         
             
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub Command3_Click()
On Error GoTo skjsjksd
          
              
                  
                  
                  
                  
                  
                  With data1.Recordset
                        If Len(!Idunico) > 0 Then
                          .Delete
                          
                          
                             data1.Refresh

                             If .RecordCount = 0 Then
                                .AddNew
                            
                                !Codigo = Val(txtFields(0))
                                .Update
                                data1.Refresh
                                
                             End If
                      
                        End If
                     ' If .RecordCount = 0 Then
                     '     .AddNew
                     '     !Codigo = txtFields(0)
                     '     .Update
                     '     Data1.Refresh
                     '     .MoveFirst
                     ' End If
                     ' End If
                  End With
               
          
                    totalmov = 0
                    totalbruto = 0
                    tabela.Refresh
                    With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                         
                         totalbruto = totalmov
                         
                         
                         End If
                     End With
            Exit Sub
skjsjksd:
            MsgBox Err.Description
        
            Resume Next
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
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

 

Private Sub Command4_Click()
        If tipodocumento = "Orçamento" Then
          Cotacao.SetFocus
          Cotacao.SelStart = 0
          Cotacao.SelLength = Len(Cotacao)
        End If
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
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

Private Sub Command5_Click()
            If data7.Recordset.AbsolutePosition + 1 > 0 Then
                data7.Recordset.Delete
                data7.Recordset.MoveNext
             End If
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub Command6_Click()
        MonthView1.Visible = True
        MonthView1.SetFocus
End Sub

Private Sub Command7_Click()
            cadclientes.Show 1
End Sub

Private Sub Command8_Click()
On Error GoTo Erro
If CCur(totalmov) > 0 Then
        If dbcombo1 = "** Consumidor **" Then
               data11.RecordSource = "select * from [TiposdePagamentos] where UPPER(DESCRICAO)='AVISTA' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
        Else
                data11.RecordSource = "select * from [TiposdePagamentos] where destino<>'Contas a Pagar' and destino<>'Cheques Emitidos' AND destino<>'Pagto Cartao' AND destino<>'Saida Caixa' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
        End If
        data11.Refresh
        grdDataGrid.Visible = True
        codpg.Visible = True
        codpg.SetFocus
Else
        MsgBox "Nao existe nenhum produto faturado !!!", vbCritical, "Orçamento"
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command9_Click()
            naofaz = "S"
            cadclientes.codconsulta = txtFields(2)
            cadclientes.Show 1
End Sub

Private Sub Command9_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub
Private Function AtualizaGridItensorc(nDocgerado As Double) As Boolean
On Error GoTo fdkfkdjk

  data1.RecordSource = "select * from Itensorc where docgerado=" & nDocgerado & "  ORDER BY IDUNICO"
  data1.Refresh
  
  AtualizaGridItensorc = True
  
Exit Function
fdkfkdjk:
MsgBox Err.Description
End Function
Private Sub Cotacao_KeyPress(KeyAscii As Integer)
On Error GoTo errork
If KeyAscii = 13 Then
    vInicioVenda = True
    If Len(Trim(Cotacao)) = 0 Then
        ConsultaOrc.opcao = "U"
        ConsultaOrc.Show 1
        Exit Sub
    End If
    
   
   datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Cotacao)
   datPrimaryRs.Refresh
   
   
   With datPrimaryRs.Recordset
        
        If .RecordCount = 0 Then
           Cotacao = ""
           txtSeq = ""
           MsgBox "Cotação não cadastrada !!!!!"
           Cotacao = ""
        Else
           If datPrimaryRs.Recordset!loja = Form1.lojaAtual.Recordset!Codigo Then
              np = !Codigo
           End If
           If IIf(IsNull(!totalbruto), 0, !totalbruto) <= 0 Or IsNull(!Feito) Then
              MsgBox "Não é possível incluir este doc. Favor verificar a Cotação", vbInformation
              AtualizaGridItensorc (Val(docgerado))
              Exit Sub
           End If
           If !Feito = "U" And !recebido = "S" Then
              MsgBox "A nota informada " & vbCrLf & " JA FAZ PARTE DE UM UNIFICAÇÃO" & vbCrLf & " E NÃO PODE SE DIGITADA NOVAMENTE!!!!", vbInformation, "UNIFICAÇÃO"
              datPrimaryRs.RecordSource = "select * from dadosorc where 1>2"
              datPrimaryRs.Refresh
              AtualizaGridItensorc (Val(docgerado))
              Exit Sub
           End If
           If !Feito <> "U" And !recebido = "S" Then
              MsgBox "A nota informada " & vbCrLf & " JA ESTA EFETIVADA" & vbCrLf & " E NÃO PODE SE DIGITADA NOVAMENTE!!!!", vbInformation, "UNIFICAÇÃO"
              datPrimaryRs.RecordSource = "select * from dadosorc where 1>2"
              datPrimaryRs.Refresh
              AtualizaGridItensorc (Val(docgerado))
              Exit Sub
           End If
           Dim cMensagemConcorrencia As String
           cMensagemConcorrencia = ccControleConcorrencia.Concorrencia_VerificarNotaBloqueada(!Codigo)
           If Len(Trim(cMensagemConcorrencia)) > 0 Then
              MsgBox "Não foi possível obter acesso exclusivo a nota" & vbCrLf & vbCrLf & cMensagemConcorrencia, vbExclamation
              AtualizaGridItensorc (Val(docgerado))
              Exit Sub
           End If
           
           
            data1.RecordSource = "select * from Itensorc where codigo=" & !Codigo & "  ORDER BY IDUNICO"
            data1.Refresh
            If data1.Recordset.RecordCount > 0 Then
               data1.Recordset.MoveFirst
               While Not data1.Recordset.EOF
                    data1.Recordset!docgerado = docgerado
                    data1.Recordset!Vendedor = datPrimaryRs.Recordset!CODVENDEDOR
                    data1.Recordset!nomevendedor = datPrimaryRs.Recordset!Vendedor
                    data1.Recordset.Update
                    data1.Recordset.MoveNext
               Wend
            End If
            
            AtualizaGridItensorc (Val(docgerado))
            
            notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(docgerado) '& " and nota=" & datPrimaryRS.Recordset!codigo
            notaunificadas.Refresh
            
            If notaunificadas.Recordset.RecordCount > 0 Then
               With notaunificadas.Recordset
                    .MoveFirst
                    .Find ("nota=" & datPrimaryRs.Recordset!Codigo)
                    If Not .EOF Then
                      MsgBox "Nota ja esta presente nesta unificação", vbInformation
                      Exit Sub
                    End If
               End With
            End If
            
            notaunificadas.Refresh
           ' If Not ccControleConcorrencia.Concorrencia_BloquearNota(datPrimaryRs.Recordset!Codigo, IIf(notaunificadas.Recordset.RecordCount = 0, False, True)) Then
           '    MsgBox "Não foi possível bloquear o acesso a nota" & vbCrLf & vbCrLf & ccControleConcorrencia.Concorrencia_VerificarNotaBloqueada(datPrimaryRs.Recordset!Codigo), vbInformation
           '    AtualizaGridItensorc (Val(docgerado))
           '    Exit Sub
           ' End If
            'bCancelaBloqueio = True
            
            With notaunificadas.Recordset
                    .AddNew
                    !docgerado = docgerado
                    !nota = datPrimaryRs.Recordset!Codigo
                    !Vendedor = datPrimaryRs.Recordset!CODVENDEDOR
                    .Update
            End With
            
             tabela.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
             tabela.Refresh
             totalmov = 0
             With tabela.Recordset
                 If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                  .MoveFirst
                  While Not .EOF
                        totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                        .MoveNext
                  Wend
                 totalbruto = totalmov
                  End If
             End With
          End If
   End With
   Cotacao = ""
   Cotacao.SetFocus
End If
Exit Sub
errork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Cotacao_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

End Sub

Private Sub Data9_Reposition()
 'GRADEPRODUTOS.RecordSource = "select * from itensgradeproduto where codigo='" & Data9.Recordset!Codigo & "'"
 '              GRADEPRODUTOS.Refresh
End Sub

Private Sub datPrimaryRs_Reposition()
            Exit Sub
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
               
                    
                 

               
               data7.RecordSource = "select * from parcunif where codigo='" & txtFields(0) & "'"
               data7.Refresh
               
               data5.RecordSource = "select * from pagtoorc where codigo='" & txtFields(0) & "'"
               data5.Refresh
               With data1.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       totalmov = 0
                       While Not .EOF
                                
                             totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                             .MoveNext
                       Wend
                       
                       If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                         If Len(Trim(DescNota)) = 0 Then
                           
                               DescNota = 0
                          
                         End If
                         totalmov = totalmov - DescNota
                       End If
                   Else
                        totalmov = 0
                   End If
               End With
               
            End If
Exit Sub
errobusca:
MsgBox Err.Description
Resume Next
End Sub

 

Private Sub cpfcliente_KeyPress(KeyAscii As Integer)
On Error GoTo skjdaskjd
        If KeyAscii = 13 Then
           data4.RecordSource = "SELECT * FROM CLIENTES WHERE CPF='" & Trim(CPFCLIENTE) & "' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
           data4.Refresh
           With data4.Recordset
                If .RecordCount = 0 Then
                    MsgBox "CPF não cadastrado !!!!!!", vbInformation
                    CPFCLIENTE = ""
                Else
                    txtFields(2) = !Codigo
                    dbcombo1 = !nome
                    txtFields(2).SetFocus
                    SendKeys "{ENTER}"
                End If
           End With
        End If
Exit Sub
skjdaskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo1_GotFocus()

            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
               If Len(Trim(txtFields(3))) = 0 Then
                  'MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
                 ' txtFields(3).SetFocus
               End If
            End If
            dbcombo1.SelStart = 0
            dbcombo1.SelLength = Len(dbcombo1)

   
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
          On Error GoTo errobusca
            If KeyAscii = 13 Then
               If dbcombo1 <> "** Consumidor **" And Len(dbcombo1) > 0 Then
                  If data4.Recordset.AbsolutePosition > 0 Then
                     dbgrid1.Refresh
                     dbgrid1.SetFocus
                     dbcombo1 = data4.Recordset!nome
                     
                     txtFields(2) = data4.Recordset!Codigo
                     If Day(date) = Day(data4.Recordset!NASC) And Month(date) = Month(data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        beep
                        beep
                        beep
                     End If
                     VerDuplicatas
                     dbgrid4.Visible = False
                      SendKeys "{home}"
                  End If
               Else
                  If Len(Trim(dbcombo1)) = 0 Then
                     dbcombo1 = "** Consumidor **"
                     txtFields(2) = 0
                     dbgrid1.SetFocus
                     dbgrid4.Visible = False
                      SendKeys "{home}"
                     
                  Else
                     dbgrid1.SetFocus
                     dbgrid1.Col = 0
                     SendKeys "{right}" + "{left}"
                  End If
               End If
                
               
            End If
            Exit Sub
errobusca:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errodbcombo1keyup
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Cotacao.SetFocus
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
If Len(Trim(dbcombo1)) = 1 Then
   data4.Refresh
End If
            If KeyCode > 40 Then
               
               dbgrid4.Visible = True
               dbcombo1.SetFocus
               'With data4.Recordset
                  
                   data4.RecordSource = "select * from clientes where nome like '" & dbcombo1 & "%' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & "ORDER BY NOME"
                   data4.Refresh
                   
                   '.Find ("nome LIKE '" & dbcombo1 & "*'")
                   'If .EOF Then
                   '   MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   'End If
               'End With
              
               
               
            End If
            If KeyCode = vbKeyDown Then
               dbgrid4.SetFocus
            
            End If
            Exit Sub
            
errodbcombo1keyup:
            MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo1_LostFocus()
    
   'If Len(DBCombo1) > 0 Then
   '            Data4.Recordset.FindFirst ("nome='" & DBCombo1 & "'")
   ''            If Data4.Recordset.NoMatch Then
   '               MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
   '            Else
   '               txtFields(2) = Data4.Recordset!codigo
   '            End If
   '         End If
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(3).SetFocus
            End If
End Sub

Private Sub DBCombo2_LostFocus()
            
            If Len(dbcombo2) > 0 Then
               Data2.Recordset.FindFirst ("nome='" & dbcombo2 & "'")
               If Data2.Recordset.NoMatch Then
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(1) = Data2.Recordset!sigla
               End If
            End If
           
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Cotação" Then
                 If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                  SendKeys "{left}"
                  dbgrid1.SetFocus
               Else
                  txtFields(2).SetFocus
                  txtFields(2).SelLength = Len(txtFields(2))
               End If
            End If
End Sub

Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Cotacao.SetFocus
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
End Sub

Private Sub DBCombo3_LostFocus()
            
            If Len(dbcombo3) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("nome='" & dbcombo3 & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(3) = data3.Recordset!Codigo
               End If
            End If
           
End Sub

 
Private Sub DBGrid1_Click()
On Error GoTo skjdksj
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
Exit Sub
skjdksj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_Error(ByVal DataError As Integer, Response As Integer)
If DataError = 16389 Then
   Response = 0
End If


End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjdjkdkj
Exit Sub

kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo errocampo

If KeyAscii = 27 Then
   KeyAscii = 0
   cmdClose_Click
   Exit Sub
End If

           
Exit Sub

errocampo:
MsgBox Err.Description
If Err.Number = 524 Then
MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
SendKeys "{0}"
End If
Resume Next
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
'On Error GoTo errocampo
 If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   
            End If
Else
   naoletecla = 0
End If



                   
 
           
           
Exit Sub

errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   
Else
   MsgBox Err.Number & " - " & Err.Description
End If

End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo djdfkjdf

        
        Exit Sub
djdfkjdf:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid2_GotFocus()
On Error GoTo kjsdksj

If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
    If Len(Trim(txtFields(3))) = 0 Then
       MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
       txtFields(3).SetFocus
    End If
End If

Exit Sub
kjsdksj:
MsgBox Err.Description
End Sub

Private Sub dbgrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


End Sub

 

 
Private Sub DBGrid2_OnAddNew()
On Error GoTo sdjskk
If data7.Recordset.AbsolutePosition > 0 Then

   data7.Recordset!Codigo = txtFields(0)
End If
 Exit Sub
sdjskk:
 MsgBox Err.Description
End Sub

Private Sub DBGrid3_dblClick()
            If data5.Recordset.AbsolutePosition > 0 Then
               If data5.Recordset!destino = "Cheques Recebidos" Then
                  ChequesOrc.Show 1
                  naofaz = "S"
               End If
            End If
            
End Sub

Private Sub DBGrid3_GotFocus()
'On Error GoTo EOROIRK
' If DatPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
'            If Len(Trim(txtFields(3))) = 0 Then
'               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
'               txtFields(3).SetFocus
'            Else
'                If CCur(totalmov) = 0 Then
'                   MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
'                   dbgrid1.SetFocus
'                End If
'            End If
'
'            End If
'            Exit Sub
'EOROIRK:
'            MsgBox Err.Description

End Sub
 
Private Sub DBGrid3_KeyPress(KeyAscii As Integer)
On Error GoTo msgErroGrades
If KeyAscii = 13 Then
   If dbgrid3.Col < 3 Then
      SendKeys "{right}"
   Else
      SendKeys "{home}" + "{down}"
   End If
End If
If KeyAscii = 13 And dbgrid3.Col = 3 Then
   ntotalavista = 0
   data5.Recordset.Update
   data5.Recordset.Requery
   If data5.Recordset.RecordCount > 0 Then
      data5.Recordset.MoveLast
   End If
        
   If data5.Recordset.AbsolutePosition > 0 Then
      nDias = data5.Recordset!dias
   Else
      nDias = 0
   End If
   If data5.Recordset.AbsolutePosition = 0 Or data5.Recordset.RecordCount = 0 Then
      Exit Sub
   End If
   data7.Recordset.MoveFirst
   data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
   If data7.Recordset.EOF Then
      If data7.Recordset.RecordCount > 0 Then
         data7.Recordset.MoveLast
         nParc = data7.Recordset!parcela + 1
      Else
         nParc = 1
      End If
   Else
      nParc = data7.Recordset!parcela
   End If
   tabparcelas.RecordSource = "Select * from TabparcPagto where codigo=" & data5.Recordset!idforma
   tabparcelas.Refresh
   If data5.Recordset!geradorparcelas = "S" Then
        While Not tabparcelas.Recordset.EOF
               With data7.Recordset
                   .MoveFirst
                   data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                   cTipoDoc = !tipodoc
                   cDestino = !destino
                   If .EOF Then
                     .AddNew
                   Else
                      .Delete
                      .AddNew
                   End If
                   nValorParcelado = data5.Recordset!valor
                   nDias = Val(tabparcelas.Recordset!dias)
                   If nDias = 0 Then
                      nDias = data5.Recordset!dias
                   End If
                   nPerc = tabparcelas.Recordset!Percentual
                   !Idunico = GerarNovoCodigoTabela(data7.ConnectionString, "parcorc")
                   !Codigo = txtFields(0)
                   !parcela = nParc
                   !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                   !valor = nValorParcelado * Val(nPerc) / 100
                   !tipodoc = cTipoDoc
                   !destino = cDestino
                   !controle = data5.Recordset!controle
                   nParc = nParc + 1
                   data7.Recordset.Update
              End With
              tabparcelas.Recordset.MoveNext
        Wend
     Else
        nValorASerParcelado = data5.Recordset!valor
        nParcelasItem = data5.Recordset!parcelas
        
        nValorParcela = Round2(nValorASerParcelado / nParcelasItem, 2)
        nValorDiferenca = Round2(nValorASerParcelado - (nValorParcela * nParcelasItem), 2)
        
        With data7.Recordset
             .Find ("controle='" & data5.Recordset!controle & "'")
             nContadorParcelas = 0
              While Not .EOF
                     If !controle = data5.Recordset!controle Then
                        nContadorParcelas = nContadorParcelas + 1
                     End If
                     If nContadorParcelas = nParcelasItem Then
                        nValorParcela = nValorParcela + nValorDiferenca
                     End If
                     !valor = nValorParcela
                     .Update
                     .MoveNext
              Wend
        End With
     End If
End If

Exit Sub

msgErroGrades:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
End If

End Sub

Private Sub dbgrid3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ekrkjrjk
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If
If KeyCode = 13 Then
   Calcula_Recalcula_ValorInformado
End If
Exit Sub
ekrkjrjk:
MsgBox Err.Description

End Sub
Sub Calcula_Recalcula_ValorInformado()
On Error GoTo kjfdkfjkj

With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        nvlinf = 0
        While Not .EOF
                 nvlinf = nvlinf + !valor
                 .MoveNext
        Wend
        vlinformado = nvlinf
        vlAreceber = CCur(totalmov) - nvlinf
    End If
End With


Exit Sub
kjfdkfjkj:
MsgBox Err.Description
End Sub
Private Sub DBGrid4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErroGrid4_Keyup
            If KeyCode = vbKeyF10 Then
               dbcombo1.SetFocus
               dbcombo1.SelLength = Len(dbcombo1)
               Exit Sub
            End If

            If KeyCode > 40 Then
               
               dbcombo1 = dbcombo1 & IIf(KeyCode = 190, ".", Chr(KeyCode))
               SendKeys "{end}"
               dbcombo1.SetFocus
               With data4.Recordset
                   .Find ("nome LIKE '" & dbcombo1 & "*'")
                   If .EOF Then
                      MsgBox "Informação inexistente", vbCritical, "Orçamento"
                   End If
               End With
            End If
            If KeyCode = 8 Then
               dbcombo1.SetFocus
               SendKeys "{backspace}"
            End If
            
            If KeyCode = 13 Then
               If data4.Recordset.AbsolutePosition <= 0 Then
                  dbgrid4.Visible = False
                  dbcombo1 = "** Consumidor **"
                     txtFields(2) = 0
                  dbcombo1.SetFocus
                  dbcombo1.SelLength = Len(dbcombo1)
                  Exit Sub
               End If
               
               If Not IsNull(data4.Recordset!nome) Then
                  If data4.Recordset!bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)

                     txtFields(2) = 0
                     dbcombo1 = "** Consumidor **"
                     datPrimaryRs.Recordset.Update
                     dbgrid4.Visible = False
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     If Day(date) = Day(data4.Recordset!NASC) And Month(date) = Month(data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        beep
                        beep
                        beep
                     End If
                     dbcombo1 = data4.Recordset!nome
                     txtFields(2) = data4.Recordset!Codigo
                     'MsgBox "TESTE"
                     dbgrid4.Visible = False
                     dbgrid1.SetFocus
                     SendKeys "{HOME}"
                     SendKeys "{right}" + "{left}"

                  End If
                  VerDuplicatas
               End If
            End If
            If KeyCode = 27 Then
                dbgrid4.Visible = False
                dbcombo1.SetFocus
            End If
            Exit Sub
            
ErroGrid4_Keyup:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub VerDuplicatas()

End Sub
Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
   
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 If KeyCode = vbKeyRight Then
    
    If DBGRID5.Col = 2 And tabeladegrades.Recordset.AbsolutePosition > 0 Then
        
       gradedeprodutos.SetFocus
    End If
End If
 If KeyCode = 13 And saidagrade = 0 Then
    Text1_KeyPress (13)
    Exit Sub
 Else
    saidagrade = 0
 End If
            
 If KeyCode = 27 And saidagrade = 0 Then
     
     
     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
     dbgrid1.SetFocus
     Exit Sub
 Else
     saidagrade = 0
 End If
 
End Sub

Private Sub dcConferente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcEntregador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub DescNota_GotFocus()
  If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  DescNota.SetFocus
               Else
                 DescNota.SelLength = Len(DescNota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If
End Sub

Private Sub DescNota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Orçamento" Then
                  If dbcombo1 = "** Consumidor **" Then
                      cmdUpdate.SetFocus
                  Else
                      dbgrid3.SetFocus
                  End If
               Else
                 cmdUpdate.SetFocus
                  
               End If
            End If
End Sub

Private Sub DescNota_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub DescNota_LostFocus()
On Error GoTo FimDesconto
If Not IsNumeric(DescNota) Then
   DescNota = ""
   Perdescnota = ""
   CalcularTotalBruto
   Exit Sub
End If


totalbruto = CCur(totalbruto)


If Len(DescNota) > 0 Then
   nPercDesconto = (100 * CCur(DescNota)) / totalbruto
   Perdescnota = nPercDesconto
Else
   DescNota = ""
   Perdescnota = ""
   CalcularTotalBruto
   Exit Sub
End If
            

cPermiteDesconto = "S"
If CCur(Perdescnota) > IIf(IsNull(Form1.lojaAtual.Recordset!descontomaximo), 0, Form1.lojaAtual.Recordset!descontomaximo) Then
   If VerificaAcesso("LiberarDesconto", , , "Liberar Desconto") = 0 Then
       DescNota = "0"
       Perdescnota = "0"
       CalcularTotalBruto
       MsgBox "O Desconto solicitado não foi autorizado!!!", vbInformation
       Perdescnota.SetFocus
       Exit Sub
   End If
End If

totalmov = totalbruto - IIf(IsNull(DescNota), CCur(DescNota), 0)
With data7.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              .Delete
              .MoveNext
        Wend
     End If
End With
With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
            .Delete
            .MoveNext
        Wend
     End If
End With
            
Exit Sub

FimDesconto:

If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "Orcamento"
   DescNota = 0
   DescNota.SetFocus
   DescNota.SelLength = Len(DescNota)
Else
   MsgBox Err.Description & " - " & Err.Number
End If
Resume Next
End Sub

Private Sub estorno_Click()
On Error GoTo eorirk
        
    nRet = VerificaAcesso("extornar")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Exit Sub
    End If
        
       nRet = InputBox("Digite o numero do Documento para Estornar", "Estorno de Documento")

        If Len(nRet) > 0 Then
            
           data1.RecordSource = "select * from Itensorc where docgerado=" & Val(nRet) & "  ORDER BY IDUNICO"
           data1.Refresh

              
           If data1.Recordset.RecordCount > 0 Then
            
              Dim Tira_U As Variant
              Dim i As String
              Dim nRetornoReaproveitamento As Integer
              
            
              nRet = CStr(Val(nRet))
              docgerado = nRet
              
              dadosunificacao.RecordSource = "select * from dadosunificacao where docgerado=" & Val(nRet)
              dadosunificacao.Refresh
              
              cfazatualizacao = "N"
              
              datPrimaryRs.RecordSource = "select * from dadosorc where CODIGO=" & dadosunificacao.Recordset!notaprincipal & " and recebido ='S'"
              datPrimaryRs.Refresh
              
              
              data7.RecordSource = "select * from parcorc where codigo=" & dadosunificacao.Recordset!notaprincipal & "  ORDER BY IDUNICO"
              data7.Refresh
              
              data5.RecordSource = "select * from pagtoorc where codigo=" & dadosunificacao.Recordset!notaprincipal & " ORDER BY IDUNICO"
              data5.Refresh
           
           
             If MsgBox("Confirma a estorno do Documento Nº " & nRet & " ?", vbYesNo + vbInformation, "Estorno") = vbNo Then
                datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
                datPrimaryRs.Refresh
                Exit Sub
             End If
             
'             nRetornoReaproveitamento = MsgBox("Deseja reaproveitar as notas desta unificação", vbInformation + vbYesNo)
             
             DadosMov.Refresh
             ItensMoviEstoque.Refresh
             
             With DadosMov.Recordset
                   .AddNew
                   !Codigo = GerarNovoCodigoTabela(DadosMov.ConnectionString, "dadosmoviestoque")
                   !codmov = "11"
                   !nomemov = "Entrada por Estorno"
                   !tipomov = "E"
                   !Data = date
                   !Feito = "S"
                   !CodigoVenda = data1.Recordset!Codigo
                   .Update
                   nCodigoMovEstoque = !Codigo
             End With
             With data1.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                   While Not .EOF
                              nQuantMov = !Quantidade
                              nCodprodMov = !codprod
                              nCodProd = !codprod
                              cDescricao = !descricao
                              nQuant = !Quantidade
                              nPreco = !Preco
                              nTotal = !Total
                              cCodCor = !codcor
                              CCodTam = !codtam
                              cNomeCor = !nomecor
                              cUnidade = !Unidade
                              tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodprodMov
                              tabeladegrades.Refresh
                              With tabeladegrades.Recordset
                                   If .RecordCount > 0 Then
                                      .MoveFirst
                                      If IsNull(!estoqueinicial) = True Then
                                        !estoqueinicial = nQuantMov
                                      Else
                                         !estoqueinicial = !estoqueinicial + nQuantMov
                                     End If
                                      .Update
                                      With ItensMoviEstoque.Recordset
                                          .AddNew
                                          !ChaveUnica = GerarNovoCodigoTabela(DadosMov.ConnectionString, "itensmovestoque")
                                          !Codigo = nCodigoMovEstoque
                                          !codprod = nCodProd
                                          !descricao = cDescricao
                                          !codmov = "11"
                                          !nomemov = "Entrada por Estorno"
                                          !tipomov = "E"
                                          !Data = date
                                          !Quantidade = nQuant
                                          !Preco = nPreco
                                          !Total = nTotal
                                          .Update
                                      End With
                                End If
                             End With
                            .MoveNext
                    Wend
                End If
           End With
           DATA8.RecordSource = "select titulo,LOJA from areceber where titulo='" & docgerado & "U' and loja=" & Form1.lojaAtual.Recordset!Codigo
           DATA8.Refresh
           With DATA8.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           
           data6.RecordSource = "select codigoorc,LOJA from CAIXA where codigoorc='" & docgerado & "U' and loja=" & Form1.lojaAtual.Recordset!Codigo
           data6.Refresh
           With data6.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           
           cheques.RecordSource = "select numero,LOJA from cheques where numero='" & docgerado & "U' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           cheques.Refresh
           With cheques.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
          
           DadosCartao.RecordSource = "select DOC,LOJA FROM VENDASCARTAO WHERE DOC='" & docgerado & "U' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           DadosCartao.Refresh
           With DadosCartao.Recordset
                If .RecordCount > 0 Then
                   .MoveFirst
                   While Not .EOF
                             .Delete
                             .MoveNext
                   Wend
                End If
           End With
           AbrirConexaoUniversal True
           notaunificadas.RecordSource = "SELECT * FROM NOTASUNIFICADAS WHERE DOCGERADO=" & Val(nRet)
           notaunificadas.Refresh
           With notaunificadas.Recordset
                If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                         cfazatualizacao = "N"
                         'datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & !nota
                         'datPrimaryRs.Refresh
                      '   If nRetornoReaproveitamento = vbYes Then
                            cnConexaoUniversal.Execute "delete from dadosunificacao where docgerado=" & nRet
                            cnConexaoUniversal.Execute "update dadosorc set recebido='N',controlecx='',codcaixa=0,objetocaixa=0 where codigo=" & !nota
                            cnConexaoUniversal.Execute "update itensorc set docgerado=null,estoqueok=null where codigo=" & !nota
                            cnConexaoUniversal.Execute "update pagtoorc set controlecx=null,objetocaixa=null,codcaixa=null where codigo=" & !nota
                            
                       '  Else
                       '     If datPrimaryRS.Recordset.RecordCount > 0 Then
                       '        datPrimaryRS.Recordset.Delete
                       '     End If
                            .Delete
                        ' End If
                         .MoveNext
                   Wend
                End If
           End With
           FechaConexaoUniversal , True
           bCancelaBloqueio = True
           cmdAdd_Click
           Exit Sub
           
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation
        End If
End If
datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
datPrimaryRs.Refresh


Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo ErroBloqueio
If vInicioVenda = False Then

cfazatualizacao = "S"
If naofaz = "S" Then
   naofaz = ""
   Exit Sub
End If

'**** CODIGO QUE ARMAZENA NA VARIÁVEL 'vCodigoControleCX' O CONTROLE PARA OS LANÇAMENTOS NA TABELA CAIXA

If vTipoUsuario <> "vendedor" Then
    abrir.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND codigo = " & cCodCaixa & " and loja=" & Form1.lojaAtual.Recordset!Codigo
    abrir.Refresh
    If abrir.Recordset.RecordCount = 0 Then
        MsgBox "O caixa não esta aberto", vbInformation, Me.Caption
        Unload Me
        Exit Sub
    Else
        
        vCodigoControleCX = abrir.Recordset!controlecx
        txtCaixa = IIf(IsNull(abrir.Recordset!nome), "", abrir.Recordset!nome)
        If IsNull(abrir.Recordset!Filial) Then
           MsgBox "É necessário vincular o caixa a uma LOCALIZAÇÃO DE ESTOQUE !!!", vbInformation
           Unload Me
           Exit Sub
        End If
        nFilialVenda = IIf(IsNull(abrir.Recordset!Filial), 0, abrir.Recordset!Filial)
    End If
End If


tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!Codigo
tabeladepreco.Refresh

If tabeladepreco.Recordset.RecordCount = 0 Then
   MsgBox "Não existe tabela de Preço.", vbCritical
   Unload Me
   Exit Sub
Else
    
   tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
   TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
   
End If

dadosunificacao.Refresh
With dadosunificacao.Recordset
    .AddNew
    !Feito = "N"
    .Update
    docgerado = !docgerado
End With
  

Set clDadosCliente = RetornaClientePadrao()
  
DefinirIndiceSequenciamento
  
With datPrimaryRs.Recordset
     datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
     datPrimaryRs.Refresh
     .AddNew
     !Feito = "N"
     !Codigo = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "dadosorc")
     !Data = date
     !Hora = Str(Time)
     !codmov = "2"
     
     !loja = Form1.lojaAtual.Recordset!Codigo
     !nomemov = "Saída por Venda"
     !tipomov = "S"
     !CodCliente = clDadosCliente("Codigo")
     !cliente = clDadosCliente("Nome")
     .Update
     txtFields(5) = !Codigo
'     If Not ccControleConcorrencia.Concorrencia_BloquearNota(!codigo, False) Then
'       MsgBox "Não foi possível bloquear o acesso a nota" & vbCrLf & vbCrLf & ccControleConcorrencia.Concorrencia_VerificarNotaBloqueada(!codigo), vbInformation
'       Exit Sub
 '   End If
     .Requery
     Cotacao.SetFocus
End With



txtFields(2) = clDadosCliente("Codigo")
dbcombo1 = clDadosCliente("Nome")
datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(txtFields(5))
datPrimaryRs.Refresh
            
data7.RecordSource = "select * from parcorc where codigo=" & Val(txtFields(5)) & "  ORDER BY IDUNICO"
data7.Refresh

data1.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
data1.Refresh
   
With data1.Recordset
   If .AbsolutePosition + 1 > 0 Then
      .MoveFirst
      totalmov = 0
      While Not .EOF
                totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                !docgerado = docgerado
                .Update
                .MoveNext
      Wend
  
  If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
     If Len(Trim(DescNota)) = 0 Then
        DescNota = 0
     End If

     totalmov = totalmov - DescNota
  End If
  End If
End With
               
    data5.RecordSource = "select * from pagtoorc where codigo=" & Val(txtFields(5)) & "  ORDER BY IDUNICO"
    data5.Refresh
    data11.RecordSource = "SELECT * FROM TIPOSDEPAGAMENTOS WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
    data11.Refresh
    data3.RecordSource = "SELECT * FROM VENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
    data3.Refresh
End If
Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErroBloqueio

vInicioVenda = True

If bCancelaBloqueio Then
    'If Not ccControleConcorrencia.Concorrencia_LiberarNota Then
       'MsgBox "Não foi possível liberar a nota em edição", vbExclamation
       'Exit Sub
    'End If
    bCancelaBloqueio = False
End If

With dadosunificacao.Recordset
    .AddNew
    !Feito = "N"
    .Update
    docgerado = !docgerado
End With
Set clDadosCliente = RetornaClientePadrao()
With datPrimaryRs.Recordset
    datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
    datPrimaryRs.Refresh
    .AddNew
    !Codigo = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "dadosorc")
    !Feito = "N"
    !Data = date
    !Hora = Str(Time)
    !codmov = "2"
    !loja = Form1.lojaAtual.Recordset!Codigo
    !nomemov = "Saída por Venda"
    !tipomov = "S"
    !CodCliente = clDadosCliente("Codigo")
    !cliente = clDadosCliente("Nome")
    .Update
    nCodigoNovo = !Codigo
    
    'If Not ccControleConcorrencia.Concorrencia_BloquearNota(!codigo, False) Then
    '   MsgBox "Não foi possível bloquear o acesso a nota" & vbCrLf & vbCrLf & ccControleConcorrencia.Concorrencia_VerificarNotaBloqueada(datPrimaryRS.Recordset!codigo), vbInformation
    '   AtualizaGridItensorc (Val(docgerado))
    '   Exit Sub
    'End If
    
    .Requery
    Cotacao.SetFocus
End With
txtFields(2) = clDadosCliente("Codigo")
dbcombo1 = clDadosCliente("Nome")
datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(nCodigoNovo)
datPrimaryRs.Refresh
   
data1.RecordSource = "select * from Itensorc where codigo=" & Val(txtFields(0)) & " ORDER BY IDUNICO"
data1.Refresh
        
        
        
totalmov = 0
vInicioVenda = True
Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
 On Error GoTo DeleteErr
'Desativado
 Exit Sub
 
vInicioVenda = False

If VerificaAcesso("ExcluirCotacao") = 0 Then
    MsgBox "Solicitação negada !!!", vbInformation
    Exit Sub
End If

With datPrimaryRs.Recordset
        
     If .RecordCount > 0 And .AbsolutePosition > 0 Then
        nRet = MsgBox("Deseja  excluir " & tipodocumento & " ?", vbYesNo)
        If nRet = 6 Then
           cRet = InputBox("Digite o motivo do Cancelamento da Cotação", "Cancelamento de Cotação")
           If Len(cRet) > 0 Then
              CANCELAMENTO.Refresh
              With CANCELAMENTO.Recordset
                   .AddNew
                   !codigocotacao = datPrimaryRs.Recordset!CodigoOrcamento
                   !Vendedor = datPrimaryRs.Recordset!Vendedor
                   !motivo = cRet
                   !Data = date
                   !Hora = Time
                   .Update
              End With
           End If
           
           datPrimaryRs.Refresh
           .Delete
           datPrimaryRs.Refresh
           cmdAdd_Click
        End If
     End If
End With
Exit Sub
DeleteErr:
MsgBox Err.Description
Resume Next
End Sub

Private Function FechaVenda() As Boolean
On Error GoTo UpdateErr:

 If data5.Recordset.RecordCount = 0 Then
    MsgBox "É necessário informar uma forma de pagamento", vbYesNo, "Venda"
    Exit Function
 End If
 cTipoNota = "O"
 'datPrimaryRs.Recordset!feito = "S"
 'datPrimaryRs.Recordset!recebido = "S"
 'datPrimaryRs.Recordset!CODCAIXA = Form1.CodOperadorCaixa
 'datPrimaryRs.Recordset!ObjetoCaixa = Form1.CODCAIXA
 'datPrimaryRs.Recordset!totalbruto = totalmov
 datPrimaryRs.Recordset.Update
 cNomeCli = dbcombo1

 If data5.Recordset.RecordCount = 0 Then
   With data5.Recordset
        .AddNew
        !Idunico = GerarNovoCodigoTabela(data5.ConnectionString, "pagtoorc")
        !Codigo = txtFields(0)
        !CodForma = "1"
        !GRUPOFORMA = "Avista"
        !Forma = "1.1"
        !datafat = date
        !valor = totalmov
        !dias = 0
        data5.Recordset.Update
        dbgrid3.SetFocus
   End With
 End If
 
With Form1.lojaAtual.Recordset
      nJuros = IIf(IsNull(!juros), 0, !juros)
      nIncidencia = IIf(IsNull(!Incidencia), 0, !Incidencia)
      nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
End With
If Not Form1.Fecha_Venda_Orcamento_Unificado(vCodigoControleCX) Then Exit Function
   
If Not Form1.Efetiva_Itens_Orcamento_unificado(, txtFields(3), Form1.lojaAtual.Recordset!Codigo, , unificacao) Then Exit Function
        
If Not BaixaEstoque(Form1.lojaAtual.ConnectionString, data1.Recordset, datPrimaryRs.Recordset!Codigo, 2, "Saida por Venda", "S", vCodigoLoja, , , , nFilialVenda) Then Exit Function
  
If Not Atendimento_MovimentaEstoque_BaixaEstoqueLote(data1.Recordset) Then Exit Function
 
If Not Atendimento_AtualizaPagtoorc(datPrimaryRs.Recordset!Codigo, vCodigoControleCX, CInt(CodOperadorCaixa), CInt(cCodCaixa)) Then Exit Function
   
If Not GerarNotasSeparadas() Then Exit Function
   
FechaVenda = True
   
Exit Function
UpdateErr:
MsgBox Err.Description

End Function
Function GerarNotasSeparadas() As Boolean
            On Error GoTo djkdfjk
            
nDescNota = CCur(IIf(Len(Trim(DescNota)) = 0, 0, DescNota))
nTotalNota = CCur(totalmov) + nDescNota
nPercDesconto = Round2((CCur(nDescNota) * 100) / nTotalNota, 2)

cnConexaoUniversal.Execute "update dadosunificacao set notaprincipal=" & datPrimaryRs.Recordset!Codigo & " where docgerado=" & Val(docgerado)

'dadosunificacao.Recordset!notaprincipal = datPrimaryRS.Recordset!codigo
'dadosunificacao.Recordset.Update



notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(docgerado)
notaunificadas.Refresh



Dim rstDatPrimaryRs As New ADODB.Recordset
Dim rstData1 As New ADODB.Recordset

Dim rstdadospgunif As New ADODB.Recordset
rstdadospgunif.Open "select * from pagtounif where codigo is null", cnConexaoUniversal, adOpenDynamic, adLockBatchOptimistic
data1.Recordset.Cancel
With notaunificadas.Recordset
     If .RecordCount > 0 Then
        nCodCLienteUnif = txtFields(2)
        cNomeCLienteUnif = dbcombo1
        .MoveFirst
        While Not .EOF
                           Dim vCodLojaAtual As Integer
                           cfazatualizacao = "N"
                           rstDatPrimaryRs.Open "select * from dadosorc where codigo=" & notaunificadas.Recordset!nota, cnConexaoUniversal, adOpenDynamic, adLockBatchOptimistic
                           
                            
                           With rstDatPrimaryRs
                                !CODVENDEDOR = notaunificadas.Recordset!Vendedor
                                !Feito = "U"
                                !recebido = "S"
                                !controlecx = vCodigoControleCX
                                '!valor = nTotalVendaNota
                                !Data = date
                                !Filial = nFilialVenda
                                !CodCliente = nCodCLienteUnif
                                !cliente = cNomeCLienteUnif
                                !CodigoVenda = docgerado
                                !CODCAIXA = cCodCaixa
                                !ObjetoCaixa = CodOperadorCaixa
                                vCodLojaAtual = !loja
                                
                                nCodigoNotaUnificada = !Codigo
                                
                                rstData1.Open "select * from itensorc where codigo=" & !Codigo, cnConexaoUniversal, adOpenDynamic, adLockBatchOptimistic
                                
                                nTotalLiquidoNota = 0
                                With rstData1
                                    If .RecordCount > 0 Then
                                       .MoveFirst
                                       While Not .EOF
                                                 !Liquido = !Total - Round2((!Total * (nPercDesconto / 100)), 2)
                                                 nTotalLiquidoNota = nTotalLiquidoNota + !Total
                                                 .Update
                                                 .MoveNext
                                       Wend
                                    End If
                                End With
                                !totalbruto = nTotalLiquidoNota
                                .UpdateBatch adAffectAllChapters
                                rstData1.Close
                                
                                nTotalLiquidoNota = nTotalLiquidoNota - Round2((nTotalLiquidoNota * (nPercDesconto / 100)), 2)
                                nTotalVenda = CCur(totalmov)

                                With data5.Recordset
                                     .MoveFirst
                                     nValorDistribuido = 0
                                     While Not .EOF
                                                nPercDescontoFormaPG = Round2((CCur(IIf(Len(Trim(!valor)) = 0, 0, !valor)) * 100) / CCur(nTotalVenda), 0)
                                                nValorFormaNota = Round2((nTotalLiquidoNota * (nPercDescontoFormaPG / 100)), 2)
                                                nValorDistribuido = nValorDistribuido + nValorFormaNota
                                                With rstdadospgunif
                                                     .AddNew
                                                     !Codigo = docgerado
                                                     !nota = nCodigoNotaUnificada
                                                     !CodForma = data5.Recordset!CodForma
                                                     !Forma = data5.Recordset!Forma
                                                     !GRUPOFORMA = data5.Recordset!GRUPOFORMA
                                                     !valor = nValorFormaNota
                                                     !datafat = data5.Recordset!datafat
                                                     !destino = data5.Recordset!destino
                                                     !Cartao = data5.Recordset!Cartao
                                                     !idforma = data5.Recordset!idforma
                                                     !avista = data5.Recordset!avista
                                                     !loja = vCodLojaAtual
                                                     .UpdateBatch adAffectAllChapters
                                                End With
                                               .MoveNext
                                     Wend
                                     nDiferenca = nTotalLiquidoNota - nValorDistribuido
                                     
                                End With
                          End With
                          rstDatPrimaryRs.Close
                
                  .MoveNext
        Wend
     End If
End With
            
GerarNotasSeparadas = True

            Exit Function
djkdfjk:
            MsgBox Err.Description

End Function


Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:
       
vInicioVenda = False
If data1.Recordset.RecordCount = 0 Then
   MsgBox "Orçamento nao pode ser fechado sem itens", vbCritical, "Orçamento"
   Exit Sub
End If

cNomeCli = dbcombo1
dadosorc.RecordSource = "SELECT MAX(codigo)  AS Expr1 From dadosorc"
dadosorc.Refresh

If IsNull(dadosorc.Recordset!EXPR1) Then
   nCodigoOrcamento = 1
Else
   nCodigoOrcamento = dadosorc.Recordset!EXPR1 + 1
End If

If Len(Trim(txtFields(5))) = 0 Then
   txtFields(5) = nCodigoOrcamento
End If
 data5.Refresh
 If data5.Recordset.RecordCount = 0 Then
    naofaz = "S"
    troconota.vTotal = totalmov
    troconota.dinheiro = totalmov
    troconota.Show 1
    
    If bCancelouTrocoNota Then Exit Sub
    
    
    With data5.Recordset
         With data11.Recordset
                .MoveFirst
                .Find ("DESCRICAO LIKE 'AVISTA*'")
                If .EOF Then
                   .MoveFirst
                   .Find ("DESCRICAO LIKE 'DINHEIRO*'")
                End If
                If Not .EOF Then
                   nCodigoFormaXX = !ChaveUnica
                Else
                   MsgBox "Forma de pagamento padrão (DINHEIRO E/OU AVISTA) não foi localizada", vbInformation
                   Exit Sub
                End If
         End With
         .AddNew
         !Idunico = GerarNovoCodigoTabela(data5.Recordset.ActiveConnection, "pagtoorc")
         !Codigo = txtFields(0)
         !CodForma = "1"
         !Forma = "1.1"
         !GRUPOFORMA = "Avista"
         !datafat = date
         !valor = totalmov
         !controle = 1
         !dias = 0
         !destino = "Caixa"
         !idforma = nCodigoFormaXX
          data5.Recordset.Update
          dbgrid3.SetFocus
     End With
     With data7.Recordset
          .AddNew
          !Idunico = GerarNovoCodigoTabela(data5.Recordset.ActiveConnection, "parcorc")
          !Codigo = txtFields(0)
          !parcela = 1
          !Data = date
          !valor = totalmov
          !destino = "Caixa"
          !tipodoc = "Cupom Fiscal"
          !controle = 1
           data7.Recordset.Update
      End With
  Else
     With data5.Recordset
       If .RecordCount > 0 Then
           nInformado = 0
            .MoveFirst
          While Not .EOF
                If !valor < 0 Then
                     MsgBox "Foi informado um valor invalido na forma de pagamento", vbExclamation
                     Exit Sub
                End If
                nInformado = nInformado + !valor
                .MoveNext
          Wend
          .MoveFirst
          If nInformado <> CCur(totalmov) Then
             MsgBox "O valor informado é DIFERENTE do documento", vbInformation
             Exit Sub
          End If
       End If
      
     End With
  End If
  
  dbcombo1 = cNomeCli
  datPrimaryRs.Recordset.Update
  
  If tipodocumento <> "Cotação" Then
     Dim bRetornoVendaUnificada As Boolean
     AbrirConexaoUniversal
     bRetornoVendaUnificada = FechaVenda()
     If bRetornoVendaUnificada Then
        
        FechaConexaoUniversal bRetornoVendaUnificada
        nRet = MsgBox("Deseja Imprimir " & tipodocumento & " ?", vbYesNo, "Orçamento")
        If nRet = 6 Then
            nRet = ImprimeOrcamentoModoTexto(1)
        End If
        
        'Concorrencia_LiberarNota
        
        Orcamento.data7.Refresh
        
     Else
        
        FechaConexaoUniversal False
        MsgBox "Não foi possivel efetivar esta operação" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
        Exit Sub
     End If
  End If
  
    data5.Refresh
    data5.Recordset.MoveFirst
    While Not data5.Recordset.EOF
        If data5.Recordset!destino = "A Receber & Crediario" Then
            data7.Recordset.MoveFirst
            While Not data7.Recordset.EOF
                If data7.Recordset!controle = data5.Recordset!controle Then
                    cImprimeCarne = data7.Recordset!tipodoc
                End If
                data7.Recordset.MoveNext
            Wend
        End If
        data5.Recordset.MoveNext
    Wend
    If cImprimeCarne = "Carnê" Then
       If MsgBox("Deseja Imprimir o CARNÊ de UNIFICAÇÃO?", vbYesNo + vbInformation, "UNIFICAÇÃO") = vbYes Then
          ImprimeCarne
       End If
    End If

  
cmdAdd_Click
Exit Sub
UpdateErr:
  MsgBox Err.Description
  Resume Next
End Sub

Private Sub cmdClose_Click()
Dim cStatus, T As String
If Form1.lojaAtual.Recordset!impressorafiscal = "Corisco" Then
  cStatus = CTV3.FechaComunicacao(T)
End If
'If datPrimaryRs.Recordset!feito = "N" Then
'
'  datPrimaryRs.Recordset!recebido = "N"
'  datPrimaryRs.Recordset!feito = "S"
'  datPrimaryRs.Recordset.Update
'End If
'SendKeys "{right}"
'If MsgBox("Confirma saida do Orçamento ?", vbYesNo, "Orçamento") = vbYes Then
'  If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
'
'  If data5.Recordset.RecordCount = 0 Then
'     MsgBox "Seu ORÇAMENTO será CANCELADO por falta de informação", vbCritical, "Orçamento"
'  With datPrimaryRs.Recordset
 'If data1.Recordset.RecordCount > 0 Then
 '   With data1.Recordset
 '        .MoveFirst
 '        While Not .EOF
 '              .Delete
 '              .MoveNext
 '        Wend
 '   End With
' End If
'    With data5.Recordset
 '        If .RecordCount > 0 Then
'            .MoveFirst
'            While Not .EOF
'                 .Delete
'                 .MoveNext
'            Wend
'         End If
'    End With
'
 '     With data7.Recordset
 '        If .RecordCount > 0 Then
 '           .MoveFirst
 '           While Not .EOF
'                 .Delete
 '                .MoveNext
 '           Wend
 '        End If
 '   End With
    
  '  .Delete
  '  If .AbsolutePosition + 1 > 0 Then
  '  .MovePrevious
  '  End If

  'End With
    
  'End If
  If MsgBox("Deseja Fechar " & tipodocumento & " ?", vbYesNo) = vbYes Then
     Unload Me
  End If

'  End If
'
'End If
End Sub

Private Sub Image1_Click()

End Sub

Private Sub Form_Load()
On Error GoTo skdjskj
nRet = VerificaAcesso(Me.name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
 
dDaoDinnamus.AbrirConexaoUniversal True
Set dDaoDinnamusGeral = dDaoDinnamus
InicializaUI
GeraPrimeiro = 0
vInicioVenda = False

If Not ccControleConcorrencia.Concorrencia_IniciarConexao() Then
   MsgBox "Não foi possível inicial a conexão de concorrência", vbInformation
   Unload Me
   Exit Sub
End If

'If VerificaAcesso("RespSetorEntrega", Form1.CodUsuario, True) = 1 Then
'  Bloquear_Liberar_FormUnificacao False
'  fraEntrega.Enabled = True
'  cmdConsultar.Enabled = True
'End If

Exit Sub
skdjskj:
MsgBox Err.Description
 
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo skjskdjk

dDaoDinnamus.FechaConexaoUniversal , True
dDaoDinnamusGeral.FechaConexaoUniversal , True
  

Exit Sub
skjskdjk:
MsgBox Err.Description

End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
    
    
    'If TECLAENTER = "S" Then
       Text1_KeyPress (13)
       
    'Else
    '    TECLAENTER = "S"
    'End If
    
 End If

End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = 27 Then

     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
     dbgrid1.SetFocus
     Exit Sub
 End If
 
      If KeyCode = vbKeyLeft Then
        If DBGRID5.Visible = True Then
           DBGRID5.SetFocus
           Exit Sub
        End If
      End If
 
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
On Error GoTo ssj

    If KeyAscii = 27 Then
        grdDataGrid.Visible = False
        If Not bOrcamentoCondicional Then
           dbgrid1.SetFocus
        End If
        codpg.Visible = False
        Exit Sub
    ElseIf KeyAscii = 13 Then
        data5.Refresh
        With data5.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               .Find ("codforma=" & data11.Recordset!Codigo)
               If Not .EOF Then
                   MsgBox "Esta forma de pagamento ja foi utilizada. Favor selecionar outra", vbInformation
                   Exit Sub
               End If
            End If
         End With
    End If

Exit Sub
ssj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If

If KeyCode = 13 Then
    data5.Refresh
    With data5.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
            .Find ("codforma=" & data11.Recordset!Codigo)
            If Not .EOF Then
                MsgBox "Esta forma de pagamento ja foi utilizada. Favor selecionar outra", vbInformation
                Exit Sub
            End If
        End If
     End With
     
    dPrimeiroVencimento = CDate("01/01/01")
    nParcelasAReceber = 0
    If data11.Recordset!utilizacheque = "N" Then  ' UtilizaCheque - Controla o detalhamento de parcelas
       naofaz = "S"
       DetalheForma.nDiasIntervalo = IIf(IsNull(data11.Recordset!intervalo), 30, data11.Recordset!intervalo)
       DetalheForma.vFormulario = "Unificacao"
       DetalheForma.vTipoPagamento = data11.Recordset!destino
       DetalheForma.Show 1
       If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
          Exit Sub
       End If
    End If
       
    ntotalavista = 0
    With data5.Recordset 'data5 -> pagtoorc
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                ntotalavista = ntotalavista + IIf(IsNull(!valor), 0, !valor)
                .MoveNext
            Wend
        End If
    End With
    With data5.Recordset 'Adciona no pagtoorc
        
        .AddNew
        !Codigo = txtFields(0)
        !Idunico = GerarNovoCodigoTabela(data5.ConnectionString, "pagtoorc")
        !CodForma = data11.Recordset!Codigo 'data11 -> TiposdePagamentos
        !Forma = data11.Recordset!GRUPOFORMA
        !loja = Form1.lojaAtual.Recordset!Codigo
        !GRUPOFORMA = data11.Recordset!descricao
        !TEF = data11.Recordset!TEF
        !idforma = data11.Recordset!ChaveUnica
        !valor = totalmov
        !datafat = date
        !parcelas = nParcelasAReceber
        !destino = data11.Recordset!destino
        !Cartao = data11.Recordset!Cartao
        !avista = data11.Recordset!avista
        !letra = data11.Recordset!letra
        !geradorparcelas = data11.Recordset!utilizacheque
        data5.Recordset.Update
        data5.Recordset.MoveLast
        
        nIdUnicoPgto = !Idunico
        cTipoDoc = data11.Recordset!tipodoc
        cDestino = data11.Recordset!destino
        nCartao = data11.Recordset!Cartao
        cAvista = data11.Recordset!avista
    
    End With
    data5.Recordset.Update
    
    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
        data5.Recordset.MoveLast
    End If
    
    data5.Recordset!Forma = data11.Recordset!GRUPOFORMA
    data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
    data5.Recordset!dias = 0
    data5.Recordset!datafat = date
    cControle = Mid(Time, 7, 2)
    data5.Recordset!controle = cControle
    data5.Recordset!valor = totalmov - ntotalavista
    data5.Recordset.Update
    
    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!idforma & "'"
    tabparcelas.Refresh
    
    nValorParcelado = totalmov - ntotalavista
    
    If data7.Recordset.RecordCount > 0 Then
        data7.Recordset.MoveLast
        nParc = data7.Recordset!parcela + 1
    Else
        nParc = 1
    End If
    nPrimeiro = 0
            
    If data11.Recordset!utilizacheque = "N" Then
        
        nParcelasAtual = 1
        nValorParcela = Round2(nValorParcelado / nParcelasAReceber, 2)
        nValorDiferenca = Round2(nValorParcelado - (nValorParcela * nParcelasAReceber), 2)
        
        While nParcelasAtual <= nParcelasAReceber
            If nParcelasAtual = 1 Then
                dDataVencimento = dPrimeiroVencimento
            Else
                dDataVencimento = DateAdd("M", nParcelasAtual - 1, dPrimeiroVencimento)
            End If
            If nParcelasAReceber = nParcelasAtual Then
               nValorParcela = nValorParcela + nValorDiferenca
            End If
            If cDestino = "Cheques Recebidos" Then
                
                data4.RecordSource = "select * from clientes where (" & IIf(Len(Trim(cCodigoCartao)) > 0, " cartaofidelidade='" & Replace(cCodigoCartao, "-C", "") & "'", "codigo=" & txtFields(2)) & " ) and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
                data4.Refresh
                data4.Recordset.MoveFirst
                If Not IsNull(data4.Recordset!CPF) Then
                   cCPF = data4.Recordset!CPF
                Else
                   cCPF = ""
                End If
                Incluir_cheque txtFields(0) & "U", nParc, emissao, dDataVencimento, nValorParcela, dbcombo1, dbcombo1, cCPF, cCPF, txtFields(2), cControle
                naofaz = "S"
            End If
            Incluir_Parcorc txtFields(0), nParc, dDataVencimento, nValorParcela, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
            nParc = nParc + 1
            nParcelasAtual = nParcelasAtual + 1
        Wend
        
    Else
        With tabparcelas.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                nDias = Val(!dias)
                nPerc = !Percentual
                cTipo = "" ' Duplicata normal
                If cDestino = "Cheques Recebidos" Then
                    data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2))
                    data4.Refresh
                    data4.Recordset.MoveFirst
                    If Not IsNull(data4.Recordset!CPF) Then
                        cCPF = data4.Recordset!CPF
                    Else
                       cCPF = ""
                    End If
                    Incluir_cheque txtFields(0), nParc, emissao, DateAdd("d", Val(nDias), MaskEdBox1), nValorParcelado * Val(nPerc) / 100, dbcombo1, dbcombo1, cCPF, cCPF, txtFields(2), cControle
                    naofaz = "S"
                End If
                Incluir_Parcorc txtFields(0), nParc, DateAdd("d", Val(nDias), MaskEdBox1), nValorParcelado * Val(nPerc) / 100, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
                nParc = nParc + 1
                .MoveNext
                Wend
            End If
        End With
    End If
    
    If cDestino = "Cheques Recebidos" Then
       naofaz = "S"
       ChequesOrc.vFormulario = "Unificacao"
       ChequesOrc.Show 1
       naofaz = "S"
    End If

    grdDataGrid.Visible = False
    codpg.Visible = False

    If KeyCode = 13 Then
        With data5.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               nvlinf = 0
               While Not .EOF
                    nvlinf = nvlinf + !valor
                    .MoveNext
               Wend
               vlinformado = nvlinf
               vlAreceber = CCur(totalmov) - nvlinf
            End If
            .MoveFirst
        End With
    End If
    
    With data5.Recordset
         If .RecordCount > 0 Then
            .MoveLast
         End If
    End With
    data7.Refresh
    dbgrid3.SetFocus
    SendKeys "{right}" + "{right}" + "{end}" + "{up}"

End If

Exit Sub
ssj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_GotFocus()
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If datPrimaryRs.Recordset!Feito = "N" Then
            MaskEdBox1.Mask = "99/99/99"
            Else
              
            End If
            End If
             If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               MaskEdBox2.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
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

 

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
            txtFields(1).SetFocus
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
           
            MonthView1.Visible = False
            MaskEdBox1 = DateClicked
End Sub

Private Sub MonthView1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               MonthView1.Visible = False
            End If
End Sub

Private Sub MonthView1_LostFocus()
            MonthView1.Visible = False
End Sub

Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.SelStart = 0
MaskEdBox3.SelLength = Len(MaskEdBox3)
MaskEdBox3.Mask = "99/99/99"
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
On Error GoTo sksjskd


If KeyAscii = 13 Then
   If data7.Recordset.AbsolutePosition > 0 Then
      data7.Recordset.MoveNext
      MaskEdBox3.SelStart = 0
      MaskEdBox3.SelLength = Len(MaskEdBox3)
      If data7.Recordset.AbsolutePosition < 0 Then
         data7.Recordset.MoveFirst
      End If
   End If
End If

Exit Sub

sksjskd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox3_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If

End Sub

Private Sub MaskEdBox3_LostFocus()

MaskEdBox3.Mask = ""
End Sub

Private Sub Pagamentos_Click()
    If tipodocumento <> "Cotação" Then
        naofaz = "S"
        PagarDoc.Show 1
        dbgrid1.SetFocus
    End If
    
End Sub

Private Sub Perdescnota_GotFocus()
On Error GoTo dkfjdkfjd
            If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  Perdescnota.SetFocus
               Else
                 Perdescnota.SelLength = Len(Perdescnota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If
Exit Sub
dkfjdkfjd:
MsgBox Err.Description
Resume Next
            
End Sub

Private Sub Perdescnota_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               DescNota.SetFocus
               DescNota.SelLength = Len(DescNota)
            End If
            
            
End Sub

Private Sub Perdescnota_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If



End Sub

Private Sub Perdescnota_LostFocus()
On Error GoTo FimDesconto
            If Val(Perdescnota) > 10 Then
                'Rotina de verificacao de permissao
            End If
            If Len(totalbruto) > 0 And Len(Perdescnota) Then
            DescNota = (CCur(totalbruto) * CCur(Perdescnota)) / 100
            'totalmov = totalmov - DescNota
            End If
            Exit Sub
            
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "Orcamento"
   Perdescnota = 0
   Perdescnota.SetFocus
   Perdescnota.SelLength = Len(Perdescnota)
Else
   MsgBox Err.Description
End If
Resume Next
End Sub

 

Private Sub reimprimir_Click()
On Error GoTo eorirk
       nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota/Carne")
       
        If Len(Trim(nRet)) > 0 Then
           nRet = CStr(Val(nRet))
           data1.RecordSource = "select * from Itensorc where docgerado=" & Val(nRet) & "  ORDER BY IDUNICO"
           data1.Refresh
           
           
           If data1.Recordset.RecordCount > 0 Then
              dadosunificacao.RecordSource = "select * from dadosunificacao where docgerado=" & Val(nRet)
              dadosunificacao.Refresh
              docgerado = nRet
              cfazatualizacao = "N"
              
              datPrimaryRs.RecordSource = "select * from dadosorc where CODIGO=" & dadosunificacao.Recordset!notaprincipal & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
              datPrimaryRs.Refresh
              
              
              data7.RecordSource = "select * from parcorc where codigo=" & dadosunificacao.Recordset!notaprincipal & "  ORDER BY IDUNICO"
              data7.Refresh
              
              data5.RecordSource = "select * from pagtoorc where codigo=" & dadosunificacao.Recordset!notaprincipal & "  ORDER BY IDUNICO"
              data5.Refresh
           
           
              If MsgBox("Deseja Imprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão") = vbYes Then
                 ImprimeOrcamentoModoTexto (1)
              End If
              If MsgBox("Deseja Carne Nº " & nRet & " ?", vbYesNo, "Reimpressão") = vbYes Then
                 ImprimeCarne
              End If
              datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
              datPrimaryRs.Refresh
           Else
              MsgBox "Informação digitada não foi encontrada", vbInformation
           End If
        End If
        bCancelaBloqueio = True
        cmdAdd_Click
   
   Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub SoundRec1_GotFocus()

End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)

  On Error GoTo skjsdjksd
  
  
     If KeyAscii = 13 Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!Codigo
            tabeladepreco.Refresh
        End If
        dbgrid1.SetFocus
     End If
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
  
Resume Next
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
'On Error GoTo ErroText1Press
If KeyAscii = 13 Then
  If tabeladegrades.Recordset.AbsolutePosition = 0 Or tabeladegrades.Recordset.RecordCount = 0 Then
     Exit Sub
  End If
  'If tabeladegrades.Recordset!estoque <= 0 Then
'     MsgBox "Estoque zerado. Produto não pode ser vendido", vbCritical, "Orçamento"
  '   saidagrade = 1
 '    Exit Sub
 ' End If
  
  With data1.Recordset
                 'If NumRegSele > 0 Then
                 '   .AddNew
                    '' data1.UpdateRecord


                   ' NumRegSele = 1
                 'Else
                 '    NumRegSele = NumRegSele + 1

                 'End If
                 If IsNull(tabeladegrades.Recordset!Venda) Then
                    nPrecoVenda = 0
                 Else
                    nPrecoVenda = tabeladegrades.Recordset!Venda
                 End If
                 .Update
                 !Codigo = txtFields(0)
                 !codprod = tabeladegrades.Recordset!ChaveUnica
                 '!codcor = tabeladegrades.Recordset!codicorprod
                 !nomecor = tabeladegrades.Recordset!COR
                 !codtam = tabeladegrades.Recordset!Tamanho
                 !descricao = data10.Recordset!nome '& "  " & tabeladegrades.Recordset!cor & "  " & tabeladegrades.Recordset!tamanho
                  
                 'If EmpresaAtiva.Recordset!tipoali = 1 Then
                 '  !ICMS = data10.Recordset!ICMS
                 'Else
                  '  !ICMS = data10.Recordset!codaliquota
                 'End If
                 !ICMS = data10.Recordset!CodAliquota
                 !Quantidade = 1
                 !Preco = nPrecoVenda
                 !Precooriginal = nPrecoVenda
                 !Total = nPrecoVenda
              
                 If Not IsNull(data10.Recordset!Unidade) Then
                    !Unidade = data10.Recordset!Unidade
                 End If
                 cCodMerc = ""
                 If IsNull(tabeladegrades.Recordset!codbarraint) = False Then
                    cCodMerc = tabeladegrades.Recordset!codbarraint
                 End If
                 If IsNull(tabeladegrades.Recordset!Referencia) = False Then
                    cCodMerc = tabeladegrades.Recordset!Referencia
                 End If
                 
                 !ref = cCodMerc
                 If Len(totalmov) = 0 Then
                    totalmov = nPrecoVenda
                 Else
                    totalmov = totalmov + nPrecoVenda
                    totalbruto = totalmov
                 End If
                 data1.Recordset.Update
                         'data4.Refresh
                         'data4.Recordset.MoveFirst
                         'data4.Recordset.FindFirst ("codigo='" & txtFields(2) & "'")
                         
                         'If Not data4.Recordset.NoMatch Then
                         '
                         '   nSalarioAtual = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
                         '
                         '   If totalmov > nSalarioAtual Then
                         '      MsgBox "Ultrapassou o limite de compra"
                         '      data1.Recordset.Delete
                         '      If .AbsolutePosition + 1 > 0 Then
                         '         .Edit
                         '         !Total = !Quantidade * !preco
                         '      End If
                         '      data1.UpdateRecord
                                        
                               tabela.RecordSource = "Select * from itensorc where codigo=" & Val(txtFields(0))
                               tabela.Refresh
                               totalmov = 0
                               With tabela.Recordset
                                    If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                                       .MoveFirst
                                       While Not .EOF
                                                totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                                                .MoveNext
                                       Wend
                                       totalbruto = totalmov
                                    End If
                         
                                End With
                           ' End If
                          
                         ' End If
                 
                 DBGRID5.Visible = False
                 Text1.Visible = False
                 gradedeprodutos.Visible = False
                 dbgrid1.SetFocus
                 
                 SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                 
                 
                 'With  Data5.Recordset
                 '     If .RecordCount > 0 Then
                 '        .MoveFirst
                 '        While Not .EOF
                 '              .Delete
                 '              .MoveNext
                 '        Wend
                 '     End If
                ' End With
                ' With  Data7.Recordset
                '      If .RecordCount > 0 Then
                 '        .MoveFirst
                  '       While Not .EOF
                  '             .Delete
                  '             .MoveNext
                  '       Wend
                  '    End If
                 'End With
            End With
            End If
            Exit Sub
ErroText1Press:
            MsgBox Err.Description
            Resume Next
End Sub

Private Sub Text1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo eororj
    If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               DBGRID5.SetFocus
               
               
               Exit Sub
End If
 If KeyCode = vbKeyRight Then
               gradedeprodutos.SetFocus
End If
If KeyCode >= 32 Then
               
               If Len(Text1) > 0 Then
                  
                  data10.RecordSource = "select * from cadproduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                  data10.Refresh
                  
               
               End If
                
               
            End If
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
               DBGRID5.SetFocus
               Exit Sub
            End If
If KeyCode = 27 Then
    
     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
     dbgrid1.SetFocus
    Exit Sub
 End If
 Exit Sub
eororj:
 MsgBox Err.Description
 Resume Next
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command9_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If



End Sub

Private Sub Timer1_Timer()
  'Gradedeprodutos.Refresh
   
End Sub



Private Sub txtFields_Change(Index As Integer)
        If Index = 0 Then
           If cfazatualizacao = "S" Then
              data1.RecordSource = "select * from Itensorc where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
              data1.Refresh
              data7.RecordSource = "select * from parcorc where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
              data7.Refresh
              data5.RecordSource = "select * from pagtoorc where codigo=" & Val(txtFields(0)) & " ORDER BY IDUNICO"
              data5.Refresh
           Else
              cfazatualizacao = "S"
           End If

        End If
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
    
    If Index = 3 Then
        
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(txtFields(3))) > 0 Then
               'MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
            End If
    End If
    txtFields(Index).SelStart = 0
    txtFields(Index).SelLength = Len(txtFields(Index))
    data4.Refresh
    
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eorkrk
        If KeyAscii = 13 Then
           If Index = 3 Then
              If Len(Trim(txtFields(3))) = 0 Then
                 Exit Sub
              End If
             If tipodocumento = "Cotação" Then
                If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                SendKeys "{down}" + "{up}"
                dbgrid1.SetFocus
                
             Else
               txtFields(2).SetFocus
               txtFields(2).SelStart = 0
               txtFields(2).SelLength = Len(txtFields(2))
               
               
             End If
              
           ElseIf Index = 2 Then
                  If Trim(txtFields(2)) = "0" Then
                     DescD = 0
                     DescC = 0
                     dbcombo1.SetFocus
                     
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     dbgrid1.SetFocus
                  End If
           End If
           
        End If
        Exit Sub
eorkrk:
        MsgBox Err.Description
        Resume Next
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command9_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Then
                   Cotacao.SetFocus
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Else
   naoletecla = 0
End If


            End Sub

 

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo errotxtfls
            If Index = 1 Then
            If Len(txtFields(1)) > 0 Then
               Data2.Recordset.FindFirst ("sigla='" & txtFields(1) & "'")
               If Data2.Recordset.NoMatch Then
                    
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(1).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codoperador = Data2.Recordset!sigla
                  dbcombo2 = Data2.Recordset!nome
                  'datPrimaryRs.UpdateRecord
               End If
            End If
            End If
            If Index = 3 Then
            If Len(txtFields(3)) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("codigo='" & txtFields(3) & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(3).SetFocus
               Else
                  'datPrimaryRs.Recordset.Edit
                  'datPrimaryRs.Recordset!codvendedor = Data3.Recordset!Codigo
                  dbcombo3 = data3.Recordset!nome
                  
                  'datPrimaryRs.UpdateRecord
               End If
            Else
                'txtFields(3).SetFocus
            End If
            End If
            If Index = 2 Then
              If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                
                
                
                 If Len(txtFields(2)) > 0 And txtFields(2) <> 0 Then
                 data4.RecordSource = "select * from clientes where codigo=" & Val(txtFields(2)) & " AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
                 data4.Refresh
                 
                  dbgrid4.Visible = False
               If data4.Recordset.RecordCount = 0 Then
                  MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                  txtFields(2).SetFocus
               Else
                 
                  If data4.Recordset!bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                     
                     txtFields(2) = 0
                     dbcombo1 = "** Consumidor **"
                      
                     datPrimaryRs.Recordset.Update
                     txtFields(2).SetFocus
                     Exit Sub
                  Else
                     If Day(date) = Day(data4.Recordset!NASC) And Month(date) = Month(data4.Recordset!NASC) Then
                        MsgBox "Feliz Aniversário !!!!!!!"
                        beep
                        beep
                        beep
                     End If
                     dbcombo1 = data4.Recordset!nome
                      
                     
                     datPrimaryRs.Recordset.Update
                  End If
                   VerDuplicatas

                  
               End If
               End If
            End If
            End If
          Exit Sub
errotxtfls:
            MsgBox Err.Description
            Resume Next
End Sub


Function ImprimeOrcamentoModoTexto(nCopias As Variant) As Integer
 On Error GoTo eorjkrj
         
         Dim vPortaImpressora As String
         vPortaImpressora = GetImpressoraOrcamento()
         If Len(Trim(vPortaImpressora)) > 0 Then
             Open Trim(vPortaImpressora) For Output As #1
         Else
               Open "DinArquivImpresso.dai" For Output As #1
               ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
         End If
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
'         Print #1, cNomeEmpresaAtiva
'
'         Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
'         Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
'         Print #1, "------------------------------------------------"
         Print #1, "UNIFICACAO DE COTACOES No: " & docgerado & "U"
         Print #1, MaskEdBox1 & "   " & MaskEdBox2
         Print #1, txtFields(2) & " - " & dbcombo1
         If dbcombo1 <> "** Consumidor **" Then
            data4.RecordSource = "select * from clientes where codigo=" & txtFields(2) & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
            data4.Refresh
            data4.Recordset.MoveFirst
         '   Print #1, "Endereço: " & data4.Recordset!Endereco
         '   Print #1, "Bairro: " & data4.Recordset!bairro & "    Cidade: " & data4.Recordset!Cidade & "   FONE:" & data4.Recordset!fone1
         End If
         Print #1, "------------------------------------------------"
         Dim nValorNotaUnificada As Currency
         Print #1, "DETALHAMENTO -----------------------------------"
                 notaunificadas.RecordSource = "select * from notasunificadas where docgerado=" & Val(docgerado)
                 notaunificadas.Refresh
                 With notaunificadas.Recordset
                      If .RecordCount > 0 Then
                         .MoveFirst
                         While Not .EOF
                                data3.RecordSource = "select * from vendedor where codigo='" & !Vendedor & "'"
                                data3.Refresh
                                
                                If data3.Recordset.RecordCount > 0 Then
                                   cNomeVendedor = data3.Recordset!nome
                                Else
                                   cNomeVendedor = ""
                                End If
                                nValorNotaUnificada = dDaoDinnamus.GerarResultSet("select sum(total) TotalNota from itensorc where codigo=" & !nota)!TotalNota
                                Print #1, !nota & "  -  " & cNomeVendedor & " - R$ " & Format(nValorNotaUnificada, "###,##0.00")
                                .MoveNext
                         Wend
                      End If
                 End With
         
         
         'Print #1, "------------------------------------------------"
         'Print #1, "Ref.  Descrição      Qt.     Preco         Total"
         'Print #1, "------------------------------------------------"
         data1.Recordset.MoveFirst
         nTotalItens = 0
         
         While Not data1.Recordset.EOF
            
            cDescricaoItem = data1.Recordset!descricao
            If Not IsNull(data1.Recordset!nome_impresso) Then
               If Len(Trim(data1.Recordset!nome_impresso)) > 0 Then
                  cDescricaoItem = data1.Recordset!nome_impresso
               End If
            End If
            If Not IsNull(data1.Recordset!Unidade) Then
         '    Print #1, Left(cDescricaoItem, 37) & "-" & Left(data1.Recordset!unidade, 2)
            Else
         '    Print #1, Left(cDescricaoItem, 40)
            End If
            
            strImpresso = ""
            strDetalhes = Padr(IIf(IsNull(data1.Recordset!ref), " ", data1.Recordset!ref), 14, " ")
            strQtd = Padr(IIf(IsNull(data1.Recordset!Quantidade), " ", data1.Recordset!Quantidade), 3, " ")
            nTotalItens = nTotalItens + data1.Recordset!Quantidade
            strValor = Padl(IIf(IsNull(data1.Recordset!Preco), 0, Format(data1.Recordset!Preco, "###,##0.00")), 0)
            strValorTotal = Padl(IIf(IsNull(data1.Recordset!Total), 0, Format(data1.Recordset!Total, "###,##0.00")), 0)
            strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
            strImpresso = strImpresso & strQtd
            strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
            strImpresso = strImpresso & strValor
            strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
            strImpresso = strImpresso & strValorTotal
          '  Print #1, strImpresso
            data1.Recordset.MoveNext
         
         Wend
         Print #1, "------------------------------------------------"
         Print #1, "             TOTAL BRUTO R$ " & Format(totalbruto, "##,##0.00")
         Print #1, "                DESCONTO R$ " & Format(DescNota, "##,##0.00")
         Print #1, "              TOTAL LIQ. R$ " & Format(totalbruto - IIf(DescC <> "0", CCur(DescNota), 0), "##,##0.00")
         Print #1, "             TOTAL DE ITENS " & nTotalItens
         Print #1, "------------------------------------------------"
         
         If tipodocumento = "Orçamento" Then
         Print #1, "Forma de Pagamento"
         Print #1, "------------------------------------------------"
         With data5.Recordset
              .MoveFirst
              While Not data5.Recordset.EOF
                   Print #1, !CodForma & "-" & !GRUPOFORMA & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                   .MoveNext
              Wend
         End With
         Print #1, "------------------------------------------------"
         
         With data7.Recordset
              .MoveLast
              If .RecordCount >= 1 And !Data <> date Then
                 .MoveFirst
                 Print #1, "Detalhes do Pagamento"
                 Print #1, "------------------------------------------------"
                 
                 While Not .EOF
                       If !Data <> MaskEdBox1 Then
                          Print #1, !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                       End If
                      .MoveNext
                 Wend
                 
                 Print #1, ""
         '        Print #1, ""
         '         Print #1, "------------------------------------------------"
          '       Print #1, "RECONHECO E PAGAREI A QUANTIA ACIMA"
              End If
         End With
           If Not IsNull(Form1.lojaAtual.Recordset!mensagem) Then
            
            Print #1, Form1.lojaAtual.Recordset!mensagem
         End If
         Print #1, "DOCUMENTO SEM VALOR FISCAL"
         Print #1, "------------------------------------------------"
         
         If IsNull(datPrimaryRs.Recordset!entrega) = False Then
            Print #1, "End. de Entrega"
            Print #1, datPrimaryRs.Recordset!entrega
         End If
         End If
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Print #1, " "
         Close #1
         If Len(ArvImpresso1) > 0 Then
            Open ArvImpresso1 For Input As #1
                 ArvImpresso2 = Input(LOF(1), #1)
            Close
            impressora.ShowPrinter
            Printer.Print " "
            Printer.Print " "
            Printer.Print ArvImpresso2
            Printer.EndDoc
         End If
         
Exit Function
eorjkrj:
MsgBox Err.Description
Resume Next
End Function

Function imprimeBuleto(vencimento As Date, valor As Currency, cliente As String)
On Error GoTo errort
            With buletas.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                     .Delete
                     .MoveNext
               Wend
             End If
               .AddNew
               buletas.UpdateRecord
               .MoveLast
               .Edit
               !localpagamento = "QUALQUER BANCO ATE O VENCIMENTO"
               !vencimento = vencimento
               !DATADOC = date
               !valor = valor
               !MENSAGEM1 = "APOS O VENCIMENTO COBRAR JUROS DE 0,34% AO DIA"
               !MENSAGEM2 = "+ 2% DE MULTA"
               !SACADO = cliente
               buletas.UpdateRecord
               nRetBul = MsgBox("Confirma a Impressão da Buleta?", vbYesNo, "Impressão de Buletas")
               If nRetBul = 6 Then
                    
                   
                  CrystalReport1.RetrieveDataFiles
                   CrystalReport1.Action = 1
               End If
               
            
            End With
            imprimeBuleto = 0
            
            Exit Function
errort:
            MsgBox Err.Description
            Resume Next
               
End Function

Function CupomCorisco() As Integer

   Dim cStatus As String
   Dim T As String
   Dim cMens As String
   Dim txtCodigo, txtforma, txtMensagem, txtDescricao, txtAliquota, txtqtde, txtvalorunitario As String
   
   
    cStatus = CTV3.AbrirCupom(T)

    'Função que analisa o retorno da impressora
    
    
    
    With data1.Recordset
         .MoveFirst
         While Not .EOF
                   TipoDesconto = "%" 'percentual
                   txtDesconto = "0"
                   txtCodigo = !ref
                   txtDescricao = Left(!descricao, 20)
                   txtAliquota = !ICMS
                   txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
                   If Int(!Quantidade) = !Quantidade Then
                      TipoQuantidade = "I" 'fracionária
                      txtqtde = Int(!Quantidade)
                   Else
                      TipoQuantidade = "F" 'fracionária
                      txtqtde = tiraVirgula(Format(!Quantidade, "###.00")) & "0"
                   End If
                   cMens = ""
                   cStatus = CTV3.RegistrarItem(txtCodigo, txtDescricao, "T", txtAliquota, txtqtde, txtvalorunitario, cMens)
                   .MoveNext
         Wend
         ' Inicial fechamento
   

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    cMens = ""
    cStatus = CTV3.TotalizarCupom(cMens)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!Forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!valor) = data5.Recordset!valor Then
            
            txtforma = Int(data5.Recordset!valor) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
            
         End If
         cMens = ""
         
         cStatus = CTV3.PagarCupom("1", "", "", txtforma, cMens)
         
         
         data5.Recordset.MoveNext
    Wend
    cMens = ""
    txtMensagem = "Vendedor :" & Trim(txtFields(3)) & "-" & dbcombo3
             
    cStatus = CTV3.MensagemPromocional(txtMensagem, "", "", "", "", "", "", "", cMens)
    ' Fecha cupom
    cMens = ""
    cStatus = CTV3.FecharCupom(cMens)
     
    End With
End Function


Function CupomBematech() As Integer
    On Error GoTo dfjdfjk
    retorno = Bematech_FI_AbreCupom("")

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    With data1.Recordset
    .MoveFirst
     CasasDecimais = 2
    While Not .EOF
      
            TipoQuantidade = "I" 'fracionária
         
         
         'Verifica se o valor unitário é com 2 ou 3 casas decimais
         
         
        
        'Verifica se o desconto é por valor ou por percentual
         TipoDesconto = "%" 'percentual
         txtDesconto = "0"
         txtCodigo = !ref
         txtDescricao = Left(!descricao, 20)
         
         aliquotas.RecordSource = "select * from aliquotas where codigo='" & !ICMS & "'"
         aliquotas.Refresh
         
         If aliquotas.Recordset.RecordCount > 0 Then
            txtAliquota = tiraVirgula(aliquotas.Recordset!ICMS) & "00"
         Else
            txtAliquota = "1700"
         End If
         
         
         
         txtvalorunitario = tiraVirgula(CStr(Format(!Preco - IIf(IsNull(!descv), 0, !descv), "###,###.00")))
         If Int(!Quantidade) = !Quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!Quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!Quantidade, "###.00")) & "0"
            'MsgBox txtqtde
         End If
         
         
         retorno = Bematech_FI_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
     
         Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
         
         .MoveNext
                  
         
         
   Wend
   ' Inicial fechamento
    AcrescimoDesconto = "D" 'Desconto

    
    'Verifica se o desconto é por valor ou por percentual
  
        TipoAcrescimoDesconto = "$" 'valor
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = tiraVirgula(Format(DescNota, "###.00"))
    End If
    
    retorno = Bematech_FI_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtvalor)
    
    
    
    
    ' Forma de Pagamento
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!Forma, 10)
    While Not data5.Recordset.EOF
           
           
          If Int(data5.Recordset!valor) = data5.Recordset!valor Then
            
            txtforma = Int(data5.Recordset!valor) & "00"
         Else
            
            txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
            
         End If
         
         retorno = Bematech_FI_EfetuaFormaPagamento(data5.Recordset!GRUPOFORMA, txtforma)
         data5.Recordset.MoveNext
    Wend
    
    txtMensagem = "Vendedor :" & Trim(txtFields(3)) & "-" & dbcombo3
             
    
    ' Fecha cupom
     retorno = Bematech_FI_TerminaFechamentoCupom(txtMensagem)
     
     Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
    End With
    
    
    Exit Function
    
dfjdfjk:
    MsgBox Err.Description
    Resume Next
End Function
Function tiraVirgula(cTexto As String) As String
         cTextoNovo = Trim(cTexto)
         cTextoSemVirgula = ""
         For i = 1 To Len(cTextoNovo)
             cLetra = Mid(cTextoNovo, i, 1)
             If cLetra <> "," And cLetra <> "." Then
                cTextoSemVirgula = cTextoSemVirgula + cLetra
             End If
         Next
         tiraVirgula = cTextoSemVirgula
End Function

Private Sub ImprimeCarne()
On Error GoTo sakjdsa

            impressora.ShowPrinter
            LogarRelatorio carne
            carne.SelectionFormula = "{parcorc.codigo}=" & datPrimaryRs.Recordset!Codigo & "  and {parcorc.data} <> #" & Month(date) & "/" & Day(date) & "/" & Year(date) & "# "
            carne.Action = 1
            
Exit Sub



sakjdsa:
MsgBox Err.Description
Resume Next

End Sub

Function InicializaUI() As Boolean
On Error GoTo KFJDKJ

Dim nCodigoUsuario As Integer
If Not InicializaUI_dcConferentes() Then Exit Function

If Not InicializaUI_dcEntregador() Then Exit Function

If VerificaAcesso("RespSetorEntrega", CInt(CodUsuario), True) = 1 Then
   nCodigoUsuario = CodUsuario
End If
If Not InicializaUI_dlRespEntrega(nCodigoUsuario) Then Exit Function



InicializaUI = True
Exit Function
KFJDKJ:
MsgBox Err.Description
End Function
Function InicializaUI_dcConferentes() As Boolean
On Error GoTo kdfjdkj

Set dcConferente.RowSource = dDaoDinnamus.GerarResultSet( _
"select distinct u.codigo,u.nome " & _
"    from usuario u " & _
"        inner join acessousuario au " & _
"            on au.codusuario=u.codigo " & _
"    where nomeopcao='Conferente' and au.acesso='S'")
dcConferente.BoundColumn = "codigo"
dcConferente.ListField = "nome"

InicializaUI_dcConferentes = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function
Function InicializaUI_dcEntregador() As Boolean
On Error GoTo kdfjdkj

Set dcEntregador.RowSource = dDaoDinnamus.GerarResultSet( _
"select distinct u.codigo,u.nome " & _
"    from usuario u " & _
"        inner join acessousuario au " & _
"            on au.codusuario=u.codigo " & _
"    where nomeopcao='Entregador' and au.acesso='S'")
dcEntregador.BoundColumn = "codigo"
dcEntregador.ListField = "nome"

InicializaUI_dcEntregador = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Function InicializaUI_dlRespEntrega(nCodigoUsuarioRespEntrega As Integer) As Boolean
On Error GoTo kdfjdkj


Set dlRespEntrega.RowSource = dDaoDinnamus.GerarResultSet( _
"select distinct u.codigo,u.nome " & _
"    from usuario u " & _
"        inner join acessousuario au " & _
"            on au.codusuario=u.codigo " & _
"    where nomeopcao='RespSetorEntrega' and au.acesso='S' " & IIf(nCodigoUsuarioRespEntrega > 0, "and u.codigo=" & nCodigoUsuarioRespEntrega, ""))
dlRespEntrega.BoundColumn = "codigo"
dlRespEntrega.ListField = "nome"

InicializaUI_dlRespEntrega = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function



Function Bloquear_Liberar_FormUnificacao(bSituacao As Boolean)
On Error GoTo aldkaldka

txtFields(2).Enabled = bSituacao
dbcombo1.Enabled = bSituacao
dbgrid3.Enabled = bSituacao
dbgrid1.EditActive = bSituacao
dbgrid2.Enabled = bSituacao
Command5.Enabled = bSituacao
Command2.Enabled = bSituacao
Perdescnota.Enabled = bSituacao
DescNota.Enabled = bSituacao
cmdConsultar.Enabled = bSituacao
estorno.Enabled = bSituacao
cmdAdd.Enabled = bSituacao
cmdDelete.Enabled = bSituacao
cmdUpdate.Enabled = bSituacao




Exit Function
aldkaldka:
MsgBox Err.Description
End Function


Function CalcularTotalBruto()
On Error GoTo kjdfkdj

tabela.RecordSource = "select * from Itensorc where docgerado=" & Val(docgerado) & "  ORDER BY IDUNICO"
tabela.Refresh
totalmov = 0
With tabela.Recordset
     If tabela.Recordset.AbsolutePosition + 1 > 0 Then
        .MoveFirst
        While Not .EOF
              totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
              .MoveNext
        Wend
        totalbruto = totalmov
     End If
End With

Exit Function

kjdfkdj:
MsgBox Err.Description

End Function


Private Sub txtIndiceSequenciamento_GotFocus()
SendKeys "{end}"
End Sub

Private Sub txtIndiceSequenciamento_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtIndiceSequenciamento_KeyUp(KeyCode As Integer, Shift As Integer)
Cotacao_KeyUp KeyCode, Shift
End Sub

Private Sub txtIndiceSequenciamento_LostFocus()
On Error GoTo skdjskj
If IsNumeric(txtIndiceSequenciamento) Then
    If CDbl(txtIndiceSequenciamento) <> nIndiceSequenciamentoPadrao Then
       If Not VerificarUsuarioPodeConsultaMovAnterior Then
          txtIndiceSequenciamento = nIndiceSequenciamentoPadrao
          txtIndiceSequenciamento.SetFocus
          Exit Sub
       End If
    End If
    txtSeq_KeyPress 13
    txtSeq.SetFocus
Else
    MsgBox "Informação digitada inconsistente", vbInformation
End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub txtSeq_GotFocus()
SendKeys "{end}"
End Sub

Private Sub txtSeq_KeyPress(KeyAscii As Integer)
On Error GoTo aksdjask

If KeyAscii = 13 Then
    If Len(Trim(txtSeq)) > 0 Then
        If Not IsNumeric(txtSeq) Then
            MsgBox "O Valor da sequencia informada é inválido !!!", vbExclamation
            Exit Sub
        End If
    Else
        Cotacao = ""
        Cotacao_KeyPress 13
        Exit Sub
    End If
    
    If Not IsNumeric(txtIndiceSequenciamento) Then
        MsgBox "O Valor do índice de sequenciamento informado é inválido !!!", vbExclamation
        Exit Sub
    End If
    
       Dim nCodigoCotacao As Double
       nCodigoCotacao = Atendimento_ConsultarCotacao_PeloSequencial(dDaoDinnamus, txtSeq, txtIndiceSequenciamento, Form1.lojaAtual.Recordset!Codigo)
       If nCodigoCotacao = 0 Then
          MsgBox "A Sequência informada não foi localizada", vbExclamation
          txtSequencia = ""
          txtSequencia.SetFocus
       Else
          Cotacao = nCodigoCotacao
          txtSeq = ""
          Cotacao_KeyPress 13
       End If
End If


Exit Sub
aksdjask:
MsgBox Err.Description
End Sub

Sub DefinirIndiceSequenciamento()
On Error GoTo dksjdkj

Dim bGerarPorData As Boolean

If IIf(IsNull(Form1.lojaAtual.Recordset!TipoResetSequencialVenda), 0, Form1.lojaAtual.Recordset!TipoResetSequencialVenda) = 1 Then
   bGerarPorData = True
End If

txtIndiceSequenciamento = Atendimento_VerificarIndiceSequenciamento(dDaoDinnamus, bGerarPorData, IIf(Not IsDate(MaskEdBox1), date, MaskEdBox1))
nIndiceSequenciamentoPadrao = txtIndiceSequenciamento
Exit Sub
dksjdkj:
MsgBox Err.Description
End Sub

Private Sub txtSeq_KeyUp(KeyCode As Integer, Shift As Integer)
Cotacao_KeyUp KeyCode, Shift
End Sub
