VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form Orcamento 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "1"
   ClientHeight    =   8970
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11985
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
   Icon            =   "Orcamento.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   Moveable        =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "Orcamento.frx":1CFA
      Height          =   2985
      Left            =   5850
      TabIndex        =   6
      Top             =   975
      Visible         =   0   'False
      Width           =   5895
      _ExtentX        =   10398
      _ExtentY        =   5265
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   -2147483643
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
         Name            =   "Arial"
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
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   5040
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "Orcamento.frx":1D0E
      Height          =   2700
      Left            =   240
      TabIndex        =   7
      Top             =   1800
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   4763
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14941951
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      ColumnCount     =   10
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Produto [Alt+P] ORDENA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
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
      BeginProperty Column02 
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
      BeginProperty Column03 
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
      BeginProperty Column04 
         DataField       =   "quantidade"
         Caption         =   "Qt."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "#####0.####"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "preco"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "descp"
         Caption         =   "% Desc"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column07 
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
      BeginProperty Column08 
         DataField       =   "total"
         Caption         =   "Total"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   "tabela"
         Caption         =   "Tb"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   """R$ ""#.##0"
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
            ColumnWidth     =   4080,189
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   555,024
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   555,024
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   569,764
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column08 
            Locked          =   -1  'True
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column09 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   945,071
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "Orcamento.frx":1D22
      Height          =   3915
      Left            =   6600
      TabIndex        =   11
      Top             =   4500
      Visible         =   0   'False
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   6906
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   -2147483643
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "Cor"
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
      BeginProperty Column01 
         DataField       =   "Tamanho"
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
      BeginProperty Column02 
         DataField       =   "REFERENCIA"
         Caption         =   "Referência"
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
         DataField       =   "Venda"
         Caption         =   "Preço"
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
         DataField       =   "estoque"
         Caption         =   "Estoque"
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
            DividerStyle    =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   464,882
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1440
         EndProperty
         BeginProperty Column03 
            DividerStyle    =   1
            ColumnWidth     =   780,095
         EndProperty
         BeginProperty Column04 
            DividerStyle    =   1
            ColumnWidth     =   959,811
         EndProperty
      EndProperty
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
      Left            =   9555
      TabIndex        =   12
      Top             =   4725
      Visible         =   0   'False
      Width           =   1455
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "Orcamento.frx":1D3F
      Height          =   2310
      Left            =   6705
      TabIndex        =   13
      Top             =   4725
      Visible         =   0   'False
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   4075
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   -2147483643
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Opções de Pagamento                     "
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
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3165,166
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedevolver 
      Bindings        =   "Orcamento.frx":1D54
      Height          =   2685
      Left            =   270
      TabIndex        =   8
      Top             =   1815
      Visible         =   0   'False
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   4736
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14941951
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   10
      BeginProperty Column00 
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
      BeginProperty Column01 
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
      BeginProperty Column02 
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
      BeginProperty Column03 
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
      BeginProperty Column04 
         DataField       =   "quantidade"
         Caption         =   "Qtd."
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
      BeginProperty Column05 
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
      BeginProperty Column06 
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
      BeginProperty Column07 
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
      BeginProperty Column08 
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
      BeginProperty Column09 
         DataField       =   "tabela"
         Caption         =   "Tabela"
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
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   3509,858
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   659,906
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   585,071
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   585,071
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column08 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   1500,095
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton admTEF 
      BackColor       =   &H00E0E0E0&
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1635
      MaskColor       =   &H00000000&
      Picture         =   "Orcamento.frx":1D71
      Style           =   1  'Graphical
      TabIndex        =   93
      Top             =   1050
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Frame famMensagem 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   11655
      TabIndex        =   91
      Top             =   4680
      Visible         =   0   'False
      Width           =   135
      Begin VB.Label lbMensagem 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "<<Texto>>"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   120
         TabIndex        =   92
         Top             =   360
         Width           =   4095
      End
      Begin VB.Image imgInformacao 
         Height          =   2535
         Left            =   0
         Picture         =   "Orcamento.frx":263F
         Top             =   0
         Width           =   4215
      End
   End
   Begin VB.CommandButton btVendedor 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cad. &Vendedor"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3915
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   90
      Top             =   1050
      Visible         =   0   'False
      Width           =   1755
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Troca"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   375
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   89
      Top             =   1050
      Width           =   1155
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Orçamento &Unificado"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1635
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   88
      Top             =   1050
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Frame fraTop 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      Height          =   360
      Left            =   15
      TabIndex        =   79
      Top             =   0
      Width           =   12015
      Begin VB.TextBox Txtfields 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   360
         Index           =   5
         Left            =   3900
         Locked          =   -1  'True
         TabIndex        =   86
         Top             =   30
         Width           =   1035
      End
      Begin VB.TextBox Cotacao 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   10890
         TabIndex        =   1
         Top             =   30
         Width           =   915
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryrs"
         Height          =   300
         Left            =   5520
         TabIndex        =   80
         Top             =   30
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   0
         ForeColor       =   16777215
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "hora"
         DataSource      =   "datPrimaryrs"
         Height          =   300
         Left            =   7480
         TabIndex        =   81
         Top             =   30
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   0
         ForeColor       =   16777215
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "hh:mm"
         PromptChar      =   "_"
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   240
         Left            =   3120
         TabIndex        =   87
         Top             =   60
         Width           =   735
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "|F12| - Ler Cotação Nº"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   240
         Left            =   8840
         TabIndex        =   85
         Top             =   60
         Width           =   2025
      End
      Begin VB.Label tipodocumento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Orçamento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   360
         Left            =   45
         TabIndex        =   84
         Top             =   -15
         Width           =   1680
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
         ForeColor       =   &H0080FFFF&
         Height          =   240
         Index           =   2
         Left            =   6960
         TabIndex        =   83
         Top             =   60
         Width           =   510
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
         ForeColor       =   &H0080FFFF&
         Height          =   240
         Index           =   1
         Left            =   5000
         TabIndex        =   82
         Top             =   60
         Width           =   495
      End
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "Orcamento.frx":5B02
      Height          =   3435
      Left            =   255
      TabIndex        =   10
      Top             =   4500
      Visible         =   0   'False
      Width           =   6345
      _ExtentX        =   11192
      _ExtentY        =   6059
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   -2147483643
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "Codigo"
         Caption         =   "Cod."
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
         DataField       =   "nome"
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
         DataField       =   "Localizacao"
         Caption         =   "Local"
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
         DataField       =   "unidade"
         Caption         =   "UN"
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
         MarqueeStyle    =   4
         BeginProperty Column00 
            ColumnWidth     =   659,906
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3825,071
         EndProperty
         BeginProperty Column02 
            Alignment       =   2
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   374,74
         EndProperty
      EndProperty
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000005&
      Height          =   540
      Left            =   255
      TabIndex        =   9
      Top             =   7935
      Visible         =   0   'False
      Width           =   6375
   End
   Begin VB.Frame fraClientes 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Cliente - <F10>"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1020
      Left            =   5775
      TabIndex        =   40
      Top             =   375
      Width           =   6015
      Begin MSMask.MaskEdBox cpfcliente 
         Height          =   315
         Left            =   585
         TabIndex        =   97
         Top             =   630
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "999.999.999-99"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Consultar &Cliente |F8|"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3900
         MaskColor       =   &H00000000&
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   630
         Width           =   2025
      End
      Begin VB.TextBox RGCLIENTE 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2640
         TabIndex        =   41
         Top             =   630
         Width           =   1170
      End
      Begin VB.TextBox Txtfields 
         DataField       =   "codcliente"
         DataSource      =   "datPrimaryRS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   2
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   780
      End
      Begin VB.TextBox dbcombo1 
         DataField       =   "cliente"
         DataSource      =   "datPrimaryRS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   915
         TabIndex        =   5
         Top             =   240
         Width           =   5010
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CPF"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   3
         Left            =   120
         TabIndex        =   44
         Top             =   667
         Width           =   450
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RG"
         ForeColor       =   &H00000000&
         Height          =   240
         Index           =   6
         Left            =   2280
         TabIndex        =   43
         Top             =   667
         Width           =   345
      End
   End
   Begin MSMask.MaskEdBox totalbruto2 
      Height          =   285
      Left            =   10020
      TabIndex        =   35
      Top             =   2940
      Visible         =   0   'False
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   503
      _Version        =   393216
      BackColor       =   16777215
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command67 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Saídas Cx."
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
      Left            =   5370
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton Command61 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cai&xa"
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
      Left            =   4095
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton pagamentos 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Recebimentos"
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
      Left            =   255
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   8625
      Visible         =   0   'False
      Width           =   1310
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
      Left            =   1545
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   8625
      Visible         =   0   'False
      Width           =   1270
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
      Left            =   2820
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   8625
      Visible         =   0   'False
      Width           =   1270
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
      Left            =   6645
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8625
      Width           =   1270
   End
   Begin MSMask.MaskEdBox Perdescnota 
      DataField       =   "percdesc"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   9495
      TabIndex        =   15
      Top             =   6090
      Width           =   2130
      _ExtentX        =   3757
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
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   "_"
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
      Left            =   9195
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   8625
      Width           =   1270
   End
   Begin MSMask.MaskEdBox totalmov 
      Height          =   960
      Left            =   8205
      TabIndex        =   26
      Top             =   7560
      Width           =   3405
      _ExtentX        =   6006
      _ExtentY        =   1693
      _Version        =   393216
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;-R$#,##0.00"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Apaga Item |F11|"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   10275
      TabIndex        =   20
      Top             =   4530
      Width           =   1515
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
      Left            =   7905
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   8625
      Width           =   1270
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
      Left            =   10470
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   8625
      Width           =   1270
   End
   Begin MSMask.MaskEdBox DescNota 
      DataField       =   "desconto"
      DataSource      =   "datPrimaryrs"
      Height          =   315
      Left            =   9495
      TabIndex        =   16
      Top             =   6750
      Width           =   2130
      _ExtentX        =   3757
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
      Left            =   9495
      TabIndex        =   24
      Top             =   5385
      Width           =   2130
      _ExtentX        =   3757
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
   Begin VB.CommandButton mudartudo 
      Caption         =   "&+"
      Height          =   300
      Left            =   11370
      TabIndex        =   37
      ToolTipText     =   "Modifica todos os preços dos Produtos abaixo"
      Top             =   1545
      Width           =   420
   End
   Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
      Bindings        =   "Orcamento.frx":5B17
      Height          =   330
      Left            =   9255
      TabIndex        =   27
      Top             =   1545
      Width           =   2130
      _ExtentX        =   3757
      _ExtentY        =   582
      _Version        =   393216
      ListField       =   "Descricao"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox Text2 
      DataField       =   "ENTREGA"
      DataSource      =   "datPrimaryrs"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2055
      TabIndex        =   76
      Text            =   "Text2"
      Top             =   2940
      Visible         =   0   'False
      Width           =   1860
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Objetos do Formulário"
      Height          =   735
      Left            =   735
      TabIndex        =   45
      Top             =   3240
      Visible         =   0   'False
      Width           =   3975
      Begin VB.Timer tempo 
         Interval        =   1000
         Left            =   0
         Top             =   0
      End
      Begin VB.TextBox TIPO 
         Height          =   360
         Left            =   2760
         TabIndex        =   62
         Text            =   "Escolhido"
         Top             =   240
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.TextBox NAOSAI 
         Height          =   360
         Left            =   2040
         TabIndex        =   61
         Text            =   "Text3"
         Top             =   240
         Visible         =   0   'False
         Width           =   510
      End
      Begin VB.TextBox SOORC 
         Height          =   360
         Left            =   2400
         TabIndex        =   60
         Text            =   "N"
         Top             =   240
         Visible         =   0   'False
         Width           =   510
      End
      Begin VB.TextBox naofaz 
         Height          =   360
         Left            =   2640
         TabIndex        =   59
         Text            =   "Text3"
         Top             =   240
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox TABELAATIVA 
         Alignment       =   1  'Right Justify
         Height          =   360
         Left            =   1920
         TabIndex        =   58
         Top             =   240
         Visible         =   0   'False
         Width           =   1035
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
         Left            =   2760
         TabIndex        =   57
         Top             =   360
         Visible         =   0   'False
         Width           =   900
      End
      Begin VB.TextBox Txtfields 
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
         Left            =   2400
         TabIndex        =   56
         Top             =   240
         Visible         =   0   'False
         Width           =   1185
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
         Left            =   720
         TabIndex        =   55
         Text            =   "Text3"
         Top             =   240
         Visible         =   0   'False
         Width           =   600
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
         Left            =   720
         TabIndex        =   54
         Text            =   "Text3"
         Top             =   240
         Visible         =   0   'False
         Width           =   600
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
         Left            =   2520
         TabIndex        =   53
         Text            =   "Text1"
         Top             =   240
         Visible         =   0   'False
         Width           =   735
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
         Left            =   1440
         TabIndex        =   52
         Top             =   240
         Visible         =   0   'False
         Width           =   810
      End
      Begin VB.Timer Timer2 
         Enabled         =   0   'False
         Interval        =   500
         Left            =   840
         Top             =   240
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
         Left            =   720
         TabIndex        =   51
         Top             =   240
         Visible         =   0   'False
         Width           =   735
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
         Left            =   720
         TabIndex        =   50
         Text            =   "S"
         Top             =   240
         Visible         =   0   'False
         Width           =   810
      End
      Begin VB.TextBox Txtfields 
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
         Left            =   720
         TabIndex        =   49
         Top             =   240
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.TextBox Txtfields 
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
         Left            =   720
         TabIndex        =   48
         Top             =   240
         Visible         =   0   'False
         Width           =   1185
      End
      Begin VB.TextBox codorc 
         Height          =   360
         Left            =   720
         TabIndex        =   47
         Top             =   240
         Visible         =   0   'False
         Width           =   510
      End
      Begin VB.TextBox CONSULTARAPIDA 
         DataSource      =   " "
         Height          =   360
         Left            =   960
         TabIndex        =   46
         Top             =   240
         Visible         =   0   'False
         Width           =   360
      End
      Begin MSComDlg.CommonDialog IMPRESSORA 
         Left            =   120
         Top             =   240
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         CancelError     =   -1  'True
      End
      Begin MSAdodcLib.Adodc tabeladegrades 
         Height          =   360
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc data1 
         Height          =   345
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc data4 
         Height          =   330
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc data5 
         Height          =   345
         Left            =   720
         Top             =   240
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
         RecordSource    =   "select * from pagtoorc where idunico IS NULL"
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
         Left            =   720
         Top             =   240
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
         RecordSource    =   "select * from parcorc where idunico IS NULL"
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
      Begin MSAdodcLib.Adodc data3 
         Height          =   330
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc adoConsultas 
         Height          =   345
         Left            =   720
         Top             =   240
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
         RecordSource    =   ""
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
         Left            =   720
         Top             =   240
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
         RecordSource    =   "SELECT * FROM TiposdePagamentos WHERE Codigo = NULL"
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBString     =   "Provider=SQLOLEDB.1;Password=SA;Persist Security Info=True;User ID=SA;Initial Catalog=PRINCIPAL;Data Source=MATRIZ"
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   "SELECT * FROM CAIXA WHERE CODIGO IS NULL"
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
      Begin MSAdodcLib.Adodc DATA8 
         Height          =   360
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc cheques 
         Height          =   360
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc tabeladepreco 
         Height          =   345
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc baixarec 
         Height          =   360
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc CANCELAMENTO 
         Height          =   360
         Left            =   720
         Top             =   240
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
      Begin MSAdodcLib.Adodc ItensADevolver 
         Height          =   345
         Left            =   720
         Top             =   240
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
         RecordSource    =   "select * from itensdevolvidos  where codigo is null"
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
      Begin MSAdodcLib.Adodc tabela2 
         Height          =   345
         Left            =   720
         Top             =   240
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
         RecordSource    =   "select * from itensdevolvidos  where codigo is null"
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
      Begin MSAdodcLib.Adodc adoGeral 
         Height          =   345
         Left            =   720
         Top             =   240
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
         RecordSource    =   "select * from dadosrelatorio"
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
      Begin Crystal.CrystalReport carne 
         Left            =   240
         Top             =   120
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
   End
   Begin VB.Frame fraFormaPG 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   4130
      Left            =   210
      TabIndex        =   63
      Top             =   4440
      Width           =   7365
      Begin VB.CommandButton Command10 
         Caption         =   "&Observações da Nota"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   280
         Left            =   45
         TabIndex        =   98
         Top             =   3810
         Width           =   2580
      End
      Begin MSDataGridLib.DataGrid dbgrid3 
         Bindings        =   "Orcamento.frx":5B33
         Height          =   1275
         Left            =   45
         TabIndex        =   67
         Top             =   540
         Width           =   7140
         _ExtentX        =   12594
         _ExtentY        =   2249
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   14941951
         HeadLines       =   1
         RowHeight       =   17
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
            Name            =   "Arial"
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
               ColumnWidth     =   720
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   2505,26
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
            EndProperty
         EndProperty
      End
      Begin MSMask.MaskEdBox MaskEdBox3 
         DataField       =   "data"
         DataSource      =   "data7"
         Height          =   285
         Left            =   3240
         TabIndex        =   64
         Top             =   2070
         Visible         =   0   'False
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   503
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSDataGridLib.DataGrid dbgrid2 
         Bindings        =   "Orcamento.frx":5B47
         Height          =   1440
         Left            =   45
         TabIndex        =   66
         Top             =   2070
         Width           =   7140
         _ExtentX        =   12594
         _ExtentY        =   2540
         _Version        =   393216
         BackColor       =   14941951
         HeadLines       =   1
         RowHeight       =   17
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
            Name            =   "Arial"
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
               ColumnWidth     =   1709,858
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2684,977
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1890,142
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton Command8 
         Caption         =   "| F7 | Lista formas de Pgto "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   280
         Left            =   45
         TabIndex        =   71
         Top             =   3510
         Width           =   2580
      End
      Begin VB.CommandButton Command2 
         Caption         =   "A&pagar Forma"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   280
         Left            =   5505
         Style           =   1  'Graphical
         TabIndex        =   69
         Top             =   285
         Width           =   1680
      End
      Begin VB.CommandButton Command5 
         Caption         =   "&Mudar Data"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   280
         Left            =   5955
         Style           =   1  'Graphical
         TabIndex        =   68
         Top             =   1815
         Width           =   1230
      End
      Begin MSMask.MaskEdBox vlinformado 
         Height          =   300
         Left            =   6015
         TabIndex        =   65
         Top             =   3465
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   529
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
      Begin MSAdodcLib.Adodc data10 
         Height          =   330
         Left            =   1920
         Top             =   1320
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
      Begin MSMask.MaskEdBox vlAreceber 
         Height          =   300
         Left            =   6015
         TabIndex        =   70
         Top             =   3765
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   529
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Forma de Pagamento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   45
         TabIndex        =   75
         Top             =   285
         Width           =   7125
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   4410
         TabIndex        =   73
         Top             =   3495
         Width           =   1620
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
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
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   4410
         TabIndex        =   72
         Top             =   3795
         Width           =   1620
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Descrição das Parcelas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   45
         TabIndex        =   74
         Top             =   1815
         Width           =   7140
      End
   End
   Begin VB.Frame fraVendedores 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Vendedor"
      ForeColor       =   &H00000000&
      Height          =   615
      Left            =   255
      TabIndex        =   39
      Top             =   375
      Width           =   5415
      Begin VB.TextBox Txtfields 
         DataField       =   "codvendedor"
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
         Height          =   315
         Index           =   3
         Left            =   600
         TabIndex        =   2
         Top             =   240
         Width           =   645
      End
      Begin MSDataListLib.DataCombo dbcombo3 
         Bindings        =   "Orcamento.frx":5B5B
         DataField       =   "vendedor"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   2040
         TabIndex        =   3
         Top             =   240
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "nome"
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
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cod."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   120
         TabIndex        =   78
         Top             =   277
         Width           =   435
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   1320
         TabIndex        =   77
         Top             =   277
         Width           =   555
      End
   End
   Begin VB.CheckBox fltControleEstoque 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Ativa Controle de Estoque"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2175
      TabIndex        =   94
      Top             =   1560
      Width           =   2415
   End
   Begin VB.CheckBox modocheckout 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Ativa Venda Rápida"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4575
      TabIndex        =   95
      Top             =   1560
      Width           =   1815
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Observações da Nota"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   280
      Left            =   255
      TabIndex        =   96
      Top             =   8265
      Width           =   2580
   End
   Begin VB.Shape shBarraE 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8445
      Left            =   15
      Top             =   240
      Width           =   180
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      Caption         =   "<F5> Tabela de Preço"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   6975
      TabIndex        =   28
      Top             =   1560
      Width           =   2385
   End
   Begin VB.Label msg 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   225
      Left            =   8295
      TabIndex        =   38
      Top             =   4530
      Width           =   1920
   End
   Begin VB.Label ROTULOTOTAL 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      Caption         =   "TOTAL DEVOLVIDO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   7935
      TabIndex        =   36
      Top             =   2940
      Visible         =   0   'False
      Width           =   2130
   End
   Begin VB.Label rotulodevolver 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      Caption         =   "Itens Devolvidos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   255
      TabIndex        =   34
      Top             =   1560
      Visible         =   0   'False
      Width           =   1800
   End
   Begin VB.Shape shBarraSub 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   15
      Top             =   8595
      Width           =   12345
   End
   Begin VB.Shape shBarraD 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8460
      Left            =   11820
      Top             =   240
      Width           =   180
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Total Bruto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   9495
      TabIndex        =   25
      Top             =   5070
      Width           =   2115
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Vlr. Desconto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   9495
      TabIndex        =   23
      Top             =   6495
      Width           =   2115
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "|F6| % Desconto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   9495
      TabIndex        =   22
      Top             =   5760
      Width           =   2115
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "TOTAL GERAL"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   8205
      TabIndex        =   19
      Top             =   7320
      Width           =   3390
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   4155
      Left            =   7995
      Top             =   4470
      Visible         =   0   'False
      Width           =   165
   End
   Begin VB.Image LOGOCOTACAO 
      Height          =   3945
      Left            =   255
      Stretch         =   -1  'True
      Top             =   4500
      Visible         =   0   'False
      Width           =   7725
   End
   Begin VB.Label rotuloescolhidos 
      Alignment       =   2  'Center
      BackColor       =   &H00404040&
      Caption         =   "Itens Escolhidos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   255
      TabIndex        =   21
      Top             =   1560
      Width           =   1785
   End
End
Attribute VB_Name = "Orcamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CNOME
Public bPodeLiberarVendaAcimaDoLimite As Boolean
Public bPodeLiberarVendaCredAtraso As Boolean
Public nCodigoClienteVendaLiberada As Integer
Public cObsNota As String
Private saidagrade As Integer
Public vVendaSemEstoque As Boolean
Public vEfetivandoVenda As Boolean
Public vControleImpressao As Boolean
Private GeraPrimeiro As Integer
Private GeraSegundo As Integer
Private naoletecla As Integer
Private NumRegSele As Integer
Public lFazLeitura  As Integer
Public nConcomitante As Integer
Public AtualizaGradeDevolver As Integer
Public nOrdem As Integer
Public vCodigoControleCX  As String 'Codigo de controle para a identificação dos lançamentos no caixa
Public bNaoImprimirCupom As Boolean
Public StatusRel As String
Public EntrandoEmVendaTEF  As Integer
Public ncodgardeproduto As String
Public nClientePadrao As String
Public cNomeCliente As String
Public dPrimeiroVencimento As Date
Public nParcelasAReceber As Integer


Public Sub modela_tela()
On Error GoTo Erro
        DoEvents
        If gradedevolver.Visible = True Then
            ItensADevolver.Refresh
            If ItensADevolver.Recordset.RecordCount > 0 Then
                Exit Sub
            End If
        End If
        
        Txtfields(5).Visible = False
        MaskEdBox1.Visible = False
        MaskEdBox2.Visible = False
        Cotacao.Visible = False
        dbgrid1.Visible = False
        fraClientes.Visible = False
        fraVendedores.Visible = False
        fraFormaPG.Visible = False
        
        gradedevolver.Height = 1140
        gradedevolver.Visible = False
        rotulodevolver.Visible = False
        totalbruto2.Visible = False
        ROTULOTOTAL.Visible = False
        totalbruto2 = 0
        dbgrid1.Top = 1830
        dbgrid1.Height = 2700
        rotuloescolhidos.Top = 1560
        shBarraD.Left = Me.Width - shBarraD.Width
        shBarraD.Height = Me.Height - fraTop.Height
        shBarraE.Height = Me.Height - fraTop.Height
        shBarraSub.Top = Me.Height - shBarraSub.Height
        pagamentos.Top = shBarraSub.Top + 20
        pagamentos.Width = (Me.Width - 500) / 9
        estorno.Top = pagamentos.Top
        estorno.Width = pagamentos.Width
        estorno.Left = pagamentos.Left + estorno.Width
        reimprimir.Top = pagamentos.Top
        reimprimir.Width = pagamentos.Width
        reimprimir.Left = estorno.Left + reimprimir.Width
        Command61.Top = pagamentos.Top
        Command61.Width = pagamentos.Width
        Command61.Left = reimprimir.Left + Command61.Width
        Command67.Top = pagamentos.Top
        Command67.Width = pagamentos.Width
        Command67.Left = Command61.Left + Command67.Width
        cmdadd.Top = pagamentos.Top
        cmdadd.Width = pagamentos.Width
        cmdadd.Left = Command67.Left + cmdadd.Width
        cmdUpdate.Top = pagamentos.Top
        cmdUpdate.Width = pagamentos.Width
        cmdUpdate.Left = cmdadd.Left + cmdUpdate.Width
        cmdDelete.Top = pagamentos.Top
        cmdDelete.Width = pagamentos.Width
        cmdDelete.Left = cmdUpdate.Left + cmdDelete.Width
        cmdClose.Top = pagamentos.Top
        cmdClose.Width = pagamentos.Width
        cmdClose.Left = cmdDelete.Left + cmdClose.Width
        
        Txtfields(5).Visible = True
        MaskEdBox1.Visible = True
        MaskEdBox2.Visible = True
        Cotacao.Visible = True
        dbgrid1.Visible = True
        fraClientes.Visible = True
        fraVendedores.Visible = True
        fraFormaPG.Visible = True
        
        If tipodocumento = "Orçamento" Then
            Txtfields(5).Visible = True
            Txtfields(1).Visible = False
            Txtfields(4).Visible = False
            Command6.Visible = True
            pagamentos.Visible = True
            MaskEdBox3.Visible = True
            estorno.Visible = True
            reimprimir.Visible = True
            btVendedor.Visible = True
        ElseIf tipodocumento = "Cotação" Then
            Command7.Visible = False '****** Butão de Troca
            Command6.Visible = False '****** Butão de Unificação
            Label9.Visible = False
            Label10.Visible = False
            vlinformado.Visible = False
            vlAreceber.Visible = False
            Text2.Visible = False
            Txtfields(1).Visible = False
            Txtfields(4).Visible = False
            Command61.Visible = False
            Command67.Visible = False
            
            If Not Form1.lojaAtual.Recordset!exibirclientescotacao Then
                fraClientes.Visible = False
            End If
            If Not Form1.lojaAtual.Recordset!possibilitaalteracaocotacao Then
                Cotacao.Visible = False
                Label8.Visible = False
            End If
            If Form1.lojaAtual.Recordset!descontomaximo = 0 Then
                dbgrid1.Columns(6).Locked = True
                dbgrid1.Columns(7).Locked = True
            End If
            If Not Form1.lojaAtual.Recordset!formadepagamentocotacao Then
               fraFormaPG.Visible = False
            End If
        
            If Form1.lojaAtual.Recordset!ConsultaVendasCotacao Then
               Command67.Visible = True
               Command67.Caption = "Con&sulta"
            End If
        
            If Not IsNull(Form1.lojaAtual.Recordset!caminhologo) Then
               If Len(Trim(Form1.lojaAtual.Recordset!caminhologo)) > 0 Then
                  LOGOCOTACAO.Visible = True
                  Shape1.Visible = True
                  LOGOCOTACAO.Picture = LoadPicture(Form1.lojaAtual.Recordset!caminhologo)
               End If
            End If
        
        ElseIf tipodocumento = "Venda" Then
                Txtfields(5).Visible = True
                Txtfields(1).Visible = False
                pagamentos.Visible = True
                MaskEdBox3.Visible = True
                estorno.Visible = True
                reimprimir.Visible = True
                If Form1.ControleTEF = "S" Then
                    admTEF.Visible = True
                End If
        End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub admTEF_Click()
On Error GoTo dkfjdkfj
   If bSituacaoTransacaoTef = 2 Then
        MsgBox "Não é possivel Acionar a Administração TEF neste modo " & vbCrLf & vbCrLf & "(TROCA DE FORMA DE PAGAMENTO CUPOM-TEF)." & vbCrLf & vbCrLf & "Caso deseje utilizar este recurso, CANCELE A VENDA. !!!!", vbExclamation
        dbgrid3.SetFocus
        SendKeys "{END}"
        Exit Sub
   End If
   
   naofaz = "S"
   EntrandoEmVendaTEF = 1
   BloqueiaCampos (False)
   Me.Enabled = False
   admTEF.Enabled = False
   
   nRet = AcionaAdministracao()
   
   EntrandoEmVendaTEF = 0
   admTEF.Enabled = True
   Me.Enabled = True
   BloqueiaCampos (True)
   admTEF.SetFocus
Exit Sub
dkfjdkfj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub admTEF_KeyUp(KeyCode As Integer, Shift As Integer)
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                  dbgrid4.Visible = False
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
Exit Sub
errodbcombo1keyup:
MsgBox Err.Description, vbCritical, "DinnamuS"
Resume Next
End Sub

Private Sub btVendedor_Click()
On Error GoTo Erro
    
    naofaz = "S"
    frmvendedor.Show 1

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_Click()
On Error GoTo Erro

    If bSituacaoTransacaoTef = 2 Then
        MsgBox "Não é possivel incluir uma venda nova neste modo " & vbCrLf & vbCrLf & "(TROCA DE FORMA DE PAGAMENTO CUPOM-TEF)." & vbCrLf & vbCrLf & "CANCELE A VENDA. !!!!", vbExclamation
        dbgrid3.SetFocus
        SendKeys "{END}"
        Exit Sub
    End If
    
    bPodeLiberarVendaAcimaDoLimite = False
    bPodeLiberarVendaCredAtraso = False
    nCodigoClienteVendaLiberada = 0
    
    'If Form1.lojaAtual.Recordset!ConfirmaLimpar And vEfetivandoVenda = False Then
    '    If datPrimaryrs.Recordset.RecordCount > 0 Then
    '        adoConsultas.RecordSource = "Select SUM(preco)as Preco from itensorc where codigo=" & datPrimaryrs.Recordset!Codigo
    '        adoConsultas.Refresh
    '        If adoConsultas.Recordset!Preco > 0 Then
    '            If tipodocumento = "Orçamento" Then
    '                If MsgBox("O " & tipodocumento & " esta aberto e possui itens registrados." & vbCrLf & "VOCÊ DESEJA LIMPAR A TELA ?", vbQuestion + vbYesNo, "Dinnamus Automação") = vbNo Then
    '                    Exit Sub
    '                End If
    '            ElseIf tipodocumento = "Cotação" Or tipodocumento = "Venda" Then
    '                If MsgBox("A " & tipodocumento & " esta aberta e possui itens registrados." & vbCrLf & "VOCÊ DESEJA LIMPAR A TELA ?", vbQuestion + vbYesNo, "Dinnamus Automação") = vbNo Then
    '                    Exit Sub
    '                End If
    '            End If
    '        End If
    '    End If
    ''End If

    Me.Enabled = True
    modela_tela
    nConcomitante = 0
    bNaoImprimirCupom = True
    bSituacaoTransacaoTef = 0
    BloqueiaCampos (True)
    
    With datPrimaryRs.Recordset
        DoEvents
        datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
        datPrimaryRs.Refresh
        .AddNew
        Txtfields(5) = !Codigo
        !feito = "N"
        !Data = Date
        !Hora = Str(Time)
        !codmov = "2"
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        !nomemov = "Saída por Venda"
        !tipomov = "S"
        cNomeCliente = ""
        nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
        If IsNull(nClientePadrao) = False And nClientePadrao > 0 Then
            cNomeCliente = RetornaNomeCliente(nClientePadrao)
            !codcliente = IIf(nClientePadrao = 0, 0, nClientePadrao)
            Txtfields(2) = IIf(nClientePadrao = 0, 0, nClientePadrao)
            !cliente = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
            dbcombo1 = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
        Else
            !codcliente = 0
            Txtfields(2) = 0
            !cliente = "** Consumidor **"
            dbcombo1 = "** Consumidor **"
        End If
        .Update
        vlinformado = 0
        vlAreceber = 0
        Txtfields(5) = !Codigo
        .Requery
    End With
    datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Txtfields(5))
    datPrimaryRs.Refresh
    data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & " ORDER BY IDUNICO"
    data1.Refresh
    ItensADevolver.RecordSource = "select * from ITENSDEVOLVIDOS where codigo=" & Val(Txtfields(0)) & " ORDER BY IDUNICO"
    ItensADevolver.Refresh
    If Not UsuarioCaixa Or CodUsuarioCaixaVenda = 0 Then
        Txtfields(3).Enabled = True
        Txtfields(3).Visible = True
        Txtfields(3).SetFocus
    Else
        If tipodocumento <> "Cotação" Then
            DoEvents
            With Form1.lojaAtual.Recordset
                If !FocoInicial = "1" Then
                    Txtfields(3).SetFocus
                ElseIf !FocoInicial = "2" Then
                    Txtfields(3).SetFocus
                    Txtfields(3).Text = CodUsuarioCaixaVenda
                    txtFields_LostFocus (3)
                    dbgrid1.Refresh
                    dbgrid1.SetFocus
                    SendKeys "{home}" + "{enter}"
                ElseIf !FocoInicial = "3" Then
                    DoEvents
                    Txtfields(3).SetFocus
                    Txtfields(3).Text = CodUsuarioCaixaVenda
                    txtFields_LostFocus (3)
                    Cotacao.SetFocus
                    Cotacao.SelLength = Len(Cotacao)
                Else
                    Txtfields(3).SetFocus
                End If
            End With
        Else
            Txtfields(3).SetFocus
        End If
    End If
        
    vControleImpressao = False
    AtualizaGradeDevolver = 0
    totalmov = 0
    totalbruto = 0
    totalbruto2 = 0
        
Exit Sub
Erro:
MsgBox Err.Description & " - Nova Venda"
Resume Next
End Sub


Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub chaveidprod_Change()
On Error GoTo erkjek
                If data10.Recordset.AbsolutePosition > 0 Then
                    If IsNull(ncodgardeproduto) = True Or Val(ncodgardeproduto) <= 0 Then
                        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                        tabeladegrades.Refresh
                    Else
                        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.CHAVEUNICA=" & ncodgardeproduto & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                        tabeladegrades.Refresh
                    End If
                    AjustaGridDeItens
                    
                    gradedeprodutos.Refresh
                End If
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub
Sub AjustaGridDeItens()
On Error Resume Next
                    gradedeprodutos.Columns(0).Caption = "Cor"
                    gradedeprodutos.Columns(0).Width = 1000
                    gradedeprodutos.Columns(1).Caption = "Tam"
                    gradedeprodutos.Columns(1).Width = 500
                    
                    gradedeprodutos.Columns(2).Caption = "Referencia"
                    gradedeprodutos.Columns(2).Width = 1400
                    gradedeprodutos.Columns(3).NumberFormat = ""
                     
                    
                    
                    gradedeprodutos.Columns(3).Caption = "Preço"
                    gradedeprodutos.Columns(3).Width = 900
                    gradedeprodutos.Columns(3).NumberFormat = "0.00 "
                    gradedeprodutos.Columns(3).Alignment = dbgRight
                    gradedeprodutos.Columns(4).Caption = "Estoque"
                    gradedeprodutos.Columns(4).Width = 800
                    gradedeprodutos.Columns(4).NumberFormat = "0.00 "
                    gradedeprodutos.Columns(4).Alignment = dbgRight
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ksjdksjk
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
ksjdksjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
                   
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdkjskdjs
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
sdkjskdjs:
MsgBox Err.Description
Resume Next

End Sub

Private Sub codpg_GotFocus()
On Error GoTo kdjaskdjask
If grdDataGrid.Visible Then
With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        nTotalFormas = 0
        While Not .EOF
                   nTotalFormas = nTotalFormas + !valor
                  .MoveNext
        Wend
        If nTotalFormas = CCur(totalmov) Then
          
           grdDataGrid.Visible = False
           codpg.Visible = False
            MsgBox UCase("O Valor da nota ja foi distribuido na(s) forma(s) de pagamento"), vbExclamation
           dbgrid3.SetFocus
           
        End If
     End If
End With

End If
Exit Sub
kdjaskdjask:
MsgBox Err.Description
Resume Next
End Sub


Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 Then
   With data11.Recordset
         
        data11.Recordset.MoveFirst
        data11.Recordset.Find ("codigo='" & Val(codpg) & "'")
        If Not .EOF Then
           grdDataGrid.SetFocus
           SendKeys "{enter}"
           
        Else
           MsgBox "Codigo não encontrado"
        End If
   End With
   KeyAscii = 0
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
On Error GoTo Erro
            naofaz = "S"
        If Len(Trim(dbcombo1.Text)) > 0 And Trim(dbcombo1.Text) <> "** Consumidor **" Then
            If Len(Trim(Txtfields(2).Text)) > 0 And Trim(Txtfields(2).Text) <> 0 Then
                frmDetalhesClientes.vNomeCliente = dbcombo1.Text
                frmDetalhesClientes.vCodCliente = Txtfields(2).Text
                    frmDetalhesClientes.Show 1
            Else
                MsgBox "Digite o código do cliente.", vbInformation, "DinnamuS - Orçamento"
                Txtfields(2).SetFocus
            End If
        Else
            If MsgBox("DESEJA CADASTRAR UM NOVO CLIENTE?", vbYesNo + vbInformation, "DinnamuS - Orçamento/Cadastro de Cliente") = vbYes Then
                cadclientes.Show 1
            Else
                MsgBox "Escolha um cliente para realizar a consulta.", vbInformation, "DinnamuS - Orçamento"
                dbcombo1.SetFocus
            End If
            dbgrid1.SetFocus
        End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command10_Click()
On Error GoTo Erro
       If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
          Dim cObs As String
          cObs = InputBox("Digite o texto:", "Observações da Nota")
          If Len(Trim(cObs)) > 0 Then
             datPrimaryRs.Recordset!obs = cObs
             datPrimaryRs.Recordset.Update
          End If
       End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
On Error GoTo sjksjkd

    If data5.Recordset.AbsolutePosition > 0 Then
        With data7.Recordset
            If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                If !controle = data5.Recordset!controle Then
                    If data7.Recordset!Destino = "Cheques Recebidos" Then
                        ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Orcamento.Txtfields(0) & "'"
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
            End If
            If .RecordCount > 0 Then
                .MoveFirst
            End If
        End With
        If data5.Recordset.RecordCount = 1 Then
            data5.Recordset.MoveFirst
        End If
        data5.Recordset.Delete
        If data5.Recordset.RecordCount > 0 Then
            data5.Recordset.MoveFirst
        End If
    End If

Exit Sub
sjksjkd:
MsgBox Err.Description
Resume Next
             
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_Click()
On Error GoTo skjsjksd
                If tipodocumento = "Venda" And nConcomitante = 0 Then
                   ret = CancelarItem()
                End If
                    
                  With data1.Recordset
                        If Len(!IDUNICO) > 0 Then
                          .Delete
                             data1.Refresh
                             If .RecordCount = 0 Then
                                .AddNew
                                !Codigo = Val(Txtfields(0))
                                .Update
                                data1.Refresh
                                
                             End If
                      
                        End If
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
                         
                          nDescontoNota = 0
                         If Not IsNull(datPrimaryRs.Recordset!DESCONTO) Then
                            If IsNumeric(datPrimaryRs.Recordset!DESCONTO) Then
                               nDescontoNota = datPrimaryRs.Recordset!DESCONTO
                            End If
                         End If
                         
                         totalmov = totalmov - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)) - nDescontoNota
                         
                         
                         End If
                     End With
Exit Sub
skjsjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If KeyCode = vbKeyF2 Then
       cmdAdd_Click
ElseIf KeyCode = vbKeyF3 Then
       cmdUpdate_Click
ElseIf KeyCode = vbKeyF4 Then
        cmdDelete_Click
ElseIf KeyCode = vbKeyEscape Then
       cmdClose_Click
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command4_Click()
On Error GoTo Erro
       If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
          Dim cObs As String
          cObs = InputBox("Digite o texto:", "Observações da Nota")
          If Len(Trim(cObs)) > 0 Then
             cObsNota = cObs
              
          End If
       End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                 cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command5_GotFocus()
On Error GoTo DKDFJK
If data7.Recordset.RecordCount > 0 Then
    data7.Recordset.MoveFirst
    MaskEdBox3.SetFocus
End If

Exit Sub
DKDFJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command6_Click()
On Error GoTo Erro
        naofaz = "S"
        unificacao.Show 1
        Txtfields(3).SetFocus
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command7_Click()
On Error GoTo dfkfdjk
        If UCase(tipodocumento) <> "ORÇAMENTO" Then
           MsgBox "Troca somente permitida na tela de ORÇAMENTO", vbInformation, "Operação Negada"
           Exit Sub
        End If
        
        If gradedevolver.Visible = True Then
           If ItensADevolver.Recordset.RecordCount > 0 Then
              If MsgBox("O processo de Troca Rápida foi iniciado. Voce deseja cancelar essa operação?", vbYesNo, "Itens a Devolver") = vbYes Then
                 ItensADevolver.Recordset.MoveFirst
                 While Not ItensADevolver.Recordset.EOF
                    ItensADevolver.Recordset.Delete
                    ItensADevolver.Recordset.MoveFirst
                 Wend
                 totalbruto2.Text = 0
              Else
                 Exit Sub
              End If
           End If
          gradedevolver.Visible = False
          rotulodevolver.Visible = False
          totalbruto2.Visible = False
          ROTULOTOTAL.Visible = False
          totalbruto2 = 0
          totalmov = totalbruto
          Perdescnota_LostFocus
          DescNota_LostFocus
          dbgrid1.Top = 1830
          dbgrid1.Height = 2700
          rotuloescolhidos.Top = 1560
        Else
          dbgrid1.Top = 3180
          dbgrid1.Height = 1350
          rotuloescolhidos.Top = 2940
          gradedevolver.Visible = True
          rotulodevolver.Visible = True
          totalbruto2.Visible = True
          ROTULOTOTAL.Visible = True
          ItensADevolver.RecordSource = "select * from itensdevolvidos where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
          ItensADevolver.Refresh
      End If
      If gradedevolver.Visible = True Then
         gradedevolver.SetFocus
      End If
Exit Sub
dfkfdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command61_Click()
On Error GoTo Erro
 If tipodocumento <> "Cotação" Then
        naofaz = "S"
        ConsultaCaixa.Show 1
        dbgrid1.SetFocus
 End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command67_Click()
On Error GoTo Erro
 If tipodocumento <> "Cotação" Then
        naofaz = "S"
        Caixa.Show 1
        dbgrid1.SetFocus
 Else
    If Command67.Caption = "Con&sulta" And Len(Trim(Txtfields(3).Text)) > 0 And Len(Trim(dbcombo3.Text)) > 0 Then
        LiberarComSenha.vCodvendedor = Txtfields(3)
        LiberarComSenha.vLiberaConsulta = "S"
        LiberarComSenha.Show 1
    Else
        MsgBox "Escolha um vendedor antes de realizar a consulta.", vbCritical, "Vendedor não selecionado."
        Txtfields(3).SetFocus
    End If
 End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command7_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdkjskdjs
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
        If fraFormaPG.Visible = False Then
           fraFormaPG.Visible = True
           Command8_Click
        Else
           Command8_Click
        End If
    ElseIf KeyCode = vbKeyF8 Then
        Command1_Click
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
Exit Sub
sdkjskdjs:
MsgBox Err.Description
End Sub

Private Sub Command8_Click()
On Error GoTo Erro
If Len(Trim(totalmov)) > 0 Then
    If CCur(totalmov) <> 0 Then
        If dbcombo1 = "** Consumidor **" Then
           data11.RecordSource = "select * from [TiposdePagamentos] where UPPER(grupoforma)='1.1' AND (Bloqueado <> 1) OR (Bloqueado IS NULL) AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
            data11.RecordSource = "SELECT * FROM TiposdePagamentos WHERE (loja = " & Form1.lojaAtual.Recordset!Codigo & ") AND (DESTINO = 'Caixa' OR DESTINO = 'A Receber & Crediario' OR " & _
            "DESTINO = 'Cheques Recebidos' OR DESTINO = 'Cartao de Credito') AND (Bloqueado <> 1 OR Bloqueado IS NULL) AND (grupoforma = '1.1') ORDER BY grupoforma, Descricao"
        Else
            data11.RecordSource = "SELECT * FROM TiposdePagamentos WHERE (loja = " & Form1.lojaAtual.Recordset!Codigo & ") AND (DESTINO = 'Caixa' OR DESTINO = 'A Receber & Crediario' OR " & _
            "DESTINO = 'Cheques Recebidos' OR DESTINO = 'Cartao de Credito') AND (Bloqueado <> 1 OR Bloqueado IS NULL) ORDER BY grupoforma, Descricao"
        End If
        data11.Refresh
        grdDataGrid.Visible = True
        codpg.Visible = True
        codpg.SetFocus
    Else
       MsgBox "Nao existe nenhum produto faturado !!!", vbCritical, "Orçamento"
    End If
Else
   MsgBox "Nao existe nenhum produto faturado !!!", vbCritical, "Orçamento"
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command9_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Cotacao_KeyPress(KeyAscii As Integer)
On Error GoTo errork
If KeyAscii = 13 Then

    If Len(Trim(Cotacao)) = 0 Then
          naofaz = "S"
          ConsultaOrc.opcao = "C"
          ConsultaOrc.Show 1
          naofaz = "S"
          If Len(Trim(codorc)) > 0 Then
              Cotacao = Val(codorc)
          Else
             Exit Sub
          End If
    End If
    
   datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Cotacao) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
   datPrimaryRs.Refresh
   nConcomitante = 1
   With datPrimaryRs.Recordset
        If .RecordCount = 0 Then
           MsgBox "Cotação não Encontrada !!!!!"
           Cotacao = ""
        Else
            If !recebido = "S" Then
               MsgBox "A Cotação ja foi RECEBIDA!!!!!", vbInformation, "DiinamuS - Vendas"
               datPrimaryRs.RecordSource = "select * from dadosorc where codigo=NULL"
               datPrimaryRs.Refresh
               Exit Sub
            End If
            ItensADevolver.RecordSource = "select * from ITENSDEVOLVIDOS where codigo=" & Val(Txtfields(0)) & " order by IDUNICO"
            ItensADevolver.Refresh
            If ItensADevolver.Recordset.RecordCount > 0 Then
                dbgrid1.Top = 3180
                dbgrid1.Height = 1350
                rotuloescolhidos.Top = 2940
                gradedevolver.Visible = True
                rotulodevolver.Visible = True
                totalbruto2.Visible = True
                ROTULOTOTAL.Visible = True
            End If
            datPrimaryRs.Recordset!Data = Date
            datPrimaryRs.Recordset.Update
            If IsNull(!codcliente) = True Or !codcliente = 0 Then
                If Val(nClientePadrao) = 0 Then
                    Txtfields(2).Text = 0
                    dbcombo1.Text = "** Consumidor **"
                Else
                    Txtfields(2).Text = nClientePadrao
                    dbcombo1.Text = cNomeCliente
                End If
            End If
            Txtfields(2).SetFocus
            Txtfields(2).SelStart = 0
            Txtfields(2).SelLength = Len(Txtfields(2))
            Txtfields(5).Text = ""
            Txtfields(5).Text = datPrimaryRs.Recordset!Codigo
            tabela.RecordSource = "Select * from itensorc where codigo=" & Val(Txtfields(0))
            tabela.Refresh
            totalmov = 0
            With tabela.Recordset
                If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                 .MoveFirst
                 While Not .EOF
                       totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                       .MoveNext
                 Wend
                 nDescontoNota = 0
                 If Not IsNull(datPrimaryRs.Recordset!DESCONTO) Then
                    If IsNumeric(datPrimaryRs.Recordset!DESCONTO) Then
                       nDescontoNota = datPrimaryRs.Recordset!DESCONTO
                    End If
                 End If
                 totalbruto = totalmov
                 totalmov = CCur(totalmov) - nDescontoNota
                 End If
            End With
        End If
   End With
End If
Exit Sub

errork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Cotacao_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cpfcliente_KeyPress(KeyAscii As Integer)
On Error GoTo skjdaskjd
        If KeyAscii = 13 Then
           data4.RecordSource = "SELECT * FROM CLIENTES WHERE ltrim(rtrim(replace(replace(CPF,'.',''),'-','')))='" & Replace(Replace(Trim(cpfcliente), ".", ""), "-", "") & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           data4.Refresh
           
           With data4.Recordset
                If .RecordCount = 0 Then
                    MsgBox "CPF não cadastrado !!!!!!", vbInformation
                    cpfcliente = ""
                Else
                    Txtfields(2) = !Codigo
                    dbcombo1 = !nome
                    Txtfields(2).SetFocus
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
On Error GoTo errobusca
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
               If Len(Trim(Txtfields(3).Text)) = 0 Then
                  MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
                  Txtfields(3).SetFocus
               End If
            End If
            dbcombo1.SelStart = 0
            dbcombo1.SelLength = Len(dbcombo1)
Exit Sub
errobusca:
MsgBox Err.Description, vbCritical, "DinnamuS"
Resume Next
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo errobusca
If KeyAscii = 13 Then
        If dbcombo1.Text <> "** Consumidor **" And Len(dbcombo1.Text) > 0 Then
             If data4.Recordset.AbsolutePosition > 0 Then
                 If gradedevolver.Visible = True Then
                    gradedevolver.SetFocus
                 Else
                    dbgrid1.SetFocus
                    SendKeys "{home}"
                 End If
                 dbcombo1.Text = IIf(Len(Trim(data4.Recordset!nome)) > 0, CStr(data4.Recordset!nome), "")
                 Txtfields(2).Text = CStr(data4.Recordset!Codigo)
                 If Not IsNull(data4.Recordset!NASC) Then
                     If IsDate(data4.Recordset!NASC) Then
                         If Day(Date) = Day(data4.Recordset!NASC) And Month(Date) = Month(data4.Recordset!NASC) Then
                            frmAniversario.vNome = data4.Recordset!nome
                            frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                            naofaz = "S"
                            frmAniversario.Show 1
                            naofaz = "S"
                         End If
                     End If
                 End If
                 VerOcorrenciasCliente (data4.Recordset!IDUNICO)
                 VerDuplicatas (data4.Recordset!Codigo)

                 dbgrid4.Visible = False
                 SendKeys "{home}"
             End If
        Else
            If Len(Trim(dbcombo1)) = 0 Then
                 dbcombo1.Text = "** Consumidor **"
                 Txtfields(2).Text = 0
                     If gradedevolver.Visible = True Then
                        gradedevolver.SetFocus
                     Else
                        dbgrid1.SetFocus
                     End If
                 dbgrid4.Visible = False
                 SendKeys "{home}"
            Else
                 If gradedevolver.Visible = True Then
                     gradedevolver.SetFocus
                 Else
                     dbgrid1.SetFocus
                     SendKeys "{home}"
                 End If
                 SendKeys "{right}" + "{left}"
            End If
         End If
End If
Exit Sub
errobusca:
MsgBox Err.Description, vbCritical, "DinnamuS"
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
            ElseIf KeyCode = vbKeyF9 Then
                   Text2.SetFocus
            ElseIf KeyCode = vbKeyF12 Then
                  dbgrid4.Visible = False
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
            
            If UCase(Chr(KeyCode)) Like "[A-Z]" Then
               dbgrid4.Visible = True
               dbcombo1.SetFocus
               data4.RecordSource = "select * from clientes where nome like '" & dbcombo1 & "%' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY NOME"
               data4.Refresh
            End If
            If KeyCode = vbKeyDown Then
               If dbgrid4.Visible = True Then
               dbgrid4.SetFocus
               End If
            
            End If
Exit Sub
errodbcombo1keyup:
MsgBox Err.Description, vbCritical, "DinnamuS - 01DCUP"
Resume Next
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
            If KeyAscii = 13 Then
               If tipodocumento = "Cotação" Then
                 If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                  SendKeys "{left}"
                  dbgrid1.SetFocus
               Else
                  Txtfields(2).SetFocus
                  Txtfields(2).SelLength = Len(Txtfields(2))
               End If
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo3_LostFocus()
On Error GoTo Erro
            If Len(dbcombo3) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("nome='" & dbcombo3 & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  Txtfields(3) = data3.Recordset!Codigo
               End If
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_BeforeUpdate(Cancel As Integer)
 
On Error GoTo skdjskjdk

'If Not IsNull(Form1.lojaAtual.Recordset!PermitirVendaAbaixoCusto) Then
'    If Not Form1.lojaAtual.Recordset!PermitirVendaAbaixoCusto Then
'        With DATA1.Recordset
''
'             If DATA1.Recordset.RecordCount > 0 And DATA1.Recordset.AbsolutePosition > 0 Then
'                If Not IsNull(!CUSTO) And Not IsNull(!Preco) Then
'                    If !Preco < !CUSTO Then
'                        !Preco = !Precooriginal
'                        MsgBox UCase("Não é permitido preço de venda inferior ao preço de custo"), vbInformation
'                    End If
'                End If
'             End If
'        End With
'    End If
'nEnd If
Exit Sub
skdjskjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_Click()
On Error GoTo Erro
        If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
        End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_Error(ByVal DataError As Integer, Response As Integer)
On Error GoTo Erro
    If DataError = 16389 Then
       Response = 0
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjdjkdkj
With data1.Recordset
    If .RecordCount = 0 Then
       .AddNew
       !Codigo = Val(datPrimaryRs.Recordset!Codigo)
       .Update
       .MoveFirst
       SendKeys "{home}"
    End If
End With
Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_HeadClick(ByVal ColIndex As Integer)
On Error GoTo dfdffjdkfj
If ColIndex = 0 Then
If nOrdem = 0 Then
   data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & " order by descricao"
   dbgrid1.Columns(0).Locked = True
   nOrdem = 1
   msg = "**Inclusão bloqueada**"
Else
   data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & " order by IDUNICO"
   msg = ""
   dbgrid1.Columns(0).Locked = False
   nOrdem = 0
End If
data1.Refresh
If data1.Recordset.RecordCount > 0 Then
   data1.Recordset.MoveLast
   SendKeys "{home}" + "{down}"
End If
End If
Exit Sub
dfdffjdkfj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub Limpa_Desconto()
On Error GoTo Erro
            
    If data1.Recordset.RecordCount > 0 Then
        Perdescnota = 0
        DescNota = 0
        totalmov = (totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)))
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
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo errocampo

            If data1.Recordset.AbsolutePosition > 0 And Not IsNull(data1.Recordset!codmov) Then
               If data1.Recordset!codmov = "Fracionado" And _
                 (Chr(KeyAscii) = "." Or Chr(KeyAscii) = ",") And _
                 UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "QUANTIDADE" Then
                 KeyAscii = 0
                 Exit Sub
                End If
            End If
            If dbgrid1.Col = 0 And Chr(KeyAscii) Like "[0-9]" Then
               Exit Sub
            End If
            If KeyAscii = 27 Then
               KeyAscii = 0
               cmdClose_Click
               Exit Sub
            End If
            
            If tipodocumento = "Venda" Then
               If Not IsNull(data1.Recordset!impresso) Then
                  KeyAscii = 0
                  Exit Sub
               End If
            End If
            If (dbgrid1.Col = 5) And (KeyAscii >= 32 Or KeyAscii = vbKeyBack) And VerificaAcesso("MudarPreco") = 0 Then
               KeyAscii = 0
               Exit Sub
            End If
            If (dbgrid1.Col = 6 Or dbgrid1.Col = 7) And KeyAscii = 13 Then
               With data1.Recordset
                       With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                            If dbgrid1.Col = 6 Then 'DESCONTO
                                
                               Dim bUtilizarDescGrupo As Boolean
                               Dim nDescontoMaximoGeral As Currency
                               Dim nDescAutorizado As Currency
                               Dim nDescMaximo As Currency: Dim nDescSolicitado As Currency
                               
                               nDescontoMaximoGeral = IIf(IsNull(Form1.lojaAtual.Recordset!descontomaximo), 0, Form1.lojaAtual.Recordset!descontomaximo)
                               
                               bUtilizarDescGrupo = IIf(IsNull(Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto), False, Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto)
                               nDescSolicitado = IIf(IsNull(!descp), 0, !descp)
                               nDescMaximo = IIf(IsNull(!descrateio), 0, !descrateio)
                               nDescAutorizado = IIf(IsNull(!perc_desc_autorizado), 0, !perc_desc_autorizado)
                               
                               If bUtilizarDescGrupo Or nDescontoMaximoGeral > 0 Then
                                    If Not IsNull(!Precooriginal) And (nDescSolicitado > nDescMaximo And nDescSolicitado > nDescAutorizado) Then
                                       Dim nPrecoProduto As Currency
                                       Dim nIdUsuario As Integer
                                       MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                                       naofaz = "S"
                                       nIdUsuario = FormularioIdentificarUsuario()
                                       If nIdUsuario > 0 Then
                                          If AutorizaDescontoItem(!Precooriginal, nDescMaximo, nDescSolicitado, nIdUsuario, bUtilizarDescGrupo, !CodProd, Txtfields(0), !descricao, !Preco, !descp, Form1.lojaAtual.ConnectionString) Then
                                             nPrecoProduto = !Preco
                                             nTotalSemDesconto = nPrecoProduto * !quantidade
                                             nPerc = nDescSolicitado / 100
                                             nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                                             !perc_desc_autorizado = !descp
                                             !descv = nDesconto
                                             !Total = nDesconto
                                             .Update
                                             
                                          Else
                                             MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                                             !descp = 0
                                             .Update
                                             SendKeys "{0}" + "{enter}"
                                             Exit Sub
                                          End If
                                      End If
                                        
                                    End If
                               End If
                            End If
                        If dbgrid1.Col = 7 Then
                           If IsNull(!Preco) Or IsNull(!quantidade) Then Exit Sub
                            
                            
                           If !descv > !Preco * !quantidade Then
                               MsgBox "Desconto acima do limite permitido", vbInformation
                               !descp = 0
                               .Update
                               SendKeys "{0}" + "{enter}"
                               Exit Sub
                           End If
                              nPercv = IIf(IsNull(!Preco) Or (CCur(!Preco) = 0), 1, Round((100 * !descv) / (!Preco * !quantidade), 1))
                              If nPercv > Form1.lojaAtual.Recordset!descontomaximo And VerificaAcesso("LiberarDesconto") = 0 And !permitidodesconto = "N" Then
                                 MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                                 naofaz = "S"
                                 LiberarComSenha.dados = "NOTA " & Txtfields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & !nPercv
                                 LiberarComSenha.Show 1
                                 If LiberadoDesconto <> "S" Then
                                     MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                                     !descv = 0
                                     .Update
                                     SendKeys "{0}" '+ "{enter}" + "{up}" + "{end}"
                                  Exit Sub
                              End If
                              LiberadoDesconto = ""
                           End If
                             !descp = nPercv
                             !Total = (!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv)
                             .Update
                        End If
                    
               End With
            
            End If
            If dbgrid1.Col = 6 And KeyAscii = 13 Then
               nPrecoOriginal = data1.Recordset!Precooriginal
               nPrecoAtual = data1.Recordset!Preco
               If data1.Recordset.AbsolutePosition + 1 > 0 Then
                  data1.Recordset!Total = data1.Recordset!quantidade * data1.Recordset!Preco
                  data1.Recordset.Update
               End If
                 tabela.RecordSource = "Select * from itensorc where codigo=" & Val(Txtfields(0))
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
                      totalmov = totalmov - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2))
                      End If
                  End With
            End If
            If KeyAscii = 13 And (dbgrid1.Col = 0) And nOrdem = 0 Then
               gradedeprodutos.Caption = ""
               cCodBarra = data1.Recordset!descricao
                          With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                           If IsNull(data1.Recordset!descricao) Then
                              SendKeys "{right}" + "{left}"
                              Exit Sub
                           End If
                           If Len(Trim(data1.Recordset!descricao)) = 0 Then
                              SendKeys "{right}" + "{left}"
                              Exit Sub
                           End If
                          ncodgardeproduto = ""
                          If Trim(data1.Recordset!descricao) Like "*#*" And InStr(1, data1.Recordset!descricao, " ") = 0 Then  'And Not Trim(DATA1.Recordset!descricao) Like "*[ABCDEFGHIJKLMNOPQRSTUVXYZ]*" Then
                                ncodproduto = 0
                                ncodgardeproduto = 0
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                If tabeladegrades.Recordset.RecordCount > 0 Then
                                   ncodproduto = tabeladegrades.Recordset!Codigo
                                   ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                Else
                                   If tabeladegrades.Recordset.RecordCount = 0 Then
                                     tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & Val(data1.Recordset!descricao) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                     tabeladegrades.Refresh
                                      If tabeladegrades.Recordset.RecordCount > 0 Then
                                         ncodproduto = tabeladegrades.Recordset!Codigo
                                         ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                      Else
                                         If tabeladegrades.Recordset.RecordCount = 0 Then
                                            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                            tabeladegrades.Refresh
                                            If tabeladegrades.Recordset.RecordCount > 0 Then
                                               ncodproduto = tabeladegrades.Recordset!Codigo
                                               ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                            Else
                                              nQtPesoBalanca = 0
                                              vCodProdBalnca = data1.Recordset!descricao
                                              If Left(vCodProdBalnca, 1) = "2" And Len(vCodProdBalnca) > 10 Then 'Parece ser Codigo de barra da Balanca
                                                    cCodigoPLU = Val(Mid(vCodProdBalnca, 2, 6))
                                                    data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and cadproduto.ref=" & cCodigoPLU
                                                    data10.Refresh
                                                    With data10.Recordset
                                                         If .RecordCount > 0 Then 'e codigo da balanca
                                                            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO, itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                                            tabeladegrades.Refresh
                                                            If tabeladegrades.Recordset.RecordCount > 0 Then
                                                                nQtPesoBalanca = Val(FormatStringEmPeso(Mid(vCodProdBalnca, 8, 5)))
                                                                ncodproduto = tabeladegrades.Recordset!Codigo
                                                                ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                                            Else
                                                                Exit Sub
                                                            End If
                                                         End If
                                                    End With
                                               Else
                                                    If tabeladegrades.Recordset.RecordCount = 0 Then
                                                       If Len(Trim(data1.Recordset!descricao)) < 10 Then
                                                          data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and codigo=" & Val(data1.Recordset!descricao) '& "'" ' and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                                          data10.Refresh
                                                          With data10.Recordset
                                                              If .RecordCount = 0 Then
                                                                 MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                                 data1.Recordset!CodProd = 0
                                                                 data1.Recordset!descricao = ""
                                                                 data1.Recordset.Update
                                                                 Exit Sub
                                                               End If
                                                                If data10.Recordset!bloqueado = True Then
                                                                    MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                                                    Exit Sub
                                                                End If
                                                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                                                tabeladegrades.Refresh
                                                                TIPO = "Escolhido"
                                                                AjustaGridDeItens
                                                                gradedeprodutos.Refresh
                                                                gradedeprodutos.Visible = True
                                                                gradedeprodutos.SetFocus
                                                                gradedeprodutos.Caption = "<< " & !nome & " >>"
                                                                TECLAENTER = "N"
                                                                SendKeys "{DOWN}"
                                                                Exit Sub
                                                             End With
                                                          Else
                                                              MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                              data1.Recordset!CodProd = 0
                                                              data1.Recordset!descricao = ""
                                                              data1.Recordset.Update
                                                              Exit Sub
                                                          End If
                                                       End If
                                                    End If
                                               End If
                                         End If
                                       End If
                                   End If
                               
                                End If
                                data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and chaveunica=" & ncodproduto '& " and and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                data10.Refresh
                                nRet = data10.Recordset.RecordCount
                                SendKeys "{Right}"
                                data10.Recordset.MoveFirst
                                If data10.Recordset!bloqueado = True Then
                                   MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                   Exit Sub
                                End If
                                If tabeladegrades.Recordset!estoque <= 0 And vVendaSemEstoque = False Then
                                   MsgBox "A loja << NÃO POSSUI >> mais este produto no ESTOQUE.", vbInformation, "DinnamuS"
                                   Exit Sub
                                End If
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.CHAVEUNICA =" & ncodgardeproduto & " AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                LiberadoDesconto = ""
                                If IsNull(data10.Recordset!percentualdeicms) = False Or data10.Recordset!percentualdeicms > 0 Then
                                   cicmsp = data10.Recordset!percentualdeicms
                                Else
                                   cicmsp = "17"
                                End If
                                Dim bFracionado As Boolean
                                cnomecorp = tabeladegrades.Recordset!COR
                                ccodtamp = tabeladegrades.Recordset!tamanho
                                ncodChaveid = tabeladegrades.Recordset!chaveunica
                                nprecop = Round(tabeladegrades.Recordset!Venda, 2)
                                nprecooriginalp = tabeladegrades.Recordset!Venda
                                crefp = CodigoNota()
                                ntotalp = tabeladegrades.Recordset!Venda
                                
                                If Not IsNull(data10.Recordset!unidade) Then
                                   nunidadep = data10.Recordset!unidade
                                End If
                                If Not IsNull(data10.Recordset!francionado) Then bFracionado = data10.Recordset!francionado
                                With data1.Recordset
                                      .Update
                                      !CodProd = ncodChaveid
                                      !descricao = data10.Recordset!nome
                                      !codmov = IIf(bFracionado, "Fracionado", "")
                                      !nome_impresso = IIf(IsNull(data10.Recordset!nomeimpresso), "", data10.Recordset!nomeimpresso)
                                      !st = data10.Recordset![tributaçãoicms]
                                      !codcor = ccodcorp
                                      !nomecor = cnomecorp
                                      !codtam = ccodtamp
                                      nValorCusto = IIf(IsNull(data10.Recordset!ULTIMOPRECO), 0, data10.Recordset!ULTIMOPRECO)
                                      !CUSTO = nValorCusto
                                      nPerDecPerm = 0
                                      nDescPreco = 0
                                      If Not IsNull(data10.Recordset!PermitirDesconto) Then
                                         If data10.Recordset!PermitirDesconto Then
                                            nPerDecPerm = IIf(IsNull(data10.Recordset!descPermitido), 0, data10.Recordset!descPermitido)
                                            nDescPreco = nprecop * (nPerDecPerm / 100)
                                         End If
                                         !permitidodesconto = "S"
                                      Else
                                         !permitidodesconto = "N"
                                      End If
                                      !descp = nPerDecPerm
                                      !descv = nDescPreco
                                      !Preco = nprecop
                                      !Precooriginal = nprecooriginalp
                                      !ref = crefp
                                      !ICMS = cicmsp
                                      !tabela = tabelaPrecoAtiva
                                      If nQtPesoBalanca = Empty Or nQtPesoBalanca <= 0 Then
                                            !quantidade = 1
                                      Else
                                            !quantidade = nQtPesoBalanca
                                      End If
                                      If Not IsNull(cunidadep) Then
                                         !unidade = cunidadep
                                      End If
                                      !Total = ntotalp - nDescPreco
                                      data1.Recordset.Update
                                      
                                      If UCase(tipodocumento) = "COTAÇÃO" Then
                                         If Form1.lojaAtual.Recordset!EstiloCotacao = True Then
                                            SendKeys "{DOWN}" + "{home}"
                                         Else
                                            KeyAscii = 0
                                            For i = 0 To dbgrid1.Columns.Count - 1
                                                If dbgrid1.Columns(i).DataField <> "quantidade" Then
                                                   If dbgrid1.Columns(i).Visible = True Then
                                                      SendKeys "{right}"
                                                   End If
                                                Else
                                                   Exit For
                                                End If
                                            Next
                                            SendKeys "{left}"
                                         End If
                                      Else
                                        If modocheckout.Value = 0 Then
                                            KeyAscii = 0
                                            For i = 0 To dbgrid1.Columns.Count - 1
                                                If dbgrid1.Columns(i).DataField <> "quantidade" Then
                                                   If dbgrid1.Columns(i).Visible = True Then
                                                      SendKeys "{right}"
                                                   End If
                                                Else
                                                   Exit For
                                                End If
                                            Next
                                            SendKeys "{left}"
                                        Else
                                            KeyAscii = 0
                                            SendKeys "{DOWN}"
                                        End If
                                      End If
                                 End With
                          Else
                              KeyAscii = 0
                              estoque = "S"
                              TIPO = "Escolhido"
                              DBGRID5.Visible = True
                              Text1.Visible = True
                              Text1 = Orcamento.data1.Recordset!descricao
                              data10.RecordSource = "select codigo,bloqueado,chaveunica,nome,loja,unidade from CadProduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                              data10.Refresh
                              If data10.Recordset.RecordCount = 0 Then
                                 DBGRID5.Visible = False
                                 Text1.Visible = False
                                 MsgBox "Produto não localizado !!!", vbInformation, "Cadastro de Produtos"
                                 data1.Recordset!CodProd = 0
                                 data1.Recordset!descricao = ""
                                 data1.Recordset.Update
                                 Exit Sub
                              End If
                              
                                If data10.Recordset!bloqueado = True Then
                                   MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                   DBGRID5.Visible = False
                                   Text1.Visible = False
                                   Exit Sub
                                End If

                                gradedeprodutos.Visible = True
                                NumRegSele = 0
                                Text1.SetFocus
                                SendKeys "{end}"
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                AjustaGridDeItens
                                gradedeprodutos.Refresh
                          End If
               End If
               
    If KeyAscii = 13 Then
        Limpa_Desconto
        If dbgrid1.Col > 6 Then
            If IsNull(data1.Recordset!descricao) Then
                SendKeys "{home}"
                Exit Sub
            End If
            If Len(Trim(data1.Recordset!descricao)) = 0 Then
                MsgBox data1.Recordset.RecordCount
                data1.Recordset.Delete
                data1.Recordset.MoveNext
                Exit Sub
            End If
            If tipodocumento = "Venda" And nConcomitante = 0 Then
               If IsNull(data1.Recordset!impresso) Then
                 If Trim(datPrimaryRs.Recordset!INICIOCUPOM) = "N" Then
                     datPrimaryRs.Recordset!INICIOCUPOM = "S"
                     datPrimaryRs.Recordset.Update
                  End If
               End If
            End If
            SendKeys "{home}" + "{down}"
        ElseIf dbgrid1.Col > 0 Then
            With data1.Recordset
                nTotal = .RecordCount
                nRegistroatual = .AbsolutePosition
                .Update
                .Requery
                If nTotal = nRegistroatual Then
                   .MoveLast
                Else
                   .Move nRegistroatual - 1, 1
                End If
                nPrecoProduto = IIf(IsNull(!Preco), 0, !Preco)
                nTotalSemDesconto = nPrecoProduto * IIf(IsNull(!quantidade), 0, !quantidade)
                nPerc = IIf(IsNull(!descp), 0, !descp) / 100
                nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                !descv = nDesconto
                !Total = !quantidade * !Preco - nDesconto
                .Update
            End With
            If (dbgrid1.Col = 4) And VerificaAcesso("MudarPreco") = 0 Then
            
                KeyAscii = 0
                For i = 0 To dbgrid1.Columns.Count - 1
                    If dbgrid1.Columns(i).DataField <> "total" Then
                       If dbgrid1.Columns(i).Visible = True Then
                          SendKeys "{right}"
                       End If
                    Else
                       SendKeys "{enter}"
                       Exit For
                    End If
                Next
                
                'SendKeys "{right}" + "{right}" + "{right}" + "{enter}"
                Exit Sub
            End If
            If Form1.lojaAtual.Recordset!descontomaximo = 0 And dbgrid1.Col >= 5 Then
            
                KeyAscii = 0
                For i = 0 To dbgrid1.Columns.Count - 1
                    If dbgrid1.Columns(i).DataField <> "total" Then
                       If dbgrid1.Columns(i).Visible = True Then
                          SendKeys "{right}"
                       End If
                    Else
                       SendKeys "{enter}"
                       Exit For
                    End If
                Next
            
            
                'SendKeys "{right}" + "{right}" + "{right}" + "{enter}"
                Exit Sub
            Else
                SendKeys "{right}"
                Exit Sub
            End If
        End If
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
Function AutorizaDescontoItem(nPrecoOriginal As Currency, nDescontoMaximo As Currency, nDescontoSolicitado As Currency, _
                         nCodigoUsuarioSolicitador As Integer, bDescPorGrupoUsuario As Boolean, nIdProduto As Long, nNota As Long, _
                         cDescricao As String, nPreco As Currency, nDesconto As Currency, cStringConn As String) As Boolean
On Error GoTo dkfjdkjk

        If bDescPorGrupoUsuario Then
           AutorizaDescontoItem = VerificaSeUsuarioTemPermissaoDoDesconto(nCodigoUsuarioSolicitador, nIdProduto, nDescontoSolicitado, cStringConn)
        Else
           AutorizaDescontoItem = IIf(VerificaAcesso("LiberarDesconto", nCodigoUsuarioSolicitador) = 0, False, True)
        End If
                  
           
        
Exit Function
dkfjdkjk:
MsgBox Err.Description
End Function

Function VerificaSeUsuarioTemPermissaoDoDesconto(nCodigoUsuario As Integer, nIdProduto As Long, nDescontoSolicitado As Currency, cStringConn As String) As Boolean
On Error GoTo dfdfkjdk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection
cnConexao.CursorLocation = adUseClient

cnConexao.Open cStringConn
cStringSQL = "select 1  From DescontoGrupoProduto " & _
            "inner join grupo      on grupo.chaveunica=DescontoGrupoProduto.codigogrupo " & _
            "inner join cadproduto on cadproduto.grupo=grupo.codigo and cadproduto.loja=grupo.loja " & _
            "inner join itensgradeproduto on cadproduto.chaveunica=itensgradeproduto.codigo " & _
            "where DescontoGrupoProduto.codigousuario=" & nCodigoUsuario & " and itensgradeproduto.chaveunica=" & nIdProduto & " " & _
            " and DescontoGrupoProduto.desconto>" & Replace(CStr(nDescontoSolicitado), ",", ".")
            
If cnConexao.Execute(cStringSQL).RecordCount > 0 Then
   VerificaSeUsuarioTemPermissaoDoDesconto = True
Else
   VerificaSeUsuarioTemPermissaoDoDesconto = False
End If

cnConexao.Close

Set cnConexao = Nothing

Exit Function
dfdfkjdk:
MsgBox Err.Description



End Function
 
Function VerificaDescontoMaximoProduto(nCodigoUsuario As Integer, nIdProduto As Long, cStringConn As String) As Currency
On Error GoTo dfdfkjdk

Dim cStringSQL As String
Dim cnConexao As New ADODB.Connection
Dim rstTMP As New ADODB.Recordset
cnConexao.CursorLocation = adUseClient

cnConexao.Open cStringConn

cStringSQL = "select DescontoGrupoProduto.desconto  From DescontoGrupoProduto " & _
            "inner join grupo      on grupo.chaveunica=DescontoGrupoProduto.codigogrupo " & _
            "inner join cadproduto on cadproduto.grupo=grupo.codigo and cadproduto.loja=grupo.loja " & _
            "inner join itensgradeproduto on cadproduto.chaveunica=itensgradeproduto.codigo " & _
            "where DescontoGrupoProduto.codigousuario=" & nCodigoUsuario & " and itensgradeproduto.chaveunica=" & nIdProduto
            
            
Set rstTMP = cnConexao.Execute(cStringSQL)

With rstTMP
     If .RecordCount > 0 Then
        VerificaDescontoMaximoProduto = rstTMP!DESCONTO
     Else
        VerificaDescontoMaximoProduto = 0
     End If
End With

cnConexao.Close

Set cnConexao = Nothing


Exit Function
dfdfkjdk:
MsgBox Err.Description



End Function

Private Sub DBGrid1_KeyPress_Copia(KeyAscii As Integer)
On Error GoTo errocampo

            
            If dbgrid1.Col = 0 And Chr(KeyAscii) Like "[0-9]" Then
               Exit Sub
            End If
            If KeyAscii = 27 Then
               KeyAscii = 0
               cmdClose_Click
               Exit Sub
            End If
            
            If tipodocumento = "Venda" Then
               If Not IsNull(data1.Recordset!impresso) Then
                  KeyAscii = 0
                  Exit Sub
               End If
            End If
            If (dbgrid1.Col = 5) And (KeyAscii >= 32 Or KeyAscii = vbKeyBack) And VerificaAcesso("MudarPreco") = 0 Then
               KeyAscii = 0
               Exit Sub
            End If
            If (dbgrid1.Col = 6 Or dbgrid1.Col = 7) And KeyAscii = 13 Then
               With data1.Recordset
                       With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                        If dbgrid1.Col = 6 Then
                            If Not IsNull(!Precooriginal) Then
                               If !descp > Form1.lojaAtual.Recordset!descontomaximo And VerificaAcesso("LiberarDesconto") = 0 And !permitidodesconto = "N" Then
                                  MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                                  naofaz = "S"
                                  LiberarComSenha.dados = "NOTA " & Txtfields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & !descp
                                  LiberarComSenha.vLiberaConsulta = "N"
                                  LiberarComSenha.Show 1
                                  If LiberadoDesconto <> "S" Then
                                      MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                                      !descp = 0
                                      .Update
                                      SendKeys "{0}" + "{enter}"
                                      Exit Sub
                                  End If
                                  nRet = Auditar("Desconto", "O usuário permitio o desconto de " & CStr(!descp) & " no orçamento " & Txtfields(5).Text & ".")
                                  LiberadoDesconto = ""
                               End If
                               nPrecoProduto = !Preco
                               nTotalSemDesconto = nPrecoProduto * !quantidade
                               nPerc = IIf(IsNull(!descp), 0, !descp) / 100
                               nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                               !descv = nDesconto
                               !Total = nDesconto
                               .Update
                            End If
                        End If
                        If dbgrid1.Col = 7 Then
                           If !descv > !Preco * !quantidade Then
                               MsgBox "Desconto acima do limite permitido", vbInformation
                               !descp = 0
                               .Update
                               SendKeys "{0}" + "{enter}"
                               Exit Sub
                           End If
                              nPercv = IIf(IsNull(!Preco) Or (CCur(!Preco) = 0), 1, Round((100 * !descv) / (!Preco * !quantidade), 1))
                              If nPercv > Form1.lojaAtual.Recordset!descontomaximo And VerificaAcesso("LiberarDesconto") = 0 And !permitidodesconto = "N" Then
                                 MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                                 naofaz = "S"
                                 LiberarComSenha.dados = "NOTA " & Txtfields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & !nPercv
                                 LiberarComSenha.Show 1
                                 If LiberadoDesconto <> "S" Then
                                     MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                                     !descv = 0
                                     .Update
                                     SendKeys "{0}" '+ "{enter}" + "{up}" + "{end}"
                                  Exit Sub
                              End If
                              LiberadoDesconto = ""
                           End If
                             !descp = nPercv
                             !Total = (!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv)
                             .Update
                        End If
                    
               End With
            
            End If
            If dbgrid1.Col = 6 And KeyAscii = 13 Then
               nPrecoOriginal = data1.Recordset!Precooriginal
               nPrecoAtual = data1.Recordset!Preco
               If data1.Recordset.AbsolutePosition + 1 > 0 Then
                  data1.Recordset!Total = data1.Recordset!quantidade * data1.Recordset!Preco
                  data1.Recordset.Update
               End If
                 tabela.RecordSource = "Select * from itensorc where codigo=" & Val(Txtfields(0))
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
                      totalmov = totalmov - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2))
                      End If
                  End With
            End If
            If KeyAscii = 13 And (dbgrid1.Col = 0) And nOrdem = 0 Then
               gradedeprodutos.Caption = ""
               cCodBarra = data1.Recordset!descricao
                          With data1.Recordset
                              nTotal = .RecordCount
                              nRegistroatual = .AbsolutePosition
                              .Update
                              .Requery
                              If nTotal = nRegistroatual Then
                                 .MoveLast
                              Else
                                 .Move nRegistroatual - 1, 1
                             End If
                           End With
                           If IsNull(data1.Recordset!descricao) Then
                              SendKeys "{right}" + "{left}"
                              Exit Sub
                           End If
                           If Len(Trim(data1.Recordset!descricao)) = 0 Then
                              SendKeys "{right}" + "{left}"
                              Exit Sub
                           End If
                          ncodgardeproduto = ""
                          If Trim(data1.Recordset!descricao) Like "*#*" And InStr(1, data1.Recordset!descricao, " ") = 0 Then  'And Not Trim(DATA1.Recordset!descricao) Like "*[ABCDEFGHIJKLMNOPQRSTUVXYZ]*" Then
                                ncodproduto = 0
                                ncodgardeproduto = 0
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                If tabeladegrades.Recordset.RecordCount > 0 Then
                                   ncodproduto = tabeladegrades.Recordset!Codigo
                                   ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                Else
                                   If tabeladegrades.Recordset.RecordCount = 0 Then
                                     tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & Val(data1.Recordset!descricao) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                     tabeladegrades.Refresh
                                      If tabeladegrades.Recordset.RecordCount > 0 Then
                                         ncodproduto = tabeladegrades.Recordset!Codigo
                                         ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                      Else
                                         If tabeladegrades.Recordset.RecordCount = 0 Then
                                            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                            tabeladegrades.Refresh
                                            If tabeladegrades.Recordset.RecordCount > 0 Then
                                               ncodproduto = tabeladegrades.Recordset!Codigo
                                               ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                            Else
                                              nQtPesoBalanca = 0
                                              vCodProdBalnca = data1.Recordset!descricao
                                              If Left(vCodProdBalnca, 1) = "2" And Len(vCodProdBalnca) > 10 Then 'Parece ser Codigo de barra da Balanca
                                                    cCodigoPLU = Val(Mid(vCodProdBalnca, 2, 6))
                                                    data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and cadproduto.ref=" & cCodigoPLU
                                                    data10.Refresh
                                                    With data10.Recordset
                                                         If .RecordCount > 0 Then 'e codigo da balanca
                                                            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO, itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                                            tabeladegrades.Refresh
                                                            If tabeladegrades.Recordset.RecordCount > 0 Then
                                                                nQtPesoBalanca = Val(FormatStringEmPeso(Mid(vCodProdBalnca, 8, 5)))
                                                                ncodproduto = tabeladegrades.Recordset!Codigo
                                                                ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                                            Else
                                                                Exit Sub
                                                            End If
                                                         End If
                                                    End With
                                               Else
                                                    If tabeladegrades.Recordset.RecordCount = 0 Then
                                                       If Len(Trim(data1.Recordset!descricao)) < 10 Then
                                                          data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and codigo=" & Val(data1.Recordset!descricao) '& "'" ' and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                                          data10.Refresh
                                                          With data10.Recordset
                                                              If .RecordCount = 0 Then
                                                                 MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                                 data1.Recordset!CodProd = 0
                                                                 data1.Recordset!descricao = ""
                                                                 data1.Recordset.Update
                                                                 Exit Sub
                                                               End If
                                                                If data10.Recordset!bloqueado = True Then
                                                                    MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                                                    Exit Sub
                                                                End If
                                                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                                                tabeladegrades.Refresh
                                                                TIPO = "Escolhido"
                                                                gradedeprodutos.Columns(0).Caption = "Cor"
                                                                gradedeprodutos.Columns(0).Width = 1200
                                                                gradedeprodutos.Columns(1).Caption = "Tamanho"
                                                                gradedeprodutos.Columns(1).Width = 1000
                                                                gradedeprodutos.Columns(2).Caption = "Preço"
                                                                gradedeprodutos.Columns(2).Width = 1200
                                                                gradedeprodutos.Columns(2).NumberFormat = "0.00 "
                                                                gradedeprodutos.Columns(2).Alignment = dbgRight
                                                                gradedeprodutos.Columns(3).Caption = "Estoque"
                                                                gradedeprodutos.Columns(3).Width = 1200
                                                                gradedeprodutos.Columns(3).NumberFormat = "0.00 "
                                                                gradedeprodutos.Columns(3).Alignment = dbgRight
                                                                gradedeprodutos.Refresh
                                                                gradedeprodutos.Visible = True
                                                                gradedeprodutos.SetFocus
                                                                gradedeprodutos.Caption = "<< " & !nome & " >>"
                                                                TECLAENTER = "N"
                                                                SendKeys "{DOWN}"
                                                                Exit Sub
                                                             End With
                                                          Else
                                                              MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                              data1.Recordset!CodProd = 0
                                                              data1.Recordset!descricao = ""
                                                              data1.Recordset.Update
                                                              Exit Sub
                                                          End If
                                                       End If
                                                    End If
                                               End If
                                         End If
                                       End If
                                   End If
                               
                                End If
                                data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and chaveunica=" & ncodproduto '& " and and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                data10.Refresh
                                nRet = data10.Recordset.RecordCount
                                SendKeys "{Right}"
                                data10.Recordset.MoveFirst
                                If data10.Recordset!bloqueado = True Then
                                   MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                   Exit Sub
                                End If
                                If tabeladegrades.Recordset!estoque <= 0 And vVendaSemEstoque = False Then
                                   MsgBox "A loja << NÃO POSSUI >> mais este produto no ESTOQUE.", vbInformation, "DinnamuS"
                                   Exit Sub
                                End If
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.CHAVEUNICA =" & ncodgardeproduto & " AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                LiberadoDesconto = ""
                                If IsNull(data10.Recordset!percentualdeicms) = False Or data10.Recordset!percentualdeicms > 0 Then
                                   cicmsp = data10.Recordset!percentualdeicms
                                Else
                                   cicmsp = "17"
                                End If
                                cnomecorp = tabeladegrades.Recordset!COR
                                ccodtamp = tabeladegrades.Recordset!tamanho
                                ncodChaveid = tabeladegrades.Recordset!chaveunica
                                nprecop = Round(tabeladegrades.Recordset!Venda, 2)
                                nprecooriginalp = tabeladegrades.Recordset!Venda
                                crefp = CodigoNota()
                                ntotalp = tabeladegrades.Recordset!Venda
                                If Not IsNull(data10.Recordset!unidade) Then
                                   nunidadep = data10.Recordset!unidade
                                End If
                                With data1.Recordset
                                      .Update
                                      !CodProd = ncodChaveid
                                      !descricao = data10.Recordset!nome
                                      !nome_impresso = IIf(IsNull(data10.Recordset!nomeimpresso), "", data10.Recordset!nomeimpresso)
                                      !st = data10.Recordset![tributaçãoicms]
                                      !codcor = ccodcorp
                                      !nomecor = cnomecorp
                                      !codtam = ccodtamp
                                      nValorCusto = IIf(IsNull(data10.Recordset!ULTIMOPRECO), 0, data10.Recordset!ULTIMOPRECO)
                                      !CUSTO = nValorCusto
                                      nPerDecPerm = 0
                                      nDescPreco = 0
                                      If Not IsNull(data10.Recordset!PermitirDesconto) Then
                                         If data10.Recordset!PermitirDesconto Then
                                            nPerDecPerm = IIf(IsNull(data10.Recordset!descPermitido), 0, data10.Recordset!descPermitido)
                                            nDescPreco = nprecop * (nPerDecPerm / 100)
                                         End If
                                         !permitidodesconto = "S"
                                      Else
                                         !permitidodesconto = "N"
                                      End If
                                      !descp = nPerDecPerm
                                      !descv = nDescPreco
                                      !Preco = nprecop
                                      !Precooriginal = nprecooriginalp
                                      !ref = crefp
                                      !ICMS = cicmsp
                                      !tabela = tabelaPrecoAtiva
                                      If nQtPesoBalanca = Empty Or nQtPesoBalanca <= 0 Then
                                            !quantidade = 1
                                      Else
                                            !quantidade = nQtPesoBalanca
                                      End If
                                      If Not IsNull(cunidadep) Then
                                         !unidade = cunidadep
                                      End If
                                      !Total = ntotalp - nDescPreco
                                      data1.Recordset.Update
                                      
                                      If UCase(tipodocumento) = "COTAÇÃO" Then
                                         If Form1.lojaAtual.Recordset!EstiloCotacao = True Then
                                            SendKeys "{DOWN}" + "{home}"
                                         Else
                                            SendKeys "{right}" + "{right}" + "{right}"
                                         End If
                                      Else
                                        If fltControleEstoque.Value = 0 Then
                                           SendKeys "{right}" + "{right}" + "{right}"
                                        Else
                                           SendKeys "{DOWN}"
                                        End If
                                      End If
                                 End With
                          Else
                              KeyAscii = 0
                              estoque = "S"
                              TIPO = "Escolhido"
                              DBGRID5.Visible = True
                              Text1.Visible = True
                              Text1 = Orcamento.data1.Recordset!descricao
                              data10.RecordSource = "select codigo,bloqueado,chaveunica,nome,loja,unidade from CadProduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                              data10.Refresh
                              If data10.Recordset.RecordCount = 0 Then
                                 DBGRID5.Visible = False
                                 Text1.Visible = False
                                 MsgBox "Produto não localizado !!!", vbInformation, "Cadastro de Produtos"
                                 data1.Recordset!CodProd = 0
                                 data1.Recordset!descricao = ""
                                 data1.Recordset.Update
                                 Exit Sub
                              End If
                              
                                If data10.Recordset!bloqueado = True Then
                                   MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                   DBGRID5.Visible = False
                                   Text1.Visible = False
                                   Exit Sub
                                End If

                                gradedeprodutos.Visible = True
                                NumRegSele = 0
                                Text1.SetFocus
                                SendKeys "{end}"
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                tabeladegrades.Refresh
                                gradedeprodutos.Columns(0).Caption = "Cor"
                                gradedeprodutos.Columns(0).Width = 1200
                                gradedeprodutos.Columns(1).Caption = "Tamanho"
                                gradedeprodutos.Columns(1).Width = 1000
                                gradedeprodutos.Columns(2).Caption = "Preço"
                                gradedeprodutos.Columns(2).Width = 1200
                                gradedeprodutos.Columns(2).NumberFormat = "0.00 "
                                gradedeprodutos.Columns(2).Alignment = dbgRight
                                gradedeprodutos.Columns(3).Caption = "Estoque"
                                gradedeprodutos.Columns(3).Width = 1200
                                gradedeprodutos.Columns(3).NumberFormat = "0.00 "
                                gradedeprodutos.Columns(3).Alignment = dbgRight
                                gradedeprodutos.Refresh
                          End If
               End If
               
    If KeyAscii = 13 Then
        Limpa_Desconto
        If dbgrid1.Col > 6 Then
            If IsNull(data1.Recordset!descricao) Then
                SendKeys "{home}"
                Exit Sub
            End If
            If Len(Trim(data1.Recordset!descricao)) = 0 Then
                MsgBox data1.Recordset.RecordCount
                data1.Recordset.Delete
                data1.Recordset.MoveNext
                Exit Sub
            End If
            If tipodocumento = "Venda" And nConcomitante = 0 Then
               If IsNull(data1.Recordset!impresso) Then
                 If Trim(datPrimaryRs.Recordset!INICIOCUPOM) = "N" Then
                     datPrimaryRs.Recordset!INICIOCUPOM = "S"
                     datPrimaryRs.Recordset.Update
                  End If
               End If
            End If
            SendKeys "{home}" + "{down}"
        ElseIf dbgrid1.Col > 0 Then
            With data1.Recordset
                nTotal = .RecordCount
                nRegistroatual = .AbsolutePosition
                .Update
                .Requery
                If nTotal = nRegistroatual Then
                   .MoveLast
                Else
                   .Move nRegistroatual - 1, 1
                End If
                nPrecoProduto = !Preco
                nTotalSemDesconto = nPrecoProduto * !quantidade
                nPerc = IIf(IsNull(!descp), 0, !descp) / 100
                nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                !descv = nDesconto
                !Total = !quantidade * !Preco - nDesconto
                .Update
            End With
            If (dbgrid1.Col = 4) And VerificaAcesso("MudarPreco") = 0 Then
                SendKeys "{right}" + "{right}" + "{right}" + "{enter}"
                Exit Sub
            End If
            If Form1.lojaAtual.Recordset!descontomaximo = 0 And dbgrid1.Col >= 5 Then
                SendKeys "{right}" + "{right}" + "{right}" + "{enter}"
                Exit Sub
            Else
                SendKeys "{right}"
                Exit Sub
            End If
        End If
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


Private Sub MudarPreco()
On Error GoTo dkfdkj

If IsNumeric(data1.Recordset!CodProd) Then
   With tabeladepreco.Recordset
        .MoveNext
        If .EOF Then
           .MoveFirst
        End If
        tabelaPrecoAtiva = !descricao
        TABELAATIVA = tabeladepreco.Recordset!chaveunica
        tabeladegrades.RecordSource = "SELECT itenstabelapreco.precovenda as Venda FROM itenstabelapreco where itenstabelapreco.codigoproduto=" & data1.Recordset!CodProd & "  AND itenstabelapreco.codigo=" & Val(TABELAATIVA)
        tabeladegrades.Refresh
        data1.Recordset!tabela = tabelaPrecoAtiva
        data1.Recordset!Preco = tabeladegrades.Recordset!Venda
        data1.Recordset.Update
        If dbgrid1.Col = 5 Then
           dbgrid1.SelText = tabeladegrades.Recordset!Venda
           SendKeys "{ENTER}" + "{LEFT}"
        End If
        dbgrid1.Refresh
        dbgrid1_KeyUp 13, 0
   End With
End If

Exit Sub
dkfdkj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub MudarTodosPreco()
On Error GoTo dkfdkj
   With tabeladepreco.Recordset
       
        .MoveNext
        If .EOF Then
           .MoveFirst
        End If
        
        TABELAATIVA = tabeladepreco.Recordset!chaveunica
        tabelaPrecoAtiva = !descricao
        
        With data1.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                      If IsNumeric(data1.Recordset!CodProd) Then
                         tabeladegrades.RecordSource = "SELECT itenstabelapreco.precovenda as Venda FROM itenstabelapreco where itenstabelapreco.codigoproduto=" & data1.Recordset!CodProd & "  AND itenstabelapreco.codigo=" & Val(TABELAATIVA)
                         tabeladegrades.Refresh
                         !Preco = tabeladegrades.Recordset!Venda
                         !tabela = tabelaPrecoAtiva
                         !Total = tabeladegrades.Recordset!Venda * data1.Recordset!quantidade - IIf(IsNull(data1.Recordset!descv), 0, data1.Recordset!descv)
                         .Update
                         
                      End If
                      .MoveNext
                      dbgrid1_KeyUp 13, 0
                Wend
                .MoveFirst
                dbgrid1.SetFocus
             End If
        End With
        dbgrid1.Refresh
        
        
   End With
Exit Sub
dkfdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo
 
 If KeyCode = 80 And Shift = 4 Then
    dbgrid1_HeadClick (dbgrid1.Col)
    Exit Sub
 End If
 
If naoletecla = 0 Then

If Not IsNull(data1.Recordset!CodProd) And KeyCode = vbKeyDelete And (dbgrid1.Col = 5) And VerificaAcesso("MudarPreco") = 0 Then
         nIDRegistroAtual = data1.Recordset!IDUNICO
         data1.Recordset.CancelUpdate
         data1.Refresh
         KeyCode = 0
         With data1.Recordset
              .Find ("idunico=" & nIDRegistroAtual)
         End With
         SendKeys "{right}" + "{left}"
         Exit Sub
     End If
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF11 Then
                    Command3_Click
            ElseIf KeyCode = vbKeyF6 Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
            ElseIf KeyCode = vbKeyF5 Then
                      MudarPreco
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Or Form1.lojaAtual.Recordset!formadepagamentocotacao Then
                       If fraFormaPG.Visible = False Then
                          fraFormaPG.Visible = True
                          Command8_Click
                       Else
                          Command8_Click
                       End If
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command1_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Or Form1.lojaAtual.Recordset!exibirclientescotacao Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Cotação" Or Form1.lojaAtual.Recordset!exibirclientescotacao Then
                      dbcombo1.SetFocus
                      dbcombo1.SelLength = Len(Txtfields(2))
                   End If
            ElseIf KeyCode = vbKeyEscape Then
                   
            End If
Else
   naoletecla = 0
End If
              
              If KeyCode = 13 Then
               With data1.Recordset
                    If dbgrid1.Col >= 2 Then
                    If .AbsolutePosition + 1 > 0 Then
                        If !quantidade > 9999 Or !quantidade < 0 Then
                            MsgBox "Quantidade informada invalida", vbInformation
                            !quantidade = 1
                            !Preco = !Precooriginal
                            .Update
                            .Requery
                            SendKeys "{0}"
                            Exit Sub
                        End If
                        If Not IsNull(!quantidade) And Not IsNull(!Preco) Then
                        
                           nPrecoProduto = !Preco
                           nTotalSemDesconto = nPrecoProduto * !quantidade
                           
                           nPerc = IIf(IsNull(!descp), 0, !descp) / 100
                           nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                          !descv = nDesconto
                          !Total = (!quantidade * !Preco) - nDesconto
                          .Update
                        End If
                    End If
                    
                    End If
               End With
            End If
            
            tabela.RecordSource = "Select * from itensorc where codigo=" & Val(Txtfields(0))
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
                        
                        
                        nDescontoNota = 0
                         If Not IsNull(DescNota) Then
                            If Len(Trim(DescNota)) > 0 Then
                               If IsNumeric(CCur(DescNota)) Then
                                  nDescontoNota = CCur(DescNota)
                               End If
                            End If
                         End If
                        
                        
                        totalmov = totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)) - nDescontoNota
                        End If
                    End With
                         
Exit Sub

errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
Else
   MsgBox Err.Number & " - " & Err.Description
End If
Resume Next
End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo Erro
        data1.Recordset!Codigo = Txtfields(0)
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid2_GotFocus()
On Error GoTo Erro
    If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid2_OnAddNew()
On Error GoTo Erro
 data7.Recordset!Codigo = Txtfields(0)
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid3_dblClick()
On Error GoTo Erro
            If data5.Recordset.AbsolutePosition > 0 Then
               If data5.Recordset!Destino = "Cheques Recebidos" Then
                  ChequesOrc.Show 1
                  naofaz = "S"
               End If
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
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
      
       
      If data5.Recordset.RecordCount > 0 Then
         data5.Recordset.MoveLast
      End If
    
      data7.Refresh
      
      If data5.Recordset.AbsolutePosition + 1 > 0 Then
         nDias = data5.Recordset!dias
      Else
         nDias = 0
      End If
      If data5.Recordset.AbsolutePosition + 1 = 0 Or data5.Recordset.RecordCount = 0 Then
         Exit Sub
      End If
      If data7.Recordset.RecordCount > 0 Then
         data7.Recordset.MoveFirst
         data7.Recordset.Find ("CONTROLE=" & data5.Recordset!controle)
         If data7.Recordset.EOF Then
            data7.Recordset.MoveLast
            nParc = data7.Recordset!parcela + 1
         Else
            nParc = data7.Recordset!parcela '1
         End If
      Else
         nParc = 1
      End If
      
      If data5.Recordset!geradorparcelas = "S" Then
            tabparcelas.RecordSource = "Select * from TabparcPagto where codigo=" & data5.Recordset!idforma
            tabparcelas.Refresh
            While Not tabparcelas.Recordset.EOF
                With data7.Recordset
                      data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                      cTipoDoc = !tipodoc
                      cTipo = !TIPO
                      cDestino = !Destino
                      cCartao = !Cartao
                      cAvista = !avista
                      data7.Recordset.MoveFirst
                      nValorParcelado = data5.Recordset!valor
                      nDias = Val(tabparcelas.Recordset!dias)
                      If nDias = 0 Then
                         nDias = data5.Recordset!dias
                      End If
                      nPerc = tabparcelas.Recordset!percentual
                      data7.Recordset.Find ("parcela=" & nParc)
                      Alterar_Parcorc Orcamento.Txtfields(0), nParc, DateAdd("d", Val(nDias), Orcamento.MaskEdBox1), nValorParcelado * Val(nPerc) / 100, data5.Recordset!controle, cTipo, cTipoDoc, cDestino, cCartao, cAvista
                      nParc = nParc + 1
                      data7.Recordset.Update
                      data7.Recordset.MoveNext
                End With
                tabparcelas.Recordset.MoveNext
            Wend
       Else ' sem o gerador de parcelas
             nValorASerParcelado = data5.Recordset!valor
             nParcelasItem = data5.Recordset!parcelas
             nValorParcela = Round(nValorASerParcelado / IIf(IsNull(nParcelasItem) Or Val(nParcelasItem) = 0, 1, nParcelasItem), 2)
             nDiferencavalor = Abs(nValorASerParcelado - (nValorParcela * nParcelasItem))
             With data7.Recordset
                  .Find ("controle='" & data5.Recordset!controle & "'")
                  nContadorParcelas = 0
                   While Not .EOF
                          If !controle = data5.Recordset!controle Then
                             nContadorParcelas = nContadorParcelas + 1
                          End If
                          If nContadorParcelas = nParcelasItem Then
                             nValorParcela = nValorParcela + nDiferencavalor
                          End If
                          !valor = nValorParcela
                          .Update
                          .MoveNext
                   Wend
             End With
       End If
       data5.Recordset.MoveLast
    End If
    data7.Refresh
    
    SendKeys "{end}"
Exit Sub
msgErroGrades:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
Else
   MsgBox Err.Description
   Resume Next
End If
End Sub

Private Sub dbgrid3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ekrkjrjk
If naoletecla = 0 Then
 If KeyCode = 39 Then Exit Sub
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
If KeyCode = 13 And dbgrid3.Col = 3 Then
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
           If CCur(vlinformado) > CCur(totalmov) Then
              MsgBox "O Sr(a) informou um valor MAIOR QUE O TOTAL DA NOTA" & vbCrLf & "Favor CORRIGI-LO para poder finalizar a operação!!!!", vbInformation, "Erro de Valores"
              VerificaFormasErradas
              vlAreceber = "0"
              vlinformado = "0"
              
              dbgrid3.Col = 3
              
           End If
           If .RecordCount > 0 Then
              .MoveFirst
           End If
        End If

   End With
End If
Exit Sub
ekrkjrjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid4_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
               If Not IsNull(data4.Recordset!nome) Then
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                     Txtfields(2).Text = 0
                     dbcombo1.Text = "** Consumidor **"
                     datPrimaryRs.Recordset.Update
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                     dbgrid4.Visible = False
                     Exit Sub
                  Else
                     If Not IsNull(data4.Recordset!NASC) Then
                        If IsDate(data4.Recordset!NASC) Then
                           If Day(Date) = Day(data4.Recordset!NASC) And Month(Date) = Month(data4.Recordset!NASC) Then
                                frmAniversario.vNome = data4.Recordset!nome
                                frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                                naofaz = "S"
                                frmAniversario.Show 1
                           End If
                        End If
                     End If
                     dbcombo1.Text = IIf(Len(Trim(data4.Recordset!nome)) > 0, data4.Recordset!nome, "")
                     Txtfields(2).Text = CStr(data4.Recordset!Codigo)
                     dbgrid1.SetFocus
                     SendKeys "{HOME}"
                     SendKeys "{right}" + "{left}"
                     dbgrid4.Visible = False
                  End If
                  VerOcorrenciasCliente (data4.Recordset!IDUNICO)
                  VerDuplicatas (data4.Recordset!Codigo)
                  
               End If
            End If
            If KeyCode = 27 Then
                dbgrid4.Visible = False
                dbcombo1.SetFocus
            End If
Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - 01GUP"
Resume Next
End Sub

Private Sub VerDuplicatas(vCodCliente As String)
 On Error GoTo Erro
    Dim vClientePadrao As Integer
    Dim nNumeroDuplicatas  As Integer
    Dim nNumeroCheques As String
    vClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao) Or Val(IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)) = 0, 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If vCodCliente <> vClientePadrao Then
        DATA8.RecordSource = "select * from areceber where codcliente='" & vCodCliente & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
        DATA8.Refresh
                      
        nNumeroDuplicatas = DATA8.Recordset.RecordCount
        
        DATA8.RecordSource = "select * from cheques where codcliente='" & vCodCliente & "' and loja=" & Form1.lojaAtual.Recordset!Codigo
        DATA8.Refresh
        
        nNumeroCheques = DATA8.Recordset.RecordCount
        If nNumeroDuplicatas > 0 Or nNumeroCheques > 0 Then
           naofaz = "S"
           If MsgBox("Deseja consultar a FICHA FINANCEIRA DO CLIENTE ?", vbYesNo + vbInformation, "FICHA FINANCEIRA") = vbYes Then
              ConsultaDuplicatas.Txtfields(2).Text = vCodCliente
              ConsultaDuplicatas.nome = dbcombo1
              ConsultaDuplicatas.bPodeTentarLiberar = False
              ConsultaDuplicatas.nLimiteTotal = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
              ConsultaDuplicatas.Show 1
              
           End If
        End If
    End If
Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - Vendas"
Resume Next
End Sub
Private Sub VerOcorrenciasCliente(vCodCliente As String)
On Error GoTo Erro
        
    Dim nRet
    Dim vClientePadrao As Integer
    vClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If vCodCliente <> vClientePadrao Then
        DATA8.RecordSource = "select * from OcorrenciasDosClientes where idcliente=" & vCodCliente & " and Exibir=1"
        DATA8.Refresh
        If DATA8.Recordset.RecordCount > 0 Then
           Dim vHistoricoCliente As String
           With DATA8.Recordset
                While Not .EOF
                    vHistoricoCliente = vHistoricoCliente & !Detalhes & vbCrLf
                    .MoveNext
                Wend
           End With
                naofaz = "S"
                nRet = mensagem_Dinnamus(vHistoricoCliente, 5, "INFORMAÇÕES SOBRE O CLIENTE:", "")
        End If
        DATA8.RecordSource = "select * from areceber where codcliente='" & vCodCliente & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
        DATA8.Refresh
    End If

Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - Vendas"
Resume Next
End Sub


Private Sub dbgrid4_LostFocus()
On Error GoTo Erro
    If Len(Trim(dbcombo1.Text)) = 0 Then
        dbgrid4.Visible = False
        dbcombo1 = "** Consumidor **"
        Txtfields(2) = "0"
    End If
Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - 01GLF"
Resume Next
End Sub

Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo djkdfjk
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
    KeyCode = 0
    saidagrade = 1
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
 
 
 Exit Sub
djkdfjk:
 MsgBox Err.Description
 Resume Next
 
 
End Sub

Private Sub DescNota_GotFocus()
On Error GoTo skjsjksd
            Dim bUtilizarDescMaxGrupo As Boolean
            bUtilizarDescMaxGrupo = IIf(Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto, False, Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto)
            If Not bUtilizarDescMaxGrupo Then
                If Form1.lojaAtual.Recordset!descontomaximo = 0 Then
                      MsgBox "O Campo de Desconto foi bloqueado pelo Supervisor", vbInformation
                      dbgrid1.SetFocus
                      Exit Sub
                End If
            End If
            If Len(Txtfields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
               Else
                 DescNota.SelLength = Len(DescNota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               Txtfields(3).SetFocus
            End If
Exit Sub
skjsjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DescNota_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
            If KeyAscii = 13 Then
               If tipodocumento = "Orçamento" Then
                  
                      cmdUpdate.SetFocus
                   
               Else
                 cmdUpdate.SetFocus
               End If
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DescNota_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                       If fraFormaPG.Visible = False Then
                          fraFormaPG.Visible = True
                          Command8_Click
                       Else
                          Command8_Click
                       End If
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DescNota_LostFocus()
On Error GoTo FimDesconto

        If data1.Recordset.RecordCount > 0 Then
            If Len(totalbruto) = 0 Then
               totalbruto = 0
            Else
               totalbruto = CCur(totalbruto)
            End If
            If Len(DescNota) > 0 And Len(totalbruto) > 0 Then
               vNumerador = (100 * CCur(DescNota))
               vDenominador = (totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)))
               If vNumerador <> 0 And vDenominador <> 0 Then
                    nPercDesconto = Round(vNumerador / vDenominador, 2)
               Else
                    nPercDesconto = 0
               End If
            Else
               Exit Sub
            End If
            Dim bUtilizarDescMaxGrupo As Boolean
            Dim bPrecisaDeAutorizacao As Boolean
            bUtilizarDescMaxGrupo = IIf(IsNull(Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto), False, Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto)
                 
                cPermiteDesconto = "S"
                Perdescnota = nPercDesconto
                
                If bUtilizarDescMaxGrupo Then
                   If IIf(Not IsNumeric(DescNota), 0, CCur(DescNota)) > RetornaValorDescontoRestante() Then bPrecisaDeAutorizacao = True
                    
                Else
                   nTotalDescontoNota = SomaOValorDosDescontos()
                   If nTotalDescontoNota > Form1.lojaAtual.Recordset!descontomaximo Then bPrecisaDeAutorizacao = True
                End If
                
                
                If bPrecisaDeAutorizacao And VerificaAcesso("LiberarDesconto") = 0 Then
                   nDesc = CCur(DescNota)
                   nDescNotaAutorizado = IIf(IsNull(datPrimaryRs.Recordset!DESCONTO), 0, datPrimaryRs.Recordset!DESCONTO)
                   If tipodocumento = "Cotação" Or (tipodocumento = "Orçamento" And nDesc > nDescNotaAutorizado) Then
                        MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                        naofaz = "S"
                        LiberarComSenha.dados = "NOTA " & Txtfields(0) & " - VALOR " & totalmov & " - DESCONTO " & DescNota
                        LiberarComSenha.Show 1
                        If LiberadoDesconto <> "S" Then
                            MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                            If tipodocumento = "Cotação" Then
                               Perdescnota = 0
                               DescNota = 0
                            Else
                               DescNota = nDescNotaAutorizado
                               vNumerador = (100 * CCur(DescNota))
                               vDenominador = (totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)))
                               If vNumerador <> 0 And vDenominador <> 0 Then
                                    Perdescnota = Round(vNumerador / vDenominador, 2)
                               Else
                                    Perdescnota = 0
                               End If
                            End If
                        Else
                            datPrimaryRs.Recordset!liberado = "CS"
                            datPrimaryRs.Recordset.Update
                            cPermiteDesconto = "S"
                        End If
                       LiberadoDesconto = ""
                   End If
               
                End If
           

            If cPermiteDesconto = "S" Then
               totalmov = (totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2))) - DescNota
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
            End If
        End If
            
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
     If Len(Trim(nRet)) = 0 Then
        naofaz = "S"
        codorc = ""
        ConsultaOrc.Show 1
       
        naofaz = "S"
        
        If Len(Trim(codorc)) > 0 Then
           nRet = Val(codorc)
        Else
            Exit Sub
        End If
     End If
     
     If Len(nRet) > 0 Then
        datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(nRet) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
        datPrimaryRs.Refresh
        If datPrimaryRs.Recordset.RecordCount > 0 Then
            cRet = InputBox("Digite o motivo do Cancelamento da Venda " & vbCr & vbLf & "Nota Extornada não podera ser recuperada OK", "Cancelamento de Venda")
            If MsgBox("Confirma a estorno do Documento Nº " & nRet & " ?", vbYesNo + vbInformation, "Estorno de Venda") = vbNo Then
                cmdAdd_Click
                Exit Sub
            End If
            

            nRet = Auditar("VENDA", "EXTORNOU VENDA Nº " & Txtfields(0) & " no valor de " & datPrimaryRs.Recordset!valor & " -DATA " & MaskEdBox1)
            Dim bRetornoEstorno As Boolean
            InicializaConexao datPrimaryRs.ConnectionString
            
            bRetornoEstorno = Atendimento_Estorno(datPrimaryRs.Recordset!Codigo, Form1.lojaAtual.Recordset!Codigo, data1.Recordset, ItensADevolver.Recordset)
            
            TerminaConexao Not bRetornoEstorno
            
            If bRetornoEstorno Then
                CANCELAMENTO.Refresh
                With CANCELAMENTO.Recordset
                    .AddNew
                    !codigocotacao = datPrimaryRs.Recordset!Codigo
                    !vendedor = datPrimaryRs.Recordset!vendedor
                    !usuario = Form1.vNomeUsuario
                    !motivo = cRet
                    !Data = Date
                    !Hora = Time
                    !valor = datPrimaryRs.Recordset!valor
                    .Update
                End With
            Else
               cmdAdd_Click
               MsgBox "A operação de Extorno não foi realizada . Tente Novamente", vbInformation
            End If
            
      
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation
        End If
  Else
    MsgBox "Informação digitada não foi encontrada", vbInformation
  End If
  datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
  datPrimaryRs.Refresh
  cmdAdd_Click

   
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub fltControleEstoque_Click()
On Error GoTo ErroBloqueio
If vVendaSemEstoque = False Then
    If fltControleEstoque.Value = 1 Then
        Exit Sub
    End If
    If MsgBox("Só um gerente, ou uma pessoa autorizada, pode libererar a venda de produtos sem estoque, deseja continuar ?", vbYesNo, "DinnamuS - Liberação de Venda") = vbYes Then
        naofaz = "S"
        LiberarComSenha.Label3.Caption = "Liberar a venda de produtos."
        LiberarComSenha.vLiberaConsulta = "N"
        LiberarComSenha.vLiberaVendaEstoqueZero = "S"
        LiberarComSenha.Show 1
        If vVendaSemEstoque = False Then
            MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse PRODUTO", vbInformation, "Desconto"
            fltControleEstoque.Value = 1
            dbgrid1.SetFocus
            SendKeys "{home}"
            Exit Sub
        End If
        vVendaSemEstoque = True
        fltControleEstoque.Caption = "Ativa Controle de Estoque"
        nRet = Auditar("Venda sem estoque", "O usuário permitio a venda de produtos sem estoque, no orçamento " & Txtfields(5).Text & ".")
        dbgrid1.SetFocus
        SendKeys "{home}"
    Else
        vVendaSemEstoque = False
        fltControleEstoque.Value = 1
        fltControleEstoque.Caption = "Cancela Controle de Estoque"
        dbgrid1.SetFocus
        SendKeys "{home}"
        Exit Sub
    End If
Else
    vVendaSemEstoque = False
    fltControleEstoque.Caption = "Cancela Controle de Estoque"
    dbgrid1.SetFocus
    SendKeys "{home}"
End If
Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo ErroBloqueio

If EntrandoEmVendaTEF > 0 Then
   Exit Sub
End If

If naofaz = "S" Then
   naofaz = ""
   Exit Sub
End If

modela_tela 'Método que ajusta os objetos na tela
Dim nIDComponente As Integer
If tipodocumento = "Cotação" Then
   nIDComponente = 1
ElseIf tipodocumento = "Orçamento" Then
       nIDComponente = 2
Else
         nIDComponente = 3
End If

PersonalizaGrid Form1.lojaAtual.Recordset!Codigo, nIDComponente

nRet = VerificaAcesso(tipodocumento)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If
vEfetivandoVenda = False
If tipodocumento = "Venda" Then
    Me.Caption = "Vendas DinnamuS"
    Me.Refresh
    Form1.Caption = Me.Caption
    Form1.Refresh
    If Form1.vECF = "NCR" Then
        nRet = NCR_AbrePortaSerial()
    End If
ElseIf tipodocumento = "Orçamento" Then
    Me.Caption = "Orçamentos DinnamuS"
    Me.Refresh
    Form1.Caption = Me.Caption
    Form1.Refresh
ElseIf tipodocumento = "Cotação" Then
    Me.Caption = "Cotações DinnamuS"
    Me.Refresh
    Form1.Caption = Me.Caption
    Form1.Refresh
End If
'Sequencia de Busca
 


'If rstSequenciaDeBusca.RecordCount = 0 Then
'   MsgBox "Sequencia de busca vazia. Entrar em contato com o suporte", vbInformation, "DTI"
'   Unload Me
'   Exit Sub
'End If



'**** CODIGO QUE ARMAZENA NA VARIÁVEL 'vCodigoControleCX' O CONTROLE PARA OS LANÇAMENTOS NA TABELA CAIXA
If Form1.vTipoUsuario <> "vendedor" Then
    abrir.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' AND codigo = " & Form1.CODCAIXA & " and loja=" & Form1.lojaAtual.Recordset!Codigo
    abrir.Refresh
    If abrir.Recordset.RecordCount = 0 Then
        MsgBox "O caixa não esta aberto", vbCritical
        Unload Me
        Exit Sub
    Else
        vCodigoControleCX = abrir.Recordset!controlecx
    End If
End If
tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!Codigo
tabeladepreco.Refresh

If Form1.lojaAtual.Recordset!BloqueiaProdutoZerado Then
    fltControleEstoque.Value = 1
    fltControleEstoque.Caption = "Cancela Controle de Estoque"
    vVendaSemEstoque = False
Else
    fltControleEstoque.Value = 0
    vVendaSemEstoque = True
    fltControleEstoque.Caption = "Ativa Controle de Estoque"
    modocheckout.Left = fltControleEstoque.Left
    fltControleEstoque.Visible = False
End If


If tabeladepreco.Recordset.RecordCount = 0 Then
   MsgBox "Não existe tabela de Preço.", vbCritical
   Unload Me
   Exit Sub
Else
    
   tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
   TABELAATIVA = tabeladepreco.Recordset!chaveunica
   
End If

nConcomitante = 0
 
With datPrimaryRs.Recordset
    datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
    datPrimaryRs.Refresh
    .AddNew
    !feito = "N"
    !Data = Date
    !Hora = Str(Time)
    !codmov = "2"
    !LOJA = Form1.lojaAtual.Recordset!Codigo
    !nomemov = "Saída por Venda"
    !tipomov = "S"
    cNomeCliente = ""
    nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If nClientePadrao > 0 Then
       cNomeCliente = RetornaNomeCliente(nClientePadrao)
    End If
    !codcliente = IIf(nClientePadrao = 0, 0, nClientePadrao)
    !cliente = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
    .Update
    Txtfields(5) = !Codigo
    .Requery
End With

datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Txtfields(5))
datPrimaryRs.Refresh
data7.RecordSource = "select * from parcorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
data7.Refresh
data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
data1.Refresh

With data1.Recordset
    If .AbsolutePosition + 1 > 0 Then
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
    End If
End With
               
data5.RecordSource = "select * from pagtoorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
data5.Refresh

data11.RecordSource = "SELECT * FROM TiposdePagamentos WHERE (loja = " & Form1.lojaAtual.Recordset!Codigo & ") AND (DESTINO = 'Caixa' OR DESTINO = 'A Receber & Crediario' OR " & _
"DESTINO = 'Cheques Recebidos' OR DESTINO = 'Cartao de Credito') AND (Bloqueado <> 1 OR Bloqueado IS NULL) ORDER BY grupoforma, Descricao"
data11.Refresh

If data11.Recordset.RecordCount = 0 Then
    MsgBox "Não existe nenhuma FORMA DE PAGAMENTO, definida nesta loja. Favor cadastrar uma para prosseguir", vbInformation, "Formas de Pagamento"
    Unload Me
    Exit Sub
End If

data3.RecordSource = "SELECT * FROM VENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
data3.Refresh

Form1.mensagem_usuario = ""
Timer2.Enabled = True
If tipodocumento = "Venda" Then
        If Form1.vECF = "Corisco" Then
           Set CTV3 = CreateObject("CTV3.PosDLLCorisco")
           Dim cMens  As String
           Dim status As String
           cStatus = CTV3.abrecomunicacao("2", "19200,n,8,1", "OFF", "400", cMens)
           cStatus = CTV3.AbrirECF(cMens)
        End If
End If
 
If Len(Trim(CONSULTARAPIDA)) > 0 Then
    Cotacao = CONSULTARAPIDA
    CONSULTARAPIDA = ""
    Cotacao_KeyPress (13)
    Txtfields(2).SetFocus
End If

If Not UsuarioCaixa Or CodUsuarioCaixaVenda = 0 Then
    Txtfields(3).Enabled = True
    Txtfields(3).Visible = True
    Txtfields(3).SetFocus
Else
    If tipodocumento <> "Cotação" Then
        DoEvents
        With Form1.lojaAtual.Recordset
            If !FocoInicial = "1" Then
                Txtfields(3).SetFocus
                Txtfields(3).SelLength = Len(Txtfields(3))
            ElseIf !FocoInicial = "2" Then
                Txtfields(3).SetFocus
                Txtfields(3).Text = CodUsuarioCaixaVenda
                txtFields_LostFocus (3)
                dbgrid1.Refresh
                dbgrid1.SetFocus
                SendKeys "{home}" + "{enter}"
            ElseIf !FocoInicial = "3" Then
                Txtfields(3).SetFocus
                Txtfields(3).Text = CodUsuarioCaixaVenda
                txtFields_LostFocus (3)
                Cotacao.SetFocus
                Cotacao.SelLength = Len(Cotacao)
            Else
                Txtfields(3).SetFocus
            End If
        End With
    Else
        Txtfields(3).SetFocus
    End If
End If

Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
    If bSituacaoTransacaoTef = 2 Then
       If MsgBox("Confirma o cancelamento da Venda ?", vbYesNo + vbExclamation) = vbNo Then
          Exit Sub
       End If
       nRetDeleteNota = ExcluirCupomFiscal
       If Not nRetDeleteNota Then
          MsgBox "Não possivel cancelar a Venda", vbExclamation
          Exit Sub
       End If
       bSituacaoTransacaoTef = 0
       ExcluirVenda ("EXCLUSÃO DE VENDA PELO OPERADOR")
    Else
        With datPrimaryRs.Recordset
            If .RecordCount > 0 And .AbsolutePosition > 0 Then
                If MsgBox("Deseja  excluir " & tipodocumento & " ?", vbYesNo) = vbYes Then
                    cRet = InputBox("Digite o motivo do Cancelamento da Cotação", "Cancelamento de Cotação")
                    If Len(cRet) > 0 Then
                        CANCELAMENTO.Refresh
                        With CANCELAMENTO.Recordset
                            .AddNew
                            !codigocotacao = datPrimaryRs.Recordset!Codigo
                            !vendedor = datPrimaryRs.Recordset!vendedor
                            !motivo = cRet
                            !Data = Date
                            !Hora = Time
                            !valor = datPrimaryRs.Recordset!valor
                            .Update
                        End With
                    Else
                        MsgBox "É necessário digitar o motivo do cancelamento.", vbInformation, "DinnamuS"
                    End If
                    datPrimaryRs.Refresh
                    .Delete
                    datPrimaryRs.Refresh
                    cmdAdd_Click
                End If
            End If
        End With
    End If
Exit Sub
DeleteErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FechaVenda()
On Error GoTo UpdateErr:

   data5.Refresh
   If data5.Recordset.RecordCount = 0 Then
      If gradedevolver.Visible = False And ItensADevolver.Recordset.RecordCount <= 0 Then
        MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Venda"
        Exit Sub
      End If
   End If
   ctiponota = "O"
   cNomeCli = dbcombo1

   If gradedevolver.Visible = True And ItensADevolver.Recordset.RecordCount > 0 And CCur(totalmov) <= 0 Then
        'Se a venda for uma troca com o valor total <=0
        With data5.Recordset
            If .RecordCount > 0 Then
                While Not .EOF
                    .Delete
                    .MoveFirst
                Wend
            End If
            .AddNew
            !Codigo = Txtfields(0).Text
            !codforma = ""
            !GRUPOFORMA = "Troca"
            !forma = ""
            !datafat = Date
            !valor = 0
            !dias = 0
            data5.Recordset.Update
        End With
        datPrimaryRs.Recordset!valor = 0
        datPrimaryRs.Recordset!totalbruto = 0
    Else
        If data5.Recordset.RecordCount = 0 Then
          DoEvents
          With data5.Recordset
               .AddNew
               !Codigo = Txtfields(0)
               !codforma = "1"
               !GRUPOFORMA = "Avista"
               !forma = "1.1"
               !datafat = Date
               !valor = totalmov
               !dias = 0
               data5.Recordset.Update
               dbgrid3.SetFocus
          End With
        End If
        With data1.Recordset
             If .AbsolutePosition + 1 > 0 Then
                data1.Recordset.Update
             End If
        End With
        With Form1.lojaAtual.Recordset
              nJuros = IIf(IsNull(!juros), 0, !juros)
              nIncidencia = IIf(IsNull(!incidencia), 0, !incidencia)
              nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
        End With
    
        With datPrimaryRs.Recordset
             data5.Refresh
             data5.Recordset.MoveFirst
             While Not data5.Recordset.EOF
                      If data5.Recordset!Destino = "A Receber & Crediario" Then
                          DoEvents
                          data6.RecordSource = "select * from caixa where codigo=null"
                          data6.Refresh
                          With data6.Recordset
                              .AddNew
                              !descricao = "Doc Nº " & datPrimaryRs.Recordset!Codigo
                              !TIPO = "Entrada"
                              !conta = data5.Recordset!forma
                              !inicio = "P"
                              !Data = Date
                              !LOJA = Form1.lojaAtual.Recordset!Codigo
                              !valor = data5.Recordset!valor
                              !CODIGOORC = datPrimaryRs.Recordset!Codigo
                              !CODCAIXA = Form1.CodOperadorCaixa
                              !objetoCAIXA = Form1.CODCAIXA
                              !controlecx = vCodigoControleCX
                              .Update
                          End With
                          DATA8.Refresh
                          data7.Recordset.MoveFirst
                          While Not data7.Recordset.EOF
                                If data7.Recordset!controle = data5.Recordset!controle Then
                                   DATA8.Recordset.AddNew
                                   DATA8.Recordset!TITULO = datPrimaryRs.Recordset!Codigo
                                   DATA8.Recordset!digito = data7.Recordset!parcela
                                   DATA8.Recordset!codcliente = Txtfields(2)
                                   DATA8.Recordset!nome = dbcombo1
                                   DATA8.Recordset!codforma = data5.Recordset!codforma
                                   DATA8.Recordset!forma = data5.Recordset!forma
                                   DATA8.Recordset!valor = data7.Recordset!valor
                                   DATA8.Recordset!valorrestante = data7.Recordset!valor
                                   DATA8.Recordset!emissao = Date
                                   DATA8.Recordset!vencimento = data7.Recordset!Data
                                   DATA8.Recordset!dataresto = data7.Recordset!Data
                                   DATA8.Recordset!tipojuros = nTipo
                                   DATA8.Recordset!incidencia = nIncidencia
                                   DATA8.Recordset!juros = nJuros
                                   DATA8.Recordset!Situacao = "N"
                                   DATA8.Recordset!LOJA = Form1.lojaAtual.Recordset!Codigo
                                   DATA8.Recordset.Update
                                   
                                   baixarec.Refresh
                                   baixarec.Recordset.AddNew
                                   baixarec.Recordset!Codigo = DATA8.Recordset!Codigo
                                   baixarec.Recordset.Update
          
                                 End If
                                 data7.Recordset.MoveNext
                           Wend
                      ElseIf data5.Recordset!Destino = "Cartao de Credito" Then
                                      DoEvents
                                      data6.RecordSource = "select * from caixa where codigo=null"
                                      data6.Refresh
                                      With data6.Recordset
                                          .AddNew
                                          !descricao = "Orçamento Nº " & datPrimaryRs.Recordset!Codigo
                                          !TIPO = "Entrada"
                                          !conta = data5.Recordset!forma
                                          !inicio = "P"
                                          !Data = Date
                                          !LOJA = Form1.lojaAtual.Recordset!Codigo
                                          !valor = data5.Recordset!valor
                                          !CODIGOORC = datPrimaryRs.Recordset!Codigo
                                          !CODCAIXA = Form1.CodOperadorCaixa
                                          !objetoCAIXA = Form1.CODCAIXA
                                          !controlecx = vCodigoControleCX
                                          .Update
                                      End With
                             GeraCartao
                      ElseIf data5.Recordset!Destino = "Cheques Recebidos" Then
                                      DoEvents
                                      data6.RecordSource = "select * from caixa where codigo=null"
                                      data6.Refresh
                                      With data6.Recordset
                                          .AddNew
                                          !descricao = "Orçamento Nº " & datPrimaryRs.Recordset!Codigo
                                          !TIPO = "Entrada"
                                          !conta = data5.Recordset!forma
                                          !Data = Date
                                          !inicio = "P"
                                          !valor = data5.Recordset!valor
                                          !LOJA = Form1.lojaAtual.Recordset!Codigo
                                          !CODIGOORC = datPrimaryRs.Recordset!Codigo
                                          !CODCAIXA = Form1.CodOperadorCaixa
                                          !objetoCAIXA = Form1.CODCAIXA
                                          !controlecx = vCodigoControleCX
                                          .Update
                                      End With
                                     cheques.RecordSource = "Select * from cheques where numero=null"
                                     cheques.Refresh
                                     historico.Refresh
                                     With cheques.Recordset
                                          ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Txtfields(0) & "' and controle ='" & data5.Recordset!controle & "'"
                                          ChequesOrc.datPrimaryRs.Refresh
                                          data7.Recordset.MoveFirst
                                          While Not data7.Recordset.EOF
                                               If data7.Recordset!controle = data5.Recordset!controle Then
                                                  .AddNew
                                                  !numero = datPrimaryRs.Recordset!Codigo
                                                  !orc = ChequesOrc.datPrimaryRs.Recordset!orc
                                                  !parcela = ChequesOrc.datPrimaryRs.Recordset!parcela
                                                  !depositar = data7.Recordset!Data
                                                  !emissao = Date
                                                  !valor = data7.Recordset!valor
                                                  !Banco = ChequesOrc.datPrimaryRs.Recordset!Banco
                                                  !conta = ChequesOrc.datPrimaryRs.Recordset!conta
                                                  !agencia1 = ChequesOrc.datPrimaryRs.Recordset!agencia1
                                                  !numerocheque = ChequesOrc.datPrimaryRs.Recordset!numerocheque
                                                  !CODSITUACAO = "0"
                                                  !Situacao = "A DEPOSITAR"
                                                  !DATAMOV = data7.Recordset!Data
                                                  !LOJA = Form1.lojaAtual.Recordset!Codigo
                                                  !codcliente = Txtfields(2)
                                                  '!titular = ChequesOrc.datPrimaryRs.Recordset!titular
                                                  !cpfcliente = ChequesOrc.datPrimaryRs.Recordset!cpfcliente
                                                  !NomeCliente = dbcombo1
                                                  cheques.Recordset.Update
                                                  nChaveCheque = !chaveid
                                                  With historico.Recordset
                                                      .AddNew
                                                      !Num = nChaveCheque
                                                      !codsituacao1 = "0"
                                                      !nomesituacao = "A Depositar"
                                                      !Data = data7.Recordset!Data
                                                      !valor = ChequesOrc.datPrimaryRs.Recordset!valor
                                                      .Update
                                                  End With
                                                  ChequesOrc.datPrimaryRs.Recordset.MoveNext
                                              End If
                                              data7.Recordset.MoveNext
                                         Wend
                                      End With
                      ElseIf data5.Recordset!Destino = "Caixa" Then
                             DoEvents
                             data7.Recordset.MoveFirst
                             While Not data7.Recordset.EOF
                                   If data7.Recordset!Data = Date And data7.Recordset!controle = data5.Recordset!controle Then
                                      nValor = data7.Recordset!valor
                                      data6.RecordSource = "select * from caixa where codigo=null"
                                      data6.Refresh
                                      With data6.Recordset
                                          .AddNew
                                          !descricao = "Orçamento Nº " & datPrimaryRs.Recordset!Codigo
                                          !TIPO = "Entrada"
                                          !inicio = "P"
                                          !conta = data5.Recordset!forma
                                          !LOJA = Form1.lojaAtual.Recordset!Codigo
                                          !Data = data7.Recordset!Data
                                          !valor = nValor
                                          !CODIGOORC = datPrimaryRs.Recordset!Codigo
                                          !CODCAIXA = Form1.CodOperadorCaixa
                                          !objetoCAIXA = Form1.CODCAIXA
                                          !controlecx = vCodigoControleCX
                                          .Update
                                      End With
                                   End If
                                   data7.Recordset.MoveNext
                              Wend
                      End If
                 If Not data5.Recordset.EOF Then
                   data5.Recordset.MoveNext
                 End If
             Wend
        End With
    End If
  
    nRet = AtualizaEstoque()
    
    dbcombo1 = cNomeCli
    
    datPrimaryRs.Recordset.Update

Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub
Sub GeraCartao()
On Error GoTo dkdfkj
    Cartoes.Refresh
    With Cartoes.Recordset
        DoEvents
        DadosCartao.RecordSource = "select max(codigovenda) as expr1 from vendascartao"
        DadosCartao.Refresh
        DadosCartao.Recordset.MoveFirst
        If IsNull(DadosCartao.Recordset!EXPR1) Then
           nCodigoVenda = 1
        Else
           nCodigoVenda = DadosCartao.Recordset!EXPR1 + 1
        End If
        DadosCartao.RecordSource = "select * from vendascartao where codigovenda=null"
        DadosCartao.Refresh
        If .RecordCount > 0 Then
            .MoveFirst
            .Find ("codigocartao=" & data5.Recordset!Cartao)
            If .EOF Then
               Exit Sub
            Else
                If data5.Recordset!avista = "S" Then
                   nPerc = !PercAvista
                Else
                   nPerc = !PercAprazo
                End If
                perc = nPerc
                interv = !intervalo
                nTotalParcelas = 0
                With data7.Recordset
                     If .RecordCount > 0 Then
                        .MoveFirst
                        While Not .EOF
                              If !Destino = "Cartao de Credito" And !controle = data5.Recordset!controle Then
                                 nTotalParcelas = nTotalParcelas + 1
                              End If
                              .MoveNext
                        Wend
                     End If
                End With
                With DadosCartao.Recordset
                     .AddNew
                     !codigovenda = nCodigoVenda
                     !doc = Txtfields(5)
                     !emissao = Date
                     !nomecartao = Cartoes.Recordset!nome
                     !codigocartao = data5.Recordset!Cartao
                     !NumerodeParcelas = nTotalParcelas
                     !valornominal = data5.Recordset!valor
                     !avista = IIf(data5.Recordset!avista = "S", True, False)
                     !intervalo = interv
                     !percentual = nPerc
                     !NomeCliente = dbcombo1
                     !LOJA = Form1.lojaAtual.Recordset!Codigo
                     .Update
                     nCodId = !IDUNICO
                End With
                If data5.Recordset!avista = "S" Then
                   nPerc = !PercAvista
                Else
                   nPerc = !PercAprazo
                End If
                perc = nPerc
                interv = !intervalo
                nTotPar = nTotalParcelas
                nParcela = 1
                nParcelaNominal = CCur(data5.Recordset!valor) / nTotPar
                dDataBase = Date
                nDiasInt = Cartoes.Recordset!intervalo
                
                data7.Recordset.MoveFirst
                dtParcelas.Refresh
                    
                While Not data7.Recordset.EOF
                    If data7.Recordset!controle = data5.Recordset!controle Then
                        With dtParcelas.Recordset
                            .AddNew
                            !codigovenda = nCodigoVenda
                            !parcela = nParcela
                            dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                            DiaUtil = "N"
                            ESabado = "N"
                            EDomingo = "N"
                            EFeriado = "N"
                            While DiaUtil = "N"
                                feriados.RecordSource = "select * from feriado where diaferiado=" & Format(dDiaVencimento, "mm/dd/yy")
                                feriados.Refresh
                                With feriados.Recordset
                                    If .RecordCount > 0 Then
                                        .MoveFirst
                                    End If
                                    If .RecordCount > 0 Then
                                        EFeriado = "S"
                                        dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                    Else
                                        EFeriado = "N"
                                    End If
                                End With
                                If Weekday(dDiaVencimento) = 7 Then
                                    dDiaVencimento = DateAdd("d", 2, dDiaVencimento)
                                    ESabado = "S"
                                Else
                                    ESabado = "N"
                                End If
                                If Weekday(dDiaVencimento) = 1 Then
                                    dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                    EDomingo = "S"
                                Else
                                    EDomingo = "N"
                                End If
                                If EFeriado = "N" And ESabado = "N" And EDomingo = "N" Then
                                    DiaUtil = "S"
                                End If
                                ESabado = "N"
                                EDomingo = "N"
                                EFeriado = "N"
                            Wend
                            !vencimento = dDiaVencimento
                            !valor = nParcelaNominal
                            !credito = nParcelaNominal - nParcelaNominal * Val(nPerc) / 100
                            .Update
                            nDiasInt = nDiasInt + Cartoes.Recordset!intervalo
                        End With
                        nParcela = nParcela + 1
                    End If
                    data7.Recordset.MoveNext
                Wend
            End If
        End If
    End With

Exit Sub
dkdfkj:
MsgBox Err.Description
Resume Next
End Sub

Function AtualizaEstoque() As Integer
On Error GoTo eorirk
        
        nValorDesconto = 0
        nPercDesconto = 0
        If Len(Trim(DescNota)) > 0 Then
           If IsNumeric(DescNota) Then
              nValorDesconto = CCur(DescNota)
              nPercDesconto = CCur(Perdescnota)
           Else
              nValorDesconto = 0
              nPercDesconto = 0
           End If
        End If
        DadosMov.Refresh
        ItensMoviEstoque.Refresh
        
        If ItensADevolver.Recordset.RecordCount > 0 Then
            With DadosMov.Recordset
                .AddNew
                !codmov = "12"
                !nomemov = "Entrado por Troca"
                !tipomov = "E"
                !Data = Date
                !valor = totalmov
                !feito = "S"
                !codigovenda = Val(Txtfields(0))
                !LOJA = Form1.lojaAtual.Recordset!Codigo
                .Update
                nCodigoMovEstoque = !Codigo
            End With
            With ItensADevolver.Recordset
                If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                        nQuantMov = !quantidade
                        nCodprodMov = !CodProd
                        nCodprod = !CodProd
                        cDescricao = !descricao
                        nQuant = !quantidade
                        nPreco = !Preco
                        nTotal = !Total
                        cCodCor = !codcor
                        CCodTam = !codtam
                        cNomeCor = !nomecor
                        cUnidade = !unidade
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
                                     !Codigo = nCodigoMovEstoque
                                     !CodProd = nCodprod
                                     !descricao = cDescricao
                                     !codmov = "12"
                                     !nomemov = "Entrado por Troca"
                                     !tipomov = "E"
                                     !Data = Date
                                     !quantidade = nQuant
                                     !Preco = nPreco
                                     !Total = nTotal
                                     !codcor = cCodCor
                                     !codtam = CCodTam
                                     !LOJA = Form1.lojaAtual.Recordset!Codigo
                                     .Update
                                End With
                            End If
                        End With
                        .MoveNext
                    Wend
                End If
            End With
        End If
        
        With DadosMov.Recordset
            .AddNew
            If ItensADevolver.Recordset.RecordCount = 0 Then
               !codmov = "2"
               !nomemov = "Saida por Venda"
               !tipomov = "S"
            Else
               !codmov = "13"
               !nomemov = "Saida por Troca"
               !tipomov = "S"
            End If
            !Data = Date
            !valor = totalmov
            !feito = "S"
            !LOJA = Form1.lojaAtual.Recordset!Codigo
            !codigovenda = Val(Txtfields(0))
            .Update
            nCodigoMovEstoque = !Codigo
        End With
        
        With data1.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                    If ItensADevolver.Recordset.RecordCount > 0 Then
                        !liquido = Round(Val(totalmov) / Val(.RecordCount), 2)
                        !CUSTO = !CUSTO * !quantidade
                        .Update
                    Else
                        If nPercDesconto = 0 Then
                           !liquido = !Total
                        Else
                           nLiquido = !Total - (!Total * nPercDesconto) / 100
                           !liquido = nLiquido
                        End If
                        !CUSTO = !CUSTO * !quantidade
                        .Update
                    End If
                    nQuantMov = !quantidade
                    nCodprodMov = !CodProd
                    nCodprod = !CodProd
                    cDescricao = !descricao
                    nQuant = !quantidade
                    nPreco = !Preco
                    nTotal = !Total
                    cCodCor = !codcor
                    CCodTam = !codtam
                    cNomeCor = !nomecor
                    cUnidade = !unidade
                    tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodprodMov
                    tabeladegrades.Refresh
                    With tabeladegrades.Recordset
                        If .RecordCount > 0 Then
                            .MoveFirst
                            If IsNull(!estoqueinicial) = True Then
                                !estoqueinicial = -nQuantMov
                            Else
                                !estoqueinicial = !estoqueinicial - nQuantMov
                            End If
                            .Update
                            With ItensMoviEstoque.Recordset
                                .AddNew
                                !Codigo = nCodigoMovEstoque
                                !CodProd = nCodprod
                                !descricao = cDescricao
                                If ItensADevolver.Recordset.RecordCount = 0 Then
                                    !codmov = "2"
                                    !nomemov = "Saida por Venda"
                                Else
                                    !codmov = "13"
                                    !nomemov = "Saida por Troca"
                                End If
                                !tipomov = "S"
                                !Data = Date
                                !quantidade = nQuant
                                !Preco = nPreco
                                !Total = nTotal
                                !codcor = cCodCor
                                !codtam = CCodTam
                                !LOJA = Form1.lojaAtual.Recordset!Codigo
                                .Update
                            End With
                        End If
                    End With
                    .MoveNext
                Wend
            End If
        End With
        AtualizaEstoque = 1
   
Exit Function
eorirk:
MsgBox Err.Description
Resume Next
   
End Function

Function ConsistenciaDados() As Integer
On Error GoTo sdkjsdjk

  If Len(Txtfields(3)) = 0 Then
     MsgBox "Informe o VENDEDOR", vbCritical, "Inconsistencia de Informações"
     ConsistenciaDados = 0
     Exit Function
  End If
  If data1.Recordset.RecordCount = 0 Then
     MsgBox "Orçamento nao pode ser fechado sem itens", vbCritical, "Inconsistencia de Informações"
     ConsistenciaDados = 0
     Exit Function
  End If
  If CCur(totalmov) <= 0 Then
     If gradedevolver.Visible = False And ItensADevolver.Recordset.RecordCount <= 0 Then
        MsgBox "Operação NÃO pode ser fechada com valor ZERADO ou NEGATIVO ", vbCritical, "Inconsistencia de Informações"
        ConsistenciaDados = 0
        Exit Function
    End If
  
  End If
  With data1.Recordset
    If .RecordCount = 0 Then
        MsgBox "Não existem itens escolhidos?", vbCritical, "Inconsistencia de Informações"
        ConsistenciaDados = 0
        Exit Function
    Else
        .MoveFirst
        nTotalVenda = 0
        While Not .EOF
            If TestarCampo(!quantidade, "N") = 0 Then
                MsgBox "Campo QUANTIDADE invalida !!!!", vbInformation, "Inconsistencia dos Dados"
                ConsistenciaDados = 0
                Exit Function
            End If
            If TestarCampo(!Preco, "N") = 0 Then
                MsgBox "Campo PREÇO invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                ConsistenciaDados = 0
                Exit Function
            End If
            If TestarCampo(!Total, "N") = 0 Then
                MsgBox "Campo TOTAL invalido !!!!", vbInformation, "Inconsistencia dos Dados"
                ConsistenciaDados = 0
                Exit Function
            End If
            If (!quantidade * !Preco) - IIf(IsNull(!descv), 0, IIf(TestarCampo(!descv, "N", "S") = 1, !descv, 999)) <> !Total Then
               MsgBox "Valor do campo TOTAL do ITEM não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
               ConsistenciaDados = 0
               Exit Function
            End If
            nTotalVenda = nTotalVenda + ((!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv))
            .MoveNext
        Wend
        If nTotalVenda <> CCur(totalbruto) Then
           MsgBox "A SOMATORIA dos itens escolhidos não confere com o TOTAL BRUTO!!!!", vbInformation, "Inconsistencia dos Dados"
           ConsistenciaDados = 0
           Exit Function
        End If
          
             nTotalTroca = 0
             If ItensADevolver.Recordset.RecordCount > 0 Then
             If Len(Trim(totalbruto2)) > 0 Then
                If TestarCampo(totalbruto, "N") = 0 Then
                   MsgBox "O TOTAL BRUTO da TROCA INVALIDO!!!!", vbInformation, "Inconsistencia dos Dados"
                   ConsistenciaDados = 0
                   Exit Function
                Else
                   If CCur(totalbruto2) <= 0 Then
                      MsgBox "O TOTAL BRUTO da TROCA INVALIDO!!!!", vbInformation, "Inconsistencia dos Dados"
                      ConsistenciaDados = 0
                      Exit Function
                   End If
                   nTotalTroca = CCur(totalbruto2)
                End If
             End If
             End If
             
             If Len(Trim(DescNota)) = 0 Then
             If CCur(totalbruto) - nTotalTroca <> CCur(totalmov) Then
                MsgBox "O TOTAL BRUTO não confere com o TOTAL LIQUIDO!!!!", vbInformation, "Inconsistencia dos Dados"
                ConsistenciaDados = 0
                Exit Function
             End If
          End If
              If DescNota = "" Then
                 nDescNota = 0
              Else
                 nDescNota = CCur(DescNota)
              End If
              If TestarCampo(CCur(nDescNota), "N", "S") = 0 Then
                MsgBox "O campo DESCONTO inválido !!!!", vbInformation, "Inconsistencia dos Dados"
                ConsistenciaDados = 0
                Exit Function
             Else
                If CCur(totalbruto) - CCur(nDescNota) - nTotalTroca <> CCur(totalmov) Then
                   MsgBox "O TOTAL GERAL nao confere !!!!", vbInformation, "Inconsistencia dos Dados"
                   ConsistenciaDados = 0
                   Exit Function
                End If
             End If
      End If
  End With
    
ConsistenciaDados = 1

Exit Function
sdkjsdjk:
MsgBox Err.Description & " - ConsistenciaDados"
Resume Next
End Function

Function TestarCampo(cCampo As Variant, cTipo As String, Optional cAceitaZero As String) As Integer
On Error GoTo dkdfjkdfjk

TestarCampo = 1
Exit Function

If cAceitaZero = "" Then
     cAceitaZero = "N"
End If


If IsNull(cCampo) Then
   TestarCampo = 0
   Exit Function
End If


If cTipo = "N" Then
   If Not IsNumeric(cCampo) Then
      TestarCampo = 0
      Exit Function
   End If
   If cAceitaZero = "S" Then
      If cCampo < 0 Then
         TestarCampo = 0
         Exit Function
      End If
   Else
      If cCampo <= 0 Then
         TestarCampo = 0
         Exit Function
      End If
   End If
ElseIf cTipo = "D" Then
      If Not IsDate(cCampo) Then
         TestarCampo = 0
         Exit Function
      End If
      If Year(cCampo) <= 1900 Then
         TestarCampo = 0
         Exit Function
      End If
End If




TestarCampo = 1


Exit Function
dkdfjkdfjk:
MsgBox Err.Description
TestarCampo = 0

End Function
  
Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:
Dim vValor As Long
Dim nCodigoOrcamento As Double

 
    
    If Me.Enabled = False Then
        Me.Enabled = True
        Exit Sub
    End If
    cNomeCliente = dbcombo1
    
    vValor = CLng(totalmov)
    If vValor < 0 Then
        If gradedevolver.Visible = False And ItensADevolver.Recordset.RecordCount <= 0 Then
            MsgBox "Não se pode finalizar a operação com o VALOR TOTAL menor do que 0 (ZERO).", vbInformation, "VALOR TOTAL NEGATIVO"
            dbgrid1.SetFocus
            Exit Sub
        End If
    End If
     
    
    
    If Form1.Limpa_Erros_Venda_Orcamento = False Then
        Exit Sub
    End If
    Me.Enabled = False
    
    If Len(Trim(Txtfields(5))) = 0 Then
        nCodigoOrcamento = datPrimaryRs.Recordset!Codigo
        Txtfields(5) = nCodigoOrcamento
    End If
    
    
    
    If data5.Recordset.RecordCount = 0 And tipodocumento <> "Cotação" And totalmov > 0 Then
        DoEvents
        naofaz = "S"
        troconota.vTipoDocumento = tipodocumento
        troconota.vFormulario = "Orçamento"
        troconota.dinheiro = totalmov
        troconota.Show 1
        DoEvents
        data5.Refresh
        If data5.Recordset.RecordCount > 0 Then
            data5.Recordset.MoveFirst
            If data5.Recordset!valor <> Orcamento.totalmov Or IsNull(data5.Recordset!valor) = True Then
                BloqueiaCampos (False)
                'Form1.Cancela_Recebimento
                BloqueiaCampos (True)
                Form1.mensagem_usuario = ""
                MsgBox "O Valor informado na Forma de Pagamento não confere com o TOTAL da Venda." & vbCrLf & "Por favor, tente novamente.", vbInformation, "Automação DinnamuS"
                Exit Sub
            End If
        Else
            Form1.mensagem_usuario = ""
            Exit Sub
        End If
    Else
       If tipodocumento <> "Cotação" And totalmov > 0 Then
       
            If Not VerificaSomaDasParcelas(data7.Recordset, CCur(totalmov)) Then
               MsgBox "A somatoria das parcelas não confere com o Total da Nota" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation
               Form1.mensagem_usuario = ""
               Me.Enabled = True
               Exit Sub
            End If
       
           If tipodocumento <> "Cotação" And Trim(Txtfields(2)) <> "0" Then
            'Verifica Limite do cliente
            Dim bControlaLimite As Boolean: Dim bControlaAtraso As Boolean
            bControlaLimite = IIf(IsNull(Form1.lojaAtual.Recordset!ControleLimiteCredito), False, Form1.lojaAtual.Recordset!ControleLimiteCredito)
            bControlaAtraso = IIf(IsNull(Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso), False, Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso)
            If bControlaLimite Or bControlaAtraso Then
                If Not bPodeLiberarVendaAcimaDoLimite Or nCodigoClienteVendaLiberada <> Txtfields(2) Then
                    Dim nValorVendaDuplicata As Currency
                    Dim nValorLimite As Currency
                    nValorLimite = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
                    With data5.Recordset
                         If .RecordCount > 0 Then
                            .MoveFirst
                            While Not .EOF
                                     If !Destino = "A Receber & Crediario" Then
                                         nValorVendaDuplicata = IIf(IsNull(!valor), 0, !valor)
                                     End If
                                      .MoveNext
                            Wend
                         End If
                    End With
                    
                    If Not bPodeLiberarVendaCredAtraso Then
                        If nValorVendaDuplicata > 0 And bControlaAtraso And ValorEmAbertoDuplicata(Txtfields(2), Form1.lojaAtual.Recordset!Codigo, True) > 0 Then
                           Dim nCodigoUsuario As Integer
                           MsgBox UCase("Existe(m) pelo menos uma duplicata em Atraso. " & vbCrLf & vbCrLf & "Esta venda somente poderá ser Autorizada mediante senha"), vbInformation, "Duplicatas em Atraso"
                           naofaz = "S"
                            
                           nCodigoUsuario = FormularioIdentificarUsuario()
                           
                           If nCodigoUsuario = 0 Then nCodigoUsuario = -1
                           
                           bPodeLiberarVendaCredAtraso = False
                           If VerificaAcesso("VendaCredAtraso", nCodigoUsuario) > 0 Then
                              nRet = Auditar("Venda Crediario em Atraso", "Autorizacao Dado pelo usuario:" & NomeUsuario(nCodigoUsuario) & " - Vda. No.:" & Txtfields(0))
                              bPodeLiberarVendaCredAtraso = True
                           Else
                              MsgBox UCase("Usuário não possui permissão para autorizar esta operação"), vbInformation
                           End If
                           If Not bPodeLiberarVendaCredAtraso Then
                              Exit Sub
                           End If
                        End If
                    End If
                    
                    If nValorVendaDuplicata > 0 And bControlaLimite Then
                       If nValorVendaDuplicata + ValorEmAbertoDuplicata(Txtfields(2), Form1.lojaAtual.Recordset!Codigo) > nValorLimite Then
                          MsgBox "O LIMITE DE COMPRA SERÁ ULTRAPASSADO" & vbCrLf & vbCrLf & "caso está venda sejá realizada. Favor Verificar o extrato do cliente", vbInformation
                          naofaz = "S"
                          ChamaExtratoNoFechamento Txtfields(2), dbcombo1, IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
                          'ConsultaDuplicatas.Txtfields(2).Text = Txtfields(2)
                          'ConsultaDuplicatas.nome = dbcombo1
                          'ConsultaDuplicatas.bPodeTentarLiberar = True
                          'ConsultaDuplicatas.nLimiteTotal = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
                          'ConsultaDuplicatas.Show 1
                          If Not bPodeLiberarVendaAcimaDoLimite Then
                             Exit Sub
                          End If
                       End If
                    End If
                End If
            End If
          troconota.vTipoDocumento = tipodocumento
          troconota.AcionaGavetaDinheiro
       End If
    End If
    
    If data5.Recordset.RecordCount > 0 And tipodocumento <> "Cotação" Then
        With data5.Recordset
            If .RecordCount > 0 Then
                nInformado = 0
                .MoveFirst
                While Not .EOF
                    nInformado = nInformado + !valor
                    .MoveNext
                Wend
                .MoveFirst
                If nInformado <> CCur(totalmov) Then
                    MsgBox "O valor informado e NÃO CONFERE com (a) " & UCase(tipodocumento), vbInformation
                    Me.Enabled = True
                    Exit Sub
                End If
            End If
        End With
    End If
    
    
    
    'INICIA TRANSACTION DO PROCESSO DE VENDA
    
   
      
       
    
       Form1.mensagem_usuario = "Finalizando a Venda."
       While famMensagem.Visible = False
             DoEvents
       Wend
        DoEvents
    End If
    
    If tipodocumento = "Venda" And totalmov > 0 Then
        If Form1.vECF = "Bematech MP20 FII" Or Form1.vECF = "Bematech MP20 FI" Then
            naofaz = "S"
            BloqueiaCampos (True)
            nRet = CupomBematech()
            If bSituacaoTransacaoTef = 3 Or bSituacaoTransacaoTef = 4 Then
                MsgBox "ESTA VENDA SERÁ CANCELADA.", vbExclamation, "DinnamuS"
                ExcluirVenda ("ESTA VENDA FOI CANCELADA")
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            End If
            If Not nRet Then
                If bSituacaoTransacaoTef <> 2 Then
                   MsgBox "A VENDA NÃO PODE SER CONCLUIDA. FAVOR TENTAR NOVAMENTE", vbExclamation
                   Me.Enabled = True
                Else
                   BloqueiaCampos (False)
                End If
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            Else
               DoEvents
               bSituacaoTransacaoTef = 0
            End If
        ElseIf Form1.vECF = "Daruma" Then
            naofaz = "S"
            nRet = CupomDaruma()
            If bSituacaoTransacaoTef = 3 Or bSituacaoTransacaoTef = 4 Then
                MsgBox "ESTA VENDA SERÁ CANCELADA.", vbExclamation, "DinnamuS"
                ExcluirVenda ("ESTA VENDA FOI CANCELADA")
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            End If
            BloqueiaCampos (True)
            If Not nRet Then
                If bSituacaoTransacaoTef <> 2 Then
                   MsgBox "A VENDA NÃO PODE SER CONCLUIDA. FAVOR TENTAR NOVAMENTE", vbExclamation
                Else
                   BloqueiaCampos (False)
                End If
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            Else
               DoEvents
               bSituacaoTransacaoTef = 0
            End If
        ElseIf Form1.vECF = "NCR" Then
            nRet = CupomNCR()
            Me.Enabled = True
            If Not nRet Then
                If bSituacaoTransacaoTef <> 2 Then
                   MsgBox "A VENDA NÃO PODE SER CONCLUIDA. FAVOR TENTAR NOVAMENTE", vbExclamation
                   BloqueiaCampos (True)
                Else
                   BloqueiaCampos (False)
                End If
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            Else
                DoEvents
                bSituacaoTransacaoTef = 0
            End If
        Else: Form1.vECF = "Corisco"
            nRet = CupomCorisco()
        End If
    End If
    
    
    
    If tipodocumento <> "Cotação" Then
    
        
       
    
       If Not InicializaConexao(Orcamento.datPrimaryRs.ConnectionString) Then
          TerminaConexao True
          MsgBox cMensagemVendaNaoConcluida, vbInformation
          Exit Sub
       End If
    
        If Form1.Fecha_Venda_Orcamento(vCodigoControleCX) = False Then
            TerminaConexao True
            MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
            Form1.mensagem_usuario = ""
            Me.Enabled = True
            Exit Sub
        End If
        
        If vValor <> 0 Then
        
            'If VerificaVenda() = False Then
            '    TerminaConexao True
            '    MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
            '    Form1.mensagem_usuario = ""
            '    Me.Enabled = True
            '    Exit Sub
            'End If
        End If
        
        If Not Form1.Efetiva_Itens_Orcamento Then
            TerminaConexao True
            MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
            Form1.mensagem_usuario = ""
            Me.Enabled = True
            Exit Sub
        End If
        
        If gradedevolver.Visible = True And ItensADevolver.Recordset.RecordCount > 0 Then
            If BaixaEstoque(Form1.lojaAtual.ConnectionString, ItensADevolver.Recordset, datPrimaryRs.Recordset!Codigo, 12, "Entrado por Troca", "E", Form1.vCodigoLoja) = False Then
                TerminaConexao True
                MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            End If
            If BaixaEstoque(Form1.lojaAtual.ConnectionString, data1.Recordset, datPrimaryRs.Recordset!Codigo, 13, "Saida por Troca", "S", Form1.vCodigoLoja) = False Then
                TerminaConexao True
                MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            End If
        Else
            If BaixaEstoque(Form1.lojaAtual.ConnectionString, data1.Recordset, datPrimaryRs.Recordset!Codigo, 2, "Saida por Venda", "S", Form1.vCodigoLoja) = False Then
                TerminaConexao True
                MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
                Form1.mensagem_usuario = ""
                Me.Enabled = True
                Exit Sub
            End If
        End If
         
         
        If Not Atendimento_TransformaCotacaoEmVenda(CDbl(datPrimaryRs.Recordset!Codigo), CCur(totalmov), vCodigoControleCX, Form1.CodOperadorCaixa, Form1.CODCAIXA, _
             CInt(Txtfields(3)), Left(dbcombo3, 50), CDbl(Txtfields(2)), cNomeCliente, DescNota, Perdescnota, totalbruto) Then
           TerminaConexao True
           MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
           Form1.mensagem_usuario = ""
           Me.Enabled = True
           Exit Sub
        End If
        
        If Not TerminaConexao Then
           MsgBox cMensagemVendaNaoConcluida, vbInformation
           Exit Sub
        End If
        datPrimaryRs.Recordset.CancelUpdate
    Else
        datPrimaryRs.Recordset!recebido = "N"
        datPrimaryRs.Recordset.Update
        datPrimaryRs.Recordset.MoveLast
 
    End If
    
    
    
    
    If tipodocumento <> "Venda" And vControleImpressao = False Then
        Form1.mensagem_usuario = "Impressão do Orçamento."
        If MsgBox("Deseja Imprimir " & tipodocumento & " ?", vbYesNo, "Orçamento") = vbYes Then
           dbcombo1 = cNomeCliente
           nRet3 = ImprimeOrcamentoModoTexto(1)
           vControleImpressao = True
           Form1.mensagem_usuario = ""
        End If
        If data5.Recordset.RecordCount > 0 Then
            data5.Recordset.MoveFirst
        End If
            While Not data5.Recordset.EOF
            If data5.Recordset!Destino = "A Receber & Crediario" Then
                data7.Recordset.MoveFirst
                While Not data7.Recordset.EOF
                    If data7.Recordset!controle = data5.Recordset!controle Then
                        cImprimeCarne = data7.Recordset!tipodoc
                    End If
                    data7.Recordset.MoveNext
                Wend
                If cImprimeCarne = "Carnê" Then
                   Form1.mensagem_usuario = "Impressão do Carnê de Pagamento."
                   If MsgBox("Deseja Imprimir o CARNÊ ?", vbYesNo, "Orçamento") = vbYes Then
                      ImprimeCarne
                      Form1.mensagem_usuario = ""
                   End If
                End If
            End If
            data5.Recordset.MoveNext
        Wend
    End If

    Form1.mensagem_usuario = ""
    Me.Enabled = True
    
    'If Not Form1.lojaAtual.Recordset!NaoLimpaGravar Then
     '   vEfetivandoVenda = True
        cmdAdd_Click
  '      vEfetivandoVenda = False
  '  End If

Exit Sub
UpdateErr:
MsgBox Err.Description & " - DinnamuS"
Form1.mensagem_usuario = ""
vEfetivandoVenda = False
Resume Next

End Sub
Function NomeUsuario(nCodigoUsuario As Integer) As String
On Error GoTo skdjskdj


adoGeral.RecordSource = "select nome from usuario where codigo=" & nCodigoUsuario
adoGeral.Refresh

If adoGeral.Recordset.RecordCount > 0 Then NomeUsuario = adoGeral.Recordset!nome

Exit Function
skdjskdj:
MsgBox Err.Description

End Function
Function ChamaExtratoNoFechamento(cCodCliente As String, cNomeClienteExtrato As String, nLimiteTotal As Currency)
On Error GoTo askjakska

    ConsultaDuplicatas.nCodigoClienteLiberar = Txtfields(2)
    ConsultaDuplicatas.nNumeroVendaLiberar = Txtfields(0)
    ConsultaDuplicatas.Txtfields(2).Text = cCodCliente
    ConsultaDuplicatas.nome = cNomeClienteExtrato
    ConsultaDuplicatas.bPodeTentarLiberar = True
    ConsultaDuplicatas.nLimiteTotal = nLimiteTotal 'IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
    ConsultaDuplicatas.Show 1
    
    Exit Function
askjakska:
    MsgBox Err.Description
End Function
Private Sub cmdClose_Click()
On Error GoTo Erro

If bSituacaoTransacaoTef = 2 Then
   MsgBox "Não é possivel Fechar a venda neste modo " & vbCrLf & vbCrLf & "(TROCA DE FORMA DE PAGAMENTO CUPOM-TEF)." & vbCrLf & vbCrLf & "Caso deseje fecha-lo, CANCELE A VENDA. !!!!", vbExclamation
   dbgrid3.SetFocus
   SendKeys "{END}"
   Exit Sub
End If

Dim cStatus, T As String
  If MsgBox("Deseja Fechar " & tipodocumento & " ?", vbYesNo) = vbYes Then
     If SOORC = "S" Then
        End
     End If
    Unload Me
  End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo sjnsdjk
    
    If App.PrevInstance = False Then
        GeraPrimeiro = 0
        bSituacaoTransacaoTef = 0 ' Sem Transacao
    ElseIf App.PrevInstance = True And tipodocumento = "Venda" Then
        MsgBox "Este módulo já esta em uso.", vbExclamation, "DinnamuS - Vendas"
        End
    End If
    
Exit Sub
sjnsdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo djkdjk

If Form1.vECF = "Bematech MP20 FI" Then
   iRetorno = FechaPorta()
   If iRetorno = 0 Then
      MsgBox "Erro na tentativa de fechar porta " & Form1.cPorta, vbInformation, "Bematech"
   End If
End If

Exit Sub
djkdjk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
    If KeyAscii = 13 Then
          Text1_KeyPress (13)
          KeyAscii = 0
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
    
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

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedevolver_GotFocus()
On Error GoTo kjdjkdkj
    With ItensADevolver.Recordset
         If .RecordCount = 0 Then
            .AddNew
            !Codigo = Val(datPrimaryRs.Recordset!Codigo)
            .Update
            .MoveFirst
         End If
    End With
    If AtualizaGradeDevolver = 0 Then
       ItensADevolver.Refresh
       AtualizaGradeDevolver = 1
    End If
Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedevolver_KeyPress(KeyAscii As Integer)
On Error GoTo errocampo

            If gradedevolver.Col = 0 And Chr(KeyAscii) Like "[0-9]" Then
               Exit Sub
            End If
            If KeyAscii = 27 Then
               KeyAscii = 0
               cmdClose_Click
               Exit Sub
            End If
            
            If tipodocumento = "Venda" Then
               If Not IsNull(data1.Recordset!impresso) Then
                  KeyAscii = 0
                  Exit Sub
               End If
            End If
            If (gradedevolver.Col = 5) And (KeyAscii >= 32 Or KeyAscii = vbKeyBack) And VerificaAcesso("MudarPreco") = 0 Then
               KeyAscii = 0
              Exit Sub
            End If

            If (gradedevolver.Col = 6 Or gradedevolver.Col = 7) And KeyAscii = 13 Then
               With ItensADevolver.Recordset
                    nTotal = .RecordCount
                    nRegistroatual = .AbsolutePosition
                    .Update
                    .Requery
                    If nTotal = nRegistroatual Then
                       .MoveLast
                    Else
                       .Move nRegistroatual - 1, 1
                    End If
                    If gradedevolver.Col = 6 Then ' CÓDIGO QUE PROCESSA O DESCONTO EM PORCENTAGEM
                        If Not IsNull(!Precooriginal) Then
                            If !descp > Form1.lojaAtual.Recordset!descontomaximo And VerificaAcesso("LiberarDesconto") = 0 And !permitidodesconto = "N" Then
                               MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                               naofaz = "S"
                               LiberarComSenha.dados = "NOTA " & Txtfields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & !descp
                               LiberarComSenha.vLiberaConsulta = "N"
                               LiberarComSenha.Show 1
                               If LiberadoDesconto <> "S" Then
                                   MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                                   !descp = 0
                                   .Update
                                   SendKeys "{0}" + "{enter}"
                                   Exit Sub
                               End If
                               nRet = Auditar("Desconto", "O usuário permitio o desconto de " & CStr(!descp) & " no orçamento " & Txtfields(5).Text & ".")
                               LiberadoDesconto = ""
                            End If
                            nPrecoProduto = !Preco
                            nTotalSemDesconto = nPrecoProduto * !quantidade
                            nPerc = IIf(IsNull(!descp), 0, !descp) / 100
                            nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                            !descv = nDesconto
                            !Total = (!quantidade * !Preco) - IIf(IsNull(nDesconto), 0, nDesconto)
                            .Update
                        End If
                    End If
                    If gradedevolver.Col = 7 Then ' CÓDIGO QUE PROCESSA O DESCONTO EM VALOR
                        If !descv > !Preco * !quantidade Then
                            MsgBox "Desconto acima do limite permitido", vbInformation
                            !descp = 0
                            .Update
                            SendKeys "{0}" + "{enter}"
                            Exit Sub
                        End If
                            nPercv = IIf(IsNull(!Preco) Or (CCur(!Preco) = 0), 1, Round((100 * !descv) / (!Preco * !quantidade), 1))
                            If nPercv > Form1.lojaAtual.Recordset!descontomaximo And VerificaAcesso("LiberarDesconto") = 0 And !permitidodesconto = "N" Then
                               MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
                               naofaz = "S"
                               LiberarComSenha.dados = "NOTA " & Txtfields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & !nPercv
                               LiberarComSenha.Show 1
                               If LiberadoDesconto <> "S" Then
                                   MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                                   !descv = 0
                                   .Update
                                   SendKeys "{0}"
                                Exit Sub
                            End If
                            LiberadoDesconto = ""
                        End If
                        !descp = nPercv
                        !Total = (!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv)
                        .Update
                    End If
               End With
            End If
            
            If gradedevolver.Col >= 5 And KeyAscii = 13 Then
                nPrecoOriginal = ItensADevolver.Recordset!Precooriginal
                nPrecoAtual = ItensADevolver.Recordset!Preco
                If ItensADevolver.Recordset.AbsolutePosition + 1 > 0 Then
                    ItensADevolver.Recordset!Total = ItensADevolver.Recordset!quantidade * ItensADevolver.Recordset!Preco - IIf(IsNull(ItensADevolver.Recordset!descv), 0, ItensADevolver.Recordset!descv)
                    ItensADevolver.Recordset.Update
                End If
                tabela.RecordSource = "Select * from itensdevolvidos where codigo=" & Val(Txtfields(0))
                tabela.Refresh
                totalbruto2 = 0
                With tabela.Recordset
                    If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                     .MoveFirst
                     While Not .EOF
                           totalbruto2 = totalbruto2 + IIf(IsNull(!Total) = True, 0, !Total)
                           .MoveNext
                     Wend
                     totalmov = IIf(Not IsNumeric(totalbruto), 0, totalbruto) - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2))
                     End If
                 End With
            End If
            
            If KeyAscii = 13 And (gradedevolver.Col = 0) And nOrdem = 0 Then
                gradedeprodutos.Caption = ""
                cCodBarra = ItensADevolver.Recordset!descricao
                With ItensADevolver.Recordset
                    nTotal = .RecordCount
                    nRegistroatual = .AbsolutePosition
                    .Update
                    .Requery
                    If nTotal = nRegistroatual Then
                       .MoveLast
                    Else
                       .Move nRegistroatual - 1, 1
                    End If
                End With
                If IsNull(ItensADevolver.Recordset!descricao) Then
                    SendKeys "{right}" + "{left}"
                    Exit Sub
                End If
                If Len(Trim(ItensADevolver.Recordset!descricao)) = 0 Then
                    SendKeys "{right}" + "{left}"
                    Exit Sub
                End If
                ncodgardeproduto = ""
            
            
                If Trim(ItensADevolver.Recordset!descricao) Like "*#*" And InStr(1, ItensADevolver.Recordset!descricao, " ") = 0 Then  'And Not Trim(ItensADevolver.Recordset!descricao) Like "*[ABCDEFGHIJKLMNOPQRSTUVXYZ]*" Then
                      ncodproduto = 0
                      ncodgardeproduto = 0
                      tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & ItensADevolver.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                      tabeladegrades.Refresh
                      If tabeladegrades.Recordset.RecordCount > 0 Then
                         ncodproduto = tabeladegrades.Recordset!Codigo
                         ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                      Else
                         If tabeladegrades.Recordset.RecordCount = 0 Then
                           tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & Val(ItensADevolver.Recordset!descricao) & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                           tabeladegrades.Refresh
                            If tabeladegrades.Recordset.RecordCount > 0 Then
                               ncodproduto = tabeladegrades.Recordset!Codigo
                               ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                            Else
                               If tabeladegrades.Recordset.RecordCount = 0 Then
                                  tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & ItensADevolver.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!Codigo
                                  tabeladegrades.Refresh
                                  If tabeladegrades.Recordset.RecordCount > 0 Then
                                     ncodproduto = tabeladegrades.Recordset!Codigo
                                     ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                  Else
                                    nQtPesoBalanca = 0
                                    vCodProdBalnca = ItensADevolver.Recordset!descricao
                                    If Left(vCodProdBalnca, 1) = "2" And Len(vCodProdBalnca) > 10 Then 'Parece ser Codigo de barra da Balanca
                                          cCodigoPLU = Val(Mid(vCodProdBalnca, 2, 6))
                                          data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and cadproduto.ref=" & cCodigoPLU
                                          data10.Refresh
                                          With data10.Recordset
                                               If .RecordCount > 0 Then 'e codigo da balanca
                                                  tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO, itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & ItensADevolver.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                                  tabeladegrades.Refresh
                                                  If tabeladegrades.Recordset.RecordCount > 0 Then
                                                      nQtPesoBalanca = Val(FormatStringEmPeso(Mid(vCodProdBalnca, 8, 5)))
                                                      ncodproduto = tabeladegrades.Recordset!Codigo
                                                      ncodgardeproduto = tabeladegrades.Recordset!chaveunica
                                                  Else
                                                      Exit Sub
                                                  End If
                                               End If
                                          End With
                                     Else
                                          If tabeladegrades.Recordset.RecordCount = 0 Then
                                             If Len(Trim(ItensADevolver.Recordset!descricao)) < 10 Then
                                                data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and codigo=" & Val(ItensADevolver.Recordset!descricao) '& "'" ' and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                                data10.Refresh
                                                With data10.Recordset
                                                    If .RecordCount = 0 Then
                                                       MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                       ItensADevolver.Recordset!CodProd = 0
                                                       ItensADevolver.Recordset!descricao = ""
                                                       ItensADevolver.Recordset.Update
                                                       Exit Sub
                                                     End If
                                                    If data10.Recordset!bloqueado = True Then
                                                       MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                                       Exit Sub
                                                     End If
                                                     tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                                                     tabeladegrades.Refresh
                                                     TIPO = "Devolvidos"
                                                    AjustaGridDeItens
                                                     gradedeprodutos.Refresh
                                                     gradedeprodutos.Visible = True
                                                     gradedeprodutos.SetFocus
                                                     gradedeprodutos.Caption = "<< " & !nome & " >>"
                                                     TECLAENTER = "N"
                                                     SendKeys "{DOWN}"
                                                     Exit Sub
                                                   End With
                                                Else
                                                    MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                    ItensADevolver.Recordset!CodProd = 0
                                                    ItensADevolver.Recordset!descricao = ""
                                                    ItensADevolver.Recordset.Update
                                                    Exit Sub
                                                End If
                                             End If
                                          End If
                                     End If
                               End If
                            End If
                        End If

                        data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!Codigo & " and chaveunica=" & ncodproduto '& " and and loja=" & Form1.lojaAtual.RecordSource!Codigo
                        data10.Refresh
                        nRet = data10.Recordset.RecordCount
                        SendKeys "{Right}"
                        data10.Recordset.MoveFirst
                        If data10.Recordset!bloqueado = True Then
                           MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                           Exit Sub
                        End If
                        If tabeladegrades.Recordset!estoque <= 0 And vVendaSemEstoque = False Then
                           MsgBox "A loja << NÃO POSSUI >> mais este produto no ESTOQUE.", vbInformation, "DinnamuS"
                           Exit Sub
                        End If
                        tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.CHAVEUNICA =" & ncodgardeproduto & " AND loja=" & Form1.lojaAtual.Recordset!Codigo
                        tabeladegrades.Refresh
                        LiberadoDesconto = ""
                        If IsNull(data10.Recordset!percentualdeicms) = False Or data10.Recordset!percentualdeicms > 0 Then
                           cicmsp = data10.Recordset!percentualdeicms
                        Else
                           cicmsp = "17"
                        End If
                        cnomecorp = tabeladegrades.Recordset!COR
                        ccodtamp = tabeladegrades.Recordset!tamanho
                        ncodChaveid = tabeladegrades.Recordset!chaveunica
                        nprecop = Round(tabeladegrades.Recordset!Venda, 2)
                        nprecooriginalp = Round(tabeladegrades.Recordset!Venda, 2)
                        crefp = CodigoNota()
                        ntotalp = tabeladegrades.Recordset!Venda
                        If Not IsNull(data10.Recordset!unidade) Then
                           nunidadep = data10.Recordset!unidade
                        End If

                        With ItensADevolver.Recordset
                             .Update
                             !CodProd = ncodChaveid
                             !descricao = data10.Recordset!nome
                             !nome_impresso = IIf(IsNull(data10.Recordset!nomeimpresso), "", data10.Recordset!nomeimpresso)
                             !st = data10.Recordset![tributaçãoicms]
                             !codcor = ccodcorp
                             !nomecor = cnomecorp
                             !codtam = ccodtamp
                             nValorCusto = IIf(IsNull(data10.Recordset!ULTIMOPRECO), 0, data10.Recordset!ULTIMOPRECO)
                             !CUSTO = nValorCusto
                             nPerDecPerm = 0
                             nDescPreco = 0
                             If Not IsNull(data10.Recordset!PermitirDesconto) Then
                                If data10.Recordset!PermitirDesconto Then
                                   nPerDecPerm = IIf(IsNull(data10.Recordset!descPermitido), 0, data10.Recordset!descPermitido)
                                   nDescPreco = nprecop * (nPerDecPerm / 100)
                                End If
                                !permitidodesconto = "S"
                             Else
                                !permitidodesconto = "N"
                             End If
                             !descp = nPerDecPerm
                             !descv = nDescPreco
                             !Preco = nprecop
                             !Precooriginal = nprecooriginalp
                             !ref = crefp
                             !ICMS = cicmsp
                             !tabela = tabelaPrecoAtiva
                             If nQtPesoBalanca = Empty Or nQtPesoBalanca <= 0 Then
                                   !quantidade = 1
                             Else
                                   !quantidade = nQtPesoBalanca
                             End If
                             If Not IsNull(cunidadep) Then
                                !unidade = cunidadep
                             End If
                             !Total = ntotalp - nDescPreco
                             data1.Recordset.Update
                             If UCase(tipodocumento) = "COTAÇÃO" Then
                                If Form1.lojaAtual.Recordset!EstiloCotacao = True Then
                                   SendKeys "{DOWN}" + "{home}"
                                Else
                                   SendKeys "{right}" + "{right}" + "{right}"
                                End If
                             Else
                               If fltControleEstoque.Value = 0 Then
                                  SendKeys "{right}" + "{right}" + "{right}"
                               Else
                                  SendKeys "{DOWN}"
                               End If
                             End If
                        End With
                    End If
                Else
                    KeyAscii = 0
                    estoque = "S"
                    TIPO = "Devolver"
                    DBGRID5.Visible = True
                    Text1.Visible = True
                    Text1 = Orcamento.ItensADevolver.Recordset!descricao
                    data10.RecordSource = "select codigo,bloqueado,chaveunica,nome,loja,unidade from CadProduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!Codigo & " order by nome"
                    data10.Refresh
                    If data10.Recordset.RecordCount = 0 Then
                       DBGRID5.Visible = False
                       Text1.Visible = False
                       MsgBox "Produto não localizado !!!", vbInformation, "Cadastro de Produtos"
                       ItensADevolver.Recordset!CodProd = 0
                       ItensADevolver.Recordset!descricao = ""
                       ItensADevolver.Recordset.Update
                       Exit Sub
                    End If
                    If data10.Recordset!bloqueado = True Then
                       MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                       DBGRID5.Visible = False
                       Text1.Visible = False
                       Exit Sub
                    End If
                    
                    gradedeprodutos.Visible = True
                    NumRegSele = 0
                    
                    Text1.SetFocus
                    
                    SendKeys "{end}"
                    tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!chaveunica & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!Codigo
                    tabeladegrades.Refresh
                    gradedeprodutos.Columns(0).Caption = "Cor"
                    gradedeprodutos.Columns(0).Width = 1200
                    gradedeprodutos.Columns(1).Caption = "Tamanho"
                    gradedeprodutos.Columns(1).Width = 1000
                    gradedeprodutos.Columns(2).Caption = "Preço"
                    gradedeprodutos.Columns(2).Width = 1200
                    gradedeprodutos.Columns(2).NumberFormat = "0.00 "
                    gradedeprodutos.Columns(2).Alignment = dbgRight
                    gradedeprodutos.Columns(3).Caption = "Estoque"
                    gradedeprodutos.Columns(3).Width = 1200
                    gradedeprodutos.Columns(3).NumberFormat = "0.00 "
                    gradedeprodutos.Columns(3).Alignment = dbgRight
                    gradedeprodutos.Refresh
               End If
            End If
               
            If KeyAscii = 13 Then
                Limpa_Desconto
                If gradedevolver.Col > 6 Then
                    If IsNull(ItensADevolver.Recordset!descricao) Then
                        SendKeys "{home}"
                        Exit Sub
                    End If
                    If Len(Trim(ItensADevolver.Recordset!descricao)) = 0 Then
                        MsgBox data1.Recordset.RecordCount
                        data1.Recordset.Delete
                        data1.Recordset.MoveNext
                        Exit Sub
                    End If
                    If tipodocumento = "Venda" And nConcomitante = 0 Then
                       If IsNull(ItensADevolver.Recordset!impresso) Then
                         If Trim(datPrimaryRs.Recordset!INICIOCUPOM) = "N" Then
                             datPrimaryRs.Recordset!INICIOCUPOM = "S"
                             datPrimaryRs.Recordset.Update
                          End If
                       End If
                    End If
                    SendKeys "{home}" + "{down}"
                ElseIf gradedevolver.Col > 0 Then
                    With ItensADevolver.Recordset
                        nTotal = .RecordCount
                        nRegistroatual = .AbsolutePosition
                        .Update
                        .Requery
                        If nTotal = nRegistroatual Then
                           .MoveLast
                        Else
                           .Move nRegistroatual - 1, 1
                        End If
                        nPrecoProduto = !Preco
                        nTotalSemDesconto = nPrecoProduto * !quantidade
                        nPerc = IIf(IsNull(!descp), 0, !descp) / 100
                        nDesconto = Round(nTotalSemDesconto * nPerc, 2)
                        !descv = nDesconto
                        !Total = !quantidade * !Preco - nDesconto
                        .Update
                    End With
                    If (gradedevolver.Col = 4) And VerificaAcesso("MudarPreco") = 0 Then
                        SendKeys "{right}" + "{right}" + "{right}" + "{enter}"
                        Exit Sub
                    End If
                    If Form1.lojaAtual.Recordset!descontomaximo = 0 And gradedevolver.Col >= 5 Then
                        SendKeys "{right}" + "{right}" + "{right}" + "{enter}"
                        Exit Sub
                    Else
                        SendKeys "{right}"
                        Exit Sub
                    End If
                End If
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

Private Sub gradedevolver_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo

If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
         
            ElseIf KeyCode = vbKeyF6 Then
                   'If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    'End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command1_Click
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



If KeyCode = vbKeyF11 Then
                  With ItensADevolver.Recordset
                        If Len(!IDUNICO) > 0 Then
                          .Delete
                             ItensADevolver.Refresh
                             If .RecordCount = 0 Then
                                .AddNew
                                !Codigo = Val(Txtfields(0))
                                .Update
                                ItensADevolver.Refresh
                                
                             End If
                      
                        End If
                  End With
                
          
                    totalmov2 = 0
                    totalbruto2 = 0
                    tabela2.Refresh
                     
                    With tabela2.Recordset
                        If tabela2.Recordset.RecordCount > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov2 = totalmov2 + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                         totalbruto2 = totalmov2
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
                         
                         nDescontoNota = 0
                         If Len(Trim(DescNota)) > 0 Then
                            If IsNumeric(CCur(DescNota)) Then
                               nDescontoNota = CCur(DescNota)
                            End If
                         End If
                         
                         totalmov = totalmov - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)) - nDescontoNota
                         Else
                          nDescontoNota = 0
                         If Not IsNull(datPrimaryRs.Recordset!DESCONTO) Then
                            If IsNumeric(datPrimaryRs.Recordset!DESCONTO) Then
                               nDescontoNota = datPrimaryRs.Recordset!DESCONTO
                            End If
                         End If
                                
                            totalmov = CCur(totalbruto) - nDescontoNota
                         End If
                     End With
            Exit Sub
        

End If

If KeyCode = 13 Then
               With ItensADevolver.Recordset
                    If gradedevolver.Col >= 2 Then
                    If .AbsolutePosition + 1 > 0 Then
                        If !quantidade > 9999 Then
                            MsgBox "Quantidade informada invalida", vbInformation
                            !quantidade = 0
                            .Update
                            .Requery
                            SendKeys "{0}"
                            Exit Sub
                        End If
                        If Not IsNull(!quantidade) And Not IsNull(!Preco) Then
                          !Total = (!quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv)
                          .Update
                        End If
                    End If
                    
                    End If
               End With
            End If
            '
                    tabela2.RecordSource = "Select * from ITENSDEVOLVIDOS where codigo=" & Val(Txtfields(0))
                    tabela2.Refresh
            
                    totalmov = 0
                    With tabela2.Recordset
                        If tabela2.Recordset.AbsolutePosition + 1 > 0 Then
                         .MoveFirst
                         While Not .EOF
                               totalmov2 = totalmov2 + IIf(IsNull(!Total) = True, 0, !Total)
                               .MoveNext
                         Wend
                         totalbruto2 = totalmov2
                         
                         nDescontoNota = 0
                         If Len(Trim(DescNota)) > 0 Then
                            If IsNumeric(CCur(DescNota)) Then
                               nDescontoNota = CCur(DescNota)
                            End If
                         End If
                        
                        totalmov = CCur(IIf(Len(Trim(totalbruto)) = 0, "0", totalbruto)) - totalmov2 - nDescontoNota
                        
                        End If
                    End With
                         
Exit Sub

errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
   SendKeys "{0}"
   
Else
   MsgBox Err.Number & " - " & Err.Description
End If
Resume Next

End Sub

Private Sub gradedevolver_OnAddNew()
On Error GoTo Erro
  ItensADevolver.Recordset!Codigo = Txtfields(0)
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
On Error GoTo ssj

    If KeyAscii = 27 Then
        grdDataGrid.Visible = False
        dbgrid1.SetFocus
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
On Error GoTo ssj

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
       DetalheForma.vTipoPagamento = data11.Recordset!Destino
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
    With Orcamento.data5.Recordset 'Adciona no pagtoorc
        
        .AddNew
        !Codigo = Orcamento.Txtfields(0)
        !codforma = data11.Recordset!Codigo 'data11 -> TiposdePagamentos
        !forma = data11.Recordset!GRUPOFORMA
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        !GRUPOFORMA = data11.Recordset!descricao
        !TEF = data11.Recordset!TEF
        !idforma = data11.Recordset!chaveunica
        !valor = Orcamento.totalmov
        !datafat = Date
        !parcelas = nParcelasAReceber
        !Destino = data11.Recordset!Destino
        !Cartao = data11.Recordset!Cartao
        !avista = data11.Recordset!avista
        !letra = data11.Recordset!letra
        !geradorparcelas = data11.Recordset!utilizacheque
        Orcamento.data5.Recordset.Update
        Orcamento.data5.Recordset.MoveLast
        
        nIdUnicoPgto = !IDUNICO
        cTipoDoc = data11.Recordset!tipodoc
        cDestino = data11.Recordset!Destino
        nCartao = data11.Recordset!Cartao
        cAvista = data11.Recordset!avista
    
    End With
    Orcamento.data5.Recordset.Update
    
    If Orcamento.data5.Recordset.RecordCount > 0 And Orcamento.data5.Recordset.AbsolutePosition + 1 = 0 Then
        Orcamento.data5.Recordset.MoveLast
    End If
    
    Orcamento.data5.Recordset!forma = data11.Recordset!GRUPOFORMA
    Orcamento.data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
    Orcamento.data5.Recordset!dias = 0
    Orcamento.data5.Recordset!datafat = Date
    cControle = Mid(Time, 7, 2)
    Orcamento.data5.Recordset!controle = cControle
    Orcamento.data5.Recordset!valor = Orcamento.totalmov - ntotalavista
    Orcamento.data5.Recordset.Update
    
    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & Orcamento.data5.Recordset!idforma & "'"
    tabparcelas.Refresh
    
    nValorParcelado = Orcamento.totalmov - ntotalavista
    
    If Orcamento.data7.Recordset.RecordCount > 0 Then
        Orcamento.data7.Recordset.MoveLast
        nParc = Orcamento.data7.Recordset!parcela + 1
    Else
        nParc = 1
    End If
    nPrimeiro = 0
            
    If data11.Recordset!utilizacheque = "N" Then
        
        nParcelasAtual = 1
        nValorParcela = Round(nValorParcelado / nParcelasAReceber, 2)
        nValorDiferenca = (Round(nValorParcelado - (nValorParcela * nParcelasAReceber), 2))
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
                data4.RecordSource = "select * from clientes where codigo=" & Val(Txtfields(2))
                data4.Refresh
                data4.Recordset.MoveFirst
                If Not IsNull(data4.Recordset!CPF) Then
                   cCpf = data4.Recordset!CPF
                Else
                   cCpf = ""
                End If
                 Incluir_cheque Orcamento.Txtfields(0), nParc, emissao, dDataVencimento, nValorParcela, dbcombo1, dbcombo1, cCpf, cCpf, Txtfields(2), cControle
                naofaz = "S"
            End If
             Incluir_Parcorc Orcamento.Txtfields(0), nParc, dDataVencimento, nValorParcela, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
            nParc = nParc + 1
            nParcelasAtual = nParcelasAtual + 1
        Wend
        
    Else
        With tabparcelas.Recordset
            If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                nDias = Val(!dias)
                nPerc = !percentual
                cTipo = "" ' Duplicata normal
                If cDestino = "Cheques Recebidos" Then
                    data4.RecordSource = "select * from clientes where codigo=" & Val(Txtfields(2))
                    data4.Refresh
                    data4.Recordset.MoveFirst
                    If Not IsNull(data4.Recordset!CPF) Then
                        cCpf = data4.Recordset!CPF
                    Else
                       cCpf = ""
                    End If
                     Incluir_cheque Orcamento.Txtfields(0), nParc, emissao, DateAdd("d", Val(nDias), Orcamento.MaskEdBox1), nValorParcelado * Val(nPerc) / 100, dbcombo1, dbcombo1, cCpf, cCpf, Txtfields(2), cControle
                    naofaz = "S"
                End If
                 Incluir_Parcorc Orcamento.Txtfields(0), nParc, DateAdd("d", Val(nDias), Orcamento.MaskEdBox1), nValorParcelado * Val(nPerc) / 100, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
                nParc = nParc + 1
                .MoveNext
                Wend
            End If
        End With
    End If
    
    If cDestino = "Cheques Recebidos" Then
       naofaz = "S"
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
    
    dbgrid3.SetFocus
    SendKeys "{right}" + "{right}" + "{end}" + "{up}"

End If

Exit Sub
ssj:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Label2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next

           Dim nDescRestante As Currency
            nDescRestante = RetornaValorDescontoRestante() - IIf(IsNumeric(DescNota), CCur(DescNota), 0)
            If nDescRestante <> IIf(IsNumeric(DescNota), CCur(DescNota), 0) Then
                Label2.ToolTipText = "Desconto Máximo Restante R$ " & Format(nDescRestante, "##,##0.00")
            Else
                Label2.ToolTipText = "Desconto Máximo Restante R$ 0.00"
            End If
     
End Sub

Private Sub Label3_Click()

On Error Resume Next

DescNota = RetornaValorDescontoRestante()
DescNota.SetFocus
DescNota.SelStart = 0
DescNota.SelLength = Len(DescNota)
End Sub

Private Sub Label3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error Resume Next
            Dim nDescRestante As Currency
            nDescRestante = RetornaValorDescontoRestante() - IIf(IsNumeric(DescNota), CCur(DescNota), 0)
            If nDescRestante <> IIf(IsNumeric(DescNota), CCur(DescNota), 0) Then
                Label3.ToolTipText = "Desconto Máximo Restante R$ " & Format(nDescRestante, "##,##0.00")
            Else
                Label3.ToolTipText = "Desconto Máximo Restante R$ 0.00"
            End If
End Sub

Private Sub MaskEdBox1_GotFocus()
On Error GoTo Erro
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If datPrimaryRs.Recordset!feito = "N" Then
            MaskEdBox1.Mask = "99/99/99"
            Else
              
            End If
            End If
             If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
            If KeyAscii = 13 Then
               MaskEdBox2.SetFocus
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_LostFocus()
On Error GoTo Erro
    MaskEdBox1.Mask = ""
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox2_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
            Txtfields(1).SetFocus
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
On Error GoTo Erro
            MonthView1.Visible = False
            MaskEdBox1 = DateClicked
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox3_GotFocus()
On Error GoTo Erro
    MaskEdBox3.Mask = "99/99/99"
    MaskEdBox3.SelStart = 0
    MaskEdBox3.SelLength = Len(MaskEdBox3)
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
On Error GoTo sksjskd
If KeyAscii = 13 Then
   If Not IsDate(MaskEdBox3) Then
       MsgBox "Data inválida", vbInformation, "Vencimento de Parcela"
       MaskEdBox3.Mask = ""
       MaskEdBox3 = ""
       MaskEdBox3.Mask = "99/99/99"
       MaskEdBox3.SelStart = 0
       MaskEdBox3.SelLength = Len(MaskEdBox3)
       
       Exit Sub
       
   End If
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
On Error GoTo Erro
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   'If tipodocumento <> "Cotação" Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                    'End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox3_LostFocus()
On Error GoTo Erro
    MaskEdBox3.Mask = ""
    MaskEdBox3 = ""
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub modocheckout_Click()
On Error GoTo Erro
    If dbgrid1.Enabled = True Then
        dbgrid1.SetFocus
        SendKeys "{home}" + "{enter}"
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub mudartudo_Click()
On Error GoTo Erro
    MudarTodosPreco
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub NAOSAI_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If naoletecla = 0 Then
   
            If KeyCode = vbKeyF2 Then
               cmdAdd_Click
               NAOSAI = "sim"
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
                   NAOSAI = "sim"
            End If
Else
   naoletecla = 0
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub NAOSAI_LostFocus()
On Error GoTo Erro
    If NAOSAI = "sim" Then
       NAOSAI.SetFocus
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Pagamentos_Click()
On Error GoTo Erro
    If tipodocumento <> "Cotação" Then
        naofaz = "S"
        PagarDoc.Show 1
        dbgrid1.SetFocus
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Perdescnota_GotFocus()
On Error GoTo kjdkfjdkj
    If Form1.lojaAtual.Recordset!descontomaximo = 0 Then
        MsgBox "O Campo de Desconto foi bloqueado pelo Supervisor", vbInformation
        dbgrid1.SetFocus
        Exit Sub
    End If
    
    If Len(Txtfields(3)) > 0 Then
        If CCur(totalmov) = 0 Then
            MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
            dbgrid1.SetFocus
        Else
            If tipodocumento = "Cotação" Then
              nValorDescontoMaximo = VerificaDescontoDosItens()
              DescNota = nValorDescontoMaximo
              Perdescnota = (100 * nValorDescontoMaximo) / totalbruto
            End If
            Perdescnota.SelLength = Len(Perdescnota)
        End If
    Else
        MsgBox "É necessário informar o nome do vendedor"
        Txtfields(3).SetFocus
    End If
            
Exit Sub
kjdkfjdkj:
MsgBox Err.Description
Resume Next
            
End Sub

Private Sub Perdescnota_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
            If KeyAscii = 13 Then
               DescNota.SetFocus
               DescNota.SelLength = Len(DescNota)
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Perdescnota_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Function SomaOValorDosDescontos() As Currency
On Error GoTo dkjfdkfjk
nValorDescItens = 0
nValorBrutoSemDesconto = 0
nTotalDescItems = 0
With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
             If Not IsNull(!CodProd) And Not IsNull(!Preco) And Not IsNull(!quantidade) Then
                If IsNull(!descv) Then
                   nValDescItem = 0
                Else
                   If Len(Trim(!descv)) = 0 Then
                      nValDescItem = 0
                   Else
                      nValDescItem = !descv
                   End If
                End If
                nTotalDescItems = nTotalDescItems + nValDescItem
                nValorBrutoSemDesconto = nValorBrutoSemDesconto + (!Preco * !quantidade)
             End If
             .MoveNext
        Wend
        nDescSubtotal = CCur(DescNota)
        
        vNumerador = ((nDescSubtotal + nTotalDescItems) * 100)
        If vNumerador <> 0 And nValorBrutoSemDesconto <> 0 Then
             nDescTotalNotal = vNumerador / nValorBrutoSemDesconto
        Else
             nDescTotalNotal = 0
        End If
        SomaOValorDosDescontos = nDescTotalNotal
     End If
     
End With


Exit Function
dkjfdkfjk:
MsgBox Err.Description
Resume Next
End Function
Function VerificaDescontoDosItens() As Currency
On Error GoTo kfjdkfj
nValorDescontoRestante = 0
With data1.Recordset
If .RecordCount > 0 Then
   .MoveFirst
   nValorBrutoSemDesconto = 0
   While Not .EOF
             If Not IsNull(!CodProd) And Not IsNull(!Preco) And Not IsNull(!quantidade) Then
                If IsNull(!descv) Then
                   nValDescItem = 0
                Else
                   If Len(Trim(!descv)) = 0 Then
                      nValDescItem = 0
                   Else
                      nValDescItem = !descv
                   End If
                End If
                nValorBrutoSemDesconto = nValorBrutoSemDesconto + (!Preco * !quantidade)
                nValorDescontoTotal = nValorDescontoTotal + nValDescItem
             End If
            .MoveNext
   Wend
   ''!preco * ((Form1.lojaAtual.Recordset!descontomaximo - nPercDescItem) / 100)
    nDescontoRestante = Form1.lojaAtual.Recordset!descontomaximo - ((100 * nValorDescontoTotal) / nValorBrutoSemDesconto)
    VerificaDescontoDosItens = nValorBrutoSemDesconto * (nDescontoRestante / 100)
    
End If
End With


Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
End Function
Private Sub Perdescnota_LostFocus()
On Error GoTo FimDesconto
    If Len(totalbruto) > 0 And Len(Perdescnota) Then
        If gradedevolver.Visible = True And ItensADevolver.Recordset.RecordCount > 0 Then
            DescNota = Round(((CCur(totalbruto) - CCur(IIf(IsNumeric(totalbruto2) = False, 0, totalbruto2))) * CCur(Perdescnota)) / 100, 2)
        Else
            DescNota = Round((CCur(totalbruto) * CCur(Perdescnota)) / 100, 2)
        End If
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
       
       nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota/Carne/Cupom")

        If Len(nRet) > 0 Then
           datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Trim(nRet)) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
           datPrimaryRs.Refresh
           If datPrimaryRs.Recordset.RecordCount > 0 Then
                If MsgBox("Deseja reimprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão DA NOTA") = vbYes Then
                   ImprimeOrcamentoModoTexto (1)
                End If
                If UCase(tipodocumento) = "ORÇAMENTO" Then
                   If MsgBox("Deseja reimprimir Carne Nº " & nRet & " ?", vbYesNo, "Reimpressão DO CARNE") = vbYes Then
                      ImprimeCarne
                   End If
                End If
                If UCase(tipodocumento) = "VENDA" Then
                   If MsgBox("Deseja Reimprimir Cupom Fiscal Nº " & nRet & " ?", vbYesNo, "Reimpressão do Cupom Fiscal") = vbYes Then
                      If Form1.vECF = "Bematech MP20 FII" Then
                             nRet = CupomBematech()
                      ElseIf Form1.vECF = "Daruma" Then
                             nRet = CupomDaruma()
                      ElseIf Form1.vECF = "NCR" Then
                             nRet = CupomNCR()
                      ElseIf Form1.vECF = "Bematech MP20 FI" Then
                             nRet = CupomBematech_MP20FI()
                      Else
                             nRet = CupomCorisco()
                      End If
                   End If
                End If
                cmdAdd_Click
                Exit Sub
            Else
              MsgBox "Informação digitada não foi encontrada", vbInformation
            End If
                     
        Else
        naofaz = "S"
        codorc = ""
        ConsultaOrc.Show 1
        naofaz = "S"
              If Len(Trim(codorc)) > 0 Then
                nRet = Val(codorc)
                
                 datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(nRet) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
                 datPrimaryRs.Refresh
                 
                 If datPrimaryRs.Recordset.RecordCount > 0 Then
                    If MsgBox("Deseja Imprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão DA NOTA") = vbYes Then
                       ImprimeOrcamentoModoTexto (1)
                    End If
                    If UCase(tipodocumento) = "ORÇAMENTO" Then
                       If MsgBox("Deseja Carne Nº " & nRet & " ?", vbYesNo, "Reimpressão DO CARNE") = vbYes Then
                          ImprimeCarne
                       End If
                    End If
                    If UCase(tipodocumento) = "VENDA" Then
                       If MsgBox("Deseja Reimprimir Cupom Fiscal Nº " & nRet & " ?", vbYesNo, "Reimpressão do Cupom Fiscal") = vbYes Then
                          If Form1.vECF = "Bematech MP20 FII" Then
                                 nRet = CupomBematech()
                          ElseIf Form1.vECF = "Daruma" Then
                                 nRet = CupomDaruma()
                          ElseIf Form1.vECF = "NCR" Then
                                 nRet = CupomNCR()
                          ElseIf Form1.vECF = "Bematech MP20 FI" Then
                                 nRet = CupomBematech_MP20FI()
                          Else
                                 nRet = CupomCorisco()
                          End If
                       End If
                    End If
                    datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
                    datPrimaryRs.Refresh
                    cmdAdd_Click
                    Exit Sub
                 End If
              Else
                  Exit Sub
              End If
        End If
        cmdAdd_Click
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub RGCLIENTE_KeyPress(KeyAscii As Integer)
On Error GoTo skjdaskjd
        If KeyAscii = 13 Then
        
           data4.RecordSource = "SELECT * FROM CLIENTES WHERE RG='" & Trim(RGCLIENTE) & "' AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
           data4.Refresh
           
           With data4.Recordset
                If .RecordCount = 0 Then
                    MsgBox "RG não cadastrado !!!!!!", vbInformation
                    cpfcliente = ""
                Else
                    Txtfields(2) = !Codigo
                    dbcombo1 = !nome
                    Txtfields(2).SetFocus
                    SendKeys "{ENTER}"
                End If
           End With
        End If
Exit Sub
skjdaskjd:
MsgBox Err.Description
Resume Next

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
            
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!chaveunica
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

Function CodigoNota() As String
On Error GoTo sdksjdksjk
                 If Form1.lojaAtual.Recordset!campoimpressonota = "CODIGO SEQUENCIAL" Then
                    cCodMerc = data10.Recordset!Codigo
                 ElseIf Form1.lojaAtual.Recordset!campoimpressonota = "CODIGO BARRA INT." Then
                        If IsNull(tabeladegrades.Recordset!codbarraint) = False Then
                           cCodMerc = tabeladegrades.Recordset!codbarraint
                        Else
                           cCodMerc = "<*sn*>"
                        End If
                 ElseIf Form1.lojaAtual.Recordset!campoimpressonota = "CODIGO BARRA FORNECEDOR" Then
                        If IsNull(tabeladegrades.Recordset!CODBARRAFORN) = False Then
                           cCodMerc = tabeladegrades.Recordset!codbarraint
                        Else
                           cCodMerc = "<*sn*>"
                        End If
                Else
                     If IsNull(tabeladegrades.Recordset!Referencia) = False Then
                           cCodMerc = tabeladegrades.Recordset!Referencia
                        Else
                           cCodMerc = "<*sn*>"
                        End If
                
                End If
                CodigoNota = cCodMerc
Exit Function
sdksjdksjk:
MsgBox Err.Description
Resume Next

End Function


Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo ErroText1Press
If KeyAscii = 13 Then
    KeyAscii = 0
    If tabeladegrades.Recordset.AbsolutePosition = 0 Or tabeladegrades.Recordset.RecordCount = 0 Then
       Exit Sub
    End If
    DoEvents
    If TIPO = "Escolhido" Then
      With Orcamento.data1.Recordset
          If data10.Recordset.RecordCount > 0 Then
             If data10.Recordset!bloqueado = True Then
                MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                Exit Sub
              End If
          Else
            Exit Sub
          End If
          If tabeladegrades.Recordset!estoque <= 0 And vVendaSemEstoque = False Then
             MsgBox "A loja << NÃO POSSUI >> mais este produto no ESTOQUE.", vbInformation, "DinnamuS"
             Exit Sub
          End If
          Dim bFracionado As Boolean
          Dim nDescMaximoProduto As Currency
          If IsNull(tabeladegrades.Recordset!Venda) Then
             nPrecoVenda = 0
          Else
             nPrecoVenda = Round(tabeladegrades.Recordset!Venda, 2)
          End If
          If Not IsNull(data10.Recordset!francionado) Then bFracionado = data10.Recordset!francionado
          
          .Update
          !Codigo = Orcamento.Txtfields(0)
          !CodProd = tabeladegrades.Recordset!chaveunica
          !st = Trim(data10.Recordset![tributaçãoicms])
          nValorCusto = IIf(IsNull(data10.Recordset!ULTIMOPRECO), 0, data10.Recordset!ULTIMOPRECO)
          !CUSTO = nValorCusto
          !codmov = IIf(bFracionado, "Fracionado", "")
          !nomecor = tabeladegrades.Recordset!COR
          !codtam = tabeladegrades.Recordset!tamanho
          !descricao = data10.Recordset!nome
          !nome_impresso = IIf(IsNull(data10.Recordset!nomeimpresso), "", data10.Recordset!nomeimpresso)
          If IsNull(data10.Recordset!percentualdeicms) = False Or data10.Recordset!percentualdeicms > 0 Then
             cicmsp = data10.Recordset!percentualdeicms
          Else
             cicmsp = "17"
          End If
           
          If IsNull(Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto) Then
             nDescMaximoProduto = IIf(IsNull(Form1.lojaAtual.Recordset!descontomaximo), 0, Form1.lojaAtual.Recordset!descontomaximo)
          Else
             If Form1.lojaAtual.Recordset!UtilizarDescMaximoGrupoProduto Then
                nDescMaximoProduto = VerificaDescontoMaximoProduto(Form1.CodUsuario, tabeladegrades.Recordset!chaveunica, Form1.lojaAtual.ConnectionString)
             Else
                nDescMaximoProduto = IIf(IsNull(Form1.lojaAtual.Recordset!descontomaximo), 0, Form1.lojaAtual.Recordset!descontomaximo)
             End If
          End If
          
          !descrateio = nDescMaximoProduto
          
          !quantidade = 1
          nPerDecPerm = 0
          nDescPreco = 0
          If Not IsNull(data10.Recordset!PermitirDesconto) Then
          If data10.Recordset!PermitirDesconto Then
              nPerDecPerm = IIf(IsNull(data10.Recordset!descPermitido), 0, data10.Recordset!descPermitido)
              nDescPreco = nPrecoVenda * (nPerDecPerm / 100)
          End If
              !permitidodesconto = "S"
          Else
              !permitidodesconto = "N"
          
          End If
          !descp = nPerDecPerm
          !descv = nDescPreco
          !Preco = nPrecoVenda
          !nome_impresso = IIf(IsNull(data10.Recordset!nomeimpresso), "", data10.Recordset!nomeimpresso)
          !st = data10.Recordset![tributaçãoicms]
          !ICMS = cicmsp
          !Precooriginal = nPrecoVenda
          !Total = nPrecoVenda - nDescPreco
          !tabela = tabelaPrecoAtiva
          If Not IsNull(data10.Recordset!unidade) Then
              !unidade = data10.Recordset!unidade
          End If
          cCodMerc = CodigoNota()
          !ref = cCodMerc
          If Len(Orcamento.totalmov) = 0 Then
              Orcamento.totalmov = nPrecoVenda
          Else
              Orcamento.totalmov = Orcamento.totalmov + nPrecoVenda
              Orcamento.totalbruto = Orcamento.totalmov
          End If
          Orcamento.data1.Recordset.Update
          tabela.RecordSource = "Select * from itensorc where codigo=" & Val(Txtfields(0))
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
          DBGRID5.Visible = False
          Text1.Visible = False
          gradedeprodutos.Visible = False
          dbgrid1.SetFocus
          If UCase(tipodocumento) = "COTAÇÃO" Then
              If Form1.lojaAtual.Recordset!EstiloCotacao = True Then
                 SendKeys "{DOWN}"
              Else
                 KeyAscii = 0
                 For i = 0 To dbgrid1.Columns.Count - 1
                     If dbgrid1.Columns(i).DataField <> "quantidade" Then
                        If dbgrid1.Columns(i).Visible = True Then
                           SendKeys "{right}"
                        End If
                     Else
                        Exit For
                     End If
                 Next
                 'SendKeys "{right}" + "{right}" + "{right}" + "{right}"
              End If
          Else
              If modocheckout.Value = 0 Then
                 KeyAscii = 0
                 For i = 0 To dbgrid1.Columns.Count - 1
                     If dbgrid1.Columns(i).DataField <> "quantidade" Then
                        If dbgrid1.Columns(i).Visible = True Then
                           SendKeys "{right}"
                        End If
                     Else
                        Exit For
                     End If
                 Next
               Else
                 KeyAscii = 0
                 SendKeys "{DOWN}"
              End If
          End If
      End With
    Else
      With Orcamento.ItensADevolver.Recordset
          If data10.Recordset.RecordCount > 0 Then
             If data10.Recordset!bloqueado = 1 Then
                MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                Exit Sub
             End If
          End If
          If data10.Recordset!bloqueado = True Then
              MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
              Exit Sub
          End If
          If IsNull(tabeladegrades.Recordset!Venda) Then
             nPrecoVenda = 0
          Else
             nPrecoVenda = tabeladegrades.Recordset!Venda
          End If
          .Update
          !Codigo = Orcamento.Txtfields(0)
          !CodProd = tabeladegrades.Recordset!chaveunica
          !nomecor = tabeladegrades.Recordset!COR
          !codtam = tabeladegrades.Recordset!tamanho
          !descricao = data10.Recordset!nome '& "  " & tabeladegrades.Recordset!cor & "  " & tabeladegrades.Recordset!tamanho
          !ICMS = data10.Recordset!CodAliquota
          !quantidade = 1
          !Preco = nPrecoVenda
          !Precooriginal = nPrecoVenda
          !Total = nPrecoVenda
          If Not IsNull(data10.Recordset!unidade) Then
             !unidade = data10.Recordset!unidade
          End If
          cCodMerc = ""
          
          If IsNull(tabeladegrades.Recordset!codbarraint) = False Then
             cCodMerc = tabeladegrades.Recordset!codbarraint
          End If
          
          If IsNull(tabeladegrades.Recordset!Referencia) = False Then
             cCodMerc = tabeladegrades.Recordset!Referencia
          End If
          !ref = cCodMerc
          If Len(Orcamento.totalbruto) = 0 Then
             Orcamento.totalbruto2 = nPrecoVenda
          Else
             Orcamento.totalbruto2 = Orcamento.totalbruto2 + nPrecoVenda
             Orcamento.totalmov = CCur(totalbruto) - CCur(totalbruto2)
          End If
          Orcamento.ItensADevolver.Recordset.Update
          tabela2.RecordSource = "Select * from ITENSDEVOLVIDOS where codigo=" & Val(Txtfields(0))
          tabela2.Refresh
          totalmov2 = 0
          With tabela2.Recordset
              If tabela2.Recordset.AbsolutePosition + 1 > 0 Then
                 .MoveFirst
                 While Not .EOF
                      totalmov2 = totalmov2 + IIf(IsNull(!Total) = True, 0, !Total)
                      .MoveNext
                 Wend
                 totalbruto2 = totalmov2
                 totalmov = CCur(IIf(Len(Trim(totalbruto)) = 0, "0", totalbruto)) - totalmov2
                 gradedevolver.SetFocus
                 SendKeys "{right}" + "{right}" + "{right}" + "{right}"
              End If
          End With
          DBGRID5.Visible = False
          Text1.Visible = False
          gradedeprodutos.Visible = False
      End With
    End If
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
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Timer2_Timer()
On Error GoTo Erro
    If Len(Trim(Form1.mensagem_usuario)) > 0 Then
        If famMensagem.Visible = False Then
            famMensagem.Visible = True
            famMensagem.Width = 4215
            famMensagem.Height = 2535
            famMensagem.Top = 4780
            famMensagem.Left = 7560
        End If
        lbMensagem.Caption = Form1.mensagem_usuario
    Else
        If famMensagem.Visible = True Then
            famMensagem.Visible = False
            famMensagem.Width = 135
            famMensagem.Height = 615
            famMensagem.Top = 4780
            famMensagem.Left = 11640
        End If
        lbMensagem.Caption = ""
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub totalmov_GotFocus()
On Error GoTo Erro
        dbgrid1.SetFocus
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub totalmov_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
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
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   Command1_Click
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo Erro

        If Index = 0 Then
           data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & " order by IDUNICO"
           data1.Refresh
           
           ItensADevolver.RecordSource = "select * from ITENSDEVOLVIDOS where codigo=" & Val(Txtfields(0)) & " order by IDUNICO"
           ItensADevolver.Refresh
           If ItensADevolver.Recordset.RecordCount > 0 Then
                dbgrid1.Top = 3180
                dbgrid1.Height = 1350
                rotuloescolhidos.Top = 2940
                gradedevolver.Visible = True
                rotulodevolver.Visible = True
                totalbruto2.Visible = True
                ROTULOTOTAL.Visible = True
                If gradedevolver.Visible = True Then
                    gradedevolver.SetFocus
                End If
           End If
           data7.RecordSource = "select * from parcorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
           data7.Refresh
           data5.RecordSource = "select * from pagtoorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
           data5.Refresh
        ElseIf Index = 5 Then
            If IsNull(Txtfields(5).Text) = True Then
                Txtfields(5).Text = ""
            End If
        End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
On Error GoTo SDKSDKJ
    If Index = 3 Then
        data3.Refresh
    End If
    data4.Refresh
Exit Sub
SDKSDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eorkrk
        If KeyAscii = 13 Then
           If Index = 3 Then
              If Len(Trim(Txtfields(3))) = 0 Then
                 Exit Sub
              End If
             If tipodocumento = "Cotação" And Form1.lojaAtual.Recordset!exibirclientescotacao = 0 Then
                If data1.Recordset.RecordCount > 0 Then
                   data1.Recordset.MoveFirst
                End If
                SendKeys "{down}" + "{up}"
                dbgrid1.SetFocus
                Exit Sub
             End If
             Txtfields(2).SetFocus
             Txtfields(2).SelStart = 0
             Txtfields(2).SelLength = Len(Txtfields(2))
               
           ElseIf Index = 2 Then
                If Trim(Txtfields(2)) = "0" Then
                   DescD = 0
                   DescC = 0
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
                Else
                  If gradedevolver.Visible = True Then
                    gradedevolver.SetFocus
                  Else
                     dbgrid1.SetFocus
                  End If
                End If
           End If
           
        End If
Exit Sub
eorkrk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                  If tipodocumento <> "Cotação" Or Form1.lojaAtual.Recordset!descontomaximo > 0 Then
                      Perdescnota.SetFocus
                      Perdescnota.SelLength = Len(Perdescnota)
                  Else
                      MsgBox "O campo Desconto foi bloqueado pelo Supervisor", vbInformation, "Desconto"
                  End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Cotação" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   If fraFormaPG.Visible = False Then
                      fraFormaPG.Visible = True
                      Command8_Click
                   Else
                      Command8_Click
                   End If
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Cotação" Then
                      Command1_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Cotação" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Cotação" Or Form1.lojaAtual.Recordset!possibilitaalteracaocotacao Then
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
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo errotxtfls
            If Index = 1 Then
            If Len(Txtfields(1)) > 0 Then
               Data2.Recordset.FindFirst ("sigla='" & Txtfields(1) & "'")
               If Data2.Recordset.NoMatch Then
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
                  Txtfields(1).SetFocus
               Else
                  dbcombo2 = Data2.Recordset!nome
               End If
            End If
            End If
            If Index = 3 Then
            If Len(Txtfields(3)) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("codigo='" & Txtfields(3) & "'")
               If data3.Recordset.EOF Then
                  Form1.mensagem_usuario = "Vendedor(a) não encontrado(a). Para prosseguir, é necessário informar um vendedor."
                  Txtfields(3) = ""
                  Txtfields(3).SetFocus
               Else
                  Form1.mensagem_usuario = ""
                  dbcombo3 = data3.Recordset!nome
               End If
            End If
            End If
            If Index = 2 Then
              If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                 If Len(Txtfields(2)) > 0 And Txtfields(2) <> 0 Then
                 data4.RecordSource = "select * from clientes where codigo=" & Val(Txtfields(2)) & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
                 data4.Refresh
                 
                  dbgrid4.Visible = False
               If data4.Recordset.RecordCount = 0 Then
                  MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                  Txtfields(2).SetFocus
                  Txtfields(2) = 0
               Else
                 
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                     
                     Txtfields(2) = 0
                     dbcombo1 = "** Consumidor **"
                      
                     datPrimaryRs.Recordset.Update
                     Txtfields(2).SetFocus
                     Exit Sub
                  Else
                 
                     If Not IsNull(data4.Recordset!NASC) Then
                        If IsDate(data4.Recordset!NASC) Then
                            If Day(Date) = Day(data4.Recordset!NASC) And Month(Date) = Month(data4.Recordset!NASC) Then
                               frmAniversario.vNome = data4.Recordset!nome
                               frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                               naofaz = "S"
                               frmAniversario.Show 1
                               naofaz = "S"
                            End If
                        End If
                     End If
                     dbcombo1 = IIf(IsNull(data4.Recordset!nome), "", data4.Recordset!nome)
                     datPrimaryRs.Recordset.Update
                  End If
                   VerDuplicatas (data4.Recordset!Codigo)
                   VerOcorrenciasCliente (data4.Recordset!IDUNICO)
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
    DoEvents
    If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
        
        cRet = InputBox("Informe o tipo de Relatório " & vbCrLf & "(1) - Bobina " & vbclr & "(2) - Papel A4", "Impressão do Orçamento")
        If Trim(cRet) = "1" Then
            frmImpressao.optImpressora(0).Value = True
            frmImpressao.Imprimindo
        ElseIf Trim(cRet) = "2" Then
            naofaz = "S"
            BloqueiaCampos (False)
            frmImpressao.nNumeroOrcamento = datPrimaryRs.Recordset!Codigo
            frmImpressao.vDocImpresso = tipodocumento
            frmImpressao.Show 1
            BloqueiaCampos (True)
            naofaz = ""
        End If
    End If
Exit Function
eorjkrj:
MsgBox Err.Description & " - " & Err.Number
Resume Next
End Function
Function imprimeBuleto(vencimento As Date, valor As Currency, cliente As String)
On Error GoTo Erro
            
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
                   !DATADOC = Date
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
Erro:
MsgBox Err.Description
Resume Next
End Function

Function CupomCorisco() As Integer
On Error GoTo Erro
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
                   If Int(!quantidade) = !quantidade Then
                      TipoQuantidade = "I" 'fracionária
                      txtqtde = Int(!quantidade)
                   Else
                      TipoQuantidade = "F" 'fracionária
                      txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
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
    txtFormaPagto = Left(data5.Recordset!forma, 10)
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
    txtMensagem = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3
             
    cStatus = CTV3.MensagemPromocional(txtMensagem, "", "", "", "", "", "", "", cMens)
    ' Fecha cupom
    cMens = ""
    cStatus = CTV3.FecharCupom(cMens)
     
    End With
Exit Function
Erro:
MsgBox Err.Description & "- CupomCorisco"
Resume Next
End Function

Function CupomBematech() As Boolean
On Error GoTo DFKDFJKDFJ
    
    Dim Result%
    Dim msg$
    
    RetornoBematech = Bematech_FI_FechaPortaSerial()
    If VerificaRetornoImpressora("", "", "Fechamento de Porta", True) < 1 Then
        CupomBematech = False
        Exit Function
    End If

    RetornoBematech = Bematech_FI_AbrePortaSerial()
    If VerificaRetornoImpressora("", "", "Abertura de Porta", True) = -5 Then
        CupomBematech = False
        Exit Function
    End If
        
    If Not VerSeAImpressoraBematechEstaLigada Then
       CupomBematech = False
       Exit Function
    End If
    
    If bSituacaoTransacaoTef <> 2 Then 'não e uma mudanca de formna de pagamento
       If VerificaCupomBematechAberto Then ' existe um cupom fiscal aberto
          RetornoBematech = CancelamentoCupomBematechNoMeio
          If RetornoBematech < 1 Then
              CupomBematech = False
              Exit Function
          End If
       End If
    End If
   
    nValorVendaTEF = 0
    cNumeroCupomFiscal = datPrimaryRs.Recordset!Codigo
    
    Dim resp As String
    Dim da%
    Dim D As Integer
    Dim vRetorno As Integer
    Dim cPorta As String
    Dim nRetControleCupomFiscal As Boolean
    cPorta = Form1.cPorta
    nRetAberturaCupomFiscal = 0
    
    
    If VerSeAImpressoraBematechEstaLigada Then
       If bSituacaoTransacaoTef <> 2 Then
          While nRetAberturaCupomFiscal <> 1
                RetornoBematech = Bematech_FI_AbreCupom(" ")
                vRetorno = VerificaRetornoImpressora("", "", "Abertura de Cupom", False)
                If vRetorno < 1 Then
                    If MsgBox("Não foi possivel ABRIR o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                        RetornoBematech = CancelamentoCupomBematechNoMeio
                        If RetornoBematech < 1 Then
                            nRetAberturaCupomFiscal = 1
                            CupomBematech = False
                            Exit Function
                        End If
                    End If
                Else
                   nRetAberturaCupomFiscal = 1
                End If
          Wend
       End If
    Else
       CupomBematech = False
       Exit Function
    End If
    
    resp = String(20, 0)
    
    With data1.Recordset
        .MoveFirst
         CasasDecimais = 2
        While Not .EOF
            
            If Int(!quantidade) = !quantidade Then
                TipoQuantidade = "I" 'inteiro
                txtqtde = Int(!quantidade)
            Else
                TipoQuantidade = "F" 'fracionária
                txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
            End If
            
            TipoDesconto = "$" 'percentual
            
            txtDesconto = "0"
            
            txtCodigo = !ref
            
            txtDescricao = Left(!descricao, 20)
            
            aliquotas.RecordSource = "select * from aliquotas where icms=" & !ICMS & " AND CodCaixa=" & Form1.CODCAIXA & " AND Loja=" & Form1.vCodigoLoja
            aliquotas.Refresh
            
            nSituacao = IIf(IsNull(!st), 1, !st)
           
            ' SITUAÇOES TRIBUTARIAS
            'II - ISENTAS ICMS
            'IS - SUBSTITUICAO
            'NN - NAO INCIDENCIA

            If nSituacao <> 1 Then
                If nSituacao = 2 Then
                   txtAliquota = "II"
                ElseIf nSituacao = 3 Then
                        txtAliquota = "NN"
                Else
                           txtAliquota = "IS"
                End If
                
            Else
                If aliquotas.Recordset.RecordCount > 0 Then
                    txtAliquota = tiraVirgula(IIf(Len(CStr(aliquotas.Recordset!ICMS)) = 1, "0" & Trim(CStr(aliquotas.Recordset!ICMS)), Trim(aliquotas.Recordset!ICMS))) & "00"
                Else
                    txtAliquota = "1700"
                End If
            End If
            
            txtDesconto = tiraVirgula(CStr(Format(IIf(IsNull(!descv), 0, !descv), "###,###.00")))
            txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
            
            nRetControleCupomFiscal = False
            
            If VerSeAImpressoraBematechEstaLigada Then
               If bSituacaoTransacaoTef <> 2 Then
                  While nRetControleCupomFiscal = False
            
                       RetornoBematech = Bematech_FI_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
                       vRetorno = VerificaRetornoImpressora("", "", "Item do Cupom", False)
                       If vRetorno < 1 Then
                           If MsgBox("Não foi possivel incluir o item do CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                               nRetControleCupomFiscal = True
                               CupomBematech = False
                               RetornoBematech = CancelamentoCupomBematechNoMeio
                               Exit Function
                           End If
                       Else
                           nRetControleCupomFiscal = True
                       End If
                  Wend
               End If
            Else
               CupomBematech = False
               Exit Function
            End If
            .MoveNext
        Wend
   
        'Inicial fechamento
        
        AcrescimoDesconto = "D" 'Desconto
        
        'Verifica se o desconto é por valor ou por percentual
        TipoAcrescimoDesconto = "$" 'valor
        If Len(Trim(DescNota)) = 0 Then
           txtvalor = 0
        Else
           txtvalor = tiraVirgula(Format(DescNota, "###.00"))
        End If
        
        nRetControleCupomFiscal = False
        
        If VerSeAImpressoraBematechEstaLigada Then
           If bSituacaoTransacaoTef <> 2 Then
              While nRetControleCupomFiscal = False
                    RetornoBematech = Bematech_FI_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtvalor)
                    vRetorno = VerificaRetornoImpressora("", "", "Finalizando Cupom Fiscal", False)
                    If vRetorno < 1 Then
                       If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                           nRetControleCupomFiscal = True
                           CupomBematech = False
                           RetornoBematech = CancelamentoCupomBematechNoMeio
                           Exit Function
                       End If
                    Else
                       nRetControleCupomFiscal = True
                    End If
              Wend
           End If
        Else
           CupomBematech = False
           Exit Function
        End If
        
        
        ' Forma de Pagamento
        cSalvaCriterioDAta5 = data5.RecordSource
        data5.RecordSource = "select * from pagtoorc where codigo =" & Txtfields(0) & " order by TEF"
        data5.Refresh
        
        If ReimprimirFormasdePagamento = 1 Then
           With data5.Recordset
                 .MoveFirst
                 While Not .EOF
                           !TEF = ""
                           .Update
                 Wend
           End With
           ReimprimirFormasdePagamento = 0
        End If
        
        data5.Recordset.MoveFirst
        txtFormaPagto = Left(data5.Recordset!forma, 10)
        
        Dim cLetra As String
        Dim vTEF As String
        
        cNomeFormaDePagamentoTEF = ""
        Form1.mensagem_usuario = ""
        While Not data5.Recordset.EOF
             
             vTEF = ""
             If Form1.ControleTEF = "S" Then
                vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
             Else
                vTEF = ""
             End If
             
             If vTEF = "S" Then 'Venda TEF
                nValorVendaTEF = data5.Recordset!valor
                cNomeFormaDePagamentoTEF = data5.Recordset!GRUPOFORMA
                If nValorVendaTEF > 0 Then
                   Orcamento.Enabled = False
                   naofaz = "S"
                   EntrandoEmVendaTEF = 1
                   nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , cNomeFormaDePagamentoTEF)
                   EntrandoEmVendaTEF = 0
                   Orcamento.Enabled = True
                   If nRetornoVendaTef = 0 Then
                      CupomBematech = False
                      Exit Function
                   End If
                   A = 1
                End If
                If data5.Recordset.AbsolutePosition > 0 Then
                   data5.Recordset.MoveNext
                End If
             Else
                DoEvents
                
                If Int(data5.Recordset!valor) = data5.Recordset!valor Then
                    txtforma = Int(data5.Recordset!valor) & "00"
                Else
                    txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
                End If
                
                nRetControleCupomFiscal = False
                
                If VerSeAImpressoraBematechEstaLigada Then
                   If IsNull(data5.Recordset!IMPRESSO_ECF) Then
                      While nRetControleCupomFiscal = False
                            RetornoBematech = Bematech_FI_EfetuaFormaPagamento(data5.Recordset!GRUPOFORMA, txtforma)
                            vRetorno = VerificaRetornoImpressora("", "", "Imprimindo Formas de Pagamentos", False)
                            If vRetorno < 1 Then
                               If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                                   nRetControleCupomFiscal = True
                                   CupomBematech = False
                                   RetornoBematech = CancelamentoCupomBematechNoMeio
                                   Exit Function
                               End If
                            Else
                               nRetControleCupomFiscal = True
                            End If
                            data5.Recordset!IMPRESSO_ECF = "S"
                            data5.Recordset.Update
                      Wend
                   End If
                Else
                   CupomBematech = False
                   Exit Function
                End If
                
                If data5.Recordset.AbsolutePosition > 0 Then
                   data5.Recordset.MoveNext
                End If
            End If
        Wend
        
        data5.RecordSource = cSalvaCriterioDAta5
        data5.Refresh
        
        
        cCriterio = data4.RecordSource
        data4.RecordSource = " select tipo,cpf from clientes where codigo=" & Txtfields(2) & " and loja=" & Form1.lojaAtual.Recordset!Codigo
        data4.Refresh
             
    
        txtMensagem = "Cliente : " & dbcombo1 & vbCrLf
        If data4.Recordset.RecordCount > 0 Then
           If Not IsNull(data4.Recordset!CPF) Then
              cCPFCNPJ = Replace(Replace(Replace(data4.Recordset!CPF, ".", ""), "-", ""), "/", "")
              If Len(Trim(cCPFCNPJ)) <= 11 Then
                 txtMensagem = txtMensagem & "CPF: " & Format(cCPFCNPJ, "@@@.@@@.@@@-@@") & vbCrLf
              Else
                 txtMensagem = txtMensagem & "CNPJ: " & Format(cCPFCNPJ, "@@.@@@.@@@/@@@@-@@") & vbCrLf
              End If
                             
           End If
        End If
    
        data4.RecordSource = cCriterio
        data4.Refresh
        
        txtMensagem = txtMensagem & "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3 & vbCrLf
        ' Fecha cupom
        Dim texto As String
    
        resp = String(MAXRESP, 0)
        texto = Space$(252)
        ' Mid(texto, 1) = txtMensagem
        
        txtMensagem = txtMensagem & "Nota de Venda Nº " & Txtfields(0) & vbCrLf
        txtMensagem = txtMensagem & ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<" & vbCrLf
    
        txtMensagem = txtMensagem & IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "Dinnamus - Dinnamizando sua Empresa", Trim(Form1.lojaAtual.Recordset!mensagem)) & vbCrLf
        resp = String(MAXRESP, 0)
        cMensagem = txtMensagem
        
        nRetControleCupomFiscal = False
              
        If VerSeAImpressoraBematechEstaLigada Then
           If bSituacaoTransacaoTef <> 1 Then
              While nRetControleCupomFiscal = False
                    RetornoBematech = Bematech_FI_TerminaFechamentoCupom(cMensagem)
                    vRetorno = VerificaRetornoImpressora("", "", "Fechamento do Cupom Fiscal", False)
                    If vRetorno < 1 Then
                           If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                           nRetControleCupomFiscal = True
                           CupomBematech = False
                           RetornoBematech = CancelamentoCupomBematechNoMeio
                           Exit Function
                       End If
                    Else
                       nRetControleCupomFiscal = True
                    End If
              Wend
           End If
        Else
           CupomBematech = False
           Exit Function
        End If
        
        If bSituacaoTransacaoTef <> 2 And bSituacaoTransacaoTef <> 1 Then
           DoEvents
           RetornoBematech = Bematech_FI_FechaPortaSerial()
        End If

End With

CupomBematech = True
    
Exit Function
DFKDFJKDFJ:
MsgBox Err.Description & "- CupomBematech"
Resume Next
End Function

Function CupomDaruma() As Boolean
On Error GoTo DFKDFJKDFJ
    
    Dim Result%
    Dim msg$
    
    
    StatusRel = Space(2)
    nRetFechamentoDaPortaInicial = Daruma_FI_FechaPortaSerial
    nRetAberturaDaPortaInicial = Daruma_FI_AbrePortaSerial
    If Not VerSeAImpressoraEstaLigada Then
       CupomDaruma = False
       Exit Function
    End If
    If bSituacaoTransacaoTef <> 2 Then 'não e uma mudanca de formna de pagamento
       nRet = Daruma_FI_StatusCupomFiscal(StatusRel)
       nRetornoVerificacao = Val(Left(StatusRel, 1))
       If nRetornoVerificacao = 1 Then ' existe um cupom fiscal aberto
          nRetCancelamento = Daruma_CancelamentoCupomNoMeio
       End If
    End If
    StatusRel = Space(2)
    nRet2 = Daruma_FI_StatusComprovanteNaoFiscalVinculado(StatusRel)
    nRetornoVerificacao = Val(Left(StatusRel, 1))
    If nRetornoVerificacao = 1 Then ' existe um CNFV Aberto
       nRetCancelamentoCNFV = Daruma_TEF_FechaRelatorio()
    End If
    
    StatusRel = Space(2)
    nRet3 = Daruma_FI_StatusRelatorioGerencial(StatusRel)
    nRetornoVerificacao = Val(Left(StatusRel, 1))
    If nRetornoVerificacao = 1 Then ' existe um relatorio gerencial Aberto
       nRetCancelamentoCNFV = Daruma_TEF_FechaRelatorio()
    End If
    
    nValorVendaTEF = 0
    cNumeroCupomFiscal = datPrimaryRs.Recordset!Codigo
    
    Dim resp As String
    Dim da%
    Dim D As Integer
    Dim cPorta As String
    cPorta = Form1.cPorta
    
     If VerSeAImpressoraEstaLigada Then
        If bSituacaoTransacaoTef <> 2 Then
           nRetAberturaDaPorta = Daruma_FI_AbrePortaSerial
           nRetAberturaCupomFiscal = 0
           While nRetAberturaCupomFiscal <> 1
                 nRetAberturaCupomFiscal = Daruma_FI_AbreCupom("")
                 If nRetAberturaCupomFiscal <> 1 Then
                    If MsgBox("Não foi possivel ABRIR o CUPOM FISCAL. Favor ligar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                       nRetAberturaCupomFiscal = 1
                        CupomDaruma = False
                        nRetCancelamento = Daruma_CancelamentoCupomNoMeio
                        Exit Function
                    End If
                 End If
           Wend
        End If
        'nRet = Daruma_FI_NumeroCupom(DatPrimaryRS.Recordset!Codigo)
     Else
        CupomDaruma = False
        Exit Function
     End If
    
    resp = String(20, 0)
    
    'Função que analisa o retorno da impressora
    With data1.Recordset
        .MoveFirst
        CasasDecimais = 2
        While Not .EOF
            TipoQuantidade = "I" 'fracionária
            'Verifica se o valor unitário é com 2 ou 3 casas decimais
            'Verifica se o desconto é por valor ou por percentual
            TipoDesconto = "$" 'valor
            txtDesconto = IIf(IsNull(!descv), 0, !descv)
            txtCodigo = IIf(IsNull(!ref), "01", !ref)
            If Len(Trim(txtCodigo)) = 0 Then
                txtCodigo = "01"
            End If
            txtDescricao = Left(!descricao, 20)
            txtValorAliquota = CStr(IIf(IsNull(!ICMS), 17, !ICMS))
            aliquotas.RecordSource = "select * from aliquotas where codigo='" & txtValorAliquota & "'"
            aliquotas.Refresh
            txtValorAliquota = Replace(CStr(!ICMS), ".", ",")
            If aliquotas.Recordset.RecordCount > 0 Then
                txtAliquota = Replace(Replace(CStr(Format(aliquotas.Recordset!ICMS, "0.00")), ".", ""), ",", "")
            Else
                txtAliquota = "Ta"
            End If
            txtvalorunitario = CStr(Format(!Preco, "###,###.00"))
            TipoQuantidade = "F" 'fracionária
            txtqtde = Int(!quantidade)
            da = Asc("0")
            If VerSeAImpressoraEstaLigada Then
                nPreco = Format(txtvalorunitario, "0.00")
                nQt = FormatarNumero(txtqtde)
                nPreco = FormatarNumero(nPreco)
                If bSituacaoTransacaoTef <> 2 Then
                    nRetVendeItemCupom = True
                    While nRetVendeItemCupom
                        nRetVendeItemCupom = Daruma_FI_VendeItem(txtCodigo, txtDescricao, txtAliquota, "F", nQt, 2, nPreco, "$", FormatarNumero(txtDesconto)) <> 1
                        If nRetVendeItemCupom Then
                            If MsgBox("A Impressora não responde. Deseja tentar novamente ?", vbYesNo + vbExclamation) = vbNo Then
                                CupomDaruma = False
                                nRetCancelamento = Daruma_CancelamentoCupomNoMeio
                                Exit Function
                            End If
                        End If
                    Wend
                End If
            Else
                CupomDaruma = False
                Exit Function
            End If
            .MoveNext
        Wend
   ' Inicial fechamento

    If Len(Trim(DescNota)) = 0 Then
       txtvalor = "0.00"
    Else
       txtvalor = FormatarNumero(DescNota)
    End If
    resp = String(MAXRESP, 0)
    If Not VerSeAImpressoraEstaLigada() Then
       MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
       CupomDaruma = 0
       Exit Function
    Else
       nRet = 0
       If bSituacaoTransacaoTef <> 2 Then
       
          nRetInciaFechamentoCupom = 0
          While nRetInciaFechamentoCupom <> 1
                nRetInciaFechamentoCupom = Daruma_FI_IniciaFechamentoCupom("D", "$", txtvalor)
                If nRetInciaFechamentoCupom <> 1 Then
                   If MsgBox("Não possivel INICIAR O FECHAMENTO DO CUPOM. DESEJA TENTAR NOVAMENTE", vbYesNo + vbExclamation) = vbNo Then
                      CupomDaruma = False
                      nRetCancelamento = Daruma_CancelamentoCupomNoMeio
                      Exit Function
                   End If
                End If
          Wend
              
          
       End If
       
    End If
           
    ' Forma de Pagamento
    cSalvaCriterioDAta5 = data5.RecordSource
    data5.RecordSource = "select * from pagtoorc where codigo =" & Txtfields(0) & " order by TEF"
    data5.Refresh
    If ReimprimirFormasdePagamento = 1 Then
       With data5.Recordset
             .MoveFirst
             While Not .EOF
                       !TEF = ""
                       .Update
             Wend
       End With
       ReimprimirFormasdePagamento = 0
    End If
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    Dim cLetra As String
    cNomeFormaDePagamentoTEF = ""
    Dim vTEF As String
    'mensagens para o fechamento do cupom fiscal
    Dim txtMensagem As String
    txtMensagem = "Vendedor: " & Trim(Txtfields(3)) & " - " & dbcombo3 & vbCrLf
    txtMensagem = txtMensagem & "Caixa: " & Form1.CodOperadorCaixa & " - " & Form1.vNomeUsuarioCaixa & vbCrLf
    txtMensagem = txtMensagem & "Nota de Venda Nº " & Txtfields(0) & vbCrLf
    txtMensagem = txtMensagem & IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", Trim(Form1.lojaAtual.Recordset!mensagem))
    txtMensagem = txtMensagem & "CLIENTE :" & dbcombo1 & vbCrLf
    
    If Not IsNull(datPrimaryRs.Recordset!obs) Then
       txtMensagem = txtMensagem & vbCrLf & "OBS: " & Trim(datPrimaryRs.Recordset!obs) & vbCrLf
    End If
    txtMensagem = txtMensagem & "------------------------------------------------"
    cMensagem = txtMensagem 'IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "Dinnamus - Dinnamizando sua Empresa", Trim(Form1.lojaAtual.Recordset!mensagem))

    
    
    While Not data5.Recordset.EOF
         vTEF = ""
         If Form1.ControleTEF = "S" Then
            vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
         Else
            vTEF = ""
         End If
         txtforma = data5.Recordset!valor
         cLetra = IIf(IsNull(data5.Recordset!letra), "", data5.Recordset!letra)
         
         'adoConsultas.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE (loja =" & Form1.vCodigoLoja & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "'"
         'adoConsultas.Refresh
         'If adoConsultas.Recordset.RecordCount > 0 Then
         '    txtNomeForma = adoConsultas.Recordset!descricao
         'Else
         txtNomeForma = data5.Recordset!GRUPOFORMA
         'End If
         
         If vTEF = "S" Then 'Venda TEF
            nValorVendaTEF = data5.Recordset!valor
            If nValorVendaTEF > 0 Then
               Orcamento.Enabled = False
               naofaz = "S"
               EntrandoEmVendaTEF = 1
               nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , txtNomeForma, txtMensagem)
               EntrandoEmVendaTEF = 0
               'MsgBox "Retorno da Funcao IniciaVendaTEF " & nRetornoVendaTef
               Orcamento.Enabled = True
               If nRetornoVendaTef = 0 Then
                  CupomDaruma = False
                  Exit Function
               End If
               A = 1
            End If
         Else
            DoEvents
            resp = String(MAXRESP, 0)
            If Not VerSeAImpressoraEstaLigada() Then
               MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
               CupomDaruma = 0
               Exit Function
            Else
               If IsNull(data5.Recordset!IMPRESSO_ECF) Then
                  DoEvents
                  nRetEfetuarFormaDePagamento = 0
                  While nRetEfetuarFormaDePagamento <> 1
                        nRetEfetuarFormaDePagamento = Daruma_FI_EfetuaFormaPagamento(txtNomeForma, FormatarNumero(txtforma))
                        If nRetEfetuarFormaDePagamento <> 1 Then
                           If MsgBox("Não possivel EFETUAR A FORMA DE PAGAMENTO. DESEJA TENTAR NOVAMENTE", vbYesNo + vbExclamation) = vbNo Then
                              CupomDaruma = False
                              nRetCancelamento = Daruma_CancelamentoCupomNoMeio
                              Exit Function
                           End If
                        End If
                  Wend
                  data5.Recordset!IMPRESSO_ECF = "S"
                  data5.Recordset.Update
               End If
            End If
         End If
         If data5.Recordset.AbsolutePosition > 0 Then
            data5.Recordset.MoveNext
         End If
    Wend
    data5.RecordSource = cSalvaCriterioDAta5
    data5.Refresh
    
    ' Fecha cupom
    
    cMensagem = txtMensagem 'IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "Dinnamus - Dinnamizando sua Empresa", Trim(Form1.lojaAtual.Recordset!mensagem))
    resp = String(MAXRESP, 0)
   
   If Not VerSeAImpressoraEstaLigada() Then
      MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
      CupomDaruma = 0
      Exit Function
   Else
      If bSituacaoTransacaoTef <> 1 Then
         nRetFechamentoCupom = 0
         While nRetFechamentoCupom <> 1
               nRetFechamentoCupom = Daruma_FI_TerminaFechamentoCupom(cMensagem)
               If nRetFechamentoCupom <> 1 Then
                  If MsgBox("Não possivel EFETUAR O FECHAMENTO DO CUPOM. DESEJA TENTAR NOVAMENTE", vbYesNo + vbExclamation) = vbNo Then
                     CupomDaruma = False
                     nRetCancelamento = Daruma_CancelamentoCupomNoMeio
                     Exit Function
                  End If
               End If
         Wend
         
      End If
      
   End If
   If bSituacaoTransacaoTef <> 2 And bSituacaoTransacaoTef <> 1 Then
      DoEvents
      Daruma_FI_FechaPortaSerial
   End If
   CupomDaruma = True
End With
    
    
Exit Function
DFKDFJKDFJ:
MsgBox Err.Description & " - CupomDarum"
Resume Next
End Function

Function CupomNCR() As Boolean
On Error GoTo DFKDFJKDFJ
    
   Dim txtCodigo, txtDescricao, txtAliquota As String
   Dim nQuantVendida, nDescontoItem, nPrecoVendido As Currency
    
    nRetVerificaImpressora = NCR_VerificarImpressora(True)
    If Not nRetVerificaImpressora Then
       CupomNCR = False
       Exit Function
    End If
    
    If bSituacaoTransacaoTef = 2 Then
        GoTo IniciaFormaDePagamento
    End If
    
    nRetAbrirVenda = False
    While Not nRetAbrirVenda
          nRetAbrirVenda = NCR_AbreVenda(dbcombo1)
          If Not nRetAbrirVenda Then
             If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                CupomNCR = False
                Exit Function
             End If
          End If
    Wend
    
    With data1.Recordset
    .MoveFirst
     CasasDecimais = 2
    While Not .EOF
         
         TipoQuantidade = "I" 'fracionária
         'Verifica se o valor unitário é com 2 ou 3 casas decimais
         'Verifica se o desconto é por valor ou por percentual
         TipoDesconto = "%" 'percentual
  
         txtCodigo = IIf(IsNull(!ref), "01", !ref)
         If Len(Trim(txtCodigo)) = 0 Then
            txtCodigo = "01"
         End If
         txtDescricao = Left(!descricao, 20)
         aliquotas.RecordSource = "select * from aliquotas where ICMS=" & !ICMS
         aliquotas.Refresh
         
         If aliquotas.Recordset.RecordCount > 0 Then
            txtAliquota = aliquotas.Recordset!Codigo
         Else
            txtAliquota = "T2"
         End If
         txtvalorunitario = !Preco - (IIf(Not IsNull(!descv), !descv, 0))
         If Int(!quantidade) = !quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
            txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
         End If
         
         
         nQuantVendida = !quantidade
         nPrecoVendido = !Preco
         
         
         nRetVerificaImpressora = NCR_VerificarImpressora(False)
         If Not nRetVerificaImpressora Then
            nRet = NCR_EncerraOperacaoFiscal()
            CupomNCR = False
            Exit Function
         End If
         
         nRetVenderItem = False
         While Not nRetVenderItem
          nRetVenderItem = NCR_VendeItem(txtCodigo, txtDescricao, nQuantVendida, nPrecoVendido, txtAliquota)
          If Not nRetVenderItem Then
             If MsgBox("Impressora fiscal não responde. Deseja tentar novamente ?" & vbCrLf & " NCR_VendeItem", vbYesNo + vbExclamation) = vbNo Then
                CupomNCR = False
                Exit Function
             End If
          End If
         Wend
         
         If Not IsNull(!descv) Then
             If !descv > 0 Then
                nDescontoItem = !descv
                nRetVerificaImpressora = NCR_VerificarImpressora(False)
                If Not nRetVerificaImpressora Then
                   nRet = NCR_EncerraOperacaoFiscal()
                   CupomNCR = False
                   Exit Function
                End If
                nRetDescItem = False
                While Not nRetDescItem
                      nRetDescItem = NCR_DescontoUltimoItem(nDescontoItem)
                      If Not nRetDescItem Then
                         If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                            CupomNCR = False
                            Exit Function
                         End If
                      End If
                Wend
            End If
         End If
         .MoveNext
   Wend
   ' Inicial fechamento
    If Len(Trim(DescNota)) = 0 Then
       txtvalor = 0
    Else
       txtvalor = CCur(DescNota)
    End If
 
    If txtvalor > 0 Then
       nRetVerificaImpressora = NCR_VerificarImpressora(False)
       If Not nRetVerificaImpressora Then
          nRet = NCR_EncerraOperacaoFiscal()
          CupomNCR = False
          Exit Function
       End If
       nRetDescSubTotal = False
       While Not nRetDescSubTotal
             nRetDescSubTotal = NCR_DescontoSubTotal(txtvalor)
             If Not nRetDescSubTotal Then
                If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                   CupomNCR = False
                   Exit Function
                End If
             End If
        Wend
    End If
    
    nRetVerificaImpressora = NCR_VerificarImpressora(False)
    If Not nRetVerificaImpressora Then
       nRet = NCR_EncerraOperacaoFiscal()
       CupomNCR = False
       Exit Function
    End If
       bRetTotalizaNota = False
       While Not bRetTotalizaNota
             bRetTotalizaNota = NCR_TotalizaCupom(CCur(totalmov))
             If Not bRetTotalizaNota Then
                If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                   CupomNCR = False
                   Exit Function
                End If
             End If
        Wend
        
IniciaFormaDePagamento:

    ' Forma de Pagamento
    
    cSalvaCriterioDAta5 = data5.RecordSource
    data5.RecordSource = "select * from pagtoorc where codigo =" & Txtfields(0) & " order by TEF"
    data5.Refresh
    If ReimprimirFormasdePagamento = 1 Then
       With data5.Recordset
             .MoveFirst
             While Not .EOF
                       !TEF = ""
                       .Update
             Wend
       End With
       ReimprimirFormasdePagamento = 0
    End If
'    ******************************
      TEF.cMsg1Cupom = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3
      TEF.cMsg2Cupom = "Nota de Venda Nº " & Txtfields(0)
      TEF.cMsg2Cupom = Form1.lojaAtual.Recordset!mensagem
      
      
data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    Dim cLetra As String
    cNomeFormaDePagamentoTEF = ""
    Dim vTEF As String
    While Not data5.Recordset.EOF
         vTEF = ""
         If Form1.ControleTEF = "S" Then
            vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
         Else
            vTEF = ""
         End If
         txtforma = data5.Recordset!valor
         cLetra = IIf(IsNull(data5.Recordset!letra), "01", data5.Recordset!letra)
         If vTEF = "S" Then 'Venda TEF
            nValorVendaTEF = data5.Recordset!valor
            cNomeFormaDePagamentoTEF = data5.Recordset!GRUPOFORMA
            If nValorVendaTEF > 0 Then
               Orcamento.Enabled = False
               naofaz = "S"
               EntrandoEmVendaTEF = 1
               aStatusOperacional = Split(NCR_UltimaOperacaoFiscal, "|")
               cNumeroCupomFiscal = aStatusOperacional(0)
               nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , cLetra)
               EntrandoEmVendaTEF = 0
               'MsgBox "Retorno da Funcao IniciaVendaTEF " & nRetornoVendaTef
               Orcamento.Enabled = True
               If nRetornoVendaTef = 0 Then
                  CupomNCR = False
                  Exit Function
               End If
               A = 1
            End If
         Else
            DoEvents
            txtNomeForma = data5.Recordset!GRUPOFORMA
            resp = String(MAXRESP, 0)
            
               If IsNull(data5.Recordset!IMPRESSO_ECF) Then
                  DoEvents
                  bRetFormaPagto = False
                  While Not bRetFormaPagto
                        bRetFormaPagto = NCR_FormaDePagamento(cLetra, txtforma)
                        If Not bRetFormaPagto Then
                           If MsgBox("Impressora fiscal não responde. Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                              CupomNCR = False
                              Exit Function
                           End If
                        End If
                  Wend
                  data5.Recordset!IMPRESSO_ECF = "S"
                  data5.Recordset.Update
               End If
            
         End If
         If data5.Recordset.AbsolutePosition > 0 Then
            data5.Recordset.MoveNext
         End If
    Wend
    data5.RecordSource = cSalvaCriterioDAta5
    data5.Refresh
  
    
    
    txtMensagem = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3
    ' Fecha cupom
    Dim texto As String

    resp = String(MAXRESP, 0)
    texto = Space$(252)
    cMsg1 = txtMensagem
    cMsg2 = "Nota de Venda Nº " & Txtfields(0)
    cMsg3 = Form1.lojaAtual.Recordset!mensagem
    
    nRetVerificaImpressora = NCR_VerificarImpressora(False)
    If Not nRetVerificaImpressora Then
       nRet = NCR_EncerraOperacaoFiscal()
       CupomNCR = False
       Exit Function
    End If
    
       
    
       bRetEncerraCupom = False
       While Not bRetEncerraCupom
            
             bRetEncerraCupom = NCR_FechaCupomFiscal(cMsg1, cMsg2, IIf(IsNull(cMsg3), "DINNAMUS 1.0", cMsg3))
             If Not bRetEncerraCupom Then
                If MsgBox("Impressora fiscal não responde . Deseja tentar novamente ? ", vbYesNo + vbExclamation) = vbNo Then
                   CupomNCR = False
                   Exit Function
                End If
             End If
        Wend
     
     
     
    End With
    
  CupomNCR = True
   Exit Function
  
DFKDFJKDFJ:
MsgBox Err.Description
Resume Next
End Function


Function CupomBematech_MP20FI() As Integer
On Error GoTo DFKDFJKDFJ
    Dim iRetorno As Integer
    Dim sBuffer As String
    
    
    
    ' Abre Cupom Fiscal
    
    sBuffer = Chr(27) + "|00| |" + Chr(27)
    iRetorno = FormataTX(sBuffer)
    nRet = B_MensagemErro(iRetorno, sBuffer)
    

    'Função que analisa o retorno da impressora
    
    With data1.Recordset
    .MoveFirst
     CasasDecimais = 2
    While Not .EOF
      
            TipoQuantidade = "I" 'fracionária
         
         
         'Verifica se o valor unitário é com 2 ou 3 casas decimais
         
         
        
        'Verifica se o desconto é por valor ou por percentual
         TipoDesconto = "%" 'percentual
         txtDesconto = "0"
         txtCodigo = Left(IIf(IsNull(!ref), "SN", !ref), 13)
         txtDescricao = Left(!descricao, 20)
         
         aliquotas.RecordSource = "select * from aliquotas where codigo='" & !ICMS & "'"
         aliquotas.Refresh
         
         If aliquotas.Recordset.RecordCount > 0 Then
            txtAliquota = tiraVirgula(aliquotas.Recordset!ICMS) & "00"
         Else
            txtAliquota = "1700"
         End If
         
         
         
         txtvalorunitario = tiraVirgula(CStr(Format(!Preco - IIf(IsNull(!descv), 0, !descv), "###,###.00")))
         If Int(!quantidade) = !quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
            'MsgBox txtqtde
         End If
         
         
         txtqtde = Repli("0", 4 - Len(Trim(txtqtde))) & txtqtde
         sBuffer = Chr(27) + "|09|" & txtCodigo & "|" & txtDescricao & "|" & !ICMS & "|" & txtqtde & "|" & txtvalorunitario & "|0000|" + Chr(27)
         iRetorno = FormataTX(sBuffer)
         nRet = B_MensagemErro(iRetorno, sBuffer)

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
    
    
    
    sBuffer = Chr(27) + "|32|d|" & txtvalor & "|" + Chr(27)
    
    iRetorno = FormataTX(sBuffer)
    nRet = B_MensagemErro(iRetorno, sBuffer)

    
    
    
    
    ' Forma de Pagamento
    

    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!forma, 10)
    Dim cLetra As String
    While Not data5.Recordset.EOF
    
 
    
    
       
        'sBuffer = Chr(27) + "|71|" & data5.Recordset!grupoforma & "|" + Chr(27)
        'iRetorno = FormataTX(sBuffer)

        'Variavel = Space(3000)
        'retorno = Le_Variaveis(Variavel)
        'cCodFormaECF = Left(Variavel, 2)
    
        If Int(data5.Recordset!valor) = data5.Recordset!valor Then
           txtforma = Int(data5.Recordset!valor) & "00"
        Else
           txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
        End If

        cLetra = data5.Recordset!letra

        sBuffer = Chr(27) + "|72|" & data5.Recordset!GRUPOFORMA & "|" & txtforma & "|" + Chr(27)
        iRetorno = FormataTX(sBuffer)
        
        nRet = B_MensagemErro(iRetorno, sBuffer)
        data5.Recordset.MoveNext
    Wend
    
    
    txtMensagem = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3 & " - Nota No " & datPrimaryRs.Recordset!Codigo
    txtmensagem2 = Trim(IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), " ", Form1.lojaAtual.Recordset!mensagem))
    
    ' Fecha cupom
    sBuffer = Chr(27) + "|34|" & txtMensagem & txtmensagem2 & "|" + Chr(27)
    iRetorno = FormataTX(sBuffer)
    nRet = B_MensagemErro(iRetorno, sBuffer)
    

    End With
    
    
Exit Function
  
DFKDFJKDFJ:
MsgBox Err.Description & "- CupomBematech_MP20FI"
Resume Next
End Function

Private Sub ImprimeCarne()
On Error GoTo sakjdsa

            IMPRESSORA.ShowPrinter
            cImpressoraAtual = Printer.DriverName
            cPortaAtual = Printer.port
             
            ret = carne.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
            'carne.PrinterName = Printer.DriverName
            'carne.PrinterPort = Printer.port
            'carne.PrinterDriver = Printer.DriverName
            carne.Destination = crptToPrinter
            carne.SelectionFormula = "{parcorc.codigo}=" & datPrimaryRs.Recordset!Codigo & "  and {parcorc.data} <> #" & Month(Date) & "/" & Day(Date) & "/" & Year(Date) & "# "
            carne.RetrieveDataFiles
            carne.Action = 1
Exit Sub
sakjdsa:
If Err.Number = 32755 Then Exit Sub
MsgBox Err.Description
Resume Next
End Sub


Function AbreCupom()
On Error GoTo dfkfdjk


        If Form1.vECF = "Bematech MP20 FII" Then
           nRet = AbreCupomBemaMP20FII()
        ElseIf Form1.vECF = "Daruma" Then
               nRet = AbreCupomDaruma()
        ElseIf Form1.vECF = "NCR" Then
               'nRet = CupomNCR()
        ElseIf Form1.vECF = "Bematech MP20 FI" Then
               'nRet = CupomBematech_MP20FI()
        Else
             'nRet = CupomCorisco()
        End If


Exit Function
dfkfdjk:
MsgBox Err.Description
Resume Next
End Function

Function AbreCupomBemaMP20FII()
On Error GoTo dkjdfjk
 
    Retorno = Bematech_FI_AbreCupom("")

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)



Exit Function
dkjdfjk:
MsgBox Err.Description
Resume Next
End Function


Function VendeItem()
On Error GoTo dkjdfjk

        If Form1.vECF = "Bematech MP20 FII" Then
           nRet = VendeItemBemaMP20FII()
        ElseIf Form1.vECF = "Daruma" Then
               'nRet = VendeItemDaruma()
        ElseIf Form1.vECF = "NCR" Then
               'nRet = CupomNCR()
        ElseIf Form1.vECF = "Bematech MP20 FI" Then
               'nRet = CupomBematech_MP20FI()
        Else
             'nRet = CupomCorisco()
        End If
Exit Function
dkjdfjk:
MsgBox Err.Description
Resume Next
End Function


Function VendeItemBemaMP20FII()
On Error GoTo dfkjfdjkd
With data1.Recordset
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
         If Int(!quantidade) = !quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!quantidade, "###.00")) & "0"
            'MsgBox txtqtde
         End If
         
         
         CasasDecimais = 2
         Retorno = Bematech_FI_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
     
         Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
         !impresso = "S"
         .Update

End With

Exit Function
dfkjfdjkd:
MsgBox Err.Description
Resume Next
End Function

Function CancelarItem()
On Error GoTo sdosdoi

        If Form1.vECF = "Bematech MP20 FII" Then
           nRet = CancelarItemBemaMP20FII()
        ElseIf Form1.vECF = "Daruma" Then
               'nRet = CupomDaruma()
        ElseIf Form1.vECF = "NCR" Then
               'nRet = CupomNCR()
        ElseIf Form1.vECF = "Bematech MP20 FI" Then
               'nRet = CupomBematech_MP20FI()
        Else
             'nRet = CupomCorisco()
        End If


Exit Function
sdosdoi:
MsgBox Err.Description
Resume Next
End Function


Function CancelarItemBemaMP20FII()
On Error GoTo dfkjdfkj

If Not IsNull(data1.Recordset!impresso) Then
   Bematech_FI_CancelaItemGenerico (data1.Recordset.AbsolutePosition)
   Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)
End If

Exit Function
dfkjdfkj:
MsgBox Err.Description
Resume Next
End Function


Function AbreCupomDaruma() As Integer
On Error GoTo DFKDFJKDFJ
    Dim Result%
    Dim msg$
    Dim resp As String
    Dim da%
    Dim D As Integer
    Dim cPorta As String
    cPorta = Form1.cPorta
    
    
    If AbreComm(cPorta) = False Then
        
       MostraErro ("Abertura da Serial Retornou ")
    End If
    
    resp = String(20, 0)
    If DAR_AbreCupomFiscal(Asc("1")) = -1 Then
       MostraErro ("Abertura do ECF retornou ")
    End If
    MsgCnt = DAR_Status()
    If MsgCnt > 0 Then
       If DAR_Resposta(resp, Len(resp)) = -1 Then
          MostraErro ("Resposta retornou ")
       End If
    End If
Exit Function

DFKDFJKDFJ:

MsgBox Err.Description
Resume Next
End Function

Private Sub ImprimirCarnePadrao()

On Error GoTo skjaskaj

cCriterioPg = data5.RecordSource
cCriterioPc = data7.RecordSource

data5.RecordSource = "select * from pagtoorc where codigo=" & Txtfields(0) & " and destino='A Receber & Crediario'"
data5.Refresh

data7.RecordSource = "select * from parcorc where codigo=" & Txtfields(0) & " and destino='A Receber & Crediario'"
data7.Refresh
adoGeral.RecordSource = "select * from dadosrelatorio"
adoGeral.Refresh
If adoGeral.Recordset.RecordCount = 0 Then
   Exit Sub
End If
AJUSTE = adoGeral.Recordset!AJUSTE
NEspacoEntreFolha = adoGeral.Recordset!espaco

Dim cCampoAtual As String
Dim cLinha   As String
nInicioCampoNovo = 0
 
metadados = adoGeral.Recordset!dadosrelatorio


With data7.Recordset

 
.MoveFirst


Registro = 1
While Not .EOF


For i = 1 To Len(metadados)



    cLetra = Mid(metadados, i, 1)
    If cLetra = Chr(13) Or cLetra = Chr(10) Then
       i = i + 1
       'Nova Linha
       cLinha = cLinha + vbCrLf
    Else
       If cLetra = "[" Then
          nInicioCampoNovo = 1
       ElseIf cLetra = "]" Then
              nInicioCampoNovo = 2
       End If
        
       If nInicioCampoNovo = 1 Then
          cCampoAtual = cCampoAtual & cLetra
       ElseIf nInicioCampoNovo = 2 Then
              nTamMaximo = 0
              If Rat(cCampoAtual, "-") > 0 Then
                 nTamMaximo = Len(cCampoAtual) - 2
              End If
              cCampoAtual = cCampoAtual & cLetra
              
              cCampoAtual = Replace(cCampoAtual, "-", "")
              
              nInicioCampoNovo = 3
              If UCase(cCampoAtual) Like "*DADOSORC*" Then
                 cLinha = cLinha & RetornaCampoDentroDoRecordSet(cCampoAtual, datPrimaryRs.Recordset, nTamMaximo)
              ElseIf UCase(cCampoAtual) Like "*PAGTOORC*" Then
                 cLinha = cLinha & RetornaCampoDentroDoRecordSet(cCampoAtual, data5.Recordset, nTamMaximo)
              ElseIf UCase(cCampoAtual) Like "*PARCORC*" Then
                     cLinha = cLinha + CStr(RetornaCampoDentroDoRecordSet(cCampoAtual, data7.Recordset, nTamMaximo))
              End If
              cCampoAtual = ""
            
        Else
            cLinha = cLinha & cLetra
        End If
    End If
     
         
Next
    
 If Registro / AJUSTE = Round(Registro / AJUSTE, 0) Then
    NEspacoEntreFolha = NEspacoEntreFolha - 2
 End If
    For i = 1 To NEspacoEntreFolha
        cLinha = cLinha & " " & vbCrLf
    Next
 If Registro / AJUSTE = Round(Registro / AJUSTE, 0) Then
    NEspacoEntreFolha = 4
 End If


    .MoveNext
    Registro = Registro + 1
Wend
End With


data5.RecordSource = cCriterioPg
data5.Refresh

data7.RecordSource = cCriterioPc
data7.Refresh

IMPRESSORA.ShowPrinter
Printer.Print cLinha
Printer.EndDoc

Exit Sub
skdjskdjk:
MsgBox Err.Description
Resume Next

Exit Sub
skjaskaj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub BloqueiaCampos(bBLoq As Boolean)
On Error GoTo kdjfdkjf

dbgrid1.Enabled = bBLoq
pagamentos.Enabled = bBLoq
estorno.Enabled = bBLoq
reimprimir.Enabled = bBLoq
Command61.Enabled = bBLoq
Command67.Enabled = bBLoq
cmdadd.Enabled = bBLoq
cmdClose.Enabled = bBLoq
admTEF.Enabled = bBLoq
Command7.Enabled = bBLoq
Command3.Enabled = bBLoq
modocheckout.Enabled = bBLoq
totalbruto.Enabled = bBLoq
Perdescnota.Enabled = bBLoq
Cotacao.Enabled = bBLoq
DescNota.Enabled = bBLoq
tabelaPrecoAtiva.Enabled = bBLoq
mudartudo.Enabled = bBLoq
fraVendedores.Enabled = bBLoq
fraClientes.Enabled = bBLoq
totalmov.Enabled = bBLoq

Exit Sub
kdjfdkjf:
MsgBox Err.Description
Resume Next
End Sub

Function RetornaNomeCliente(nCodigo) As String
On Error GoTo kfdjdkfjk

cSalvaCliente = data4.RecordSource
data4.RecordSource = "select nome from clientes where codigo=" & nCodigo & " and loja=" & Form1.lojaAtual.Recordset!Codigo
data4.Refresh
CNOME = ""
If data4.Recordset.RecordCount > 0 Then
   CNOME = data4.Recordset!nome
End If
RetornaNomeCliente = CNOME

data4.RecordSource = cSalvaCliente
data4.Refresh

Exit Function
kfdjdkfjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub ExcluirVenda(ByVal cMotivo As String)
On Error GoTo skdjskjk
With datPrimaryRs.Recordset
 If .RecordCount > 0 And .AbsolutePosition > 0 Then
   If Len(Trim(cMotivo)) = 0 Then
      nRet = MsgBox("Deseja  excluir " & tipodocumento & " ?", vbYesNo)
   Else
      nRet = 6
   End If
 If nRet = 6 Then
    If Len(Trim(cMotivo)) = 0 Then
       cRet = InputBox("Digite o motivo do Cancelamento da Cotação", "Cancelamento de Cotação")
    Else
       cRet = cMotivo
    End If
    If Len(cRet) > 0 Then
       CANCELAMENTO.Refresh
       With CANCELAMENTO.Recordset
            .AddNew
            !codigocotacao = datPrimaryRs.Recordset!Codigo
            !vendedor = datPrimaryRs.Recordset!vendedor
            !motivo = cRet
            !Data = Date
            !Hora = Time
            !valor = datPrimaryRs.Recordset!valor
            .Update
       End With
    End If
   datPrimaryRs.Refresh
   .Delete
   datPrimaryRs.Refresh
   Me.Enabled = True
   cmdAdd_Click
 End If
  
 End If

End With
Exit Sub

Exit Sub
skdjskjk:
MsgBox Err.Description
Resume Next
End Sub

Function ExcluirCupomFiscal() As Boolean
On Error GoTo dfkfdjk
nRetExclusao = True

        If Form1.vECF = "Bematech MP20 FII" Then
            
        ElseIf Form1.vECF = "Daruma" Then
               If VerSeAImpressoraEstaLigada() Then
                  If Daruma_CancelamentoCupomNoMeio = 1 Then
                     nRetExclusao = True
                  Else
                     nRetExclusao = False
                  End If
               Else
                  nRetExclusao = False
               End If
               
        ElseIf Form1.vECF = "NCR" Then
                 If NCR_EncerraOperacaoFiscal() = 1 Then
                     nRetExclusao = True
                  Else
                     nRetExclusao = False
                 End If
        ElseIf Form1.vECF = "Bematech MP20 FI" Then
             
        Else
             
        End If
ExcluirCupomFiscal = nRetExclusao

Exit Function
dfkfdjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub VerificaFormasErradas()
On Error GoTo dkfjdkjk

With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While .EOF = False
            With data7.Recordset
                 If data7.Recordset.AbsolutePosition > 0 Then
                    .MoveFirst
                    While Not .EOF
                             If !controle = data5.Recordset!controle Then
                                If data7.Recordset!Destino = "Cheques Recebidos" Then
                                   ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Orcamento.Txtfields(0) & "'"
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
        Wend
     End If
End With

Exit Sub
dkfjdkjk:
MsgBox Err.Description
Resume Next
End Sub


Function ValorEmAbertoDuplicata(nCodigoCliente As Long, nLojaAtual As Integer, Optional bAtraso As Boolean) As Currency

On Error GoTo sdkjskdsk
        
        Dim nValorDuplicata As Currency
        DATA8.RecordSource = "select * from areceber where codcliente='" & nCodigoCliente & "' and loja=" & nLojaAtual & " and situacao <>'Q'" & IIf(bAtraso, "and datediff(d,dataresto,getdate())>0", "")
        DATA8.Refresh
 
        With DATA8.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                 
                           nValorDuplicata = nValorDuplicata + IIf(IsNull(!valorrestante), 0, !valorrestante)
                           .MoveNext
                           
                 Wend
              End If
        End With
        
        ValorEmAbertoDuplicata = nValorDuplicata
        
Exit Function
sdkjskdsk:
MsgBox Err.Description
Resume Next
        
End Function


Function VerificaSomaDasParcelas(rstParcelas As ADODB.Recordset, nTotalVenda As Currency) As Boolean
On Error GoTo sdksjkdjs

Dim nTotalParcelas As Currency

With rstParcelas
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
                 nTotalParcelas = nTotalParcelas + !valor
                 .MoveNext
       Wend
    End If
End With

If nTotalParcelas = nTotalVenda Then
    VerificaSomaDasParcelas = True
Else
    VerificaSomaDasParcelas = False
End If

Exit Function
sdksjkdjs:
MsgBox Err.Description
Resume Next
End Function

Function PersonalizaGrid(nCodigoLoja As Integer, nIDComponente As Integer)
On Error GoTo sjskdjsk

Dim clListaLayOut As New Collection

InicializaConexao Form1.lojaAtual.ConnectionString

Set clListaLayOut = ConfiguradorLayOut.IniciaLizaEstruturaGrid_CodigoLayOut_SQL(nCodigoLoja, nIDComponente)

If clListaLayOut.Count > 0 Then
   Dim rst_LayOut_Grid As New ADODB.Recordset
   Set rst_LayOut_Grid = ConfiguradorLayOut.CarregarLayOutVenda_Grid_Estrutura_SQL(clListaLayOut(1))
   Dim cNomeCampo  As String: Dim cNomeColuna As String: Dim nTamanho As Integer
   With rst_LayOut_Grid
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                      cNomeCampo = !nomecampo
                      cNomeColuna = !nomecoluna
                      nTamanho = !tamanhocoluna
                      If !visivel = 0 Then
                         dbgrid1.Columns(!ordem).Visible = False
                      Else
                         'dbgrid1.Columns(!ordem).Caption = cNomeColuna
                         'dbgrid1.Columns(!ordem).DataField = cNomeCampo
                         dbgrid1.Columns(!ordem).Width = nTamanho
                      End If
                     .MoveNext
           Wend
        End If
   End With
End If

TerminaConexao

Exit Function
sjskdjsk:
MsgBox Err.Description
Resume Next
End Function

Function RetornaValorDescontoRestante() As Currency
On Error GoTo sddkjsdksj

Dim nIdRegistro As Long: Dim nTotalDesconto As Currency
Dim nDescontoAutorizado As Currency
Dim nDescontoMaximo As Currency
Dim nDescontoRestante As Currency
With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
         nIdRegistro = !IDUNICO
        nTotalDesconto = 0
        While Not .EOF
                nDescontoMaximo = IIf(IsNull(!descrateio), 0, !descrateio)
                nDescontoAutorizado = IIf(IsNull(!perc_desc_autorizado), IIf(IsNull(!descp), 0, !descp), !perc_desc_autorizado)
                nDescontoRestante = nDescontoMaximo - nDescontoAutorizado
                If nDescontoRestante <> 0 Then
                   nTotalDesconto = Round(nTotalDesconto + (!Precooriginal * Round(nDescontoRestante / 100, 2)), 2)
                End If
                  .MoveNext
        Wend
        .MoveFirst
        .Find "idunico=" & nIdRegistro
        
     End If
End With

If nTotalDesconto < 0 Then nTotalDesconto = 0

RetornaValorDescontoRestante = nTotalDesconto

Exit Function
sddkjsdksj:
MsgBox Err.Description

End Function
