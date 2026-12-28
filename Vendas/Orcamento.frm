VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form Orcamento 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "i"
   ClientHeight    =   9015
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11985
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H0080FFFF&
   Icon            =   "Orcamento.frx":0000
   KeyPreview      =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9015
   ScaleWidth      =   11985
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "Orcamento.frx":1CFA
      Height          =   2565
      Left            =   3930
      TabIndex        =   5
      Top             =   1905
      Visible         =   0   'False
      Width           =   7875
      _ExtentX        =   13891
      _ExtentY        =   4524
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14737632
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   19
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   7125,166
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "Orcamento.frx":1D0E
      Height          =   2580
      Left            =   270
      TabIndex        =   6
      Top             =   1950
      Width           =   11580
      _ExtentX        =   20426
      _ExtentY        =   4551
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   14941951
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
      Caption         =   ">>>>>>>>>>ITENS VENDIDOS (SAÍDA) <<<<<<<<<<"
      ColumnCount     =   14
      BeginProperty Column00 
         DataField       =   "seq"
         Caption         =   "Seq"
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
         DataField       =   "descricao"
         Caption         =   "Produto [Alt+P] ORDENA"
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
      BeginProperty Column03 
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
      BeginProperty Column04 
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
      BeginProperty Column05 
         DataField       =   "idLote"
         Caption         =   "Lote"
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
         Caption         =   "Qt."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "#.##0,0000"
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
            Format          =   "###,##0.00"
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
            Format          =   "###,##0.00"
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
            Format          =   "###,##0.00"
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
            Format          =   "###,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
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
      BeginProperty Column12 
         DataField       =   "EstoqueOK"
         Caption         =   "Estoque"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "<    OK     >"
            FalseValue      =   "< PENDENTE>"
            NullValue       =   "< PENDENTE>"
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column13 
         DataField       =   "situacaoencomenda"
         Caption         =   "Encomenda[Alt+F10]"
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
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   3000,189
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column05 
            Locked          =   -1  'True
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   689,953
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1170,142
         EndProperty
         BeginProperty Column08 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column09 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column10 
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column11 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column12 
            Alignment       =   2
            Object.Visible         =   -1  'True
         EndProperty
         BeginProperty Column13 
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedevolver 
      Bindings        =   "Orcamento.frx":1D22
      Height          =   2520
      Left            =   270
      TabIndex        =   7
      Top             =   1980
      Visible         =   0   'False
      Width           =   11550
      _ExtentX        =   20373
      _ExtentY        =   4445
      _Version        =   393216
      AllowUpdate     =   -1  'True
      Appearance      =   0
      BackColor       =   16777215
      ForeColor       =   255
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
      Caption         =   ">>>>>>>>>> ITENS DEVOLVIDOS (ENTRADA) <<<<<<<<<<"
      ColumnCount     =   13
      BeginProperty Column00 
         DataField       =   "seq"
         Caption         =   "Seq"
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
      BeginProperty Column02 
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
      BeginProperty Column03 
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
      BeginProperty Column04 
         DataField       =   "idLote"
         Caption         =   "Lote"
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
         Caption         =   "Qtd."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
      EndProperty
      BeginProperty Column07 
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
      BeginProperty Column08 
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
      BeginProperty Column09 
         DataField       =   "descv"
         Caption         =   "$ Desc."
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
      BeginProperty Column10 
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
      BeginProperty Column11 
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
      BeginProperty Column12 
         DataField       =   "nomemov"
         Caption         =   "Sit.Produto"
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
            ColumnWidth     =   524,976
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   3030,236
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column04 
            Locked          =   -1  'True
            ColumnWidth     =   810,142
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column06 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column07 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1214,929
         EndProperty
         BeginProperty Column08 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column09 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column10 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column11 
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column12 
            ColumnAllowSizing=   0   'False
            Button          =   -1  'True
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin VB.TextBox codpg 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   10710
      TabIndex        =   8
      Top             =   4845
      Visible         =   0   'False
      Width           =   1080
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "Orcamento.frx":1D3F
      Height          =   2520
      Left            =   7050
      TabIndex        =   9
      Top             =   4875
      Visible         =   0   'False
      Width           =   4725
      _ExtentX        =   8334
      _ExtentY        =   4445
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   -2147483643
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "      Opções de Pagamento                     "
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
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3149,858
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdDescAtacado 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Desc.Atac"
      Height          =   225
      Left            =   7575
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   153
      Top             =   5685
      Width           =   1095
   End
   Begin MSMask.MaskEdBox txtDescAtacado 
      DataField       =   "descatacado"
      DataSource      =   "datPrimaryrs"
      Height          =   375
      Left            =   7590
      TabIndex        =   151
      Top             =   5940
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      BackColor       =   12648447
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.Frame frameOutrasOp 
      Caption         =   "Outras Operações"
      Height          =   2505
      Left            =   225
      TabIndex        =   146
      Top             =   4875
      Visible         =   0   'False
      Width           =   6825
      Begin MSDataListLib.DataCombo dcCFOP 
         DataField       =   "nota_CFOP"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   165
         TabIndex        =   147
         Top             =   525
         Width           =   6600
         _ExtentX        =   11642
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.Label Label30 
         Caption         =   "CFOP"
         Height          =   225
         Left            =   150
         TabIndex        =   148
         Top             =   255
         Width           =   765
      End
   End
   Begin VB.CommandButton cmdAddCliente 
      BackColor       =   &H00E0E0E0&
      Caption         =   "+"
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
      Left            =   11475
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   145
      Top             =   1515
      Width           =   285
   End
   Begin VB.TextBox RGCLIENTE 
      Appearance      =   0  'Flat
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
      Left            =   9360
      TabIndex        =   144
      Top             =   1515
      Width           =   1200
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cons.|F8|"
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
      Left            =   10560
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   143
      Top             =   1515
      Width           =   915
   End
   Begin VB.ComboBox cbTipoBuscaCliente 
      Appearance      =   0  'Flat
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
      ItemData        =   "Orcamento.frx":1D54
      Left            =   8595
      List            =   "Orcamento.frx":1D5E
      TabIndex        =   142
      Top             =   1515
      Width           =   780
   End
   Begin VB.Frame fraLocalizarCliente 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Localizar Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   8565
      MouseIcon       =   "Orcamento.frx":1D6B
      MousePointer    =   3  'I-Beam
      TabIndex        =   141
      Top             =   1335
      Width           =   3270
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Gravar - F3"
      Height          =   330
      Left            =   7875
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   140
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Apagar - F4"
      Height          =   330
      Left            =   9150
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   139
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Novo - F2"
      Height          =   330
      Left            =   6600
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   138
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton reimprimir 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Re&imprimir"
      Height          =   330
      Left            =   2775
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   137
      Top             =   8625
      Visible         =   0   'False
      Width           =   1270
   End
   Begin VB.CommandButton estorno 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Estorno"
      Height          =   330
      Left            =   1500
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   136
      Top             =   8625
      Visible         =   0   'False
      Width           =   1275
   End
   Begin VB.CommandButton Command61 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cai&xa"
      Height          =   330
      Left            =   4050
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   135
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton Command67 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Saídas Cx."
      Height          =   330
      Left            =   5325
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   134
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Fechar - Esc"
      Height          =   330
      Left            =   10425
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   133
      Top             =   8625
      Width           =   1270
   End
   Begin VB.CommandButton pagamentos 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Recebimentos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   150
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   132
      Top             =   8625
      Visible         =   0   'False
      Width           =   1350
   End
   Begin VB.CommandButton cmdEncomendas 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Encomendas"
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
      Left            =   8715
      MaskColor       =   &H00000000&
      Picture         =   "Orcamento.frx":1EBD
      TabIndex        =   130
      Top             =   720
      Visible         =   0   'False
      Width           =   1710
   End
   Begin VB.CommandButton cmdAbrirGaveta 
      BackColor       =   &H00E0E0E0&
      Caption         =   "A.Gavet&a"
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
      Left            =   2130
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   129
      Top             =   735
      Width           =   945
   End
   Begin VB.TextBox txtSequencialNota 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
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
      Left            =   3270
      TabIndex        =   125
      Top             =   240
      Width           =   1365
   End
   Begin VB.TextBox txtSequencia 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   9870
      TabIndex        =   122
      Top             =   345
      Width           =   1140
   End
   Begin VB.TextBox txtIndiceSequenciamento 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   11175
      TabIndex        =   124
      Top             =   330
      Width           =   765
   End
   Begin VB.TextBox Txtfields 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      DataField       =   "codigoorcamento"
      DataSource      =   "datPrimaryrs"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Index           =   6
      Left            =   2580
      TabIndex        =   117
      Top             =   3525
      Visible         =   0   'False
      Width           =   780
   End
   Begin VB.TextBox Txtfields 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      DataField       =   "codigocotacao"
      DataSource      =   "datPrimaryrs"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   345
      Index           =   7
      Left            =   3135
      TabIndex        =   116
      Top             =   3705
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.CommandButton cmdApagarItensDevolvido 
      Caption         =   "Apaga Item &Dev."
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
      Left            =   7110
      TabIndex        =   113
      Top             =   4875
      Visible         =   0   'False
      Width           =   1515
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      ItemData        =   "Orcamento.frx":278B
      Left            =   1995
      List            =   "Orcamento.frx":2795
      TabIndex        =   105
      Top             =   3870
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Frame fraEntrega 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Uso Exclusivo Setor Entrega"
      Enabled         =   0   'False
      Height          =   1170
      Left            =   210
      TabIndex        =   82
      Top             =   7350
      Visible         =   0   'False
      Width           =   6870
      Begin MSDataListLib.DataList dlRespEntrega 
         DataField       =   "SetorEntrega_Resp"
         DataSource      =   "datPrimaryRs"
         Height          =   300
         Left            =   3990
         TabIndex        =   89
         Top             =   720
         Width           =   2820
         _ExtentX        =   4974
         _ExtentY        =   450
         _Version        =   393216
      End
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
         TabIndex        =   85
         Top             =   345
         Width           =   1140
      End
      Begin MSDataListLib.DataCombo dcConferente 
         DataField       =   "SetorEntrega_Conf"
         DataSource      =   "datPrimaryRs"
         Height          =   360
         Left            =   1815
         TabIndex        =   83
         Top             =   300
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   635
         _Version        =   393216
         Appearance      =   0
         ListField       =   ""
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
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
         Left            =   1800
         TabIndex        =   84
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
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Responsável Setor"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   4005
         TabIndex        =   88
         Top             =   405
         Width           =   1620
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Entregador(Delivery)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   60
         TabIndex        =   87
         Top             =   720
         Width           =   1740
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conferente"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   60
         TabIndex        =   86
         Top             =   330
         Width           =   930
      End
   End
   Begin VB.Frame fraOBS 
      BackColor       =   &H00E0E0E0&
      Height          =   1170
      Left            =   7110
      TabIndex        =   79
      Top             =   7350
      Visible         =   0   'False
      Width           =   4740
      Begin VB.CommandButton cmdLocalEntrega 
         Caption         =   "&Local Entrega"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   45
         Style           =   1  'Graphical
         TabIndex        =   128
         Top             =   765
         Width           =   1410
      End
      Begin VB.TextBox txtObs 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         DataField       =   "obs"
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
         Height          =   930
         Left            =   1455
         Locked          =   -1  'True
         MaxLength       =   200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   81
         Top             =   180
         Width           =   3240
      End
      Begin VB.CommandButton cmdOBS 
         Caption         =   "&Observações"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   45
         Picture         =   "Orcamento.frx":27AA
         Style           =   1  'Graphical
         TabIndex        =   80
         Top             =   180
         Width           =   1410
      End
   End
   Begin VB.CommandButton cmdReservar 
      BackColor       =   &H00E0E0E0&
      Caption         =   "E&stoque"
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
      Left            =   15
      MaskColor       =   &H00000000&
      Picture         =   "Orcamento.frx":2BEC
      TabIndex        =   73
      Top             =   735
      Width           =   1140
   End
   Begin VB.CheckBox fltControleEstoque 
      BackColor       =   &H00000000&
      Caption         =   "Controle de Estoque"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   1455
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   63
      Top             =   1080
      Width           =   2580
   End
   Begin VB.CommandButton cmdVendaCondicional 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Venda &Condicional"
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
      Left            =   6945
      MaskColor       =   &H00000000&
      Picture         =   "Orcamento.frx":34BA
      TabIndex        =   70
      Top             =   720
      Visible         =   0   'False
      Width           =   1710
   End
   Begin VB.TextBox CONSULTARAPIDA 
      DataSource      =   " "
      Height          =   360
      Left            =   4395
      TabIndex        =   61
      Top             =   3255
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.TextBox codorc 
      Height          =   360
      Left            =   3435
      TabIndex        =   60
      Top             =   2280
      Visible         =   0   'False
      Width           =   510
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
      Left            =   7275
      TabIndex        =   59
      Top             =   2400
      Visible         =   0   'False
      Width           =   705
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
      Left            =   7275
      TabIndex        =   58
      Text            =   "Text1"
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSComDlg.CommonDialog IMPRESSORA 
      Left            =   5475
      Top             =   2280
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   6795
      Top             =   2280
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
      Left            =   7275
      TabIndex        =   57
      Top             =   2400
      Visible         =   0   'False
      Width           =   1185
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
      Left            =   7275
      TabIndex        =   56
      Text            =   "S"
      Top             =   2400
      Visible         =   0   'False
      Width           =   810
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
      Left            =   7275
      TabIndex        =   55
      Text            =   "Text3"
      Top             =   2400
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.TextBox TABELAATIVA 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   7275
      TabIndex        =   53
      Top             =   2400
      Visible         =   0   'False
      Width           =   1035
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
      Left            =   7275
      TabIndex        =   52
      Top             =   2400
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
      Left            =   7275
      TabIndex        =   51
      Top             =   2400
      Visible         =   0   'False
      Width           =   810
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
      Left            =   7275
      TabIndex        =   50
      Text            =   "Text3"
      Top             =   2400
      Visible         =   0   'False
      Width           =   600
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
      Left            =   7275
      TabIndex        =   49
      Top             =   2400
      Visible         =   0   'False
      Width           =   900
   End
   Begin VB.TextBox naofaz 
      Height          =   360
      Left            =   7275
      TabIndex        =   48
      Text            =   "Text3"
      Top             =   2400
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox SOORC 
      Height          =   360
      Left            =   3435
      TabIndex        =   47
      Text            =   "N"
      Top             =   2280
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.TextBox NAOSAI 
      Height          =   360
      Left            =   3435
      TabIndex        =   46
      Text            =   "Text3"
      Top             =   2280
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.TextBox TIPO 
      Height          =   360
      Left            =   7275
      TabIndex        =   45
      Text            =   "Escolhido"
      Top             =   2400
      Visible         =   0   'False
      Width           =   705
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
      Left            =   8625
      MaskColor       =   &H00000000&
      Picture         =   "Orcamento.frx":3D88
      Style           =   1  'Graphical
      TabIndex        =   44
      Top             =   735
      Visible         =   0   'False
      Width           =   2220
   End
   Begin VB.Frame famMensagem 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   11640
      TabIndex        =   42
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
         TabIndex        =   43
         Top             =   360
         Width           =   4095
      End
      Begin VB.Image imgInformacao 
         Height          =   2535
         Left            =   15
         Picture         =   "Orcamento.frx":4656
         Top             =   0
         Width           =   4215
      End
   End
   Begin VB.CommandButton btVendedor 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cad. &Vendedor"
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
      Left            =   3015
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   735
      Visible         =   0   'False
      Width           =   1755
   End
   Begin VB.CommandButton cmdTroca 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Troca"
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
      Left            =   1170
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   735
      Visible         =   0   'False
      Width           =   960
   End
   Begin VB.CommandButton cmdUnificacao 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Orçamento &Unificado"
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
      Left            =   4755
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   735
      Visible         =   0   'False
      Width           =   2175
   End
   Begin MSMask.MaskEdBox totalbruto2 
      Height          =   285
      Left            =   8670
      TabIndex        =   17
      Top             =   5415
      Visible         =   0   'False
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16777215
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox totalmov 
      DataField       =   "totalbruto"
      DataSource      =   "datPrimaryRs"
      Height          =   780
      Left            =   7590
      TabIndex        =   16
      Top             =   6585
      Width           =   4215
      _ExtentX        =   7435
      _ExtentY        =   1376
      _Version        =   393216
      Appearance      =   0
      ForeColor       =   255
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   27.75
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
      Left            =   10290
      TabIndex        =   11
      Top             =   4860
      Width           =   1515
   End
   Begin MSMask.MaskEdBox DescNota 
      DataField       =   "desconto"
      DataSource      =   "datPrimaryrs"
      Height          =   375
      Left            =   9810
      TabIndex        =   121
      Top             =   5940
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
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
      Height          =   285
      Left            =   10230
      TabIndex        =   14
      Top             =   5415
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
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
      Left            =   7275
      TabIndex        =   31
      Text            =   "Text2"
      Top             =   2400
      Visible         =   0   'False
      Width           =   1020
   End
   Begin Crystal.CrystalReport carne 
      Left            =   5955
      Top             =   2280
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
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   4950
      Top             =   3015
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSAdodcLib.Adodc Cartoes 
      Height          =   390
      Left            =   4155
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSAdodcLib.Adodc data1 
      Height          =   345
      Left            =   4155
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      RecordSource    =   "SELECT 1"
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
      Left            =   4155
      Top             =   2280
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
      RecordSource    =   "select 1"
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
      Left            =   4155
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSAdodcLib.Adodc data7 
      Height          =   345
      Left            =   4155
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      Left            =   -1020
      Top             =   3090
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
      Left            =   -1020
      Top             =   2415
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSAdodcLib.Adodc adoConsultas 
      Height          =   330
      Left            =   4155
      Top             =   2280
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
      Height          =   330
      Left            =   4155
      Top             =   2280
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
   Begin MSAdodcLib.Adodc feriados 
      Height          =   345
      Left            =   -1020
      Top             =   2775
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      Height          =   330
      Left            =   2340
      Top             =   3060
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
      Height          =   330
      Left            =   -1020
      Top             =   3435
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
   Begin MSAdodcLib.Adodc abrir 
      Height          =   330
      Left            =   -1020
      Top             =   2070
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
      Height          =   330
      Left            =   -1020
      Top             =   1830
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
      Height          =   330
      Left            =   4155
      Top             =   2280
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
      Height          =   330
      Left            =   4155
      Top             =   2280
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
      Left            =   4155
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      Left            =   4155
      Top             =   2280
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   4155
      Top             =   2280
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
      RecordSource    =   "select top 0 * from dadosorc"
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
   Begin MSMask.MaskEdBox Perdescnota 
      DataField       =   "percdesc"
      DataSource      =   "datPrimaryrs"
      Height          =   375
      Left            =   8670
      TabIndex        =   119
      Top             =   5940
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CheckBox modocheckout 
      BackColor       =   &H00000000&
      Caption         =   "Venda Rápida"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   60
      TabIndex        =   62
      Top             =   1050
      Width           =   1395
   End
   Begin MSAdodcLib.Adodc AdoCaixas 
      Height          =   345
      Left            =   1560
      Top             =   3615
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
      RecordSource    =   "select * from dadosrelatorio"
      Caption         =   "adoCaixa"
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
   Begin VB.CommandButton cmdAlterarItemVDACondicional 
      Caption         =   "Altera &QT item"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   8655
      TabIndex        =   71
      Top             =   4875
      Visible         =   0   'False
      Width           =   1635
   End
   Begin VB.Frame fraTop 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Caption         =   "/"
      ForeColor       =   &H00FFFFFF&
      Height          =   1395
      Left            =   0
      TabIndex        =   32
      Top             =   -30
      Width           =   12015
      Begin VB.TextBox Txtfields 
         Alignment       =   2  'Center
         BackColor       =   &H0000FFFF&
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
         Index           =   5
         Left            =   1740
         TabIndex        =   115
         Top             =   270
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.Frame fraTabelaDePreco 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   555
         Left            =   4515
         TabIndex        =   91
         Top             =   825
         Visible         =   0   'False
         Width           =   3720
         Begin VB.CommandButton mudartudo 
            Caption         =   "&+"
            Height          =   300
            Left            =   3360
            TabIndex        =   92
            ToolTipText     =   "Modifica todos os preços dos Produtos abaixo"
            Top             =   255
            Width           =   375
         End
         Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
            Bindings        =   "Orcamento.frx":7B19
            Height          =   330
            Left            =   1725
            TabIndex        =   93
            Top             =   225
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   714
            _Version        =   393216
            Appearance      =   0
            ListField       =   "Descricao"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label11 
            BackColor       =   &H00404040&
            BackStyle       =   0  'Transparent
            Caption         =   "|F5| Tabela de Preço"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   90
            TabIndex        =   94
            Top             =   270
            Width           =   1980
         End
      End
      Begin VB.CommandButton cmdBiometria 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Biometria"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   600
         Left            =   11220
         MaskColor       =   &H00000000&
         Picture         =   "Orcamento.frx":7B35
         Style           =   1  'Graphical
         TabIndex        =   90
         Top             =   795
         Width           =   1095
      End
      Begin VB.Frame Frame1 
         Height          =   45
         Left            =   -45
         TabIndex        =   69
         Top             =   690
         Width           =   12105
      End
      Begin VB.TextBox Cotacao 
         Alignment       =   2  'Center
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
         Left            =   9870
         TabIndex        =   0
         Top             =   45
         Width           =   2070
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryrs"
         Height          =   225
         Left            =   7770
         TabIndex        =   33
         Top             =   1365
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   397
         _Version        =   393216
         Appearance      =   0
         BackColor       =   0
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "hora"
         DataSource      =   "datPrimaryrs"
         Height          =   240
         Left            =   1155
         TabIndex        =   34
         Top             =   345
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   423
         _Version        =   393216
         Appearance      =   0
         BackColor       =   0
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "hh:mm"
         PromptChar      =   "_"
      End
      Begin VB.CheckBox chkConsultaRealtime 
         BackColor       =   &H00000000&
         Caption         =   "Consulta Estoque Tempo-Real"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   8340
         TabIndex        =   104
         Top             =   1095
         Value           =   1  'Checked
         Visible         =   0   'False
         Width           =   2595
      End
      Begin VB.Label Label28 
         BackStyle       =   0  'Transparent
         Caption         =   "/"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   11055
         TabIndex        =   123
         Top             =   375
         Width           =   270
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   7830
         Picture         =   "Orcamento.frx":9D3F
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "| F9 | - Se&quência"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   240
         Left            =   8130
         TabIndex        =   120
         Top             =   375
         Width           =   1635
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SEQUENCIAL"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   210
         Left            =   3285
         TabIndex        =   72
         Top             =   60
         Width           =   960
      End
      Begin VB.Label txtCaixa 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   5340
         TabIndex        =   68
         Top             =   390
         Width           =   2310
      End
      Begin VB.Label txtOperador 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   5610
         TabIndex        =   67
         Top             =   90
         Width           =   1335
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Caixa:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   210
         Left            =   4800
         TabIndex        =   66
         Top             =   390
         Width           =   705
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Operador:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   210
         Left            =   4710
         TabIndex        =   64
         Top             =   75
         Width           =   825
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CODIGO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   210
         Left            =   1770
         TabIndex        =   38
         Top             =   60
         Width           =   600
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   "|F12| - Codigo"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   240
         Left            =   8400
         TabIndex        =   37
         Top             =   60
         Width           =   1470
      End
      Begin VB.Label tipodocumento 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ORÇAMENTO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   285
         Left            =   60
         TabIndex        =   36
         Top             =   60
         Width           =   1590
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   178
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   210
         Index           =   1
         Left            =   60
         TabIndex        =   35
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame fraVendedores 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Vendedor"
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
      Height          =   615
      Left            =   255
      TabIndex        =   20
      Top             =   1320
      Width           =   3645
      Begin VB.TextBox Txtfields 
         Appearance      =   0  'Flat
         CausesValidation=   0   'False
         DataField       =   "codvendedor"
         DataSource      =   "datPrimaryRs"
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
         Left            =   135
         TabIndex        =   1
         Top             =   210
         Width           =   450
      End
      Begin MSDataListLib.DataCombo dbcombo3 
         Bindings        =   "Orcamento.frx":BA39
         DataField       =   "vendedor"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   615
         TabIndex        =   2
         Top             =   225
         Width           =   2970
         _ExtentX        =   5239
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         ListField       =   "nome"
         BoundColumn     =   "nome"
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
   End
   Begin VB.Frame fraClientes 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cliente - |F10| - Cartão Fidelidade - | F1|"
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
      Height          =   615
      Left            =   3945
      TabIndex        =   21
      Top             =   1320
      Width           =   4605
      Begin VB.TextBox Txtfields 
         Appearance      =   0  'Flat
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
         Left            =   45
         TabIndex        =   3
         Top             =   225
         Width           =   780
      End
      Begin VB.TextBox dbcombo1 
         Appearance      =   0  'Flat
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
         Left            =   840
         TabIndex        =   4
         Top             =   225
         Width           =   3705
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00E3FEFF&
      Height          =   480
      Left            =   1065
      TabIndex        =   95
      Top             =   4380
      Width           =   4890
      Begin VB.Label lblDisponivel 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   4065
         TabIndex        =   101
         Top             =   180
         Width           =   750
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Disponível:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   3120
         TabIndex        =   100
         Top             =   210
         Width           =   1170
      End
      Begin VB.Label lblReserva 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   2250
         TabIndex        =   99
         Top             =   180
         Width           =   840
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Reserva:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   1470
         TabIndex        =   98
         Top             =   210
         Width           =   990
      End
      Begin VB.Label lblFisico 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   660
         TabIndex        =   97
         Top             =   180
         Width           =   795
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Físico:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   45
         TabIndex        =   96
         Top             =   210
         Width           =   990
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00C0FFFF&
      ForeColor       =   &H00FFFFFF&
      Height          =   480
      Left            =   255
      TabIndex        =   102
      Top             =   4380
      Width           =   810
      Begin VB.Label Label29 
         BackStyle       =   0  'Transparent
         Caption         =   "Estoque"
         ForeColor       =   &H00000000&
         Height          =   225
         Left            =   60
         TabIndex        =   103
         Top             =   210
         Width           =   1305
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00E3FEFF&
      Height          =   480
      Left            =   5955
      TabIndex        =   106
      Top             =   4380
      Width           =   5865
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Tot. Itens:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   45
         TabIndex        =   112
         Top             =   210
         Width           =   990
      End
      Begin VB.Label txtTotalItens 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   885
         TabIndex        =   111
         Top             =   180
         Width           =   855
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "Tot. Itens Distintos:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   1755
         TabIndex        =   110
         Top             =   210
         Width           =   1650
      End
      Begin VB.Label txtTotalItensDistintos 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   3390
         TabIndex        =   109
         Top             =   180
         Width           =   870
      End
      Begin VB.Label label111 
         BackStyle       =   0  'Transparent
         Caption         =   "Qt Total:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   4260
         TabIndex        =   108
         Top             =   210
         Width           =   1170
      End
      Begin VB.Label txtQtTotal 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   4965
         TabIndex        =   107
         Top             =   180
         Width           =   855
      End
   End
   Begin VB.Frame fraFormaPG 
      BackColor       =   &H00E0E0E0&
      BorderStyle     =   0  'None
      Height          =   2790
      Left            =   210
      TabIndex        =   22
      Top             =   4710
      Width           =   6900
      Begin MSDataGridLib.DataGrid dbgrid3 
         Bindings        =   "Orcamento.frx":BA4D
         Height          =   855
         Left            =   30
         TabIndex        =   25
         Top             =   390
         Width           =   6810
         _ExtentX        =   12012
         _ExtentY        =   1508
         _Version        =   393216
         AllowUpdate     =   -1  'True
         Appearance      =   0
         BackColor       =   14941951
         HeadLines       =   1
         RowHeight       =   17
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
               ColumnWidth     =   599,811
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   3030,236
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   824,882
            EndProperty
            BeginProperty Column03 
            EndProperty
         EndProperty
      End
      Begin MSMask.MaskEdBox MaskEdBox3 
         DataField       =   "data"
         DataSource      =   "data7"
         Height          =   240
         Left            =   1335
         TabIndex        =   23
         Top             =   1515
         Visible         =   0   'False
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   423
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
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
         Bindings        =   "Orcamento.frx":BA61
         Height          =   1125
         Left            =   30
         TabIndex        =   24
         Top             =   1500
         Width           =   4110
         _ExtentX        =   7250
         _ExtentY        =   1984
         _Version        =   393216
         Appearance      =   0
         BackColor       =   14941951
         HeadLines       =   1
         RowHeight       =   17
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
               ColumnWidth     =   374,74
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1739,906
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1365,165
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton Command8 
         Caption         =   "| F7 | Lista"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   30
         TabIndex        =   28
         Top             =   150
         Width           =   1110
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
         Height          =   645
         Left            =   5460
         Picture         =   "Orcamento.frx":BA75
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   1260
         Width           =   1395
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
         Height          =   645
         Left            =   4155
         Picture         =   "Orcamento.frx":BB77
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   1260
         Width           =   1305
      End
      Begin MSAdodcLib.Adodc data10 
         Height          =   330
         Left            =   4560
         Top             =   930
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
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         Height          =   840
         Left            =   4140
         TabIndex        =   74
         Top             =   1800
         Width           =   2745
         Begin MSMask.MaskEdBox vlinformado 
            Height          =   300
            Left            =   45
            TabIndex        =   75
            Top             =   495
            Width           =   1245
            _ExtentX        =   2196
            _ExtentY        =   529
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox vlAreceber 
            Height          =   300
            Left            =   1380
            TabIndex        =   76
            Top             =   495
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "A Receber"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   1380
            TabIndex        =   78
            Top             =   195
            Width           =   1230
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Informado"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   45
            TabIndex        =   77
            Top             =   195
            Width           =   1260
         End
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Descrição das Parcelas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   30
         TabIndex        =   29
         Top             =   1245
         Width           =   4110
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Forma de Pagamento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   30
         TabIndex        =   30
         Top             =   150
         Width           =   6810
      End
   End
   Begin VB.TextBox Txtfields 
      Alignment       =   2  'Center
      BackColor       =   &H0000FFFF&
      DataField       =   "codigo"
      DataSource      =   "datPrimaryrs"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   0
      Left            =   1605
      TabIndex        =   54
      Top             =   2505
      Visible         =   0   'False
      Width           =   1185
   End
   Begin MSMask.MaskEdBox mskFracao 
      DataField       =   "FRACAO"
      DataSource      =   "datPrimaryrs"
      Height          =   375
      Left            =   10890
      TabIndex        =   126
      Top             =   5940
      Width           =   915
      _ExtentX        =   1614
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdLimparDesconto 
      Caption         =   "Limpar Desconto Item"
      BeginProperty Font 
         Name            =   "Small Fonts"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   645
      Left            =   5895
      TabIndex        =   131
      Top             =   5700
      Width           =   1620
   End
   Begin MSMask.MaskEdBox MaskEdBox4 
      DataField       =   "percdesc"
      DataSource      =   "datPrimaryrs"
      Height          =   375
      Left            =   0
      TabIndex        =   149
      Top             =   240
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;(#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.Label Label32 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "|F6| % Desc."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   0
      TabIndex        =   152
      Top             =   0
      Width           =   1155
   End
   Begin VB.Label Label31 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "|F6| % Desc."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   0
      TabIndex        =   150
      Top             =   0
      Width           =   1155
   End
   Begin VB.Shape shBarraSub 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      Height          =   405
      Left            =   0
      Top             =   8580
      Width           =   11940
   End
   Begin VB.Label Label23 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "(-)Fração"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   10890
      TabIndex        =   127
      Top             =   5685
      Width           =   915
   End
   Begin VB.Label Label24 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "|F12| - Ler Codigo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   240
      Left            =   9180
      TabIndex        =   118
      Top             =   255
      Width           =   1650
   End
   Begin VB.Label Label21 
      Caption         =   "/"
      Height          =   435
      Left            =   0
      TabIndex        =   114
      Top             =   0
      Width           =   375
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Operador"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   210
      Left            =   0
      TabIndex        =   65
      Top             =   0
      Width           =   780
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "|F6| % Desc."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   8670
      TabIndex        =   12
      Top             =   5700
      Width           =   1155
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
      Left            =   8280
      TabIndex        =   19
      Top             =   4530
      Width           =   1920
   End
   Begin VB.Label ROTULOTOTAL 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Total Devolvido"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8670
      TabIndex        =   18
      Top             =   5160
      Visible         =   0   'False
      Width           =   1605
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Total Bruto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10245
      TabIndex        =   15
      Top             =   5160
      Width           =   1560
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Vlr. Desc"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9825
      TabIndex        =   13
      Top             =   5700
      Width           =   1080
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "TOTAL GERAL"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   7590
      TabIndex        =   10
      Top             =   6315
      Width           =   4215
   End
   Begin VB.Image LOGOCOTACAO 
      Height          =   3525
      Left            =   255
      Stretch         =   -1  'True
      Top             =   4650
      Visible         =   0   'False
      Width           =   7320
   End
End
Attribute VB_Name = "Orcamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bConsultandoNota As Boolean
Public bProcessandoNovo As Boolean
Public bVendaOutrasOperacoes As Boolean
Public nCodigoOrcamentoConsultar As Double
Public bAlterarFormaDePagamento As Boolean
Public cCartaoDinnamuS As New CartaoDinnamuS.CartaoFidelidade
Public nValorResgateCartao As Currency
Public cRetornoCartaoFidelidade As New Collection
Public clDadosOpcaoEscolhida As New Collection
Public nValorDinheiro As Currency
Public nValorTroco As Currency
Private nSequenciaNotaEdicao As String
Private bLocalizarPeloCodigo  As Boolean
Private nIndiceSequenciamentoPadrao As Double
Private nDescNotaAutorizadoNota As Currency
Public bAnulaVerificacaoDeNotaConcorrente  As Boolean
Private bVerificacaoDeVendedor  As Boolean
Private bVerificacaoDeNotaImpressa  As Boolean
Private bAutorizadoUltrapassarLimiteItensVendidos As Boolean
Public dDaoDinnamus As New DAO_DinnamuS.conexao
Public nOperacaoCaucao As Integer
Public nValorRecompra As Currency
Public nValorResgate As Currency
Public nValorRenovacao As Currency
Public pProdutoSelecionado As New Produto
Public cIdDigital As String
Public cCodigoCartao As String
Public dDataComissao As Date
Public bVendaCondicionalEmEdicao As Boolean
Public CNOME
Public nFilialVenda As Integer
Public bProcessandoVenda As Boolean
Private saidagrade As Integer
Public bPodeLiberarVendaAcimaDoLimite As Boolean
Public nCodigoClienteVendaLiberada As Double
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
Private bAnulaTeclaESC As Boolean
Public bOrcamentoCondicional As Boolean
Private cc_ControleConcorrencia As New FUNCOES_EXTRAS.Ctrl_Concorrencia
Private bCancelarEdicaoGridOrcamento As Boolean
Private bCancelarEdicaoGridOrcamentoDesconto As Boolean


Public Sub modela_tela()
On Error GoTo Erro
        DoEvents
        If gradedevolver.Visible = True Then
            ItensADevolver.Refresh
            If ItensADevolver.Recordset.RecordCount > 0 Then
                Exit Sub
            End If
        End If
        
        For i = 0 To dbgrid1.Columns.Count - 1
            If UCase(dbgrid1.Columns(i).DataField) = "ESTOQUEOK" Then
              dbgrid1.Columns(i).Visible = False
            End If
        Next
        
        Txtfields(5).Visible = False
        MaskEdBox1.Visible = False
        MaskEdBox2.Visible = False
        Cotacao.Visible = False
        dbgrid1.Visible = False
        'fraClientes.Visible = False
        fraVendedores.Visible = False
        fraFormaPG.Visible = False
        
        gradedevolver.Height = 1220
        gradedevolver.Visible = False
 
        totalbruto2.Visible = False
        ROTULOTOTAL.Visible = False
        totalbruto2 = 0
        dbgrid1.Top = 1905
        dbgrid1.Height = 2580
        If IIf(IsNull(Form1.lojaAtual.Recordset!Biometria), False, Form1.lojaAtual.Recordset!Biometria) = True Then
           cmdBiometria.Visible = True
        Else
           cmdBiometria.Visible = False
        End If
        'shBarraD.Left = Me.Width - shBarraD.Width
        'shBarraD.Height = Me.Height - fraTop.Height
        'shBarraE.Height = Me.Height - fraTop.Height
        'shBarraSub.Top = Me.Height - shBarraSub.Height
        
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
        
        cmdLimparDesconto.Visible = IIf(IsNull(Form1.lojaAtual.Recordset!ativarlimpezadesconto), False, Form1.lojaAtual.Recordset!ativarlimpezadesconto)
                
        If tipodocumento = "Orçamento" Then
            Txtfields(5).Visible = True
            Txtfields(1).Visible = False
            Txtfields(4).Visible = False
            cmdUnificacao.Visible = True
            pagamentos.Visible = True
            MaskEdBox3.Visible = True
            estorno.Visible = True
            reimprimir.Visible = True
            btVendedor.Visible = True
            cmdVendaCondicional.Visible = True
            cmdTroca.Visible = True
            If IIf(IsNull(Form1.lojaAtual.Recordset!ativarencomenda), False, Form1.lojaAtual.Recordset!ativarencomenda) Then
                cmdEncomendas.Visible = True
                dbgrid1.Columns("Encomenda[Alt+F10]").Visible = True
            Else
                cmdEncomendas.Visible = False
                dbgrid1.Columns("Encomenda[Alt+F10]").Visible = False
            End If
            fraLocalizarCliente.Visible = True
        ElseIf tipodocumento = "Cotação" Then
            Label9.Visible = False
            Label10.Visible = False
            vlinformado.Visible = False
            vlAreceber.Visible = False
            Text2.Visible = False
            cmdAbrirGaveta.Visible = False
            Txtfields(1).Visible = False
            Txtfields(4).Visible = False
            Command61.Visible = False
            Command67.Visible = False
            fraEntrega.Visible = False
            cmdTroca.Visible = True
            If Not Form1.lojaAtual.Recordset!exibirclientescotacao Then
                fraClientes.Visible = True
                fraLocalizarCliente.Visible = True
            End If
            If Not Form1.lojaAtual.Recordset!possibilitaalteracaocotacao Then
                Cotacao.Visible = False
                Label8.Visible = False
            End If
            If Form1.lojaAtual.Recordset!descontomaximo = 0 Then
           '     dbgrid1.Columns(6).Locked = True
           '     dbgrid1.Columns(7).Locked = True
            End If
            If Not IIf(IsNull(Form1.lojaAtual.Recordset!formadepagamentocotacao), False, Form1.lojaAtual.Recordset!formadepagamentocotacao) Then
               fraFormaPG.Visible = False
            End If
        
            If IIf(IsNull(Form1.lojaAtual.Recordset!ConsultaVendasCotacao), False, Form1.lojaAtual.Recordset!ConsultaVendasCotacao) Then
               Command67.Visible = True
               Command67.Caption = "Con&sulta"
            End If
        
            If Not IsNull(Form1.lojaAtual.Recordset!caminhologo) Then
               If Len(Trim(Form1.lojaAtual.Recordset!caminhologo)) > 0 Then
                  LOGOCOTACAO.Visible = True
                  LOGOCOTACAO.Picture = LoadPicture(Form1.lojaAtual.Recordset!caminhologo)
               End If
            End If
        
        ElseIf tipodocumento = "Venda" Then
                cmdVendaCondicional.Visible = True
                Txtfields(5).Visible = True
                Txtfields(1).Visible = False
                pagamentos.Visible = True
                MaskEdBox3.Visible = True
                estorno.Visible = True
                reimprimir.Visible = True
                cmdTroca.Visible = False
                cmdUnificacao.Visible = True
                btVendedor.Visible = True
                If ControleTEF = "S" Then
                    admTEF.Visible = True
                End If
                fraLocalizarCliente.Visible = True
        End If
        fraEntrega.Refresh
        fraTabelaDePreco.Visible = True
        
        If bVendaOutrasOperacoes Then
            fraFormaPG.Visible = False
            frameOutrasOp.Visible = True
            InicializarUI_dbgCFOP
            tipodocumento = "OUTRAS OP"
            pagamentos.Visible = False
            Command61.Visible = False
            Command67.Visible = False
            cmdTroca.Visible = False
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
    data3.Refresh

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub chkEstoqueVisivel_Click()
If chkEstoqueVisivel.Value = 1 Then
  ExibirConsultaDeProduto (True)
Else
  ExibirConsultaDeProduto (False)
End If
End Sub
Sub ExibirConsultaDeProduto(bVisivel As Boolean)
    DBGRID5.Visible = bVisivel
    Text1.Visible = bVisivel
    gradedeprodutos.Visible = bVisivel
End Sub

Private Sub chkReservado_Click()

End Sub

Private Sub cmdAbrirGaveta_Click()
On errror GoTo kdjsakjk

'If VerificaAcesso("AbrirGaveta") = 1 Then
    troconota.vTipoDocumento = tipodocumento
    troconota.AcionaGavetaDinheiro
    
'Else
'    MsgBox "Usuário não autorizado a realizar esta operação", vbExclamation
'End If

Exit Sub
kdjsakjk:
MsgBox Err.Description

End Sub

Public Sub NovoRegistro()
On Error GoTo Erro



 
'    With data1.Recordset
'         If .RecordCount > 0 Then
'             .MoveFirst
''             While Not .EOF
'                       If Not IsNull(!codprod) Then If MsgBox("Existem itens neste orçamento. Você realmente deseja inserir um registro NOVO ?", vbInformation + vbYesNo, "Novo Orçamento/Venda/Cotação ") = vbNo Then Exit Sub
'                       .MoveNext
'            Wend
'         End If
'    End With
    
    bAlterarFormaDePagamento = False
    cmdDelete.Enabled = True
    dbgrid1.AllowUpdate = True
    bCancelarEdicaoGridOrcamento = False
    bCancelarEdicaoGridOrcamentoDesconto = False
    'bloquearLiberarGridItens False
    bAutorizadoUltrapassarLimiteItensVendidos = False
    nDescNotaAutorizadoNota = 0
    If bSituacaoTransacaoTef = 2 Then
        MsgBox "Não é possivel incluir uma venda nova neste modo " & vbCrLf & vbCrLf & "(TROCA DE FORMA DE PAGAMENTO CUPOM-TEF)." & vbCrLf & vbCrLf & "CANCELE A VENDA. !!!!", vbExclamation
        dbgrid3.SetFocus
        SendKeys "{END}"
        Exit Sub
    End If

    If Form1.lojaAtual.Recordset!ConfirmaLimpar And vEfetivandoVenda = False Then
        If datPrimaryRs.Recordset.RecordCount > 0 Then
            adoConsultas.RecordSource = "Select SUM(preco)as Preco from itensorc where codigo=" & datPrimaryRs.Recordset!Codigo
            adoConsultas.Refresh
            If adoConsultas.Recordset!Preco > 0 Then
                If tipodocumento = "Orçamento" Then
                    If MsgBox("O " & tipodocumento & " esta aberto e possui itens registrados." & vbCrLf & "VOCÊ DESEJA LIMPAR A TELA ?", vbQuestion + vbYesNo, "Dinnamus Automação") = vbNo Then
                        Exit Sub
                    End If
                ElseIf tipodocumento = "Cotação" Or tipodocumento = "Venda" Then
                    If MsgBox("A " & tipodocumento & " esta aberta e possui itens registrados." & vbCrLf & "VOCÊ DESEJA LIMPAR A TELA ?", vbQuestion + vbYesNo, "Dinnamus Automação") = vbNo Then
                        Exit Sub
                    End If
                End If
            End If
        End If
    End If
    If IIf(IsNull(Form1.lojaAtual.Recordset!ReservaDeCotacaoAutomatica), False, Form1.lojaAtual.Recordset!ReservaDeCotacaoAutomatica) Then
       cmdReservar.Caption = "RESERVADO"
    Else
       cmdReservar.Caption = "Reservar"
    End If
    Bloq_Desbloq_InterfaceCondicional True
    Bloq_Desbloq_InterfaceEncomenda True
    bOrcamentoCondicional = False
    bPodeLiberarVendaAcimaDoLimite = False
    nCodigoClienteVendaLiberada = 0
'    DBGRID5.Visible = False
    'gradedeprodutos.Visible = False
    'Text1.Visible = False
    ColocarFormEmModoConsulta True
    Me.Enabled = True
    modela_tela
    nConcomitante = 0
    bNaoImprimirCupom = True
    bSituacaoTransacaoTef = 0
    BloqueiaCampos (True)
    cCodigoCartao = ""
    dbgrid4.Visible = False
    dbgrid1.Visible = True
    If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
       datPrimaryRs.Recordset.UpdateBatch adAffectAllChapters
       datPrimaryRs.Recordset.MoveNext
    End If
    List1 = "" ' Reseta opcoes da troca
    If gradedevolver.Visible Then
       cmdTroca_Click
    End If
    'Dim nNovoCodigoVenda As double
    'nNovoCodigoVenda = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "dadosorc")
    cc_ControleConcorrencia.Concorrencia_LiberarNota
    
    With datPrimaryRs.Recordset
         DoEvents
         datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
         datPrimaryRs.Refresh
         .AddNew
         !Codigo = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "dadosorc")
         Txtfields(5) = !Codigo
         !Feito = "N"
         !Data = date
         !Hora = Str(Time)
         !codMov = "2"
         If cmdReservar.Caption = "RESERVADO" Then
           !recebido = "N"
         End If
         !loja = Form1.lojaAtual.Recordset!Codigo
         !nomemov = "Saída por Venda"
         !tipomov = "S"
         cNomeCliente = ""
        
        nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
        If IsNull(nClientePadrao) = False And nClientePadrao > 0 Then
            cNomeCliente = RetornaNomeCliente(nClientePadrao)
            !CodCliente = IIf(nClientePadrao = 0, 0, nClientePadrao)
            Txtfields(2) = IIf(nClientePadrao = 0, 0, nClientePadrao)
            !cliente = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
            dbcombo1 = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
        Else
            !CodCliente = 0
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
    nValorDinheiro = 0
    nValorTroco = 0
    datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Txtfields(5))
    datPrimaryRs.Refresh
    If Not cc_ControleConcorrencia.Concorrencia_BloquearNota(Txtfields(0)) Then
       MsgBox "Não foi possível realizar o acesso exclusivo a nota", vbInformation
       Unload Me
       Exit Sub
    End If
    
    SetarClienteCartao New Collection
    
    data1.RecordSource = "select * from Itensorc where codigo=" & Val(Txtfields(0)) & " ORDER BY IDUNICO"
    data1.Refresh
    ItensADevolver.RecordSource = "select * from ITENSDEVOLVIDOS where codigo=" & Val(Txtfields(0)) & " ORDER BY IDUNICO"
    ItensADevolver.Refresh
    DefineTabelaPrecoPadrao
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
    bProcessandoVenda = False
    vControleImpressao = False
    AtualizaGradeDevolver = 0
    totalmov = 0
    totalbruto = 0
    totalbruto2 = 0
    txtDescAtacado = 0
    bVendaCondicionalEmEdicao = False
Exit Sub
Erro:
MsgBox Err.Description & " - Nova Venda"

 
End Sub
Sub ClientePadrao()
On Error GoTo skdjskds
With datPrimaryRs.Recordset
        nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
        If IsNull(nClientePadrao) = False And nClientePadrao > 0 Then
            cNomeCliente = RetornaNomeCliente(nClientePadrao)
            !CodCliente = IIf(nClientePadrao = 0, 0, nClientePadrao)
            Txtfields(2) = IIf(nClientePadrao = 0, 0, nClientePadrao)
            !cliente = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
            dbcombo1 = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
        Else
            !CodCliente = 0
            Txtfields(2) = 0
            !cliente = "** Consumidor **"
            dbcombo1 = "** Consumidor **"
        End If
End With
Exit Sub
skdjskds:
MsgBox Err.Description
Resume Next

End Sub


Private Sub chaveidprod_Change()
On Error GoTo erkjek
                If data10.Recordset.AbsolutePosition > 0 Then
                    If IsNull(ncodgardeproduto) = True Or Val(ncodgardeproduto) <= 0 Then
                        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & data10.Recordset!ChaveUnica & " AND itensgradeproduto.loja=" & RetornaCodigoLojaMatriz()
                        tabeladegrades.Refresh
                    Else
                        tabeladegrades.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.CHAVEUNICA=" & ncodgardeproduto & " AND itensgradeproduto.loja=" & RetornaCodigoLojaMatriz()
                        tabeladegrades.Refresh
                    End If
                    AjustaGrid
                    gradedeprodutos.Refresh
                End If
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub



Private Sub cmdAdd_Click()
If bProcessandoNovo Then Exit Sub

bProcessandoNovo = True

NovoRegistro

Debug.Print bProcessandoNovo

bProcessandoNovo = False

End Sub

Private Sub cmdAddCliente_Click()
     naofaz = "S"
     cadclientes.Show 1
End Sub

Private Sub cmdAlterarItemVDACondicional_Click()
On Error GoTo dkjsdkjs
If data1.Recordset.AbsolutePosition > 0 Then
    Dim bRetorno As Boolean
    Dim nQtBaixar As Currency
    Dim cQuantidade As String
    cQuantidade = InputBox("Digite a nova QUANTIDADE:" & vbCrLf & vbCrLf & "ATENÇÃO: O valor 0(zero) exclui o item", "Alterar Quantidade do Item <<" & data1.Recordset!descricao & ">>")
    If IsNumeric(cQuantidade) Then
       If CCur(cQuantidade) <> data1.Recordset!Quantidade Then
            AbrirConexaoUniversal
            
            bRetorno = VendaCondicional_AlteraQT_Item_ACAO(data1.Recordset!Idunico, data1.Recordset!codprod, data1.Recordset!Quantidade, _
                         Abs(cQuantidade), Form1.lojaAtual.Recordset!Codigo, nFilialVenda)
            FechaConexaoUniversal bRetorno
            If bRetorno Then
               data1.Refresh
               dbgrid1_KeyUp 13, 0
               If cQuantidade = "0" Then
                  MsgBox "Item excluido com sucesso !!!", vbInformation, Me.Caption
               Else
                  MsgBox "Quantidade do item alterada com sucesso!!!!", vbInformation, Me.Caption
               End If
            Else
               MsgBox "Não foi possível alterar a quantidade do item selecionado" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
            End If
       Else
          
          MsgBox "Você informou uma nova quantidade igual a que esta armazenada. " & vbCrLf & vbCrLf & "Operação não realizada", vbInformation, Me.Caption
       End If
    Else
       MsgBox "Informe uma quantidade válida !!!!", vbInformation, Me.Caption
    End If

End If


Exit Sub
dkjsdkjs:
MsgBox Err.Description

End Sub
 
Private Sub cmdApagarItensDevolvido_Click()
On Error GoTo skjsjksd

Dim nProximoRegistro As Double
 
nProximoRegistro = ExcluirItemGrid(ItensADevolver.Recordset, "itensdevolvidos")
ItensADevolver.Refresh
With ItensADevolver.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        If nProximoRegistro > 0 Then
           .Find ("idunico=" & nProximoRegistro)
        End If
     End If
End With
gradedevolver.SetFocus

SendKeys "{home}" + "{right}" + "{left}"


Exit Sub
skjsjksd:
MsgBox Err.Description
End Sub

Public Sub cmdBiometria_Click()
On Error GoTo sdkjskj
   cIdDigital = ""
   naofaz = "S"
   cCodigoCliente_Biometria = IIf(Len(Trim(Txtfields(2))) > 0, Txtfields(2), "")
   cNomeCliente_Biometria = IIf(Len(Trim(dbcombo1)) > 0, dbcombo1, "")
   cIdDigital_Biometria = ""
   frmBiometria.Show 1
   naofaz = "S"
   If Len(Trim(cIdDigital_Biometria)) <> "0" Then
      cIdDigital = cIdDigital_Biometria
      Txtfields(2) = cIdDigital_Biometria
      txtFields_LostFocus 2
   Else
      Txtfields(2) = "0"
      dbcombo1 = "** Consumidor **"
   End If
   dbgrid1.SetFocus

Exit Sub
sdkjskj:
MsgBox Err.Description

End Sub

Private Sub cmdCaucao_Click()
On Error GoTo dsjdskj
If Not IsNumeric(totalmov) Then Exit Sub
naofaz = "S"
If CCur(totalmov) < 0 Then
   frmCaucao.nValorRecompra = totalmov
   frmCaucao.Show 1
   OperacoesCaucao
Else
  codorc = ""
  ConsultaOrc.opcao = "Caucao"
  ConsultaOrc.Show 1
End If

Exit Sub

dsjdskj:
MsgBox Err.Description
End Sub
Sub OperacoesCaucao()
On Error GoTo skdjsdkj

   If nValorRecompra > 0 And nOperacaoCaucao = 1 Then
      
   End If




Exit Sub
skdjsdkj:
MsgBox Err.Description
End Sub
Function RegistroCaixa(nValor As Currency) As Boolean
On Error GoTo sdskjk

With data5.Recordset
     .AddNew

End With


Exit Function
sdskjk:
MsgBox Err.Description
End Function

Private Sub cmdDescAtacado_Click()
On Error GoTo skjdksj
 
 If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
    CalcularDescontoAtacado datPrimaryRs.Recordset.Fields("codigo").Value
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = ListarDescontoAtacado(datPrimaryRs.Recordset.Fields("codigo").Value, dDaoDinnamus.GetObjetoConexao)
    If rstTmp.RecordCount > 0 Then
        naofaz = "S"
        Set frmDescontoAtacadoDet.dbgItens.DataSource = ListarDescontoAtacado(datPrimaryRs.Recordset.Fields("codigo").Value, dDaoDinnamus.GetObjetoConexao)
        frmDescontoAtacadoDet.Show 1
        If StatusDescontoAtacado Then
            Dim DescontoAtacado As Currency
            
            DescontoAtacado = CalcularDescontoAtacado(datPrimaryRs.Recordset.Fields("codigo").Value)
            
            txtDescAtacado = DescontoAtacado
            
            'totalmov = CCur(totalmov) - DescontoAtacado
            
            CalcularValorNota
        End If

    End If
 End If
Exit Sub
skjdksj:
MsgBox Err.Description
End Sub

Function VerificarDescontoAtacado()
On Error GoTo skdjskjdk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = ListarDescontoAtacado(datPrimaryRs.Recordset.Fields("codigo").Value, dDaoDinnamus.GetObjetoConexao)
If rstTmp.RecordCount > 0 Then
    
   Dim bExibirMsg As Boolean
   
   Dim DescontoAtacado  As Currency
   DescontoAtacado = CalcularDescontoAtacado(datPrimaryRs.Recordset.Fields("codigo").Value)
   If DescontoAtacado <> CCur(txtDescAtacado.Text) Then
   '   bExibirMsg
   End If
            
   txtDescAtacado = DescontoAtacado
   
   CalcularValorNota
   If bExibirMsg Then
    SendKeys "{right}"
    If MsgBox("A venda alcançou o desconto de atacado. Deseja consultar ?", vbInformation + vbQuestion + vbYesNo) = vbYes Then
         Exit Function
    End If
   End If
   
End If

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function
Private Sub cmdEncomendas_Click()
On Error GoTo skdjskjk

naofaz = "S"
codorc = ""
ConsultaOrc.opcao = "EN"
ConsultaOrc.Show 1

If Len(Trim(codorc)) > 0 Then
    PreparaInterfaceEncomenda codorc
End If

Exit Sub

skdjskjk:
MsgBox Err.Description
End Sub

Private Sub cmdEntregarMercadoria_Click()
On Error GoTo DKFJDKJ



'If Not VerificarSituacaoVendaEntrega Then
'   MsgBox "Selecione uma venda para realizar esta operação", vbInformation
'   Cotacao.SetFocus
'   Exit Sub
'End If




Exit Sub
DKFJDKJ:
MsgBox Err.Description
End Sub


Private Sub cmdEntregarMercadoria_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then dcConferente_KeyPress 27
End Sub

Private Sub cmdLimparDesconto_Click()
On Error GoTo KJSKDJKS
With datPrimaryRs.Recordset
    If .AbsolutePosition > 0 Then
        If VerificaAcesso("LIMPARDESC", , , "Limpar Desconto dos Itens") = 1 Then
           If Not LimparDescontoItens(datPrimaryRs.Recordset!Codigo) Then
              MsgBox "Não foi possível limpar o Desconto", vbExclamation
           Else
              data1.Refresh
              With data1.Recordset
                   If .AbsolutePosition > 0 Then
                      .MoveFirst
                      While Not .EOF
                            dbgrid1_KeyUp 13, 0
                            .MoveNext
                      Wend
                      .MoveFirst
                   End If
              End With
              
              
           End If
        Else
            MsgBox cMensagemNaoAutorizado, vbExclamation, "Limpar Desconto"
        End If
    End If
    dbgrid1.SetFocus
End With


Exit Sub
KJSKDJKS:
MsgBox Err.Description
End Sub
Function LimparDescontoItens(nCodigoVenda As Double) As Boolean
On Error GoTo skdjsk

LimparDescontoItens = dDaoDinnamus.ExecutaSQL("update itensorc set descv=0,descp=0 where codigo=" & nCodigoVenda)

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Private Sub cmdLocalEntrega_Click()
On Error GoTo skdjsk

naofaz = "S"
frmLocalEntrega.nCodigoVenda = datPrimaryRs.Recordset.Fields("codigo").Value
Set frmLocalEntrega.dDao = dDaoDinnamus
Set frmLocalEntrega.rstDadosEntrega = datPrimaryRs.Recordset
frmLocalEntrega.Show 1

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdReservar_Click()
On Error GoTo kjksdj
SendKeys "{backspace}"
brMetodosDeNegocio.ConsultarProdutos RetornaCodigoLojaMatriz(), ".", IIf(fltControleEstoque.Value = 0, True, False), TABELAATIVA, , , , nFilialVenda

'If Form1.lojaAtual.Recordset!horasemreserva = 0 Then
'   If VerificaAcesso("ManterCotacaoReverva") = 0 Then
'      MsgBox "Usuario não autorizado a realizar esta operação", vbInformation, "Reserva de Cotação"
'      Exit Sub
'   End If
'End If

'VerificarReservadoItem (nUsuarioAutorizador)

Exit Sub
kjksdj:
MsgBox Err.Description

End Sub
Function VerificarReservadoItem(Optional nCodigoGerente As Integer) As Boolean
On Error GoTo kskdjskj
Dim bRetorno As Boolean

VerificarReservadoItem = True
Exit Function

Dim clRetornoReserva As Collection
Set clRetornoReserva = ReservarCotacao(Txtfields(0), IIf(cmdReservar.Caption = "Reservar", False, True), nCodigoGerente, IIf(fltControleEstoque.Value = 1, False, True))
If Not clRetornoReserva(1) Or Len(Trim(clRetornoReserva(2))) > 0 Then
   If clRetornoReserva(2) = "-1" Then
      MsgBox "Não foi possível realizar a operação requisitada", vbInformation
   Else
      MsgBox "Foi verificado que o(s) produto(s) abaixo : " & vbCrLf & vbCrLf & clRetornoReserva(2) & vbCrLf & vbCrLf & "Esta(ão) com ESTOQUE INDISPONÍVEL. ", vbInformation, "RESERVA DE COTAÇÃO "
   End If
Else
   If cmdReservar.Enabled Then
      cmdReservar.Caption = IIf(cmdReservar.Caption = "RESERVADO", "Reservar", "RESERVADO")
   End If
   datPrimaryRs.Recordset.UpdateBatch adAffectAllChapters
   datPrimaryRs.Recordset.MoveLast
   datPrimaryRs.Refresh
   bRetorno = True
End If


    
VerificarReservadoItem = bRetorno

Exit Function

kskdjskj:
MsgBox Err.Description
End Function
Private Sub cmdTroca_Click()
On Error GoTo dfkfdjk
        
If gradedevolver.Visible = True Then
   If ItensADevolver.Recordset.RecordCount > 0 Then
       If MsgBox("O processo de Troca Rápida foi iniciado. Voce deseja cancelar essa operação?", vbYesNo + vbInformation, "Itens a Devolver") = vbYes Then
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

   totalbruto2.Visible = False
   ROTULOTOTAL.Visible = False
   cmdApagarItensDevolvido.Visible = False
   totalbruto2 = 0
   totalmov = totalbruto
   Perdescnota_LostFocus
   DescNota_LostFocus
   dbgrid1.Top = 1905
   dbgrid1.Height = 2580
Else
   dbgrid1.Top = 3150
   dbgrid1.Height = 1300
   gradedevolver.Visible = True
   totalbruto2.Visible = True
   ROTULOTOTAL.Visible = True
   cmdApagarItensDevolvido.Visible = True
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

Private Sub cmdUnificacao_Click()
On Error Resume Next
        cmdAdd_Click
        naofaz = "S"
        frmNovaUnificacao.Show 1
        Txtfields(3).SetFocus

End Sub

Private Sub cmdVendaCondicional_Click()
naofaz = "S"
codorc = ""
ConsultaOrc.opcao = "Condicional"
ConsultaOrc.Show 1

If Len(Trim(codorc)) > 0 Then
   PreparaInterfaceVendaCondicional (codorc)
   bVendaCondicionalEmEdicao = True
End If

End Sub
Sub PreparaInterfaceEncomenda(nCodigoOrcamento As Double)
On Error GoTo dksjdks


datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & nCodigoOrcamento
datPrimaryRs.Refresh
 
Bloq_Desbloq_InterfaceEncomenda False
 
' dbgrid1_KeyUp 13, 0

CalcularValorNota


Exit Sub
dksjdks:
MsgBox Err.Description

End Sub
Sub Bloq_Desbloq_InterfaceEncomenda(bSituacao As Boolean)
On Error GoTo skdjskjdk

'For i = 0 To dbgrid1.Columns.Count - 1
'    If dbgrid1.Columns(i).DataField <> "preco" And dbgrid1.Columns(i).DataField <> "descv" And dbgrid1.Columns(i).DataField <> "descp" Then
'       dbgrid1.Columns(i).Locked = Not bSituacao
'    End If
'Next


dbgrid1.Refresh
dbgrid1.Columns(4).Locked = Not bSituacao
dbgrid1.Columns(12).Visible = Not bSituacao
dbgrid1.EditActive = bSituacao
fraVendedores.Enabled = bSituacao
fraClientes.Enabled = bSituacao
bCancelarEdicaoGridOrcamento = Not bSituacao

If bSituacao = True Then
   dbgrid1.Columns(7).Width = 734
   dbgrid1.Columns(8).Width = 780
   dbgrid1.Columns(9).Width = 1065
   dbgrid1.Columns(10).Width = 1000
Else
   dbgrid1.Columns(7).Width = 500
   dbgrid1.Columns(8).Width = 550
   dbgrid1.Columns(9).Width = 780
   dbgrid1.Columns(10).Width = 550
End If

dbgrid1.AllowUpdate = bSituacao
dbgrid1.AllowDelete = bSituacao
dbgrid1.AllowAddNew = bSituacao

'cmdAlterarItemVDACondicional.Visible = Not bSituacao

cmdDelete.Enabled = bSituacao
cmdTroca.Enabled = bSituacao
Command3.Enabled = bSituacao
mudartudo.Enabled = bSituacao
tabelaPrecoAtiva.Enabled = bSituacao

Exit Sub
skdjskjdk:
MsgBox Err.Description
Resume Next
End Sub


Sub PreparaInterfaceVendaCondicional(nCodigoOrcamentoCondicional As Double)
On Error GoTo dksjdks


datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & nCodigoOrcamentoCondicional
datPrimaryRs.Refresh
 
 
dbgrid1_KeyUp 13, 0

Bloq_Desbloq_InterfaceCondicional False


Exit Sub
dksjdks:
MsgBox Err.Description

End Sub
Sub Bloq_Desbloq_InterfaceCondicional(bSituacao As Boolean)
On Error GoTo skdjskjdk

'For i = 0 To dbgrid1.Columns.Count - 1
'    If dbgrid1.Columns(i).DataField <> "preco" And dbgrid1.Columns(i).DataField <> "descv" And dbgrid1.Columns(i).DataField <> "descp" Then
'       dbgrid1.Columns(i).Locked = Not bSituacao
'    End If
'Next


dbgrid1.Refresh
dbgrid1.Columns(4).Locked = True
dbgrid1.Columns(12).Visible = Not bSituacao

If bSituacao = True Then
   dbgrid1.Columns(7).Width = 734
   dbgrid1.Columns(8).Width = 780
   dbgrid1.Columns(9).Width = 1065
   dbgrid1.Columns(10).Width = 1000
Else
   dbgrid1.Columns(7).Width = 500
   dbgrid1.Columns(8).Width = 550
   dbgrid1.Columns(9).Width = 780
   dbgrid1.Columns(10).Width = 550
End If


dbgrid1.AllowDelete = bSituacao
cmdAlterarItemVDACondicional.Visible = Not bSituacao
cmdDelete.Enabled = bSituacao
cmdTroca.Enabled = bSituacao
Command3.Enabled = bSituacao
mudartudo.Enabled = bSituacao
tabelaPrecoAtiva.Enabled = bSituacao

Exit Sub
skdjskjdk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub codpg_GotFocus()
On Error GoTo kdjaskdjask
Me.KeyPreview = False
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
    If dbgrid1.Enabled Then
       dbgrid1.SetFocus
    End If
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

Private Sub codpg_LostFocus()
Me.KeyPreview = True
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
            If MsgBox("Você deseja cadastrar um novo cliente?", vbYesNo, "DinnamuS - Orçamento") = vbYes Then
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

Function ExcluiFormaPagamentoCondicional(nCodigoVendaCond As Double, nLoja As Integer, cContaCondicional As String, nIdPagtoorc As Double, cControlePagtoorc As String) As Boolean
On Error GoTo sdkjskdsj

Dim bRetornoAcao As Boolean

AbrirConexaoUniversal

bRetornoAcao = Atendimento_ExcluirFormaPagamento_Condicional_Acao(nCodigoVendaCond, nLoja, cContaCondicional, nIdPagtoorc, cControlePagtoorc)

FechaConexaoUniversal bRetornoAcao

ExcluiFormaPagamentoCondicional = bRetornoAcao

Exit Function

sdkjskdsj:
MsgBox Err.Description


End Function

Function Atendimento_ExcluirFormaPagamento_Condicional_Acao(nCodigoVendaCond As Double, nLoja As Integer, cContaCondicional As String, nIdPagtoorc As Double, cControlePagtoorc As String) As Boolean
On Error GoTo skfjskdjsk

If Not Atendimento_ExcluirCaixa(nCodigoVendaCond, nLoja, , cContaCondicional) Then Exit Function

If Not Atendimento_Excluir_PagtoOrc(nIdPagtoorc, cControlePagtoorc, CStr(nCodigoVendaCond)) Then Exit Function

Atendimento_ExcluirFormaPagamento_Condicional_Acao = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirFormaPagamento_Condicional_Acao", vbInformation


End Function
Private Sub Command2_Click()
On Error GoTo sjksjkd
   
    If data5.Recordset.AbsolutePosition > 0 Then
        Dim cControleCXForma As String
        cControleCXForma = IIf(IsNull(data5.Recordset.Fields("controlecx")), "", data5.Recordset.Fields("controlecx"))
       If cControleCXForma <> "" Then
            If cControleCXForma <> vCodigoControleCX And data5.Recordset!destino <> "** CONDICIONAL **" Then
                
                If IIf(IsNull(data5.Recordset.Fields("destino")), "", data5.Recordset.Fields("destino")) <> "** ENCOMENDA **" Then
                   MsgBox "O registro de Pagamento pertence a outro movimento de caixa. Não é possível exclui-lo", vbExclamation
                   Exit Sub
                End If
            End If
       End If
       If bOrcamentoCondicional Then
          If Not IsNull(data5.Recordset!controleCx) Then
             If data5.Recordset!destino = "** CONDICIONAL **" Then
                If MsgBox("Confirma a exclusão da forma de pagamento ** CONDICIONAL ** ?", vbInformation + vbYesNo, "Operação Exclusão") = vbYes Then
                   If Not ExcluiFormaPagamentoCondicional(datPrimaryRs.Recordset!Codigo, Form1.lojaAtual.Recordset!Codigo, data5.Recordset!Forma, data5.Recordset!Idunico, data5.Recordset.Fields("controle").Value) Then
                      MsgBox "Não foi possível realizar esta operação" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "Exclusão de Forma de Pagamento"
                   Else
                      data5.Refresh
                      data7.Refresh
                      Exit Sub
                   End If
                End If
            Else
                If vCodigoControleCX <> data5.Recordset.Fields("controlecx").Value Then
                    MsgBox "Não é possível excluir um recebimento de caixa ja encerrado", vbInformation, "Venda Condicional - Operação não realizada"
                    Exit Sub
                End If
            End If
            
          End If
        End If
        
        With data7.Recordset
            If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                If !controle = data5.Recordset!controle Then
                    If data7.Recordset!destino = "Cheques Recebidos" Then
                        ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where orc='" & Orcamento.Txtfields(0) & "-" & data5.Recordset!controle & "'"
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
        If data5.Recordset.RecordCount = 1 Then
            data5.Recordset.MoveFirst
        End If
        
        If data5.Recordset.RecordCount > 0 Then
            data5.Recordset.Delete
        End If
        
        If data5.Recordset.RecordCount > 0 Then
            data5.Recordset.MoveFirst
        End If
    End If

Exit Sub
sjksjkd:
MsgBox Err.Description

             
End Sub
Function ExcluirItemGrid(rstItens As ADODB.Recordset, cNomeTabela As String) As Double
On Error GoTo DKFJDKJ

Dim nProximoRegistro As Double
 
With rstItens
   If .AbsolutePosition > 0 Then
       nProximoRegistro = VerificarProximoRegistroDisponivel(!Codigo, !Idunico, cNomeTabela)
       If IsNumeric(!codprod) Then
          nRegistroAtual = .AbsolutePosition
          .MoveNext
          .MovePrevious
          .Delete
          
          If .RecordCount = 0 Then
               '.AddNew
               '!codigo = Val(txtFields(0))
               '.UpdateBatch adAffectAllChapters
               .MoveNext
          End If
       End If
   End If
End With

Atualiza_rstTabela

AtualizaSeq datPrimaryRs.Recordset!Codigo, cNomeTabela

ExcluirItemGrid = nProximoRegistro

Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function
Private Sub Atualiza_rstTabela()
On Error GoTo skidjskj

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
        If Not IsNull(datPrimaryRs.Recordset!Desconto) Then
           If IsNumeric(datPrimaryRs.Recordset!Desconto) Then
              nDescontoNota = datPrimaryRs.Recordset!Desconto
           End If
        End If
        totalmov = totalmov - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)) - nDescontoNota
    End If
End With

Exit Sub

skidjskj:
MsgBox Err.Description

End Sub
Private Sub Command3_Click2()
On Error GoTo skjsjksd

Dim nProximoRegistro As Double

If tipodocumento = "Venda" And nConcomitante = 0 Then
    ret = CancelarItem()
End If


With data1.Recordset
   If .AbsolutePosition > 0 Then
       nProximoRegistro = VerificarProximoRegistroDisponivel(!Codigo, !Idunico, "itensorc")
       If Len(!Idunico) > 0 Then
          nRegistroAtual = .AbsolutePosition
          .Delete
          data1.Refresh
          If .RecordCount = 0 Then
               .AddNew
               !Codigo = Val(Txtfields(0))
               .Update
               data1.Refresh
          End If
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
        If Not IsNull(datPrimaryRs.Recordset!Desconto) Then
           If IsNumeric(datPrimaryRs.Recordset!Desconto) Then
              nDescontoNota = datPrimaryRs.Recordset!Desconto
           End If
        End If
        totalmov = totalmov - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)) - nDescontoNota
    End If
End With

AtualizaSeq datPrimaryRs.Recordset!Codigo, "itensorc"

data1.Refresh

With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        If nProximoRegistro > 0 Then
           .Find ("idunico=" & nProximoRegistro)
        End If
     End If
End With
SendKeys "{home}" + "{right}" + "{left}"
Exit Sub
skjsjksd:
MsgBox Err.Description

End Sub

Private Function LimparDescontoELiberarGrid()
On Error GoTo skdjskj
    bCancelarEdicaoGridOrcamentoDesconto = False
    bloquearLiberarGridItens False
    DescNota = 0
    Perdescnota = 0
    nDescNotaAutorizadoNota = 0
    totalmov = (IIf(totalbruto = "", 0, totalbruto) - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2))) - DescNota - CalcularFracaoEAtualizar()
    
Exit Function
skdjskj:
MsgBox Err.Description
End Function
Private Sub Command3_Click()
On Error GoTo skjsjksd

Dim nProximoRegistro As Double

If bCancelarEdicaoGridOrcamentoDesconto Then
    If MsgBox("Para editar os itens da venda o desconto do total nota precisa ser zerado." & vbCrLf & vbCrLf & "DESEJA ZERAR O DESCONTO DO TOTAL DA NOTA? ", vbQuestion + vbYesNo + vbDefaultButton1) = vbYes Then
       LimparDescontoELiberarGrid
    Else
        Command3.SetFocus
        Exit Sub
    End If
    
End If

If tipodocumento = "Venda" And nConcomitante = 0 Then
    ret = CancelarItem()
End If

nProximoRegistro = ExcluirItemGrid(data1.Recordset, "itensorc")
data1.Refresh


With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        If nProximoRegistro > 0 Then
           .Find ("idunico=" & nProximoRegistro)
        End If
     End If
End With
dbgrid1.SetFocus
SendKeys "{home}" + "{right}" + "{left}"


Exit Sub
skjsjksd:
MsgBox Err.Description

End Sub




Private Sub Command4_Click()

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


Private Sub Command6_Click()
On Error GoTo Erro
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command7_Click()
End Sub

Private Sub Command61_Click()
On Error GoTo Erro
 If tipodocumento <> "Cotação" Then
 Dim rstTmpAbrirCx As New ADODB.Recordset
        
        Set rstTmpAbrirCx = dDaoDinnamus.GerarResultSet("select * from abrircaixa where controlecx='" & vCodigoControleCX & "' and tipooperacao='F'")
    
        If rstTmpAbrirCx.RecordCount > 0 Then
           MsgBox "O caixa atual esta fechado", vbInformation, "Caixa fechado"
           Limpa_Erros_Venda_Orcamento = False
           Exit Sub
        End If
     
        naofaz = "S"
        ConsultaCaixa.Show 1
        If Not bOrcamentoCondicional Then
           dbgrid1.SetFocus
        End If
 End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command67_Click()
On Error GoTo Erro
 If tipodocumento <> "Cotação" Then
         Dim rstTmpAbrirCx As New ADODB.Recordset
        
        Set rstTmpAbrirCx = dDaoDinnamus.GerarResultSet("select * from abrircaixa where controlecx='" & cControleCX & "' and tipooperacao='F'")
        
        If rstTmpAbrirCx.RecordCount > 0 Then
            MsgBox "O caixa atual foi fechado", vbInformation, "Caixa está fechado"
                    
         
            Exit Sub
        End If
 
        naofaz = "S"
        caixa.Show 1
        dbgrid1.SetFocus
 Else
    If Command67.Caption = "Con&sulta" And Len(Trim(Txtfields(3).Text)) > 0 And Len(Trim(dbcombo3.Text)) > 0 Then
        naofaz = "S"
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


Private Sub Command8_Click()
On Error GoTo Erro

If Len(Trim(totalmov)) > 0 Then
    If CCur(totalmov) <> 0 Then
        If dbcombo1 = "** Consumidor **" Then
           data11.RecordSource = "select * from [TiposdePagamentos] where  DESTINO IN ( 'Caixa','Cartao de Credito' ) AND (Bloqueado <> 1) OR (Bloqueado IS NULL OR Bloqueado IS NULL) AND LOJA=" & RetornaCodigoLojaMatriz()
            'data11.RecordSource = "SELECT * FROM TiposdePagamentos WHERE (loja = " & Form1.lojaAtual.Recordset!Codigo & ") AND (DESTINO = 'Caixa' OR DESTINO = 'A Receber & Crediario' OR " & _
            '"DESTINO = 'Cheques Recebidos' OR DESTINO = 'Cartao de Credito') AND (Bloqueado <> 1 OR Bloqueado IS NULL) AND (grupoforma = '1.1') ORDER BY grupoforma, Descricao"
        Else
            data11.RecordSource = "SELECT * FROM TiposdePagamentos WHERE (loja = " & RetornaCodigoLojaMatriz() & _
            ") AND DESTINO IN ('** NAO DEFINIDO **' ,'Caixa' ,'A Receber & Crediario' ,'Cheques Recebidos' ,'Cartao de Credito', '** CONDICIONAL **','** FATURADA **','** ENCOMENDA **') AND (Bloqueado <> 1 OR Bloqueado IS NULL) ORDER BY Descricao"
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

Private Sub cmdObs_Click()
On Error GoTo Erro
       If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
          
          If txtObs.BackColor = &HE0E0E0 Then
             txtObs.BackColor = &HFFFFFF
          Else
             txtObs.BackColor = &HE0E0E0
          End If
          
          txtObs.Locked = Not txtObs.Locked
         
          
          If Not txtObs.Locked Then
             txtObs.SetFocus
             txtObs.SelStart = Len(txtObs)
          Else
             datPrimaryRs.Recordset.Update
             datPrimaryRs.Recordset.MoveLast
          End If
          
       End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next

End Sub

Private Function Persistir_DatPrimaryRS(Optional bNaoRecalculaTotalBruto As Boolean) As Boolean
On Error GoTo kjkfjdk

With datPrimaryRs.Recordset
    If .AbsolutePosition > 0 Then
       If Not bNaoRecalculaTotalBruto Then
          !totalbruto = ObterValorBruto(datPrimaryRs.Recordset!Codigo)
       End If
       .UpdateBatch adAffectCurrent
       .MoveLast
    End If
End With
Persistir_DatPrimaryRS = True
Exit Function
kjkfjdk:
MsgBox Err.Description
Resume Next
End Function

Private Sub Cotacao_GotFocus()
If Cotacao.Locked Then txtSequencia.SetFocus
End Sub
Function ColocarOrcModoConsultar()
On Error GoTo kjdksjk
BloqueiaCampos False
cmdUpdate.Enabled = False
cmdClose.Enabled = True
dbgrid1.AllowUpdate = False
cmdDelete.Enabled = False
dbgrid1.Enabled = True
Cotacao.Enabled = False
txtSequencia.Enabled = False
txtIndiceSequenciamento.Enabled = False
cmdReservar.Enabled = False
Command5.Enabled = False
Command2.Enabled = False
cmdOBS.Enabled = False
cmdLocalEntrega.Enabled = False
cmdLimparDesconto.Enabled = False
DescNota.Enabled = False
Perdescnota.Enabled = False
txtSequencia.Enabled = False
Txtfields(5).Enabled = False
dbgrid1_KeyUp 13, 0
Exit Function
kjdksjk:
MsgBox Err.Description

End Function
Private Sub Cotacao_KeyPress(KeyAscii As Integer)
On Error GoTo errork

nUsuarioAutorizador = 0
Dim bConferente As Boolean
Dim nCodigoVendaAtual As Double
If KeyAscii = 13 Then
   If Not bAnulaVerificacaoDeNotaConcorrente Then
        If Not Persistir_DatPrimaryRS() Then
           MsgBox "Não foi possível persistir os dados do documento." & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
           Exit Sub
        End If
   End If
   If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
      nCodigoVendaAtual = datPrimaryRs.Recordset!Codigo
   End If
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
   datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Cotacao) & " And loja = " & Form1.lojaAtual.Recordset!Codigo
   datPrimaryRs.Refresh
   nConcomitante = 1
   With datPrimaryRs.Recordset
        If .RecordCount = 0 Then
           Cotacao = ""
           MsgBox "Cotação não Encontrada !!!!!"
           If nCodigoVendaAtual > 0 Then
              Cotacao = nCodigoVendaAtual
              bAnulaVerificacaoDeNotaConcorrente = True
              bVerificacaoDeVendedor = True
              Cotacao_KeyPress (13)
              Cotacao = ""
              Exit Sub
           End If
           
        Else
        
            If IIf(IsNull(!recebido), "N", !recebido) = "S" Or IIf(IsNull(!recebido), "N", !recebido) = "G" Then
               If IIf(IsNull(datPrimaryRs.Recordset!SetorEntrega_Resp), 0, datPrimaryRs.Recordset!SetorEntrega_Resp) > 0 Then
                  cmdEntregarMercadoria.Caption = "ENTREGUE"
               Else
                  cmdEntregarMercadoria.Caption = "Entregar"
               End If
               If nCodigoOrcamentoConsultar > 0 Then
                   ColocarOrcModoConsultar
                   Exit Sub
               Else
                   KeyAscii = 0
                   MsgBox "A Cotação ja foi RECEBIDA!!!!!", vbInformation, "DinnamuS - Vendas"
                   KeyAscii = 0
                   cmdadd.SetFocus
                   cmdAdd_Click
                   'AcionaTeclasDeFuncao vbKeyF9, 0, ""
                   Exit Sub
               End If
               
            Else
                If bConferente Then Exit Sub
            End If
        
           If Not bVerificacaoDeVendedor Then
                If Not IsNull(datPrimaryRs.Recordset!CODVENDEDOR) Then
                   If Len(Trim(datPrimaryRs.Recordset!CODVENDEDOR)) > 0 Then
                      If Not VerificarVendedor(datPrimaryRs.Recordset!CODVENDEDOR, datPrimaryRs.Recordset!Vendedor, Form1.lojaAtual.Recordset!Codigo) Then
                         Cotacao = nCodigoVendaAtual
                         bVerificacaoDeVendedor = True
                         bVerificacaoDeNotaImpressa = True
                         Cotacao_KeyPress (13)
                         Cotacao = ""
                         Exit Sub
                      End If
                   End If
                End If
           Else
                bVerificacaoDeVendedor = False
           End If
              
        'If tipodocumento = "Cotação" Then
             Dim bPodeEditarNota As Boolean
             If Not bVerificacaoDeNotaImpressa Then
                    If VerificarSePodeEditarNotaReimpressa_Cotacao() Then
                       'ColocarFormEmModoConsulta False
                    
                       ColocarFormEmModoConsulta True
                      ' With datPrimaryRs.Recordset
                      '      !ImpressoCotacao = 0
                      ' End With
                       Persistir_DatPrimaryRS
                       bPodeEditarNota = True
                    End If
             Else
                bVerificacaoDeNotaImpressa = False
                bPodeEditarNota = True
             End If
             
             If tipodocumento <> "Cotação" Then
                VerificarSeOCaixaPodeAlterarANota
             End If
             
             
         ' End If
              
        
           If Not bAnulaVerificacaoDeNotaConcorrente Then
                If Val(Txtfields(5)) <> Val(Trim(Cotacao)) Then
                    Dim cMensagemNotaBloqueada As String
                    cMensagemNotaBloqueada = cc_ControleConcorrencia.Concorrencia_VerificarNotaBloqueada(!Codigo)
                    If Len(Trim(cMensagemNotaBloqueada)) > 0 Then
                       MsgBox "Não foi possível obter acesso exclusivo a nota : [" & !Codigo & " ] " & vbCrLf & vbCrLf & cMensagemNotaBloqueada, vbExclamation
                       bAnulaVerificacaoDeNotaConcorrente = True
                       Cotacao = nCodigoVendaAtual
                       Cotacao_KeyPress (13)
                       Cotacao = ""
                       Exit Sub
                    End If
                    
                    If Not cc_ControleConcorrencia.Concorrencia_LiberarNota() Then
                       MsgBox "Não foi possível liberar a nota atual", vbInformation
                       Unload Me
                       Exit Sub
                    End If
                    
                    If Not cc_ControleConcorrencia.Concorrencia_BloquearNota(!Codigo) Then
                       MsgBox "Não foi possível liberar a nota atual" & vbCrLf & vbCrLf & cc_ControleConcorrencia.Concorrencia_VerificarNotaBloqueada(!Codigo), vbInformation
                    End If
                End If
            Else
                bAnulaVerificacaoDeNotaConcorrente = False
            End If
            
            
            If Not bPodeEditarNota Then
                cmdAdd_Click
                Exit Sub
            End If
            
           ' If IIf(IsNull(!recebido), "", !recebido) <> "N" Then
           '    MsgBox "A Cotação não foi finalizada!!!!!", vbInformation, "DiinamuS - Vendas"
           '    datPrimaryRS.RecordSource = "select * from dadosorc where codigo=NULL"
           '    datPrimaryRS.Refresh
           '    Exit Sub
           ' End If
           
            ItensADevolver.RecordSource = "select * from ITENSDEVOLVIDOS where codigo=" & Val(Txtfields(0)) & " order by IDUNICO"
            ItensADevolver.Refresh
            
            If ItensADevolver.Recordset.RecordCount > 0 Then
                dbgrid1.Top = 3180
                dbgrid1.Height = 1350
                'rotuloescolhidos.Top = 2940
                gradedevolver.Visible = True
                'rotulodevolver.Visible = True
                totalbruto2.Visible = True
                ROTULOTOTAL.Visible = True
                
                
            End If
            datPrimaryRs.Recordset!Data = date
            datPrimaryRs.Recordset.Update
            If IsNull(!CodCliente) = True Or !CodCliente = 0 Then
                If Val(nClientePadrao) = 0 Then
                    Txtfields(2).Text = 0
                    dbcombo1.Text = "** Consumidor **"
                Else
                    Txtfields(2).Text = nClientePadrao
                    dbcombo1.Text = cNomeCliente
                End If
            End If
            If bConferente Then
               fraEntrega.Enabled = True
               dcConferente.SetFocus
            Else
               If Txtfields(2).Visible And Txtfields(2).Enabled Then
                  Txtfields(2).SetFocus
                  Txtfields(2).SelStart = 0
                  Txtfields(2).SelLength = Len(Txtfields(2))
               End If
            End If
            
            Definir_No_Form_TabelaDePrecoPrevalecente datPrimaryRs.Recordset!Codigo
            bCancelarEdicaoGridOrcamentoDesconto = False
            bloquearLiberarGridItens False

AtualizarTotais:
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
                 If Not IsNull(datPrimaryRs.Recordset!Desconto) Then
                    If IsNumeric(datPrimaryRs.Recordset!Desconto) Then
                       nDescontoNota = datPrimaryRs.Recordset!Desconto
                    End If
                 End If
                 totalbruto = totalmov
                 totalmov = CCur(totalmov) - nDescontoNota
                 If nDescontoNota > 0 Then
                    bCancelarEdicaoGridOrcamentoDesconto = True
                    bloquearLiberarGridItens True
                 End If
                    
                 gradedevolver_KeyUp 13, 0
                 bConsultandoNota = True
                 dbgrid1_KeyUp 13, 0
                 bConsultandoNota = False
                 End If
            End With
            nDescNotaAutorizadoNota = DescNota
            If Not bAlterarFormaDePagamento Then
               dbgrid1.SetFocus
            End If
        End If
   End With
End If
Exit Sub

errork:
MsgBox Err.Description
 

End Sub
Function VerificarSeOCaixaPodeAlterarANota() As Boolean
On Error GoTo sdjsk


If CodOperadorCaixa = nCodUsuarioLogado Then
        
       If VerificaAcesso("BloqEdicaoNota", , True) = 0 Then
          ColocarFormEmModoConsulta False
       End If
       
ElseIf CodOperadorCaixa <> nCodUsuarioLogado Then
        
       If VerificaAcesso("BloqEdicaoNota") = 0 Then
          ColocarFormEmModoConsulta True
       End If
       
End If

VerificarSeOCaixaPodeAlterarANota = True


Exit Function
sdjsk:
MsgBox Err.Description
End Function

Function VerificarSePodeEditarNotaReimpressa_Cotacao() As Boolean
On Error GoTo sdjsk

If IIf(IsNull(datPrimaryRs.Recordset!ImpressoCotacao), 0, datPrimaryRs.Recordset!ImpressoCotacao) > 0 Then
    
    If VerificarHostGerencial() Then
        
        If VerificaAcesso("PermitirReimp_Cotacao", nUsuarioAutorizador, , "Edição de Nota Impressa") = 1 Then
           VerificarSePodeEditarNotaReimpressa_Cotacao = True
        Else
            MsgBox "Usúario não autorizado a alterar cotação já impressa", vbExclamation
             
        End If
    Else
        MsgBox "A Nota esta disponível apenas para operações de consulta. Edição Liberada apenas em Host Gerencial", vbExclamation
        ColocarFormEmModoConsulta False
    End If
       
Else
    VerificarSePodeEditarNotaReimpressa_Cotacao = True
End If

Exit Function
sdjsk:
MsgBox Err.Description
End Function

Private Sub cpfcliente_KeyPress(KeyAscii As Integer)
On Error GoTo skjdaskjd
        If KeyAscii = 13 Then
           data4.RecordSource = "SELECT * FROM CLIENTES WHERE codigoclienteresp is null and CPF='" & Trim(CPFCLIENTE) & "' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
           data4.Refresh
           
           With data4.Recordset
                If .RecordCount = 0 Then
                    MsgBox "CPF não cadastrado !!!!!!", vbInformation
                    CPFCLIENTE = ""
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


Private Sub CPFCLIENTE_KeyUp(KeyCode As Integer, Shift As Integer)
'AcionaTeclasDeFuncao KeyCode, Shift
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
   Dim clDadosCliente As Collection
   Dim cCodigoCliente As String
   If dbcombo1.Text <> "** Consumidor **" And Len(dbcombo1.Text) > 0 Then
      If IsNumeric(dbcombo1) Then
         data4.RecordSource = "select * from clientes where codigoclienteresp is null and cartaofidelidade='" & Trim(dbcombo1) & "' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
         data4.Refresh
         If data4.Recordset.RecordCount > 0 Then
            cCodigoCartao = dbcombo1 & "-C"
            cCodigoCliente = data4.Recordset!Codigo
            Txtfields(2) = dbcombo1 & "-C"
         Else
            MsgBox "Cartão fidelidade não encontrado !!!", vbInformation, Me.Caption
            dbgrid4.Visible = False
            dbcombo1 = ""
            Set clDadosCliente = RetornaClientePadrao()
            dbcombo1 = clDadosCliente("Nome")
            Txtfields(2) = clDadosCliente("Codigo")
            
            Exit Sub
         End If
      Else
         
         data4.RecordSource = "select * from clientes where codigoclienteresp is null and nome like'" & Trim(dbcombo1) & "%' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
         data4.Refresh
         If data4.Recordset.AbsolutePosition > 0 Then
            dbcombo1 = IIf(IsNull(data4.Recordset!nome), "", data4.Recordset!nome)
            Txtfields(2) = data4.Recordset.Fields("codigo").Value
            If data4.Recordset!bloqueio = True Then
                MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                ConsultarDadosCliente
                dbgrid4.Visible = False
                dbcombo1 = "** Consumidor **"
                Txtfields(2) = "0"
                cCodigoCliente = ""
                
            Else
                ConsultarDadosCliente
                dbgrid4.Visible = False
                dbgrid1.SetFocus
            End If
            Exit Sub
            
         Else
            
            MsgBox "Informe um cliente válido !!!!", vbInformation
            dbgrid4.Visible = False
            AtualizarDadosDoClienteOrc

            
         End If
      End If
      If data4.Recordset.AbsolutePosition > 0 Then
         If gradedevolver.Visible = True Then
            gradedevolver.SetFocus
         Else
            dbgrid1.SetFocus
           SendKeys "{home}"
        End If
        dbcombo1.Text = IIf(Len(Trim(data4.Recordset!nome)) > 0, CStr(data4.Recordset!nome), "")
        If Not IsNull(data4.Recordset!NASC) Then
            If IsDate(data4.Recordset!NASC) Then
                If Day(date) = Day(data4.Recordset!NASC) And Month(date) = Month(data4.Recordset!NASC) Then
                   frmAniversario.vNome = data4.Recordset!nome
                   frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                   naofaz = "S"
                   frmAniversario.Show 1
                   naofaz = "S"
                End If
            End If
        End If
        VerOcorrenciasCliente (data4.Recordset!Idunico)
        VerDuplicatas data4.Recordset!Codigo, cCodigoCartao
        dbgrid4.Visible = False
        SendKeys "{home}"
      End If
    Else
        If Len(Trim(dbcombo1)) = 0 Then
            AtualizarDadosDoClienteOrc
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

End Sub
Function AtualizarDadosDoClienteOrc()
On Error GoTo sdjskjdk

    Set clDadosCliente = RetornaClientePadrao()
    Txtfields(2) = clDadosCliente("Codigo")
    dbcombo1 = clDadosCliente("Nome")
    data4.RecordSource = "select * from clientes where codigoclienteresp is null and codigo='" & clDadosCliente("Codigo") & "' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
    data4.Refresh
    If data4.Recordset.RecordCount > 0 Then
       data4.Recordset.MoveFirst
    End If
Exit Function
sdjskjdk:
MsgBox Err.Description
End Function
Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errodbcombo1keyup
If KeyCode = vbKeyDown Then
   If dbgrid4.Visible = True And data4.Recordset.AbsolutePosition > 0 Then
      dbgrid4.SetFocus
      Exit Sub
   End If
End If
            
If dbcombo1 <> "** Consumidor **" Then
   dbgrid4.Visible = True
   dbcombo1.SetFocus
   data4.RecordSource = "select * from clientes  where codigoclienteresp is null and nome like '" & dbcombo1 & "%' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & " ORDER BY NOME"
   'Set dbgrid4.DataSource = data4
End If
'Else
'   data4.RecordSource = "select * from clientes WHERE 1>2"
'End If

'MsgBox data4.RecordSource

data4.Refresh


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
 '  AcionaTeclasDeFuncao KeyCode, Shift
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
                  dbcombo3 = ""
                  Txtfields(3) = ""
                  Txtfields(3).SetFocus
               Else
                  If Not IIf(IsNull(data3.Recordset!bloqueia), False, data3.Recordset!bloqueia) Then
                     
                        If IIf(IsNull(datPrimaryRs.Recordset!CODVENDEDOR), "", datPrimaryRs.Recordset!CODVENDEDOR) <> data3.Recordset!Codigo Then
                           If VerificarVendedor(data3.Recordset!Codigo, dbcombo3, Form1.lojaAtual.Recordset!Codigo) Then
                              Txtfields(3) = data3.Recordset!Codigo
                           Else
                              Txtfields(3) = ""
                              dbcombo3.BoundText = -1
                              dbcombo3.SetFocus
                           End If
                        End If
                     
                  Else
                     MsgBox "Vendedor << " & data3.Recordset!nome & " >> bloqueado. " & vbCrLf & "Motivo:" & IIf(IsNull(data3.Recordset!motivo), "", data3.Recordset!motivo), vbInformation
                     Txtfields(3) = ""
                     dbcombo3 = ""
                     dbcombo3.SetFocus
                  End If
               End If
            End If
            With datPrimaryRs.Recordset
                 .UpdateBatch adAffectAllChapters
                 .MoveLast
            End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgLotes_KeyPress(KeyAscii As Integer)
        gradedeprodutos_KeyPress KeyAscii
        
End Sub

Private Sub dbgLotes_KeyUp(KeyCode As Integer, Shift As Integer)
        gradedeprodutos_KeyUp KeyCode, Shift
End Sub

Private Sub DBGrid1_Click()

On Error GoTo Erro
        If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
            
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               If Txtfields(3).Enabled Then
                  Txtfields(3).SetFocus
               End If
            End If
            If dbgrid1.Col > 0 Then
            If LCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "descv" Or LCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "descp" Then
            
                If IsNull(data1.Recordset.Fields("total").Value) Or IsNull(data1.Recordset.Fields("quantidade").Value) Then Exit Sub
                Dim nRetornoProcessarDesconto As Integer
                If data1.Recordset.AbsolutePosition <= 0 Then Exit Sub
                
                nNumeroLinha = data1.Recordset!Idunico
                nRetornoProcessarDesconto = ProcessarDescontoPercentual(data1.Recordset, IIf(UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCP", 1, 2))
                If nRetornoProcessarDesconto = 0 Then
                 MsgBox "Não foi possível processar o desconto", vbInformation
                 Exit Sub
                ElseIf nRetornoProcessarDesconto = 2 Then 'Desconto não autorizado
                     data1.Refresh
                     With data1.Recordset
                          .MoveFirst
                         .Find ("idunico=" & nNumeroLinha)
                     End With
                End If
            End If
            End If
            
            
            dbgrid1_KeyUp 13, 0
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

Private Function bloquearLiberarGridItens(status As Boolean)
On Error GoTo dfdkjfk


For i = 0 To dbgrid1.Columns.Count - 1

    'dbgrid1.Columns(i).Locked = status

Next


Exit Function
dfdkjfk:
MsgBox Err.Description

End Function

Private Sub dbgrid1_GotFocus()
On Error GoTo kjdjkdkj


If bCancelarEdicaoGridOrcamentoDesconto Then
  
    If MsgBox("Para editar os itens da venda o desconto do total nota precisa ser zerado." & vbCrLf & vbCrLf & "DESEJA ZERAR O DESCONTO DO TOTAL DA NOTA? ", vbQuestion + vbYesNo + vbDefaultButton2) = vbYes Then
        LimparDescontoELiberarGrid
    Else
        DescNota.SetFocus
        Exit Sub
    End If
End If
If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
With data1.Recordset

    If .RecordCount = 0 Then
       .AddNew
       !Codigo = Val(datPrimaryRs.Recordset!Codigo)
       !loja = Form1.lojaAtual.Recordset!Codigo
       !Idunico = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "itensorc")
       .Update
       .MoveFirst
       SendKeys "{home}" '+ "{right}" + "{left}" + "{right}"
    End If

End With
End If
Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_HeadClick(ByVal ColIndex As Integer)
On Error GoTo dfdffjdkfj

If dbgrid1.Top = 1905 Then
    dbgrid1.Top = 2900
    dbgrid1.Height = 1900
    gradedevolver.Visible = True
    
Else
    gradedevolver.Visible = False
    dbgrid1.Top = 1905
    dbgrid1.Height = 2900
End If

Exit Sub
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
Function VerificaDescontoMaximo_Produto(nIdProduto As Double) As Currency
On Error GoTo kfjkdjfk
Dim nDescontoMax As Currency
Dim dDaoDinnamus2 As New DAO_DinnamuS.conexao
Dim cStringSQL As String
Dim rstTmp As ADODB.Recordset

dDaoDinnamus2.AbrirConexaoUniversal True

cStringSQL = "select isnull(cp.descPermitido,0) DescPermitido from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where PermitirDesconto=1 and getdate()>=DescPermitidoDe and getdate()<=DescPermitidoA  and ig.chaveunica=" & nIdProduto

Set rstTmp = dDaoDinnamus2.GerarResultSet(cStringSQL)

With rstTmp
     If .RecordCount > 0 Then
        nDescontoMax = !descPermitido
     End If
End With

dDaoDinnamus2.FechaConexaoUniversal , True

VerificaDescontoMaximo_Produto = nDescontoMax

Exit Function
kfjkdjfk:
MsgBox Err.Description

End Function
Function VerificaDescontoMaximo_SQL(nIdProduto As Double) As Currency
On Error GoTo kfjkdjfk









Exit Function
kfjkdjfk:
MsgBox Err.Description

End Function

Private Sub Limpa_Desconto()
On Error GoTo Erro
    If bOrcamentoCondicional Then Exit Sub
    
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
Private Function PersisteItensorc() As Boolean
On Error GoTo ksdjksjd

With data1.Recordset
    If .AbsolutePosition > 0 Then
      nTotal = .RecordCount
      nRegistroAtual = .AbsolutePosition
      .Update
      .Requery
      If nTotal = nRegistroAtual Then
         .MoveLast
      Else
         .Move nRegistroAtual - 1, 1
      End If
     End If
End With

PersisteItensorc = True

Exit Function
ksdjksjd:
MsgBox Err.Description
End Function
Private Function PersisteItensDevolvidos() As Boolean
On Error GoTo ksdjksjd

With ItensADevolver.Recordset
      nTotal = .RecordCount
      nRegistroAtual = .AbsolutePosition
      .Update
      .Requery
      If nTotal = nRegistroAtual Then
         .MoveLast
      Else
         .Move nRegistroAtual - 1, 1
      End If
End With

PersisteItensDevolvidos = True

Exit Function
ksdjksjd:
MsgBox Err.Description
End Function

Function ProcessarDescontoPercentual(rstItens As ADODB.Recordset, nTipoDesconto As Integer) As Integer
On Error GoTo sjdsjh
'nTipoDesconto
' 1 Percentual
' 2 Valor
Dim nRetorno As Double
Dim nDescMaxProd As Currency
Dim nDesconto As Currency
Dim nPerc  As Currency
Dim nTotalSemDesconto As Currency
Dim nPrecoProduto As Currency
Dim nTotalItens As Currency
Dim nDescontoSolicitado As Currency
Dim Quantidade As Currency
Dim descValor As Currency
Dim descPerc As Currency
Dim nDEscontoLiberdo As Currency
With rstItens
    Quantidade = IIf(IsNull(!Quantidade), 0, !Quantidade)
    nPrecoProduto = IIf(IsNull(!Preco), 0, !Preco)
    descValor = IIf(IsNull(!descv), 0, !descv)
    descPerc = IIf(IsNull(!descp), 0, !descp)
    DescontoLiberado = IIf(IsNull(!DescontoLiberado), 0, !DescontoLiberado)
    If nTipoDesconto = 1 Then
       nDescontoSolicitado = descPerc
    Else
       nDescontoSolicitado = descValor / (nPrecoProduto * Quantidade) * 100
    End If
    
    If IIf(IsNull(nDescontoSolicitado), 0, nDescontoSolicitado) <> DescontoLiberado Then
        nTotalSemDesconto = Round2(nPrecoProduto * Quantidade, 2)

        If VerificarAutorizacaoDoUsuarioParaLiberarODesconto(!codprod, CInt(CodUsuario), nDescontoSolicitado) Then
           
           If nTipoDesconto = 1 Then
              nTotalItens = CalcularTotalItem(nDescontoSolicitado, nTotalSemDesconto) ' * !quantidade
              nDesconto = Truncamento(nTotalSemDesconto * (nDescontoSolicitado / 100)) ' * !quantidade
              !descv = nDesconto
           Else
              !descp = nDescontoSolicitado
              If Form1.lojaAtual.Recordset!Arredondamento_desc = 0 Then
                 If descValor > 0 Then
                    nTotalItens = Int((nPrecoProduto * Quantidade) - descValor)
                 Else
                    nTotalItens = (nPrecoProduto * Quantidade) - descValor
                 End If
              Else
                 nTotalItens = Round2((nPrecoProduto * Quantidade) - descValor, 2)
              End If
           End If
           !DescontoLiberado = nDescontoSolicitado
           !Total = nTotalItens
           .UpdateBatch adAffectCurrent
           nRetorno = 1
        Else
           nDescMaxProd = VerificaDescontoMaximo_Produto(!codprod)
           
           nDesconto = Round2(nTotalSemDesconto * (nDescMaxProd / 100), 2)
           
           If Form1.lojaAtual.Recordset!Arredondamento_desc = 0 Then
           
              nTotalItens = IIf(descValor > 0, Int((nPrecoProduto * Quantidade) - descValor), (nPrecoProduto * Quantidade))
              
           Else
               nTotalItens = Round2((nPrecoProduto * Quantidade) - descValor, 2)
           End If
           
           !descp = nDescMaxProd
           !DescontoLiberado = nDescMaxProd
           !descv = nDesconto
           !Total = nTotalItens
           .UpdateBatch adAffectCurrent
           nRetorno = 2
           MsgBox "Usuário não autorizado a realizar esta operação.", vbInformation, "Liberação de Desconto"
           
        End If
        
        
    End If
End With
If nRetorno = 0 Then 'Desconto não autorizado
   nRetorno = 3
End If
ProcessarDescontoPercentual = nRetorno

Exit Function
sjdsjh:
MsgBox Err.Description
End Function
Function VerificarAutorizacaoDoUsuarioParaLiberarODesconto(nItensorc_Codprod As Double, nCodUsuario As Integer, nDescontoSolicitado As Currency) As Boolean
On Error GoTo skjdskj

Dim nDescMaxProd As Currency
Dim bUsuarioAutorizado As Boolean

nDescMaxProd = VerificaDescontoMaximo_Produto(nItensorc_Codprod)

If nDescMaxProd = 0 Then
   nDescMaxProd = IIf(IsNull(Form1.lojaAtual.Recordset!descontomaximo), 0, Form1.lojaAtual.Recordset!descontomaximo)
End If

If nDescontoSolicitado > nDescMaxProd Then
   If VerificaAcesso("LiberarDesconto", CInt(nCodUsuario)) = 1 Then
      Dim nDescontoMaximo As Currency
      
      If nUsuarioAutorizador = 0 Then nUsuarioAutorizador = nCodUsuario
      
      nDescontoMaximo = LimiteDeDescontoParaUsuario(CDbl(nUsuarioAutorizador))
      
      If nDescontoMaximo >= 0 Then
         If nDescontoSolicitado > nDescontoMaximo Then
            
            MsgBox "O desconto máximo permitido ao usuário é : " & nDescontoMaximo & " %", vbExclamation, "Gerente - Desconto Acima do Permitido"
            
            bUsuarioAutorizado = False
         Else
            bUsuarioAutorizado = True
         End If
      Else
          bUsuarioAutorizado = True
      End If
      
     
    End If
ElseIf nDescontoSolicitado < nDescMaxProd Then
     If VerificaAcesso("Reduzirdesconto", CInt(nCodUsuario)) = 1 Then bUsuarioAutorizado = True
Else
    bUsuarioAutorizado = True
End If

VerificarAutorizacaoDoUsuarioParaLiberarODesconto = bUsuarioAutorizado

Exit Function
skjdskj:
MsgBox Err.Description

End Function

Function LimiteDeDescontoParaUsuario(nCodUsuarioSolicitador As Double, Optional bLimiteMaximo As Boolean) As Currency
        Dim nPercMaximo As Currency
Dim rstTmp As New ADODB.Recordset
nPercMaximo = -1


Set rstTmp = dDaoDinnamus.GerarResultSet("select isnull(ativarlimitedesc,0) ativarlimitedesc, isnull(descontomaximo,0) descontomaximo from usuario where codigo=" & nCodUsuarioSolicitador)
With rstTmp
     If .AbsolutePosition > 0 Then
        If .Fields("ativarlimitedesc").Value Then
           nPercMaximo = .Fields("descontomaximo").Value
        Else
           If bLimiteMaximo Then
              nPercMaximo = 99
           Else
              nPercMaximo = IIf(IsNull(Form1.lojaAtual.Recordset!descontomaximo), 0, Form1.lojaAtual.Recordset!descontomaximo)
           End If
        End If
     End If
End With

LimiteDeDescontoParaUsuario = nPercMaximo
Exit Function
skjdskj:
MsgBox Err.Description

End Function

Function CalcularTotalItem(nPerc As Currency, nTotalSemDesconto As Currency) As Currency
On Error GoTo kfdkjfk
Dim nTotalItem As Currency
Dim nDesconto As Currency

nDesconto = Truncamento(nTotalSemDesconto * (nPerc / 100))

If Form1.lojaAtual.Recordset!Arredondamento_desc = 0 Then
   nTotalItem = Int(nTotalSemDesconto - nDesconto)
Else
   nTotalItem = nTotalSemDesconto - nDesconto
End If

CalcularTotalItem = nTotalItem

Exit Function
kfdkjfk:
MsgBox Err.Description
End Function
Function ProcessarDescontoValor(rstItens As ADODB.Recordset) As Boolean
On Error GoTo askjdak
Dim nDescontoAtual As Currency
Dim nPercv As Currency
With rstItens
     nDescontoAtual = (!Preco * !Quantidade) - (CalculaPrecoComDesconto(!Preco, !descp) * !Quantidade)
     If nDescontoAtual <> !descv Then
        nPercv = IIf(IsNull(!Preco) Or (CCur(!Preco) = 0), 1, Round2((100 * !descv) / Round2(!Preco * !Quantidade, 2), 1))
        If nPercv > VerificaDescontoMaximo_Produto(!codprod) And VerificaAcesso("LiberarDesconto", , True) = 0 And !permitidodesconto <> "N" Then
           MsgBox "Desconto <<ACIMA DO LIMITE>> permitido. " & vbCrLf & "Favor chamar o GERENTE para LIBERAÇÃO do mesmo", vbInformation
           naofaz = "S"
           LiberarComSenha.dados = "NOTA " & Txtfields(0) & " ITEM " & !descricao & " PRECO " & !Preco & " - DESCONTO " & DescNota
           LiberarComSenha.Show 1
           If LiberadoDesconto <> "S" Then
              MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
              !descv = 0
              .Update
              SendKeys "{left}" & VerificaDescontoMaximo_Produto(!codprod) & "{enter}"
              ProcessarDescontoValor = True
              Exit Function
           End If
           LiberadoDesconto = ""
       End If
       !descp = nPercv
       !Total = Round2((!Quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv), 2)
       .Update
     End If
End With
ProcessarDescontoValor = True
Exit Function
askjdak:
MsgBox Err.Description

End Function
Function InserirItemNoGrid(rstTmpDados As ADODB.Recordset, pProduto As Produto) As Boolean
On Error GoTo ksjdskdjk
Dim nPerDecPerm  As Currency
Dim nDescPreco As Currency
Dim nQt As Currency
Dim cUnidade As String

Dim rstTmp As New ADODB.Recordset
Set rstTmp = VerificarSeProdutoTemOpcaoDeVenda(pProduto.IG_ChaveUnica)
With rstTmp
     If .RecordCount >= 1 Then
          Set clDadosOpcaoEscolhida = New Collection
          Set clDadosOpcaoEscolhida = CarregarFormOpcoesVenda(rstTmp, 1, , pProduto.CP_Nome)
          If clDadosOpcaoEscolhida.Count > 0 Then
             nQt = clDadosOpcaoEscolhida("Total")
             cUnidade = clDadosOpcaoEscolhida("Quantidade") & "-" & clDadosOpcaoEscolhida("Unidade")
          Else
               Exit Function
          End If
     Else
         nQt = 1
     End If
End With
        

With rstTmpDados
 
    !codprod = pProduto.IG_ChaveUnica
    !descricao = pProduto.CP_Nome
    !nome_impresso = IIf(IsNull(pProduto.CP_Nome_Impresso), "", pProduto.CP_Nome_Impresso)
    !st = pProduto.CP_TributacaoIcms
    !nomecor = pProduto.IG_NomeCor
    !codcor = pProduto.IG_CodCor
    !codtam = pProduto.IG_CodTam
    If Len(Trim(pProduto.IGL_idLote)) > 0 Then
      !idLote = pProduto.IGL_idLote
    End If
    !CUSTO = pProduto.CP_UltimoPreco
    !nomemov = IIf(List1.ListIndex < 0, "NORMAL", List1) 'Situacao da Troca
    If pProduto.CP_PermitirDesconto Then
       nPerDecPerm = IIf(IsNull(pProduto.CP_descPermitido), 0, pProduto.CP_descPermitido)
       nDescPreco = pProduto.ITP_PrecoVenda * (nPerDecPerm / 100)
       !permitidodesconto = "S"
    Else
       !permitidodesconto = "N"
    End If
    !descp = nPerDecPerm
    !descv = nDescPreco
    !DescontoLiberado = nPerDecPerm
    !Preco = Round2(pProduto.ITP_PrecoVenda, 2)
    !Precooriginal = Round2(pProduto.ITP_PrecoVenda, 2)
    !ref = CodigoNota(pProduto)
    !ICMS = pProduto.CP_PercentualdeIcms
    !tabela = tabelaPrecoAtiva
    !Quantidade = nQt
    !PercIPI = pProdutoSelecionado.CP_PercIPI
    !NCM = pProduto.CP_NCM
    
    If Len(Trim(cUnidade)) > 0 Then
       !Unidade = cUnidade
    Else
        If Not IsNull(cunidadep) Then
           !Unidade = pProduto.CP_unidade
        End If
    End If
    If IIf(IsNull(Form1.lojaAtual.Recordset!Arredondamento_desc), 0, Form1.lojaAtual.Recordset!Arredondamento_desc) > 0 Then
       !Total = pProduto.ITP_PrecoVenda - nDescPreco
    Else
       If nDescPreco > 0 Then
          !Total = Int(pProduto.ITP_PrecoVenda - nDescPreco)
       Else
          !Total = pProduto.ITP_PrecoVenda - nDescPreco
       End If
    End If
    !Seq = .AbsolutePosition
    .UpdateBatch adAffectAllChapters
End With


InserirItemNoGrid = True

Exit Function
0 ksjdskdjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub DBGrid1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo kdjskjd
'Debug.Print Shift



If cmdEncomendas.Visible Then

If KeyCode = vbKeyD And Shift = 4 And data1.Recordset.AbsolutePosition > 0 Then
    If Not data1.Recordset.Fields("codprod") Then
       naofaz = "S"
       Dim nIdUnico As Double
       nIdUnico = data1.Recordset!Idunico
       frmEncomendaItem.nCodigoCliente = Txtfields(2)
       frmEncomendaItem.cNomeCliente = dbcombo1
       frmEncomendaItem.nCodigoVenda = datPrimaryRs.Recordset!Codigo
       frmEncomendaItem.dDataVenda = datPrimaryRs.Recordset!Data
       frmEncomendaItem.nIdUnico_Itensorc = nIdUnico
       Set frmEncomendaItem.rstTmpItens = data1.Recordset
       Set frmEncomendaItem.dDao = dDaoDinnamus
       frmEncomendaItem.Show 1
       data5.Refresh
       data7.Refresh
       'dbgrid3.Refresh
       'dbgrid2.Refresh
       data1.Refresh
       
       With data1.Recordset
            If .AbsolutePosition > 0 Then
                .Find "idunico=" & nIdUnico
                SendKeys "{right}"
                SendKeys "{left}"
            End If
       End With
       

       
    End If
End If
End If
Exit Sub
kdjskjd:
MsgBox Err.Description
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
    On Error GoTo errocampo
'Dim pProdutoSelecionado As Produto
Dim nCodVendedor As Double
Dim nCodUsuario As Double
Dim nNumeroLinha As Double

If bCancelarEdicaoGridOrcamento Then Exit Sub

If dbgrid1.Col = 0 And KeyAscii <> 27 Then
   KeyAscii = 0
   Exit Sub
End If

If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "QUANTIDADE" And (KeyAscii = 13 Or KeyAscii >= 32) Then
   With data1.Recordset
        If .AbsolutePosition > 0 Then
           If IsNull(.Fields("CODPROD").Value) Then Exit Sub
           
           Dim rstTmpOpcoes As New ADODB.Recordset
           Set rstTmpOpcoes = VerificarSeProdutoTemOpcaoDeVenda(.Fields("CODPROD").Value)
           If rstTmpOpcoes.RecordCount > 0 Then
              KeyAscii = 0
              Dim cUnidade As String
              Dim vrDados As Variant
              Dim nQtAtual As Currency
              cUnidade = data1.Recordset.Fields("unidade")
              
              vrDados = Split(cUnidade, "-")
              If UBound(vrDados) > 0 Then
                 nQtAtual = vrDados(0)
              End If
              CarregarFormOpcoesVenda rstTmpOpcoes, IIf(Not IsNull(data1.Recordset!Quantidade), nQtAtual, 0), CStr(vrDados(1)), data1.Recordset!descricao
              With clDadosOpcaoEscolhida
                   If .Count > 0 Then
                     dDaoDinnamus.ExecutaSQL ("update itensorc set quantidade=" & clDadosOpcaoEscolhida(3) & ",unidade='" & clDadosOpcaoEscolhida(2) & "-" & clDadosOpcaoEscolhida(1) & "' where idunico=" & data1.Recordset!Idunico)
                     PersisteItensorc
                     dbgrid1_KeyUp 13, 0
                   End If
                   Exit Sub
              End With
           End If
           
        End If
   End With
   
End If
If KeyAscii = 13 Then
    

   If Not dbgrid1.AllowUpdate Then Exit Sub

   If data1.Recordset.AbsolutePosition <= 0 Then Exit Sub
   If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCRICAO" And Not IsNull(data1.Recordset!descricao) Then
      data1.Recordset!descricao = Replace(Replace(data1.Recordset!descricao, vbCr, ""), vbLf, "")
   End If
   
   If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "PRECO" And KeyAscii = 13 Then
        If KeyAscii = 13 Then
           'MsgBox dbgrid1.Columns(dbgrid1.Col).Value & " " & data1.Recordset.Fields("preco").Value
           Dim nPrecoAtual As Currency
           
           nPrecoAtual = data1.Recordset.Fields("Preco").Value
           
           'If VerificaAcesso("MudarPreco", , True) = 0 Then
                If VerificaAcesso("MudarPreco", , , "Liberar Preço") = 1 Then
                     Dim clRetorno As New Collection
                     Dim cTamanhoDecimais As String
                     Dim Mascara As String
                     Mascara = "###,##0.00"
                     If Not IsNull(data1.Recordset.Fields("codprod").Value) Then
                        cTamanhoDecimais = dDaoDinnamus.GerarResultSet("select isnull(preco_decimais,0) preco_decimais from cadproduto cp inner join itensgradeproduto ig on cp.chaveunica=ig.codigo where ig.chaveunica=" & data1.Recordset.Fields("codprod").Value).Fields("preco_decimais").Value
                        If Trim(cTamanhoDecimais) = "0" Or Trim(cTamanhoDecimais) = "2" Then
                           Mascara = "###,##0.00"
                        Else
                          Mascara = "###,##0." & String(CInt(cTamanhoDecimais), "0")
                        End If
                     End If
                     
                     Set clRetorno = CapturarPreco(data1.Recordset.Fields("Preco").Value, cTamanhoDecimais)
                     
                     With clRetorno
                          If .Count > 0 Then
                             dDaoDinnamus.ExecutaSQL ("update itensorc set preco=" & Replace(clRetorno(1), ",", ".") & " where idunico=" & data1.Recordset!Idunico)
                             
                             If Len(Trim(Mascara)) > 0 Then
                                Dim nColunaQT As Integer
                                nColunaQT = LocalizarColunaNoGrid(dbgrid1, "preco")
                                If dbgrid1.Columns(nColunaQT).NumberFormat = "###,##0.00" Then
                                   dbgrid1.Columns(nColunaQT).NumberFormat = Mascara
                                End If
                             End If
                             Auditar "ALTERAÇÕES", UCase(tipodocumento) & "/PRECO COD: [" & data1.Recordset.Fields("ref").Value & "] DESCRICAO: [" & data1.Recordset.Fields("DESCRICAO").Value & "] PRECO ATUAL: [" & FormatarNumeroPadraoRegional_2(CStr(nPrecoAtual)) & "] NOVO PRECO: [" & FormatarNumeroPadraoRegional_2(clRetorno(1)) & "]"
                             DBGrid1_KeyPress 0
                          End If
                     End With
                Else
                    MsgBox "Usuário não autorizado a realizar essa operação", vbExclamation
                End If
           'End If
        End If
    End If

   
   PersisteItensorc
   
   If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "QUANTIDADE" Then
      If data1.Recordset.AbsolutePosition > 0 Then
         If IsNumeric(data1.Recordset!codprod) And IsNumeric(data1.Recordset!Quantidade) Then
            
            nCodUsuario = CDbl(CodUsuario)
            
            
            If Len(Trim(Txtfields(3))) > 0 Then
               nCodVendedor = CDbl(Txtfields(3))
            Else
               nCodVendedor = 0
            End If
            Set pProdutoSelecionado = brMetodosDeNegocio.ConsultarProdutos(RetornaCodigoLojaMatriz(), "0", IIf(fltControleEstoque.Value = 0, True, False), TABELAATIVA, data1.Recordset!codprod, data1.Recordset!Quantidade, data1.Recordset!Idunico, nFilialVenda, CDbl(nCodUsuarioLogado), CDbl(nCodVendedor), True)
            If pProdutoSelecionado.CP_Codigo = 0 Then
               MsgBox brMetodosDeNegocio.msg, vbInformation
               
               dDaoDinnamus.ExecutaSQL ("update itensorc set quantidade=0,total=0 where idunico=" & data1.Recordset!Idunico)
               
               PersisteItensorc
               
               dbgrid1_KeyUp 13, 0
               SendKeys "{right}" + "{left}"
               
               KeyAscii = 0
               Exit Sub
            Else
                dbgrid1_KeyUp 13, 0
            End If
         End If
      End If
   ElseIf UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCRICAO" Then
          If Not IsNull(data1.Recordset!estoqueOK) Then
             Exit Sub
          Else
             If nOrdem = 0 Then
                If Len(Trim(data1.Recordset!descricao)) > 0 Then
                   nNumeroLinha = data1.Recordset!Idunico
                    'MsgBox nFilialVenda
                   
                    nCodUsuario = CDbl(CodUsuario)
                    
                   
                    If Len(Trim(Txtfields(3))) > 0 Then
                       nCodVendedor = CDbl(Txtfields(3))
                    Else
                       nCodVendedor = 0
                    End If
                    
                   
                   Set pProdutoSelecionado = brMetodosDeNegocio.ConsultarProdutos(RetornaCodigoLojaMatriz, data1.Recordset!descricao, IIf(fltControleEstoque.Value = 0, True, False), TABELAATIVA, , , , nFilialVenda, CDbl(nCodUsuario), CDbl(nCodVendedor))
                   
                   If pProdutoSelecionado.CP_Codigo > 0 Then
                      If Not bAutorizadoUltrapassarLimiteItensVendidos Then
                         If txtTotalItens = "" Then txtTotalItens = "0"
                         If IIf(IsNull(Form1.lojaAtual.Recordset!NumeroMaximoItensOrcamento), 0, Form1.lojaAtual.Recordset!NumeroMaximoItensOrcamento) = Int(txtTotalItens) Then
                            MsgBox "Número máximo de itens definido foi atingindo. ( " & IIf(IsNull(Form1.lojaAtual.Recordset!NumeroMaximoItensOrcamento), 0, Form1.lojaAtual.Recordset!NumeroMaximoItensOrcamento) & " )" & vbCrLf & vbCrLf & "Para prosseguir informe um usuário/senha autorizados a realizar esta operação", vbInformation, "Inclusão de Itens Negada"
                            If VerificaAcesso("OrcIncItensAcimaLimite") = 0 Then
                               MsgBox "Operação de inclusão de item negada", vbInformation
                               Exit Sub
                            Else
                               bAutorizadoUltrapassarLimiteItensVendidos = True
                            End If
                        End If
                      End If
                      If Not InserirItemNoGrid(data1.Recordset, pProdutoSelecionado) Then
                         MsgBox "Não foi possível incluir o item selecionado!!!!", vbInformation
                      Else
                         data1.Refresh
                         data1.Recordset.MoveFirst
                         data1.Recordset.Find ("idunico=" & nNumeroLinha)
                         cForcaCampo = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("forcapulodadescricao").Value), "", Form1.lojaAtual.Recordset.Fields("forcapulodadescricao").Value)
                         If cForcaCampo = "" Then
                            ReposicionaCursorGrid 1
                         Else
                            For i = 0 To dbgrid1.Columns.Count - 1
                                If dbgrid1.Columns(i).DataField = cForcaCampo Then
                                   dbgrid1.Col = i
                                End If
                            Next
                         End If
                         Exit Sub
                      End If
                   Else
                     If Len(Trim(brMetodosDeNegocio.msg)) > 0 Then
                        MsgBox brMetodosDeNegocio.msg, vbInformation
                     End If
                     Exit Sub
                   End If
                Else
                  Exit Sub
                End If
            End If
          End If
   
   ElseIf UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCP" Or UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCV" Then
          
          Dim nRetornoProcessarDesconto As Integer
          If data1.Recordset.AbsolutePosition <= 0 Then Exit Sub
          
          
          nNumeroLinha = data1.Recordset!Idunico
          nRetornoProcessarDesconto = ProcessarDescontoPercentual(data1.Recordset, IIf(UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCP", 1, 2))
          If nRetornoProcessarDesconto = 0 Then
             MsgBox "Não foi possível processar o desconto", vbInformation
             Exit Sub
          ElseIf nRetornoProcessarDesconto = 2 Then 'Desconto não autorizado
                 data1.Refresh
                 With data1.Recordset
                      .MoveFirst
                     .Find ("idunico=" & nNumeroLinha)
                 End With
          End If
   ElseIf UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = UCase("situacaoencomenda") Then
           KeyAscii = 0
          
   
   End If
   dbgrid1_KeyUp 13, 0
   For i = dbgrid1.Col - 1 To dbgrid1.Columns.Count - 1
       If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "TABELA" Or UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "TOTAL" Then
           SendKeys "{down}" + "{home}"
           Exit For
       Else
            If dbgrid1.Columns(i).Locked Or Not dbgrid1.Columns(i).Visible Then
               'SendKeys "{right}"
            Else
                 If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = UCase(Form1.lojaAtual.Recordset!UltimoCampoGridCotOrcVenda) Then
                    SendKeys "{down}" + "{home}"
                 Else
                    If dbgrid1.Columns(i).Locked Or Not dbgrid1.Columns(i).Visible Then
                       SendKeys "{down}" + "{home}"
                    Else
                        If dbgrid1.Columns(i).DataField = "descp" Then
                           SendKeys "{down}" + "{home}"
                        Else
                          SendKeys "{right}"
                        End If
                    End If
                 End If
                 Exit For
            End If
       End If
   
   Next
   
ElseIf KeyAscii = 27 Then
       KeyAscii = 0
       cmdClose_Click
       Exit Sub

ElseIf (KeyAscii >= 32 Or KeyAscii = vbKeyBack) Then
        If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "PRECO" Then
           ' If VerificaAcesso("MudarPreco", , True) = 0 Then
               KeyAscii = 0
           '    Exit Sub
           ' End If
            
        End If
End If

Exit Sub

errocampo:
If Err.Number = 524 Then
   MsgBox "Conteúdo do campo inválido !!!", vbCritical, "Orçamento"
   'dbgrid1.Text = "0"
Else
   MsgBox Err.Description
End If



End Sub
Function LocalizarColunaNoGrid(grid As DataGrid, Coluna As String) As Integer
On Error GoTo DKFJDK
Dim ret As Integer
ret = -1


For i = 0 To grid.Columns.Count
    If grid.Columns(i).DataField = Coluna Then
       ret = i
       Exit For
    End If
    

Next

LocalizarColunaNoGrid = ret

Exit Function
DKFJDK:
MsgBox Err.Description
End Function
Function CapturarPreco(nValorPrecoAtual As Currency, Mascara As String) As Collection
On Error GoTo kjskdjsk
Dim clRetorno As New Collection

Set clRetorno = CapturarValores_Preco("Informar Preço", Me.Top + 4500, Me.Left + 200, nValorPrecoAtual, Mascara)

Set CapturarPreco = clRetorno
Exit Function
kjskdjsk:
MsgBox Err.Description


End Function
Sub GravaDadosGrid(rstTmp As ADODB.Recordset)
On Error GoTo skdjsk

Dim nTotal As Integer
Dim nRegistroAtual As Integer

With rstTmp
     nTotal = .RecordCount
     nRegistroAtual = .AbsolutePosition
     .Update
     .Requery
     If nTotal = nRegistroAtual Then
        .MoveLast
     Else
        .Move nRegistroAtual - 1, 1
     End If
End With

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Sub ReposicionaCursorGrid(Optional nIdGrid As Integer)
On Error GoTo skdjskj
          

If IIf(IsNull(Form1.lojaAtual.Recordset!EstiloCotacao), False, Form1.lojaAtual.Recordset!EstiloCotacao) Or modocheckout.Value = 1 Then
   SendKeys "{DOWN}"
Else
   If nIdGrid = 0 Then
      For i = gradedevolver.Col To gradedevolver.Columns.Count - 1
            If gradedevolver.Columns(i).DataField <> "quantidade" And gradedevolver.Columns(i).Visible Then
               SendKeys "{right}" ' "{right}" + "{right}" + "{right}" + "{right}"
            Else
               Exit For
            End If
        Next

   Else
        dbgrid1.Col = RetornaCodigoColuna_Grid_ItensVendidos("quantidade")
   End If
End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub
Private Function ConsultarProduto_Orcamento(cTextoBusca As String, rstGrid As ADODB.Recordset, nCodigoOrc As Double, cNomeTabelaPreco As String, bPermiteVendaSemEstoque As Boolean) As Boolean
On Error GoTo sdjskdjk
Dim nPerDecPerm As Currency
Dim nDescPreco As Currency
Dim nNumeroLinha As Double
Dim pProduto As New Produto
Dim bRetorno As Boolean
Dim nQt As Currency
Dim cUnidade  As String
Set pProduto = ceConsultarEstoque.ConsultarProdutos(Form1.lojaAtual.Recordset!Codigo, cTextoBusca, bPermiteVendaSemEstoque)

If pProduto.CP_Codigo > 0 Then
   With rstGrid
        nNumeroLinha = !Idunico
    
        
        .UpdateBatch adAffectAllChapters
        
        !Codigo = nCodigoOrc
        !codprod = pProduto.IG_ChaveUnica
        !st = pProduto.CP_TributacaoIcms
        !CUSTO = IIf(IsNull(pProduto.CP_UltimoPreco), 0, pProduto.CP_UltimoPreco)
        !nomecor = pProduto.IG_NomeCor
        !codtam = pProduto.IG_CodTam
        !nome_impresso = IIf(IsNull(pProduto.CP_Nome_Impresso), "", pProduto.CP_Nome_Impresso)
         If IsNumeric(pProduto.CP_PercentualdeIcms) Then
            cicmsp = pProduto.CP_PercentualdeIcms
         Else
            cicmsp = "17"
         End If
         
         !Quantidade = nQt
         !Unidade = cUnidade
         
         nPerDecPerm = 0
         nDescPreco = 0
         If Not IsNull(pProduto.CP_PermitirDesconto) Then
            If pProduto.CP_PermitirDesconto Then
               nPerDecPerm = IIf(IsNull(pProduto.CP_descPermitido), 0, pProduto.CP_descPermitido)
               nDescPreco = Round2(pProduto.ITP_PrecoVenda * (nPerDecPerm / 100), 2)
            End If
            !permitidodesconto = "S"
         Else
            !permitidodesconto = "N"
         End If
         !idLote = IIf(IsNull(pProduto.IGL_idLote), "", pProduto.IGL_idLote)
         !descp = nPerDecPerm
         !descv = Round2(nDescPreco, 2)
         !Preco = pProduto.ITP_PrecoVenda
         !ICMS = cicmsp
         !Precooriginal = pProduto.ITP_PrecoVenda
         If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then
            !Total = nPrecoVenda - nDescPreco
         Else
           !Total = IIf(nDescPreco > 0, Int(pProduto.ITP_PrecoVenda - nDescPreco), pProduto.ITP_PrecoVenda)
         End If
         !tabela = cNomeTabelaPreco
         If Not IsNull(pProduto.CP_unidade) Then
             !Unidade = pProduto.CP_unidade
         End If
         !ref = CodigoNota(pProduto)
         !descricao = pProduto.CP_Nome
         .UpdateBatch adAffectAllChapters
   End With
   bRetorno = True
   
End If

ConsultarProduto_Orcamento = bRetorno

Exit Function
sdjskdjk:
MsgBox Err.Description
Resume Next

End Function

Function CalculaTotalComDesconto(nPreco As Currency, nPerc As Currency, nQuantidade As Currency) As Currency
On Error GoTo kjskjdskj

Dim nTotalComDesconto As Currency

If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then
   nTotalComDesconto = Round2(nPreco - Round2(nPreco * (nPerc / 100), 2), Form1.lojaAtual.Recordset!Arredondamento_desc) * nQuantidade
Else
   nTotalComDesconto = Int(nPreco - Round2(nPreco * (nPerc / 100), 2)) * nQuantidade
End If

CalculaTotalComDesconto = nTotalComDesconto


Exit Function
kjskjdskj:
MsgBox Err.Description
End Function

Function CalculaPrecoComDesconto(nPreco As Currency, nPerc As Currency) As Currency
On Error GoTo kjskjdskj

Dim nPrecoComDesconto As Currency

If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then
   nPrecoComDesconto = Round2(nPreco - Round2(nPreco * (nPerc / 100), 2), Form1.lojaAtual.Recordset!Arredondamento_desc)
Else
   nPrecoComDesconto = nPreco - Round2(nPreco * (nPerc / 100), 2)
   If nPreco > 1 Then
      nPrecoComDesconto = Int(nPrecoComDesconto)
   End If
End If

CalculaPrecoComDesconto = nPrecoComDesconto


Exit Function
kjskjdskj:
MsgBox Err.Description
End Function
Private Sub MudarPreco()
On Error GoTo dkfdkj



If IsNumeric(data1.Recordset!codprod) Then
   If VerificaAcesso("MudarPrIndiVenda", , , UCase("Trocar Tabela de preço - Individualmente")) = 0 Then
           DefineTabelaPrecoPadrao
           MsgBox "Usuário não autorizado a realizar a troca de preço por item individual", vbInformation
           Exit Sub
   End If
   With tabeladepreco.Recordset
        .MoveNext
        If .EOF Then
           .MoveFirst
        End If
        tabelaPrecoAtiva = !descricao
        TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
        tabeladegrades.RecordSource = "SELECT itenstabelapreco.precovenda as Venda ,itenstabelapreco.CODIGOPRODUTO CHAVEUNICA FROM itenstabelapreco where itenstabelapreco.codigoproduto=" & data1.Recordset!codprod & "  AND itenstabelapreco.codigo=" & Val(TABELAATIVA)
        tabeladegrades.Refresh
        
        If tabeladegrades.Recordset.RecordCount > 0 Then
            tabeladegrades.Recordset.MoveFirst
            Dim nPosRegistro As Double
            nPosRegistro = data1.Recordset!Idunico
            data1.Recordset!tabela = tabelaPrecoAtiva
            data1.Recordset!Preco = tabeladegrades.Recordset!Venda
            data1.Recordset!Total = Round2(tabeladegrades.Recordset!Venda * data1.Recordset!Quantidade, 2) - IIf(IsNull(data1.Recordset!descv), 0, data1.Recordset!descv)
            dbgrid1.Columns(7).Text = tabeladegrades.Recordset!Venda
            data1.Recordset.Update
            data1.Recordset.MoveLast
            data1.Refresh
            data1.Recordset.Find ("idunico=" & nPosRegistro)
            SendKeys "{right}" + "{left}"
            
        End If
        'DBGrid1_KeyUp 13, 0
   End With
End If

Exit Sub
dkfdkj:
MsgBox Err.Description
Resume Next
End Sub
Sub AjustaGrid()
    gradedeprodutos.Columns(0).Caption = "Cor"
    gradedeprodutos.Columns(0).Width = 600
    gradedeprodutos.Columns(1).Caption = "Tamanho"
    gradedeprodutos.Columns(1).Width = 400
    gradedeprodutos.Columns(2).Caption = "Referencia"
    gradedeprodutos.Columns(2).Width = 1600
    gradedeprodutos.Columns(3).Caption = "Preço"
    gradedeprodutos.Columns(3).Width = 1000
    gradedeprodutos.Columns(3).NumberFormat = "0.00 "
    gradedeprodutos.Columns(3).Alignment = dbgRight
    gradedeprodutos.Columns(4).Caption = "Estoque"
    gradedeprodutos.Columns(4).Width = 900
    gradedeprodutos.Columns(4).NumberFormat = "0.00 "
    gradedeprodutos.Columns(4).Alignment = dbgRight
    gradedeprodutos.Refresh
End Sub
Private Sub MudarTodosPreco()
On Error GoTo dkfdkj
If VerificaAcesso("MudarPrNotaVenda", , , UCase("Trocar Tabela de preço - Nota")) = 0 Then
   DefineTabelaPrecoPadrao
   MsgBox "Usuário não autorizado a realizar a troca de preço da nota", vbInformation
   Exit Sub
End If

   With tabeladepreco.Recordset
       
       'If .AbsolutePosition = .RecordCount Or .EOF Then
        '  .MoveFirst
       'End If
       
        .MoveNext
        If .EOF Then
           .MoveFirst
        End If
        
        TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
        tabelaPrecoAtiva = !descricao
        
        With data1.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                      If IsNumeric(data1.Recordset!codprod) Then
                         tabeladegrades.RecordSource = "SELECT itenstabelapreco.precovenda as Venda, ITENSTABELAPRECO.CODIGOPRODUTO CHAVEUNICA FROM itenstabelapreco where itenstabelapreco.codigoproduto=" & data1.Recordset!codprod & "  AND itenstabelapreco.codigo=" & Val(TABELAATIVA)
                         tabeladegrades.Refresh
                         If tabeladegrades.Recordset.AbsolutePosition > 0 Then
                            !Preco = tabeladegrades.Recordset!Venda
                            !tabela = tabelaPrecoAtiva
                            !Total = Round2(tabeladegrades.Recordset!Venda * data1.Recordset!Quantidade - IIf(IsNull(data1.Recordset!descv), 0, data1.Recordset!descv), 2)
                            .Update
                         End If
                         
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

Public Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo

If bCancelarEdicaoGridOrcamento Then Exit Sub

If KeyCode = vbKeyDown Then
   
   If dbgrid1.EditActive Then
      If data1.Recordset.AbsolutePosition > 0 Then
         If IsNull(data1.Recordset!codprod) Then Exit Sub
      End If
      DBGrid1_KeyPress 13
      PersisteItensorc
      dbgrid1_KeyUp 13, 0
      dbgrid1.Row = dbgrid1.Row + 1
      SendKeys "{right}" + "{left}"
      
   End If
   
   Exit Sub
ElseIf KeyCode = vbKeyUp And dbgrid1.Row > 0 Then
   
   If dbgrid1.EditActive Then
      DBGrid1_KeyPress 13
      PersisteItensorc
      dbgrid1_KeyUp 13, 0
      dbgrid1.Row = dbgrid1.Row - 1
      SendKeys "{right}" + "{left}"
    
   End If
   
   Exit Sub
ElseIf Not IsNull(data1.Recordset!codprod) And KeyCode = vbKeyDelete And _
   (UCase(dbgrid1.Columns(IIf(dbgrid1.Col < 0, 0, dbgrid1.Col)).DataField) <> "DESCRICAO") Then
    Dim nIDRegistroAtual  As Double
    nIDRegistroAtual = data1.Recordset!Idunico
    data1.Recordset.CancelUpdate
    data1.Refresh
    With data1.Recordset
         .Find ("idunico=" & nIDRegistroAtual)
    End With
    SendKeys "{right}" + "{left}"
    Exit Sub
Else
   If KeyCode <> vbKeyEscape And KeyCode <> vbKeyRight Then
       AcionaTeclasDeFuncao KeyCode, Shift, "dbgrid1_keyup"
       
   End If
End If


If KeyCode = 13 Then
    With data1.Recordset
         If dbgrid1.Col >= 0 Then
         If .AbsolutePosition > 0 Then
             Dim nQTMaxima As Double
             nQTMaxima = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("qtmaxima").Value), 9999, Form1.lojaAtual.Recordset.Fields("qtmaxima").Value)
             
             If !Quantidade > nQTMaxima Or !Quantidade < 0 Then
                 MsgBox "Quantidade informada invalida", vbInformation
                 dbgrid1.Text = "0"
                 !Quantidade = 0
                 !Preco = !Precooriginal
                 .Update
                 dbgrid1.Text = "0"
                 PersisteItensorc
                
                 '.Requery
                 'SendKeys "{right}"
                 
                 Exit Sub
             End If
             Dim cTipoMetodoCalculoTotal As String
             
             cTipoMetodoCalculoTotal = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("ArredondamentoOuTrucamento").Value), "Arredondamento", Form1.lojaAtual.Recordset.Fields("ArredondamentoOuTrucamento").Value)
             
             If Not IsNull(!Quantidade) And Not IsNull(!Preco) Then
               nPrecoProdutoComDesconto = RetornaValorDescontoItem(!Preco, IIf(IsNull(!descp), 0, !descp))
               nDescontoItem = Round2(!Preco * (!descp / 100), 2)
              If dbgrid1.Columns(dbgrid1.Col).DataField = "descp" Then
                 !descv = nDescontoItem * !Quantidade
              ElseIf dbgrid1.Columns(dbgrid1.Col).DataField = "quantidade" Then
                 !descv = nDescontoItem * !Quantidade
              Else
                 nDescontoItem = !descv
              End If
        
               If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then
                  If cTipoMetodoCalculoTotal = "Arredondamento" Then
                    !Total = Round2(((!Preco * !Quantidade) - !descv), Form1.lojaAtual.Recordset!Arredondamento_desc)
                  Else
                    !Total = Truncamento(!Preco * !Quantidade) - !descv
                  End If
                  
               Else
                  
                  !Total = IIf(nDescontoItem > 0, !Quantidade * Int(!Preco - Round2(CStr(!Preco * (!descp / 100)), 2)), Round2((!Quantidade * !Preco) - nDescontoItem, 2))
               End If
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
       Dim nPercDescNota As Currency
       Dim nDescAtacado As Currency
       nDescontoNota = 0
       If Not IsNull(DescNota) Then
          If IsNumeric(Perdescnota) Then
             nPercDescNota = CCur(Perdescnota)
             If cmdUpdate.Enabled And Not bConsultandoNota Then
                'DescNota = Round2(CCur(totalbruto) * nPercDescNota / 100, 2)
             End If
             
          End If
          If Len(Trim(DescNota)) > 0 Then
             If IsNumeric(CCur(DescNota)) Then
                nDescontoNota = CCur(DescNota)
             End If
          End If
       End If
           
        If StatusDescontoAtacado() Then
            txtDescAtacado = CalcularDescontoAtacado(datPrimaryRs.Recordset!Codigo)
        End If
           
       If Not IsNumeric(txtDescAtacado.Text) Then
          nDescAtacado = 0
        Else
           nDescAtacado = CCur(txtDescAtacado.Text)
       End If
           
       totalmov = totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)) - nDescontoNota - nDescAtacado
       
       totalmov = CCur(totalmov) - CalcularFracaoEAtualizar()
       
      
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

End Sub
Function CalcularValorNota() As Boolean
On Error GoTo skdjskjk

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
       Dim descAtacado As Currency
       totalbruto = totalmov
       nDescontoNota = 0
       If Not IsNull(DescNota) Then
          If Len(Trim(DescNota)) > 0 Then
             If IsNumeric(CCur(DescNota)) Then
                nDescontoNota = CCur(DescNota)
             End If
          End If
       End If
       
       If IsNumeric(txtDescAtacado.Text) Then
           descAtacado = CCur(txtDescAtacado.Text)
       End If
    
       
       totalmov = totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)) - nDescontoNota - descAtacado
       totalmov = CCur(totalmov) - CalcularFracaoEAtualizar()
    End If
End With
CalcularValorNota = True
Exit Function
skdjskjk:
MsgBox Err.Description

End Function
Function CalcularFracaoEAtualizar() As Currency
On Error GoTo skdjskjk

Dim nValorFracao As Currency

If IIf(IsNull(Form1.lojaAtual.Recordset!USARFRACAO), False, Form1.lojaAtual.Recordset!USARFRACAO) Then
   If CCur(IIf(totalmov = "", 0, totalmov)) > 0 Then
      nValorFracao = CCur(totalmov) - Int(CCur(totalmov))
   End If
Else
   nValorFracao = 0
End If

mskFracao = nValorFracao

CalcularFracaoEAtualizar = nValorFracao
       
Exit Function
skdjskjk:
MsgBox Err.Description


End Function
Function CancelaEdicao(rstItens As ADODB.Recordset)
On Error GoTo skjdks
Dim nIDRegistroAtual  As Double

nIDRegistroAtual = rstItens!Idunico
rstItens.CancelUpdate
'DATA1.Refresh

With rstItens
     .Find ("idunico=" & nIDRegistroAtual)
End With
    
Exit Function
skjdks:
MsgBox Err.Description
End Function
Function RetornaValorDescontoItem(nPreco As Currency, nPerc As Currency) As Currency
On Error GoTo kfjdkjfk
Dim nPrecoComDesc As Currency
If Round2(CStr(nPreco), 2) = nPreco Then
    nPrecoComDesc = Round2(CStr(nPreco - (nPreco * (nPerc / 100))), 2)
Else
    nPrecoComDesc = nPreco - (nPreco * (nPerc / 100))
End If


RetornaValorDescontoItem = nPrecoComDesc

Exit Function
kfjdkjfk:
MsgBox Err.Description
End Function

Private Sub dbgrid1_LostFocus()
On Error GoTo dsjhdj


dbgrid1_KeyUp 13, 0

Exit Sub

dsjhdj:
MsgBox Err.Description

End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo Erro

    If bCancelarEdicaoGridOrcamento Then Exit Sub

        data1.Recordset!Codigo = Txtfields(0)
        data1.Recordset!loja = Form1.lojaAtual.Recordset!Codigo
        data1.Recordset!Idunico = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "itensorc")
        
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdkjskjdk

If bCancelarEdicaoGridOrcamento Then Exit Sub

With data1.Recordset
    If .AbsolutePosition > 0 Then
       ' If IIf(IsNull(.Fields("em_execucao_encomenda").Value), False, .Fields("em_execucao_encomenda").Value) Then
            'bCancelarEdicaoGridOrcamento =
       'Else
       'End If
    End If
End With


If bVendaCondicionalEmEdicao Then
    With data1.Recordset
         cmdAlterarItemVDACondicional.Enabled = IIf(IsNull(!estoqueOK), False, True)
         If .AbsolutePosition > 0 Then
                For i = 0 To dbgrid1.Columns.Count - 1
                    If Not IsNull(!estoqueOK) Then
                        If dbgrid1.Columns(i).DataField <> "preco" And dbgrid1.Columns(i).DataField <> "descv" And dbgrid1.Columns(i).DataField <> "descp" Then
                            dbgrid1.Columns(i).Locked = True
                            
                            'DBGRID1.SelBookmarks.Add DBGRID1.RowBookmark(IIf(DBGRID1.Row = 0, 0, DBGRID1.Row - 1))
                            Command3.Enabled = False
                        End If
                    Else
                         dbgrid1.Columns(i).Locked = False
                         Command3.Enabled = True
                    End If
                Next
                
          End If
         
    End With
Else
    If dbgrid1.Col = 0 Then
       dbgrid1.Col = 1
       Exit Sub
    End If
    If LastCol >= 0 Then
              If LastCol < dbgrid1.Col Then
                    For i = dbgrid1.Col To dbgrid1.Columns.Count - 1
                        If Not dbgrid1.Columns(i).Locked Then
                           dbgrid1.Col = i
                           Exit For
                        End If
                    Next
              Else
                    For i = dbgrid1.Col To 1 Step -1
                        If Not dbgrid1.Columns(i).Locked Then
                           dbgrid1.Col = i
                           Exit For
                        End If
                    Next
              End If
    End If
    
End If
Exit Sub
sdkjskjdk:
MsgBox Err.Description
 

End Sub
Function RetornaCodigoColuna_Grid_ItensVendidos(cNomeColuna As String, Optional grdDataGrid As DataGrid) As Integer
On Error GoTo sdkjskj
Dim nid As Integer

If grdDataGrid Is Nothing Then
   Set grdDataGrid = dbgrid1
End If

For i = 0 To grdDataGrid.Columns.Count - 1
    If LCase(grdDataGrid.Columns(i).DataField) = cNomeColuna Then
       nid = i
       Exit For
    End If
Next

RetornaCodigoColuna_Grid_ItensVendidos = nid

Exit Function
sdkjskj:
MsgBox Err.Description
End Function
Private Sub DBGrid2_GotFocus()
On Error GoTo Erro
    If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
            If Len(Trim(Txtfields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               Txtfields(3).SetFocus
            End If
    End If
    If data7.Recordset.RecordCount = 0 Then
       SendKeys "{tab}"
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Private Sub dbgrid2_KeyUp(KeyCode As Integer, Shift As Integer)
AcionaTeclasDeFuncao KeyCode, Shift, ""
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
               If data5.Recordset!destino = "Cheques Recebidos" Then
                  ChequesOrc.Show 1
                  naofaz = "S"
               End If
            End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
 
Private Sub DBGrid3_GotFocus()
Me.KeyPreview = False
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
 
      If data5.Recordset.AbsolutePosition > 0 Then
         data5.Recordset.Update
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
      
      If "N" = "S" Then
            tabparcelas.RecordSource = "Select * from TabparcPagto where codigo=" & data5.Recordset!idforma
            tabparcelas.Refresh
            While Not tabparcelas.Recordset.EOF
                With data7.Recordset
                      data7.Recordset.Find ("controle='" & data5.Recordset!controle & "'")
                      cTipoDoc = !tipodoc
                      cTipo = !TIPO
                      cDestino = !destino
                      cCartao = !Cartao
                      cAvista = !avista
                      data7.Recordset.MoveFirst
                      nValorParcelado = data5.Recordset!valor
                      nDias = Val(tabparcelas.Recordset!dias)
                      If nDias = 0 Then
                         nDias = data5.Recordset!dias
                      End If
                      nPerc = tabparcelas.Recordset!Percentual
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
             
             nValorParcela = Round2(CStr(nValorASerParcelado / nParcelasItem), 2)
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
              MsgBox "O Sr(a) informou um valor MAIOR QUE O TOTAL DA NOTA" & vbCrLf & "Favor CORRIGI-LO para poder finalizar a operação!!!!", vbCritical, "Erro de Valores"
              VerificaFormasErradas
              vlAreceber = "0"
              vlinformado = "0"
              
              dbgrid3.Col = 3
              
           End If
           If .RecordCount > 0 Then
              .MoveFirst
           End If
           dbgrid3.Col = 3
           SendKeys "{up}"
        End If

   End With
Else
    Me.KeyPreview = False
    AcionaTeclasDeFuncao KeyCode, Shift, "dbgrid3_keyup"
    Me.KeyPreview = True
    
End If
Exit Sub
ekrkjrjk:
MsgBox Err.Description
Resume Next
End Sub

 

Private Sub dbgrid3_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dbgrid3_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdkjsdkjsk

With data5.Recordset
     If .AbsolutePosition > 0 Then
        If Not IsNull(!controleCx) Then
            dbgrid3.Columns(3).Locked = True
        Else
            dbgrid3.Columns(3).Locked = False
        End If
     End If
End With


Exit Sub
sdkjsdkjsk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub dbgrid4_GotFocus()
Me.KeyPreview = False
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
               If data4.Recordset.AbsolutePosition <= 0 Then Exit Sub
               If Not IsNull(data4.Recordset!nome) Then
                  If data4.Recordset!bloqueio = True Then
                     Txtfields(2).Text = data4.Recordset!Codigo
                     dbcombo1 = data4.Recordset!nome

                     MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                     ConsultarDadosCliente
                     Txtfields(2).Text = "0"
                     dbcombo1.Text = "** Consumidor **"
                     
                     datPrimaryRs.Recordset.Update
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                     dbgrid4.Visible = False
                     Exit Sub
                  Else
                     If Not IsNull(data4.Recordset!NASC) Then
                        If IsDate(data4.Recordset!NASC) Then
                           If Day(date) = Day(data4.Recordset!NASC) And Month(date) = Month(data4.Recordset!NASC) Then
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
                  VerOcorrenciasCliente (data4.Recordset!Codigo)
                  VerDuplicatas data4.Recordset!Codigo, IIf(Not IsNull(data4.Recordset!CartaoFidelidade), data4.Recordset!CartaoFidelidade & "-C", "")
                  
               End If
            End If
            If KeyCode = 27 Then
                dbgrid4.Visible = False
                dbcombo1.SetFocus
            Else
               AcionaTeclasDeFuncao KeyCode, Shift, ""
            End If
Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - 01GUP"
Resume Next
End Sub

Private Sub VerDuplicatas(vCodCliente As String, Optional cCodigoCartao As String)
 On Error GoTo Erro
    Dim vClientePadrao As Double
    Dim cCartao As String
    Dim nNumeroDuplicatas  As Integer
    Dim nNumeroCheques As String
    vClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao) Or Val(IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)) = 0, 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If vCodCliente <> vClientePadrao Or Len(Trim(cCodigoCartao)) > 0 Then
        
        If dDaoDinnamus.GetObjetoConexao.State = adStateClosed Then
           dDaoDinnamus.AbrirConexaoUniversal True
        End If
        nNumeroDuplicatas = dDaoDinnamus.GerarResultSet("select * from areceber where (codcliente='" & vCodCliente & "'" & ") and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, , dDaoDinnamus) & ") and situacao <>'Q'").RecordCount
        
        nNumeroCheques = dDaoDinnamus.GerarResultSet("select * from cheques where (codcliente='" & vCodCliente & "'" & IIf(Len(Trim(cCodigoCartao)) > 0, " or codcliente='" & cCodigoCartao & "'", "") & ") and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, , dDaoDinnamus) & ")").RecordCount
                       
        If nNumeroDuplicatas > 0 Or nNumeroCheques > 0 Then
           
           If MsgBox("Deseja consultar a FICHA FINANCEIRA DO CLIENTE ?", vbYesNo + vbInformation, "FICHA FINANCEIRA") = vbYes Then
              naofaz = "S"
              ConsultaDuplicatas.Txtfields(2).Text = vCodCliente
              ConsultaDuplicatas.cCodigoCartao = cCodigoCartao
              ConsultaDuplicatas.nome = dbcombo1
              ConsultaDuplicatas.nLimiteTotal = IIf(IsNull(data4.Recordset!limite), 0, data4.Recordset!limite)
              ConsultaDuplicatas.Show 1
              naofaz = "S"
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
    Dim vClientePadrao As Double
    vClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If vCodCliente <> vClientePadrao Then
        Dim tmp_Rst As New ADODB.Recordset
        If dDaoDinnamusGeral.GetObjetoConexao.State = 0 Then
          dDaoDinnamusGeral.AbrirConexaoUniversal True
          
        End If
        
        Set tmp_Rst = dDaoDinnamusGeral.GerarResultSet("select * from OcorrenciasDosClientes where idcliente=" & vCodCliente & " and Exibir=1")
        If tmp_Rst.RecordCount > 0 Then
           Dim vHistoricoCliente As String
           With tmp_Rst
                While Not .EOF
                    vHistoricoCliente = vHistoricoCliente & !Detalhes & vbCrLf
                    .MoveNext
                Wend
           End With
           naofaz = "S"
           SendKeys "{tab}"
           
           
           nRet = mensagem_Dinnamus(vHistoricoCliente, 5, "INFORMAÇÕES SOBRE O CLIENTE:", "")
        End If
        
        
        
    End If

Exit Sub
Erro:

MsgBox Err.Description, vbCritical, "DinnamuS - Vendas"
 
End Sub


Private Sub dbgrid4_LostFocus()
On Error GoTo Erro
    If Len(Trim(dbcombo1.Text)) = 0 Then
        dbgrid4.Visible = False
        dbcombo1 = "** Consumidor **"
        Txtfields(2) = "0"
    End If
    Me.KeyPreview = True
Exit Sub
Erro:
MsgBox Err.Description, vbCritical, "DinnamuS - 01GLF"
Resume Next
End Sub

Private Sub DBGRID5_GotFocus()
Me.KeyPreview = False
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
     dbgLotes.Visible = False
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

Private Sub DBGRID5_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dcCFOP_KeyUp(KeyCode As Integer, Shift As Integer)
AcionaTeclasDeFuncao KeyCode, Shift, "dbgrid1_keyup"
End Sub

Private Sub dcConferente_GotFocus()

On Error GoTo skjskdj

If cmdEntregarMercadoria.Caption = "ENTREGUE" Then
    Cotacao.SetFocus
    Exit Sub
End If

If Not VerificarSituacaoVendaEntrega Then
   MsgBox "Selecione uma venda para realizar esta operação", vbInformation
   Cotacao.SetFocus
End If


Exit Sub
skjskdj:
MsgBox Err.Description
End Sub

Private Sub dcConferente_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
If KeyAscii = 27 Then cmdClose_Click
 
End Sub

Private Sub dcEntregador_GotFocus()

If cmdEntregarMercadoria.Caption = "ENTREGUE" Then
   Cotacao.SetFocus
   Exit Sub
End If

If Not VerificarSituacaoVendaEntrega Then
   MsgBox "Selecione uma venda para realizar esta operação", vbInformation
   Cotacao.SetFocus
End If

End Sub

Private Sub dcEntregador_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
If KeyAscii = 27 Then dcConferente_KeyPress 27
End Sub

 Sub DescNota_GotFocus()
 
On Error GoTo skjsjksd

If Len(Txtfields(3)) > 0 Then
   If CCur(totalmov) = 0 Then
      MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
      DescNota = "0"
      Perdescnota = "0"
      dbgrid1.SetFocus
      Exit Sub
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
                    nPercDesconto = Round2(vNumerador / vDenominador, 2)
               Else
                    nPercDesconto = 0
               End If
            Else
               Exit Sub
            End If
            cPermiteDesconto = "S"
            Perdescnota = nPercDesconto
            nTotalDescontoNota = Round2(CStr(SomaOValorDosDescontos()), 2)
            
            
            If CCur(IIf(DescNota = "", 0, DescNota)) = 0 Then
               totalmov = (IIf(totalbruto = "", 0, totalbruto) - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2))) - DescNota - CalcularFracaoEAtualizar() - IIf(StatusDescontoAtacado(), CalcularDescontoAtacado(datPrimaryRs.Recordset!Codigo), 0)
               bCancelarEdicaoGridOrcamentoDesconto = False
               bloquearLiberarGridItens False
               Exit Sub
            End If
            
            Dim bSolicitarSenha As Boolean
            Dim nDescontoDisponivel As Currency
            nDescontoDisponivel = VerificaDescontoDosItens()

            Dim nCodigoUsuario As Double
            Dim bSegundaTentativa As Boolean
            nCodigoUsuario = CDbl(CodUsuario)
            

            
            bSolicitarSenha = False
            
            If nDescNotaAutorizadoNota <> CCur(DescNota) - nValorResgateCartao Then
               If CCur(DescNota) > nDescontoDisponivel Then
                  nUsuarioAutorizador = 0
                  If VerificaAcesso("LiberarDesconto") = 0 Then
                     bSolicitarSenha = True
                     nDescNotaAutorizadoNota = 0
                  Else
                     If nUsuarioAutorizador > 0 Then
                        nCodigoUsuario = nUsuarioAutorizador
                     End If
                     Dim bLiberouDesconto As Boolean, bSairDaVerificacaoDoDesconto As Boolean
                     bLiberouDesconto = False
                     bSairDaVerificacaoDoDesconto = False
                     
                     While Not bLiberouDesconto And Not bSairDaVerificacaoDoDesconto
                            nLimiteMaximoGerente = LimiteDeDescontoParaUsuario(CDbl(nCodigoUsuario), True)
                            If nLimiteMaximoGerente < CCur(Perdescnota) And nLimiteMaximoGerente <> -1 Then
                                If MsgBox("O desconto excede o limite máximo para este usuário : " & nLimiteMaximoGerente & "%" & vbCrLf & vbCrLf & "DESEJA ENTRAR COM SENHA DO GERENTE ?", vbQuestion + vbYesNo, "Gerente - Desconto Acima do Permitido") = vbYes Then
                                   If VerificaAcesso("LiberarDesconto", -1, , "Gerente - Desconto Acima do Permitido") = 1 Then
                                      nCodigoUsuario = nUsuarioAutorizador
                                   Else
                                       bSairDaVerificacaoDoDesconto = True
                                   End If
                                Else
                                    bSairDaVerificacaoDoDesconto = True
                                End If
                            Else
                                bLiberouDesconto = True
                            End If
                     Wend
                     
                   
                     If bLiberouDesconto Then
                        nDescNotaAutorizadoNota = DescNota
                        
                     Else
                        nDescNotaAutorizadoNota = 0
                     End If
                  End If
                  
               ElseIf CCur(DescNota) < nDescontoDisponivel Then
                     If VerificaAcesso("Reduzirdesconto", , True) = 0 Then
                        bSolicitarSenha = True
                     Else
                        nDescNotaAutorizadoNota = DescNota
                     End If
               Else
                  nDescNotaAutorizadoNota = DescNota
               End If
            End If
            
            
            If nDescNotaAutorizadoNota > 0 Then

                nDescNotaAutorizadoNota = DescNota
                datPrimaryRs.Recordset!liberado = "CS"
                datPrimaryRs.Recordset.Update
                cPermiteDesconto = "S"
                Dim cMSG As String
                nRetlib = Auditar("Liberação/Desconto", cMSG)
                
                cMSG = "NOTA " & Txtfields(0) & " - VALOR " & totalmov & " - DESCONTO " & DescNota
                vNumerador = (100 * CCur(DescNota))
                vDenominador = (totalbruto - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2)))
                If vNumerador <> 0 And vDenominador <> 0 Then
                     Perdescnota = Round2(CStr(vNumerador / vDenominador), 2)
                     bCancelarEdicaoGridOrcamentoDesconto = True
                     'bloquearLiberarGridItens True
                Else
                     Perdescnota = 0
                End If
        
            Else

                MsgBox "Usuario NÃO POSSUI PERMISSÃO para Liberar esse DESCONTO", vbInformation, "Desconto"
                Perdescnota = 0
                DescNota = 0
                
            End If
            
        
            Persistir_DatPrimaryRS

            totalmov = (IIf(totalbruto = "", 0, totalbruto) - CCur(IIf(Len(Trim(totalbruto2)) = 0, "0", totalbruto2))) - DescNota - CalcularFracaoEAtualizar() - IIf(StatusDescontoAtacado(), CalcularDescontoAtacado(datPrimaryRs.Recordset!Codigo), 0)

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


Private Sub dlRespEntrega_GotFocus()
If Not VerificarSituacaoVendaEntrega Then
   MsgBox "Selecione uma venda para realizar esta operação", vbInformation
   Cotacao.SetFocus
End If

End Sub
Function ConsultarCotacao(cMensagem As String, nPosTop As Double, nPosLeft As Double) As Double
On Error GoTo DKFJDK

If bLocalizarPeloCodigo Then
   If MsgBox("Deseja localizar a nota pelo Codigo?", vbInformation + vbYesNo) = vbYes Then
      ConsultarCotacao = CapturarValores_Codigo(cMensagem, nPosLeft, nPosTop)
      Exit Function
    End If
End If

Dim clRetorno As Collection
Set clRetorno = CapturarValores_Sequencial(cMensagem, nPosTop, nPosLeft, nIndiceSequenciamentoPadrao)
If clRetorno.Count > 0 Then
   If clRetorno(1) > 0 Then
      If CDbl(clRetorno(2)) <> nIndiceSequenciamentoPadrao Then
         If Not VerificarUsuarioPodeConsultaMovAnterior() Then
            ConsultarCotacao = -2
            Exit Function
         End If
      End If
      ConsultarCotacao = Atendimento_ConsultarCotacao_PeloSequencial(dDaoDinnamus, CDbl(clRetorno(1)), CDbl(clRetorno(2)), Form1.lojaAtual.Recordset!Codigo)
   End If
Else
   ConsultarCotacao = -2
End If
 
Exit Function
DKFJDK:
MsgBox Err.Description

 End Function
 Private Sub estorno_Click()
    On Error GoTo eorirk
    nRet = VerificaAcesso("extornar")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Exit Sub
    End If
    Dim nCodigoVendaAtual As Double
   If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
      nCodigoVendaAtual = datPrimaryRs.Recordset!Codigo
   End If
    
    Dim nRetConfirmacaoExclusaoItens As Integer

    nRet = CStr(ConsultarCotacao("Extorno de Documento", Me.Top + 4500, Me.Left + 200))
          
    
    If CDbl(nRet) = 0 Then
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
     
     If CDbl(nRet) > 0 Then
     
        Dim rstTmpAbrirCx As New ADODB.Recordset
        
        Set rstTmpAbrirCx = dDaoDinnamus.GerarResultSet("select * from abrircaixa where controlecx='" & vCodigoControleCX & "' and tipooperacao='F'")
    
        If rstTmpAbrirCx.RecordCount > 0 Then
           MsgBox "O caixa atual esta fechado", vbInformation, "Caixa fechado"
           Limpa_Erros_Venda_Orcamento = False
           Exit Sub
        End If
    
    
            
               
     
        datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(nRet) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
        datPrimaryRs.Refresh
        If datPrimaryRs.Recordset.RecordCount > 0 Then
            Set rstTmpAbrirCx = dDaoDinnamus.GerarResultSet("select du.docgerado from dadosunificacao du , notasunificadas nu where du.docgerado=nu.docgerado and du.feito='S' and nu.nota=" & datPrimaryRs.Recordset!Codigo)
    
            If rstTmpAbrirCx.RecordCount > 0 Then
               MsgBox "Esta nota faz parte de uma UNIFICAÇÃO número " & rstTmpAbrirCx!docgerado & " e não pode ser extornada isoladamente", vbInformation
               cmdAdd_Click
               Exit Sub
            End If
            
            'If datPrimaryRs.Recordset.Fields("Controlecx").Value <> vCodigoControleCX Then
            '    MsgBox "A nota atual pertence a outro movimento de caixa e não pode ser excluida", vbInformation
            '    cmdAdd_Click
            '   Exit Sub
            'End If
            
            
            
            
            Dim cMotivo As String
            cMotivo = InputBox("Digite o motivo do Cancelamento da Venda " & vbCr & vbLf & "Nota Extornada não podera ser recuperada OK", "Cancelamento de Venda")
            If MsgBox("Confirma a estorno do Documento Nº " & nRet & " ?", vbYesNo + vbInformation, "Estorno de Venda") = vbNo Then
                cmdAdd_Click
                Exit Sub
            End If
            
            nRetConfirmacaoExclusaoItens = MsgBox("Deseja reaproveitar os itens desta nota ?", vbInformation + vbYesNo, "Reaproveitamento de Itens")
        

            nRet = Auditar("VENDA", "EXTORNOU VENDA Nº " & Txtfields(0) & " no valor de " & datPrimaryRs.Recordset!valor & " -DATA " & MaskEdBox1)
            Dim bRetornoEstorno As Boolean
            
            AbrirConexaoUniversal
                        
            bRetornoEstorno = Atendimento_Estorno(datPrimaryRs.Recordset!Codigo, Form1.lojaAtual.Recordset!Codigo, data1.Recordset, ItensADevolver.Recordset, IIf(IsNull(datPrimaryRs.Recordset!Filial), 0, datPrimaryRs.Recordset!Filial), IIf(nRetConfirmacaoExclusaoItens = vbYes, True, False), cMotivo, IIf(IsNull(Form1.lojaAtual.Recordset!GuardarInformacoesNotasExtornadas), False, Form1.lojaAtual.Recordset!GuardarInformacoesNotasExtornadas), IIf(IsNull(datPrimaryRs.Recordset!totalbruto), 0, datPrimaryRs.Recordset!totalbruto), IIf(IsNull(datPrimaryRs.Recordset!CODVENDEDOR), 0, datPrimaryRs.Recordset!CODVENDEDOR), IIf(IsNull(datPrimaryRs.Recordset!codigocotacao), 0, datPrimaryRs.Recordset!codigocotacao))
                
            FechaConexaoUniversal bRetornoEstorno
            
            If Not bRetornoEstorno Then
               'cmdAdd_Click
               MsgBox "A operação de Extorno não foi realizada . Tente Novamente", vbInformation
            End If
            
      
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation
        End If
  ElseIf nRet = -1 Then
            MsgBox "Informação digitada não foi encontrada", vbInformation
            
  End If
  datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & nCodigoVendaAtual
  datPrimaryRs.Refresh
'  cmdAdd_Click

   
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
        nRet = Auditar("Venda sem estoque", "O usuário permitiu a venda de produtos sem estoque, no orçamento " & Txtfields(5).Text & ".")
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


nRet = VerificaAcesso(tipodocumento)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

modela_tela 'Método que ajusta os objetos na tela

PersonalizaGrid Form1.lojaAtual.Recordset!Codigo, 1
fraEntrega.Visible = True
chkConsultaRealtime.Visible = True
vEfetivandoVenda = False
If tipodocumento = "Venda" Then
    Me.Caption = "Vendas DinnamuS"
    Me.Refresh
    Form1.Caption = Me.Caption
    Form1.Refresh
    If vECF = "NCR" Then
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
    fraEntrega.Visible = False
     
End If

fraOBS.Visible = True
'**** CODIGO QUE ARMAZENA NA VARIÁVEL 'vCodigoControleCX' O CONTROLE PARA OS LANÇAMENTOS NA TABELA CAIXA
'MsgBox "SELECT * FROM caixas WHERE Status = 'A' " & IIf(vTipoUsuario <> "vendedor", " and codigo = " & cCodCaixa, "") & " and loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!codigo & ")"

abrir.RecordSource = "SELECT * FROM caixas WHERE Status = 'A' " & IIf(vTipoUsuario <> "vendedor", " and codigo = " & cCodCaixa, "") & " and loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")"
abrir.Refresh
If abrir.Recordset.RecordCount = 0 Then
   MsgBox "O caixa não esta aberto", vbInformation, Me.Caption
   Unload Me
   Exit Sub
End If

If IIf(IsNull(abrir.Recordset.Fields("caixaoff").Value), False, abrir.Recordset.Fields("caixaoff").Value) Then
   MsgBox "O Caixa selecionado é um CAIXA OFFLINE. ACESSO SOMENTE NO PDV", vbExclamation
   Unload Me
   Exit Sub
End If

nFilialVenda = IIf(IsNull(abrir.Recordset!Filial), 0, abrir.Recordset!Filial)

If nFilialVenda = 0 Then
   MsgBox "Não existe filial vinculada ao caixa", vbExclamation
   Unload Me
   Exit Sub
End If

If vTipoUsuario <> "vendedor" Then
    vCodigoControleCX = abrir.Recordset!controleCx
    txtCaixa = IIf(IsNull(abrir.Recordset!nome), "", abrir.Recordset!nome)
    If IsNull(abrir.Recordset!Filial) Then
       MsgBox "É necessário vincular o caixa a uma LOCALIZAÇÃO DE ESTOQUE !!!", vbInformation
       Unload Me
       Exit Sub
    End If
    If dDaoDinnamus.GerarResultSet("SELECT 1 FROM FILIAL WHERE CODIGOFILIAL=" & nFilialVenda).RecordCount = 0 Then
        MsgBox "A filial vinculada ao caixa não foi identificada. ", vbExclamation
        Unload Me
        Exit Sub
    End If
End If


tabeladepreco.RecordSource = "select * from tabeladepreco where isnull(ocultar,0)=0 and loja=" & RetornaCodigoLojaMatriz()
tabeladepreco.Refresh

If IIf(IsNull(Form1.lojaAtual.Recordset!BloqueiaProdutoZerado), False, Form1.lojaAtual.Recordset!BloqueiaProdutoZerado) Then
    fltControleEstoque.Value = 1
    fltControleEstoque.Caption = "Cancela Controle de Estoque"
    vVendaSemEstoque = False
Else
    fltControleEstoque.Value = 0
    vVendaSemEstoque = True
    fltControleEstoque.Caption = "Ativa Controle de Estoque"
    'modocheckout.Left = fltControleEstoque.Left
    fltControleEstoque.Visible = False
End If

txtOperador = vNomeUsuario

If tabeladepreco.Recordset.RecordCount = 0 Then
   MsgBox "Não existe tabela de Preço.", vbCritical
   Unload Me
   Exit Sub
Else
   tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
   TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
End If

AtivarInterfaceDescontoAtacado


nConcomitante = 0

If tipodocumento = "Venda" And vECF = "SWEDA MFD STxxxx" Then
    nRetornoFuncaoSweda = ECF_AbrePortaSerial
    If nRetornoFuncaoSweda <> 1 Then
        MsgBox "Não foi possível comunicar com a impressora sweda. O módulo fiscal será finalizado"
        Unload Me
        Exit Sub
    End If
    Dim clMensagenECF As New Collection
    Dim cMensagen As String
    Set clMensagenECF = SWEDA_Mensagens()
    For i = 1 To clMensagenECF.Count
        If clMensagenECF(i) Like "*[#]*" Then
           cMensagen = cMensagen & Replace(clMensagenECF(i), "[#]", "") & vbCrLf
        End If
    Next
    If Len(Trim(cMensagen)) > 0 Then
       MsgBox "Módulo fiscal sweda bloqueado. Verificar pendências " & vbCrLf & cMensagen, vbExclamation
       Unload Me
       Exit Sub
    End If
    
ElseIf tipodocumento = "Venda" And vECF = "Elgin X5,600,FIT" Then
    nRetornoFuncaoSweda = Elgin_AbrePortaSerial
    If VerificaRetornoImpressora_Elgin("", CInt(nRetornoFuncaoSweda), "Iniciando ECF", True) < 0 Then
        MsgBox "Não foi possível comunicar com a impressora Elgin. O módulo fiscal será finalizado"
        Unload Me
        Exit Sub
    End If


End If

With datPrimaryRs.Recordset
    datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
    datPrimaryRs.Refresh
    .AddNew
    !Codigo = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "dadosorc")
    !Feito = "N"
    !Data = date
    !Hora = Str(Time)
    !codMov = "2"
    If cmdReservar.Caption = "RESERVADO" Then
       !recebido = "N"
    End If
    !loja = Form1.lojaAtual.Recordset!Codigo
    !nomemov = "Saída por Venda"
    !tipomov = "S"
    cNomeCliente = ""
    nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
    If nClientePadrao > 0 Then
       cNomeCliente = RetornaNomeCliente(nClientePadrao)
    End If
    !CodCliente = IIf(nClientePadrao = 0, 0, nClientePadrao)
    !cliente = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
    .Update
    Txtfields(5) = !Codigo
    .Requery
    
End With
'datPrimaryRs.Refresh


'dDaoDinnamus.GetObjetoConexao.IsolationLevel = adXactSerializable

'Set datPrimaryRS.Recordset = dDaoDinnamus.Gerar_ResultSet_Editaval("select * from dadosorc with(rowlock) where codigo=" & Val(txtFields(5)), adOpenStatic, adLockBatchOptimistic)

'Set data7.Recordset = dDaoDinnamus.Gerar_ResultSet_Editaval("select * from parcorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO,CODIGO")
'Set data1.Recordset = dDaoDinnamus.Gerar_ResultSet_Editaval("select * from Itensorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO")



datPrimaryRs.RecordSource = "select * from dadosorc  where codigo=" & Val(Txtfields(5))
datPrimaryRs.Refresh

If nCodigoOrcamentoConsultar = 0 Then

If Not cc_ControleConcorrencia.Concorrencia_BloquearNota(Txtfields(5)) Then
   MsgBox "Não foi possível obter acesso ao exclusivo a nota " & Txtfields(5), vbInformation
   Unload Me
   End
End If

End If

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

data11.RecordSource = "SELECT * FROM TiposdePagamentos WHERE (loja = " & RetornaCodigoLojaMatriz() & _
") AND DESTINO IN ('Caixa' ,'A Receber & Crediario' ,'Cheques Recebidos' ,'Cartao de Credito', '** CONDICIONAL **') AND (Bloqueado <> 1 OR Bloqueado IS NULL) ORDER BY grupoforma, Descricao"
data11.Refresh

If data11.Recordset.RecordCount = 0 Then
    MsgBox "Não existe nenhuma FORMA DE PAGAMENTO, definida nesta loja. Favor cadastrar uma para prosseguir", vbInformation, "Formas de Pagamento"
    Unload Me
    Exit Sub
End If

data3.RecordSource = "SELECT * FROM VENDEDOR WHERE ISNULL(BLOQUEIA,0)=0 AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
data3.Refresh

Form1.mensagem_usuario = ""
Timer2.Enabled = True

If Len(Trim(CONSULTARAPIDA)) > 0 Then
    Cotacao = CONSULTARAPIDA
    CONSULTARAPIDA = ""
    Cotacao_KeyPress (13)
    Txtfields(2).SetFocus
End If

DefinirIndiceSequenciamento

bLocalizarPeloCodigo = IIf(IsNull(Form1.lojaAtual.Recordset!LocalizarVendaPeloCodigo), False, Form1.lojaAtual.Recordset!LocalizarVendaPeloCodigo)
If Not bLocalizarPeloCodigo Then
   'txtFields(5).Enabled = False
   Txtfields(5).BackColor = &H80000008
   Label5.Enabled = False
   Label8.Enabled = False
   Cotacao.Locked = True
Else
   'txtFields(5).Enabled = True
   Txtfields(5).BackColor = &HFFFF&
   Label4.Enabled = True
   Label8.Enabled = True
   Cotacao.Locked = False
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
       fraEntrega.Visible = True
       fraEntrega.Enabled = True

    Else
        Txtfields(3).SetFocus
    End If
End If


If nCodigoOrcamentoConsultar > 0 Then
   Cotacao = nCodigoOrcamentoConsultar
   Cotacao_KeyPress 13
End If






Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr



    If VerificaAcesso("ExcluirCotacao") = 0 Then
          MsgBox "Solicitação negada !!!", vbInformation
          Exit Sub
    End If
    
    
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
                If MsgBox("Deseja  excluir " & tipodocumento & " ?", vbYesNo + vbInformation) = vbYes Then
                    Dim cret As String
                    Dim eTipoCancelamento As TipoCancelamento
                    If UCase(IIf(IsNull(!Feito), "", !Feito)) = "N" Then
                       eTipoCancelamento = TipoCancelamento.CancelamentoCotacaoEmAberto
                    Else
                       eTipoCancelamento = TipoCancelamento.CancelamentoCotacaoGravada
                    End If
                    cret = InputBox("Digite o motivo do Cancelamento da Cotação", "Cancelamento de Cotação")
                    
                    If Not Atendimento_CancelarCotacao(CDbl(!Codigo), eTipoCancelamento, nUsuarioAutorizador, cret, date, CStr(Time), IIf(IsNull(!totalbruto), 0, !totalbruto), IIf(IsNull(!CODVENDEDOR), 0, IIf(!CODVENDEDOR = "", 0, !CODVENDEDOR)), IIf(IsNull(Form1.lojaAtual.Recordset!GuardarInformacoesNotasExtornadas), False, Form1.lojaAtual.Recordset!GuardarInformacoesNotasExtornadas), True, True, True, IIf(IsNull(!codigocotacao), 0, !codigocotacao)) Then
                       MsgBox "Não foi possível apagar a cotação", vbInformation
                       Exit Sub
                    End If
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
            If TestarCampo(!Quantidade, "N") = 0 Then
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
            If (!Quantidade * !Preco) - IIf(IsNull(!descv), 0, IIf(TestarCampo(!descv, "N", "S") = 1, !descv, 999)) <> !Total Then
               MsgBox "Valor do campo TOTAL do ITEM não confere com o cálculo de sistema!!!!", vbInformation, "Inconsistencia dos Dados"
               ConsistenciaDados = 0
               Exit Function
            End If
            nTotalVenda = nTotalVenda + ((!Quantidade * !Preco) - IIf(IsNull(!descv), 0, !descv))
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
Function ValidaCampos_Cliente_Vendedor() As Boolean
On Error GoTo skdjsdksjk
    
    If Not IsNumeric(Txtfields(3)) Then
       MsgBox "Informe um << VENDEDOR >> válido. Corrija o problema e tente novamente", vbInformation, "Dados Inválidos"
       datPrimaryRs.Recordset!CODVENDEDOR = 0
       If tipodocumento <> "Cotação" Then
          Txtfields(3).Text = CodUsuarioCaixaVenda
          txtFields_LostFocus (3)
       End If
       datPrimaryRs.Recordset.Update
       Exit Function
    End If
    
    If Txtfields(2).Visible = True And Not Txtfields(2) Like "*-C*" Then
       If Not IsNumeric(Txtfields(2)) Then
          MsgBox "Informe um << CLIENTE >> válido. Corrija o problema e tente novamente", vbInformation, "Dados Inválidos"
          ClientePadrao
          datPrimaryRs.Recordset.Update
          Exit Function
       End If
    End If
    
    vValor = CCur(totalmov)
    
    If vValor < 0 Then
       MsgBox "Esta operação pode ser efetivada com valor negativo !!!", vbInformation
       Exit Function
        'If Not ExibirFormTroco Then
        '    If Not gradedevolver.Visible And ItensADevolver.Recordset.RecordCount <= 0 Then
        '        If ExistemProdutosCambioNota(txtFields(0)) Then
        '           MsgBox "Não se pode finalizar a operação com o VALOR TOTAL menor do que 0 (ZERO).", vbInformation, "VALOR TOTAL NEGATIVO"
        '           dbgrid1.SetFocus
        '            Exit Function
        '         End If
        '    End If
        'End If
    End If
    
    ValidaCampos_Cliente_Vendedor = True
    
Exit Function
skdjsdksjk:
MsgBox Err.Description

End Function
Function ExibirFormTroco() As Boolean
On Error GoTo skdskdjk

        If tipodocumento = "OUTRAS OP" Then Exit Function
         
        data5.Refresh
        If data5.Recordset.RecordCount > 0 Then Exit Function
        
        naofaz = "S"
        
        troconota.vTipoDocumento = tipodocumento
        troconota.vFormulario = "Orçamento"
        troconota.dinheiro = Abs(totalmov)
           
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
                Exit Function
            End If
        Else
            Form1.mensagem_usuario = ""
            Exit Function
        End If
        
        ExibirFormTroco = True
        
Exit Function
skdskdjk:
MsgBox Err.Description


End Function
Function VerificaValorInformado() As Boolean
On Error GoTo kfjdfkdj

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
                    MsgBox "O valor informado nas formas de pagamento NÃO CONFERE com (a) " & UCase(tipodocumento), vbInformation
                    Me.Enabled = True
                    Exit Function
                End If
            End If
        End With
    End If
    
    VerificaValorInformado = True
    
    Exit Function
kfjdfkdj:
    MsgBox Err.Description
End Function
Function VerificaLimiteCompra() As Boolean
On Error GoTo kdjkdjsk

Dim bControlaLimite As Boolean: Dim bControlaAtraso As Boolean
bControlaLimite = IIf(IsNull(Form1.lojaAtual.Recordset!ControleLimiteCredito), False, Form1.lojaAtual.Recordset!ControleLimiteCredito)
bControlaAtraso = IIf(IsNull(Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso), False, Form1.lojaAtual.Recordset!PermitirVendaCrediarioEmAtraso)

If bControlaLimite Or bControlaAtraso Then
   If Not bPodeLiberarVendaAcimaDoLimite Or nCodigoClienteVendaLiberada <> Txtfields(2) Then
       Dim nValorVendaDuplicata As Currency
       Dim nValorLimite As Currency
       data4.RecordSource = "SELECT * FROM CLIENTES WHERE codigoclienteresp is null and  LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & " AND CODIGO=" & Txtfields(2)
       data4.Refresh
       nValorLimite = IIf(IsNull(data4.Recordset!limite), 0, data4.Recordset!limite)
       With data5.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                        If !destino = "A Receber & Crediario" Then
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
              naofaz = "S"
              If nCodigoUsuario = 0 Then
                 MsgBox "Não foi informado um usuário válido " & vbCrLf & vbCrLf & "Venda << NÃO AUTORIZADA >>. ", vbInformation
                 Exit Function
              End If
              
               
              
              bPodeLiberarVendaCredAtraso = False
              If VerificaAcesso("VendaCredAtraso", CDbl(nCodigoUsuario)) > 0 Then
                 nRet = Auditar("Venda Crediario em Atraso", "Autorizacao Dado pelo usuario:" & NomeUsuario(nCodigoUsuario) & " - Vda. No.:" & Txtfields(0))
                 bPodeLiberarVendaCredAtraso = True
              Else
                 MsgBox UCase("Usuário não possui permissão para liberar esta operação" & vbCrLf & vbCrLf & "Venda << NÃO AUTORIZADA >>. "), vbInformation
              End If
              If Not bPodeLiberarVendaCredAtraso Then
                 Exit Function
              End If
           End If
       End If
       
       If nValorVendaDuplicata > 0 And bControlaLimite Then
          If nValorVendaDuplicata + ValorEmAbertoDuplicata(Txtfields(2), Form1.lojaAtual.Recordset!Codigo) > nValorLimite Then
             MsgBox "O LIMITE DE COMPRA SERÁ ULTRAPASSADO" & vbCrLf & vbCrLf & "caso está venda sejá realizada. Favor Verificar o extrato do cliente", vbInformation
             naofaz = "S"
             ChamaExtratoNoFechamento Txtfields(2), dbcombo1, IIf(IsNull(data4.Recordset!limite), 0, data4.Recordset!limite)
             'ConsultaDuplicatas.Txtfields(2).Text = Txtfields(2)
             'ConsultaDuplicatas.nome = dbcombo1
             'ConsultaDuplicatas.bPodeTentarLiberar = True
             'ConsultaDuplicatas.nLimiteTotal = IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
             'ConsultaDuplicatas.Show 1
             If Not bPodeLiberarVendaAcimaDoLimite Then
                Exit Function
             End If
          End If
       End If
   End If
End If
            
VerificaLimiteCompra = True

Exit Function
kdjkdjsk:
MsgBox Err.Description

End Function
Function ImprimirCupomFiscal() As Boolean
On Error GoTo skdjskj
NotaFiscalCidadao_DOC = ""
NotaFiscalCidadao_Nome = ""

If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("NFC_Ativar").Value), False, Form1.lojaAtual.Recordset.Fields("NFC_Ativar").Value) Then
    Set dDaoNotaFiscalCidada = dDaoDinnamus
    frmNotaFiscalCidada.NFC_DOC = ""
    frmNotaFiscalCidada.NFC_TipoCli = ""
    frmNotaFiscalCidada.NFC_NomeCliente = ""
    If RetornaClientePadrao("codigo") <> Txtfields(2) Then
        Dim rstDadosCliente As New ADODB.Recordset
        Set rstDadosCliente = dDaoDinnamus.GerarResultSet("select nome,cpf,tipocli from clientes where codigoclienteresp is null and  codigo=" & Txtfields(2) & " and loja=" & Form1.lojaAtual.Recordset!Codigo)
        If rstDadosCliente.RecordCount > 0 Then
            frmNotaFiscalCidada.NFC_DOC = IIf(IsNull(rstDadosCliente.Fields("cpf").Value), "", rstDadosCliente.Fields("cpf").Value)
            frmNotaFiscalCidada.NFC_TipoCli = IIf(IsNull(rstDadosCliente.Fields("tipocli").Value), "F", rstDadosCliente.Fields("cpf").Value)
            frmNotaFiscalCidada.NFC_NomeCliente = Trim(rstDadosCliente.Fields("nome").Value)
        End If
    End If
    frmNotaFiscalCidada.Show 1
End If

If IIf(IsNull(datPrimaryRs.Recordset.Fields("coo").Value), "", datPrimaryRs.Recordset.Fields("coo").Value) <> "" Then
   MsgBox "Venda ja teve o seu cupom fiscal impresso. Impressão não realizada", vbExclamation
   Exit Function
End If

If vECF = "Bematech MP20 FII" Or vECF = "Bematech MP20 FI" Then
    naofaz = "S"
    BloqueiaCampos (True)
    nRet = CupomBematech(, NotaFiscalCidadao_DOC, NotaFiscalCidadao_Nome)
    If bSituacaoTransacaoTef = 3 Or bSituacaoTransacaoTef = 4 Then
        MsgBox "ESTA VENDA SERÁ CANCELADA.", vbExclamation, "DinnamuS"
        ExcluirVenda ("ESTA VENDA FOI CANCELADA")
        Form1.mensagem_usuario = ""
        Me.Enabled = True
        Exit Function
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
        Exit Function
    Else
       DoEvents
       bSituacaoTransacaoTef = 0
    End If
    
ElseIf vECF = "Elgin X5,600,FIT" Then
    naofaz = "S"
    BloqueiaCampos (True)
    nRet = CupomElgin(False, NotaFiscalCidadao_DOC, NotaFiscalCidadao_Nome)
    If bSituacaoTransacaoTef = 3 Or bSituacaoTransacaoTef = 4 Then
        MsgBox "ESTA VENDA SERÁ CANCELADA.", vbExclamation, "DinnamuS"
        ExcluirVenda ("ESTA VENDA FOI CANCELADA")
        Form1.mensagem_usuario = ""
        Me.Enabled = True
        Exit Function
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
        Exit Function
    Else
       DoEvents
       bSituacaoTransacaoTef = 0
    End If
ElseIf vECF = "SWEDA MFD STxxxx" Then
    naofaz = "S"
    BloqueiaCampos (True)
    nRet = CupomSWEDA(False, NotaFiscalCidadao_DOC, NotaFiscalCidadao_Nome)
    If bSituacaoTransacaoTef = 3 Or bSituacaoTransacaoTef = 4 Then
        MsgBox "ESTA VENDA SERÁ CANCELADA.", vbExclamation, "DinnamuS"
        ExcluirVenda ("ESTA VENDA FOI CANCELADA")
        Form1.mensagem_usuario = ""
        Me.Enabled = True
        Exit Function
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
        Exit Function
    Else
       DoEvents
       bSituacaoTransacaoTef = 0
    End If
    
ElseIf vECF = "Daruma" Then
    naofaz = "S"
    nRet = CupomDaruma()
    If bSituacaoTransacaoTef = 3 Or bSituacaoTransacaoTef = 4 Then
        MsgBox "ESTA VENDA SERÁ CANCELADA.", vbExclamation, "DinnamuS"
        ExcluirVenda ("ESTA VENDA FOI CANCELADA")
        Form1.mensagem_usuario = ""
        Me.Enabled = True
        Exit Function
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
        Exit Function
    Else
       DoEvents
       bSituacaoTransacaoTef = 0
    End If
    
ElseIf vECF = "Daruma Framework" Then
    naofaz = "S"
    nRet = CupomDarumaFramework(NotaFiscalCidadao_DOC, NotaFiscalCidadao_Nome)
    If bSituacaoTransacaoTef = 3 Or bSituacaoTransacaoTef = 4 Then
        MsgBox "ESTA VENDA SERÁ CANCELADA.", vbExclamation, "DinnamuS"
        ExcluirVenda ("ESTA VENDA FOI CANCELADA")
        Form1.mensagem_usuario = ""
        Me.Enabled = True
        Exit Function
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
        Exit Function
    Else
       DoEvents
       bSituacaoTransacaoTef = 0
    End If
    
ElseIf vECF = "NCR" Then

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
        Exit Function
    Else
        DoEvents
        bSituacaoTransacaoTef = 0
    End If
End If

ImprimirCupomFiscal = True

Exit Function
skdjskj:
MsgBox Err.Description

    
End Function
Function ImprimirComprovanteNaoFiscal() As Boolean
On Error GoTo skdjskj


Dim nCodigoCotacao As Double
Dim nCodigoOrcamento As Double
nCodigoCotacao = IIf(IsNull(datPrimaryRs.Recordset.Fields("codigocotacao").Value), 0, datPrimaryRs.Recordset.Fields("codigocotacao").Value)
nCodigoOrcamento = IIf(IsNull(datPrimaryRs.Recordset.Fields("codigoorcamento").Value), 0, datPrimaryRs.Recordset.Fields("codigoorcamento").Value)
Dim cTextoCotacao As String

If nCodigoCotacao > 0 Then
   cTextoCotacao = CStr(nCodigoCotacao) + "-" + CStr(nCodigoOrcamento)
End If


If MsgBox("Deseja Imprimir " & tipodocumento & " " & cTextoCotacao & " ?", vbYesNo, "Orçamento") = vbYes Then
   dbcombo1 = cNomeCliente
   'If IIf(IsNull(datPrimaryRs.Recordset!ImpressoCotacao), 0, datPrimaryRs.Recordset!ImpressoCotacao) >= 1 Then
   '   If VerificaAcesso("PermitirReimp_Cotacao", , , "REIMPRESSÃO DE COTAÇÃO") = 0 Then
   '       MsgBox "Usuário não autorizado a reimprimir o comprovante", vbInformation
   '       ImprimirComprovanteNaoFiscal = True
   '       Exit Function
   '   End If
   'End If
   
   Form1.mensagem_usuario = "Impressão do Orçamento."
   
   nRet3 = ImprimeOrcamentoModoTexto(1)
   
   
   If nRet3 = 1 Then
      GravarLog_Impressao dDaoDinnamus, tipodocumento, datPrimaryRs.Recordset!Codigo
   End If
   
   vControleImpressao = True
   Form1.mensagem_usuario = ""
End If
If data5.Recordset.RecordCount > 0 Then
    data5.Recordset.MoveFirst
End If

While Not data5.Recordset.EOF
    If data5.Recordset!destino = "A Receber & Crediario" Then
        data7.Recordset.MoveFirst
        While Not data7.Recordset.EOF
            If data7.Recordset!controle = data5.Recordset!controle Then
                cImprimeCarne = data7.Recordset!tipodoc
            End If
            data7.Recordset.MoveNext
        Wend
        If cImprimeCarne = "Carnê" Then
           Form1.mensagem_usuario = "Impressão do Carnê de Pagamento."
           If MsgBox("Deseja Imprimir Carnê ?", vbYesNo + vbQuestion, "Orçamento") = vbYes Then
              ImprimeCarne
              Form1.mensagem_usuario = ""
           End If
        End If
    End If
    data5.Recordset.MoveNext
Wend

ImprimirComprovanteNaoFiscal = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function SolicitarNumeroComanda() As String
On Error GoTo skdjskjdsk
Dim cRetorno As String
Dim clRetorno As New Collection
Dim maSolicitarNumero As New Metodos_Aux.CapturaValores
maSolicitarNumero.Iniciar "Numero da Comanda", grdDataGrid.Top, grdDataGrid.Left
maSolicitarNumero.AddCampo "Informe o numero da Comanda:", "", "", "0", eSemValidacao
Set clRetorno = maSolicitarNumero.Exibir()
If clRetorno.Count > 0 Then
    cRetorno = clRetorno(1)
    Dim rstTmp As New ADODB.Recordset
    
    Set rstTmp = dDaoDinnamus.GerarResultSet("select * from dadosorc where numerocomanda='" & cRetorno & "' and recebido='S' and loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value)
    With rstTmp
         If .AbsolutePosition > 0 Then
            MsgBox "O numero da comanda : [ " & cRetorno & " ] já foi informado para a venda : [ " & !Codigo & " ]", vbExclamation
            cRetorno = ""
         End If
    End With
End If

SolicitarNumeroComanda = cRetorno
 
Exit Function
skdjskjdsk:
MsgBox Err.Description
End Function
Function ProcessaVenda() As Boolean
On Error GoTo skdjskjdsk
   Dim nValorPontuacao As Currency
   Dim bVendaCondicional As Boolean
   Dim cNumeroComanda As String
   Dim nValorLiquido As Currency
   bVendaCondicional = VerificaSeEVendaCondicional()
   
   If bVendaCondicionalEmEdicao And Not bVendaCondicional Then
      dDataComissao = "01/01/01"
      naofaz = "S"
      DataFechamentoVendaCondicional.Show 1
      naofaz = "S"
      If dDataComissao = "01/01/01" Then Exit Function
   Else
      dDataComissao = date
   End If
   
   If IIf(IsNull(Form1.lojaAtual.Recordset!SolicitarNumeroComanda), False, Form1.lojaAtual.Recordset!SolicitarNumeroComanda) Then
      cNumeroComanda = SolicitarNumeroComanda()
      If Len(Trim(cNumeroComanda)) = 0 Or Not IsNumeric(cNumeroComanda) Then
         MsgBox "Informe um numero da comanda válido. A Venda não foi efetivada", vbExclamation
         Exit Function
      End If
      
   End If
    'MsgBox "Todos os itens dessa encomenda estão com o status ENTREGUE, porêm existem valores pendentes de recebimento.", vbExclamation
    
    If VerificarSeEncomenda(datPrimaryRs.Recordset!Codigo) Then
       If VerificarSeEncomendaEntregue(datPrimaryRs.Recordset!Codigo) Then
          If VerificarSeEncomendaFoiRecebida(datPrimaryRs.Recordset!Codigo) Then
             If VerificaAcesso("ENCERRAENCOM", , , "ENCERRAR ENCOMENDA") = 1 Then
                If Not EncerrarEncomenda(datPrimaryRs.Recordset!Codigo) Then
                    Exit Function
                End If
             Else
                MsgBox "Operador não autorizado a encerrar encomenda", vbExclamation
                Exit Function
             End If
         Else
              MsgBox "Todos os itens dessa encomenda estão com o status ENTREGUE, porêm existem valores pendentes de recebimento.", vbExclamation
              Exit Function
         End If
       End If
    End If
   
   If tipodocumento <> "OUTRAS OP" Then
      If Not Form1.Fecha_Venda_Orcamento(vCodigoControleCX) Then Exit Function
   End If
   
   'If tipodocumento <> "Cotação" Then
   '     If StatusDescontoAtacado Then
   If Not descontoAtacadoRetearItem(datPrimaryRs.Recordset!Codigo, cnConexaoUniversal) Then Exit Function
   '     End If
   'End If
   If Not bAlterarFormaDePagamento Then
        If Not Form1.Efetiva_Itens_Orcamento(bVendaCondicional, Txtfields(3), Form1.lojaAtual.Recordset!Codigo, dDataComissao, , IIf(IsNull(datPrimaryRs.Recordset!recebido), "", datPrimaryRs.Recordset!recebido)) Then Exit Function
   
        If gradedevolver.Visible = True And ItensADevolver.Recordset.RecordCount > 0 Then
           If Not BaixaEstoque(Form1.lojaAtual.ConnectionString, ItensADevolver.Recordset, datPrimaryRs.Recordset!Codigo, 12, "Entrado por Troca", "E", vCodigoLoja, , , , nFilialVenda, , True) Then Exit Function
           If Not BaixaEstoque(Form1.lojaAtual.ConnectionString, data1.Recordset, datPrimaryRs.Recordset!Codigo, 13, "Saida por Troca", "S", vCodigoLoja, , , , nFilialVenda, , True) Then Exit Function
        Else
           Dim rstTmp As New ADODB.Recordset
           Set rstTmp = cnConexaoUniversal.Execute("select * from itensorc where codigo=" & datPrimaryRs.Recordset!Codigo & " and estoqueOk is null")
           If rstTmp.RecordCount > 0 Then
              If Not BaixaEstoque(Form1.lojaAtual.ConnectionString, rstTmp, datPrimaryRs.Recordset!Codigo, 2, "Saida por Venda", "S", vCodigoLoja, , , , nFilialVenda) Then Exit Function
            
              If Not Atendimento_MovimentaEstoque_BaixaEstoqueLote(rstTmp) Then Exit Function
           End If
        End If
        Dim clRetorno As New Collection
        Dim nValorSequencia As Double
        Dim nIndiceSeq As Double
        If IsNull(datPrimaryRs.Recordset!codigocotacao) Then
           Set clRetorno = GerarSequencialTabela(cnConexaoUniversal, "dadosorc-lj:" & Form1.lojaAtual.Recordset!Codigo, IIf(IsNull(datPrimaryRs.Recordset!Data), date, datPrimaryRs.Recordset!Data))
           If clRetorno("Valor") <= 0 Then Exit Function
           nValorSequencia = clRetorno("Valor")
           nIndiceSeq = clRetorno("IndiceSequenciamento")
        Else
           nValorSequencia = datPrimaryRs.Recordset!codigocotacao
           nIndiceSeq = datPrimaryRs.Recordset!CodigoOrcamento
        End If
    
        nValorPontuacao = cCartaoDinnamuS.CalcularPontuacao(datPrimaryRs.Recordset!Codigo)
        
        nSequenciaNotaEdicao = CStr(nValorSequencia) & "-" & CStr(nIndiceSeq)
        If cRetornoCartaoFidelidade.Count > 0 Then
           nSaldoAtual = cRetornoCartaoFidelidade("SaldoAtual")
           cCartaoFidelidade = cRetornoCartaoFidelidade("CartaoFidelidade")
        End If
        
        
        
        If Not Atendimento_TransformaCotacaoEmVenda(CDbl(datPrimaryRs.Recordset!Codigo), _
            CCur(totalmov), vCodigoControleCX, CInt(CodOperadorCaixa), CInt(CODCAIXA), _
              CDbl(Txtfields(3)), Left(dbcombo3, 50), Txtfields(2), cNomeCliente, DescNota, _
              Perdescnota, CCur(totalmov), nFilialVenda, bVendaCondicional, "", nValorSequencia, _
              nIndiceSeq, CCur(IIf(mskFracao = "", 0, mskFracao)), nValorDinheiro, nValorTroco, _
              nValorPontuacao, CCur(nSaldoAtual), nValorResgateCartao, CStr(cCartaoFidelidade), _
              cNumeroComanda, dcCFOP.BoundText, tipodocumento, IIf(Not IsNumeric(txtDescAtacado), "0", txtDescAtacado)) Then Exit Function
          
                   
        If Not Atendimento_AtualizaPagtoorc(datPrimaryRs.Recordset!Codigo, vCodigoControleCX, CInt(CodOperadorCaixa), CInt(cCodCaixa)) Then Exit Function
               
        
        nValorPontuacao = cCartaoDinnamuS.CalcularPontuacao(datPrimaryRs.Recordset!Codigo)
        If nValorResgateCartao > 0 Then
           If Not cCartaoDinnamuS.RealizarResgate(dDaoDinnamus, dDaoDinnamus.GerarResultSet("select idunico from clientes where codigoclienteresp is null and  codigo=" & Txtfields(2) & " and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, , dDaoDinnamus) & ")").Fields("idunico").Value, CStr(nValorResgateCartao), cRetornoCartaoFidelidade("Caixa"), cRetornoCartaoFidelidade("Autorizado")) Then Exit Function
        End If
        If cRetornoCartaoFidelidade.Count > 0 Then
            If Not cCartaoDinnamuS.AcumularVenda(dDaoDinnamus, nValorPontuacao, dDaoDinnamus.GerarResultSet("select idunico from clientes where codigo=" & Txtfields(2) & " and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, , dDaoDinnamus) & ")").Fields("idunico").Value) Then
               Exit Function
            End If
        End If
     Else
           If Not Atendimento_AtualizaPagtoorc(datPrimaryRs.Recordset!Codigo, vCodigoControleCX, CInt(CodOperadorCaixa), CInt(cCodCaixa)) Then Exit Function
     End If
        ProcessaVenda = True

Exit Function
skdjskjdsk:
MsgBox Err.Description
Resume Next

End Function
Function ObterValorBruto(nCodigo As Double) As Currency
On Error GoTo skdjskj
Dim nValorBruto As Currency
Dim nValorItensVendidos As Currency
Dim nValorItensDevolvidos As Currency
Dim nValorDesconto As Currency
Dim nValorDescontoAtacado As Currency


nValorBruto = -1

If (IsNumeric(DescNota)) Then
  nValorDesconto = DescNota
Else
   nValorDesconto = 0
   DescNota = 0
End If


If IsNumeric(txtDescAtacado) Then
    nValorDescontoAtacado = txtDescAtacado
Else
    txtDescAtacado = 0
End If
AbrirConexaoUniversal True

nValorItensVendidos = cnConexaoUniversal.Execute("select isnull(sum(total),0) TotalItensVendidos from itensorc where codigo=" & nCodigo)!TotalItensVendidos

nValorItensDevolvidos = cnConexaoUniversal.Execute("select isnull(sum(total),0) TotalItensDevolvidos from itensdevolvidos where codigo=" & nCodigo)!TotalItensDevolvidos

FechaConexaoUniversal , True

nValorBruto = nValorItensVendidos - nValorItensDevolvidos - nValorDesconto

ObterValorBruto = nValorBruto

Exit Function
skdjskj:

MsgBox Err.Description

ObterValorBruto = nValorBruto


End Function
Function VerificaSeEVendaFaturada() As Boolean
On Error GoTo dkjsdks

With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        .Find "destino='** FATURADA **'"
        If .EOF Then Exit Function
     Else
         Exit Function
     End If
End With

VerificaSeEVendaFaturada = True

Exit Function
dkjsdks:
MsgBox Err.Description

End Function


Function VerificaSeEVendaCondicional() As Boolean
On Error GoTo dkjsdks

With data5.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        .Find "destino='** CONDICIONAL **'"
        If .EOF Then Exit Function
     Else
         Exit Function
     End If
End With

VerificaSeEVendaCondicional = True

Exit Function
dkjsdks:
MsgBox Err.Description

End Function
Function GravarVenda() As Boolean

On Error GoTo UpdateErr:
If tipodocumento <> "Cotação" Then
   'vlAreceber.SetFocus
End If

Dim vValor As Double
Dim bVendaFaturada As Boolean
Dim bVendaCondicional As Boolean
Dim nCodigoOrcamento As Double
Dim bRetornoProcessamentoVenda As Boolean
datPrimaryRs.Recordset!valor = CCur(IIf(Not IsNumeric(totalmov), 0, totalmov))
datPrimaryRs.Recordset.UpdateBatch adAffectAllChapters
datPrimaryRs.Recordset.MoveLast
cNomeCliente = dbcombo1


'If DescNota > 0 And nDescNotaAutorizadoNota <> DescNota Then
'    DescNota_LostFocus
'End If

'If cPermiteDesconto <> "S" Then
'    MsgBox "Desconto da nota ultrapassa o limite autorizado", vbInformation
'    Exit Function
'End If


If Not ValidaCampos_Cliente_Vendedor() Then Exit Function


If Not Form1.Limpa_Erros_Venda_Orcamento Then Exit Function
 
If Len(Trim(Txtfields(5))) = 0 Then
    nCodigoOrcamento = datPrimaryRs.Recordset!Codigo
    Txtfields(5) = nCodigoOrcamento
End If
 
 

If Not VerificaSeEVendaCondicional() Then If Not VerificaValorInformado() Then Exit Function
   
data5.Refresh

With data5.Recordset
     .Find "destino='** ENCOMENDA **'"
     If Not .EOF Then
        MsgBox "VerificarSeEncomenda"
        If Not VerificarSeEncomenda(datPrimaryRs.Recordset!Codigo) Then
            MsgBox "Foi identificado um forma de pagamento de encomenda em uma venda normal", vbExclamation
            Exit Function
        End If
     End If
End With
   
If data5.Recordset.RecordCount = 0 And tipodocumento <> "Cotação" And totalmov > 0 Then
    DoEvents
    naofaz = "S"
    If tipodocumento <> "OUTRAS OP" Then
        If Not ExibirFormTroco Then Exit Function
        vlAreceber.SetFocus
    End If
Else
   If tipodocumento <> "Cotação" And totalmov > 0 Then
       If tipodocumento <> "Cotação" And Trim(Txtfields(2)) <> "0" Then
          If Not VerificaLimiteCompra Then Exit Function
          troconota.vTipoDocumento = tipodocumento
          troconota.AcionaGavetaDinheiro
       End If
   End If
End If
 
If tipodocumento = "Venda" And totalmov > 0 Then

    Form1.mensagem_usuario = "IMPRIMINDO CUPOM FISCAL...AGUARDE"
    
    If ItensADevolver.Recordset.RecordCount > 0 Then
        MsgBox UCase("Não é possivel emitir cupom fiscal de troca") & vbCrLf & vbCrLf & "O Documento possui itens a devolver", vbExclamation
         Form1.mensagem_usuario = ""
         Exit Function
        
    End If
    
    If Not ImprimirCupomFiscal() Then
       Form1.mensagem_usuario = ""
       Exit Function
    Else
       Form1.mensagem_usuario = ""
    End If
End If

If UCase(tipodocumento) <> UCase("Cotação") Then
   bVendaCondicional = VerificaSeEVendaCondicional()
   bVendaFaturada = VerificaSeEVendaFaturada()
   If Not bVendaCondicional And Not bVendaFaturada Then
        data7.Refresh
        data5.Refresh
        If tipodocumento <> "OUTRAS OP" Then
            If Not VerificaSomaDasParcelas(data7.Recordset, data5.Recordset, CCur(totalmov)) Then
               MsgBox "A somatoria das parcelas não confere com o Total da Nota" & vbCrLf & vbCrLf & cMensagemVendaNaoConcluida, vbInformation
               Form1.mensagem_usuario = ""
               Me.Enabled = True
               Exit Function
            End If
        End If
   End If
   
   If bVendaCondicional Then
      data1.RecordSource = "select * from itensorc where codigo=" & Txtfields(0) & " and (EstoqueOK=0 or EstoqueOK is null)"
      data1.Refresh
   End If
   
  
   If Not VerificaSeEVendaCondicional() Then
      
      dDaoDinnamus.ExecutaSQL "update dadosorc set controlecx=null where codigo=" & datPrimaryRs.Recordset.Fields("codigo").Value
      
   End If
   
   If Not InicializaConexao(Orcamento.datPrimaryRs.ConnectionString) Then
      TerminaConexao True
      MsgBox cMensagemVendaNaoConcluida, vbInformation
      Exit Function
   End If
   
   bRetornoProcessamentoVenda = ProcessaVenda
   
   If Not TerminaConexao(Not bRetornoProcessamentoVenda) Or Not bRetornoProcessamentoVenda Then
      MsgBox cMensagemVendaNaoConcluida, vbInformation, "DinnamuS"
      Form1.mensagem_usuario = ""
      Me.Enabled = True
      Exit Function
   End If
     
   
   If bVendaCondicional Then
      data1.RecordSource = "select * from itensorc where codigo=" & Txtfields(0) & " "
      data1.Refresh
   End If
   datPrimaryRs.Recordset.CancelUpdate
   datPrimaryRs.Refresh
Else

   Dim nValorLiquido  As Currency
   
   nValorLiquido = ObterValorBruto(datPrimaryRs.Recordset!Codigo)
   

   If nValorLiquido < 0 Then
      MsgBox "Foi(ram) encontrado(s) problema(s) com os dados da nota. Corriga e tente novamente !!!!", vbInformation
      Exit Function
   End If
   Dim bGerarSequencial As Boolean
   
   bGerarSequencial = IsNull(datPrimaryRs.Recordset!codigocotacao)
   
   If Atendimento_GravarCotacao(dDaoDinnamus, nValorLiquido, datPrimaryRs.Recordset!Codigo, datPrimaryRs.Recordset!Data, bGerarSequencial, Form1.lojaAtual.Recordset!Codigo) Then
      datPrimaryRs.Recordset.MoveLast
      datPrimaryRs.Refresh
   Else
      MsgBox "Não foi possível gravar a cotação ", vbInformation
      Exit Function
   End If
   

End If


GravarVenda = True


Exit Function
UpdateErr:
MsgBox Err.Description & " - DinnamuS"
Form1.mensagem_usuario = ""
vEfetivandoVenda = False
datPrimaryRs.Recordset.CancelUpdate
datPrimaryRs.Refresh
 

End Function


Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:

If bProcessandoVenda Then Exit Sub

bProcessandoVenda = True




Dim nCodigoVendaEmGravacao As Double
nCodigoVendaEmGravacao = datPrimaryRs.Recordset!Codigo
Dim bRetornoGravarVenda As Boolean
Dim nDescNota As Currency

If IsNumeric(DescNota) Then
   nDescNota = CCur(DescNota)
End If




'If cmdReservar.Caption <> "RESERVADO" Then
   'bVendaCondicionalEmEdicao
   '   If Form1.lojaAtual.Recordset!horasemreserva > 0 Then
         '    MsgBox "VerificarReservadoItem "
        ' If Not VerificarReservadoItem Then Exit Sub
   '   End If
   
'End If

If Not cmdUpdate.Enabled Then Exit Sub


cmdUpdate.Enabled = False



If tipodocumento <> "Cotação" And tipodocumento <> "OUTRAS OP" Then
  If vlAreceber.Enabled Then
     vlAreceber.SetFocus
  End If
End If


gradedevolver_KeyUp 13, 0


dbgrid1_KeyUp 13, 0

If StatusDescontoAtacado Then
   Dim DescontoAtacado As Currency
   
   DescontoAtacado = CalcularDescontoAtacado(datPrimaryRs.Recordset.Fields("codigo").Value)
 
   txtDescAtacado = DescontoAtacado
    
   'totalmov = CCur(totalmov) - DescontoAtacado
   
    CalcularValorNota
End If


Timer2.Enabled = False
'Me.Enabled = False


TravarBotoes False


bRetornoGravarVenda = GravarVenda

'Me.Enabled = True
If bSituacaoTransacaoTef <> 2 Then
   TravarBotoes True
End If

Timer2.Enabled = True

cmdUpdate.Enabled = True
bProcessandoVenda = False

If Not bRetornoGravarVenda Then
   cmdUpdate.SetFocus
Else

    If tipodocumento <> "Venda" And vControleImpressao = False Then
       
       ImprimirComprovanteNaoFiscal
             
       
    End If
    If tipodocumento = "Venda" Then
       naofaz = "S"
       mensagem_tef "Sequência de Venda No : " & nSequenciaNotaEdicao, 5, True, "Venda DinnamuS"
       nSequenciaNotaEdicao = ""
    End If
    LimpaOrcamento
    Form1.mensagem_usuario = ""
    Me.Enabled = True
    cmdAdd_Click
End If

bProcessandoVenda = False

Exit Sub

bProcessandoVenda = False

UpdateErr:
MsgBox Err.Description & " - DinnamuS"
Form1.mensagem_usuario = ""

vEfetivandoVenda = False


End Sub
Sub LimpaOrcamento()
On Error GoTo skdjsdjsk

datPrimaryRs.RecordSource = "select * from dadosorc where codigo=0"
datPrimaryRs.Refresh

data1.RecordSource = "select * from itensorc where codigo=0"
data1.Refresh

data5.RecordSource = "select * from pagtoorc where codigo=0"
data5.Refresh

data7.RecordSource = "select * from parcorc where codigo =0"
data7.Refresh

Exit Sub
skdjsdjsk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub cmdClose_Click()
On Error GoTo Erro

If bSituacaoTransacaoTef = 2 Then
   MsgBox "Não é possivel Fechar a venda neste modo " & vbCrLf & vbCrLf & "(TROCA DE FORMA DE PAGAMENTO CUPOM-TEF)." & vbCrLf & vbCrLf & "Caso deseje fecha-lo, CANCELE A VENDA. !!!!", vbExclamation
   dbgrid3.SetFocus
   SendKeys "{END}"
   Exit Sub
End If

Dim cStatus, T As String
  If MsgBox("Deseja sair do módulo de " & tipodocumento & " ?", vbYesNo + vbInformation) = vbYes Then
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
Function VerificaSomaDasParcelas(rstParcelas As ADODB.Recordset, rstFormasPagamento As ADODB.Recordset, nTotalVenda As Currency) As Boolean
On Error GoTo sdksjkdjs

Dim nTotalParcelas As Currency
Dim nValorCondicional As Currency
With rstFormasPagamento
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
                If rstFormasPagamento!destino = "** CONDICIONAL **" Then
                   nValorCondicional = nValorCondicional + rstFormasPagamento!valor
                End If
                .MoveNext
       Wend
    End If
End With

With rstParcelas
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
                 nTotalParcelas = nTotalParcelas + !valor
                 .MoveNext
       Wend
    End If
End With

If nTotalParcelas + nValorCondicional = nTotalVenda Then
    VerificaSomaDasParcelas = True
Else
    VerificaSomaDasParcelas = False
End If

Exit Function
sdksjkdjs:
MsgBox Err.Description
 
End Function

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
AcionaTeclasDeFuncao KeyCode, Shift, "Form_KeyUP"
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
 

If IIf(IsNull(Form1.lojaAtual.Recordset!horasemreserva), 0, Form1.lojaAtual.Recordset!horasemreserva) > 0 Then
    If (IIf(IsNull(Form1.lojaAtual.Recordset!ReservaDeCotacaoAutomatica), False, Form1.lojaAtual.Recordset!ReservaDeCotacaoAutomatica)) = True Then
      cmdReservar.Enabled = False
      cmdReservar.Caption = "RESERVADO"
    Else
      cmdReservar.Enabled = True
    End If
End If
  
 
 
dDaoDinnamus.AbrirConexaoUniversal True
If nCodigoOrcamentoConsultar = 0 Then
    If Not cc_ControleConcorrencia.Concorrencia_IniciarConexao() Then
       MsgBox "Não pode iniciar o controle de transacao", vbExclamation
    End If
End If

InicializaUI


If Form1.vFormulario = "Venda" And vECF = "Daruma Framework" Then
       
        naofaz = "daruma"
        frmStatusECF.lblDadosECF = vECF
        frmStatusECF.Show 1
        
        If Not frmStatusECF.bTesteOK Then
           MsgBox "Não foi possível realizar todos os teste no ECF.O Modo fiscal será finalizado", vbExclamation
           End
           Exit Sub
        End If
        
        If frmStatusECF.bMensagemErroECF Then
           MsgBox "ECF Daruma(Framework) não disponível. O módulo fiscal será finalizado", vbExclamation
           Unload frmStatusECF
           End
           Exit Sub
        End If
End If
    
Exit Sub
sjnsdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo djkdjk

If vECF = "Bematech MP20 FI" Then
   iRetorno = FechaPorta()
   If iRetorno = 0 Then
      MsgBox "Erro na tentativa de fechar porta " & cPorta, vbInformation, "Bematech"
   End If
ElseIf tipodocumento = "Venda" And vECF = "SWEDA MFD STxxxx" Then
       ECF_FechaPortaSerial
ElseIf tipodocumento = "Venda" And vECF = "Elgin X5,600,FIT" Then
       Elgin_FechaPortaSerial
End If

Set ceConsultarEstoque = Nothing
dDaoDinnamus.FechaConexaoUniversal False, True
Set dDaoDinnamus = Nothing


Exit Sub
djkdjk:
MsgBox Err.Description
Resume Next
End Sub


Private Sub gradedeprodutos_GotFocus()
Me.KeyPreview = False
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
        dbgLotes.Visible = False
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

Private Sub gradedeprodutos_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub Gradedeprodutos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo kjskdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = ConsultaLotesProduto(tabeladegrades.Recordset!ChaveUnica)
With rstTmp
     If .RecordCount > 0 Then
         dbgLotes.Visible = True
         Set dbgLotes.DataSource = rstTmp
         gradedeprodutos.Height = 1890
     Else
         Set rstTmp.DataSource = Nothing
         dbgLotes.Visible = False
         gradedeprodutos.Height = 3900
     End If
End With

Exit Sub
kjskdjskj:
MsgBox Err.Description

End Sub
 Function ConsultaLotesProduto(nIdProduto As Double) As ADODB.Recordset
 On Error GoTo DKFJDKJ


Dim cStringSQL As String
adoConsultas.RecordSource = "select lt.IdLote,lt.DataValidade,lt.DataFabricacao, fb.nome Fabricante , iglp.qtUnidadeProduto from lotes lt " & _
             " inner join fabricante fb on lt.Fabricante=fb.codigo " & _
             " inner join itensgradeproduto_lotes iglp on iglp.idLote=lt.idLote where iglp.qtUnidadeProduto > 0 and iglp.idProduto=" & nIdProduto & _
             " order by lt.DataValidade"
adoConsultas.Refresh
 
 Set ConsultaLotesProduto = adoConsultas.Recordset
 
 
 Exit Function
DKFJDKJ:
 MsgBox Err.Description
 End Function

Private Sub gradedevolver_GotFocus()
On Error GoTo kjdjkdkj

    If Not gradedevolver.AllowUpdate Then Exit Sub

    If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
    With ItensADevolver.Recordset
         If .RecordCount = 0 Then
            .AddNew
            !Idunico = GerarNovoCodigoTabela(ItensADevolver.ConnectionString, "itensdevolvidos")
            !Codigo = Val(datPrimaryRs.Recordset!Codigo)
            .Update
            .MoveFirst
         End If
    End With
    If AtualizaGradeDevolver = 0 Then
       ItensADevolver.Refresh
       AtualizaGradeDevolver = 1
    End If
    End If

Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedevolver_HeadClick(ByVal ColIndex As Integer)
If gradedevolver.Height = 1220 Then
   gradedevolver.Height = 2900
   dbgrid1.Visible = False
Else
    gradedevolver.Height = 1220
     dbgrid1.Visible = True
End If

 


End Sub

Private Sub gradedevolver_KeyPress(KeyAscii As Integer)
On Error GoTo errocampo
'Dim pProdutoSelecionado As Produto
Dim nNumeroLinha As Double

If Not gradedevolver.AllowUpdate Then Exit Sub

If KeyAscii = 13 Then

   
   
   If UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "DESCRICAO" And Not IsNull(ItensADevolver.Recordset!descricao) Then
      ItensADevolver.Recordset!descricao = Replace(Replace(ItensADevolver.Recordset!descricao, vbCr, ""), vbLf, "")
   End If
   PersisteItensDevolvidos
   
   If UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "DESCRICAO" Then
          
     If nOrdem = 0 Then
        If Len(Trim(ItensADevolver.Recordset!descricao)) > 0 Then
           nNumeroLinha = ItensADevolver.Recordset!Idunico
           
           Set pProdutoSelecionado = brMetodosDeNegocio.ConsultarProdutos(RetornaCodigoLojaMatriz(), ItensADevolver.Recordset!descricao, True, TABELAATIVA, , , , nFilialVenda, , , True)
           If pProdutoSelecionado.CP_Codigo > 0 Then
              If Not InserirItemNoGrid(ItensADevolver.Recordset, pProdutoSelecionado) Then
                 MsgBox "Não foi possível incluir o item selecionado!!!!", vbInformation
              Else
                 ItensADevolver.Refresh
                 ItensADevolver.Recordset.MoveFirst
                 ItensADevolver.Recordset.Find ("idunico=" & nNumeroLinha)
                 ReposicionaCursorGrid
                 Exit Sub
              End If
           Else
             If Len(Trim(brMetodosDeNegocio.msg)) > 0 Then
                MsgBox brMetodosDeNegocio.msg, vbInformation
             End If
             Exit Sub
           End If
        Else
          Exit Sub
        End If
    End If
          
   
   ElseIf UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "DESCP" Or UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "DESCV" Then
          
          Dim nRetornoProcessarDesconto As Integer
          nNumeroLinha = ItensADevolver.Recordset!Idunico
          nRetornoProcessarDesconto = ProcessarDescontoPercentual(ItensADevolver.Recordset, IIf(UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "DESCP", 1, 2))
          If nRetornoProcessarDesconto = 0 Then
             MsgBox "Não foi possível processar o desconto", vbInformation
             Exit Sub
          ElseIf nRetornoProcessarDesconto = 2 Then 'Desconto não autorizado
                 ItensADevolver.Refresh
                 With ItensADevolver.Recordset
                      .MoveFirst
                      .Find ("idunico=" & nNumeroLinha)
                 End With
          End If
   
   End If
   
    gradedevolver_KeyUp 13, 0
     For i = gradedevolver.Col To gradedevolver.Columns.Count - 1
       If UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "TABELA" Or UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "TOTAL" Then
           SendKeys "{down}" + "{home}"
           Exit For
       Else
            If gradedevolver.Columns(i).Locked Or Not gradedevolver.Columns(i).Visible Then
               SendKeys "{right}"
            Else
                 If UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = Form1.lojaAtual.Recordset!UltimoCampoGridCotOrcVenda Then
                    SendKeys "{down}" + "{home}"
                 Else
                    
                    If gradedevolver.Columns(i + 1).Locked Or Not gradedevolver.Columns(i + 1).Visible Then
                       SendKeys "{down}" + "{home}"
                    Else
                       SendKeys "{right}"
                    End If
                 End If
                 Exit For
            End If
       End If
   
   Next
   
   
   
ElseIf KeyAscii = 27 Then
       KeyAscii = 0
       cmdClose_Click
       Exit Sub

ElseIf (KeyAscii >= 32 Or KeyAscii = vbKeyBack) Then
        If UCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "PRECO" Then
            If VerificaAcesso("MudarPreco", , True) = 0 Then
               KeyAscii = 0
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

Function VerificaQuantidadeEmEstoque_Orcamento(nProduto As Double, nFilial As Integer, nCodigoVenda As Double, nIDLinha As Double) As Currency
On Error GoTo kjskdjskj
Dim dDaoDinnamus2 As New DAO_DinnamuS.conexao
Dim rstTmp As ADODB.Recordset
Dim nQtEstoque As Currency
Dim cStringSQL As String

dDaoDinnamus2.AbrirConexaoUniversal True

cStringSQL = "select isnull(estoqueinicial,0) Estoque from Itensgradeproduto es where chaveunica=" & nProduto

Set rstTmp = dDaoDinnamus2.GerarResultSet(cStringSQL)

With rstTmp
    If .RecordCount > 0 Then
       nQtEstoque = !estoque
    End If
End With

cStringSQL = "select isnull(sum(quantidade),0) quantidade from itensorc where CODPROD=" & nProduto & " AND  Codigo=" & nCodigoVenda & " and idunico<>" & nIDLinha

Set rstTmp = dDaoDinnamus2.GerarResultSet(cStringSQL)
With rstTmp
     If .RecordCount > 0 Then
        nQtEstoque = nQtEstoque - !Quantidade
     End If
End With

VerificaQuantidadeEmEstoque_Orcamento = nQtEstoque

Exit Function
kjskdjskj:
MsgBox Err.Description

End Function
Private Sub gradedevolver_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo
Debug.Print KeyCode

If KeyCode = vbKeyDown Then
   If gradedevolver.EditActive Then
      If ItensADevolver.Recordset.AbsolutePosition > 0 Then
         If IsNull(ItensADevolver.Recordset!codprod) Then Exit Sub
      End If
      PersisteItensDevolvidos
      gradedevolver_KeyUp 13, 0
      gradedevolver.Row = gradedevolver.Row + 1
      SendKeys "{right}" + "{left}"
   End If
   Exit Sub
ElseIf KeyCode = vbKeyUp Then
   If gradedevolver.Row > 0 Then
      If gradedevolver.EditActive Then
         PersisteItensDevolvidos
         gradedevolver_KeyUp 13, 0
         gradedevolver.Row = gradedevolver.Row - 1
         SendKeys "{right}" + "{left}"
      End If
   End If
   
   Exit Sub
ElseIf KeyCode = 13 Then
    With ItensADevolver.Recordset
         If gradedevolver.Col >= 0 Then
         If .AbsolutePosition > 0 Then
             If !Quantidade > 9999 Then
                 MsgBox "Quantidade informada invalida", vbInformation
                 !Quantidade = 0
                 .Update
                 .Requery
                 SendKeys "{0}"
                 Exit Sub
             End If
             
              If Not IsNull(!Quantidade) And Not IsNull(!Preco) Then
               nPrecoProdutoComDesconto = RetornaValorDescontoItem(!Preco, !descp)
               nDescontoItem = Round2(CStr(!Preco * (!descp / 100)), 2) * !Quantidade
               !descv = nDescontoItem
               If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then
                  If cTipoMetodoCalculoTotal = "Arredondamento" Then
                    !Total = Round2(CStr((!Preco * !Quantidade) - nDescontoItem), Form1.lojaAtual.Recordset!Arredondamento_desc)
                  Else
                    !Total = Truncamento(!Preco * !Quantidade) - nDescontoItem
                  End If
                  
               Else
                  !Total = IIf(nDescontoItem > 0, Int((!Quantidade * !Preco) - (nDescontoItem)), Round2((!Quantidade * !Preco) - nDescontoItem, 2))
                   End If
               .Update
             End If
             
             
         End If
         
         End If
    End With
Else
   If KeyCode <> vbKeyEscape Then AcionaTeclasDeFuncao KeyCode, Shift, ""
End If
 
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
    

       
       totalmov = CCur(totalmov) - CalcularFracaoEAtualizar()
    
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
  ItensADevolver.Recordset!Idunico = GerarNovoCodigoTabela(ItensADevolver.ConnectionString, "itensdevolvidos")
  ItensADevolver.Recordset!Codigo = Txtfields(0)
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub gradedevolver_RowColChange(LastRow As Variant, ByVal LastCol As Integer)

On Error GoTo DKFJDKFJDK

List1.Visible = False
If gradedevolver.Visible Then
    gradedevolver.SetFocus
    If gradedevolver.Col = 0 Then
       gradedevolver.Col = 1
       Exit Sub
    End If
End If
If LastCol >= 0 Then
   If (gradedevolver.Columns(gradedevolver.Col).Locked Or _
      Not gradedevolver.Columns(gradedevolver.Col).Visible) And _
      gradedevolver.Columns(LastCol).DataField = "descricao" And _
      gradedevolver.Columns(gradedevolver.Col).DataField <> "nomemov" Then
      
      gradedevolver.Col = RetornaCodigoColuna_Grid_ItensVendidos("quantidade")
      
   ElseIf (gradedevolver.Columns(gradedevolver.Col).Locked Or _
      Not gradedevolver.Columns(gradedevolver.Col).Visible) And _
      gradedevolver.Columns(LastCol).DataField = "quantidade" And _
      gradedevolver.Columns(gradedevolver.Col).DataField <> "nomemov" Then
      
      
      gradedevolver.Col = RetornaCodigoColuna_Grid_ItensVendidos("descricao")
      
   ElseIf LCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "codtam" Or _
          LCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "idlote" Or _
          LCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "nomecor" Or _
          LCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "unidade" Or _
          LCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "total" Or _
          LCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "estoqueok" Or _
          LCase(gradedevolver.Columns(gradedevolver.Col).DataField) = "tabela" Then
          
          gradedevolver.Col = RetornaCodigoColuna_Grid_ItensVendidos("descricao", gradedevolver)
          
   End If
End If
    
Exit Sub
DKFJDKFJDK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub grdDataGrid_GotFocus()
Me.KeyPreview = False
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
            If .AbsolutePosition > 0 Then
                Exit Sub
                If .RecordCount > 0 Then
                   .MoveFirst
                   .Find ("codforma=" & data11.Recordset!Codigo)
                   If Not .EOF Then
                       'MsgBox "Esta forma de pagamento ja foi utilizada. Favor selecionar outra", vbInformation
                       Exit Sub
                   End If
                End If
            End If
         End With
    End If

Exit Sub
ssj:
MsgBox Err.Description
Resume Next
End Sub

Function VerificarSeEncomenda(nCodigoVenda As Double) As Boolean
On Error GoTo ssj:

If dDaoDinnamus.GerarResultSet("select 1 from itensorc where  not situacaoencomenda is null and codigo=" & nCodigoVenda).RecordCount > 0 Then
    VerificarSeEncomenda = True
End If
Exit Function

ssj:
MsgBox Err.Description
End Function
Function VerificarSeEncomendaEntregue(nCodigoVenda As Double) As Boolean
On Error GoTo ssj:

Dim nTotalItensEncomendados As Integer
Dim nTotalItensEncomendadosEntregues As Integer
nTotalItensEncomendados = dDaoDinnamus.GerarResultSet("select 1 from itensorc where  not situacaoencomenda is null and codigo=" & nCodigoVenda).RecordCount
nTotalItensEncomendadosEntregues = dDaoDinnamus.GerarResultSet("select 1 from itensorc where  not dataentrega is null and codigo=" & nCodigoVenda).RecordCount

If nTotalItensEncomendados = nTotalItensEncomendadosEntregues Then
    VerificarSeEncomendaEntregue = True
End If
Exit Function

ssj:
MsgBox Err.Description
End Function


Function VerificarSeEncomendaFoiRecebida(nCodigoVenda As Double) As Boolean
On Error GoTo ssj:
Dim nTotalNotal As Currency
Dim nTotalRecebido As Currency

nTotalNotal = dDaoDinnamus.GerarResultSet("select  isnull(sum(io.liquido),0) - isnull(max(do.desconto),0)  totalnota from itensorc io inner join dadosorc do on io.codigo=do.codigo where io.codigo=" & nCodigoVenda).Fields("totalnota").Value
nTotalRecebido = dDaoDinnamus.GerarResultSet("select  isnull(sum(po.valor),0) totalrec from pagtoorc po inner join dadosorc do on po.codigo=do.codigo where po.destino <>'** ENCOMENDA **' and po.codigo=" & nCodigoVenda).Fields("totalrec").Value
If nTotalNotal = nTotalRecebido Then
   VerificarSeEncomendaFoiRecebida = True
End If

Exit Function

ssj:
MsgBox Err.Description
End Function


Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skjkjkjk
If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If

If KeyCode = 13 Then
    data5.Refresh
    With data5.Recordset
        If Not VerificarSeEncomenda(datPrimaryRs.Recordset!Codigo) And data11.Recordset.Fields("destino") = "** ENCOMENDA **" Then
            MsgBox "Esta forma de pagamento é exclusiva da encomenda", vbExclamation
            Exit Sub
        End If

        If .RecordCount > 0 Then
            If VerificaSeEVendaFaturada() Then
               MsgBox "A venda faturada não permite outra forma de pagamento", vbExclamation
               Exit Sub
            End If
            .MoveFirst
            .Find ("codforma=" & data11.Recordset!Codigo)
            'If Not .EOF Then
            '    MsgBox "Esta forma de pagamento ja foi utilizada. Favor selecionar outra", vbInformation
            '    Exit Sub
            'End If
        End If
     End With
    Dim nQtParcelasAutomatica As Integer
    
    nQtParcelasAutomatica = IIf(IsNull(data11.Recordset!juros), 1, data11.Recordset!juros)
    
    dPrimeiroVencimento = CDate("01/01/01")
    nParcelasAReceber = 0
    'If data11.Recordset!utilizacheque = "N" Then  ' UtilizaCheque - Controla o detalhamento de parcelas
       naofaz = "S"
       DetalheForma.nDiasIntervalo = IIf(IsNull(data11.Recordset!intervalo), 30, data11.Recordset!intervalo)
       DetalheForma.vFormulario = "Orçamento"
       DetalheForma.vTipoPagamento = data11.Recordset!destino
       DetalheForma.nQTParcelaAuto = nQtParcelasAutomatica
       DetalheForma.Show 1
       If dPrimeiroVencimento = CDate("01/01/01") Or nParcelasAReceber = 0 Then
          Exit Sub
       End If
    'End If
       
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
       ' Dim nQtPacr
    With Orcamento.data5.Recordset 'Adciona no pagtoorc
        
        .AddNew
        !Idunico = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "pagtoorc")
        !Codigo = Orcamento.Txtfields(0)
        !CodForma = data11.Recordset!Codigo 'data11 -> TiposdePagamentos
        !Forma = data11.Recordset!GRUPOFORMA
        !loja = Form1.lojaAtual.Recordset!Codigo
        !GRUPOFORMA = data11.Recordset!descricao
        !TEF = data11.Recordset!TEF
        !idforma = data11.Recordset!ChaveUnica
        !valor = Orcamento.totalmov
        !datafat = date
        !parcelas = nParcelasAReceber
        !destino = data11.Recordset!destino
        !Cartao = data11.Recordset!Cartao
        !avista = data11.Recordset!avista
        !letra = data11.Recordset!letra
        !usarcnfv = IIf(IsNull(data11.Recordset!usarcnfv), False, data11.Recordset!usarcnfv)
        
        !geradorparcelas = data11.Recordset!utilizacheque
        Orcamento.data5.Recordset.Update
        Orcamento.data5.Recordset.MoveLast
        
        nIdUnicoPgto = !Idunico
        cTipoDoc = data11.Recordset!tipodoc
        cDestino = data11.Recordset!destino
        nCartao = data11.Recordset!Cartao
        cAvista = data11.Recordset!avista
    
    End With
    Orcamento.data5.Recordset.Update
    
    If Orcamento.data5.Recordset.RecordCount > 0 And Orcamento.data5.Recordset.AbsolutePosition + 1 = 0 Then
        Orcamento.data5.Recordset.MoveLast
    End If
    
    Orcamento.data5.Recordset!Forma = data11.Recordset!GRUPOFORMA
    Orcamento.data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
    Orcamento.data5.Recordset!dias = 0
    Orcamento.data5.Recordset!datafat = date
    cControle = data5.Recordset!Idunico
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
            
    If "N" = "N" Then
        
        nParcelasAtual = 1
        nValorParcela = Round2(CStr(nValorParcelado / nParcelasAReceber), 2)
        nValorDiferenca = Round2(CStr(nValorParcelado - (nValorParcela * nParcelasAReceber)), 2)
        cControleCheque = Orcamento.Txtfields(0) & "-" & cControle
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
                
                data4.RecordSource = "select * from clientes where codigoclienteresp is null and  (" & IIf(Len(Trim(cCodigoCartao)) > 0, " cartaofidelidade='" & Replace(cCodigoCartao, "-C", "") & "'", "codigo=" & Txtfields(2)) & " ) and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
                data4.Refresh
                data4.Recordset.MoveFirst
                If Not IsNull(data4.Recordset!CPF) Then
                   cCPF = data4.Recordset!CPF
                Else
                   cCPF = ""
                End If
                Incluir_cheque Orcamento.Txtfields(0), nParc, emissao, dDataVencimento, nValorParcela, dbcombo1, dbcombo1, cCPF, cCPF, Txtfields(2), cControle
                naofaz = "S"
            End If
            
            Incluir_Parcorc Orcamento.Txtfields(0), nParc, dDataVencimento, nValorParcela, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
            nParc = nParc + 1
            nParcelasAtual = nParcelasAtual + 1
        Wend
        'If nValorDiferenca > 0 Then
        '    With data7.Recordset
        '          If .RecordCount > 0 Then
        '             .MoveFirst
        '             nParcelaAtual = 0
        '
        '              While Not .EOF
        '                If !controle = cControle Then
        '                   nParcelaAtual = nParcelaAtual + 1
        '                End If
        '                If nParcelaAtual = nParcelasAReceber Then
        '                   !valor = !valor + nValorDiferenca
        '                   .Update
        '                End If
        '                .MoveNext
        '             Wend
        '          End If
        '    End With
        'End If
    Else
        Dim nValorDistribuido As Currency
        Dim nValorParcelaCalc As Currency
        With tabparcelas.Recordset
            If .RecordCount > 0 Then
                cControleCheque = Orcamento.Txtfields(0) & "-" & cControle
                .MoveFirst
                While Not .EOF
                nDias = Val(!dias)
                nPerc = !Percentual
                cTipo = "" ' Duplicata normal
                nValorParcelaCalc = Round2(CStr(nValorParcelado * (Val(nPerc) / 100)), 2)
                nValorDistribuido = nValorDistribuido + nValorParcelaCalc
                If .AbsolutePosition = .RecordCount Then
                    If nValorDistribuido > nValorParcelado Then
                       nValorParcelaCalc = nValorParcelaCalc - (nValorDistribuido - nValorParcelado)
                    Else
                       nValorParcelaCalc = nValorParcelaCalc + (nValorParcelado - nValorDistribuido)
                    End If
                End If
                If cDestino = "Cheques Recebidos" Then
                    data4.RecordSource = "select * from clientes where codigoclienteresp is null and codigo=" & Val(Txtfields(2))
                    data4.Refresh
                    data4.Recordset.MoveFirst
                    If Not IsNull(data4.Recordset!CPF) Then
                        cCPF = data4.Recordset!CPF
                    Else
                       cCPF = ""
                    End If
                    
                    Incluir_cheque Orcamento.Txtfields(0), nParc, emissao, DateAdd("d", Val(nDias), Orcamento.MaskEdBox1), nValorParcelaCalc, dbcombo1, dbcombo1, cCPF, cCPF, Txtfields(2), cControle
                    naofaz = "S"
                End If
                Incluir_Parcorc Orcamento.Txtfields(0), nParc, DateAdd("d", Val(nDias), Orcamento.MaskEdBox1), nValorParcelaCalc, cControle, cTipo, cTipoDoc, cDestino, nCartao, cAvista
                
                nParc = nParc + 1
                .MoveNext
                Wend
            End If
        End With
    End If
    
    If cDestino = "Cheques Recebidos" Then
        
       naofaz = "S"
       ChequesOrc.vFormulario = ""
       ChequesOrc.cAnulaLoadEvent = "N"
       ChequesOrc.cCodigoOrc = cControleCheque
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
skjkjkjk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub Alterar_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista)
On Error GoTo kdjskjsd

        With Orcamento.data7.Recordset
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Incluir_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista)
On Error GoTo kdjskjsd

        With Orcamento.data7.Recordset
             .AddNew
             !Codigo = cOrcamento
             !Idunico = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "parcorc")
             !loja = Form1.lojaAtual.Recordset!Codigo
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
        
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub
Private Sub Incluir_cheque(ByVal cOrc, ByVal nParcela, ByVal dEmisao, ByVal dDepositar, ByVal nValor, ByVal cNomeCliente, ByVal cTitular, ByVal cCPFCliente, ByVal cCPFtitular, ByVal cCodCliente, ByVal cControle)
On Error GoTo skdjskj

          With ChequesOrc.datPrimaryRs.Recordset
               .AddNew
               !chaveid = GerarNovoCodigoTabela(dDaoDinnamus.GetObjetoConexao.ConnectionString, "chequesorcamento")
               !orc = cOrc & "-" & cControle
               !parcela = nParcela
               !depositar = dEmisao
               !depositar = dDepositar
               !valor = nValor
               !NomeCliente = cNomeCliente
               !titular = cTitular
               !cpftitular = cCPFCliente
               !CPFCLIENTE = cCPFtitular
               !CodCliente = cCodCliente
               !controle = cControle
               .Update
           End With
Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub grdDataGrid_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub MaskEdBox1_GotFocus()
On Error GoTo Erro
            MaskEdBox1.Mask = "99/99/99"
            MaskEdBox1.SelStart = 0
            MaskEdBox1.SelLength = 8
            
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
On Error GoTo Erro
            If KeyAscii = 13 Then
               Txtfields(3).SetFocus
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
    
    'If Not IsDate(MaskEdBox1) Then
    '   MsgBox "Data invalida !!!", vbInformation, Me.Caption
    '   MaskEdBox1 = date
    'End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox2_GotFocus()
Txtfields(3).SetFocus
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
    If data7.Recordset.RecordCount = 0 Then
       SendKeys "{tab}"
       Exit Sub
    End If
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


Private Sub MaskEdBox3_LostFocus()
On Error GoTo Erro
    MaskEdBox3.Mask = ""
    MaskEdBox3 = ""
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then MaskEdBox1.SetFocus
End Sub

Private Sub modocheckout_GotFocus()
On Error GoTo Erro
    
   ' If dbgrid1.Enabled = True Then
   '     dbgrid1.SetFocus
   '     SendKeys "{home}" + "{enter}"
   ' End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub mskFracao_KeyPress(KeyAscii As Integer)
KeyAscii = 0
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
    
        Dim rstTmpAbrirCx As New ADODB.Recordset
        
        Set rstTmpAbrirCx = dDaoDinnamus.GerarResultSet("select * from abrircaixa where controlecx='" & vCodigoControleCX & "' and tipooperacao='F'")
    
        If rstTmpAbrirCx.RecordCount > 0 Then
           MsgBox "O caixa atual esta fechado", vbInformation, "Caixa fechado"
           Limpa_Erros_Venda_Orcamento = False
           Exit Sub
        End If
     
    
        naofaz = "S"
        PagarDoc.nFilial = nFilialVenda
        PagarDoc.cControleCaixa = vCodigoControleCX
        PagarDoc.nCodigoOpCaixa = CodOperadorCaixa
        PagarDoc.nCodigoObjetoCaixa = cCodCaixa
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

    
    
    If Not cmdUpdate.Enabled Then Exit Sub
    
    If Len(Txtfields(3)) > 0 Then
        If CCur(IIf(Len(Trim(totalmov)) = 0, 0, totalmov)) = 0 Then
            Perdescnota = "0"
            DescNota = "0"
            dbgrid1.SetFocus
            Exit Sub
        Else
            If tipodocumento = "Cotação" Then
            
              nValorDescontoMaximo = Round2(CStr(VerificaDescontoDosItens()), 2)
              'DescNota = Round2(nValorDescontoMaximo, 2)
              'Perdescnota = Round2((100 * nValorDescontoMaximo) / CCur(IIf(Len(Trim(totalbruto)) = 0, "0", totalbruto)), 2)
            End If
            'Perdescnota.SelLength = Len(Perdescnota)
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

Function SomaOValorDosDescontos() As Currency
On Error GoTo dkjfdkfjk
nValorDescItens = 0
nValorBrutoSemDesconto = 0
nTotalDescItems = 0
With data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
             If Not IsNull(!codprod) And Not IsNull(!Preco) And Not IsNull(!Quantidade) Then
                If IsNull(!descv) Then
                   nValDescItem = 0
                Else
                   If Len(Trim(!descv)) = 0 Then
                      nValDescItem = 0
                   Else
                      nValDescItem = IIf(IIf(IsNull(data1.Recordset!permitidodesconto), "N", data1.Recordset!permitidodesconto) = "S", 0, !descv)
                   End If
                End If
                nTotalDescItems = nTotalDescItems + nValDescItem
                nValorBrutoSemDesconto = nValorBrutoSemDesconto + (!Preco * !Quantidade)
             End If
             .MoveNext
        Wend
        nDescSubtotal = CCur(DescNota)
        
        vNumerador = ((nDescSubtotal + nTotalDescItems) * 100)
        If vNumerador <> 0 And nValorBrutoSemDesconto <> 0 Then
             nDescTotalNotal = Round2(vNumerador / nValorBrutoSemDesconto, 2)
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
nValorDescontoTotal = 0
With data1.Recordset
If .RecordCount > 0 Then
   .MoveFirst
   nValorBrutoSemDesconto = 0
   While Not .EOF
             If Not IsNull(!codprod) And Not IsNull(!Preco) And Not IsNull(!Quantidade) Then
                If IsNull(!descv) Then
                   nValDescItem = 0
                Else
                   If Len(Trim(!descv)) = 0 Then
                      nValDescItem = 0
                   Else
                      nValDescItem = !descv
                   End If
                End If
                nValorBrutoSemDesconto = nValorBrutoSemDesconto + (!Preco * !Quantidade)
                nValorDescontoTotal = nValorDescontoTotal + nValDescItem
             End If
            .MoveNext
   Wend
    If (nValorBrutoSemDesconto) > 0 Then
        
    
        nDescontoRestante = LimiteDeDescontoParaUsuario(CDbl(CodUsuario)) - ((100 * nValorDescontoTotal) / nValorBrutoSemDesconto)
    
        VerificaDescontoDosItens = Round2(nValorBrutoSemDesconto * (nDescontoRestante / 100), 2)
    End If
End If
End With


Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
End Function
Private Sub Perdescnota_LostFocus()
On Error GoTo FimDesconto

    
    If Len(Trim(totalbruto)) > 0 Then
       If CCur(totalbruto) = 0 Then
          DescNota = "0"
          Perdescnota = "0"
       Else
        If Len(Perdescnota) > 0 Then
             
             datPrimaryRs.Recordset!Desconto = 0
             Persistir_DatPrimaryRS True
             If gradedevolver.Visible = True And ItensADevolver.Recordset.RecordCount > 0 Then
                 DescNota = Round2(((CCur(totalbruto) - CCur(IIf(IsNumeric(totalbruto2) = False, 0, totalbruto2))) * CCur(Perdescnota)) / 100, 2)
             Else
                 DescNota = Round2((CCur(totalbruto) * CCur(Perdescnota)) / 100, 2)
             End If
             
         End If
        End If
    End If
    If DescNota.Enabled Then
       DescNota.SetFocus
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

 
Function VerificarSeVendaEstaEmUnificaca(nCodigoVenda As Double) As Boolean
On Error GoTo skdjskjdk
Dim cSQL As String

cSQL = "select * from " & _
    "dadosunificacao du " & _
        "inner join notasunificadas nu " & _
            "on du.docgerado=nu.docgerado " & _
    "where du.feito='S' and nu.nota=" & nCodigoVenda
    
If dDaoDinnamus.GerarResultSet(cSQL).RecordCount > 0 Then
    VerificarSeVendaEstaEmUnificaca = True
End If
    
    
Exit Function
skdjskjdk:
MsgBox Err.Description
End Function
Private Sub reimprimir_Click()
On Error GoTo eorirk
Dim bCarne As Boolean
Dim bUnificacao As Boolean


nRet = CStr(ConsultarCotacao("Reimprimir Nota/Carne/Cupom", Me.Top + 4500, Me.Left + 200))

If IsNumeric(nRet) And CDbl(nRet) > 0 Then
   datPrimaryRs.RecordSource = "select * from dadosorc where codigo=" & Val(Trim(nRet)) & " and recebido ='S' and loja=" & Form1.lojaAtual.Recordset!Codigo
   datPrimaryRs.Refresh
   If datPrimaryRs.Recordset.RecordCount > 0 Then
        If MsgBox("Deseja reimprimir nota Nº " & nRet & " ?", vbYesNo, "Reimpressão DA NOTA") = vbYes Then
           ImprimeOrcamentoModoTexto (1)
        End If
        If UCase(tipodocumento) = "ORÇAMENTO" Then
            
            If data7.Recordset.RecordCount > 0 Then
               data7.Recordset.MoveFirst
               data7.Recordset.Find "tipodoc='Carnê'"
               If Not data7.Recordset.EOF Then
                  bCarne = True
               End If
            End If
            If bCarne Then
                If MsgBox("Deseja reimprimir Carne Nº " & nRet & " ?", vbYesNo, "Reimpressão DO CARNE") = vbYes Then
                   ImprimeCarne
                End If
            End If
        End If
        
        bUnificacao = VerificarSeVendaEstaEmUnificaca(CDbl(nRet))
        
        If UCase(tipodocumento) = "VENDA" Then
           If MsgBox("Deseja Reimprimir Cupom Fiscal Nº " & nRet & " ?" & vbCrLf & vECF, vbYesNo, "Reimpressão do Cupom Fiscal") = vbYes Then
               
              If vECF = "Bematech MP20 FII" Then
                     nRet = CupomBematech(True, , , bUnificacao)
              ElseIf vECF = "SWEDA MFD STxxxx" Then
                    nRet = CupomSWEDA(True)
               ElseIf vECF = "Elgin X5,600,FIT" Then
                    nRet = CupomElgin(True)
              ElseIf vECF = "Daruma" Then
                     nRet = CupomDaruma()
              ElseIf vECF = "Daruma Framework" Then
                     nRet = CupomDarumaFramework("", "", True)
              ElseIf vECF = "NCR" Then
                     nRet = CupomNCR()
              ElseIf vECF = "Bematech MP20 FI" Then
                     nRet = CupomBematech_MP20FI()
              
              End If
           End If
        End If
        cmdAdd_Click
        Exit Sub
    Else
      MsgBox "Informação digitada não foi encontrada", vbInformation
    End If
             
ElseIf CDbl(nRet) = 0 Then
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
                cmdadd.SetFocus
                'Dim bCarne As Boolean
                If data7.Recordset.RecordCount > 0 Then
                   data7.Recordset.MoveFirst
                   data7.Recordset.Find "tipodoc='Carnê'"
                   If Not data7.Recordset.EOF Then
                      bCarne = True
                   End If
                End If
             
             If bCarne Then
                If MsgBox("Deseja Carne Nº " & nRet & " ?", vbYesNo, "Reimpressão DO CARNE") = vbYes Then
                   ImprimeCarne
                End If
             End If
          End If
          If UCase(tipodocumento) = "VENDA" Then
             If MsgBox("Deseja Reimprimir Cupom Fiscal Nº " & nRet & " ?" & vbCrLf & vECF, vbYesNo, "Reimpressão do Cupom Fiscal") = vbYes Then
                bUnificacao = VerificarSeVendaEstaEmUnificaca(CDbl(codorc))
             
                If vECF = "Bematech MP20 FII" Then
                       nRet = CupomBematech(True, , , bUnificacao)
                ElseIf vECF = "Daruma" Then
                       nRet = CupomDaruma()
                ElseIf vECF = "NCR" Then
                       nRet = CupomNCR()
                ElseIf vECF = "Elgin X5,600,FIT" Then
                    nRet = CupomElgin(True)
                ElseIf vECF = "SWEDA MFD STxxxx" Then
                    nRet = CupomSWEDA(True)
                ElseIf vECF = "Bematech MP20 FI" Then
                       nRet = CupomBematech_MP20FI()
                ElseIf vECF = "Daruma Framework" Then
                       nRet = CupomDarumaFramework("", "", True)
      
                
                End If
             End If
          End If
          'datPrimaryRs.RecordSource = "select * from dadosorc where codigo=null"
          'datPrimaryRs.Refresh
          cmdAdd_Click
          Exit Sub
       End If
    End If
ElseIf nRet = -1 Then
     MsgBox "Informação digitada não foi encontrada", vbInformation
End If
        
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub RGCLIENTE_KeyPress(KeyAscii As Integer)
On Error GoTo skjdaskjd
        If KeyAscii = 13 Then
        
           data4.RecordSource = "SELECT * FROM CLIENTES WHERE  codigoclienteresp is null and  " & cbTipoBuscaCliente & "='" & Trim(RGCLIENTE) & "' AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
           data4.Refresh
           
           With data4.Recordset
                If .RecordCount = 0 Then
                    MsgBox cbTipoBuscaCliente & " não cadastrado !!!!!!", vbInformation
                    CPFCLIENTE = ""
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


Private Sub RGCLIENTE_KeyUp(KeyCode As Integer, Shift As Integer)
'AcionaTeclasDeFuncao KeyCode, Shift
End Sub

Private Sub tabelaPrecoAtiva_KeyUp(KeyCode As Integer, Shift As Integer)
  On Error GoTo skjsdjksd
  
  
     If KeyCode = 13 Then
         
         tabelaPrecoAtiva_LostFocus
     End If
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
 

End Sub
Sub DefineTabelaPrecoPadrao()
On Error GoTo jskdjsk

        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE isnull(ocultar,0)=0 and loja=" & RetornaCodigoLojaMatriz()
        tabeladepreco.Refresh
        tabeladepreco.Recordset.MoveFirst
        
        TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
        tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        
Exit Sub
jskdjsk:
MsgBox Err.Description
End Sub
Function CodigoNota(Optional pProduto As Produto) As String
On Error GoTo sdksjdksjk
Dim cCodMerc As String
                 
 If Form1.lojaAtual.Recordset!campoimpressonota = "CODIGO SEQUENCIAL" Then
    cCodMerc = pProduto.CP_Codigo
 ElseIf Form1.lojaAtual.Recordset!campoimpressonota = "CODIGO BARRA INT." Then
        If pProduto.IG_CodBarraInt <> "" Then
           cCodMerc = pProduto.IG_CodBarraInt
        Else
           cCodMerc = "<*sn*>"
        End If
 ElseIf Form1.lojaAtual.Recordset!campoimpressonota = "CODIGO BARRA FORNECEDOR" Then
        If pProduto.IG_CodBarraForn <> "" Then
           cCodMerc = pProduto.IG_CodBarraForn
        Else
           cCodMerc = "<*sn*>"
        End If
Else
     If pProduto.IG_Referencia <> "" Then
           cCodMerc = pProduto.IG_Referencia
        Else
           cCodMerc = "<*sn*>"
        End If

End If
CodigoNota = cCodMerc

Exit Function
sdksjdksjk:
MsgBox Err.Description


End Function



Private Sub Text1_GotFocus()
Me.KeyPreview = False
End Sub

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
          
          If vVendaSemEstoque = False Then
             If VerificaQuantidadeEmEstoque_Orcamento(tabeladegrades.Recordset!ChaveUnica, nFilialVenda, Txtfields(0), data1.Recordset!Idunico) <= 0 Then
                MsgBox "Quantidade insuficiente no Estoque !!!!", vbInformation, "DinnamuS"
                Exit Sub
             End If
             
          End If
          If IsNull(tabeladegrades.Recordset!Venda) Then
             nPrecoVenda = 0
          Else
             nPrecoVenda = Round2(tabeladegrades.Recordset!Venda, 2)
          End If
          .Update
          !Codigo = Orcamento.Txtfields(0)
          !codprod = tabeladegrades.Recordset!ChaveUnica
          !st = Trim(data10.Recordset![tributaçãoicms])
          nValorCusto = IIf(IsNull(data10.Recordset!ULTIMOPRECO), 0, data10.Recordset!ULTIMOPRECO)
          !CUSTO = nValorCusto
          !nomecor = tabeladegrades.Recordset!COR
          !codtam = tabeladegrades.Recordset!Tamanho
          !descricao = data10.Recordset!nome
          !nome_impresso = IIf(IsNull(data10.Recordset!nomeimpresso), "", data10.Recordset!nomeimpresso)
          If IsNull(data10.Recordset!percentualdeicms) = False Or data10.Recordset!percentualdeicms > 0 Then
             cicmsp = data10.Recordset!percentualdeicms
          Else
             cicmsp = "17"
          End If
          !Quantidade = 1
          nPerDecPerm = 0
          nDescPreco = 0
          If Not IsNull(data10.Recordset!PermitirDesconto) Then
          If data10.Recordset!PermitirDesconto Then
              nPerDecPerm = IIf(IsNull(data10.Recordset!descPermitido), 0, data10.Recordset!descPermitido)
              nDescPreco = Round2(nPrecoVenda * (nPerDecPerm / 100), 2)
          End If
              !permitidodesconto = "S"
          Else
              !permitidodesconto = "N"
          
          End If
          If dbgLotes.Visible = True Then
             !idLote = dbgLotes.Columns(0)
          End If
          
          !descp = nPerDecPerm
          !descv = Round2(nDescPreco, 2)
          !Preco = nPrecoVenda
          !nome_impresso = IIf(IsNull(data10.Recordset!nomeimpresso), "", data10.Recordset!nomeimpresso)
          !st = data10.Recordset![tributaçãoicms]
          !ICMS = cicmsp
          !Precooriginal = nPrecoVenda
          If Form1.lojaAtual.Recordset!Arredondamento_desc > 0 Then
             !Total = nPrecoVenda - nDescPreco
          Else
            
            !Total = IIf(nDescPreco > 0, Int(nPrecoVenda - nDescPreco), nPrecoVenda)
          End If
          !tabela = tabelaPrecoAtiva
          If Not IsNull(data10.Recordset!Unidade) Then
              !Unidade = data10.Recordset!Unidade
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
          dbgLotes.Visible = False
          dbgrid1.SetFocus
          
          If UCase(tipodocumento) = "COTAÇÃO" Then
              If Form1.lojaAtual.Recordset!EstiloCotacao = True Then
                 SendKeys "{DOWN}"
              Else
                 SendKeys "{right}" + "{right}" + "{right}" + "{right}" + "{right}"
              End If
          Else
              If fltControleEstoque.Value = 0 Then
                 SendKeys "{right}" + "{right}" + "{right}" + "{right}" + "{right}"
              Else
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
             nPrecoVenda = Round2(tabeladegrades.Recordset!Venda, 2)
          End If
          .Update
          !Codigo = Orcamento.Txtfields(0)
          !codprod = tabeladegrades.Recordset!ChaveUnica
          !nomecor = tabeladegrades.Recordset!COR
          !codtam = tabeladegrades.Recordset!Tamanho
          !descricao = data10.Recordset!nome '& "  " & tabeladegrades.Recordset!cor & "  " & tabeladegrades.Recordset!tamanho
          !ICMS = data10.Recordset!CodAliquota
          !Quantidade = 1
          !Preco = nPrecoVenda
          !Precooriginal = nPrecoVenda
          !Total = nPrecoVenda
          If Not IsNull(data10.Recordset!Unidade) Then
             !Unidade = data10.Recordset!Unidade
          End If
          cCodMerc = ""
          !tabela = tabelaPrecoAtiva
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
Sub RecalculaTotalBruto()
On Error GoTo jskdjsk

Dim totalmov  As Currency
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

Exit Sub

jskdjsk:
MsgBox Err.Description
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
     bAnulaTeclaESC = True
     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
     dbgLotes.Visible = False
     dbgrid1.SetFocus
    Exit Sub
 End If
 Exit Sub
eororj:
 MsgBox Err.Description
 Resume Next
End Sub


Private Sub Text1_LostFocus()
Me.KeyPreview = True
End Sub
Function Definir_No_Form_TabelaDePrecoPrevalecente(nCodigoVenda As Double) As Boolean
On Error GoTo dfjdkj
Dim cStringSQL As String
Dim cNomeTabelaPrevalecente As String
Dim rstTmp_DadosTabela As ADODB.Recordset
cStringSQL = "select TOP 1 tabela from itensorc where codigo=" & nCodigoVenda & " Group by Tabela Order by count(idunico) DESC"

Set rstTmp_DadosTabela = dDaoDinnamus.GerarResultSet(cStringSQL)

If rstTmp_DadosTabela.RecordCount > 0 Then
   If Not IsNull(rstTmp_DadosTabela!tabela) Then
      cNomeTabelaPrevalecente = rstTmp_DadosTabela!tabela
      tabelaPrecoAtiva = cNomeTabelaPrevalecente
   End If
End If

MudarTabelaPrecoItens False


Exit Function
dfjdkj:
MsgBox Err.Description
Resume Next
End Function

Private Sub tabelaPrecoAtiva_LostFocus()
On Error GoTo skjsdjksd
         
        dbgrid1.SetFocus
             
        MudarTabelaPrecoItens True
        
        Exit Sub
skjsdjksd:
        MsgBox Err.Description
  Resume Next
End Sub
Function MudarTabelaPrecoItens(Optional bVerificarPermissao As Boolean) As Boolean
On Error GoTo DKFJDKJ

tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE isnull(ocultar,0)=0 and descricao='" & tabelaPrecoAtiva & "' and loja=" & RetornaCodigoLojaMatriz
tabeladepreco.Refresh

If bVerificarPermissao Then
    If VerificaAcesso("MudarPrIndiVenda", , , UCase("Trocar Tabela de preço - Individualmente")) = 0 Then
       DefineTabelaPrecoPadrao
       MsgBox "Usuário não autorizado a realizar a troca de preço por item individual", vbInformation
       Exit Function
    End If
End If
If tabeladepreco.Recordset.RecordCount = 0 Then
    MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
    DefineTabelaPrecoPadrao
Else
    TABELAATIVA = tabeladepreco.Recordset!ChaveUnica
    Dim cNomeTabela As String
    cNomeTabela = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
    tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO  WHERE isnull(ocultar,0)=0 and loja=" & RetornaCodigoLojaMatriz
    tabeladepreco.Refresh
    tabelaPrecoAtiva = cNomeTabela
End If


Exit Function
DKFJDKJ:
MsgBox Err.Description

End Function
Private Sub Timer2_Timer()
On Error GoTo Erro
    If Len(Trim(Form1.mensagem_usuario)) > 0 Then
        If famMensagem.Visible = False Then
            famMensagem.Visible = True
            famMensagem.Width = 4215
            famMensagem.Height = 2535
            famMensagem.Top = 4780
            famMensagem.Left = 7560 / 2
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
    If chkConsultaRealtime.Value = 1 Then
       ConsultaProdutoTempoReal
       
    Else
       LimpaCamposConsultaEstoqueTempReal
    End If
    
    
    If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
       If data1.Recordset.RecordCount > 0 Then
          AtualizarTotalizadoresDosItens (datPrimaryRs.Recordset!Codigo)
       End If
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Sub AtualizarTotalizadoresDosItens(nCodigoVenda As Double)
On Error GoTo DKFJDKJ

Dim clListaDeTotalizadores As Collection

Set clListaDeTotalizadores = MontaColecaoTotalizadosGridItensVendidos(nCodigoVenda)
With clListaDeTotalizadores
     If .Count > 0 Then
        txtTotalItens = .Item("TotalDeItens")
        txtTotalItensDistintos = .Item("TotalDeItensDistintos")
        txtQtTotal = .Item("QuantidadeTotal")
     End If
End With

Exit Sub
DKFJDKJ:
MsgBox Err.Description
End Sub
Private Sub totalmov_GotFocus()
On Error GoTo Erro
        If dbgrid1.Enabled Then
           dbgrid1.SetFocus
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
                 
                gradedevolver.Visible = True
                 
                totalbruto2.Visible = True
                ROTULOTOTAL.Visible = True
                
                If gradedevolver.Visible = True And gradedevolver.AllowUpdate Then
                    gradedevolver.SetFocus
                End If
           End If
           data7.RecordSource = "select * from parcorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
           data7.Refresh
           data5.RecordSource = "select * from pagtoorc where codigo=" & Val(Txtfields(0)) & "  ORDER BY IDUNICO"
           data5.Refresh
        
        ElseIf Index = 7 Then
                txtSequencialNota = Trim(Txtfields(7)) & "-" & Trim(Txtfields(6))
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
        If Not Chr(KeyAscii) Like "[0-9]" And KeyAscii <> vbKeyBack And KeyAscii <> 13 Then
           KeyAscii = 0
        End If
           
        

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
Function SetarClienteCartao(clCliente As Collection) As Boolean
On Error GoTo skfjskjk

Set cRetornoCartaoFidelidade = clCliente

cCartaoDinnamuS.set_clRetornoConsultar cRetornoCartaoFidelidade

nValorResgateCartao = 0

Exit Function
skfjskjk:
MsgBox Err.Description
End Function

Function ConsultarCartaoFidelidade(Optional cForcaConsultarCartao As String) As Collection
On Error GoTo skdjskjk
Dim cCodigoConsultar As String

If Len(Trim(cForcaConsultarCartao)) = 0 Then
    If cRetornoCartaoFidelidade.Count = 0 Then
       cCodigoConsultar = ""
       SetarClienteCartao New Collection
    Else
       cCodigoConsultar = cRetornoCartaoFidelidade("CartaoFidelidade")
    End If
Else
    cCodigoConsultar = cForcaConsultarCartao
End If
Set cRetornoCartaoFidelidade = cCartaoDinnamuS.ConsultarCliente(Form1.lojaAtual.Recordset!Codigo, CodUsuario, vTipoUsuario, IIf(IsNull(Form1.lojaAtual.Recordset!nomecartaofidelidade), "CARTÃO FIDELIDADE", Form1.lojaAtual.Recordset!nomecartaofidelidade), cCodigoConsultar)

Set ConsultarCartaoFidelidade = cRetornoCartaoFidelidade

Exit Function
skdjskjk:
MsgBox Err.Description
End Function
Function TratarRetornoCartaoFidelidade(clDadosRetorno As Collection) As Boolean
On Error GoTo skdjskjk


If clDadosRetorno.Count > 0 Then
    Txtfields(2) = clDadosRetorno("Codigo")
    dbcombo1 = clDadosRetorno("Nome")
    If clDadosRetorno("ValorResgate") > 0 Then
       nValorResgateCartao = clDadosRetorno("ValorResgate")
       DescNota = nValorResgateCartao
       DescNota_LostFocus
    End If
Else
    Txtfields(2) = ""
    dbcombo1 = ""
    DBCombo1_KeyPress 13
    dbgrid1.SetFocus
End If
'clRetornoCartaoFidelidade.Add "Resgate", "Tipo"
'clRetornoCartaoFidelidade.Add cCliente.codigo, "Codigo"
'clRetornoCartaoFidelidade.Add cCliente.CartaoFidelidade, "CartaoFidelidade"
'clRetornoCartaoFidelidade.Add CCur(txtValorResgate), "ValorResgate"

TratarRetornoCartaoFidelidade = True

Exit Function
skdjskjk:
MsgBox Err.Description
Resume Next
End Function


Sub AcionaTeclasDeFuncao(KeyCode As Integer, Shift As Integer, cAcionador As String)
On Error GoTo ERROR_TECLA

If bProcessandoVenda Then Exit Sub

If nCodigoOrcamentoConsultar = 0 Then

If bAlterarFormaDePagamento And KeyCode <> vbKeyF7 And KeyCode <> vbKeyF3 Then
   Exit Sub
End If
If dbgrid1.AllowUpdate Then
    If KeyCode = vbKeyF4 Then
         cmdDelete_Click
    ElseIf KeyCode = vbKeyF1 Then
            'Set clCodigoCartaoFidelidade = cCartaoFidelidade.ConsultarCliente(Form1.lojaAtual.Recordset!Codigo, CodUsuario, vTipoUsuario, IIf(IsNull(Form1.lojaAtual.Recordset!nomecartaofidelidade), "CARTAO FIDELIDADE", Form1.lojaAtual.Recordset!nomecartaofidelidade), nCodigoCartaoFidelidade)
            TratarRetornoCartaoFidelidade ConsultarCartaoFidelidade()
    ElseIf KeyCode = vbKeyF11 Then
        If dbgrid1.Enabled Then
           Command3_Click
           Exit Sub
        End If
    ElseIf KeyCode = vbKeyF5 Then
           MudarPreco
    ElseIf KeyCode = vbKeyF8 Then
        If Command1.Enabled Then
            'If tipodocumento <> "Cotação" Then
               Command1_Click
            'End If
        End If
    ElseIf KeyCode = vbKeyF9 Then
            txtSequencia.SetFocus
    ElseIf KeyCode = vbKeyF10 Then
        If dbcombo1.Enabled Then
            If tipodocumento <> "Cotação" Or Form1.lojaAtual.Recordset!exibirclientescotacao Then
               dbcombo1.SetFocus
               dbcombo1.SelLength = Len(Txtfields(2))
            End If
        End If
    End If
End If
If KeyCode = vbKeyF2 Then
  cmdAdd_Click
ElseIf KeyCode = vbKeyF7 And tipodocumento <> "OUTRAS OP" Then
        If dbgrid3.Enabled Then
            If tipodocumento <> "Cotação" Or Form1.lojaAtual.Recordset!formadepagamentocotacao Then
                If fraFormaPG.Visible = False Then
                   fraFormaPG.Visible = True
                   Command8_Click
                Else
                   Command8_Click
                End If
            End If
        End If
ElseIf KeyCode = vbKeyF3 Then
     cmdUpdate.SetFocus
     cmdUpdate_Click
ElseIf KeyCode = vbKeyF12 Then
         If Form1.lojaAtual.Recordset!possibilitaalteracaocotacao Then
            Cotacao.SetFocus
            Cotacao.SelStart = 0
            Cotacao.SelLength = Len(Cotacao)
        End If
ElseIf KeyCode = vbKeyF6 Then
           If Perdescnota.Enabled Then
              Perdescnota.SetFocus
              Perdescnota.SelLength = Len(Perdescnota)
           End If
ElseIf KeyCode = 27 Then
      If Not bAnulaTeclaESC Then
       cmdClose_Click
      Else
         bAnulaTeclaESC = False
      End If
End If
Else
      If KeyCode = 27 Then
         cmdClose_Click
      End If


End If

 
 Exit Sub
 
ERROR_TECLA:

 MsgBox Err.Description
Exit Sub
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If naoletecla = 0 Then
   'AcionaTeclasDeFuncao KeyCode, Shift
Else
   naoletecla = 0
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Function VendedorPodeIgnorarASenha(nCodigoVendedor As Double, nCodigoLoja As Integer) As Boolean
On Error GoTo skdjskj

If dDaoDinnamus.GetObjetoConexao.State = 0 Then
   dDaoDinnamus.AbrirConexaoUniversal True
End If


VendedorPodeIgnorarASenha = dDaoDinnamus.GerarResultSet("select isnull(SolicitarSenhaVendedor,0) SolicitarSenhaVendedor from vendedor where codigo=" & nCodigoVendedor & " and loja=" & nCodigoLoja)!SolicitarSenhaVendedor

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function VerificarVendedor(nCodigoVendedor As Double, cNomeVendedor As String, nCodigoLoja As Integer) As Boolean
On Error GoTo sdjskjad

If VerificaAcesso("IgnorarSenhaVendedor", , True, "Ignorar Senha do vendedor") = 0 Then
    If Not VendedorPodeIgnorarASenha(nCodigoVendedor, nCodigoLoja) Then
        If IIf(IsNull(Form1.lojaAtual.Recordset!SolicitarSenhaVendedor_Telas_Vendas), False, Form1.lojaAtual.Recordset!SolicitarSenhaVendedor_Telas_Vendas) Then
          If VerificaAcesso("AutVendaVendedor", , True) = 0 Then
             If nCodigoVendedor <> brMetodosDeNegocio.IdentificarVendedorDinnamuS(CDbl(nCodigoVendedor), "IDENTIFICAR VENDEDOR " & cNomeVendedor) Then
                SendKeys "{right}"
                If MsgBox("Deseja liberar com senha do gerente ?", vbInformation + vbYesNo) = vbYes Then
                   If VerificaAcesso("AutVendaVendedor", , , "LIBERAÇÃO DE NOTA PELO GERENTE") = 0 Then
                      MsgBox "Usuário não autorizado a realizar este procedimento", vbExclamation, "Usuário não autorizado"
                      Exit Function
                   End If
                Else
                   Exit Function
                End If
             End If
          End If
        End If
    End If
End If
VerificarVendedor = True


Exit Function
sdjskjad:
MsgBox Err.Description
End Function
Function ConsultarDadosCliente()
On Error GoTo sdjskdk

VerOcorrenciasCliente (data4.Recordset!Codigo)

VerDuplicatas data4.Recordset!Codigo, IIf(Not IsNull(data4.Recordset!CartaoFidelidade), data4.Recordset!CartaoFidelidade & "-C", "")


Exit Function
sdjskdk:
MsgBox Err.Description
End Function

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo errotxtfls

If nCodigoOrcamentoConsultar > 0 Then Exit Sub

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
   Form1.mensagem_usuario = ""
   If Len(Txtfields(3)) > 0 Then
        If data3.Recordset.RecordCount > 0 Then
        data3.Recordset.MoveFirst
        data3.Recordset.Find ("codigo='" & Txtfields(3) & "'")
        If data3.Recordset.EOF Then
            Form1.mensagem_usuario = "Vendedor(a) não encontrado(a). Para prosseguir, é necessário informar um vendedor."
            Txtfields(3) = ""
            Txtfields(3).SetFocus
        Else
            If Not IIf(IsNull(data3.Recordset!bloqueia), False, data3.Recordset!bloqueia) Then
                Form1.mensagem_usuario = ""
                dbcombo3 = data3.Recordset!nome
                
                    If IIf(IsNull(datPrimaryRs.Recordset!CODVENDEDOR), "", datPrimaryRs.Recordset!CODVENDEDOR) <> Txtfields(3) Then
                        If Not VerificarVendedor(Txtfields(3), dbcombo3, Form1.lojaAtual.Recordset!Codigo) Then
                           Txtfields(3) = ""
                           dbcombo3 = ""
                           Txtfields(3).SetFocus
                           Persistir_DatPrimaryRS True
                           Exit Sub
                        End If
                    End If
                
            Else
                MsgBox "Vendedor << " & data3.Recordset!nome & " >> Bloqueado. " & vbCrLf & "Motivo:" & IIf(IsNull(data3.Recordset!motivo), "", data3.Recordset!motivo), vbInformation
                Txtfields(3) = ""
                Txtfields(3).SetFocus
            End If
        End If
    Else
        Txtfields(3) = ""
    End If
   End If
   
   Persistir_DatPrimaryRS True

End If
If Index = 2 Then
    If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
        If Not IsNumeric(Txtfields(2)) Then
            MsgBox "Informe um código de cliente válido", vbInformation, "Campo Inválido"
            ClientePadrao
            Exit Sub
        End If
        If Len(Txtfields(2)) > 0 And Txtfields(2) <> "0" Then
            data4.RecordSource = "select * from clientes where codigoclienteresp is null and codigo=" & Val(Txtfields(2)) & " AND LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
            data4.Refresh
            dbgrid4.Visible = False
            If data4.Recordset.RecordCount = 0 Then
                MsgBox "Cliente não encontrado(a)", vbCritical, "Orçamento"
                Txtfields(2).SetFocus
                nClientePadrao = IIf(IsNull(Form1.lojaAtual.Recordset!ClientePadrao), 0, Form1.lojaAtual.Recordset!ClientePadrao)
                If nClientePadrao > 0 Then
                   cNomeCliente = RetornaNomeCliente(nClientePadrao)
                   datPrimaryRs.Recordset!CodCliente = IIf(nClientePadrao = 0, 0, nClientePadrao)
                   datPrimaryRs.Recordset!cliente = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
                   dbcombo1 = IIf(nClientePadrao = 0, "** Consumidor **", cNomeCliente)
                Else
                    Txtfields(2) = 0
                    dbcombo1 = "** Consumidor **"
                End If
            Else
                If data4.Recordset!bloqueio = True Then
                    dbcombo1 = data4.Recordset!nome
                    MsgBox "CLIENTE BLOQUEADO - " & Trim(data4.Recordset!motivo)
                    
                    ConsultarDadosCliente
                    Txtfields(2) = 0
                    dbcombo1 = ""
                    datPrimaryRs.Recordset.Update
                    Txtfields(2).SetFocus
                    Exit Sub
                Else
                    If Not IsNull(data4.Recordset!NASC) Then
                        If IsDate(data4.Recordset!NASC) Then
                            If Day(date) = Day(data4.Recordset!NASC) And Month(date) = Month(data4.Recordset!NASC) Then
                                frmAniversario.vNome = data4.Recordset!nome
                                frmAniversario.vLoja = Form1.lojaAtual.Recordset!nome
                                naofaz = "S"
                                frmAniversario.Show 1
                                naofaz = "S"
                            End If
                        End If
                    End If
                    Txtfields(2) = CDbl(Txtfields(2))
                    
                    dbcombo1 = IIf(IsNull(data4.Recordset!nome), "", data4.Recordset!nome)
                    datPrimaryRs.Recordset.Update
                End If
                VerDuplicatas data4.Recordset!Codigo, IIf(Not IsNull(data4.Recordset!CartaoFidelidade), data4.Recordset!CartaoFidelidade & "-C", "")
                VerOcorrenciasCliente (data4.Recordset!Idunico)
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
Dim cTipoComprovante As String

DoEvents
naofaz = "S"

cTipoComprovante = GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "TipoComprovante")
If Len(Trim(cTipoComprovante)) = 0 Then
   
  If Not IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) Then
       cTipoComprovante = Form1.lojaAtual.Recordset!PadraoImpressao
  End If
  
End If
If Len(Trim(cTipoComprovante)) > 0 Then
    If cTipoComprovante = "Bobina (Mini-Impressora)" Then
        frmImpressao.optImpressora(0).Value = True
        If IsNull(Form1.lojaAtual.Recordset!viascotacao) Then
            If frmImpressao.Imprimindo Then
               ImprimeOrcamentoModoTexto = 1
            End If
        Else
            For i = 1 To Form1.lojaAtual.Recordset!viascotacao
                If frmImpressao.Imprimindo() Then
                   ImprimeOrcamentoModoTexto = 1
                End If
            Next
        End If
    ElseIf cTipoComprovante = "Papel A4" Then
        naofaz = "S"
        BloqueiaCampos (False)
        frmImpressao.cTipoComprovante = cTipoComprovante
        frmImpressao.vCodigoOrcamento = datPrimaryRs.Recordset!Codigo
        frmImpressao.Show 1
        ImprimeOrcamentoModoTexto = 1
        BloqueiaCampos (True)
    End If
End If

Exit Function

eorjkrj:
MsgBox Err.Description & " - " & Err.Number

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

Function CupomBematech(Optional bReimpressao As Boolean, Optional cDOcNotaFiscalCidada As String, Optional cNomeNotaFiscalCidada As String, Optional bUnificacao As Boolean) As Boolean
On Error GoTo DFKDFJKDFJ
    Dim cSalvaData1 As String
    Dim Result%
    Dim msg$
    Dim bImprimirCNVF As Boolean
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
    
    iRetorno = Bematech_FI_ProgramaArredondamento()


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
    Dim d As Integer
    Dim vRetorno As Integer
    Dim cPorta As String
    Dim nRetControleCupomFiscal As Boolean
    cPorta = cPorta
    nRetAberturaCupomFiscal = 0
    
    
    If VerSeAImpressoraBematechEstaLigada Then
       If bSituacaoTransacaoTef <> 2 Then
          While nRetAberturaCupomFiscal <> 1
                RetornoBematech = Bematech_FI_AbreCupomMFD(cDOcNotaFiscalCidada, cNomeNotaFiscalCidada, "")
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
    
    If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value), False, Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value) Then
       cSalvaData1 = data1.RecordSource
       data1.RecordSource = "select * from itensorc where codigo =" & datPrimaryRs.Recordset.Fields("codigo").Value & " order by descricao"
       data1.Refresh
       
    End If
    Dim nValorVenda As Currency
    Dim nQTItem As Currency
    Dim nValorItem As Currency
    Dim nDescItem As Currency
    Dim nSubTotalItem As Currency
    With data1.Recordset
        .MoveFirst
         CasasDecimais = 2
        While Not .EOF
            
            If Int(!Quantidade) = !Quantidade Then
                TipoQuantidade = "I" 'inteiro
                txtqtde = Int(!Quantidade)
            Else
                TipoQuantidade = "F" 'fracionária
                txtqtde = tiraVirgula(Format(!Quantidade, "####.000")) ' & "0"
                
            End If
            
            TipoDesconto = "$" 'percentual
            
            txtDesconto = "0"
            
            txtCodigo = !ref
            
            txtDescricao = !descricao
            
            aliquotas.RecordSource = "select * from aliquotas where icms=" & !ICMS & " AND CodCaixa=" & cCodCaixa & " AND Loja=" & vCodigoLoja
            aliquotas.Refresh
            
            nSituacao = IIf(IsNull(!st), 1, !st)
           
            ' SITUAÇOES TRIBUTARIAS
            'II - ISENTAS ICMS
            'IS - SUBSTITUICAO
            'NN - NAO INCIDENCIA

            If Trim(nSituacao) <> 1 Then
                If nSituacao = 2 Then
                   txtAliquota = "II"
                ElseIf nSituacao = 3 Then
                        txtAliquota = "NN"
                Else
                           txtAliquota = "FF"
                End If
                
            Else
                If aliquotas.Recordset.RecordCount > 0 Then
                    txtAliquota = tiraVirgula(IIf(Len(CStr(aliquotas.Recordset!ICMS)) = 1, "0" & Trim(CStr(aliquotas.Recordset!ICMS)), Trim(aliquotas.Recordset!ICMS))) & "00"
                Else
                    txtAliquota = "1700"
                End If
            End If
            'If Int(!Quantidade) <> !Quantidade Then
                'nDescontoNota = Truncamento(!Quantidade * !Preco) - !Total
            'Else
            nDescontoNota = Round2(IIf(IsNull(!descv), 0, !descv), 2)
            'End If
            txtDesconto = tiraVirgula(CStr(Format(nDescontoNota, "###,###.00")))
            
            txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
            
            nQTItem = .Fields("quantidade").Value
            nValorItem = .Fields("preco").Value
            nDescItem = .Fields("descv").Value
            nSubTotalItem = (nQTItem * nValorItem) - nDescItem
            
            If nSubTotalItem > .Fields("total").Value Then
               nDescItem = nDescItem + (nSubTotalItem - .Fields("total").Value)
               txtDesconto = tiraVirgula(CStr(Format(nDescItem, "###,###.00")))
            End If
                        
            nRetControleCupomFiscal = False
            
            
            If VerSeAImpressoraBematechEstaLigada Then
               If bSituacaoTransacaoTef <> 2 Then
                  While nRetControleCupomFiscal = False
                  
                       If Not IsNull(!idLote) Then
                          Dim clDadosLote As New Collection
                          Set clDadosLote = DadosLote(!idLote)
                          iRetorno = Bematech_FI_AumentaDescricaoItem(LTrim(RTrim(txtDescricao)) & vbCrLf & "Lote: " & !idLote & " - Fabricação : " & clDadosLote(3) & " - Validade : " & clDadosLote(1) & " - Fabricante " & clDadosLote(2))
                       End If
                       
                       If Len(Trim(txtDescricao)) > 29 Then
                          Bematech_FI_AumentaDescricaoItem RTrim(LTrim(txtDescricao))
                       End If
                       
                       RetornoBematech = Bematech_FI_VendeItem(LTrim(RTrim(Left(txtCodigo, 12))), Left(RTrim(LTrim(txtDescricao)), 29), txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
                       
                       vRetorno = VerificaRetornoImpressora("", "", "Item do Cupom", True)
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
        If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value), False, Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value) Then
           data1.RecordSource = cSalvaData1
           data1.Refresh
        End If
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
        If Not bUnificacao Then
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
        txtFormaPagto = Left(data5.Recordset!Forma, 10)
        
        Dim cLetra As String
        Dim vTEF As String
        
        cNomeFormaDePagamentoTEF = ""
        Form1.mensagem_usuario = ""
        'Dim nValorVenda As Currency
        
        Dim msgValorImpostoAprox As String
                
        Set dDaoImposto = dDaoDinnamus
        
        msgValorImpostoAprox = Imposto_CalcularImposto(datPrimaryRs.Recordset.Fields("codigo").Value)
        
        Dim txtMensagem  As String
        If IIf(IsNull(Form1.lojaAtual.Recordset!ExibirDadosComplCF), False, Form1.lojaAtual.Recordset!ExibirDadosComplCF) Then
            txtMensagem = "Vendedor: " & Trim(Txtfields(3)) & " - " & dbcombo3 & vbCrLf
            txtMensagem = txtMensagem & "Caixa: " & CodOperadorCaixa & " - " & vNomeUsuarioCaixa & vbCrLf
            txtMensagem = txtMensagem & "Nota de Venda Nº " & Txtfields(0) & vbCrLf

            txtMensagem = txtMensagem & IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", Trim(Form1.lojaAtual.Recordset!mensagem)) & vbCrLf
            txtMensagem = txtMensagem & "CLIENTE :" & dbcombo1 & vbCrLf
            
            If Not IsNull(datPrimaryRs.Recordset!obs) Then
               txtMensagem = txtMensagem & vbCrLf & "OBS: " & Trim(datPrimaryRs.Recordset!obs) & vbCrLf
            End If
        
        End If
'        txtMensagem = txtMensagem & "------------------------------------------------"
        
        If Len(Trim(msgValorImpostoAprox)) > 0 Then
           txtMensagem = msgValorImpostoAprox & vbCrLf & txtMensagem
        End If
        
        While Not data5.Recordset.EOF And Not bUnificacao
                
               nValorVenda = nValorVenda + data5.Recordset.Fields("valor").Value
                
                If IIf(IsNull(data5.Recordset!usarcnfv), False, data5.Recordset!usarcnfv) Then
                   bImprimirCNVF = True
                End If
             vTEF = ""
             If ControleTEF = "S" Then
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
                   nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , cNomeFormaDePagamentoTEF, , txtMensagem, cDOcNotaFiscalCidada, cNomeNotaFiscalCidada)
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
              
                
                adoConsultas.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE (loja =" & vCodigoLoja & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "'"
                adoConsultas.Refresh
                
                If adoConsultas.Recordset.RecordCount > 0 Then
                    txtNomeForma = adoConsultas.Recordset!descricao
                Else
                    txtNomeForma = data5.Recordset!GRUPOFORMA
                End If
                
                
                If Int(data5.Recordset!valor) = data5.Recordset!valor Then
                    txtforma = Int(data5.Recordset!valor) & "00"
                Else
                    txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
                End If
                
                nRetControleCupomFiscal = False
                
                If VerSeAImpressoraBematechEstaLigada Then
                   If IsNull(data5.Recordset!IMPRESSO_ECF) Or bReimpressao = True Then
                   
                      While nRetControleCupomFiscal = False
                      
                            If data5.Recordset.RecordCount = 1 And data5.Recordset.Fields("forma").Value = "1.1" Then
                               RetornoBematech = Bematech_FI_EfetuaFormaPagamento(txtNomeForma, tiraVirgula(Format(Orcamento.nValorDinheiro, "###.00")))
                            Else
                               RetornoBematech = Bematech_FI_EfetuaFormaPagamento(txtNomeForma, txtforma)
                            End If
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
        'CUPOM FISCAL DE UNIFICACAO
        
        data5.RecordSource = cSalvaCriterioDAta5
        data5.Refresh
    
        
        ' Fecha cupom
        Dim texto As String
    
        resp = String(MAXRESP, 0)
        texto = Space$(252)
        Mid(texto, 1) = txtMensagem
        
        
        If bUnificacao Then
           Dim nTotalVenda As Currency
           
           adoConsultas.RecordSource = "SELECT * FROM TIPOSDEPAGAMENTOS WHERE (loja =" & vCodigoLoja & ") AND DESTINO='** UNIFICACAO **'"
           adoConsultas.Refresh
           If adoConsultas.Recordset.RecordCount = 0 Then
              cLetra = "A"
           Else
              cLetra = IIf(IsNull(adoConsultas.Recordset.Fields("LETRA").Value), "A", adoConsultas.Recordset.Fields("LETRA").Value)
           End If
              adoConsultas.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE (loja =" & vCodigoLoja & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "'"
              adoConsultas.Refresh
              
              If adoConsultas.Recordset.RecordCount > 0 Then
                  txtNomeForma = adoConsultas.Recordset!descricao
              End If
              
              'RetornoBematech = Bematech_FI_EfetuaFormaPagamento(txtNomeForma, tiraVirgula(Format(Orcamento.nValorDinheiro, "###.00")))
             
              
              Bematech_FI_FechaCupomResumido txtNomeForma, Left(txtMensagem, 384)
              
              CupomBematech = True
              
              Exit Function

           
        End If

        resp = String(MAXRESP, 0)
        
        nRetControleCupomFiscal = False
        
        cNumeroCupomFiscalECF = Space(6)
        
        
        i = Bematech_FI_NumeroCupom(cNumeroCupomFiscalECF)

        
        
        If VerSeAImpressoraBematechEstaLigada Then
           If bSituacaoTransacaoTef <> 1 Then
              While nRetControleCupomFiscal = False
                    
                    RetornoBematech = Bematech_FI_TerminaFechamentoCupom(txtMensagem)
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
              
               If nRetControleCupomFiscal Then
                  If vTEF <> "S" Then
                       Dim cOOInicial As String
                       Dim cOOFinal As String
                           
                       cOOFinal = String(6, " ")
                          
                       cOOInicial = String(6, " ")
                           
                       Bematech_FI_NumeroCupom cOOInicial
                        
                       AtualizarCOOVenda dDaoDinnamus, datPrimaryRs.Recordset!Codigo, cOOInicial
                        
                       NumeroSerie = Space(16)
                    
                       iRetorno = Bematech_FI_NumeroSerie(NumeroSerie)
                       
                       If Len(Trim(cDOcNotaFiscalCidada)) > 0 Then
                          NotaFiscalCidada_Registrar cDOcNotaFiscalCidada, cNomeNotaFiscalCidada, Form1.lojaAtual.Recordset!Codigo, CStr(NumeroSerie), cOOInicial, date, nValorVenda, Txtfields(0)
                       End If
                  End If
               End If
           End If
        Else
           CupomBematech = False
           Exit Function
        End If
         
        Dim cNumeroCupomECF  As String
        
         
        If bImprimirCNVF Then
           
           
           Bematech_ImprimirCNFV CStr(cNumeroCupomFiscalECF), CDbl(cNumeroCupomFiscal)
                    
           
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

End Function
Function DadosCliente(nCodigoCliente As Double, nLoja As Integer) As Collection
On Error GoTo ksdjskjk

Dim clRetorno As New Collection
Dim rstTmp As ADODB.Recordset
Dim dDaoDinnamus2 As New DAO_DinnamuS.conexao

dDaoDinnamus2.AbrirConexaoUniversal True

Dim cStringSQL As String
cStringSQL = "SELECT ISNULL(ENDERECO,'') ENDERECO ,ISNULL(BAIRRO,'') BAIRRO," & _
"ISNULL(CIDADE,'') CIDADE,ISNULL(UF,'') UF,ISNULL(CEP,'')CEP,isnull(CPF,'') CPF,isnull(RG,'') RG ,isnull(tipocli,'') TIPOCLI  " & _
"FROM CLIENTES where codigoclienteresp is null and  CODIGO=" & nCodigoCliente & " AND LOJA=" & nLoja

Set rstTmp = dDaoDinnamus2.GerarResultSet(cStringSQL)
With rstTmp
    If .RecordCount > 0 Then
        clRetorno.Add (!Endereco)
        clRetorno.Add (!Bairro)
        clRetorno.Add (!Cidade)
        clRetorno.Add (!UF)
        clRetorno.Add (!CEP)
        clRetorno.Add (!CPF)
        clRetorno.Add (!RG)
        clRetorno.Add (!TipoCli)
    End If
End With

dDaoDinnamus2.FechaConexaoUniversal , True

Set DadosCliente = clRetorno

Exit Function
ksdjskjk:

End Function
Function DadosLote(cIdLote As String) As Collection
On Error GoTo skdjskjk
Dim clRetorno As New Collection
Dim rstTmp As ADODB.Recordset
Dim dDaoDinnamus2 As New DAO_DinnamuS.conexao

dDaoDinnamus2.AbrirConexaoUniversal True

Dim cStringSQL As String
cStringSQL = "select lt.DataValidade,lt.DataFabricacao,f.nome Fabricante from lotes Lt " & _
               " inner join Fabricante f " & _
                " on f.Codigo=lt.fabricante where lt.Idlote='" & cIdLote & "'"

Set rstTmp = dDaoDinnamus.GerarResultSet(cStringSQL)
With rstTmp
    If .RecordCount > 0 Then
        clRetorno.Add (!DataValidade)
        clRetorno.Add (!fabricante)
        clRetorno.Add (!DataFabricacao)
    End If
End With

dDaoDinnamus2.FechaConexaoUniversal , True

Set DadosLote = clRetorno


Exit Function
skdjskjk:
MsgBox Err.Description
End Function

Function CupomDaruma() As Boolean
On Error GoTo DFKDFJKDFJ
    
    Dim Result%
    Dim msg$
    Dim cSalvaData1  As String
    
    DoEvents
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
    Dim d As Integer
    Dim cPorta As String
    cPorta = cPorta
    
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
    
   If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value), False, Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value) Then
       cSalvaData1 = data1.RecordSource
       data1.RecordSource = "select * from itensorc where codigo =" & datPrimaryRs.Recordset.Fields("codigo").Value & " order by descricao"
       data1.Refresh
       
    End If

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
            txtCodigo = LTrim(RTrim(IIf(IsNull(!ref), "01", !ref)))
            If Len(Trim(txtCodigo)) = 0 Then
                txtCodigo = "01"
            End If
            txtDescricao = Left(!descricao, 40)
            txtValorAliquota = CStr(IIf(IsNull(!ICMS), 17, !ICMS))
            aliquotas.RecordSource = "select * from aliquotas where icms=" & txtValorAliquota & " and codcaixa=" & cCodCaixa
            aliquotas.Refresh
            txtValorAliquota = Replace(CStr(!ICMS), ".", ",")
            If aliquotas.Recordset.RecordCount > 0 Then
                txtAliquota = Replace(Replace(CStr(Format(aliquotas.Recordset!ICMS, "0.00")), ".", ""), ",", "")
            Else
                txtAliquota = "Ta"
            End If
            txtvalorunitario = CStr(Format(!Preco, "###,###.00"))
            TipoQuantidade = "F" 'fracionária
            txtqtde = Int(!Quantidade)
            da = asc("0")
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
    If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value), False, Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value) Then
       data1.RecordSource = cSalvaData1
       data1.Refresh
    End If
        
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
    txtFormaPagto = Left(data5.Recordset!Forma, 10)
    Dim cLetra As String
    cNomeFormaDePagamentoTEF = ""
    Dim vTEF As String
    
    Dim msgValorImpostoAprox As String
            
    Set dDaoImposto = dDaoDinnamus
    
    msgValorImpostoAprox = Imposto_CalcularImposto(datPrimaryRs.Recordset.Fields("codigo").Value)

    
    While Not data5.Recordset.EOF
         vTEF = ""
         If ControleTEF = "S" Then
            vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
         Else
            vTEF = ""
         End If
         txtforma = data5.Recordset!valor
         cLetra = data5.Recordset!letra
         
         adoConsultas.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE (loja =" & vCodigoLoja & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "'"
         adoConsultas.Refresh
         If adoConsultas.Recordset.RecordCount > 0 Then
             txtNomeForma = adoConsultas.Recordset!descricao
         Else
             txtNomeForma = data5.Recordset!GRUPOFORMA
         End If
         
         If vTEF = "S" Then 'Venda TEF
            nValorVendaTEF = data5.Recordset!valor
            If nValorVendaTEF > 0 Then
               Orcamento.Enabled = False
               naofaz = "S"
               EntrandoEmVendaTEF = 1
               nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , txtNomeForma, , msgValorImpostoAprox)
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
                        If data5.Recordset.RecordCount = 1 And data5.Recordset.Fields("forma").Value = "1.1" Then
                           nRetEfetuarFormaDePagamento = Daruma_FI_EfetuaFormaPagamento(txtNomeForma, FormatarNumero(Orcamento.nValorDinheiro))
                        Else
                           nRetEfetuarFormaDePagamento = Daruma_FI_EfetuaFormaPagamento(txtNomeForma, FormatarNumero(txtforma))
                        End If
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
    If IIf(IsNull(Form1.lojaAtual.Recordset!ExibirDadosComplCF), False, Form1.lojaAtual.Recordset!ExibirDadosComplCF) Then
        txtMensagem = "Vendedor: " & Trim(Txtfields(3)) & " - " & dbcombo3 & vbCrLf
        txtMensagem = txtMensagem & "Caixa: " & CodOperadorCaixa & " - " & vNomeUsuarioCaixa & vbCrLf
        txtMensagem = txtMensagem & "Nota de Venda Nº " & Txtfields(0) & vbCrLf
    End If
    txtMensagem = txtMensagem & IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", Trim(Form1.lojaAtual.Recordset!mensagem))
    txtMensagem = txtMensagem & "CLIENTE :" & dbcombo1 & vbCrLf
    
    If Not IsNull(datPrimaryRs.Recordset!obs) Then
       txtMensagem = txtMensagem & vbCrLf & "OBS: " & Trim(datPrimaryRs.Recordset!obs) & vbCrLf
    End If
    txtMensagem = txtMensagem & "------------------------------------------------"
    
    If Len(Trim(msgValorImpostoAprox)) > 0 Then
       txtMensagem = msgValorImpostoAprox & vbCrLf & txtMensagem
    End If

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
   
If vTEF <> "S" Then
   Dim cOOInicial As String
   cOOFinal = String(6, " ")
   
   cOOInicial = String(6, " ")
   
   Daruma_FI_NumeroCupom cOOInicial
   
   AtualizarCOOVenda dDaoDinnamus, datPrimaryRs.Recordset!Codigo, cOOInicial
End If
   
   CupomDaruma = True
   
   
End With
    
    
Exit Function
DFKDFJKDFJ:
MsgBox Err.Description & " - CupomDarum"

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
         aliquotas.RecordSource = "select * from aliquotas where ICMS=" & !ICMS & " and codcaixa =" & cCodCaixa
         aliquotas.Refresh
         
         If aliquotas.Recordset.RecordCount > 0 Then
            txtAliquota = aliquotas.Recordset!Codigo
         Else
            txtAliquota = "T2"
         End If
         txtvalorunitario = !Preco - (IIf(Not IsNull(!descv), !descv, 0))
         If Int(!Quantidade) = !Quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!Quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
            txtqtde = tiraVirgula(Format(!Quantidade, "###.00")) & "0"
         End If
         
         
         nQuantVendida = !Quantidade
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
    txtFormaPagto = Left(data5.Recordset!Forma, 10)
    Dim cLetra As String
    cNomeFormaDePagamentoTEF = ""
    Dim vTEF As String
    While Not data5.Recordset.EOF
         vTEF = ""
         If ControleTEF = "S" Then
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
         If Int(!Quantidade) = !Quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!Quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!Quantidade, "###.00")) & "0"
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
    txtFormaPagto = Left(data5.Recordset!Forma, 10)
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
            LogarRelatorio carne
            
            carne.SelectionFormula = "{parcorc.codigo}=" & datPrimaryRs.Recordset!Codigo & "  and {parcorc.data} <> #" & Month(date) & "/" & Day(date) & "/" & Year(date) & "# "
             
            carne.Action = 1
Exit Sub
sakjdsa:
MsgBox Err.Description
Resume Next
End Sub


Function AbreCupom()
On Error GoTo dfkfdjk


        If vECF = "Bematech MP20 FII" Then
           nRet = AbreCupomBemaMP20FII()
        ElseIf vECF = "Daruma" Then
               nRet = AbreCupomDaruma()
        ElseIf vECF = "NCR" Then
               'nRet = CupomNCR()
        ElseIf vECF = "Bematech MP20 FI" Then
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
 
    retorno = Bematech_FI_AbreCupom("")

    'Função que analisa o retorno da impressora
    Call VerificaRetornoImpressora("", "", "Emissão de Cupom Fiscal", True)



Exit Function
dkjdfjk:
MsgBox Err.Description
Resume Next
End Function


Function VendeItem()
On Error GoTo dkjdfjk

        If vECF = "Bematech MP20 FII" Then
           nRet = VendeItemBemaMP20FII()
        ElseIf vECF = "Daruma" Then
               'nRet = VendeItemDaruma()
        ElseIf vECF = "NCR" Then
               'nRet = CupomNCR()
        ElseIf vECF = "Bematech MP20 FI" Then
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
         If Int(!Quantidade) = !Quantidade Then
            TipoQuantidade = "I" 'fracionária
            txtqtde = Int(!Quantidade)
         Else
            TipoQuantidade = "F" 'fracionária
             
            txtqtde = tiraVirgula(Format(!Quantidade, "###.00")) & "0"
            'MsgBox txtqtde
         End If
         
         
         CasasDecimais = 2
         retorno = Bematech_FI_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
     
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

        If vECF = "Bematech MP20 FII" Then
           nRet = CancelarItemBemaMP20FII()
        ElseIf vECF = "Daruma" Then
               'nRet = CupomDaruma()
        ElseIf vECF = "NCR" Then
               'nRet = CupomNCR()
        ElseIf vECF = "Bematech MP20 FI" Then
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
    Dim d As Integer
    'Dim cPorta As String
    'cPorta = Form1.cPorta
    
    
    If AbreComm(cPorta) = False Then
        
       MostraErro ("Abertura da Serial Retornou ")
    End If
    
    resp = String(20, 0)
    If DAR_AbreCupomFiscal(asc("1")) = -1 Then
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


registro = 1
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
    
 If registro / AJUSTE = Round2(registro / AJUSTE, 0) Then
    NEspacoEntreFolha = NEspacoEntreFolha - 2
 End If
    For i = 1 To NEspacoEntreFolha
        cLinha = cLinha & " " & vbCrLf
    Next
 If registro / AJUSTE = Round2(registro / AJUSTE, 0) Then
    NEspacoEntreFolha = 4
 End If


    .MoveNext
    registro = registro + 1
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
 
Command3.Enabled = bBLoq
'modocheckout.Enabled = bBLoq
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
       cret = InputBox("Digite o motivo do Cancelamento da Cotação", "Cancelamento de Cotação")
    Else
       cret = cMotivo
    End If
    If Len(cret) > 0 Then
       CANCELAMENTO.Refresh
       With CANCELAMENTO.Recordset
            .AddNew
            !codigocotacao = datPrimaryRs.Recordset!Codigo
            !Vendedor = datPrimaryRs.Recordset!Vendedor
            !motivo = cret
            !Data = date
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

        If vECF = "Bematech MP20 FII" Then
            
        ElseIf vECF = "Daruma" Then
               If VerSeAImpressoraEstaLigada() Then
                  If Daruma_CancelamentoCupomNoMeio = 1 Then
                     nRetExclusao = True
                  Else
                     nRetExclusao = False
                  End If
               Else
                  nRetExclusao = False
               End If
               
        ElseIf vECF = "NCR" Then
                 If NCR_EncerraOperacaoFiscal() = 1 Then
                     nRetExclusao = True
                  Else
                     nRetExclusao = False
                 End If
        ElseIf vECF = "Bematech MP20 FI" Then
             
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
                                If data7.Recordset!destino = "Cheques Recebidos" Then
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


Function ValorEmAbertoDuplicata(nCodigoCliente As Double, nLojaAtual As Integer, Optional bAtraso As Boolean) As Currency

On Error GoTo sdkjskdsk
        
        Dim nValorDuplicata As Currency
        Dim RST_TMP As New ADODB.Recordset
        AbrirConexaoUniversal True
        
        Set RST_TMP = cnConexaoUniversal.Execute("select * from areceber where codcliente='" & nCodigoCliente & "' and loja=" & nLojaAtual & " and situacao <>'Q'" & IIf(bAtraso, "and datediff(d,dataresto,getdate())>0", ""))
         
 
        With RST_TMP
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                 
                           nValorDuplicata = nValorDuplicata + IIf(IsNull(!Valorrestante), 0, !Valorrestante)
                           .MoveNext
                           
                 Wend
              End If
        End With
        
        ValorEmAbertoDuplicata = nValorDuplicata
        
        FechaConexaoUniversal , True
        
Exit Function
sdkjskdsk:
MsgBox Err.Description
Resume Next
        
End Function

Private Sub txtIndiceSequenciamento_KeyPress(KeyAscii As Integer)
On Error GoTo skdjsk

If KeyAscii = 13 Then
   SendKeys "{tab}"
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub txtIndiceSequenciamento_LostFocus()
On Error GoTo skdjskj
If IsNumeric(txtIndiceSequenciamento) Then
    If CDbl(txtIndiceSequenciamento) <> nIndiceSequenciamentoPadrao Then
       If Not VerificarUsuarioPodeConsultaMovAnterior Then
          txtIndiceSequenciamento = nIndiceSequenciamentoPadrao
          Exit Sub
       End If
    End If
    txtSequencia_KeyPress 13
    txtSequencia.SetFocus
Else
    MsgBox "Informação digitada inconsistente", vbInformation
End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub
Private Sub txtSequencia_KeyPress(KeyAscii As Integer)
On Error GoTo aksdjask

If KeyAscii = 13 Then
    If Len(Trim(txtSequencia)) > 0 Then
        If Not IsNumeric(txtSequencia) Then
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
       nCodigoCotacao = Atendimento_ConsultarCotacao_PeloSequencial(dDaoDinnamus, txtSequencia, txtIndiceSequenciamento, Form1.lojaAtual.Recordset!Codigo)
       If nCodigoCotacao = 0 Then
          MsgBox "A Sequência informada não foi localizada", vbExclamation
          txtSequencia = ""
          txtSequencia.SetFocus
       Else
          Cotacao = nCodigoCotacao
          KeyAscii = 0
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

txtIndiceSequenciamento = Atendimento_VerificarIndiceSequenciamento(dDaoDinnamus, bGerarPorData, MaskEdBox1)
nIndiceSequenciamentoPadrao = txtIndiceSequenciamento
Exit Sub
dksjdkj:
MsgBox Err.Description
End Sub

Private Sub vlAreceber_LostFocus()
On Error Resume Next
    If bProcessandoVenda Then vlAreceber.SetFocus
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

    ConsultaDuplicatas.Txtfields(2).Text = cCodCliente
    ConsultaDuplicatas.nome = cNomeClienteExtrato
    ConsultaDuplicatas.bPodeTentarLiberar = True
    ConsultaDuplicatas.nLimiteTotal = nLimiteTotal 'IIf(IsNull(data4.Recordset!salarioatual), 0, data4.Recordset!salarioatual)
    ConsultaDuplicatas.Show 1
    
    Exit Function
askjakska:
    MsgBox Err.Description
End Function


Function PersonalizaGrid(nCodigoLoja As Integer, nIDComponente As Integer)
On Error GoTo sjskdjsk

Dim clListaLayOut As New Collection

InicializaConexao Form1.lojaAtual.ConnectionString, True

Set clListaLayOut = ConfiguradorLayOut.IniciaLizaEstruturaGrid_CodigoLayOut_SQL(nCodigoLoja, nIDComponente)

If clListaLayOut.Count > 0 Then
   Dim rst_LayOut_Grid As New ADODB.Recordset
   Set rst_LayOut_Grid = ConfiguradorLayOut.CarregarLayOutVenda_Grid_Estrutura_SQL(clListaLayOut(1))
   Dim cNomeCampo  As String: Dim cNomeColuna As String: Dim nTamanho As Integer
   With rst_LayOut_Grid
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                      cNomeCampo = !NomeCampo
                      cNomeColuna = !nomecoluna
                      nTamanho = !tamanhocoluna
                      If !visivel = False Then
                         dbgrid1.Columns(!ordem).Visible = False
                         gradedevolver.Columns(!ordem).Visible = False
                      Else
                         'dbgrid1.Columns(!ordem).Caption = cNomeColuna
                         'dbgrid1.Columns(!ordem).DataField = cNomeCampo
                         dbgrid1.Columns(!ordem).Width = nTamanho
                         gradedevolver.Columns(!ordem).Width = nTamanho
                      End If
                     .MoveNext
           Wend
        End If
   End With
End If
'fica aqui ate incluir o bloco de codigo para o campo seq
'gradedevolver.Columns(0).Visible = False

TerminaConexao , True

Exit Function
sjskdjsk:
MsgBox Err.Description

End Function


Function InicializaUI() As Boolean
On Error GoTo KFJDKJ

Dim nCodigoUsuario As Integer
Set dDaoDinnamusGeral = dDaoDinnamus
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

Set dcConferente.RowSource = ListarConferentes()
dcConferente.BoundColumn = "codigo"
dcConferente.ListField = "nome"

InicializaUI_dcConferentes = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function
Function InicializaUI_dcEntregador() As Boolean
On Error GoTo kdfjdkj

Set dcEntregador.RowSource = ListarEntregador()
dcEntregador.BoundColumn = "codigo"
dcEntregador.ListField = "nome"

InicializaUI_dcEntregador = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Function InicializaUI_dlRespEntrega(nCodigoUsuarioRespEntrega As Integer) As Boolean
On Error GoTo kdfjdkj


Set dlRespEntrega.RowSource = ListarRespEntrega(nCodigoUsuarioRespEntrega)

dlRespEntrega.BoundColumn = "codigo"
dlRespEntrega.ListField = "nome"

InicializaUI_dlRespEntrega = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Function PreparaVendaProConferente(bSituacao As Boolean) As Boolean
On Error GoTo dkjfk

fraEntrega.Enabled = Not bSituacao
fraVendedores.Enabled = bSituacao
fraClientes.Enabled = bSituacao
cmdTroca.Enabled = bSituacao
cmdReservar.Enabled = bSituacao
Command5.Enabled = bSituacao
Command2.Enabled = bSituacao
cmdOBS.Enabled = bSituacao
dbgrid2.Enabled = bSituacao
dbgrid3.Enabled = bSituacao
MaskEdBox3.Enabled = bSituacao
BloqueiaCampos bSituacao
cmdUpdate.Enabled = bSituacao
cmdDelete.Enabled = bSituacao
cmdVendaCondicional.Enabled = bSituacao
btVendedor.Enabled = bSituacao
'cmdUnificacao.Enabled = bsituacao
cmdClose.Enabled = True
PreparaVendaProConferente = True
Command1.Enabled = bSituacao

Cotacao.Enabled = True
Exit Function
dkjfk:
MsgBox Err.Description


End Function


Function VerificarSituacaoVendaEntrega() As Boolean
On Error GoTo skdjskj


With datPrimaryRs.Recordset
     If .AbsolutePosition > 0 Then
        If IIf(IsNull(!recebido), "N", !recebido) = "S" Then
            VerificarSituacaoVendaEntrega = True
        End If
     End If
     
End With


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Sub LimpaCamposConsultaEstoqueTempReal()

lblDisponivel = ""
lblFisico = ""
lblReserva = ""

End Sub

Function ConsultaProdutoTempoReal() As Boolean
On Error GoTo kfjdkfjk

LimpaCamposConsultaEstoqueTempReal

If data1.Recordset.AbsolutePosition > 0 Then
   If IsNumeric(data1.Recordset!codprod) Then
      Dim nCodUsuario As Double
      Dim nVendedor As Double
      If Len(Trim(Txtfields(3))) > 0 Then
          nVendedor = CDbl(Txtfields(3))
      End If
      nCodUsuario = CDbl(CodUsuario)
      
      
      brMetodosDeNegocio.ConsultarProdutos RetornaCodigoLojaMatriz(), "0", IIf(fltControleEstoque.Value = 0, True, False), TABELAATIVA, data1.Recordset!codprod, IIf(IsNull(data1.Recordset!Quantidade), 0, data1.Recordset!Quantidade), , nFilialVenda, CDbl(nCodUsuario), CDbl(nVendedor)
      lblFisico = brMetodosDeNegocio.SituacaoEstoque("Fisico")
      lblReserva = brMetodosDeNegocio.SituacaoEstoque("Reserva")
      lblDisponivel = brMetodosDeNegocio.SituacaoEstoque("Disponivel")
   End If
End If
Exit Function
kfjdkfjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub gradedevolver_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo KDKSJK

If List1.Visible = True Then
    List1.Visible = False
    Exit Sub
End If
List1.Top = gradedevolver.RowTop(gradedevolver.Row) + gradedevolver.Top + gradedevolver.RowHeight
List1.Left = gradedevolver.Columns(ColIndex).Left + gradedevolver.Left
List1.Width = gradedevolver.Columns(ColIndex).Width
List1.Visible = True
    
    Exit Sub
KDKSJK:
    MsgBox Err.Description
End Sub
Private Sub List1_Click()
On Error GoTo KFKDJFK
If Len(Trim(List1.Text)) > 0 Then
   gradedevolver.Text = List1.Text
   PersisteItensDevolvidos
   List1.Visible = False
End If
Exit Sub
KFKDJFK:
MsgBox Err.Description
End Sub

Function AtualizaSeq(nCodigoVenda_Itens As Double, cNomeTabela As String) As Boolean
On Error GoTo SDKJSDKJ
Dim rstTmp As New ADODB.Recordset


Set rstTmp = dDaoDinnamus.GerarResultSet("select idunico from " & cNomeTabela & " where codigo=" & nCodigoVenda_Itens & " order by idunico")

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  dDaoDinnamus.ExecutaSQL "update " & cNomeTabela & " set seq=" & .AbsolutePosition & " where idunico=" & !Idunico
                  .MoveNext
        Wend
       
     End If
End With



AtualizaSeq = True
Exit Function
SDKJSDKJ:
MsgBox Err.Description

End Function

Function VerificarProximoRegistroDisponivel(nCodigoOrcProx As Double, nIdUnico As Double, cTabela As String) As Double
On Error GoTo aksdjaksj
Dim nProximoCodigo As Double
nProximoCodigo = dDaoDinnamus.GerarResultSet("select isnull(min(idunico),0) ProximoCodigo from  " & cTabela & " where Codigo=" & nCodigoOrcProx & " and idunico>" & nIdUnico)!ProximoCodigo
If nProximoCodigo = 0 Then
  nProximoCodigo = dDaoDinnamus.GerarResultSet("select isnull(max(idunico),0) ProximoCodigo from  " & cTabela & " where Codigo=" & nCodigoOrcProx & " and idunico<" & nIdUnico)!ProximoCodigo
End If
VerificarProximoRegistroDisponivel = nProximoCodigo
Exit Function
aksdjaksj:
MsgBox Err.Description
End Function

Function MontaColecaoTotalizadosGridItensVendidos(nCodigoVenda As Double) As Collection
On Error GoTo kdfjdkfdjk
Dim clListaTotalizadores As New Collection
Dim cStringSQL As String
Dim rstTmp As ADODB.Recordset

cStringSQL = "select  isnull(count(idunico),0) TotalItens ,isnull(sum(quantidade),0) label111 ,isnull(count(distinct codprod),0) TotalItensDistintos " & _
             "from itensorc where codigo=" & nCodigoVenda & " and not codprod  is null "

If dDaoDinnamus.GetObjetoConexao.State = 0 Then
   dDaoDinnamus.AbrirConexaoUniversal True
End If
Set rstTmp = dDaoDinnamus.GerarResultSet(cStringSQL)

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        clListaTotalizadores.Add CStr(!totalitens), "TotalDeItens"
        clListaTotalizadores.Add CStr(!TotalItensDistintos), "TotalDeItensDistintos"
        clListaTotalizadores.Add CStr(!label111), "QuantidadeTotal"
     End If
End With

Set rstTmp = Nothing

Set MontaColecaoTotalizadosGridItensVendidos = clListaTotalizadores

Exit Function
kdfjdkfdjk:
MsgBox Err.Description

End Function



Sub ColocarFormEmModoConsulta(bSitucao As Boolean)
On Error GoTo skdjsk

dbgrid1.AllowUpdate = bSitucao
gradedevolver.AllowUpdate = bSitucao
Command3.Enabled = bSitucao
mudartudo.Enabled = bSitucao
tabelaPrecoAtiva.Enabled = bSitucao
Txtfields(3).Enabled = bSitucao
dbcombo3.Enabled = bSitucao
Txtfields(2).Enabled = bSitucao
dbcombo1.Enabled = bSitucao
cmdApagarItensDevolvido.Enabled = bSitucao
'DescNota.Enabled = bSitucao
'Perdescnota.Enabled = bSitucao

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub




Function CupomSWEDA(bReimprimir As Boolean, Optional cDOcNotaFiscalCidada As String, Optional cNomeNotaFiscalCidada As String) As Boolean
On Error GoTo DFKDFJKDFJ
    
    Dim Result%
    Dim msg$
    ' cDOcNotaFiscalCidada , cNomeNotaFiscalCidada
    'RetornoBematech = Bematech_FI_FechaPortaSerial()
    'If VerificaRetornoImpressora("", "", "Fechamento de Porta", True) < 1 Then
    '    'CupomBematech = False
    '    Exit Function
    'End If

    'RetornoBematech = Bematech_FI_AbrePortaSerial()
    'If VerificaRetornoImpressora("", "", "Abertura de Porta", True) = -5 Then
    '    'CupomBematech = False
    '    Exit Function
    'End If
        
    If Not VerSeAImpressoraSweedaEstaLigada Then
       'CupomBematech = False
       Exit Function
    End If
    
    If bSituacaoTransacaoTef <> 2 Then 'não e uma mudanca de formna de pagamento
       If VerificaCupomSwedaAberto Then   ' existe um cupom fiscal aberto
          RetornoBematech = CancelamentoCupomSwedaNoMeio
          If RetornoBematech < 1 Then
        '      CupomBematech = False
              Exit Function
          End If
       End If
    End If
   
    nValorVendaTEF = 0
    cNumeroCupomFiscal = datPrimaryRs.Recordset!Codigo
    
    Dim resp As String
    Dim da%
    Dim d As Integer
    Dim vRetorno As Integer
    Dim cPorta As String
    Dim nRetControleCupomFiscal As Boolean
    
    cPorta = cPorta
    nRetAberturaCupomFiscal = 0
    
    ECF_ProgramaArredondamento
    
    If VerSeAImpressoraSweedaEstaLigada Then
       If bSituacaoTransacaoTef <> 2 Then
          While nRetAberturaCupomFiscal <> 1
                RetornoBematech = ECF_AbreCupom(cDOcNotaFiscalCidada)
                'vRetorno = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Abertura de Cupom", True)
                If RetornoBematech < 1 Then
                    If MsgBox("Não foi possivel ABRIR o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                        RetornoBematech = CancelamentoCupomSwedaNoMeio
                        If RetornoBematech < 1 Then
                            nRetAberturaCupomFiscal = 1
                            CupomSWEDA = False
                            Exit Function
                        End If
                    End If
                Else
                   nRetAberturaCupomFiscal = 1
                End If
          Wend
       End If
    Else
       CupomSWEDA = False
       Exit Function
    End If
    
    resp = String(20, 0)
    
    With data1.Recordset
        .MoveFirst
         CasasDecimais = 2
        While Not .EOF
            
            If Int(!Quantidade) = !Quantidade Then
                TipoQuantidade = "I" 'inteiro
                txtqtde = Int(!Quantidade)
            Else
                TipoQuantidade = "F" 'fracionária
                txtqtde = tiraVirgula(Format(!Quantidade, "###.00")) & "0"
            End If
            
            TipoDesconto = "$" 'percentual
            
            txtDesconto = "0"
            
            txtCodigo = !ref
            
            txtDescricao = Left(!descricao, 29)
            
            aliquotas.RecordSource = "select * from aliquotas where icms=" & !ICMS & " AND CodCaixa=" & cCodCaixa & " AND Loja=" & vCodigoLoja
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
                           txtAliquota = "FF"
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
            
            If VerSeAImpressoraSweedaEstaLigada Then
               If bSituacaoTransacaoTef <> 2 Then
                  While nRetControleCupomFiscal = False
                  
                       If Not IsNull(!idLote) Then
                          Dim clDadosLote As New Collection
                          Set clDadosLote = DadosLote(!idLote)
                          iRetorno = ECF_AumentaDescricaoItem(txtDescricao & vbCrLf & "Lote: " & !idLote & " - Fabricação : " & clDadosLote(3) & " - Validade : " & clDadosLote(1) & " - Fabricante " & clDadosLote(2))
                       End If
                       
                       If Len(Trim(!descricao)) > 29 Then
                          ECF_AumentaDescricaoItem Trim(!descricao)
                       End If
                       RetornoBematech = ECF_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
                       'vRetorno = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Item do Cupom", True)
                       If RetornoBematech < 1 Then
                           If MsgBox("Não foi possivel incluir o item do CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                               nRetControleCupomFiscal = True
                               CupomSWEDA = False
                               RetornoBematech = CancelamentoCupomSwedaNoMeio
                               Exit Function
                           End If
                       Else
                           nRetControleCupomFiscal = True
                       End If
                  Wend
               End If
            Else
               CupomSWEDA = False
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
        
        If VerSeAImpressoraSweedaEstaLigada Then
           If bSituacaoTransacaoTef <> 2 Then
              While nRetControleCupomFiscal = False
                    RetornoBematech = ECF_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtvalor)
                    'vRetorno = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Finalizando Cupom Fiscal", True)
                    If RetornoBematech < 1 Then
                       If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                           nRetControleCupomFiscal = True
                           CupomSWEDA = False
                           RetornoBematech = CancelamentoCupomSwedaNoMeio
                           Exit Function
                       End If
                    Else
                       nRetControleCupomFiscal = True
                    End If
              Wend
           End If
        Else
           CupomSWEDA = False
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
        txtFormaPagto = Left(data5.Recordset!Forma, 10)
        
        Dim cLetra As String
        Dim vTEF As String
        Dim nValorVenda As Currency
        cNomeFormaDePagamentoTEF = ""
        Form1.mensagem_usuario = ""
        
        Dim msgValorImpostoAprox As String
            
        Set dDaoImposto = dDaoDinnamus
    
        msgValorImpostoAprox = Imposto_CalcularImposto(datPrimaryRs.Recordset.Fields("codigo").Value)

        While Not data5.Recordset.EOF
             nValorVenda = nValorVenda + data5.Recordset.Fields("valor").Value
             vTEF = ""
             cLetra = LTrim(RTrim(IIf(IsNull(data5.Recordset!letra), "", data5.Recordset!letra)))
             If ControleTEF = "S" Then
                vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
             Else
                vTEF = ""
             End If
             
            adoConsultas.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE (loja =" & vCodigoLoja & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "' AND CODCAIXA=" & cCodCaixa
            adoConsultas.Refresh
            If adoConsultas.Recordset.RecordCount > 0 Then
                txtNomeForma = adoConsultas.Recordset!descricao
            Else
                txtNomeForma = data5.Recordset!GRUPOFORMA
            End If
                
             
             If vTEF = "S" Then 'Venda TEF
                nValorVendaTEF = data5.Recordset!valor
                cNomeFormaDePagamentoTEF = txtNomeForma
                If nValorVendaTEF > 0 Then
                   Orcamento.Enabled = False
                   naofaz = "S"
                   EntrandoEmVendaTEF = 1
                   nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , cNomeFormaDePagamentoTEF, , msgValorImpostoAprox)
                   EntrandoEmVendaTEF = 0
                   Orcamento.Enabled = True
                   If nRetornoVendaTef = 0 Then
                      CupomSWEDA = False
                      Exit Function
                   End If
                   A = 1
                End If
                If data5.Recordset.AbsolutePosition > 0 Then
                   data5.Recordset.MoveNext
                End If
             Else
             

                
                
                If Int(data5.Recordset!valor) = data5.Recordset!valor Then
                    txtforma = Int(data5.Recordset!valor) & "00"
                Else
                    txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
                End If
                
                nRetControleCupomFiscal = False
                
                If VerSeAImpressoraSweedaEstaLigada Then
                   If IsNull(data5.Recordset!IMPRESSO_ECF) Or bReimprimir Then
                      While nRetControleCupomFiscal = False
                            RetornoBematech = ECF_EfetuaFormaPagamento(txtNomeForma, txtforma)
                            'vRetorno = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Imprimindo Formas de Pagamentos", True)
                            If RetornoBematech < 1 Then
                               If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                                   nRetControleCupomFiscal = True
                                   CupomSWEDA = False
                                   RetornoBematech = CancelamentoCupomSwedaNoMeio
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
                   CupomSWEDA = False
                   Exit Function
                End If
                
                If data5.Recordset.AbsolutePosition > 0 Then
                   data5.Recordset.MoveNext
                End If
            End If
        Wend
        
        data5.RecordSource = cSalvaCriterioDAta5
        data5.Refresh
    
        txtMensagem = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3
        ' Fecha cupom
        Dim texto As String
    
        resp = String(MAXRESP, 0)
        texto = Space$(252)
        Mid(texto, 1) = txtMensagem
        If IIf(IsNull(Form1.lojaAtual.Recordset!ExibirDadosComplCF), False, Form1.lojaAtual.Recordset!ExibirDadosComplCF) Then
                Mid(texto, 85) = "Nota de Venda Nº " & Txtfields(0)
                Mid(texto, 169) = ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<"
                cMensagem = IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "Dinnamus - Dinnamizando sua Empresa", Trim(Form1.lojaAtual.Recordset!mensagem)) & vbCrLf
                cMensagem = cMensagem & " Nota de Venda Nº :" & Txtfields(0) & " - Vendedor :" & Txtfields(3) & "-" & Trim(dbcombo3) & vbCrLf
        End If
        If Val(Txtfields(2)) <> nClientePadrao Then
           Dim clDadosCliente As Collection
           
           Set clDadosCliente = DadosCliente(Txtfields(2), Form1.lojaAtual.Recordset!Codigo)
           If clDadosCliente.Count > 0 Then
                cMensagem = cMensagem & "Cliente  :" & dbcombo1 & vbCrLf
                cMensagem = cMensagem & "Endereço :" & clDadosCliente(1) & vbCrLf
                cMensagem = cMensagem & "Bairro   :" & clDadosCliente(2) & " - CEP :" & clDadosCliente(5) & vbCrLf
                cMensagem = cMensagem & "Cidade/UF:" & clDadosCliente(3) & " " & clDadosCliente(4) & vbCrLf
                cMensagem = cMensagem & "CNPJ/CPF :" & clDadosCliente(6) & " - I.E./R.G.:" & clDadosCliente(7) & vbCrLf
           End If
        End If
        If Not IsNull(datPrimaryRs.Recordset!obs) Then
           cMensagem = cMensagem & "Obs              :" & datPrimaryRs.Recordset!obs
        End If
        
        If Len(Trim(msgValorImpostoAprox)) > 0 Then
           cMensagem = msgValorImpostoAprox & vbCrLf & cMensagem
        End If
        
        resp = String(MAXRESP, 0)
        
        nRetControleCupomFiscal = False
              
        If VerSeAImpressoraSweedaEstaLigada Then
           If bSituacaoTransacaoTef <> 1 Then
              While nRetControleCupomFiscal = False
                    
                    RetornoBematech = ECF_TerminaFechamentoCupom(cMensagem)
                    'vRetorno = VerificaRetornoImpressora_Sweda("", CInt(RetornoBematech), "Fechamento do Cupom Fiscal", True)
                    If RetornoBematech < 1 Then
                           If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                           nRetControleCupomFiscal = True
                           CupomSWEDA = False
                           RetornoBematech = CancelamentoCupomSwedaNoMeio
                           Exit Function
                       End If
                    Else
                       nRetControleCupomFiscal = True
                       
                       If Len(Trim(cDOcNotaFiscalCidada)) > 0 Then
                          
                          NumeroSerie = Space(15)
                          
                          cOOInicial = Space(6)
                                                    
                          ECF_NumeroSerie NumeroSerie
                          
                          ECF_RetornaCOO cOOInicial
                          
                          NotaFiscalCidada_Registrar cDOcNotaFiscalCidada, cNomeNotaFiscalCidada, Form1.lojaAtual.Recordset!Codigo, CStr(NumeroSerie), CStr(cOOInicial), date, nValorVenda, Txtfields(0)
                       End If
                       
                    End If
              Wend
           End If
        Else
           CupomSWEDA = False
           Exit Function
        End If
        
        If bSituacaoTransacaoTef <> 2 And bSituacaoTransacaoTef <> 1 Then
           DoEvents
           'RetornoBematech = ECF_FechaPortaSerial()
        End If

End With

CupomSWEDA = True
    
Exit Function
DFKDFJKDFJ:
MsgBox Err.Description & "- CupomSWEDA"

End Function
Function CupomElgin(bReimprimir As Boolean, Optional cNotaFiscalCidadao_DOC As String, Optional cNotaFiscalCidadao_Nome As String) As Boolean
On Error GoTo DFKDFJKDFJ
    
    Dim Result%
    Dim msg$
    
    'RetornoBematech = Bematech_FI_FechaPortaSerial()
    'If VerificaRetornoImpressora("", "", "Fechamento de Porta", True) < 1 Then
    '    'CupomBematech = False
    '    Exit Function
    'End If

    'RetornoBematech = Bematech_FI_AbrePortaSerial()
    'If VerificaRetornoImpressora("", "", "Abertura de Porta", True) = -5 Then
    '    'CupomBematech = False
    '    Exit Function
    'End If
        
    If Not VerSeAImpressoraElginEstaLigada Then
       'CupomBematech = False
       Exit Function
    End If
            
    If bSituacaoTransacaoTef <> 2 Then 'não e uma mudanca de formna de pagamento
       If Elgin_StatusCupomFiscal = 1 Then  ' existe um cupom fiscal aberto
          RetornoBematech = CancelamentoCupomElginNoMeio
          If RetornoBematech < 1 Then
              CupomElgin = False
              Exit Function
          End If
       End If
    End If
   
    nValorVendaTEF = 0
    cNumeroCupomFiscal = datPrimaryRs.Recordset!Codigo
    
    Dim resp As String
    Dim da%
    Dim d As Integer
    Dim vRetorno As Integer
    Dim cPorta As String
    Dim nRetControleCupomFiscal As Boolean
    
    cPorta = cPorta
    nRetAberturaCupomFiscal = 0
    
    
    If VerSeAImpressoraElginEstaLigada Then
       If bSituacaoTransacaoTef <> 2 Then
          While nRetAberturaCupomFiscal <> 1
                RetornoBematech = Elgin_AbreCupomMFD(Trim(cNotaFiscalCidadao_DOC), Trim(cNotaFiscalCidadao_Nome), "")
                vRetorno = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Abertura de Cupom", True)
                If vRetorno < 1 Then
                    If MsgBox("Não foi possivel ABRIR o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                        RetornoBematech = CancelamentoCupomElginNoMeio
                        If RetornoBematech < 1 Then
                            nRetAberturaCupomFiscal = 1
                            CupomElgin = False
                            Exit Function
                        End If
                    End If
                Else
                   nRetAberturaCupomFiscal = 1
                End If
          Wend
       End If
    Else
       CupomElgin = False
       Exit Function
    End If
    
    resp = String(20, 0)
    
    With data1.Recordset
        .MoveFirst
         CasasDecimais = 2
        While Not .EOF
            
            If Int(!Quantidade) = !Quantidade Then
                TipoQuantidade = "I" 'inteiro
                txtqtde = Int(!Quantidade)
            Else
                TipoQuantidade = "F" 'fracionária
                txtqtde = tiraVirgula(Format(!Quantidade, "###.00")) & "0"
            End If
            
            TipoDesconto = "$" 'percentual
            
            txtDesconto = "0"
            
            txtCodigo = !ref
            
            txtDescricao = Left(!descricao, 20)
            
            aliquotas.RecordSource = "select * from aliquotas where icms=" & !ICMS & " AND CodCaixa=" & cCodCaixa & " AND Loja=" & vCodigoLoja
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
            txtDesconto = CStr(Format(IIf(IsNull(!descv), 0, !descv), "###,###.00"))
            txtvalorunitario = tiraVirgula(CStr(Format(!Preco, "###,###.00")))
            
            nRetControleCupomFiscal = False
            
            If VerSeAImpressoraElginEstaLigada Then
               If bSituacaoTransacaoTef <> 2 Then
                  While nRetControleCupomFiscal = False
                  
                       If Not IsNull(!idLote) Then
                          Dim clDadosLote As New Collection
                          Set clDadosLote = DadosLote(!idLote)
                          iRetorno = Elgin_AumentaDescricaoItem(txtDescricao & vbCrLf & "Lote: " & !idLote & " - Fabricação : " & clDadosLote(3) & " - Validade : " & clDadosLote(1) & " - Fabricante " & clDadosLote(2))
                       End If
                       
                       RetornoBematech = Elgin_VendeItem(Left(txtCodigo, 12), txtDescricao, txtAliquota, TipoQuantidade, txtqtde, CasasDecimais, txtvalorunitario, TipoDesconto, txtDesconto)
                       vRetorno = VerificaRetornoImpressora_Elgin("", "", "Item do Cupom", True)
                       If vRetorno < 1 Then
                           If MsgBox("Não foi possivel incluir o item do CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                               nRetControleCupomFiscal = True
                               CupomElgin = False
                               RetornoBematech = CancelamentoCupomElginNoMeio
                               Exit Function
                           End If
                       Else
                           nRetControleCupomFiscal = True
                       End If
                  Wend
               End If
            Else
               CupomElgin = False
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
        
        If VerSeAImpressoraElginEstaLigada Then
           If bSituacaoTransacaoTef <> 2 Then
              While nRetControleCupomFiscal = False
                    RetornoBematech = Elgin_IniciaFechamentoCupom(AcrescimoDesconto, TipoAcrescimoDesconto, txtvalor)
                    vRetorno = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Finalizando Cupom Fiscal", True)
                    If vRetorno < 1 Then
                       If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                           nRetControleCupomFiscal = True
                           CupomElgin = False
                           RetornoBematech = CancelamentoCupomElginNoMeio
                           Exit Function
                       End If
                    Else
                       nRetControleCupomFiscal = True
                    End If
              Wend
           End If
        Else
           CupomElgin = False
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
        txtFormaPagto = Left(data5.Recordset!Forma, 10)
        
        Dim cLetra As String
        Dim vTEF As String
        Dim nValorVenda As Currency
        cNomeFormaDePagamentoTEF = ""
        Form1.mensagem_usuario = ""
        
        Dim msgValorImpostoAprox As String
            
        Set dDaoImposto = dDaoDinnamus
    
        msgValorImpostoAprox = Imposto_CalcularImposto(datPrimaryRs.Recordset.Fields("codigo").Value)
        
        While Not data5.Recordset.EOF
             
             vTEF = ""
             If ControleTEF = "S" Then
                vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
             Else
                vTEF = ""
             End If
             
             nValorVenda = nValorVenda + data5.Recordset.Fields("valor").Value
           
             cLetra = IIf(IsNull(data5.Recordset!letra), "A", data5.Recordset!letra)
             adoConsultas.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE (codcaixa =" & cCodCaixa & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, cLetra, "A") & "'"
             adoConsultas.Refresh
             If adoConsultas.Recordset.RecordCount > 0 Then
                txtNomeForma = adoConsultas.Recordset!descricao
             Else
                txtNomeForma = data5.Recordset!GRUPOFORMA
             End If
            
             If vTEF = "S" Then 'Venda TEF
                nValorVendaTEF = data5.Recordset!valor
                cNomeFormaDePagamentoTEF = txtNomeForma
                If nValorVendaTEF > 0 Then
                   Orcamento.Enabled = False
                   naofaz = "S"
                   EntrandoEmVendaTEF = 1
                   nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , cNomeFormaDePagamentoTEF, , msgValorImpostoAprox)
                   EntrandoEmVendaTEF = 0
                   Orcamento.Enabled = True
                   If nRetornoVendaTef = 0 Then
                      CupomElgin = False
                      Exit Function
                   End If
                   A = 1
                End If
                If data5.Recordset.AbsolutePosition > 0 Then
                   data5.Recordset.MoveNext
                End If
             Else
                If Int(data5.Recordset!valor) = data5.Recordset!valor Then
                    txtforma = Int(data5.Recordset!valor) & "00"
                Else
                    txtforma = tiraVirgula(Format(data5.Recordset!valor, "###.00"))
                End If
                
                nRetControleCupomFiscal = False
                
                If VerSeAImpressoraElginEstaLigada Then
                   If IsNull(data5.Recordset!IMPRESSO_ECF) Or bReimprimir Then
                      While nRetControleCupomFiscal = False
                            RetornoBematech = Elgin_EfetuaFormaPagamento(txtNomeForma, txtforma)
                            vRetorno = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Imprimindo Formas de Pagamentos", True)
                            If vRetorno < 1 Then
                               If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                                   nRetControleCupomFiscal = True
                                   CupomElgin = False
                                   RetornoBematech = CancelamentoCupomElginNoMeio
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
                   CupomElgin = False
                   Exit Function
                End If
                
                If data5.Recordset.AbsolutePosition > 0 Then
                   data5.Recordset.MoveNext
                End If
            End If
        Wend
        
        data5.RecordSource = cSalvaCriterioDAta5
        data5.Refresh
    
        txtMensagem = "Vendedor :" & Trim(Txtfields(3)) & "-" & dbcombo3
        ' Fecha cupom
        Dim texto As String
    
        resp = String(MAXRESP, 0)
        texto = Space$(252)
        Mid(texto, 1) = txtMensagem
        If IIf(IsNull(Form1.lojaAtual.Recordset!ExibirDadosComplCF), False, Form1.lojaAtual.Recordset!ExibirDadosComplCF) Then
                Mid(texto, 85) = "Nota de Venda Nº " & Txtfields(0)
                Mid(texto, 169) = ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<"
                cMensagem = IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "Dinnamus - Dinnamizando sua Empresa", Trim(Form1.lojaAtual.Recordset!mensagem)) & vbCrLf
                cMensagem = cMensagem & " Nota de Venda Nº :" & Txtfields(0) & " - Vendedor :" & Txtfields(3) & "-" & Trim(dbcombo3) & vbCrLf
        End If
        If Val(Txtfields(2)) <> nClientePadrao Then
           Dim clDadosCliente As Collection
           
           Set clDadosCliente = DadosCliente(Txtfields(2), Form1.lojaAtual.Recordset!Codigo)
           If clDadosCliente.Count > 0 Then
                cMensagem = cMensagem & "Cliente  :" & dbcombo1 & vbCrLf
                cMensagem = cMensagem & "Endereço :" & clDadosCliente(1) & vbCrLf
                cMensagem = cMensagem & "Bairro   :" & clDadosCliente(2) & " - CEP :" & clDadosCliente(5) & vbCrLf
                cMensagem = cMensagem & "Cidade/UF:" & clDadosCliente(3) & " " & clDadosCliente(4) & vbCrLf
                cMensagem = cMensagem & "CNPJ/CPF :" & clDadosCliente(6) & " - I.E./R.G.:" & clDadosCliente(7) & vbCrLf
           End If
        End If
        If Not IsNull(datPrimaryRs.Recordset!obs) Then
           cMensagem = cMensagem & "Obs              :" & datPrimaryRs.Recordset!obs
        End If
        
        If Len(Trim(msgValorImpostoAprox)) > 0 Then
           cMensagem = msgValorImpostoAprox & vbCrLf & cMensagem
        End If
        
        resp = String(MAXRESP, 0)
        
        nRetControleCupomFiscal = False
              
        If VerSeAImpressoraElginEstaLigada Then
           If bSituacaoTransacaoTef <> 1 Then
              While nRetControleCupomFiscal = False
                    
                    RetornoBematech = Elgin_TerminaFechamentoCupom(LTrim(Left(cMensagem, 384)))
                    vRetorno = VerificaRetornoImpressora_Elgin("", CInt(RetornoBematech), "Fechamento do Cupom Fiscal", True)
                    If vRetorno < 1 Then
                           If MsgBox("Não foi possivel finalizar o CUPOM FISCAL. Favor verificar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                           nRetControleCupomFiscal = True
                           CupomElgin = False
                           RetornoBematech = CancelamentoCupomElginNoMeio
                           Exit Function
                       End If
                    Else
                       nRetControleCupomFiscal = True
                       
                       NumeroSerie = Space(16)
                    
                       iRetorno = Elgin_NumeroSerie(NumeroSerie)
                       
                       cOOInicial = String(6, " ")
                           
                       Elgin_NumeroCupom cOOInicial
                       
                       
                       If Len(Trim(cDOcNotaFiscalCidada)) > 0 Then
                          NotaFiscalCidada_Registrar cNotaFiscalCidadao_DOC, cNotaFiscalCidadao_Nome, Form1.lojaAtual.Recordset!Codigo, CStr(NumeroSerie), CStr(cOOInicial), date, nValorVenda, Txtfields(0)
                       End If
                       
                    End If
              Wend
           End If
        Else
           CupomElgin = False
           Exit Function
        End If
        
        If bSituacaoTransacaoTef <> 2 And bSituacaoTransacaoTef <> 1 Then
           DoEvents
           'RetornoBematech = ECF_FechaPortaSerial()
        End If

End With

CupomElgin = True
    
Exit Function
DFKDFJKDFJ:
MsgBox Err.Description & "- CupomSWEDA"
Resume Next
End Function



Function VerificarSeProdutoTemOpcaoDeVenda(nCodProd As Double) As ADODB.Recordset
On Error GoTo kjdajsdkj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoDinnamus.GerarResultSet("select cu.unidade,cuv.quantidade from cadproduto_UnidadesVenda cuv inner join cadproduto_unidades cu on cu.codigo=cuv.unidade where cuv.CodigoProduto=" & nCodProd)

Set VerificarSeProdutoTemOpcaoDeVenda = rstTmp

Exit Function
kjdajsdkj:
MsgBox Err.Description
End Function

Function CarregarFormOpcoesVenda(rstOpcoes As ADODB.Recordset, Optional nQtAtual As Currency, Optional cUnidade As String, Optional cNomeProduto As String) As Collection
On Error GoTo kjdajsdkj
         
Set clDadosOpcaoEscolhida = New Collection

naofaz = "S"
frmOpcoesVenda.cNomeProduto = cNomeProduto
frmOpcoesVenda.cUnidade = cUnidade
frmOpcoesVenda.nQtAtual = nQtAtual
Set frmOpcoesVenda.rstOpcoes = rstOpcoes

frmOpcoesVenda.Show 1

Set CarregarFormOpcoesVenda = clDadosOpcaoEscolhida

Exit Function
kjdajsdkj:
MsgBox Err.Description
End Function


Public Function TextoCartaoFidelidade(cCartaoFidelidade As String, cNomeCliente As String, nCodigoNota As Double, nValorDaVenda As Currency, nSaldoAtual As Currency, nPontuacaoAcumulada As Currency, nValorResgateCartaoFidelidade As Currency) As String
On Error GoTo skdjskj
Dim cTexto As String
'cTexto = cTexto & IIf(IsNull(Form1.lojaAtual.Recordset.Fields("NomeCartaofidelidade").Value), "CARTAO FIDELIDADE", Form1.lojaAtual.Recordset.Fields("NomeCartaofidelidade").Value) & vbCrLf
'cTexto = cCartaoFidelidade & " - " & cNomeCliente & vbCrLf
cTexto = cTexto & IIf(nValorResgateCartaoFidelidade > 0, "VLR/RESGATE :" & Padl(RTrim(LTrim(Format(nValorResgateCartaoFidelidade, "###,##0.00"))), 9), "")
cTexto = cTexto & "   PONT. ATUAL :" & Padl(RTrim(LTrim(Format(nSaldoAtual - nValorResgate, "###,##0.00"))), 9) & vbCrLf
cTexto = cTexto & "ACUM. VENDA :" & Padl(Format(nPontuacaoAcumulada, "###,##0.00"), 9)
cTexto = cTexto & "   PONT. FINAL :" & Padl(Format(nPontuacaoAcumulada + nSaldoAtual - nValorResgateCartaoFidelidade, "###,##0.00"), 9) & vbCrLf

TextoCartaoFidelidade = cTexto
Exit Function
skdjskj:
MsgBox Err.Description

End Function


Private Sub TravarBotoes(bStatus As Boolean)
On Error GoTo skdjskj
        pagamentos.Enabled = bStatus
        estorno.Enabled = bStatus
        reimprimir.Enabled = bStatus
        Command61.Enabled = bStatus
        Command67.Enabled = bStatus
        cmdadd.Enabled = bStatus
        cmdUpdate.Enabled = bStatus
        cmdDelete.Enabled = bStatus
        cmdClose.Enabled = bStatus
Exit Sub
skdjskj:
MsgBox Err.Description
        
End Sub


Function Bematech_ImprimirCNFV(cNumeroCupom As String, nCodigoVenda As Double) As Boolean
On Error GoTo skdjskj

Dim dDaoComprovante As New DAO_DinnamuS.conexao
Dim rstTmp As New ADODB.Recordset
Dim rstTmpDadosorc As New ADODB.Recordset
Dim rstTmpParcelas As New ADODB.Recordset

dDaoComprovante.AbrirConexaoUniversal True

Set rstTmp = dDaoComprovante.GerarResultSet("select * from pagtoorc where codigo=" & nCodigoVenda & " and usarcnfv=1 order by idunico")
Set rstTmpDadosorc = dDaoComprovante.GerarResultSet("select c.codigo,c.nome,c.cpf,c.rg from clientes c inner join dadosorc d on d.codcliente=c.codigo where d.codigo=" & nCodigoVenda)
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        
        While Not .EOF
            
            Bematech_FI_AbreComprovanteNaoFiscalVinculado .Fields("GrupoForma").Value, "", ""
            Bematech_FI_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "         ## " & .Fields("GrupoForma").Value & " ##" & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "CLIENTE  : " & rstTmpDadosorc.Fields("NOME").Value & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "CODIGO   : " & rstTmpDadosorc.Fields("Codigo").Value & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "CNPJ/CPF : " & rstTmpDadosorc.Fields("CPF").Value & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "IE/RG    : " & rstTmpDadosorc.Fields("RG").Value & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "DOCUMENTO: " & nCodigoVenda & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "==============================================" & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "VENCTO.                                  VALOR" & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "==============================================" & vbCrLf
            Set rstTmpParcelas = dDaoComprovante.GerarResultSet("select * from parcorc where codigo=" & nCodigoVenda & " and controle='" & .Fields("controle").Value & "'")
            
            With rstTmpParcelas
                 If .RecordCount > 0 Then
                     .MoveFirst
                     While Not .EOF
                               Bematech_FI_UsaComprovanteNaoFiscalVinculado Format(.Fields("DATA").Value, "dd/mm/yyyy") & "                        " & Padr(Format(.Fields("VALOR").Value, "###,##0.00"), 9, " ") & vbCrLf
                               .MoveNext
                     Wend
                 End If
            End With
            
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "==============================================" & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado " RECONHEÇO QUE PAGAREI A IMPORTANCIA " & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado " " & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado "------------------------------------" & vbCrLf
            Bematech_FI_UsaComprovanteNaoFiscalVinculado rstTmpDadosorc.Fields("NOME").Value & vbCrLf
            Bematech_FI_FechaComprovanteNaoFiscalVinculado
            
            .MoveNext
            
        Wend
     End If
End With

'If bAbrirCnx Then
'   dDaoDinnamus.FechaConexaoUniversal , True
'End If
dDaoComprovante.FechaConexaoUniversal False, True

Bematech_ImprimirCNFV = True



Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function



Function InicializarUI_dbgCFOP() As Boolean
On Error GoTo skdjskj


CarregarDataCombo _
dcCFOP, _
dDaoDinnamus.GerarResultSet("select codigo, codigo+'-'+nome nome from NFE_CFOP where not codigo like '5.10%' and not codigo like '5.11%' and not codigo like '5.12%' and not codigo like '6.10%' and not codigo like '6.11%' and not codigo like '6.12%' and not codigo like '7.10%' and not codigo like '7.11%' and not codigo like '7.12%' "), _
"nome", _
"codigo", _
"", False



Exit Function
skdjskj:
MsgBox Err.Description
Resume Next

End Function



Function CupomDarumaFramework(cNotaFiscalCidadao_DOC As String, cNotaFiscalCidadao_Nome As String, Optional bReimpressao As Boolean) As Boolean
On Error GoTo DFKDFJKDFJ
    
    Dim Result%
    Dim msg$
    Dim cSalvaData1  As String
    Dim pszStatus As String
    Dim piStatus As Integer
    
    DoEvents
    pszStatus = Space(2)
    
    'iRetorno = eDefinirProduto_Daruma("FISCAL")
    
    'nRetFechamentoDaPortaInicial = Daruma_FI_FechaPortaSerial
    'nRetAberturaDaPortaInicial = Daruma_FI_AbrePortaSerial
    
    If Not DarumaFramework_VerificarImpLigada Then
       CupomDarumaFramework = False
       Exit Function
    End If
    If bSituacaoTransacaoTef <> 2 Then 'não e uma mudanca de formna de pagamento
       
       nRet = rCFVerificarStatus_ECF_Daruma(pszStatus, piStatus)
       
       
       If piStatus <> 0 Then ' existe um cupom fiscal aberto
          nRetCancelamento = iCFCancelar_ECF_Daruma()
       End If
    End If
    
    StatusRel = Space(2)
    
    If DarumaFramework_Mostrar_Retorno_ECF(100) = 100 Then ' existe um CNFV Aberto
       nRetCancelamentoCNFV = iCNFCancelar_ECF_Daruma()
    End If
        
    If DarumaFramework_Mostrar_Retorno_ECF(101) = 101 Then ' existe um relatorio gerencial Aberto
       nRetCancelamentoCNFV = iRGFechar_ECF_Daruma()
    End If
    
    nValorVendaTEF = 0
    cNumeroCupomFiscal = datPrimaryRs.Recordset!Codigo
    
    Dim resp As String
    Dim da%
    Dim d As Integer
    Dim cPorta As String
    cPorta = cPorta
    
     If DarumaFramework_VerificarImpLigada Then
        If bSituacaoTransacaoTef <> 2 Then
           nRetAberturaCupomFiscal = 0
           While nRetAberturaCupomFiscal <> 1
                 nRetAberturaCupomFiscal = iCFAbrir_ECF_Daruma(cNotaFiscalCidadao_DOC, cNotaFiscalCidadao_Nome, "")
                 If nRetAberturaCupomFiscal <> 1 Then
                    If MsgBox("Não foi possivel ABRIR o CUPOM FISCAL. Favor ligar a impressora. Deseja repetir ? ", vbYesNo + vbExclamation) = vbNo Then
                       nRetAberturaCupomFiscal = 1
                        CupomDarumaFramework = False
                        nRetCancelamento = DarumaFrameoork_CancelamentoCupomNoMeio
                        Exit Function
                    End If
                 End If
           Wend
        End If
        'nRet = Daruma_FI_NumeroCupom(DatPrimaryRS.Recordset!Codigo)
     Else
        CupomDarumaFramework = False
        Exit Function
     End If
    
    resp = String(20, 0)
    
   If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value), False, Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value) Then
       cSalvaData1 = data1.RecordSource
       data1.RecordSource = "select * from itensorc where codigo =" & datPrimaryRs.Recordset.Fields("codigo").Value & " order by descricao"
       data1.Refresh
       
    End If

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
            aliquotas.RecordSource = "select * from aliquotas where icms=" & txtValorAliquota & " and codcaixa=" & cCodCaixa
            aliquotas.Refresh
            txtValorAliquota = Replace(CStr(!ICMS), ".", ",")
            
            nSituacao = IIf(IsNull(!st), 1, !st)
            
            If nSituacao <> 1 Then
                If nSituacao = 2 Then
                   txtAliquota = "II"
                ElseIf nSituacao = 3 Then
                        txtAliquota = "NN"
                Else
                           txtAliquota = "FF"
                End If
                
            Else
                If aliquotas.Recordset.RecordCount > 0 Then
                    txtAliquota = "I" & tiraVirgula(IIf(Len(CStr(aliquotas.Recordset!ICMS)) = 1, "0" & Trim(CStr(aliquotas.Recordset!ICMS)), Trim(aliquotas.Recordset!ICMS))) & "00"
                Else
                    txtAliquota = "I1700"
                End If
            End If
            
            txtvalorunitario = CStr(Format(!Preco, "###,###.00"))
            TipoQuantidade = "F" 'fracionária
            txtqtde = Int(!Quantidade)
            da = asc("0")
            If DarumaFramework_VerificarImpLigada Then
                nPreco = Format(txtvalorunitario, "0.00")
                nQt = txtqtde
                nPreco = FormatarNumero(nPreco)
                If bSituacaoTransacaoTef <> 2 Then
                    nRetVendeItemCupom = True
                    While nRetVendeItemCupom <> 1
                        'nRetVendeItemCupom = Daruma_FI_VendeItem(txtCodigo, txtDescricao, txtAliquota, "F", nQt, 2, nPreco, "$", FormatarNumero(txtDesconto)) <> 1
                        If IIf(IsNull(!descv), 0, !descv) > 0 Then
                            vldesc = Format(CStr(Format(!descv, "###,###.00")), "0.00")
                        Else
                            vldesc = "0"
                        End If
                        nRetVendeItemCupom = iCFVender_ECF_Daruma(txtAliquota, nQt, nPreco, "D$", vldesc, txtCodigo, "UN", txtDescricao)
                        If nRetVendeItemCupom <> 1 Then
                            If MsgBox("A Impressora não responde. Deseja tentar novamente ?", vbYesNo + vbExclamation) = vbNo Then
                                CupomDarumaFramework = False
                                nRetCancelamento = DarumaFrameoork_CancelamentoCupomNoMeio
                                Exit Function
                            End If
                        End If
                    Wend
                End If
            Else
                CupomDarumaFramework = False
                Exit Function
            End If
            .MoveNext
        Wend
    If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value), False, Form1.lojaAtual.Recordset.Fields("imprimirnotaordemalfa").Value) Then
       data1.RecordSource = cSalvaData1
       data1.Refresh
    End If
        
   ' Inicial fechamento

    If Len(Trim(DescNota)) = 0 Then
       txtvalor = "0.00"
    Else
       txtvalor = FormatarNumero(DescNota)
    End If
    resp = String(MAXRESP, 0)
    If Not DarumaFramework_VerificarImpLigada() Then
       MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
       CupomDarumaFramework = False
       Exit Function
    Else
       nRet = 0
       If bSituacaoTransacaoTef <> 2 Then
       
          nRetInciaFechamentoCupom = 0
          While nRetInciaFechamentoCupom <> 1
                'nRetInciaFechamentoCupom = Daruma_FI_IniciaFechamentoCupom( "D", "$", txtvalor)
                
                If txtvalor = "0.00" Then
                    nRetInciaFechamentoCupom = iCFTotalizarCupomPadrao_ECF_Daruma()
                Else
                    nRetInciaFechamentoCupom = iCFTotalizarCupom_ECF_Daruma("D$", txtvalor)
                End If
                
                
                If nRetInciaFechamentoCupom <> 1 Then
                   If MsgBox("Não possivel INICIAR O FECHAMENTO DO CUPOM. DESEJA TENTAR NOVAMENTE", vbYesNo + vbExclamation) = vbNo Then
                      CupomDarumaFramework = False
                      nRetCancelamento = iCFCancelar_ECF_Daruma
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
    
    If IIf(IsNull(Form1.lojaAtual.Recordset!ExibirDadosComplCF), False, Form1.lojaAtual.Recordset!ExibirDadosComplCF) Then
        txtMensagem = "Vendedor: " & Trim(Txtfields(3)) & " - " & dbcombo3 & vbCrLf
        txtMensagem = txtMensagem & "Caixa: " & CodOperadorCaixa & " - " & vNomeUsuarioCaixa & vbCrLf
        txtMensagem = txtMensagem & "Nota de Venda Nº " & Txtfields(0) & vbCrLf
    End If
    txtMensagem = txtMensagem & IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), ">>>>** EXIJA SEMPRE O CUPOM FISCAL  **<<<<", Trim(Form1.lojaAtual.Recordset!mensagem)) & vbCrLf
    txtMensagem = txtMensagem & "CLIENTE :" & dbcombo1 & vbCrLf
    
    If Not IsNull(datPrimaryRs.Recordset!obs) Then
       txtMensagem = txtMensagem & vbCrLf & "OBS: " & Trim(datPrimaryRs.Recordset!obs) & vbCrLf
    End If
    txtMensagem = txtMensagem & "------------------------------------------------"
    
    Dim msgValorImpostoAprox As String
            
    Set dDaoImposto = dDaoDinnamus
    
    msgValorImpostoAprox = Imposto_CalcularImposto(datPrimaryRs.Recordset.Fields("codigo").Value)
    
    If Len(Trim(msgValorImpostoAprox)) > 0 Then
       txtMensagem = msgValorImpostoAprox & vbCrLf & txtMensagem
    End If
    
    
    cMensagem = txtMensagem 'IIf(IsNull(Form1.lojaAtual.Recordset!mensagem), "Dinnamus - Dinnamizando sua Empresa", Trim(Form1.lojaAtual.Recordset!mensagem))
    
    
    data5.Recordset.MoveFirst
    txtFormaPagto = Left(data5.Recordset!Forma, 10)
    Dim cLetra As String
    cNomeFormaDePagamentoTEF = ""
    Dim vTEF As String
    
    Dim nValorVenda As Currency
    
    
    
    While Not data5.Recordset.EOF
    
         nValorVenda = nValorVenda + data5.Recordset.Fields("valor").Value
         
         vTEF = ""
         If ControleTEF = "S" Then
            vTEF = IIf(IsNull(data5.Recordset!TEF), "", data5.Recordset!TEF)
         Else
            vTEF = ""
         End If
         txtforma = data5.Recordset!valor
         cLetra = IIf(IsNull(data5.Recordset!letra), "", data5.Recordset!letra)
         
         adoConsultas.RecordSource = "SELECT * FROM CondicoesdeVenda WHERE (loja =" & RetornaCodigoLojaMatriz & ") AND CodigoFormPG='" & IIf(Len(Trim(cLetra)) > 0, Trim(cLetra), "A") & "' and codcaixa=" & cCodCaixa
         adoConsultas.Refresh
         
            
         If adoConsultas.Recordset.RecordCount > 0 And Len(Trim(cLetra)) > 0 Then
             txtNomeForma = adoConsultas.Recordset!descricao
         Else
             txtNomeForma = data5.Recordset!GRUPOFORMA
         End If
         
         
         
         If vTEF = "S" Then 'Venda TEF
            nValorVendaTEF = data5.Recordset!valor
            If nValorVendaTEF > 0 Then
               Orcamento.Enabled = False
               naofaz = "S"
               EntrandoEmVendaTEF = 1
               
               nRetornoVendaTef = IniciarVendaTEF(cNumeroCupomFiscal, nValorVendaTEF, , , txtNomeForma, , CStr(cMensagem), cNotaFiscalCidadao_DOC, cNotaFiscalCidadao_Nome)
               
               EntrandoEmVendaTEF = 0
               
               'MsgBox "Retorno da Funcao IniciaVendaTEF " & nRetornoVendaTef
               
               Orcamento.Enabled = True
               
               If nRetornoVendaTef = 0 Then
                  CupomDarumaFramework = False
                  Exit Function
               End If
               A = 1
            End If
         Else
            DoEvents
            resp = String(MAXRESP, 0)
            If Not DarumaFramework_VerificarImpLigada() Then
               MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
               CupomDarumaFramework = False
               Exit Function
            Else
               If IsNull(data5.Recordset!IMPRESSO_ECF) Or bReimpressao = True Then
                  DoEvents
                  nRetEfetuarFormaDePagamento = 0
                  While nRetEfetuarFormaDePagamento <> 1
                  
                        'nRetEfetuarFormaDePagamento = Daruma_FI_EfetuaFormaPagamento(txtNomeForma, FormatarNumero(txtforma))
                        'MsgBox txtNomeForma & " - " & FormatarNumero(txtforma)
                        'MsgBox txtNomeForma
                        
                        If data5.Recordset.RecordCount = 1 And data5.Recordset.Fields("forma").Value = "1.1" Then
                           Dim nValorDinheiro As Currency
                           If Not IsNull(datPrimaryRs.Recordset.Fields("DINHEIRO").Value) Then
                               nValorDinheiro = datPrimaryRs.Recordset.Fields("DINHEIRO").Value
                           Else
                              nValorDinheiro = Orcamento.nValorDinheiro
                           End If
                           'MsgBox "teste 3 " & txtNomeForma & " - " & nValorDinheiro
                           'nRetEfetuarFormaDePagamento = Daruma_FI_EfetuaFormaPagamento(txtNomeForma, FormatarNumero(Orcamento.nValorDinheiro))
                           nRetEfetuarFormaDePagamento = iCFEfetuarPagamento_ECF_Daruma(txtNomeForma, Replace(FormatarNumero(nValorDinheiro), ".", ","), "")
                        Else
                           'nRetEfetuarFormaDePagamento = Daruma_FI_EfetuaFormaPagamento(txtNomeForma, FormatarNumero(txtforma))
                           'MsgBox "teste 4 " & txtNomeForma & " - " & txtforma
                           nRetEfetuarFormaDePagamento = iCFEfetuarPagamento_ECF_Daruma(txtNomeForma, Replace(FormatarNumero(txtforma), ".", ","), "")
                        End If
                        
                        

                        
                        
                        If nRetEfetuarFormaDePagamento <> 1 Then
                           If MsgBox("Não possivel EFETUAR A FORMA DE PAGAMENTO. DESEJA TENTAR NOVAMENTE", vbYesNo + vbExclamation) = vbNo Then
                              CupomDarumaFramework = False
                              nRetCancelamento = iCFCancelar_ECF_Daruma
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
    
    resp = String(MAXRESP, 0)
   
   If Not DarumaFramework_VerificarImpLigada() Then
      MsgBox "Impressora fiscal não responde !!!!", vbInformation, "DinnamuS"
      CupomDarumaFramework = 0
      Exit Function
   Else
      If bSituacaoTransacaoTef <> 1 Then
         nRetFechamentoCupom = 0
         While nRetFechamentoCupom <> 1
                'MsgBox "teste 5 " & cMensagem
               nRetFechamentoCupom = iCFEncerrar_ECF_Daruma("0", cMensagem)
               If nRetFechamentoCupom <> 1 Then
                  If MsgBox("Não possivel EFETUAR O FECHAMENTO DO CUPOM. DESEJA TENTAR NOVAMENTE", vbYesNo + vbExclamation) = vbNo Then
                     CupomDarumaFramework = False
                     nRetCancelamento = iCFCancelar_ECF_Daruma
                     Exit Function
                  End If
               End If
         Wend
         cOOInicial = Darumaframework_COO_ATUAL_ECF()
         AtualizarCOOVenda dDaoDinnamus, Txtfields(0), CStr(cCOOInicial)
         NumeroSerie = Darumaframework_NumeroSerieECF()
         
         If Len(Trim(cDOcNotaFiscalCidada)) > 0 Then
            NotaFiscalCidada_Registrar cNotaFiscalCidadao_DOC, cNotaFiscalCidadao_Nome, Form1.lojaAtual.Recordset!Codigo, CStr(NumeroSerie), CStr(cOOInicial), date, nValorVenda, Txtfields(0)
         End If
      End If
      
   End If
   If bSituacaoTransacaoTef <> 2 And bSituacaoTransacaoTef <> 1 Then
      DoEvents
      'Daruma_FI_FechaPortaSerial
   End If
   
   CupomDarumaFramework = True
End With
    
    
Exit Function
DFKDFJKDFJ:
MsgBox Err.Description & " - CupomDarumaFramework"
Resume Next

End Function

Function StatusDescontoAtacado() As Boolean
On Error GoTo kdskjd


Dim DescontoAtacado As Boolean

DescontoAtacado = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("descatacado").Value), False, Form1.lojaAtual.Recordset.Fields("descatacado").Value)

 
StatusDescontoAtacado = DescontoAtacado

Exit Function
kdskjd:
MsgBox Err.Description
End Function

Function AtivarInterfaceDescontoAtacado() As Boolean
On Error GoTo kdskjd


Dim DescontoAtacado As Boolean

DescontoAtacado = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("descatacado").Value), False, Form1.lojaAtual.Recordset.Fields("descatacado").Value)

txtDescAtacado.Visible = DescontoAtacado
    
cmdDescAtacado.Visible = DescontoAtacado


AtivarInterfaceDescontoAtacado = True
Exit Function
kdskjd:
MsgBox Err.Description
End Function

Function AtualizarCampoDescontoAtacado(CodigoVenda As Double) As Boolean
On Error GoTo kjfkjsj

txtDescAtacado = CalcularDescontoAtacado(CodigoVenda)



AtualizarCampoDescontoAtacado = True

Exit Function
kjfkjsj:
MsgBox Err.Description
End Function
Function CalcularDescontoAtacado(CodigoVenda As Double) As Currency
On Error GoTo dsjks


Dim DescontoAtacado As Currency
Dim rstTmp As New ADODB.Recordset

Set rstTmp = ListarDescontoAtacado(CodigoVenda, dDaoDinnamus.GetObjetoConexao)

If rstTmp.AbsolutePosition > 0 Then
    While Not rstTmp.EOF
    
        DescontoAtacado = DescontoAtacado + IIf(IsNull(rstTmp.Fields("diferenca").Value), 0, rstTmp.Fields("diferenca").Value)
        
        rstTmp.MoveNext
    Wend
End If




CalcularDescontoAtacado = DescontoAtacado

Exit Function
dsjks:
MsgBox Err.Description
End Function



