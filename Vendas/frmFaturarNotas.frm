VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmFaturarNotas 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Faturar Notas"
   ClientHeight    =   11010
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   14955
   LinkTopic       =   "Form2"
   ScaleHeight     =   11010
   ScaleWidth      =   14955
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin TabDlg.SSTab SSTab1 
      Height          =   9885
      Left            =   135
      TabIndex        =   7
      Top             =   1095
      Width           =   15045
      _ExtentX        =   26538
      _ExtentY        =   17436
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "VENDAS EM ABERTO"
      TabPicture(0)   =   "frmFaturarNotas.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame2"
      Tab(0).Control(1)=   "Frame3"
      Tab(0).Control(2)=   "Frame4"
      Tab(0).Control(3)=   "Frame7"
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "VENDAS FATURADAS"
      TabPicture(1)   =   "frmFaturarNotas.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Frame8"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Frame9"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Frame10"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).ControlCount=   3
      Begin VB.Frame Frame10 
         Caption         =   "Dados das Faturas dos Cliente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   9030
         Left            =   150
         TabIndex        =   38
         Top             =   690
         Width           =   5055
         Begin VB.CommandButton Command1 
            BackColor       =   &H00C0FFFF&
            Caption         =   "&Imprimir Fatura"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1005
            Left            =   3075
            Style           =   1  'Graphical
            TabIndex        =   43
            Top             =   7875
            Width           =   1725
         End
         Begin VB.CommandButton cmdExtornarFaturamento 
            BackColor       =   &H00C0FFFF&
            Caption         =   "&Extornar Fatura"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1005
            Left            =   105
            Picture         =   "frmFaturarNotas.frx":0038
            Style           =   1  'Graphical
            TabIndex        =   42
            Top             =   7860
            Width           =   1470
         End
         Begin VB.Frame Frame11 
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
            Height          =   2385
            Left            =   75
            TabIndex        =   40
            Top             =   5130
            Width           =   4905
            Begin MSDataGridLib.DataGrid dbgFormasPagtoFatura 
               Height          =   1740
               Left            =   90
               TabIndex        =   41
               Top             =   360
               Width           =   4680
               _ExtentX        =   8255
               _ExtentY        =   3069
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
                  DataField       =   "Codforma"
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
                  DataField       =   "Valor"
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
               SplitCount      =   1
               BeginProperty Split0 
                  BeginProperty Column00 
                     ColumnWidth     =   810,142
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2204,788
                  EndProperty
                  BeginProperty Column02 
                     Alignment       =   1
                     ColumnWidth     =   1005,165
                  EndProperty
               EndProperty
            End
         End
         Begin MSDataGridLib.DataGrid dbgFaturamentos 
            Height          =   4650
            Left            =   120
            TabIndex        =   39
            TabStop         =   0   'False
            Top             =   360
            Width           =   4710
            _ExtentX        =   8308
            _ExtentY        =   8202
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
            ColumnCount     =   4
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
               DataField       =   "desconto"
               Caption         =   "Desconto"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column03 
               DataField       =   "TotalBruto"
               Caption         =   "Valor"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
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
                  ColumnWidth     =   1035,213
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   1019,906
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   959,811
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Notas Incluidas na Fatura Selecionada"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3060
         Left            =   5355
         TabIndex        =   35
         Top             =   690
         Width           =   9345
         Begin MSDataGridLib.DataGrid dbgNotaCopoeFatura 
            Height          =   2370
            Left            =   120
            TabIndex        =   36
            TabStop         =   0   'False
            Top             =   360
            Width           =   9105
            _ExtentX        =   16060
            _ExtentY        =   4180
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
            ColumnCount     =   6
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
               DataField       =   "Seq"
               Caption         =   "Seq"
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
               DataField       =   "desconto"
               Caption         =   "Desconto"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column05 
               DataField       =   "TotalBruto"
               Caption         =   "Valor"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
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
                  ColumnWidth     =   1124,787
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1140,095
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   3014,929
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   989,858
               EndProperty
            EndProperty
         End
         Begin VB.Label Label12 
            Caption         =   "<Espaço> - [Des]Marcar Linha   |   <F10> - [Des]Marcar Todos"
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
            Left            =   150
            TabIndex        =   37
            Top             =   2760
            Width           =   6015
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Itens da Venda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5925
         Left            =   5340
         TabIndex        =   33
         Top             =   3825
         Width           =   9345
         Begin MSDataGridLib.DataGrid dbgItensNotaCompoem 
            Height          =   5385
            Left            =   120
            TabIndex        =   34
            Top             =   360
            Width           =   9090
            _ExtentX        =   16034
            _ExtentY        =   9499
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
            ColumnCount     =   7
            BeginProperty Column00 
               DataField       =   "ref"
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
               DataField       =   "Quantidade"
               Caption         =   "Quant"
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
               DataField       =   "Preco"
               Caption         =   "Preço"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column04 
               DataField       =   "descp"
               Caption         =   "%Desc"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column05 
               DataField       =   "Descv"
               Caption         =   "$Desc"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column06 
               DataField       =   "Total"
               Caption         =   "Total"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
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
                  ColumnWidth     =   810,142
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   3344,882
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   615,118
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   794,835
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnWidth     =   734,74
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   1049,953
               EndProperty
               BeginProperty Column06 
                  Alignment       =   1
                  ColumnWidth     =   1049,953
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame7 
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
         Height          =   2385
         Left            =   -74835
         TabIndex        =   31
         Top             =   7425
         Width           =   5745
         Begin MSDataGridLib.DataGrid dbgFormaDePagamento 
            Height          =   1740
            Left            =   120
            TabIndex        =   32
            Top             =   360
            Width           =   5145
            _ExtentX        =   9075
            _ExtentY        =   3069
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
               DataField       =   "Codforma"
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
               DataField       =   "Valor"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   810,142
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   2610,142
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   1110,047
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame4 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   9120
         Left            =   -65445
         TabIndex        =   11
         Top             =   600
         Width           =   5205
         Begin VB.CommandButton cmdFaturar 
            Caption         =   "&Faturar Vendas Selecionadas"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   840
            Left            =   90
            TabIndex        =   24
            Top             =   8055
            Width           =   4965
         End
         Begin VB.Frame Frame5 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2940
            Left            =   75
            TabIndex        =   14
            Top             =   210
            Width           =   4995
            Begin VB.TextBox txtValorAberta 
               Alignment       =   1  'Right Justify
               BackColor       =   &H0080FFFF&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   630
               Left            =   2835
               Locked          =   -1  'True
               TabIndex        =   27
               Top             =   2055
               Width           =   1995
            End
            Begin VB.TextBox txtQtVendas 
               Alignment       =   1  'Right Justify
               BackColor       =   &H0080FFFF&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   3420
               Locked          =   -1  'True
               TabIndex        =   16
               Top             =   1290
               Width           =   1395
            End
            Begin VB.Label Label5 
               Caption         =   "Tot. Faturas Abertas"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   120
               TabIndex        =   28
               Top             =   2145
               Width           =   2610
            End
            Begin VB.Label Label4 
               Caption         =   "Qt. de Vendas"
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
               Left            =   150
               TabIndex        =   17
               Top             =   1335
               Width           =   1275
            End
            Begin VB.Label Label3 
               Alignment       =   2  'Center
               BackColor       =   &H00404040&
               BackStyle       =   0  'Transparent
               Caption         =   "RESUMO DE VENDAS EM ABERTO"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   465
               TabIndex        =   15
               Top             =   390
               Width           =   3960
            End
            Begin VB.Image Image1 
               Height          =   945
               Left            =   120
               Picture         =   "frmFaturarNotas.frx":0CAE
               Stretch         =   -1  'True
               Top             =   165
               Width           =   4785
            End
         End
         Begin VB.Frame Frame6 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   4800
            Left            =   75
            TabIndex        =   12
            Top             =   3150
            Width           =   5010
            Begin VB.TextBox txtValorFaturar 
               Alignment       =   1  'Right Justify
               BackColor       =   &H0080FFFF&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   630
               Left            =   2730
               Locked          =   -1  'True
               TabIndex        =   25
               Top             =   3720
               Width           =   1995
            End
            Begin VB.TextBox txtDesconto 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   3315
               TabIndex        =   22
               Top             =   2895
               Width           =   1395
            End
            Begin VB.TextBox txtQtVendasSelecionado 
               Alignment       =   1  'Right Justify
               BackColor       =   &H0080FFFF&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   3300
               Locked          =   -1  'True
               TabIndex        =   19
               Top             =   1305
               Width           =   1395
            End
            Begin VB.TextBox txtValorTotalSelecionado 
               Alignment       =   1  'Right Justify
               BackColor       =   &H0080FFFF&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   3300
               Locked          =   -1  'True
               TabIndex        =   18
               Top             =   2115
               Width           =   1395
            End
            Begin VB.Label Label9 
               Caption         =   "(=) Total a Faturar"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   345
               Left            =   315
               TabIndex        =   26
               Top             =   3810
               Width           =   2340
            End
            Begin VB.Label Label8 
               Caption         =   "(-) Desconto"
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
               Left            =   360
               TabIndex        =   23
               Top             =   2985
               Width           =   1965
            End
            Begin VB.Label Label7 
               Caption         =   "Qt. de Vendas Selecionadas"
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
               Left            =   330
               TabIndex        =   21
               Top             =   1350
               Width           =   2700
            End
            Begin VB.Label Label6 
               Caption         =   "Valor Total Selecionado"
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
               Left            =   330
               TabIndex        =   20
               Top             =   2205
               Width           =   2160
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               BackColor       =   &H00404040&
               BackStyle       =   0  'Transparent
               Caption         =   "TOTAL DE VENDAS A FATURAR"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   330
               Left            =   165
               TabIndex        =   13
               Top             =   390
               Width           =   4110
            End
            Begin VB.Image Image2 
               Height          =   945
               Left            =   120
               Picture         =   "frmFaturarNotas.frx":114E
               Stretch         =   -1  'True
               Top             =   165
               Width           =   4755
            End
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Itens da Venda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3705
         Left            =   -74850
         TabIndex        =   10
         Top             =   3690
         Width           =   9345
         Begin MSDataGridLib.DataGrid dbgItensNota 
            Height          =   3075
            Left            =   120
            TabIndex        =   6
            Top             =   360
            Width           =   9090
            _ExtentX        =   16034
            _ExtentY        =   5424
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
            ColumnCount     =   7
            BeginProperty Column00 
               DataField       =   "ref"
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
               DataField       =   "Quantidade"
               Caption         =   "Quant"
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
               DataField       =   "Preco"
               Caption         =   "Preço"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column04 
               DataField       =   "descp"
               Caption         =   "%Desc"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column05 
               DataField       =   "Descv"
               Caption         =   "$Desc"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column06 
               DataField       =   "Total"
               Caption         =   "Total"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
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
                  ColumnWidth     =   810,142
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   3344,882
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   615,118
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   794,835
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnWidth     =   734,74
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   1049,953
               EndProperty
               BeginProperty Column06 
                  Alignment       =   1
                  ColumnWidth     =   1049,953
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Dados da Venda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3060
         Left            =   -74850
         TabIndex        =   9
         Top             =   585
         Width           =   9345
         Begin MSDataGridLib.DataGrid dbgDadosVendas 
            Height          =   2370
            Left            =   120
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   360
            Width           =   9105
            _ExtentX        =   16060
            _ExtentY        =   4180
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
            ColumnCount     =   7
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
               DataField       =   "Seq"
               Caption         =   "Seq"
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
               DataField       =   "desconto"
               Caption         =   "Desconto"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column05 
               DataField       =   "TotalBruto"
               Caption         =   "Valor"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column06 
               DataField       =   "marcarfaturada"
               Caption         =   "Marcar"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   5
                  Format          =   ""
                  HaveTrueFalseNull=   1
                  TrueValue       =   "** SIM **"
                  FalseValue      =   "** não **"
                  NullValue       =   "** não **"
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               MarqueeStyle    =   3
               BeginProperty Column00 
                  ColumnWidth     =   1124,787
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1140,095
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   2190,047
               EndProperty
               BeginProperty Column04 
                  Alignment       =   1
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   989,858
               EndProperty
               BeginProperty Column06 
                  Alignment       =   2
                  ColumnWidth     =   959,811
               EndProperty
            EndProperty
         End
         Begin VB.Label Label11 
            Caption         =   "<Espaço> - [Des]Marcar Linha   |   <F12> - [Des]Marcar Todos"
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
            Left            =   150
            TabIndex        =   30
            Top             =   2760
            Width           =   6015
         End
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   840
      Left            =   135
      TabIndex        =   5
      Top             =   165
      Width           =   14985
      Begin MSMask.MaskEdBox mskBusca 
         Height          =   315
         Left            =   2100
         TabIndex        =   1
         Top             =   315
         Width           =   1920
         _ExtentX        =   3387
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin VB.ComboBox cbOpBusca 
         Height          =   315
         ItemData        =   "frmFaturarNotas.frx":15EE
         Left            =   870
         List            =   "frmFaturarNotas.frx":15FE
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   315
         Width           =   1260
      End
      Begin VB.CommandButton cmdPesquisar 
         Caption         =   "&Pesquisar"
         Height          =   345
         Left            =   8235
         TabIndex        =   3
         Top             =   285
         Width           =   1080
      End
      Begin MSDataListLib.DataCombo dcClientes 
         Height          =   315
         Left            =   4665
         TabIndex        =   2
         Top             =   315
         Width           =   3570
         _ExtentX        =   6297
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.Label Label10 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Nome"
         Height          =   315
         Left            =   4050
         TabIndex        =   29
         Top             =   315
         Width           =   615
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Localizar"
         Height          =   315
         Left            =   90
         TabIndex        =   8
         Top             =   315
         Width           =   765
      End
   End
End
Attribute VB_Name = "frmFaturarNotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoFaturamento As Double
Public Processo_Concluido As Boolean
Private nCodigoOpCaixa As Integer
Private nFilialVenda  As Integer
Private txtCaixa As String
Private vCodigoControleCX As String
'Private WithEvents fmtMyFormat As StdDataFormat
Private bDesativaFormActive As Boolean
Private dDao As New DAO_DinnamuS.conexao

Private Sub cbOpBusca_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cbOpBusca_LostFocus()
On Error GoTo skdskj

If cbOpBusca = "CNPJ" Then
    mskBusca.Mask = ""
    mskBusca = ""
    mskBusca.Mask = "99.999.999/9999-99"
ElseIf cbOpBusca = "CPF" Then
    mskBusca.Mask = ""
    mskBusca = ""
    mskBusca.Mask = "999.999.999-99"
Else
    mskBusca.Mask = ""
    mskBusca = ""

End If


Exit Sub
skdskj:
MsgBox Err.Description
End Sub

Private Sub cmdExtornarFaturamento_Click()
On Error GoTo skdjksj
If VerificaAcesso("ExtornarFaturamento") = 1 Then
    If MsgBox("Confirma a exclusão do faturamento?", vbQuestion + vbYesNo) = vbYes Then
        Dim rstTmp As New ADODB.Recordset
        
        Set rstTmp = dbgFaturamentos.DataSource
        With rstTmp
             If .AbsolutePosition > 0 Then
                If IIf(IsNull(!controlecx), "", !controlecx) <> vCodigoControleCX Then
                   MsgBox "Não é possível realizar o cancelamento. O faturamento foi efetivado em outro movimento de Caixa", vbExclamation
                Else
                    If Faturar_ExtornaFaturamento(!Codigo, Form1.lojaAtual.Recordset!Codigo) Then
                        MsgBox "Faturamento excluido com sucesso", vbInformation
                        cmdPesquisar_Click
                        AtualizarGridVendasFaturadas
                    Else
                        MsgBox "Não foi possível excluir o Faturamento ", vbExclamation
                    End If
                End If
             End If
        End With
    End If
Else
    MsgBox "Usuário não possui permissão para extornar o faturamento", vbExclamation
End If
Exit Sub
skdjksj:
MsgBox Err.Description
End Sub

Private Sub cmdFaturar_Click()
On Error GoTo kfjkdjsk


If IsNumeric(txtValorFaturar) Then
If CCur(Format(txtValorFaturar, "0.00")) > 0 Then
    If VerificaAcesso("FazerFaturamento") = 1 Then
        Processo_Concluido = False
        FormasPG.nFilial = nFilialVenda
        'FormasPG.vCodigoControle = -Val(Replace(doc, "D", ""))
        'FormasPG.cParcela = parcela
        Set FormasPG.clNotasFaturadas = MontaListaDuplicatasSelecionadas()
        FormasPG.vValorPG = CCur(Format(txtValorFaturar, "0.00"))
        FormasPG.vDataPG = date
        FormasPG.vCodCliente = dcClientes.BoundText
        FormasPG.vNomeCliente = dcClientes
        FormasPG.vFormulario = Me.name
        FormasPG.Cod_Controle_Caixa = vCodigoControleCX
        FormasPG.Cod_Objeto_Caixa = cCodCaixa
        FormasPG.Cod_Operador_Caixa = nCodigoOpCaixa
        
        FormasPG.Show 1
        
        If Processo_Concluido Then
           cmdPesquisar_Click
           MsgBox "Notas Faturadas com sucesso!!!", vbExclamation
        End If
    Else
        MsgBox "Usuário não possue permissão para realizar este procedimento", vbInformation
    End If
Else
    MsgBox "Não existe nenhum nota selecionada", vbExclamation
    
End If
End If
Exit Sub
kfjkdjsk:
MsgBox Err.Description
End Sub
Function MontaListaDuplicatasSelecionadas() As Collection
On Error GoTo kdjskjk
Dim clRetorna As New Collection
    
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgDadosVendas.DataSource
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
        
                  If IIf(IsNull(.Fields("marcarfaturada").Value), False, .Fields("MarcarFaturada").Value) Then
                     clRetorna.Add .Fields("Codigo").Value
                  End If
                  .MoveNext
        Wend
     End If
End With

Set MontaListaDuplicatasSelecionadas = clRetorna

Exit Function
kdjskjk:
MsgBox Err.Description
End Function
Private Sub cmdImprimirNota_Click()
On Error GoTo kdjskjk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgFaturamentos.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        Dim nCodigoFaturamento As Double
        nCodigoFaturamento = .Fields("Codigo").Value
        frmNotaFiscal.txtCodigoNota = nCodigoFaturamento
        frmNotaFiscal.Show 1
        
        
     End If
End With



Exit Sub
kdjskjk:
MsgBox Err.Description
End Sub

Private Sub cmdPesquisar_Click()
On Error GoTo skdjsk

If IsNumeric(dcClientes.BoundText) Then
     
     Faturar_AtualizarCampoMarca CDbl(dcClientes.BoundText), , 0
     
     Set dbgItensNota.DataSource = Nothing
     dbgItensNota.Refresh
     Set dbgFormaDePagamento.DataSource = Nothing
     dbgFormaDePagamento.Refresh
     
     Set dbgDadosVendas.DataSource = PreencherDadosVendas(CDbl(dcClientes.BoundText), Form1.lojaAtual.Recordset!Codigo)
     Dim clDadosNotas As New Collection
     
     Set clDadosNotas = Faturar_Somar_E_Contar_TodasAsNotas(dcClientes.BoundText)
     txtQtVendas = Format(clDadosNotas("Quantidade"), "###,##0.00 ")
     txtValorAberta = Format(clDadosNotas("Valor"), "###,##0.00 ")
          
     AtualizarCamposTotais
     
     dbgDadosVendas.SetFocus
     
End If



Exit Sub
skdjsk:
MsgBox Err.Description

End Sub
Sub AtualizarGridVendasFaturadas()
On Error GoTo skdjskj

Set dbgFaturamentos.DataSource = Faturar_FaturasDoCliente(dcClientes.BoundText)


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Sub AtualizarCamposTotais()
On Error GoTo skdjskj

     Set clDadosNotas = Faturar_Somar_E_Contar_TodasAsNotas(dcClientes.BoundText, True)
     txtQtVendasSelecionado = Format(clDadosNotas("Quantidade"), "###,##0.00 ")
     txtValorTotalSelecionado = Format(clDadosNotas("Valor"), "###,##0.00 ")
     txtDesconto = 0
     txtValorFaturar = Format(clDadosNotas("Valor"), "###,##0.00 ")
     
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Command4_Click()

End Sub

Private Sub dbgDadosVendas_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgDadosVendas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtDesconto.SetFocus
End If
End Sub

Private Sub dbgDadosVendas_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skdjskjk
    Dim bRetorno As Boolean
  
    If KeyCode = 32 Or KeyCode = vbKeyF12 Then
        Dim rstTmp As New ADODB.Recordset
    End If
    If KeyCode = 32 Then
    
       Set rstTmp = dbgDadosVendas.DataSource
       
       With rstTmp
            If .AbsolutePosition > 0 Then
               Dim nCodigo As Double
               nCodigo = !Codigo
               bRetorno = Faturar_AtualizarCampoMarca(CDbl(dcClientes.BoundText), !Codigo, -1)
               If Not bRetorno Then
                    MsgBox "Não foi possível atualizar o campo", vbExclamation
               End If
            End If
       End With
       
                  
       Set dbgDadosVendas.DataSource = rstTmp
    ElseIf KeyCode = vbKeyF12 Then
            
            Set rstTmp = dbgDadosVendas.DataSource
            Dim bValorMarca As Boolean
            With rstTmp
                 If .AbsolutePosition > 0 Then
                    bValorMarca = IIf(IsNull(!MarcarFaturada), False, !MarcarFaturada)
                 End If
                 bRetorno = Faturar_AtualizarCampoMarca(dcClientes.BoundText, , IIf(bValorMarca, 0, 1))
                 
            End With
        
    End If
    If bRetorno Then
        Set dbgDadosVendas.DataSource = PreencherDadosVendas(dcClientes.BoundText, Form1.lojaAtual.Recordset!Codigo)
        If KeyCode = 32 Then
            Set rstTmp = dbgDadosVendas.DataSource
            rstTmp.Find ("codigo=" & nCodigo)
        End If
        AtualizarCamposTotais
    End If
Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub dbgDadosVendas_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dbgDadosVendas_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdsj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgDadosVendas.DataSource

With rstTmp
    If .AbsolutePosition > 0 Then
       Set dbgItensNota.DataSource = Faturar_ItensNota(!Codigo)
       Set dbgFormaDePagamento.DataSource = Faturar_PagtoNota(!Codigo)
    Else
       Set dbgItensNota.DataSource = Nothing
       Set dbgFormaDePagamento.DataSource = Nothing
    End If
End With


Exit Sub
skdsj:
MsgBox Err.Description
End Sub


Private Sub dbgFaturamentos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjsk

Dim rstTmp As New ADODB.Recordset
Set dbgItensNotaCompoem.DataSource = Nothing
dbgItensNotaCompoem.Refresh

Set rstTmp = dbgFaturamentos.DataSource
With rstTmp
    If .AbsolutePosition > 0 Then
       Set dbgFormasPagtoFatura.DataSource = Faturar_PagtoNota(!Codigo)
       Set dbgNotaCopoeFatura.DataSource = Faturar_NotaCompoemFatura(!Codigo)
    End If
End With

Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

Private Sub dbgNotaCopoeFatura_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNotaCopoeFatura.DataSource
With rstTmp
    If .AbsolutePosition > 0 Then
        Set dbgItensNotaCompoem.DataSource = Faturar_ItensNota(!Codigo)
    End If
        

End With


Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub dcClientes_KeyPress(KeyAscii As Integer)
On Error GoTo dkjskjdk
    
    If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
    
Exit Sub
dkjskjdk:
MsgBox Err.Description
End Sub

Private Sub dcClientes_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo AJSDKAJSK


    If KeyCode <> vbKeyDown And KeyCode <> vbKeyLeft Then
       If Len(Trim(dcClientes)) > 0 Then
          Inicializar_DC_Clientes Form1.lojaAtual.Recordset!Codigo, , dcClientes
       End If
    End If
       
Exit Sub
AJSDKAJSK:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
On Error GoTo aksjdkasj
    If Not bDesativaFormActive Then
        SSTab1.Tab = 0
        cbOpBusca.SetFocus
        SendKeys "{down}"
        bDesativaFormActive = True
        Dim rstDadosCaixa As New ADODB.Recordset
        
        Set rstDadosCaixa = dDao.GerarResultSet("SELECT * FROM caixas WHERE Status = 'A' AND codigo = " & cCodCaixa & " and loja=" & Form1.lojaAtual.Recordset!Codigo)
        
        If rstDadosCaixa.RecordCount = 0 Then
           MsgBox "O caixa não esta aberto", vbInformation, Me.Caption
           Unload Me
           Exit Sub
        Else
            vCodigoControleCX = rstDadosCaixa!controlecx
            txtCaixa = IIf(IsNull(rstDadosCaixa!nome), "", rstDadosCaixa!nome)
            nCodigoOpCaixa = IIf(IsNull(rstDadosCaixa!operadorcx), 0, rstDadosCaixa!operadorcx)
            
            If IsNull(rstDadosCaixa!Filial) Then
               MsgBox "É necessário vincular o caixa a uma LOCALIZAÇÃO DE ESTOQUE !!!", vbInformation
               Unload Me
               Exit Sub
            End If
            nFilialVenda = IIf(IsNull(rstDadosCaixa!Filial), 0, rstDadosCaixa!Filial)
        End If
    End If
        
    
Exit Sub
aksjdkasj:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo ksjkdjs
        
        If Not dDao.AbrirConexaoUniversal(True) Then
            MsgBox "Não foi possível estabelecer a Conexão"
            cmdPesquisar.Enabled = False
        End If
        
        If Not InicializarUI() Then
            MsgBox "Não foi possível inicializar a UI", vbInformation
            cmdPesquisar.Enabled = False
            
        End If
        
        
Exit Sub
ksjkdjs:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
        dDao.FechaConexaoUniversal , True
End Sub

Function InicializarUI() As Boolean
On Error GoTo skdjskjk

If Not Inicializar_DC_Clientes(Form1.lojaAtual.Recordset!Codigo) Then Exit Function


InicializarUI = True

Exit Function
skdjskjk:
MsgBox Err.Description
End Function

Function Inicializar_DC_Clientes(nCodigoLoja As Integer, Optional nCodigoCliente As Double, Optional CNOME As String) As Boolean
On Error GoTo skdjskjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select codigo,nome from clientes where LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & IIf(nCodigoCliente > 0, " and codigo=" & nCodigoCliente, "") & IIf(Len(Trim(CNOME)) > 0, " and nome like '" & CNOME & "%'", "") & " order by nome")

Set dcClientes.RowSource = rstTmp

dcClientes.BoundColumn = "codigo"
dcClientes.ListField = "nome"

Inicializar_DC_Clientes = True

Exit Function
skdjskjk:
MsgBox Err.Description

End Function

Function PreencherDadosVendas(nCodigoCliente As Double, nLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskjk

Dim cStringSQL As String

cStringSQL = "select d.codigo,cast(d.codigocotacao as varchar) +'-'+ cast(d.codigoorcamento as varchar) seq," & _
             "d.data,d.vendedor,d.desconto,d.marcarfaturada ,sum(p.valor) totalbruto from dadosorc d " & _
             " inner join pagtoorc p on p.codigo=d.codigo " & _
             "where p.destino='** FATURADA **' and isnull(d.faturada,0)=0 and d.recebido='S' " & _
             " and d.codcliente=" & nCodigoCliente & " and d.loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, , dDao) & ")" & _
             " group by d.codigo,cast(d.codigocotacao as varchar) +'-'+ cast(d.codigoorcamento as varchar) ,d.data,d.vendedor,d.desconto,d.marcarfaturada "

Set PreencherDadosVendas = dDao.GerarResultSet(cStringSQL)

Exit Function
skdjskjk:
MsgBox Err.Description


End Function


Function PesquisarCliente(cOpbusca As String, cTextoBusca As String, nLoja As Integer) As Collection
On Error GoTo skdjskjk

Dim clRetorno As New Collection
Dim nCodigoCliente As Double
Dim cCampoBusca As String
Dim rstTmp As New ADODB.Recordset
cTextoBusca = Replace(Replace(Replace(cTextoBusca, ".", ""), "-", ""), "/", "")
If cOpbusca = "CNPJ" Or cOpbusca = "CPF" Then
    cCampoBusca = " replace(replace(replace(cpf,'.',''),'-',''),'/','') = '" & cTextoBusca & "'"
ElseIf cOpbusca = "R.G." Or cOpbusca = "I.E." Then
       cCampoBusca = " replace(replace(replace(rg,'.',''),'-',''),'/','') = '" & cTextoBusca & "'"
Else
    cCampoBusca = "codigo=" & cTextoBusca
End If


Set rstTmp = dDao.GerarResultSet("select codigo,nome from clientes where " & cCampoBusca & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")")
With rstTmp
     If .RecordCount > 0 Then
        nCodigoCliente = !Codigo
        clRetorno.Add .Fields("codigo").Value, "Codigo"
        clRetorno.Add .Fields("nome").Value, "Nome"
     End If
End With

Set PesquisarCliente = clRetorno

Exit Function
skdjskjk:
MsgBox Err.Description

End Function

Private Sub mskBusca_KeyPress(KeyAscii As Integer)
On Error GoTo SDJSKJK

If KeyAscii = 13 Then
    If Len(Trim(mskBusca)) > 0 And Len(Trim(cbOpBusca)) > 0 Then
       Dim clDados As New Collection
       Set clDados = PesquisarCliente(cbOpBusca, mskBusca, Form1.lojaAtual.Recordset!Codigo)
       If clDados.Count = 0 Then
           MsgBox "Cliente não localizado", vbExclamation
           dcClientes.BoundText = ""
           mskBusca.SetFocus
       Else
           Inicializar_DC_Clientes Form1.lojaAtual.Recordset!Codigo, clDados(1)
           dcClientes.BoundText = clDados(1)
           cmdPesquisar.SetFocus
       End If
    Else
        dcClientes.SetFocus
    End If
End If

Exit Sub
SDJSKJK:
MsgBox Err.Description

End Sub

Function Faturar_AtualizarCampoMarca(nCodigoCliente As Double, Optional nCodigoVenda As Double, Optional nForcaValor As Integer) As Boolean
On Error GoTo skdjskj


Faturar_AtualizarCampoMarca = dDao.ExecutaSQL("update dadosorc set marcarfaturada=" & IIf(nForcaValor = -1, "case when isnull(marcarfaturada,0) =0 then 1 else 0 end", nForcaValor) & " where codcliente = " & nCodigoCliente & IIf(nCodigoVenda > 0, " and codigo=" & nCodigoVenda, ""))

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function Faturar_ItensNota(nCodigo As Double) As ADODB.Recordset
On Error GoTo skdjskj


Set Faturar_ItensNota = dDao.GerarResultSet("select * from itensorc where codigo =" & nCodigo)



Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function Faturar_PagtoNota(nCodigo As Double) As ADODB.Recordset
On Error GoTo skdjskj

Set Faturar_PagtoNota = dDao.GerarResultSet("select * from pagtoorc where codigo =" & nCodigo)

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function Faturar_Somar_E_Contar_TodasAsNotas(nCodigoCliente As Double, Optional bSomenteMarcadas As Boolean) As Collection
On Error GoTo kdkasjdka
Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset
Dim nValor As Currency
Dim cStringSQL  As String

cStringSQL = "select count(distinct d.codigo) QuantidadeNotas , sum(p.valor) ValorTotalNotas " & _
             "from dadosorc d " & _
             " inner join pagtoorc p on p.codigo=d.codigo " & _
             "where p.destino='** FATURADA **' and isnull(d.faturada,0)=0 and d.recebido='S' " & _
             " and d.codcliente=" & nCodigoCliente & " and d.loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, , dDao) & ")" & _
             IIf(bSomenteMarcadas, " and d.marcarfaturada=1", "")
             


Set rstTmp = dDao.GerarResultSet(cStringSQL)

With rstTmp
      If .RecordCount > 0 Then
         clRetorno.Add IIf(IsNull(.Fields("QuantidadeNotas").Value), 0, .Fields("QuantidadeNotas").Value), "Quantidade"
         clRetorno.Add IIf(IsNull(.Fields("ValorTotalNotas").Value), 0, .Fields("ValorTotalNotas").Value), "Valor"
      End If
End With

Set Faturar_Somar_E_Contar_TodasAsNotas = clRetorno

Exit Function
kdkasjdka:
MsgBox Err.Description
End Function

Function Faturar_ContarTodasAsNotas(nCodigoCliente As Double) As Currency
On Error GoTo kdkasjdka
Dim nValor As Currency

'nValor = dDao.GerarResultSet("select sum(valor) ValorTotal from dadosorc do inner join pagtoorc pa on da.codigo=pa.codigo where isnull(da.faturada,0)=0 and da.codcliente='" & nCodigoCliente & "' and pa.destino='** FATURADA **'")

Exit Function
kdkasjdka:
MsgBox Err.Description
End Function

Private Sub SSTab1_Click(PreviousTab As Integer)
If SSTab1.Tab = 1 Then
  AtualizarGridVendasFaturadas
End If
End Sub

Private Sub txtDesconto_GotFocus()
txtDesconto.BackColor = &HC0FFFF
txtDesconto.SelStart = 0
txtDesconto.SelLength = Len(txtDesconto)

End Sub

Private Sub txtDesconto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   cmdFaturar.SetFocus
End If
End Sub

Private Sub txtDesconto_LostFocus()
On Error GoTo kdsjdk


If IsNumeric(txtDesconto) Then
   If VerificaAcesso("DescontoFat") = 1 Then
        Dim clDados As New Collection
        Set clDados = Faturar_Somar_E_Contar_TodasAsNotas(dcClientes.BoundText, True)
        
        txtValorFaturar = Format(clDados("Valor") - CCur(Format(txtDesconto, "0.00")), "###,##0.00")
   Else
        MsgBox "Usuário não possui permissão para liberar desconto", vbExclamation
        txtDesconto = ""
   End If
Else
    txtDesconto = "0"
End If

txtDesconto.BackColor = &HFFFFFF
Exit Sub
kdsjdk:
MsgBox Err.Description
End Sub
Function Faturar_FaturasDoCliente(nCodigoCliente As Double) As ADODB.Recordset
On Error GoTo skdjskj
Dim rstTmp As ADODB.Recordset
Dim cStringSQL As String
cStringSQL = "select d.controlecx,d.codigo,cast(d.codigocotacao as varchar) +'-'+ cast(d.codigoorcamento as varchar) seq," & _
             "d.data,d.vendedor,d.desconto, sum(p.valor) TotalBruto from dadosorc d inner join pagtoorc p on p.codigo=d.codigo where d.codcliente='" & nCodigoCliente & "' and recebido='F'  group by d.codigo,cast(d.codigocotacao as varchar) +'-'+ cast(d.codigoorcamento as varchar),d.data,d.vendedor,d.desconto,d.controlecx"

Set rstTmp = dDao.GerarResultSet(cStringSQL)

Set Faturar_FaturasDoCliente = rstTmp

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function Faturar_NotaCompoemFatura(nCodigoFatura As Double) As ADODB.Recordset
On Error GoTo skjskj
Dim rstTmp As New ADODB.Recordset
Dim cStringSQL As String

cStringSQL = "select d.codigo,cast(d.codigocotacao as varchar) +'-'+ cast(d.codigoorcamento as varchar) seq," & _
             "d.data,d.vendedor,d.desconto,d.marcarfaturada ,sum(p.valor) totalbruto from dadosorc d " & _
             " inner join pagtoorc p on p.codigo=d.codigo " & _
             "where d.codigodocfaturado= " & nCodigoFatura & _
             " group by d.codigo,cast(d.codigocotacao as varchar) +'-'+ cast(d.codigoorcamento as varchar) ,d.data,d.vendedor,d.desconto,d.marcarfaturada "

Set rstTmp = dDao.GerarResultSet(cStringSQL)

Set Faturar_NotaCompoemFatura = rstTmp

Exit Function
skjskj:
MsgBox Err.Description
End Function

Function Faturar_ExtornaFaturamento(nCodigoFaturamento As Double, nCodigoLoja As Integer) As Boolean
On Error GoTo sdjsjk

dDao.IniciarTransaction

If Faturar_ExtornaFaturamento_Acao(nCodigoFaturamento, nCodigoLoja) Then
   dDao.GravarTransacao
   Faturar_ExtornaFaturamento = True
Else
   dDao.DefazerTransacao
End If




Exit Function
sdjsjk:
MsgBox Err.Description
End Function
Function Faturar_ExtornaFaturamento_Acao(nCodigoFaturamento As Double, nLoja As Integer) As Boolean
On Error GoTo sdjsjk

If Not dDao.ExecutaSQL("update dadosorc set faturada=0 where codigodocfaturado=" & nCodigoFaturamento) Then Exit Function

If Not dDao.ExecutaSQL("delete from dadosorc where codigo=" & nCodigoFaturamento) Then Exit Function

If Not dDao.ExecutaSQL("DELETE FROM VENDASCARTAO WHERE DOC='" & nCodigoFaturamento & "' and loja=" & nLoja) Then Exit Function

If Not dDao.ExecutaSQL("delete from cheques where numero='" & nCodigoFaturamento & "' and loja=" & nLoja) Then Exit Function

If Not dDao.ExecutaSQL("delete from areceber where titulo='" & nCodigoFaturamento & "' and loja=" & nLoja) Then Exit Function

Faturar_ExtornaFaturamento_Acao = True

Exit Function
sdjsjk:
MsgBox Err.Description
End Function



