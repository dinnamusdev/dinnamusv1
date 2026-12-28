VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form MovProdEst 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Movimentação de Estoque"
   ClientHeight    =   6510
   ClientLeft      =   1095
   ClientTop       =   435
   ClientWidth     =   11865
   Icon            =   "MovProdEst.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6510
   ScaleWidth      =   11865
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Height          =   1440
      Left            =   120
      TabIndex        =   2
      Top             =   60
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Movimentação"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   5370
         TabIndex        =   9
         Top             =   120
         Width           =   6150
         Begin VB.TextBox txtFields 
            DataField       =   "codmov"
            DataSource      =   "datPrimaryRS"
            Height          =   330
            Index           =   2
            Left            =   1080
            TabIndex        =   10
            Top             =   240
            Width           =   540
         End
         Begin MSDataListLib.DataCombo dbcombo1 
            Bindings        =   "MovProdEst.frx":1CFA
            DataField       =   "nomemov"
            DataSource      =   "datPrimaryRs"
            Height          =   315
            Left            =   2520
            TabIndex        =   11
            Top             =   255
            Width           =   3510
            _ExtentX        =   6191
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "descricao"
            Text            =   ""
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            Caption         =   "Cod. Mov.:"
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
            Index           =   2
            Left            =   120
            TabIndex        =   17
            Top             =   300
            Width           =   855
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            Caption         =   "Nome:"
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
            Index           =   4
            Left            =   1920
            TabIndex        =   16
            Top             =   300
            Width           =   525
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            Caption         =   "Tipo:"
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
            Index           =   5
            Left            =   120
            TabIndex        =   15
            Top             =   665
            Width           =   405
         End
         Begin VB.Label lbTipo 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   675
            TabIndex        =   14
            Top             =   620
            Width           =   945
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            Caption         =   "Feito:"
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
            Index           =   7
            Left            =   1920
            TabIndex        =   13
            Top             =   660
            Width           =   450
         End
         Begin VB.Label lbFeito 
            Alignment       =   2  'Center
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   1  'Fixed Single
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
            Left            =   2520
            TabIndex        =   12
            Top             =   615
            Width           =   945
         End
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codigo"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   0
         Left            =   765
         Locked          =   -1  'True
         TabIndex        =   3
         Top             =   240
         Width           =   1470
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryrs"
         Height          =   330
         Left            =   2700
         TabIndex        =   4
         Top             =   210
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   582
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
         Bindings        =   "MovProdEst.frx":1D0E
         Height          =   330
         Left            =   2700
         TabIndex        =   5
         Top             =   960
         Width           =   2490
         _ExtentX        =   4392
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
      Begin MSDataListLib.DataCombo dcFilial 
         Bindings        =   "MovProdEst.frx":1D2A
         Height          =   330
         Left            =   2700
         TabIndex        =   43
         Top             =   585
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         ListField       =   "NomeFilial"
         BoundColumn     =   "CodigoFilial"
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
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Localização do Estoque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   6
         Left            =   150
         TabIndex        =   44
         Top             =   600
         Width           =   2040
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Data:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   2265
         TabIndex        =   8
         Top             =   270
         Width           =   1560
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Código:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   255
         Width           =   660
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Tabela:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   6
         Top             =   945
         Width           =   660
      End
   End
   Begin VB.Frame famImpressao 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1305
      Left            =   4080
      TabIndex        =   18
      Top             =   2640
      Visible         =   0   'False
      Width           =   4150
      Begin VB.CommandButton btImprimir 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Imprimir - F9"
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
         Left            =   2880
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   1020
         Width           =   1215
      End
      Begin VB.OptionButton optImpressora 
         BackColor       =   &H00000000&
         Caption         =   "Bobina (Mini-impressora)."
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
         Height          =   210
         Index           =   0
         Left            =   0
         TabIndex        =   21
         Top             =   360
         Width           =   2535
      End
      Begin VB.OptionButton optImpressora 
         BackColor       =   &H00000000&
         Caption         =   "Papel A4."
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
         Height          =   210
         Index           =   1
         Left            =   0
         TabIndex        =   20
         Top             =   810
         Width           =   1935
      End
      Begin VB.CommandButton Command9 
         BackColor       =   &H00C0C0C0&
         Caption         =   "x"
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
         Left            =   3920
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   10
         Width           =   255
      End
      Begin Crystal.CrystalReport GuiaDeMovimantacao 
         Left            =   2400
         Top             =   840
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowCloseBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin MSComDlg.CommonDialog impressora 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Image Image2 
         Height          =   1350
         Left            =   5
         Picture         =   "MovProdEst.frx":1D43
         Top             =   0
         Width           =   4125
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00DDECEE&
      BorderStyle     =   0  'None
      Height          =   4095
      Left            =   90
      TabIndex        =   33
      Top             =   1335
      Width           =   11715
      Begin VB.TextBox txtOBS 
         Height          =   330
         Left            =   675
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   45
         Top             =   3645
         Width           =   8115
      End
      Begin VB.TextBox ret 
         Height          =   285
         Left            =   1965
         TabIndex        =   40
         Top             =   1920
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.TextBox tipome 
         DataField       =   "tipomov"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   1965
         Locked          =   -1  'True
         TabIndex        =   39
         Top             =   1920
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.TextBox Situacao 
         Height          =   285
         Left            =   1605
         TabIndex        =   38
         Text            =   "Text1"
         Top             =   2505
         Visible         =   0   'False
         Width           =   420
      End
      Begin VB.CommandButton Command1 
         Caption         =   "+"
         Height          =   300
         Left            =   1965
         TabIndex        =   37
         Top             =   1920
         Visible         =   0   'False
         Width           =   345
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00C8E4EA&
         Caption         =   "Apaga Item - F8"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   10350
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   3660
         Width           =   1275
      End
      Begin VB.CommandButton Command4 
         BackColor       =   &H00C8E4EA&
         Caption         =   "Apaga Todos - F7"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   8850
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   3660
         Width           =   1515
      End
      Begin VB.Timer Timer1 
         Interval        =   500
         Left            =   1965
         Top             =   1920
      End
      Begin MSDataGridLib.DataGrid dbgrid1 
         Bindings        =   "MovProdEst.frx":4AF3
         Height          =   3000
         Left            =   15
         TabIndex        =   34
         Top             =   600
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   5292
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   16352576
         ForeColor       =   -2147483643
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
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   7
         BeginProperty Column00 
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
         BeginProperty Column01 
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
         BeginProperty Column02 
            DataField       =   "codcor"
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
            DataField       =   "quantidade"
            Caption         =   "Quant."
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
            DataField       =   "preco"
            Caption         =   "Preço"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "R$ ##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "total"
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
            MarqueeStyle    =   2
            BeginProperty Column00 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   4094,929
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   1409,953
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   1035,213
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
               ColumnWidth     =   705,26
            EndProperty
            BeginProperty Column04 
               ColumnAllowSizing=   0   'False
               ColumnWidth     =   780,095
            EndProperty
            BeginProperty Column05 
               ColumnAllowSizing=   0   'False
            EndProperty
            BeginProperty Column06 
               ColumnAllowSizing=   0   'False
               Locked          =   -1  'True
            EndProperty
         EndProperty
      End
      Begin MSAdodcLib.Adodc datPrimaryRs 
         Height          =   330
         Left            =   1965
         Top             =   1920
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
         RecordSource    =   "select * from dadosmoviestoque where codigo=null"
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
      Begin MSAdodcLib.Adodc data2 
         Height          =   450
         Left            =   1965
         Top             =   1920
         Visible         =   0   'False
         Width           =   2130
         _ExtentX        =   3757
         _ExtentY        =   794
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
         RecordSource    =   "select * from TipoMovEstoque"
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
         Height          =   450
         Left            =   1965
         Top             =   1920
         Visible         =   0   'False
         Width           =   2130
         _ExtentX        =   3757
         _ExtentY        =   794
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
      Begin MSAdodcLib.Adodc GRADEPRODUTOS 
         Height          =   450
         Left            =   1965
         Top             =   1920
         Visible         =   0   'False
         Width           =   2130
         _ExtentX        =   3757
         _ExtentY        =   794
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
         RecordSource    =   "select * from ITENSGRADEPRODUTO where codigo=null"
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
      Begin MSAdodcLib.Adodc PRODUTOS 
         Height          =   450
         Left            =   1965
         Top             =   1920
         Visible         =   0   'False
         Width           =   2130
         _ExtentX        =   3757
         _ExtentY        =   794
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
         RecordSource    =   "select * from CADPRODUTO where codigo=null"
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
      Begin MSComDlg.CommonDialog imprime 
         Left            =   1965
         Top             =   1920
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSAdodcLib.Adodc adoTabPreco 
         Height          =   330
         Left            =   1935
         Top             =   1095
         Visible         =   0   'False
         Width           =   2130
         _ExtentX        =   3757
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
         RecordSource    =   "select * from ITENSTABELAPRECO WHERE CODIGO=NULL"
         Caption         =   "Carro"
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
      Begin VB.Label Label4 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "OBS"
         Height          =   330
         Left            =   105
         TabIndex        =   46
         Top             =   3645
         Width           =   570
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "PRODUTO(S) DA MOVIMENTAÇÃO"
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
         Left            =   15
         TabIndex        =   42
         Top             =   270
         Width           =   11655
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   15
         TabIndex        =   41
         Top             =   3615
         Width           =   11655
      End
   End
   Begin MSMask.MaskEdBox totalmov 
      Height          =   300
      Left            =   5400
      TabIndex        =   1
      Top             =   2670
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
      _ExtentY        =   529
      _Version        =   393216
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
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   330
      Left            =   8280
      Top             =   3720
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
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDECEE&
      BorderStyle     =   0  'None
      Height          =   1095
      Left            =   15
      TabIndex        =   23
      Top             =   5370
      Width           =   11805
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C8E4EA&
         Caption         =   "Movimentação de Estoque - F9"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   460
         Left            =   10140
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   525
         Width           =   1320
      End
      Begin VB.CommandButton Command5 
         BackColor       =   &H00C8E4EA&
         Caption         =   "Posição de Estoque - F10"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   460
         Left            =   8700
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   525
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Novo - F2"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   315
         Picture         =   "MovProdEst.frx":4B07
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   270
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   1395
         Picture         =   "MovProdEst.frx":56C6
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   270
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   2490
         Picture         =   "MovProdEst.frx":613A
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   270
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   4680
         Picture         =   "MovProdEst.frx":6DB0
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   270
         Width           =   1095
      End
      Begin VB.CommandButton Command7 
         BackColor       =   &H00D8D8D8&
         Caption         =   "&Re-Imprimir Comprovante"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   5820
         Picture         =   "MovProdEst.frx":79B2
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   270
         Width           =   1920
      End
      Begin VB.CommandButton cmdConsulta 
         Caption         =   "&Consultar"
         Height          =   765
         Left            =   3585
         Picture         =   "MovProdEst.frx":A044
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   270
         Width           =   1095
      End
      Begin VB.Label Label7 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   900
         Left            =   60
         TabIndex        =   32
         Top             =   210
         Width           =   11655
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   810
         Left            =   7860
         Picture         =   "MovProdEst.frx":AB5E
         Top             =   270
         Width           =   3765
      End
   End
   Begin MSAdodcLib.Adodc AdoFiliais 
      Height          =   330
      Left            =   2865
      Top             =   3915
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
      RecordSource    =   "select * from Filial"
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
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      Caption         =   "TOTAL"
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
      Left            =   4305
      TabIndex        =   0
      Top             =   2670
      Visible         =   0   'False
      Width           =   1125
   End
End
Attribute VB_Name = "MovProdEst"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nCodigoMovEstoque As Double
Public faznoInicio As Integer
Public TABELAATIVA As String
 
Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
       cmdAdd_Click
ElseIf KeyCode = vbKeyF3 Then
       cmdUpdate_Click
ElseIf KeyCode = vbKeyF4 Then
        cmdDelete_Click
ElseIf KeyCode = vbKeyF5 Then
       Command5_Click
ElseIf KeyCode = vbKeyF6 Then
       Command2_Click
ElseIf KeyCode = vbKeyF7 Then
        Command4_Click
ElseIf KeyCode = vbKeyF7 Then
       Command3_Click
ElseIf KeyCode = vbKeyEscape Then
       cmdClose_Click
End If
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
       cmdAdd_Click
ElseIf KeyCode = vbKeyF3 Then
       cmdUpdate_Click
ElseIf KeyCode = vbKeyF4 Then
        cmdDelete_Click
ElseIf KeyCode = vbKeyF5 Then
       Command5_Click
ElseIf KeyCode = vbKeyF6 Then
       Command2_Click
ElseIf KeyCode = vbKeyF7 Then
        Command4_Click
ElseIf KeyCode = vbKeyF7 Then
       Command3_Click
ElseIf KeyCode = vbKeyEscape Then
       cmdClose_Click
End If
End Sub

 

Private Sub cmdConsulta_Click()
On Error GoTo Erro

faznoInicio = 1
datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
datPrimaryRs.Refresh
data1.RecordSource = "select * from itensmovestoque where codigo=null"
data1.Refresh
ConsultaMovEst.Show 1

If Len(Trim(ret)) > 0 Then
   datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=" & Val(ret)
   datPrimaryRs.Refresh
   With datPrimaryRs.Recordset
        If !tipomov = "E" Then
            lbTipo.Caption = "Entrada"
        ElseIf !tipomov = "S" Then
            lbTipo.Caption = "Saída"
        End If
        If !Feito = "S" Then
            lbFeito.Caption = "Sim"
        Else
            lbFeito.Caption = "Não"
        End If
        If Not IsNull(!CodigoFilial) Then
           dcFilial.BoundText = !CodigoFilial
        Else
           dcFilial = ""
        End If
        
        If Not IsNull(!obs) Then
           txtObs = .Fields("obs").Value
        Else
           txtObs = ""
        End If
           
   End With
   data1.RecordSource = "select * from ItensMovEstoque where codigo=" & Val(ret)
   data1.Refresh
   If datPrimaryRs.Recordset("feito").Value = "S" Then
        BloqueiaCampos (False)
        dbgrid1.Enabled = True
        cmdClose.Enabled = True
        Command7.Enabled = True
        cmdConsulta.Enabled = True
        cmdAdd.Enabled = True
   Else
        BloqueiaCampos (True)
        
   End If
End If

Exit Sub
Erro:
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
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

 

Private Sub Command1_Click()
        TipoMovEstoque.Show 1
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command2_Click()
    RelPosEst.tipo = "MOVIESTOQUE"
    RelPosEst.Show 1
End Sub

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command3_Click()
On Error GoTo Erro
With data1.Recordset
    If .RecordCount > 0 And datPrimaryRs.Recordset!Feito = "N" Then
        If .AbsolutePosition + 1 > 0 Then
              .Delete
              .MoveNext
        End If
    End If
End With
Exit Sub
Erro:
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
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command4_Click()
On Error GoTo Erro

With data1.Recordset
    If .RecordCount > 0 And datPrimaryRs.Recordset!Feito = "N" Then
        .MoveFirst
        While Not .EOF
              .Delete
              .MoveNext
        Wend
    End If
End With

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

End Sub

Private Sub Command5_Click()
    RelPosEst.Show 1
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Data1_Reposition()
            data1.Caption = "Registro " & data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub datPrimaryRs_Reposition()
On Error GoTo Erro
            
datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
  
   With data1.Recordset
        If .AbsolutePosition + 1 > 0 Then
           .MoveFirst
           totalmov = 0
           While Not .EOF
                 totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                 .MoveNext
           Wend
       Else
            totalmov = 0
       End If
   End With
   
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command6_Click()
faznoInicio = 1
ConsultaMovEst.Show 1
End Sub

Private Sub Command7_Click()
On Error GoTo Erro
If datPrimaryRs.Recordset.RecordCount = 1 Then
    If datPrimaryRs.Recordset!Feito = "S" Then
        ret = datPrimaryRs.Recordset!codigo
    Else
        faznoInicio = 1
        ConsultaMovEst.Show 1
    End If
Else
    MsgBox "Selecione antes uma movimentação.", vbInformation, "DinnamuS"
    Exit Sub
End If
If Trim(ret) > 0 Then
   datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=" & Val(ret)
   datPrimaryRs.Refresh
   With datPrimaryRs.Recordset
        If !tipomov = "E" Then
            lbTipo.Caption = "Entrada"
        ElseIf !tipomov = "S" Then
            lbTipo.Caption = "Saída"
        End If
        If !Feito = "S" Then
            lbFeito.Caption = "Sim"
        ElseIf !tipomov = "N" Then
            lbFeito.Caption = "Não"
        End If
   End With
   data1.RecordSource = "select * from ItensMovEstoque where codigo=" & Val(ret)
   data1.Refresh
   
   If datPrimaryRs.Recordset.RecordCount > 0 Then
     If MsgBox("Confirma a impressão do Comprovante de Movimentação ?", vbYesNo + vbInformation, "Impressão do Comprovante") = vbYes Then
        nCodigoMovEstoque = datPrimaryRs.Recordset!codigo
        ImprimeComprovanteMovimentacao (1)
     End If
   End If
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command9_Click()
On Error GoTo Erro

BloqueiaCampos (True)
LimpaTransferencia
Bloquea_Desbloquea_Frames True
cmdUpdate.Enabled = True
famImpressao.Visible = False
cmdAdd.SetFocus
    
        
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo1_GotFocus()
On Error GoTo Erro

    If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
        If datPrimaryRs.Recordset!Feito = "S" Then
            MsgBox "Movimentação feita não pode ser modificada"
            cmdUpdate.SetFocus
        End If
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
            If KeyAscii >= 32 Or KeyAscii = vbKeyDelete Then
                MsgBox "Este campo possui opções pre-definidas. Utilize a seta para ver a opções cadastradas !!!", vbExclamation
                KeyAscii = 0
            End If
            If KeyAscii = 13 Then
               dbgrid1.SetFocus
            End If
            
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo skdsj
            If Len(Trim(dbcombo1)) = 0 Then
               MsgBox "O campo não pode ser vazio!!!!", vbExclamation
               txtFields(2) = ""
               Exit Sub
            End If
            If Len(dbcombo1) > 0 Then
               With data2.Recordset
                     .MoveFirst
                     .Find ("Descricao='" & dbcombo1 & "'")
                     If .EOF Then
                        MsgBox "Movimentação não encontrada", vbCritical, "Estoque"
                        dbcombo1 = ""
                        dbcombo1.SetFocus
                     Else
                        If !tipo = "E" Then
                           lbTipo.Caption = "Entrada"
                        ElseIf !tipo = "S" Then
                           lbTipo.Caption = "Saída"
                        End If
                        txtFields(2) = !codigo
                        tipome = !tipo
                     End If
               End With
            End If
            With datPrimaryRs.Recordset
                   nTotal = .RecordCount
                   nRegistroatual = .AbsolutePosition
                  .Update
            End With
Exit Sub
skdsj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjsdsj
        If Len(Trim(tabelaPrecoAtiva.Text)) <= 0 Then
            MsgBox "É necessário escolher uma tabela de preço.", vbExclamation, "DinnamuS - Movimentação"
            tabelaPrecoAtiva.SetFocus
        End If
        If Len(Trim(dbcombo1)) <= 0 Or Len(Trim(txtFields(2).Text)) <= 0 Then
           MsgBox "Você não especificou uma movimentação. Selecione uma das opções disponiveis", vbExclamation
           txtFields(2).SetFocus
        End If
        If Not IsNumeric(dcFilial.BoundText) Then
           MsgBox "Selecione um local de estoque", vbExclamation
           dcFilial.SetFocus
           Exit Sub
        End If
        If datPrimaryRs.Recordset!Feito = "S" Then
            dbgrid1.AllowAddNew = False
            dbgrid1.AllowUpdate = False
            dbgrid1.AllowDelete = False
        Else
            dbgrid1.AllowAddNew = True
            dbgrid1.AllowUpdate = True
            dbgrid1.AllowDelete = True
        End If
        If data1.Recordset.RecordCount = 0 Then
            data1.RecordSource = "select * from itensmovestoque where codigo = " & datPrimaryRs.Recordset!codigo
            data1.Refresh
            data1.Recordset.AddNew
            data1.Recordset!CHAVEUNICA = GerarNovoCodigoTabela(data1.ConnectionString, "itensmovestoque")
            data1.Recordset!codigo = datPrimaryRs.Recordset!codigo
            data1.Recordset.Update
            data1.Refresh
        End If
Exit Sub
kjsdsj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo eorori

                If KeyAscii = vbKeyEscape Then
                   KeyAscii = 0
                   cmdClose_Click
                End If
                If KeyAscii = 13 Then
                  If datPrimaryRs.Recordset!Feito = "S" Then
                      cmdUpdate.SetFocus
                      Exit Sub
                  End If
                   If (dbgrid1.Col >= 3) Then
                      With data1.Recordset
                           
                           If .AbsolutePosition > 0 Then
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
                              !Total = !Quantidade * !preco
                           End If
                            
                           SendKeys "{home}" + "{down}"
                           Exit Sub
                      End With
                   ElseIf dbgrid1.Col = 0 Then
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
                              Exit Sub
                           End If
                          If Len(Trim(data1.Recordset!descricao)) = 0 Then
                              Exit Sub
                           End If
                          If data1.Recordset.AbsolutePosition = -1 Then
                             data1.Recordset.MoveLast
                          End If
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
                           
                          cTexto = data1.Recordset!descricao
                          Dim pProduto As New Produto
                          Dim nQt As Currency
                          Dim clListaProduto As New Collection
                          Set clListaProduto = FuncoesExtras_LocalizarListaProduto(RetornaCodigoLojaMatriz, tabeladepreco.Recordset!CHAVEUNICA, CStr(cTexto), dcFilial.BoundText)
                                  
                          If clListaProduto.Count > 0 Then
                             If Not IncluirItemNoGrid(clListaProduto) Then
                                MsgBox "Não foi possível incluir o produto no grid", vbExclamation
                                Exit Sub
                             Else
                               Set clListaProduto = New Collection
                               SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                             End If
                          End If
                          'GRADEPRODUTOS.RecordSource = "SELECT itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo=" & PRODUTOS.Recordset!CHAVEUNICA & " AND itensgradeproduto.loja=" & Form1.lojaAtual.Recordset!codigo
                          'GRADEPRODUTOS.Refresh
                          
                          
                          
                          
                          'If GRADEPRODUTOS.Recordset.RecordCount > 0 Then
                          '      With GRADEPRODUTOS.Recordset
                          '            data1.Recordset!codprod = !CHAVEUNICA
                          '            data1.Recordset!Codigopai = PRODUTOS.Recordset!codigo
                          '            data1.Recordset!descricao = PRODUTOS.Recordset!Nome
                          '            data1.Recordset!idLote = cIdLote
                          '            data1.Recordset!preco = !venda
                          '            data1.Recordset!codtam = IIf(IsNull(!Tamanho) = True, "", !Tamanho)
                          '            data1.Recordset!codcor = IIf(IsNull(!COR) = True, "", !COR)
                          '            data1.Recordset!quantidade = 1
                          '            data1.Recordset!nomemov = dbcombo1
                          '            data1.Recordset!tipomov = tipome
                          '            data1.Recordset!codmov = txtFields(2)
                          '            data1.Recordset!Data = Date
                          '            data1.Recordset!loja = Form1.lojaAtual.Recordset!codigo
                          '            data1.Recordset!Total = !venda
                          '            data1.Recordset.Update
                          
                          '      End With
                          'End If
                     End If
               End If
Exit Sub
eorori:
MsgBox Err.Description
Resume Next
End Sub

Function IncluirItemNoGrid(clpProduto As Collection) As Boolean
On Error GoTo dkfjdkjfk
Dim pProduto As New Produto

For i = 1 To clpProduto.Count
    With data1.Recordset
         If i <> 1 Then
           .AddNew
         End If
         Set pProduto = clpProduto(i)
         !CHAVEUNICA = GerarNovoCodigoTabela(data1.ConnectionString, "itensmovestoque")
         !codigo = Val(txtFields(0))
         !codprod = pProduto.IG_ChaveUnica
         !codigopai = pProduto.CP_Codigo
         !codCor = pProduto.IG_NomeCor
         !codtam = pProduto.IG_CodTam
         !descricao = pProduto.CP_Nome
         !nomemov = dbcombo1
         !tipomov = tipome
         !codmov = txtFields(2)
         !Data = MaskEdBox1
         !loja = Form1.lojaAtual.Recordset!codigo
         !Quantidade = pProduto.IG_QuantidadeInformada
         If Len(Trim(pProduto.IGL_idLote)) > 0 Then
              !idLote = pProduto.IGL_idLote
         End If
         !preco = pProduto.ITP_PrecoVenda
         !Total = !preco * !Quantidade
         !ref = pProduto.IG_Referencia
         data1.Recordset.Update
    End With
Next
Set clpProduto = New Collection

IncluirItemNoGrid = True

Exit Function
dkfjdkjfk:
MsgBox Err.Description

End Function
Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command3_Click
            End If
End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo saaskjd
        data1.Recordset!codigo = Val(txtFields(0))
        data1.Recordset!CHAVEUNICA = GerarNovoCodigoTabela(data1.ConnectionString, "itensmovestoque")
        Exit Sub
saaskjd:
        MsgBox Err.Description
        
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

 


Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    tabelaPrecoAtiva.SetFocus
End If
End Sub

Private Sub dcFilial_LostFocus()

If Not IsNumeric(dcFilial.BoundText) Then
   dcFilial = "<< Local Padrão >>"
End If
 
End Sub

Private Sub Form_Activate()
On Error GoTo eorork

nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

If faznoInicio = 0 Then
    data1.RecordSource = "select * from ItensMovEstoque where chaveunica IS NULL"
    data1.Refresh
    tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE LOJA=" & RetornaCodigoLojaMatriz
    tabeladepreco.Refresh
    If tabeladepreco.Recordset.RecordCount = 0 Then
       MsgBox "Não existe tabela de Preço.", vbCritical
       Unload Me
       Exit Sub
    Else
       tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
       TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
    End If
    AdoFiliais.RecordSource = "select * from filial where codigoloja=" & Form1.lojaAtual.Recordset!codigo
    AdoFiliais.Refresh
    cmdAdd.SetFocus
End If
    
Exit Sub
eorork:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub


Private Sub cmdAdd_Click()
On Error GoTo AddErr
    
    BloqueiaCampos (True)
   
    With datPrimaryRs.Recordset
        .AddNew
        !codigo = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "dadosmoviestoque")
        !loja = Form1.lojaAtual.Recordset!codigo
        !Feito = "N"
        !Data = Date
        .Update
        lbFeito.Caption = "Não"
        datPrimaryRs.RecordSource = "SELECT * FROM DADOSMOVIESTOQUE WHERE CODIGO=" & datPrimaryRs.Recordset!codigo
        datPrimaryRs.Refresh
        datPrimaryRs.Recordset.MoveLast
        data1.RecordSource = "select * from ItensMovEstoque where chaveunica IS NULL"
        data1.Refresh
        With data1.Recordset
            If .RecordCount > 0 And datPrimaryRs.Recordset!Feito = "N" Then
                .MoveFirst
                While Not .EOF
                      .Delete
                      .MoveNext
                Wend
            End If
        End With
        MaskEdBox1.SetFocus
        txtFields(0).Text = CStr(datPrimaryRs.Recordset!codigo)
    End With
Exit Sub
AddErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo DeleteErr
datPrimaryRs.Refresh

With datPrimaryRs.Recordset
    If .AbsolutePosition <= 0 Then
        Exit Sub
    End If
    If !Feito = "N" Then
        If .RecordCount > 0 And .AbsolutePosition > 0 Then
           nRet = MsgBox("Confirma exclusão da movimentação ?", vbYesNo, "Cadastro de Grades")
          If nRet = 6 Then
             .Delete
          End If
        End If
        datPrimaryRs.Refresh
        data1.Refresh
    Else
        MsgBox "Movimentação de estoque gravada não pode ser apagada", vbCritical, "Estoque"
    End If
End With
Exit Sub
DeleteErr:
MsgBox Err.Description
End Sub
Sub LimpaTransferencia()
On Error GoTo ksdjaskjd
    datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo is null"
    datPrimaryRs.Refresh
    
    data1.RecordSource = "select * from ItensMovEstoque where chaveunica IS NULL"
    data1.Refresh
    lbFeito = ""
    lbTipo = ""
    dcFilial = ""
    txtObs = ""
     
Exit Sub
ksdjaskjd:
MsgBox Err.Description
Resume Next
End Sub
Function ValidaDadosMovimentacao() As Boolean
On Error GoTo dkjskdsjk

If Not IsNumeric(dcFilial.BoundText) Then
   If VerificarExistenciaFilial(Form1.lojaAtual.Recordset!codigo) Then
      MsgBox "Informe a LOCALIZAÇÃO DO ESTOQUE para efetivar esta Operação", vbInformation, "Parâmetros inválidos"
      Exit Function
   End If
End If


If Not IsDate(MaskEdBox1) Then
   MsgBox "Informe uma data válida !!!", vbInformation, "Parâmetros inválidos"
   Exit Function
End If
   
If Not IsNumeric(txtFields(2)) Then
   MsgBox "Informe uma movimentação válida !!!", vbInformation, "Parâmetros inválidos"
   Exit Function
End If

If Left(UCase(Trim(lbTipo)), 1) <> "S" And Left(UCase(Trim(lbTipo)), 1) <> "E" Then
   MsgBox "A movimentação informada não possui tipo definido(Entrada/Saída)", vbInformation, "Parâmetros inválidos"
   Exit Function
End If

If data1.Recordset.RecordCount = 0 Then
   MsgBox "Não foi(ram) informado(s) nenhum item(s)", vbInformation, "Parâmetros inválidos"
   Exit Function
End If

AbrirConexaoUniversal

FechaConexaoUniversal Movimenta_Estoque_ExcluirItensEmBranco(txtFields(0))

ValidaDadosMovimentacao = True

Exit Function
dkjskdsjk:
MsgBox Err.Description

End Function
Function VerificarExistenciaFilial(nCodigoLoja As Integer) As Boolean
On Error GoTo skdjsk

AbrirConexaoUniversal True

If cnConexaoUniversal.Execute("select 1 from filial where codigoloja=" & nCodigoLoja).RecordCount > 0 Then
    VerificarExistenciaFilial = True
End If

FechaConexaoUniversal , True

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Function Bloquea_Desbloquea_Frames(bSituacao As Boolean)
On Error Resume Next
Frame1.Enabled = bSituacao
Frame3.Enabled = bSituacao
Frame4.Enabled = bSituacao

End Function
Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr

  If Not cmdUpdate.Enabled Then Exit Sub
  
  
  
  If Not ValidaDadosMovimentacao Then Exit Sub
  
  data1.Refresh
  
  
  
  If MsgBox(UCase("Confirma a <<" & dbcombo1 & ">> dos produtos abaixo ?"), vbYesNo + vbInformation, "Movimentação de Estoque") = vbYes Then
    cmdUpdate.Enabled = False
    Bloquea_Desbloquea_Frames False
    Dim meMovEstoque As New MovimentacaoEstoque
    meMovEstoque.codigo = txtFields(0)
    meMovEstoque.Data = MaskEdBox1
    meMovEstoque.CodigoTipoMovimentacao = txtFields(2)
    meMovEstoque.NomeMovimentacao = dbcombo1
    meMovEstoque.TipoMovimentacao = Left(Trim(lbTipo), 1)
    meMovEstoque.loja = Form1.lojaAtual.Recordset!codigo
    meMovEstoque.obs = txtObs
    
    meMovEstoque.Filial = IIf(Not IsNumeric(dcFilial.BoundText), 0, dcFilial.BoundText)
    
    If Grava_Movimentacao(meMovEstoque, data1.Recordset) Then
       
       nRet = Auditar("ESTOQUE", dbcombo1 & " Nº " & txtFields(0) & "-DATA " & MaskEdBox1)
       If MsgBox("Confirma a impressão do Comprovante de Movimentação ?", vbYesNo + vbInformation, "Impressão do Comprovante") = vbYes Then
           nCodigoMovEstoque = datPrimaryRs.Recordset!codigo
          ImprimeComprovanteMovimentacao (1)
       End If
    Else
       MsgBox "Movimentação de Estoque não foi confirmada." & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "Procedimento não Realizado"
       Bloquea_Desbloquea_Frames True
       cmdUpdate.Enabled = True
       Exit Sub
    End If
    LimpaTransferencia
    Bloquea_Desbloquea_Frames True
    cmdUpdate.Enabled = True
  End If
Exit Sub
UpdateErr:
MsgBox Err.Description

End Sub
Function LimparCampos()
On Error GoTo dkjsdkk

datPrimaryRs.RecordSource = "select * from dadosped where 1>2"
datPrimaryRs.Refresh


Exit Function
dkjsdkk:
MsgBox Err.Description
End Function

Private Sub cmdClose_Click()
If MsgBox("Confirma o fechamento do modulo de MOVIMENTAÇÃO DE ESTOQUE ?", vbInformation + vbYesNo, "Movimentação de Estoque") = vbYes Then
  Unload Me
End If

End Sub

Private Sub MaskEdBox1_GotFocus()
On Error GoTo KFJKDJK
If datPrimaryRs.Recordset!Feito = "N" Then
   MaskEdBox1.Mask = "99/99/99"
   MaskEdBox1.SelStart = 0
   MaskEdBox1.SelLength = Len(MaskEdBox1)
Else
   MsgBox "Movimentação confirmada não pode ser modificada"
   cmdUpdate.SetFocus
End If
Exit Sub
KFJKDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               dcFilial.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub MaskEdBox1_LostFocus()
MaskEdBox1.Mask = ""
End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)
On Error GoTo skjsdjksd
     If KeyAscii = 13 Then
        If Len(Trim(tabelaPrecoAtiva.Text)) >= 0 Then
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & RetornaCodigoLojaMatriz
            tabeladepreco.Refresh
            If tabeladepreco.Recordset.RecordCount = 0 Then
                MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
                tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & RetornaCodigoLojaMatriz
                tabeladepreco.Refresh
                tabeladepreco.Recordset.MoveFirst
                TABELAATIVA = ""
                TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
                tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
            Else
                TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
                tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & RetornaCodigoLojaMatriz
                tabeladepreco.Refresh
            End If
            txtFields(2).SetFocus
        Else
            MsgBox "É necessário escolher uma tabela de preço.", vbExclamation, "DinnamuS - Movimentação"
            tabelaPrecoAtiva.SetFocus
        End If
     End If
        
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
On Error GoTo Erro
            
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If datPrimaryRs.Recordset!Feito = "S" Then
                MsgBox "Movimentação feita não pode ser modificada"
                cmdUpdate.SetFocus
            End If
            End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Index = 0 Then
                  MaskEdBox1.SetFocus
               ElseIf Index = 2 Then
                      dbcombo1.SetFocus
               End If
            End If
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   Command5_Click
            ElseIf KeyCode = vbKeyF6 Then
                   Command2_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

 

Private Sub txtFields_LostFocus(Index As Integer)
On Error GoTo eoror
            If Index = 2 Then
            If Len(txtFields(2)) > 0 Then
               With data2.Recordset
                    .MoveFirst
                    .Find ("codigo='" & txtFields(2) & "'")
                    If .EOF Then
                       MsgBox "Movimentação não encontrada", vbCritical, "Estoque"
                       txtFields(2) = ""
                       txtFields(2).SetFocus
                       Exit Sub
                    Else
                        
                       dbcombo1 = !descricao
                       tipome = !tipo
                       
                    End If
               End With
            Else
               'MsgBox "Preenchimento obrigátorio", vbCritical, "Estoque"
               'TXTFIELDS(2).SetFocus
               dbcombo1.SetFocus
            End If
          End If
Exit Sub
eoror:
MsgBox Err.Description
            
End Sub

Public Sub BloqueiaCampos(vParametro As Boolean)
On Error GoTo eorjkrj
         
    Frame1.Enabled = vParametro
    dbgrid1.Enabled = vParametro
    cmdAdd.Enabled = vParametro
    cmdUpdate.Enabled = vParametro
    cmdDelete.Enabled = vParametro
    cmdConsulta.Enabled = vParametro
    cmdClose.Enabled = vParametro
    Command7.Enabled = vParametro
    Command5.Enabled = vParametro
    Command2.Enabled = vParametro
    Command4.Enabled = vParametro
    Command3.Enabled = vParametro

Exit Sub
eorjkrj:
MsgBox Err.Description
Resume Next
End Sub

Function ImprimeComprovanteMovimentacao(nCopias As Variant) As Integer
On Error GoTo eorjkrj
         
        famImpressao.Visible = True
        If IsNull(Form1.lojaAtual.Recordset!PadraoImpressao) = False Then
            If Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Bobina (Mini-Impressora)" Then
                optImpressora(0).Value = True
                optImpressora(1).Value = False
            ElseIf Trim(Form1.lojaAtual.Recordset!PadraoImpressao) = "Papel A4" Then
                optImpressora(0).Value = False
                optImpressora(1).Value = True
            Else
                optImpressora(0).Value = True
                optImpressora(1).Value = False
            End If
        End If
        btImprimir.SetFocus
        
        BloqueiaCampos (False)
         
Exit Function
eorjkrj:
MsgBox Err.Description
Resume Next
End Function

Private Sub btImprimir_Click()
On Error GoTo Erro
        
        Dim vTotalLinhas As Integer
        If optImpressora(0).Value = True Then
            Dim vPortaImpressora As String
            vPortaImpressora = GetImpressoraComprovante()
            cNomeArquivoTMP = ""
                        
            
           If Len(Trim(vPortaImpressora)) > 0 And (Left(Trim(vPortaImpressora), 3) = "LPT") Then
               Open Trim(vPortaImpressora) For Output As #1
           Else
               Open "DinMOVEST.DIN" For Output As #1
               ArvImpresso1 = CurDir & "\" & "DinMOVEST.DIN"
               cNomeArquivoTMP = "DinMOVEST.DIN"
           End If
           datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=" & nCodigoMovEstoque
           datPrimaryRs.Refresh
            
            cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!Nome
            cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
            cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
            cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
            cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
             
            Print #1, cNomeEmpresaAtiva
            
            Print #1, cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
            Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
            Print #1, "------------------------------------------------"
            Print #1, "Codigo Nº " & txtFields(0) & "    " & MaskEdBox1
            Print #1, "Movimentação  " & Trim(txtFields(2)) & " - " & dbcombo1
            Print #1, "------------------------------------------------"
            Print #1, "Referenca            Qt.     Preco         Total"
            Print #1, "------------------------------------------------"
            
            nTotalItens = 0
            data1.RecordSource = "select * from itensmovestoque where codigo=" & nCodigoMovEstoque
            data1.Refresh
            data1.Recordset.MoveFirst
            While Not data1.Recordset.EOF
                  
                   cDescricaoItem = data1.Recordset!descricao
                   Print #1, Left(cDescricaoItem, 40) & "  " & IIf(IsNull(data1.Recordset!codCor), " ", data1.Recordset!codCor) & "  " & IIf(IsNull(data1.Recordset!codtam), " ", data1.Recordset!codtam)
                   
                   strImpresso = ""
                   strDetalhes = Padr(IIf(IsNull(data1.Recordset!codigopai), " ", data1.Recordset!codigopai), 14, " ")
                   strQtd = Padr(IIf(IsNull(data1.Recordset!Quantidade), " ", data1.Recordset!Quantidade), 3, " ")
                   nTotalItens = nTotalItens + data1.Recordset!Quantidade
                   strValor = Padl(IIf(IsNull(data1.Recordset!preco), 0, Format(data1.Recordset!preco, "###,##0.00")), 0)
                   strValorTotal = Padl(IIf(IsNull(data1.Recordset!Total), 0, Format(data1.Recordset!Total, "###,##0.00")), 0)
                   strImpresso = strDetalhes & Space(25 - (Len(strDetalhes) + Len(strQtd)))
                   strImpresso = strImpresso & strQtd
                   strImpresso = strImpresso & Space(34 - (Len(strImpresso) + Len(strValor)))
                   strImpresso = strImpresso & strValor
                   strImpresso = strImpresso & Space(48 - (Len(strImpresso) + Len(strValorTotal)))
                   strImpresso = strImpresso & strValorTotal
                   Print #1, strImpresso
                   data1.Recordset.MoveNext
            Wend
            Print #1, "----------------------------------------------"
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, "    --------------------------------------    "
            Print #1, "                 Responsável                  "
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, "OBSERVAÇÕES:"
            Print #1, ""
            Print #1, "----------------------------------------------"
            Print #1, "----------------------------------------------"
            Print #1, "----------------------------------------------"
            Print #1, "----------------------------------------------"
            Print #1, "----------------------------------------------"
            Print #1, "----------------------------------------------"
            Print #1, "----------------------------------------------"
            Print #1, "----------------------------------------------"
            Print #1, ""
            Print #1, "                     Automação DinnamuS 1.0"
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Print #1, ""
            Close #1
            data1.RecordSource = "select * from itensmovestoque where codigo=null"
            data1.Refresh
  
            datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
            datPrimaryRs.Refresh
               
           If Len(cNomeArquivoTMP) > 0 Then
                 Open ArvImpresso1 For Input As #1
                      ArvImpresso2 = Input(LOF(1), #1)
                 Close
                 impressora.ShowPrinter
                 Printer.Print " "
                 Printer.Print " "
                 Printer.Print ArvImpresso2
                 Printer.EndDoc
           End If
           
        ElseIf optImpressora(1).Value = True Then
               GuiaDeMovimantacao.ReportFileName = "GuiaDeMovimantacao.rpt"
               LogarRelatorio GuiaDeMovimantacao
               GuiaDeMovimantacao.SelectionFormula = "{DadosMoviEstoque.codigo}=" & nCodigoMovEstoque
               'GuiaDeMovimantacao.RetrieveDataFiles
               GuiaDeMovimantacao.Action = 1
        End If
        famImpressao.Visible = False
        BloqueiaCampos (True)
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        data1.RecordSource = "select * from itensmovestoque where codigo=null"
        data1.Refresh

    LimpaTransferencia
    Bloquea_Desbloquea_Frames True
    cmdUpdate.Enabled = True
    
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Sub lixo()

                          If Trim(data1.Recordset!descricao) Like "*#*" And InStr(1, data1.Recordset!descricao, " ") = 0 Then
                                gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                gradeprodutos.Refresh
                                If gradeprodutos.Recordset.RecordCount = 0 Then
                                    gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & Val(data1.Recordset!descricao) & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                    gradeprodutos.Refresh
                                    If gradeprodutos.Recordset.RecordCount = 0 Then
                                       gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & Val(data1.Recordset!descricao) & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                       gradeprodutos.Refresh
                                        If gradeprodutos.Recordset.RecordCount = 0 Then
                                            If Len(Trim(data1.Recordset!descricao)) < 10 Then
                                                produtos.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " and codigo=" & Val(data1.Recordset!descricao)
                                                produtos.Refresh
                                                If produtos.Recordset.RecordCount = 0 Then
                                                      MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                      Exit Sub
                                                End If
                                                If produtos.Recordset!bloqueado = True Then
                                                      MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                                      Exit Sub
                                                End If
                                                gradeprodutos.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE itensgradeproduto.codigo ='" & produtos.Recordset!CHAVEUNICA & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
'                                                gradeprodutos.RecordSource = "select * from itensgradeproduto where codigo=" & produtos.Recordset!CHAVEUNICA
                                                gradeprodutos.Refresh
                                                If IIf(IsNull(produtos.Recordset!lote), False, produtos.Recordset!lote) Then
                                                Dim cIdLote As String
                                                Dim tmpDadosLote As New ADODB.Recordset
                                                
                                                Set tmpDadosLote = SeleMovEst.ConsultaLotesProduto(gradeprodutos.Recordset!CHAVEUNICA)
                                                With tmpDadosLote
                                                     If .RecordCount > 0 Then
                                                        If .RecordCount > 1 Then
                                                           MsgBox "O Produto selecionado possuir mais que um lote disponível.  " & vbCrLf & vbCrLf & "É necessário selecionar explicitamente o Lote", vbInformation, "Lote"
                                                           Exit Sub
                                                        Else
                                                           cIdLote = tmpDadosLote!idLote
                                                        End If
                                                     End If
                                                End With
                                                End If
                                                
                                            Else
                                                MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                                Exit Sub
                                            End If
                                        End If
                                    End If
                                End If
                                If gradeprodutos.Recordset.RecordCount > 0 Then
                                    
                                    produtos.RecordSource = "select * from CadProduto where chaveunica=" & gradeprodutos.Recordset!codigo & " and loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
                                    produtos.Refresh
                                    If gradeprodutos.Recordset.RecordCount > 1 Then
                                        faznoInicio = 1
                                        SeleMovEst.FormConsulta = "MovEstoque"
                                        SeleMovEst.Show 1
                                        SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                                        Exit Sub
                                    End If
                                    If produtos.Recordset.RecordCount = 0 Then
                                        MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                        Exit Sub
                                    End If
                                    
                                End If
                          ElseIf Len(Trim(data1.Recordset!descricao)) > 10 Then
                             produtos.RecordSource = "select codigo,bloqueado,chaveunica,nome,loja,unidade from CadProduto where nome like '" & data1.Recordset!descricao & "' and loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
                             produtos.Refresh
                             If produtos.Recordset.RecordCount = 0 Then
                                faznoInicio = 1
                                SeleMovEst.FormConsulta = "MovEstoque"
                                SeleMovEst.Show 1
                                SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                                Exit Sub
                             End If
                          Else
                             faznoInicio = 1
                             SeleMovEst.FormConsulta = "MovEstoque"
                             SeleMovEst.Show 1
                             SendKeys "{right}" + "{right}" + "{right}" + "{right}"
                             Exit Sub
                          End If
End Sub

Private Sub txtOBS_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then cmdUpdate.SetFocus
   
End Sub
