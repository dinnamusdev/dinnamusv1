VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.11#0"; "FlatBtn6.ocx"
Begin VB.Form PedidoRegistrar 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8880
   ClientLeft      =   1800
   ClientTop       =   45
   ClientWidth     =   11850
   ClipControls    =   0   'False
   ControlBox      =   0   'False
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8880
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdRecComoPedido 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Gravar c/Pedido"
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
      Height          =   330
      Left            =   7875
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   130
      Top             =   8535
      Width           =   1410
   End
   Begin VB.CommandButton cmdNFE 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Integração NFE"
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
      Left            =   375
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   129
      Top             =   8535
      Width           =   1620
   End
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":0000
      Height          =   3285
      Left            =   240
      TabIndex        =   31
      Top             =   1485
      Visible         =   0   'False
      Width           =   7875
      _ExtentX        =   13891
      _ExtentY        =   5794
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
      HeadLines       =   1
      RowHeight       =   19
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
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "nome"
         Caption         =   "Fornecedores"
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
         DataField       =   "cpf"
         Caption         =   "CNPJ"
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
            ColumnWidth     =   4995,213
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2234,835
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdAddItenGenerico 
      BackColor       =   &H00E0E0E0&
      Caption         =   "+"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   5565
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   126
      Top             =   2085
      Width           =   270
   End
   Begin VB.CheckBox chkItemGenerico 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Itens Genéricos"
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
      Left            =   4125
      TabIndex        =   125
      Top             =   2100
      Width           =   1410
   End
   Begin MSDataGridLib.DataGrid dbgItemGenerico 
      Height          =   1905
      Left            =   240
      TabIndex        =   124
      Top             =   2445
      Visible         =   0   'False
      Width           =   11505
      _ExtentX        =   20294
      _ExtentY        =   3360
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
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
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "descricao"
         Caption         =   "Descricao"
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
         DataField       =   "quantidade"
         Caption         =   "Quantidade"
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
         DataField       =   "preco"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "##,##0.000 "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "descv"
         Caption         =   "Desc.$"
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
         DataField       =   "descp"
         Caption         =   "Desc.%"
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
      BeginProperty Column05 
         DataField       =   "total"
         Caption         =   "Total"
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
         MarqueeStyle    =   2
         BeginProperty Column00 
            ColumnWidth     =   4860,284
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column05 
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin VB.Frame FrameProdutos 
      BackColor       =   &H00808080&
      BorderStyle     =   0  'None
      DragMode        =   1  'Automatic
      Height          =   4155
      Left            =   225
      TabIndex        =   96
      Top             =   4350
      Visible         =   0   'False
      Width           =   11505
      Begin VB.TextBox Text1 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   6105
         TabIndex        =   99
         Top             =   75
         Visible         =   0   'False
         Width           =   5070
      End
      Begin MSDataGridLib.DataGrid gradedeprodutos 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":0014
         Height          =   1065
         Left            =   180
         TabIndex        =   97
         Top             =   2085
         Visible         =   0   'False
         Width           =   11010
         _ExtentX        =   19420
         _ExtentY        =   1879
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   8454143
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "cor"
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
            DataField       =   "tamanho"
            Caption         =   "Tamanho"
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
            DataField       =   "codbarraint"
            Caption         =   "Cod.Barra Int."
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
            DataField       =   "codbarraforn"
            Caption         =   "Cod.Barra Forn."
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
            DataField       =   "referencia"
            Caption         =   "Referência"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "#0.00  "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "PrecoTabelaCompra"
            Caption         =   "Preço/Venda"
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
            DataField       =   "estoqueinicial"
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
            MarqueeStyle    =   3
            BeginProperty Column00 
               ColumnWidth     =   929,764
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1769,953
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1830,047
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1665,071
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1319,811
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid DBGRID5 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":0031
         Height          =   1590
         Left            =   180
         TabIndex        =   98
         Top             =   510
         Visible         =   0   'False
         Width           =   11010
         _ExtentX        =   19420
         _ExtentY        =   2805
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   8454143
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
         ColumnCount     =   5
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
            DataField       =   "ultimopreco"
            Caption         =   "Preço/Custo"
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
            DataField       =   "Precodecompra"
            Caption         =   "Preço/Compra"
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
            DataField       =   "loja"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   675,213
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   5955,024
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   599,811
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgEstoqueFilial 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":0046
         Height          =   960
         Left            =   180
         TabIndex        =   104
         Top             =   3165
         Width           =   5580
         _ExtentX        =   9843
         _ExtentY        =   1693
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   8454143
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "NomeFilial"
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
         BeginProperty Column01 
            DataField       =   "Estoque"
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
            MarqueeStyle    =   3
            BeginProperty Column00 
               ColumnWidth     =   3420,284
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         BackColor       =   &H00D7EBF0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Localizar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   4590
         TabIndex        =   100
         Top             =   75
         Width           =   1515
      End
      Begin VB.Label Label19 
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Resultado da Pesquisa"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   180
         TabIndex        =   101
         Top             =   75
         Width           =   4410
      End
   End
   Begin VB.CommandButton Command8 
      Caption         =   "| F7 | Listar Formas .Pagto"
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
      Left            =   240
      TabIndex        =   105
      Top             =   7800
      Width           =   3120
   End
   Begin VB.CommandButton cmdLote 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Disc. Lote"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3120
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   102
      Top             =   2085
      Width           =   975
   End
   Begin VB.CommandButton Exibir 
      BackColor       =   &H00E0E0E0&
      Caption         =   "E&xibir Nota"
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
      Left            =   2010
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   88
      Top             =   8535
      Width           =   1270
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
      Left            =   3285
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   87
      Top             =   8535
      Width           =   990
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
      Left            =   4275
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   86
      Top             =   8535
      Width           =   1270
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
      Left            =   10455
      TabIndex        =   39
      Top             =   4335
      Visible         =   0   'False
      Width           =   1300
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":0063
      Height          =   2955
      Left            =   7365
      TabIndex        =   35
      Top             =   4335
      Visible         =   0   'False
      Width           =   4395
      _ExtentX        =   7752
      _ExtentY        =   5212
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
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
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3254,74
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox DescNota 
      Height          =   315
      Left            =   10665
      TabIndex        =   71
      Top             =   6315
      Width           =   1065
      _ExtentX        =   1879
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
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   360
      Left            =   -15
      TabIndex        =   47
      Top             =   0
      Width           =   11865
      Begin VB.TextBox txtFields 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   390
         Index           =   0
         Left            =   3540
         Locked          =   -1  'True
         TabIndex        =   55
         Top             =   30
         Width           =   1125
      End
      Begin VB.TextBox Cotacao 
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
         Left            =   11000
         TabIndex        =   48
         Top             =   30
         Width           =   730
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryrs"
         Height          =   330
         Left            =   5745
         TabIndex        =   49
         Top             =   30
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   0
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
         Height          =   330
         Left            =   7650
         TabIndex        =   50
         Top             =   30
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   0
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
      Begin VB.Label lblLabels 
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
         Index           =   0
         Left            =   2745
         TabIndex        =   56
         Top             =   60
         Width           =   735
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "EMISSAO:"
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
         Left            =   4770
         TabIndex        =   54
         Top             =   60
         Width           =   1485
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
         Left            =   7140
         TabIndex        =   53
         Top             =   60
         Width           =   510
      End
      Begin VB.Label tipodocumento 
         BackStyle       =   0  'Transparent
         Caption         =   "Pedido"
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
         Left            =   210
         TabIndex        =   52
         Top             =   45
         Width           =   2145
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         Caption         =   " | F12 | Ler Pedido Nº"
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
         Left            =   8910
         TabIndex        =   51
         Top             =   60
         Width           =   1980
      End
   End
   Begin VB.Frame fraDadosPrincipais 
      BackColor       =   &H00C0FFFF&
      Height          =   1230
      Left            =   240
      TabIndex        =   45
      Top             =   255
      Width           =   5610
      Begin VB.CommandButton Command1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "&Cad. Forn. |F8|"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   45
         MaskColor       =   &H00000000&
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   645
         Width           =   1620
      End
      Begin VB.TextBox txtFields 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   2
         Left            =   1680
         TabIndex        =   2
         Top             =   660
         Width           =   660
      End
      Begin VB.TextBox dbcombo1 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2370
         TabIndex        =   3
         Top             =   660
         Width           =   2790
      End
      Begin MSDataListLib.DataCombo dcFilial 
         Height          =   285
         Left            =   1680
         TabIndex        =   1
         Top             =   225
         Width           =   3840
         _ExtentX        =   6773
         _ExtentY        =   503
         _Version        =   393216
         Style           =   2
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Local. Estoque"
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
         Left            =   120
         TabIndex        =   103
         Top             =   255
         Width           =   1200
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fornecedor |F10|"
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
         Left            =   4170
         TabIndex        =   46
         Top             =   690
         Width           =   1365
      End
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":0078
      Height          =   1905
      Left            =   225
      TabIndex        =   14
      Top             =   2430
      Width           =   11505
      _ExtentX        =   20294
      _ExtentY        =   3360
      _Version        =   393216
      AllowUpdate     =   -1  'True
      BackColor       =   -2147483624
      HeadLines       =   1
      RowHeight       =   17
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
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
      ColumnCount     =   15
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
         DataField       =   "qtdevolve"
         Caption         =   "Qt.Ped"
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
      BeginProperty Column05 
         DataField       =   "quantidade"
         Caption         =   "Qt.Atend."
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
      BeginProperty Column06 
         DataField       =   "PrecoPed"
         Caption         =   "Preço Ped."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "00.00"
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
            Type            =   0
            Format          =   "00.000"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "Descp"
         Caption         =   "(%)Desc"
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
      BeginProperty Column09 
         DataField       =   "descv"
         Caption         =   "($)Desc"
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
      BeginProperty Column10 
         DataField       =   "icms"
         Caption         =   "%ICMS"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "00.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   "cst"
         Caption         =   "CST(.)"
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
         DataField       =   "ipi"
         Caption         =   "%IPI"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "00.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column13 
         DataField       =   "TotalPed"
         Caption         =   "Tot.Ped."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "00.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column14 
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
         MarqueeStyle    =   2
         BeginProperty Column00 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   2085,166
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   404,787
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   464,882
         EndProperty
         BeginProperty Column04 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   675,213
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column07 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   750,047
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column10 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   659,906
         EndProperty
         BeginProperty Column11 
            Button          =   -1  'True
            ColumnWidth     =   569,764
         EndProperty
         BeginProperty Column12 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   434,835
         EndProperty
         BeginProperty Column13 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   764,787
         EndProperty
         BeginProperty Column14 
            Alignment       =   1
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   900,284
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdadd 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Novo - F2"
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
      Left            =   5550
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   8535
      Width           =   1050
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
      Left            =   2190
      TabIndex        =   33
      Text            =   "S"
      Top             =   3240
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSAdodcLib.Adodc tabeladegrades 
      Height          =   360
      Left            =   2190
      Top             =   3240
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
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   2190
      Top             =   3360
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "buletas.rpt"
      Destination     =   1
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrinterDriver   =   "Citizen GSX-190"
      PrinterName     =   "Citizen GSX-190"
      PrinterPort     =   "Lpt1"
      PrintFileLinesPerPage=   60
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
      Left            =   2190
      TabIndex        =   28
      Top             =   3240
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   2190
      Top             =   3360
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
      Left            =   2190
      TabIndex        =   27
      Top             =   3240
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.CommandButton Command4 
      Caption         =   "Estoque F12"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2190
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   3240
      Visible         =   0   'False
      Width           =   1035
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
      Left            =   2190
      TabIndex        =   25
      Text            =   "Text1"
      Top             =   3240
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
      Left            =   2190
      TabIndex        =   24
      Text            =   "Text2"
      Top             =   3240
      Visible         =   0   'False
      Width           =   2580
   End
   Begin VB.CommandButton cmdDelete 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Apagar - F4"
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
      Left            =   9285
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   8535
      Width           =   1245
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Apaga Item |F11|"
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
      Left            =   10040
      TabIndex        =   18
      Top             =   4335
      Width           =   1680
   End
   Begin VB.CommandButton cmdUpdate 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Gravar - F3"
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
      Left            =   6615
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   8535
      Width           =   1245
   End
   Begin VB.CommandButton cmdClose 
      BackColor       =   &H00E0E0E0&
      Caption         =   "&Fechar - Esc"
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
      Left            =   10530
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   8535
      Width           =   1245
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
      Left            =   2190
      TabIndex        =   29
      Text            =   "Text3"
      Top             =   3240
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
      Left            =   2190
      TabIndex        =   30
      Text            =   "Text3"
      Top             =   3240
      Visible         =   0   'False
      Width           =   600
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   345
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from itensPed where codigo is null"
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from Fornecedores where codigo = null order by nome "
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from dadosPED where codigo=null"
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from pagtoPED where codigo is null"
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from parcPED where codigo is null"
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
      DataField       =   "chaveunica"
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
      Left            =   2190
      TabIndex        =   32
      Top             =   3240
      Visible         =   0   'False
      Width           =   900
   End
   Begin MSAdodcLib.Adodc data3 
      Height          =   330
      Left            =   2190
      Top             =   3240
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from itensPED where codigo=null"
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from dadosconsig where codigo=null"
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from [TiposdePagamentos] WHERE DESTINO = 'Contas a Pagar'"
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
      Left            =   2190
      Top             =   3240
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
      Left            =   2190
      Top             =   3240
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
      Left            =   2190
      Top             =   3240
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
   Begin MSAdodcLib.Adodc DATA8 
      Height          =   360
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from APAGAR where codigo=null"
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from cheque_emi where chaveid=null"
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
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from moviSituCHE where chaveunica=null"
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
      Height          =   345
      Left            =   2190
      Top             =   3240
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
      Height          =   345
      Left            =   2190
      Top             =   3240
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
      Height          =   345
      Left            =   2190
      Top             =   3240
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
      Left            =   2190
      Top             =   3240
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
      Left            =   2190
      Top             =   3240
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
   Begin VB.TextBox naofaz 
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
      Left            =   2190
      TabIndex        =   37
      Top             =   3240
      Visible         =   0   'False
      Width           =   660
   End
   Begin MSAdodcLib.Adodc tabeladepreco 
      Height          =   345
      Left            =   2190
      Top             =   3240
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
      Bindings        =   "Pedido_E_RegistrarCompras.frx":008C
      Height          =   315
      Left            =   3570
      TabIndex        =   40
      Top             =   2625
      Visible         =   0   'False
      Width           =   1185
      _ExtentX        =   2090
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
   Begin MSAdodcLib.Adodc baixarec 
      Height          =   360
      Left            =   2190
      Top             =   3240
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
      RecordSource    =   "select * from baixapag where codigo=null"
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
      Left            =   2190
      Top             =   3240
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
      Left            =   2190
      TabIndex        =   0
      Top             =   3240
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
      Left            =   2190
      TabIndex        =   36
      Top             =   3240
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
      Index           =   4
      Left            =   2190
      TabIndex        =   38
      Top             =   3240
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.TextBox LocalBloqueado 
      Height          =   360
      Left            =   2190
      TabIndex        =   42
      Text            =   "Text3"
      Top             =   3240
      Width           =   1035
   End
   Begin MSAdodcLib.Adodc CADPRODUTO 
      Height          =   345
      Left            =   2190
      Top             =   3240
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
   Begin VB.TextBox TABELAATIVA 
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
      Left            =   2190
      TabIndex        =   44
      Top             =   3240
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.Frame fraDadosNF 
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
      Height          =   1185
      Left            =   5880
      TabIndex        =   57
      Top             =   270
      Width           =   5850
      Begin VB.CommandButton cmdAddTransp 
         BackColor       =   &H00E0E0E0&
         Caption         =   "(+)"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   5385
         MaskColor       =   &H00000000&
         Style           =   1  'Graphical
         TabIndex        =   120
         Top             =   795
         Width           =   375
      End
      Begin VB.OptionButton opFreteFOB 
         BackColor       =   &H00C0FFFF&
         Caption         =   "FOB"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1395
         TabIndex        =   11
         ToolTipText     =   "Frete pago destinatário da Mercadoria (FOB-FREE ON BOARD)"
         Top             =   900
         Width           =   735
      End
      Begin VB.OptionButton opFreteCIF 
         BackColor       =   &H00C0FFFF&
         Caption         =   "CIF"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1395
         TabIndex        =   10
         ToolTipText     =   "Frete pago pelo Fornecedor da Mercadoria(CIF- cost, insurance and freight)"
         Top             =   675
         Width           =   735
      End
      Begin VB.TextBox txOBS 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2640
         MaxLength       =   200
         TabIndex        =   8
         Top             =   345
         Width           =   3135
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   0
         Left            =   90
         TabIndex        =   6
         Top             =   345
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   5
         Left            =   90
         TabIndex        =   9
         Top             =   825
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
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   8
         Left            =   1230
         TabIndex        =   7
         Top             =   345
         Width           =   1395
         _ExtentX        =   2461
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
      Begin MSDataListLib.DataCombo dcCredorFrete 
         Height          =   285
         Left            =   2235
         TabIndex        =   12
         Top             =   810
         Width           =   3165
         _ExtentX        =   5583
         _ExtentY        =   503
         _Version        =   393216
         Enabled         =   0   'False
         Style           =   2
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblCredorFrete 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Credor Frete"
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
         Height          =   210
         Left            =   2250
         TabIndex        =   119
         Top             =   615
         Width           =   1065
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Nota"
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
         Index           =   9
         Left            =   1230
         TabIndex        =   94
         Top             =   135
         Width           =   840
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OBS:"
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
         Index           =   0
         Left            =   2655
         TabIndex        =   89
         Top             =   120
         Width           =   375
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
         TabIndex        =   59
         Top             =   630
         Width           =   915
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "N°. NF"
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
         Index           =   1
         Left            =   90
         TabIndex        =   58
         Top             =   135
         Width           =   450
      End
   End
   Begin VB.Frame fraICMS 
      BackColor       =   &H00C0FFFF&
      Caption         =   "ICMS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   5880
      TabIndex        =   60
      Top             =   1455
      Width           =   1860
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   4
         Left            =   780
         TabIndex        =   15
         Top             =   555
         Width           =   960
         _ExtentX        =   1693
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
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   2
         Left            =   780
         TabIndex        =   13
         Top             =   210
         Width           =   945
         _ExtentX        =   1667
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "#,##0;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Perc."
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
         Index           =   3
         Left            =   120
         TabIndex        =   62
         Top             =   240
         Width           =   420
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Subst."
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
         Left            =   150
         TabIndex        =   61
         Top             =   570
         Width           =   525
      End
   End
   Begin VB.Frame fraOutros 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Outras Despesas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   7800
      TabIndex        =   63
      Top             =   1455
      Width           =   3945
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   6
         Left            =   150
         TabIndex        =   17
         Top             =   540
         Width           =   1620
         _ExtentX        =   2858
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
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   7
         Left            =   2025
         TabIndex        =   19
         Top             =   540
         Width           =   1770
         _ExtentX        =   3122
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
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Outras"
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
         Index           =   8
         Left            =   2025
         TabIndex        =   65
         Top             =   270
         Width           =   555
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Seguro"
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
         Left            =   150
         TabIndex        =   64
         Top             =   270
         Width           =   600
      End
   End
   Begin VB.CommandButton Command88 
      Caption         =   "&Atendeu Todos Itens"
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
      Left            =   8150
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   4335
      Width           =   1890
   End
   Begin MSMask.MaskEdBox totalmov 
      Height          =   960
      Left            =   7845
      TabIndex        =   69
      Top             =   7530
      Width           =   3885
      _ExtentX        =   6853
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
   Begin MSMask.MaskEdBox totalbruto 
      Height          =   315
      Left            =   10080
      TabIndex        =   72
      Top             =   5190
      Width           =   1650
      _ExtentX        =   2910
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
   Begin VB.Frame fraFormaPG 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   0  'None
      Height          =   4215
      Left            =   240
      TabIndex        =   77
      Top             =   4275
      Width           =   7170
      Begin MSDataListLib.DataCombo dcSituacaoDupl 
         Height          =   285
         Left            =   5115
         TabIndex        =   128
         Top             =   2445
         Visible         =   0   'False
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   503
         _Version        =   393216
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcCentroCusto 
         Height          =   285
         Left            =   4545
         TabIndex        =   127
         Top             =   750
         Visible         =   0   'False
         Width           =   2280
         _ExtentX        =   4022
         _ExtentY        =   503
         _Version        =   393216
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin DevPowerFlatBttn.FlatBttn fltTipoFormaPagtoNota 
         Height          =   315
         Left            =   45
         TabIndex        =   117
         Top             =   135
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         Style           =   1
         AlignCaption    =   4
         AlignPicture    =   2
         AutoSize        =   0   'False
         BackColor       =   12648447
         Caption         =   "Nota"
         Checked         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
      End
      Begin MSMask.MaskEdBox MaskEdBox6 
         DataField       =   "data"
         DataSource      =   "data7"
         Height          =   285
         Left            =   1875
         TabIndex        =   116
         Top             =   2205
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Apagar Parcela"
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
         Left            =   5580
         Style           =   1  'Graphical
         TabIndex        =   111
         Top             =   1845
         Width           =   1485
      End
      Begin VB.CommandButton Command2 
         Caption         =   "A&pagar Forma"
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
         Left            =   5580
         Style           =   1  'Graphical
         TabIndex        =   107
         Top             =   120
         Width           =   1470
      End
      Begin MSDataGridLib.DataGrid dbgrid3 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":00A8
         Height          =   1275
         Left            =   0
         TabIndex        =   106
         Top             =   495
         Width           =   7080
         _ExtentX        =   12488
         _ExtentY        =   2249
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   -2147483624
         HeadLines       =   1
         RowHeight       =   15
         WrapCellPointer =   -1  'True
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
         ColumnCount     =   5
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
         BeginProperty Column04 
            DataField       =   "CCUSTO"
            Caption         =   "C.C."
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
               Locked          =   -1  'True
               ColumnWidth     =   705,26
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   2594,835
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   929,764
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1395,213
            EndProperty
            BeginProperty Column04 
               Button          =   -1  'True
               Locked          =   -1  'True
               ColumnWidth     =   854,929
            EndProperty
         EndProperty
      End
      Begin MSMask.MaskEdBox vlinformado 
         Height          =   300
         Left            =   3885
         TabIndex        =   108
         Top             =   3885
         Width           =   1605
         _ExtentX        =   2831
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
      Begin MSMask.MaskEdBox vlAreceber 
         Height          =   300
         Left            =   5520
         TabIndex        =   109
         Top             =   3870
         Width           =   1605
         _ExtentX        =   2831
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
      Begin MSDataGridLib.DataGrid dbgrid2 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":00BC
         Height          =   1305
         Left            =   15
         TabIndex        =   110
         Top             =   2205
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   2302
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
         ColumnCount     =   4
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
         BeginProperty Column03 
            DataField       =   "situacaodupl"
            Caption         =   "Situação"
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
               Locked          =   -1  'True
               ColumnWidth     =   569,764
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2505,26
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1695,118
            EndProperty
            BeginProperty Column03 
               Button          =   -1  'True
               ColumnWidth     =   1679,811
            EndProperty
         EndProperty
      End
      Begin DevPowerFlatBttn.FlatBttn fltTipoFormaPagtoFrete 
         Height          =   315
         Left            =   1155
         TabIndex        =   118
         Top             =   135
         Visible         =   0   'False
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         Style           =   1
         AlignCaption    =   4
         AlignPicture    =   2
         AutoSize        =   0   'False
         Caption         =   "Frete"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MousePointer    =   1
         TextColor       =   -2147483630
         Object.ToolTipText     =   ""
      End
      Begin MSAdodcLib.Adodc data10 
         Height          =   330
         Left            =   4005
         Top             =   765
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
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00D7EBF0&
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   0
         TabIndex        =   115
         Top             =   1785
         Width           =   7080
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00D7EBF0&
         BorderStyle     =   1  'Fixed Single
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
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   0
         TabIndex        =   114
         Top             =   75
         Width           =   7110
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   300
         Left            =   3885
         TabIndex        =   113
         Top             =   3585
         Width           =   1620
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   300
         Left            =   5520
         TabIndex        =   112
         Top             =   3585
         Width           =   1620
      End
   End
   Begin VB.Frame fraDatasNF 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Data de Entrega"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   560
      Left            =   240
      TabIndex        =   66
      Top             =   1470
      Width           =   5610
      Begin MSMask.MaskEdBox MaskEdBox3 
         Height          =   285
         Left            =   1005
         TabIndex        =   4
         Top             =   210
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox4 
         Height          =   285
         Left            =   3960
         TabIndex        =   5
         Top             =   210
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Confirmação:"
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
         Height          =   210
         Index           =   6
         Left            =   2820
         TabIndex        =   68
         Top             =   247
         Width           =   1095
      End
      Begin VB.Label lblLabels 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Previsão:"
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
         Height          =   210
         Index           =   3
         Left            =   180
         TabIndex        =   67
         Top             =   247
         Width           =   765
      End
   End
   Begin MSMask.MaskEdBox mkTotalPedido 
      Height          =   435
      Left            =   8520
      TabIndex        =   78
      Top             =   6885
      Width           =   3210
      _ExtentX        =   5662
      _ExtentY        =   767
      _Version        =   393216
      ForeColor       =   192
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;(R$#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox Perdescnota 
      Height          =   315
      Left            =   10665
      TabIndex        =   70
      Top             =   5760
      Width           =   1065
      _ExtentX        =   1879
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
   Begin MSMask.MaskEdBox Perdescnotaped 
      Height          =   315
      Left            =   9075
      TabIndex        =   80
      Top             =   5760
      Width           =   1065
      _ExtentX        =   1879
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
   Begin MSMask.MaskEdBox DescNotaPed 
      Height          =   315
      Left            =   9075
      TabIndex        =   82
      Top             =   6315
      Width           =   1065
      _ExtentX        =   1879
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
   Begin MSMask.MaskEdBox txIPI 
      Height          =   315
      Left            =   8520
      TabIndex        =   84
      Top             =   5190
      Width           =   1605
      _ExtentX        =   2831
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
   Begin MSMask.MaskEdBox MaskEdBox5 
      Height          =   285
      Index           =   1
      Left            =   10560
      TabIndex        =   90
      Top             =   480
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   503
      _Version        =   393216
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
   Begin MSMask.MaskEdBox MaskEdBox5 
      Height          =   285
      Index           =   3
      Left            =   10560
      TabIndex        =   91
      Top             =   825
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   503
      _Version        =   393216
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
   Begin MSAdodcLib.Adodc adoConsulta 
      Height          =   345
      Left            =   1770
      Top             =   3075
      Visible         =   0   'False
      Width           =   1245
      _ExtentX        =   2196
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
      RecordSource    =   "select * from aliquotas where codigo=null"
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
   Begin VB.CommandButton Command6 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Novo &Produto"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1860
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   95
      Top             =   2085
      Width           =   1260
   End
   Begin MSDataListLib.DataCombo dbcombo3 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":00D0
      Height          =   285
      Left            =   1560
      TabIndex        =   132
      Top             =   0
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
      _ExtentY        =   503
      _Version        =   393216
      ListField       =   "nome"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox txtFields 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   3
      Left            =   885
      TabIndex        =   131
      Top             =   0
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.Label lblLabels 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Respons:"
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
      Left            =   0
      TabIndex        =   133
      Top             =   30
      UseMnemonic     =   0   'False
      Width           =   780
   End
   Begin VB.Label Label14 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      Caption         =   "Nota"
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
      Height          =   285
      Left            =   10125
      TabIndex        =   123
      Top             =   6345
      Width           =   600
   End
   Begin VB.Label Label21 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      Caption         =   "Nota"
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
      Height          =   285
      Left            =   10095
      TabIndex        =   122
      Top             =   5790
      Width           =   660
   End
   Begin VB.Label Label20 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      Caption         =   "Ped."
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
      Height          =   285
      Left            =   0
      TabIndex        =   121
      Top             =   0
      Width           =   555
   End
   Begin VB.Label lblLabels1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Vlr Total NF"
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
      Left            =   9600
      TabIndex        =   93
      Top             =   525
      Width           =   930
   End
   Begin VB.Label lblLabels1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Vlr Desc NF"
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
      Left            =   9600
      TabIndex        =   92
      Top             =   855
      Width           =   930
   End
   Begin VB.Label Label17 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Valor do IPI"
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
      Left            =   8520
      TabIndex        =   85
      Top             =   4920
      Width           =   1635
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      Caption         =   "Ped."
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
      Height          =   285
      Left            =   8520
      TabIndex        =   83
      Top             =   6345
      Width           =   555
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      BackColor       =   &H00808080&
      Caption         =   "Ped."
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
      Height          =   285
      Left            =   8520
      TabIndex        =   81
      Top             =   5790
      Width           =   555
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
      Left            =   8520
      TabIndex        =   74
      Top             =   6075
      Width           =   3195
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "TOTAL PEDIDO"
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
      Left            =   8520
      TabIndex        =   79
      Top             =   6630
      Width           =   3195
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
      Left            =   7845
      TabIndex        =   76
      Top             =   7320
      Width           =   3870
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
      Left            =   10080
      TabIndex        =   73
      Top             =   4920
      Width           =   1635
   End
   Begin VB.Label Label12 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "<F5> Tabela"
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
      Left            =   2295
      TabIndex        =   43
      Top             =   2640
      Visible         =   0   'False
      Width           =   1290
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   -60
      Top             =   8520
      Width           =   11955
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8955
      Left            =   11760
      Top             =   15
      Width           =   210
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8805
      Left            =   0
      Top             =   135
      Width           =   195
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00D7EBF0&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Itens Escolhidos"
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
      Height          =   300
      Left            =   240
      TabIndex        =   23
      Top             =   2085
      Width           =   1620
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
      Left            =   8520
      TabIndex        =   75
      Top             =   5505
      Width           =   3195
   End
End
Attribute VB_Name = "PedidoRegistrar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CSTPadrao As String
Public nCodigoItemGenericoSelecionado As Long
Public cDescricaoItemGenericoSelecionado As String
Public ddaoDinnamus As New DAO_DinnamuS.conexao
Public nParcelasAReceber As Integer
Public dPrimeiroVencimento As Date
Private saidagrade As Integer
Private GeraPrimeiro As Integer
Private GeraSegundo As Integer
Private naoletecla As Integer
Private NumRegSele As Integer
Public lFazLeitura  As Integer
Public vInicioCompra As Boolean
Public vCodigoExibir As String
Public vTotalDoPedido As Currency
Public vCodPed As String
Private nTipoPreco As Integer

Private Sub AtualizaDataDaCompraeExtorno(ncodproduto As Long, dData As Date)
On Error GoTo akdjaskjd

CADPRODUTO.RecordSource = "select * from cadproduto where chaveunica in (select codigo from itensgradeproduto where chaveunica=" & ncodproduto & " )"
CADPRODUTO.Refresh
With CADPRODUTO.Recordset
     If .RecordCount > 0 Then
         !dataultpreco = dData
         .Update
     End If
End With

Exit Sub
akdjaskjd:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Bloqueia_Tudo(bExibir As Boolean)
On Error GoTo Erro
    With datPrimaryRs.Recordset
        txtFields(0).Enabled = bExibir
        txtFields(0).Enabled = bExibir
        txtFields(3).Enabled = bExibir
        dbcombo3.Enabled = bExibir
        dcFilial.Enabled = bExibir
        Command88.Enabled = bExibir
        Command8.Enabled = bExibir
        Command5.Enabled = bExibir
        Command2.Enabled = bExibir
        
        chkItemGenerico.Enabled = bExibir
        cmdAddItenGenerico.Enabled = bExibir
        txOBS.Enabled = bExibir
        Command3.Enabled = bExibir
        txtFields(2).Enabled = bExibir
        dbcombo1.Enabled = bExibir
        totalbruto.Enabled = bExibir
        Perdescnota.Enabled = bExibir
        DescNota.Enabled = bExibir
        Perdescnotaped.Enabled = bExibir
        DescNotaPed.Enabled = bExibir
        txIPI.Enabled = bExibir
        mkTotalPedido.Enabled = bExibir
        totalmov.Enabled = bExibir
        MaskEdBox3.Enabled = bExibir
        MaskEdBox4.Enabled = bExibir
        MaskEdBox5(0).Enabled = bExibir
        MaskEdBox5(1).Enabled = bExibir
        MaskEdBox5(2).Enabled = bExibir
        MaskEdBox5(3).Enabled = bExibir
        MaskEdBox5(4).Enabled = bExibir
        MaskEdBox5(5).Enabled = bExibir
        MaskEdBox5(6).Enabled = bExibir
        MaskEdBox5(7).Enabled = bExibir
        MaskEdBox5(8).Enabled = bExibir
        dbgrid1.Enabled = bExibir
        dbgrid3.Enabled = bExibir
        dbgrid2.Enabled = bExibir
        txIPI.Enabled = bExibir
        totalbruto.Enabled = bExibir
        Perdescnotaped.Enabled = bExibir
        Perdescnota.Enabled = bExibir
        DescNotaPed.Enabled = bExibir
        DescNota.Enabled = bExibir
        mkTotalPedido.Enabled = bExibir
        totalmov.Enabled = bExibir
        
        If tipodocumento <> "Pedido" Then
            reimprimir.Enabled = bExibir
            estorno.Enabled = bExibir
        Else
            estorno.Enabled = False
            reimprimir.Enabled = False
        End If
        cmdUpdate.Enabled = bExibir
        cmdDelete.Enabled = bExibir
        cmdRecComoPedido.Enabled = bExibir
    End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Libera_Tudo()
On Error GoTo Erro
    With datPrimaryRs.Recordset
        txtFields(0).Enabled = True
        txtFields(0).Enabled = True
        txtFields(3).Enabled = True
        dbcombo3.Enabled = True
        txtFields(2).Enabled = True
        dbcombo1.Enabled = True
        totalbruto.Enabled = True
        Perdescnota.Enabled = True
        DescNota.Enabled = True
        Perdescnotaped.Enabled = True
        DescNotaPed.Enabled = True
        txIPI.Enabled = True
        mkTotalPedido.Enabled = True
        totalmov.Enabled = True
        MaskEdBox3.Enabled = True
        MaskEdBox4.Enabled = True
        MaskEdBox5(0).Enabled = True
        MaskEdBox5(1).Enabled = True
        MaskEdBox5(2).Enabled = True
        MaskEdBox5(3).Enabled = True
        MaskEdBox5(4).Enabled = True
        MaskEdBox5(5).Enabled = True
        MaskEdBox5(6).Enabled = True
        MaskEdBox5(7).Enabled = True
        dbgrid1.Enabled = True
        dbgrid3.Enabled = True
        dbgrid2.Enabled = True
        txIPI.Enabled = True
        totalbruto.Enabled = True
        Perdescnotaped.Enabled = True
        Perdescnota.Enabled = True
        DescNotaPed.Enabled = True
        DescNota.Enabled = True
        mkTotalPedido.Enabled = True
        totalmov.Enabled = True
        reimprimir.Enabled = True
        estorno.Enabled = True
        cmdUpdate.Enabled = True
        cmdDelete.Enabled = True
    End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Public Sub Carrega_Dados_Nota()
On Error GoTo Erro
    With datPrimaryRs.Recordset
        txtFields(0).Text = ""
        dcFilial.BoundText = IIf(IsNull(!Filial), 0, !Filial)
        txtFields(0).Text = !codigo
        txtFields(3) = IIf(IsNull(!CodVendedor), "", !CodVendedor)
        txOBS.Text = IIf(IsNull(!Entrega), "", !Entrega)
        dbcombo3 = IIf(IsNull(!Vendedor), "", !Vendedor)
        txtFields(2) = IIf(IsNull(!CodCliente), "", !CodCliente)
        dbcombo1 = IIf(IsNull(!cliente), "", !cliente)
        Perdescnota = IIf(IsNull(!PercDesc), 0, !PercDesc)
        DescNota = IIf(IsNull(!Desconto), 0, !Desconto)
        Perdescnotaped = IIf(IsNull(!PercDescPEd), 0, !PercDescPEd)
        DescNotaPed = IIf(IsNull(!DescontoPed), 0, !DescontoPed)
        MaskEdBox3.Text = IIf(IsDate(!DataPrevDevol), !DataPrevDevol, "")
        MaskEdBox4.Text = IIf(IsDate(!DataDevolucao), !DataDevolucao, "")
        MaskEdBox5(0).Text = IIf(IsNull(datPrimaryRs.Recordset!nrNota), "", datPrimaryRs.Recordset!nrNota)
        MaskEdBox5(1).Text = IIf(IsNull(datPrimaryRs.Recordset!VlrTotalnr), "0", datPrimaryRs.Recordset!VlrTotalnr)
        MaskEdBox5(2).Text = IIf(IsNull(datPrimaryRs.Recordset!ICMS), "0", datPrimaryRs.Recordset!ICMS)
        MaskEdBox5(3).Text = IIf(IsNull(datPrimaryRs.Recordset!vlrDesconto), "0", datPrimaryRs.Recordset!vlrDesconto)
        MaskEdBox5(4).Text = IIf(IsNull(datPrimaryRs.Recordset!vlricmsub), "0", datPrimaryRs.Recordset!vlricmsub)
        MaskEdBox5(5).Text = IIf(IsNull(datPrimaryRs.Recordset!vlFrete), "0", datPrimaryRs.Recordset!vlFrete)
        MaskEdBox5(6).Text = IIf(IsNull(datPrimaryRs.Recordset!vlSeguro), "0", datPrimaryRs.Recordset!vlSeguro)
        MaskEdBox5(7).Text = IIf(IsNull(datPrimaryRs.Recordset!vlOut), "0", datPrimaryRs.Recordset!vlOut)
        MaskEdBox5(8).Text = IIf(IsNull(datPrimaryRs.Recordset!VlrTotalnr), "0", datPrimaryRs.Recordset!VlrTotalnr)
        Dim CredorFrete As String
        Dim TipoFrete As String
        CredorFrete = IIf(IsNull(datPrimaryRs.Recordset!CredorFrete), "0", datPrimaryRs.Recordset!CredorFrete)
        If IsNumeric(CredorFrete) Then
           dcCredorFrete.BoundText = CredorFrete
        Else
           dcCredorFrete.BoundText = ""
        End If
        
        TipoFrete = IIf(IsNull(datPrimaryRs.Recordset!TipoFrete), "0", datPrimaryRs.Recordset!TipoFrete)
        
        If TipoFrete = "0" Then
           opFreteCIF.Value = True
           opFreteFOB.Value = False
        ElseIf TipoFrete = "1" Then
           opFreteCIF.Value = False
           opFreteFOB.Value = True
        Else
           opFreteCIF.Value = False
           opFreteFOB.Value = False
        End If
        
        
    End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Limpa_Forma_Pagamento()
On Error GoTo Erro
        With data5.Recordset
               If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          .Delete
                          .MoveNext
                    Wend
             End If
        End With
        With data7.Recordset
             If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          .Delete
                          .MoveNext
                    Wend
             End If
        End With
        AdoConsulta.RecordSource = "select * from chequespedido where orc=" & datPrimaryRs.Recordset!codigo
        AdoConsulta.Refresh
        If AdoConsulta.Recordset.RecordCount > 0 Then
            AdoConsulta.Recordset.MoveFirst
            While Not AdoConsulta.Recordset.EOF
                AdoConsulta.Recordset.Delete
                AdoConsulta.Recordset.MoveNext
            Wend
        End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Limpa_Descontos()
On Error GoTo Erro

    Perdescnotaped.Text = ""
    Perdescnota.Text = ""
    DescNotaPed.Text = ""
    DescNota.Text = ""

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


Public Function VerificaDados() As Boolean
  datPrimaryRs.Recordset!Recebido = "N"
  datPrimaryRs.Recordset!Feito = "S"
  datPrimaryRs.Recordset.Update
  datPrimaryRs.Recordset!valor = totalmov
End Function
 
 
Private Sub chkItemGenerico_Click()
On Error GoTo kfjkjdk

dbgItemGenerico.Visible = Not dbgItemGenerico.Visible

If dbgItemGenerico.Visible Then
   dbgItemGenerico.SetFocus
   If txtFields(0) <> "" Then
      AtualizaCampoTotal "itensped_generico", txtFields(0)
   End If
Else
   AtualizaCampoTotal "itensped", IIf(txtFields(0) = "", 0, txtFields(0))
End If


Exit Sub
kfjkjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnotaped.SetFocus
                    Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
 

End Sub

Private Sub chaveidprod_Change()
On Error GoTo erkjek
               tabeladegrades.RecordSource = "select itensgradeproduto.*, Itenstabelapreco.precovenda PrecoTabelaCompra from itensgradeproduto INNER JOIN itenstabelapreco on itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto where itensgradeproduto.codigo=" & Val(chaveidprod) & " and itenstabelapreco.codigo=" & tabeladepreco.Recordset!CHAVEUNICA
               tabeladegrades.Refresh
Exit Sub
erkjek:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdAddItenGenerico_Click()
naofaz = "S"
Set frmListaItensGenericos.dDao = ddaoDinnamus
frmListaItensGenericos.Show 1
End Sub

Private Sub cmdAddTransp_Click()
       Transportadoras.Show 1
       UI_DCCredorFrete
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
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    If dbgrid3.Enabled Then
                       dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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

End Sub


Private Sub cmdLote_Click()
On Error GoTo DKSKDJ
If data1.Recordset.RecordCount > 0 Then
   naofaz = "S"
   PedidoRegistrar_Lote.nIdDadosPed = txtFields(0)
   PedidoRegistrar_Lote.Show 1
End If
Exit Sub
DKSKDJ:
MsgBox Err.Description
End Sub

Private Sub cmdLote_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
  DBGrid1_KeyPress 27
  Exit Sub
End If
dbgrid1_KeyUp KeyCode, Shift

End Sub

Private Sub cmdNFE_Click()
frmIntegracaoNFE.Show 1
End Sub

Private Sub cmdRecComoPedido_Click()
On Error GoTo skdjskjd
If MsgBox("Confirma a gravação dos dados como um pedido em aberto?", vbYesNo + vbQuestion) = vbYes Then

   If Not Pedido_Registrar_LimparItensErradosGrid_Conexao(txtFields(0), False) Then Exit Sub
  
   data1.Refresh
  
   dbgrid1_KeyUp 13, 1
  
    If Not ValidacoesComuns Then Exit Sub

    
    If FecharPedido() Then
       nRet = Auditar("PEDIDO DE COMPRA", "INCLUIU PEDIDO DE COMPRA Nº " & txtFields(0) & " - DATA " & MaskEdBox1 & " - VALOR " & Trim(totalmov))
    Else
       MsgBox "Não foi possível fechar o pedido", vbInformation, "Pedido Venda"
       Exit Sub
    End If
End If
     
     
Exit Sub
skdjskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    If fraFormaPG.Visible = True Then
                        dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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


End Sub

 

Private Sub codpg_KeyPress(KeyAscii As Integer)
On Error GoTo sshsh

If KeyAscii = 13 And Len(Trim(codpg)) > 0 Then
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
            naofaz = "S"
            fornecedores.codconsulta = txtFields(2)
            fornecedores.Show 1
End Sub

Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
End Sub

Private Sub Command2_Click()
On Error GoTo sjksjkd
data7.Refresh
If data5.Recordset.AbsolutePosition > 0 Then
   With data7.Recordset
        If data7.Recordset.AbsolutePosition > 0 Then
           .MoveFirst
           .Filter = "CONTROLE='" & data5.Recordset!controle & "'"
           While Not .EOF
                If !controle = data5.Recordset!controle Then
                   If data7.Recordset!destino = "Cheques Emitidos" Then
                      ChequesOrc3.datPrimaryRs.RecordSource = "select * from chequespedido where orc='" & txtFields(0) & "'"
                      ChequesOrc3.datPrimaryRs.Refresh
                      If ChequesOrc3.datPrimaryRs.Recordset.RecordCount > 0 Then
                         ChequesOrc3.datPrimaryRs.Recordset.MoveFirst
                         While Not ChequesOrc3.datPrimaryRs.Recordset.EOF
                               ChequesOrc3.datPrimaryRs.Recordset.Delete
                               ChequesOrc3.datPrimaryRs.Recordset.MoveNext
                         Wend
                      End If
                    End If
                    .Delete
                End If
                .MoveFirst
            Wend
            If .RecordCount > 0 Then
               .MoveFirst
            End If
        End If
        .Filter = ""
   End With
   data5.Recordset.Delete
   data5.Recordset.MoveNext
   
   data7.Refresh
   
   RecalculaValorInformado
   
End If
Exit Sub
sjksjkd:
MsgBox Err.Description
 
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
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
End Sub

Private Sub Command3_Click()
On Error GoTo skjsdjksd
                  
    If dbgItemGenerico.Visible Then
    
        Dim rstTmp As ADODB.Recordset
        Set rstTmp = dbgItemGenerico.DataSource
        With rstTmp
             .Delete
        End With
        
    Else
    
        With data1.Recordset
            If .AbsolutePosition > 0 Then
            If Len(!idunico) > 0 Then
              .Delete
                 data1.Refresh
                 If .RecordCount = 0 Then
                    .AddNew
                    !codigo = Val(txtFields(0))
                    .Update
                    data1.Refresh
                    
                 End If
            End If
            End If
        End With
        
        'Limpa_Descontos
        'Limpa_Forma_Pagamento
        RecalculaValorInformado
        tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
        tabela.Refresh
        'Limpa_Forma_Pagamento
        dbgrid1_KeyUp 13, 1
    End If


Exit Sub
skjsdjksd:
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
On Error GoTo dkjfkdj
            If data7.Recordset.AbsolutePosition + 1 > 0 Then
                data7.Recordset.Delete
                data7.Recordset.MoveNext
             End If
             RecalculaValorInformado
Exit Sub
dkjfkdj:
MsgBox Err.Description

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
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
End Sub

Private Sub Command6_Click()
            naofaz = "S"
            CadastroProdutos.Show 1
            

End Sub

Private Sub Command7_Click()
On Error GoTo sdskjk

Dim nValorAReceber As Currency


If Len(Trim(vlAreceber)) > 0 Then
   nValorAReceber = CCur(vlAreceber)
   
   If nValorAReceber = 0 Then
      MsgBox "O valor total a receber já foi informado", vbExclamation
      grdDataGrid.Visible = False
      Command8.SetFocus
   End If
End If


Exit Sub
sdskjk:
MsgBox Err.Description


End Sub

Private Sub Command8_Click()
On Error GoTo SKJDJKS
If CCur(totalmov) > 0 Then
    Dim nValorAReceber As Currency
    If Len(Trim(vlAreceber)) > 0 Then
       nValorAReceber = CCur(vlAreceber)
    End If
    If nValorAReceber = 0 Then
       MsgBox "O valor total a receber já foi informado", vbExclamation
       grdDataGrid.Visible = False
       Command8.SetFocus
       Exit Sub
    End If
    If dbcombo1 = "** Fornecedor **" Then
       data11.RecordSource = "select * from [TiposdePagamentos] where UPPER(DESCRICAO)=null"
    Else
       data11.RecordSource = "select * from [TiposdePagamentos] where destino='Contas a Pagar' or destino='Cheques Emitidos' or destino='Pagto Cartao' or destino='Saida Caixa'"
    End If
    data11.Refresh
    grdDataGrid.Visible = True
    codpg.Visible = True
    codpg.SetFocus
Else
    MsgBox "Nao existe nenhum produto faturado !!!", vbCritical, "Orçamento"
End If

Exit Sub
SKJDJKS:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command88_Click()
On Error GoTo sdsadhj
    
    With data1.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                  !Quantidade = !qtdevolve
                  !preco = !precoped
                  !Total = !Quantidade * !preco
                  .Update
                  .MoveNext
            Wend
            .MoveFirst
            data1.Refresh
            'Limpa_Descontos
            'Limpa_Forma_Pagamento
         End If
    End With
    
Exit Sub
sdsadhj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Cotacao_KeyPress(KeyAscii As Integer)
On Error GoTo errork
If KeyAscii = 13 Then
    If Len(Trim(Cotacao)) = 0 Then
          If tipodocumento = "Pedido" Then
             ConsultaOrc.opcao = "PP"
          Else
             ConsultaOrc.opcao = "P"
          End If
          naofaz = "S"
          ConsultaOrc.Show 1
          If Len(Trim(Cotacao)) = 0 Then
             Cotacao.SetFocus
             Exit Sub
          End If
    End If
       datPrimaryRs.RecordSource = "select * from dadosped where codigo=" & Val(Cotacao)
       datPrimaryRs.Refresh
       
       data5.RecordSource = "select * from pagtoped where codigo=" & Val(Cotacao)
       data5.Refresh
       
       data7.RecordSource = "select * from parcped where codigo=" & Val(Cotacao)
       data7.Refresh
        With datPrimaryRs.Recordset
            If .RecordCount = 0 Then
                MsgBox "Pedido de compra NÃO CADASTRADO !!!!!", vbInformation, "Pedido"
                Cotacao = ""
                Cotacao.SetFocus
                Exit Sub
            ElseIf !Recebido = "S" Then
                MsgBox "Este pedido já foi efetivado !!!!!", vbInformation, "Pedido"
                Cotacao = ""
                Cotacao.SetFocus
                Exit Sub
            Else
                Bloqueia_Tudo True
                Carrega_Dados_Nota
                If MaskEdBox5(0).Visible Then
                   MaskEdBox5(0).SetFocus
                End If
            End If
        End With
        tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
        tabela.Refresh
        'Limpa_Forma_Pagamento
        With tabela.Recordset
             If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                .MoveFirst
                txIPI.Text = "0"
                totalbruto = 0
                totalmov.Text = "0"
                mkTotalPedido.Text = "0"
                While Not .EOF
                    If txIPI.Visible = True Then
                        txIPI.Text = CStr(Val(txIPI.Text) + (Val(IIf(IsNull(!Total), 0, !Total)) * Round(IIf(IsNull(!ipi), 0, !ipi), 2)) / 100)
                    End If
                    totalbruto = totalbruto + IIf(IsNull(!Total) = True, 0, !Total)
                    mkTotalPedido.Text = CStr(Val(mkTotalPedido) + IIf(IsNull(!totalped) = True, 0, !totalped))
                    vTotalDoPedido = mkTotalPedido.Text
                    totalmov.Text = totalbruto
                    .MoveNext
                Wend
                mkTotalPedido.Text = CCur(mkTotalPedido) - CCur(DescNotaPed)
                If tipodocumento = "Pedido" Then
                    If IsNumeric(DescNotaPed) Then
                      totalmov.Text = CCur(totalmov) - CCur(DescNotaPed)
                    End If
                Else
                   totalmov.Text = CCur(totalmov) - CCur(DescNota)
                End If
                mkTotalPedido.Refresh
             End If
        End With
        RecalculaValorInformado
        
End If
Exit Sub
errork:
MsgBox Err.Description

End Sub

Private Sub Cotacao_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnotaped.SetFocus
                    Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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

End Sub

Private Sub dbgEstoqueFilial_KeyUp(KeyCode As Integer, Shift As Integer)
DBGrid5_KeyUp KeyCode, Shift
End Sub

Private Sub dbgItemGenerico_GotFocus()
On Error GoTo kjdjkdkj
Dim nPosAtual As Integer
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItemGenerico.DataSource
With rstTmp
     If .RecordCount = 0 Then
        .AddNew
        !codigo = Val(txtFields(0))
        .Update
        .MoveFirst
     Else
        nPosAtual = .AbsolutePosition
     End If
End With

Set dbgItemGenerico.DataSource = rstTmp

If nPosAtual > 0 Then
   rstTmp.AbsolutePosition = nPosAtual
End If


Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub dbgItemGenerico_KeyPress(KeyAscii As Integer)
On Error GoTo skdjskj

If KeyAscii = 27 Then
   KeyAscii = 0
   cmdClose_Click
   Exit Sub
End If

If KeyAscii = 13 Then
    
   PersistirDadosGRidItemGenericos
   If dbgItemGenerico.Col = 0 Then
        Dim rstTmp As New ADODB.Recordset
        Set rstTmp = dbgItemGenerico.DataSource
        With rstTmp
             If IIf(IsNull(!descricao), "", !descricao) <> "" Then
                 If Trim(!descricao) Like "*#*" And InStr(1, !descricao, " ") = 0 Then
                    frmListaItensGenericos.cTipoBusca = "codigo"
                 Else
                    frmListaItensGenericos.cTipoBusca = "nome"
                 End If
                 nCodigoItemGenericoSelecionado = 0
                 frmListaItensGenericos.cBusca = !descricao
                 Set frmListaItensGenericos.dDao = ddaoDinnamus
                 frmListaItensGenericos.Show 1
                 If nCodigoItemGenericoSelecionado > 0 Then
                    !codprod = nCodigoItemGenericoSelecionado
                    !descricao = cDescricaoItemGenericoSelecionado
                    !preco = 0
                    !Quantidade = 0
                    !descv = 0
                    !descp = 0
                    !Total = 0
                    PersistirDadosGRidItemGenericos
                    SendKeys "{right}"
                 End If
             End If
        End With
   ElseIf dbgItemGenerico.Col > 0 And LCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) <> "total" Then
          SendKeys "{right}"
   ElseIf LCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) = "total" Then
          SendKeys "{down}" + "{home}"
   End If
   
   
   If UCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) = "DESCV" Or _
      UCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) = "DESCP" Or _
      UCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) = "QUANTIDADE" Or _
      UCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) = "PRECO" Then
        
        Set rstTmp = dbgItemGenerico.DataSource
        If UCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) = "DESCV" Then
               
               nValorDesconto = CCur(dbgItemGenerico.Columns(dbgItemGenerico.Col).Value)
               If nValorDesconto > 0 Then
                    nTotalItem = rstTmp!Quantidade * rstTmp!preco
                    nPercDesconto = (nValorDesconto / nTotalItem) * 100
                    
                    If nPercDesconto < 0 Or nPercDesconto > 99 Then
                       nValorDesconto = 0
                       nPercDesconto = 0
                    End If
                    
                     With rstTmp
                          !descp = nPercDesconto
                          !descv = nValorDesconto
                          .Update
                     End With
               End If
               
        ElseIf UCase(dbgItemGenerico.Columns(dbgItemGenerico.Col).DataField) = "DESCP" Then
               If IsNull(rstTmp!descp) Then
                  nPercDesconto = 0
               Else
                   nPercDesconto = CCur(dbgItemGenerico.Columns(dbgItemGenerico.Col).Value)
               End If
               If nPercDesconto > 0 Then
                    nTotalItem = rstTmp!Quantidade * rstTmp!preco
                    
                    nValorDesconto = (nTotalItem * (nPercDesconto / 100))
                    If nPercDesconto < 0 Or nPercDesconto > 99 Then
                       nPercDesconto = 0
                       nValorDesconto = 0
                    End If
                    
                    With rstTmp
                         !descv = nValorDesconto
                         !descp = nPercDesconto
                         .Update
                    End With
               End If
               
        End If
        
        With rstTmp
             !Total = Round((!Quantidade * !preco) - IIf(IsNull(!descv), 0, !descv), 2)
             .Update
        End With
        
        PersistirDadosGRidItemGenericos
        
        AtualizaCampoTotal "itensped_generico", txtFields(0)
        
        
   End If

   
   
End If

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub dbgItemGenerico_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdjskdjas
        
        AcionarTeclas KeyCode, Shift
        
        
        
        
        
Exit Sub
sdjskdjas:
MsgBox Err.Description
        
End Sub

Private Sub dbgItemGenerico_OnAddNew()
On Error GoTo errocampo
    Dim rstTmp As New ADODB.Recordset
    
    Set rstTmp = dbgItemGenerico.DataSource
    With rstTmp
         !codigo = txtFields(0)
    End With
    'PersistirDadosGRidItemGenericos
Exit Sub
errocampo:
MsgBox Err.Number & " - " & Err.Description


End Sub

Private Sub dbgrid1_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo SKDJSJK
If dbgrid1.Col >= 0 Then
    If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "CST" Then
        Set frmCST.dDao = ddaoDinnamus
        frmCST.Show 1
    End If
End If



Exit Sub
SKDJSJK:
MsgBox Err.Description
End Sub

Private Sub dbgrid2_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo skdjskj

With data7.Recordset
    If ColIndex = 3 And .AbsolutePosition > 0 Then
        dcSituacaoDupl.Top = 230 + dbgrid2.Top + (230 * dbgrid2.Row)
        dcSituacaoDupl.Left = dbgrid2.Left + dbgrid2.Columns(3).Left
        dcSituacaoDupl.Visible = True
        dcSituacaoDupl.SetFocus
        SendKeys "%{down}"
    End If
End With

Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub dbgrid3_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo skdjskj

With data5.Recordset
    If ColIndex = 4 And .AbsolutePosition > 0 Then
        dcCentroCusto.Top = 230 + dbgrid3.Top + (230 * dbgrid3.Row)
        dcCentroCusto.Left = dbgrid3.Left + dbgrid3.Columns(3).Left
        dcCentroCusto.Visible = True
        dcCentroCusto.SetFocus
        SendKeys "%{down}"
    End If
End With

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub dcCentroCusto_KeyPress(KeyAscii As Integer)
On Error GoTo sdjskjdk
    If KeyAscii = 13 Then
        dcCentroCusto.Visible = False
        If IsNumeric(dcCentroCusto.BoundText) Then
           data5.Recordset!CCusto = dcCentroCusto.BoundText
           data5.Recordset.Update
           data5.Recordset.MoveNext
        End If
        dbgrid3.SetFocus
    End If
Exit Sub
sdjskjdk:
MsgBox Err.Description
End Sub

Private Sub dcCentroCusto_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
    dcCentroCusto.Visible = False
    dbgrid3.SetFocus
End If
End Sub

Private Sub dcCentroCusto_LostFocus()
dcCentroCusto.Visible = False
End Sub

Private Sub dcCredorFrete_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If

End Sub

Private Sub dcCredorFrete_LostFocus()
On Error GoTo skdjsk

If IsNumeric(dcCredorFrete.BoundText) Then
    fltTipoFormaPagtoFrete.Visible = True
Else
    fltTipoFormaPagtoFrete.Visible = False
End If


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub dcSituacaoDupl_KeyPress(KeyAscii As Integer)
On Error GoTo sdjskjdk
    If KeyAscii = 13 Then
        dcSituacaoDupl.Visible = False
        If IsNumeric(dcSituacaoDupl.BoundText) Then
           Dim nOk As Integer, bLoop As Boolean
           nOk = MsgBox("Utilizar a mesma situacao em todas as duplicatas?", vbQuestion + vbYesNo)
            With data7.Recordset
                 bLoop = True
                 While bLoop
                        data7.Recordset!SituacaoDupl = dcSituacaoDupl.BoundText
                        data7.Recordset.Update
                        data7.Recordset.MoveNext
                        If nOk = vbNo Or .EOF Then
                           bLoop = False
                        End If
                 Wend
            End With
        End If
        dbgrid2.SetFocus
    End If
Exit Sub
sdjskjdk:
MsgBox Err.Description
End Sub

Private Sub dcSituacaoDupl_LostFocus()
dcSituacaoDupl.Visible = False
End Sub

Private Sub DescNota_Change()
    MaskEdBox5(3) = DescNota
End Sub

Private Sub DescNotaPed_GotFocus()
On erroe GoTo fdkjfjdfk

If tipodocumento = "Pedido" Then
    If CCur(vTotalDoPedido) = 0 Then
       MsgBox "Não existem nenhum item faturado !!!", vbInformation, "Pedido/Registra Compra"
       dbgrid1.SetFocus
    Else
      DescNotaPed.SelLength = Len(DescNotaPed)
    End If
Else
    DescNota.SetFocus
End If

Exit Sub
fdkjfjdfk:
MsgBox Err.Description
End Sub

Private Sub DescNotaPed_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
            cmdUpdate.SetFocus
    End If
End Sub

Private Sub DescNotaPed_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If fraFormaPG.Visible = True Then
                        dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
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
End Sub

Private Sub DescNotaPed_LostFocus()
On Error GoTo FimDesconto
    If data1.Recordset.RecordCount > 0 Then
        If Len(Trim(totalbruto)) = 0 Then
           totalbruto = 0
        Else
           totalbruto = CCur(totalbruto)
        End If
        If Len(Trim(DescNotaPed)) > 0 And Len(Trim(vTotalDoPedido)) > 0 Then
           nPercDesconto = Round((100 * CCur(DescNotaPed)) / vTotalDoPedido, 2)
        Else
           Exit Sub
        End If
    
        'If tipodocumento = "Pedido" Then
        '    DescNota = DescNotaPed
        'End If
    
        cPermiteDesconto = "S"
        If cPermiteDesconto = "S" Then
            If vTotalDoPedido > 0 Then
                 mkTotalPedido.Text = vTotalDoPedido - DescNotaPed
            End If
        If tipodocumento = "Pedido" Then
            totalmov = mkTotalPedido.Text
        End If
            
            'Limpa_Forma_Pagamento
                            
        End If
    End If
            
Exit Sub
FimDesconto:
If Err.Number = 13 Then
    MsgBox "Conteudo do Campo invalido", vbCritical, "DinnamuS"
    DescNota = 0
    DescNotaPed.SetFocus
    DescNotaPed.SelLength = Len(DescNota)
Else
    MsgBox Err.Description & " - " & Err.Number
End If
Resume Next
End Sub


Private Sub estorno_Click()
On Error GoTo eorirk
        vCodPed = ""
        nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota.")
        If Len(nRet) > 0 Then
            vCodPed = Trim(nRet)
        Else
            ConsultaOrc.opcao.Text = "PR"
            ConsultaOrc.Show 1
        End If
        
        If Len(vCodPed) > 0 Then
            nRet = Val(vCodPed)
            datPrimaryRs.RecordSource = "select * from dadosped where codigo=" & Val(nRet) & " and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryRs.Refresh
            If datPrimaryRs.Recordset.RecordCount > 0 Then
                data1.RecordSource = "select * from itensPEd where codigo=" & Val(nRet) & " order by IDUNICO"
                data1.Refresh
                            
                data7.RecordSource = "select * from parcPEd where codigo=" & Val(nRet) & "  ORDER BY IDUNICO"
                data7.Refresh
                          
                data5.RecordSource = "select * from pagtoPEd where codigo=" & Val(nRet) & "  ORDER BY IDUNICO"
                data5.Refresh
                 
                Carrega_Dados_Nota
                
                cRet = InputBox("Digite o motivo do Cancelamento da Venda " & vbCr & vbLf & "Nota Extornada não podera ser recuperada OK", "Cancelamento de Venda")
                
                If MsgBox("Confirma a estorno do da Compra  Nº " & nRet & " ?", vbYesNo + vbInformation, "Estorno de Compra") = vbYes Then
                   If Not Pedido_Registrar_ValidarMovimentacaoExtornoCompra() Then
                       MsgBox "A Movimentação destinada para o CANCELAMENTO DO Registro de Compra de mercadoria" & vbCrLf & _
                       " < < NÃO ESTÁ CORRETAMENTE CONFIGURADA > >" & vbCrLf & vbCrLf & _
                       "O Correto é:  Código [4] - Descrição [Ajuste de Saida] - Tipo [S]" & vbCrLf & vbCrLf & _
                       cMensagemProcedimentoNaoConcluido, vbInformation, "Problemas com o CANCELAMENTO DO Registro da Compra"
                       LimparCamposPedidoCompras
                       Exit Sub
                    End If
                    Dim bRetornoAcao As Boolean
                    If Not AbrirConexaoUniversal() Then Exit Sub

                    bRetornoAcao = Pedido_Registra_ExtornarPedido_Acao(CDbl(nRet), data1.Recordset, Form1.lojaAtual.Recordset!codigo, dcFilial.BoundText)
                    If FechaConexaoUniversal(bRetornoAcao) Then
                       nRet = Auditar("COMPRA DE MERCADORIA", "EXTORNOU A NOTA Nº " & txtFields(0) & " no valor de " & datPrimaryRs.Recordset!valor & " -DATA " & MaskEdBox1)
                    End If
                    If bRetornoAcao Then
                        MsgBox "O EXTORNO DO DOCUMENTO SELECIONADO REALIZADO COM SUCESSO ", vbInformation, "Confirmação de Extorno"
                    Else
                        MsgBox "Não foi possível estornar o documento" & vbCrLf & cMensagemContateOSuporte, vbInformation, "Confirmação de Extorno"
                    End If
                    LimparCamposPedidoCompras
                   
                Else
                   Bloqueia_Tudo False
                   LiberarBotoesChaves
                   LimparCamposPedidoCompras
                End If
                
            End If
         End If
   

   
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Exibir_Click()
On Error GoTo eorirk
    vCodPed = ""
    If Exibir.Caption = "E&xibir Nota" Then
        If Len(Trim(vCodigoExibir)) <= 0 Then
            nRet = InputBox("Digite o numero da Nota para Exibir.", "Reimprimir Nota.")
            If Len(nRet) > 0 Then
                vCodPed = Trim(nRet)
            Else
                ConsultaOrc.opcao.Text = "PR"
                ConsultaOrc.Show 1
            End If
        Else
            vCodPed = vCodigoExibir
            vCodigoExibir = ""
        End If
        If Len(Trim(vCodPed)) > 0 Then
            Bloqueia_Tudo True
            Exibir.Caption = "&Limpar Tela"
            nRet = Val(vCodPed)
            datPrimaryRs.RecordSource = "select * from dadosped where codigo=" & Val(nRet) & " and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryRs.Refresh
            If datPrimaryRs.Recordset.RecordCount > 0 Then
                data1.RecordSource = "select * from itensPEd where codigo=" & Val(nRet) & " order by IDUNICO"
                data1.Refresh
                           
                data7.RecordSource = "select * from parcPEd where codigo=" & Val(nRet) & "  ORDER BY IDUNICO"
                data7.Refresh
                           
                data5.RecordSource = "select * from pagtoPEd where codigo=" & Val(nRet) & "  ORDER BY IDUNICO"
                data5.Refresh
                 
                Carrega_Dados_Nota
                tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
                tabela.Refresh
                With tabela.Recordset
                     If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                        .MoveFirst
                        txIPI.Text = "0"
                        totalbruto = 0
                        totalmov.Text = "0"
                        mkTotalPedido.Text = "0"
                        While Not .EOF
                            If txIPI.Visible = True Then
                                txIPI.Text = CStr(Val(txIPI.Text) + (Val(!Total) * Round(IIf(IsNull(!ipi) = True, 0, !ipi), 2)) / 100)
                            End If
                            totalbruto = totalbruto + IIf(IsNull(!Total) = True, 0, !Total)
                            mkTotalPedido.Text = CStr(Val(mkTotalPedido) + IIf(IsNull(!totalped) = True, 0, !totalped))
                            vTotalDoPedido = mkTotalPedido.Text
                            
                            totalmov.Text = totalbruto
                            
                            .MoveNext
                        Wend
                        
                        mkTotalPedido.Text = CCur(mkTotalPedido) - CCur(DescNotaPed)
                        totalmov.Text = CCur(totalmov) - CCur(DescNota)
                        mkTotalPedido.Refresh
                     End If
                End With
                With datPrimaryRs.Recordset
                     If IIf(IsNull(!TipoFrete), 0, !TipoFrete) = 0 Then
                        opFreteCIF.Value = True
                     Else
                        opFreteFOB.Value = True
                        If Not IsNull(!CredorFrete) Then
                           dcCredorFrete.BoundText = !CredorFrete
                        Else
                           dcCredorFrete.BoundText = ""
                        End If
                     End If
                End With
                dbgrid1_KeyUp 0, 1
                Bloqueia_Tudo False
            End If
   
        End If
    Else
        LimparCamposPedidoCompras
        Bloqueia_Tudo False
        LiberarBotoesChaves
        
        Exibir.Caption = "E&xibir Nota"
         
    End If
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub fltTipoFormaPagtoFrete_Click()
fltTipoFormaPagtoFrete.Checked = True
fltTipoFormaPagtoFrete.BackColor = &HC0FFFF
fltTipoFormaPagtoNota.Checked = False
fltTipoFormaPagtoNota.BackColor = &H8000000F
AtualizarCamposValoresFormas 1, txtFields(0)
End Sub
Function AtualizarCamposValoresFormas(nTipoRecebimento As Integer, nCodigo As Long) As Boolean
On Error GoTo skdjsk

Dim cCriterio As String
If nTipoRecebimento = 0 Then
        cCriterio = "TipoRecebimento=0"
ElseIf nTipoRecebimento = 0 Then
        cCriterio = "TipoRecebimento=1"
End If



data5.RecordSource = "select * from pagtoped where codigo=" & nCodigo & " and TipoRecebimento=" & nTipoRecebimento
data5.Refresh

data7.RecordSource = "select * from parcped where codigo=" & nCodigo & " and TipoRecebimento=" & nTipoRecebimento
data7.Refresh
RecalculaValorInformado

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function FiltrarRst(adoFiltar As ADODB.Recordset, cFiltro As String) As ADODB.Recordset
On Error GoTo dskdjk


adoFiltar.Filter = adFilterNone

adoFiltar.Filter = cFiltro

Set FiltrarRst = adoFiltar



Exit Function
dskdjk:
MsgBox Err.Description
End Function
Private Sub fltTipoFormaPagtoNota_Click()
fltTipoFormaPagtoNota.Checked = True
fltTipoFormaPagtoNota.BackColor = &HC0FFFF
fltTipoFormaPagtoFrete.Checked = False
fltTipoFormaPagtoFrete.BackColor = &H8000000F
AtualizarCamposValoresFormas 0, IIf(txtFields(0) = "", 0, txtFields(0))

End Sub

Private Sub Form_Unload(Cancel As Integer)
ddaoDinnamus.FechaConexaoUniversal , True
End Sub

Private Sub Gradedeprodutos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdskjk
With tabeladegrades.Recordset
     If .AbsolutePosition > 0 Then
        Set dbgEstoqueFilial.DataSource = ddaoDinnamus.GerarResultSet("select Efl.Estoque, fl.NomeFilial from EstoqueFilial efl inner join Filial fl on fl.CodigoFilial=efl.CodigoFilial and fl.CodigoLoja=efl.CodigoLoja where efl.CodigoProduto=" & !CHAVEUNICA)
     End If
End With
Exit Sub
skdskjk:
MsgBox Err.Description
End Sub

Private Sub grdDataGrid_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub grdDataGrid_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub MaskEdBox3_LostFocus()
On Error GoTo FKDJFKJ



MaskEdBox3.Mask = ""

If Not IsDate(MaskEdBox3) Then
   MaskEdBox3 = Date
End If

Exit Sub
FKDJFKJ:
MsgBox Err.Description
End Sub

Private Sub MaskEdBox5_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
  DBGrid1_KeyPress 27
  Exit Sub
End If
dbgrid1_KeyUp KeyCode, Shift
End Sub

Private Sub MaskEdBox5_LostFocus(Index As Integer)

On Error GoTo dksjdksj


If Index = 0 Then
    If Len(Trim(MaskEdBox5(0))) > 0 Then
        If Not Pedido_Registrar_VerificarNumeroDaNota(datPrimaryRs.Recordset!codigo, MaskEdBox5(0), Form1.lojaAtual.Recordset!codigo, txtFields(2)) Then
           MsgBox "A nota de compra JÁ ESTA REGISTRADA" & vbCrLf & vbCrLf & "Favor Verificar na Opção << Estoque\Módulos de Estoque\Consulta Pedidos >> ", vbInformation
           MaskEdBox5(0) = ""
           MaskEdBox5(0).SetFocus
           Exit Sub
        End If
    End If
End If

If Index = 8 Then
    If Not IsNumeric(MaskEdBox5(Index)) Then
       MsgBox "O VALOR da nota é OBRIGATÓRIO !!!!", vbInformation
       MaskEdBox5(Index) = "0"
       Exit Sub
    End If
End If


Exit Sub
dksjdksj:
MsgBox Err.Description

End Sub

Private Sub mkTotalPedido_GotFocus()
    cmdUpdate.SetFocus
End Sub

Private Sub opFreteCIF_Click()
lblCredorFrete.Enabled = False
dcCredorFrete.Enabled = False
fltTipoFormaPagtoFrete.Visible = False
cmdAddTransp.Enabled = False
fltTipoFormaPagtoNota_Click
dcCredorFrete.BoundText = ""
dbgrid1_KeyUp 0, 0
End Sub

Private Sub opFreteCIF_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   SendKeys "{tab}"
End If
End Sub

Private Sub opFreteFOB_Click()
lblCredorFrete.Enabled = True
dcCredorFrete.Enabled = True
cmdAddTransp.Enabled = True
dbgrid1_KeyUp 0, 0
End Sub

Private Sub opFreteFOB_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub Perdescnotaped_GotFocus()
On Error GoTo sdkjskdj


If tipodocumento = "Pedido" Then
   If CCur(vTotalDoPedido) = 0 Then
      MsgBox "Não existem nenhum item faturado !!!", vbInformation, "Pedido/Compra"
      dbgrid1.SetFocus
   Else
     Perdescnotaped.SelLength = Len(Perdescnota)
   End If
Else
    Perdescnota.SetFocus
End If

Exit Sub

sdkjskdj:
MsgBox Err.Description

End Sub

Private Sub Perdescnotaped_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                    DescNotaPed.SetFocus
                    DescNotaPed.SelLength = Len(DescNotaPed)
            End If
End Sub

Private Sub Perdescnotaped_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Cotação" Then
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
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
End Sub

Private Sub Perdescnotaped_LostFocus()
On Error GoTo FimDesconto
            If Len(vTotalDoPedido) > 0 And Len(Trim(Perdescnotaped)) > 0 Then
                DescNotaPed = Round((CCur(vTotalDoPedido) * CCur(Perdescnotaped)) / 100, 2)
            End If
            Exit Sub
            If tipodocumento = "Pedido" Then
                Perdescnota = Perdescnotaped
            End If
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "Pedido"
   Perdescnota = 0
   Perdescnotaped.SetFocus
   Perdescnotaped.SelLength = Len(Perdescnotaped)
Else
   MsgBox Err.Description
End If
Resume Next
End Sub

Private Sub reimprimir_Click()
On Error GoTo eorirk
        vCodPed = ""
        Dim bConferencia As Boolean
        If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If IsNull(datPrimaryRs.Recordset.Fields("nomemov").Value) Then
                bConferencia = False
            Else
                If datPrimaryRs.Recordset.Fields("nomemov").Value = "CONFERENCIA" Then
                   bConferencia = True
                End If
            End If
        End If
        If Not bConferencia Then
            nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota.")
            If Len(nRet) > 0 Then
                vCodPed = Trim(nRet)
            Else
                ConsultaOrc.opcao.Text = "PR"
                naofaz = "S"
                ConsultaOrc.Show 1
                naofaz = ""
            End If
        Else
            vCodPed = datPrimaryRs.Recordset.Fields("codigo").Value
        End If
        If Len(Trim(vCodPed)) > 0 Then
            AdoConsulta.RecordSource = "SELECT * FROM dadosped WHERE codigo=" & vCodPed
            AdoConsulta.Refresh
            If AdoConsulta.Recordset.RecordCount = 1 Then
                AdoConsulta.Recordset.MoveFirst
                If MsgBox("Deseja Imprimir nota Nº " & AdoConsulta.Recordset!codigo & " ?", vbQuestion + vbYesNo, "Reimpressão DA NOTA") = vbYes Then
                    If AdoConsulta.Recordset!Recebido = "S" Then
                        frmImpressao.vNomeDocumento = "Registrar Compra"
                    Else
                        frmImpressao.vNomeDocumento = "Pedido"
                    End If
                    frmImpressao.vDocImpresso = "PedidoCompra"
                    frmImpressao.vCodigoOrcamento = AdoConsulta.Recordset!codigo
                    naofaz = "S"
                    frmImpressao.Show 1
                    naofaz = ""
                End If
            Else
                MsgBox "Informação digitada não foi encontrada", vbInformation, "DinnamuS"
            End If
        End If
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)

  On Error GoTo skjsdjksd
  
  
     If KeyAscii = 13 Then
        tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE descricao='" & tabelaPrecoAtiva & "' and loja=" & Form1.lojaAtual.Recordset!codigo
        tabeladepreco.Refresh
       
        If tabeladepreco.Recordset.RecordCount = 0 Then
            MsgBox "Tabela de Preco não encontrada. O sistema assumira a tabela PADRÃO como ATIVA"
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!codigo
            tabeladepreco.Refresh
            tabeladepreco.Recordset.MoveFirst
            
            TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
            tabelaPrecoAtiva = tabeladepreco.Recordset!descricao
        Else
            TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
            tabeladepreco.RecordSource = "SELECT * FROM TABELADEPRECO WHERE loja=" & Form1.lojaAtual.Recordset!codigo
            tabeladepreco.Refresh
        End If
        dbgrid1.SetFocus
     End If
        
Exit Sub
skjsdjksd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbcombo1_GotFocus()
On Error GoTo Erro
            'If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            '   If Len(Trim(txtFields(3))) = 0 Then
            '      MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
            '      txtFields(3).SetFocus
            '   End If
            'End If
            dbcombo1.SelStart = 0
            dbcombo1.SelLength = Len(dbcombo1)
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo errobusca
            If KeyAscii = 13 Then
               If dbcombo1 <> "** Consumidor **" And Len(dbcombo1) > 0 Then
                  If data4.Recordset.AbsolutePosition > 0 Then
                     dbgrid1.Refresh
                     dbcombo1 = IIf(IsNull(data4.Recordset!Nome), "", data4.Recordset!Nome)
                     txtFields(2) = data4.Recordset!codigo
                     dbgrid4.Visible = False
                     If tipodocumento = "Registrar Compra" Then
                        MaskEdBox3.SetFocus
                     Else
                        dbgrid1.SetFocus
                        SendKeys "{home}" + "{right}" + "{left}"
                     End If
                  End If
               Else
                  If Len(Trim(dbcombo1)) = 0 Then
                     dbcombo1 = "** Fornecedor **"
                     txtFields(2) = 0
                     
                     dbgrid4.Visible = False
                     If tipodocumento = "Registrar Compra" Then
                        MaskEdBox5(0).SetFocus
                     Else
                        dbgrid1.SetFocus
                        SendKeys "{home}"
                     End If
                     
                  Else
                    If tipodocumento = "Pedido" Then
                       dbgrid1.SetFocus
                       dbgrid1.Col = 0
                       SendKeys "{right}" + "{left}"
                    Else
                       MaskEdBox5(0).SetFocus
                    End If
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
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
If Len(Trim(dbcombo1)) = 1 Then
   data4.Refresh
End If
            If KeyCode > 40 Then
                dbgrid4.Visible = True
                dbcombo1.SetFocus
                data4.RecordSource = "select * from fornecedores where nome like '" & dbcombo1 & "%'  AND LOJA=" & RetornaCodigoLojaMatriz() & "  ORDER BY NOME"
                data4.Refresh
            End If
            If KeyCode = vbKeyDown Then
               dbgrid4.SetFocus
            End If
Exit Sub
errodbcombo1keyup:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(3).SetFocus
            End If
End Sub

Private Sub DBCombo2_LostFocus()
            
            If Len(dbcombo2) > 0 Then
               data2.Recordset.FindFirst ("nome='" & dbcombo2 & "'")
               If data2.Recordset.NoMatch Then
                  MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(1) = data2.Recordset!sigla
               End If
            End If
           
End Sub

Private Sub DBCombo3_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If tipodocumento = "Pedido" Then
                    If data1.Recordset.RecordCount > 0 Then
                        data1.Recordset.MoveFirst
                    End If
                    SendKeys "{left}"
                    txtFields(2).SetFocus
                    txtFields(2).SelLength = Len(txtFields(2))
                Else
                    txtFields(2).SetFocus
                    txtFields(2).SelLength = Len(txtFields(2))
               End If
            End If
End Sub

Private Sub DBCombo3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    If fraFormaPG.Visible = True Then
                        dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
End Sub

Private Sub DBCombo3_LostFocus()
            If Len(dbcombo3) > 0 Then
               data3.Recordset.MoveFirst
               data3.Recordset.Find ("nome='" & dbcombo3 & "'")
               If data3.Recordset.EOF Then
                  MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
               Else
                  txtFields(3) = data3.Recordset!codigo
               End If
            End If
End Sub

Private Sub DBGrid1_Click()
On Error GoTo kjdjkdkj
        'If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
        '    If Len(Trim(txtFields(3))) = 0 Then
        '       MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
        '       txtFields(3).SetFocus
3
      '    End If
        'End If
Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid1_Error(ByVal DataError As Integer, Response As Integer)
On Error GoTo kjdjkdkj
If DataError = 16389 Then
   Response = 0
End If
Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgrid1_GotFocus()
On Error GoTo kjdjkdkj
Dim nPosAtual As Integer
With data1.Recordset
     If IsNumeric(txtFields(0)) Then
        If .RecordCount = 0 Then
           .AddNew
           !idunico = GerarNovoCodigoTabela(data1.ConnectionString, "itensped")
           !codigo = Val(txtFields(0))
           .Update
           .MoveFirst
        Else
           nPosAtual = .AbsolutePosition
           If .AbsolutePosition > 0 Then
               If Len(Trim(MaskEdBox5(2))) > 0 Then
                  .MoveFirst
                  While Not .EOF
                       ' !ICMS = MaskEdBox5(2)
                        .Update
                        .MoveNext
                  Wend
                  data1.Refresh
               End If
               
           End If
        End If
     End If
End With
If nPosAtual > 0 Then
  data1.Recordset.AbsolutePosition = nPosAtual
End If
Exit Sub
kjdjkdkj:
MsgBox Err.Description
Resume Next
End Sub
Sub AtualizaDadosGrid()
On Error GoTo sdjskdjsk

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

Exit Sub

sdjskdjsk:

MsgBox Err.Description
Resume Next
End Sub

Function AtualizaDadosGrid_FormaPagamento() As Boolean
On Error GoTo sdjskdjsk

With data5.Recordset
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

AtualizaDadosGrid_FormaPagamento = True

Exit Function

sdjskdjsk:
MsgBox Err.Description
 
End Function
Sub AtualizaColunasTotais()
On Error GoTo kdjskdj
With data1.Recordset
       If tipodocumento <> "Pedido" Then
          If dbgrid1.Col >= 2 Then
             If .AbsolutePosition + 1 > 0 Then
                
                
                If Not IsNull(!Quantidade) And Not IsNull(!preco) Then
                   data1.Recordset!Total = Round((((data1.Recordset!Quantidade)) * data1.Recordset!preco) - IIf(IsNull(data1.Recordset!descv), 0, data1.Recordset!descv), 2)
                   
                   .Update
                End If
                If Not IsNull(!qtdevolve) And Not IsNull(!precoped) Then
                   data1.Recordset!totalped = Round(((data1.Recordset!qtdevolve)) * data1.Recordset!precoped, 2)
                   .Update
                End If
             End If
           End If
       ElseIf tipodocumento = "Pedido" Then
           If dbgrid1.Col >= 2 Then
               If .AbsolutePosition + 1 > 0 Then
                   If Not IsNull(!qtdevolve) And Not IsNull(!precoped) Then
                         data1.Recordset!totalped = ((data1.Recordset!qtdevolve)) * data1.Recordset!precoped
                         data1.Recordset!Total = Round((data1.Recordset!qtdevolve * data1.Recordset!precoped), 2)
                     .Update
                   End If
               End If
           End If
       End If
   End With
Exit Sub
kdjskdj:
MsgBox Err.Description
Resume Next
End Sub
Sub AtualizaTotaisDoPedido()
On Error GoTo kdjskdjs

tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
tabela.Refresh
mkTotalPedido = 0
vTotalDoPedido = 0
totalmov = 0

With tabela.Recordset
   If tabela.Recordset.AbsolutePosition + 1 > 0 Then
       .MoveFirst
       While Not .EOF
              mkTotalPedido = CStr(Val(mkTotalPedido) + Round(IIf(IsNull(!totalped) = True, 0, !totalped), 2))
              vTotalDoPedido = CCur(mkTotalPedido)
              totalmov = CStr(Val(totalmov) + Round(IIf(IsNull(!Total) = True, 0, !Total), 2))
              .MoveNext
       Wend
       totalbruto = totalmov
       'If Val(txIPI.Text) > 0 Then
       '     totalmov.Text = Val(totalmov) - Val(txIPI.Text)
       'End If
   End If
End With

Exit Sub
kdjskdjs:
MsgBox Err.Description
Resume Next
End Sub
Sub AtualizaValoresIPI()
On Error GoTo dkjskjk

If txIPI.Visible = True Then
   If (dbgrid1.Col = 9) Then
      'Limpa_Descontos
      'Limpa_Forma_Pagamento
      With tabela.Recordset
           If tabela.Recordset.AbsolutePosition + 1 > 0 Then
              .MoveFirst
              While Not .EOF
                       txIPI.Text = CStr(Val(txIPI.Text) + (Val(!Total) * Round(IIf(IsNull(!ipi) = True, 0, !ipi), 2)) / 100)
                       .MoveNext
              Wend
           End If
           
       End With
   End If
End If

Exit Sub
dkjskjk:
MsgBox Err.Description
Resume Next

End Sub
Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo errocampo
Dim nValorDesconto As Currency
Dim nPercDesconto As Currency
Dim nTotalItem As Currency
If KeyAscii = 27 Then
   KeyAscii = 0
   cmdClose_Click
   Exit Sub
End If

If dbgrid1.Col >= 4 And KeyAscii = 13 Then
   'Limpa_Descontos
   'Limpa_Forma_Pagamento
   nPrecoOriginal = data1.Recordset!precooriginal
   nPrecoAtual = data1.Recordset!preco
  
   AtualizaDadosGrid
    
   AtualizaColunasTotais
   
   AtualizaTotaisDoPedido
 
   AtualizaValoresIPI

End If
If KeyAscii = 13 And (dbgrid1.Col = 0) Then
   'Limpa_Descontos
   'Limpa_Forma_Pagamento
   Gradedeprodutos.Caption = ""
   cCodBarra = data1.Recordset!descricao
   AtualizaDadosGrid
              
   If IsNull(data1.Recordset!descricao) Then
      SendKeys "{right}"
      Exit Sub
   End If
   If Len(Trim(data1.Recordset!descricao)) = 0 Then
      SendKeys "{right}"
      Exit Sub
   End If

           If Trim(data1.Recordset!descricao) Like "*#*" And InStr(1, data1.Recordset!descricao, " ") = 0 Then  'And Not Trim(DATA1.Recordset!descricao) Like "*[ABCDEFGHIJKLMNOPQRSTUVXYZ]*" Then
                 ncodproduto = 0
                 tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as PrecoTabelaCompra, itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND loja=" & RetornaCodigoLojaMatriz()
                 tabeladegrades.Refresh
                 If tabeladegrades.Recordset.RecordCount > 0 Then
                    ncodproduto = tabeladegrades.Recordset!codigo
                 Else
                    If tabeladegrades.Recordset.RecordCount = 0 Then
                      tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as PrecoTabelaCompra , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & Val(data1.Recordset!descricao) & "' AND loja=" & RetornaCodigoLojaMatriz()
                      tabeladegrades.Refresh
                        
                       If tabeladegrades.Recordset.RecordCount > 0 Then
                          ncodproduto = tabeladegrades.Recordset!codigo
                       Else
                          If tabeladegrades.Recordset.RecordCount = 0 Then
                             tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as PrecoTabelaCompra , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & data1.Recordset!descricao & "' AND loja=" & RetornaCodigoLojaMatriz()
                             tabeladegrades.Refresh
                             
                             If tabeladegrades.Recordset.RecordCount > 0 Then
                                ncodproduto = tabeladegrades.Recordset!codigo
                             Else
                                If tabeladegrades.Recordset.RecordCount = 0 Then
                                   If Len(Trim(data1.Recordset!descricao)) < 10 Then
                                      data10.RecordSource = "select * from cadproduto where loja=" & RetornaCodigoLojaMatriz() & " and codigo=" & Val(data1.Recordset!descricao) '& "'" ' and loja=" & RetornaCodigoLojaMatriz()
                                      data10.Refresh
                                      With data10.Recordset
                                          If .RecordCount = 0 Then
                                             MsgBox "Produto não Localizado", vbCritical, "Cadastro de Produtos"
                                             data1.Recordset!codprod = 0
                                             data1.Recordset!descricao = ""
                                             data1.Recordset.Update
                                             Exit Sub
                                           End If
                                          If data10.Recordset!bloqueado = True Then
                                             MsgBox "Produto bloqueado", vbInformation, "Produto Bloqueado"
                                             Exit Sub
                                           End If
                                           
                                           tabeladegrades.RecordSource = "select itensgradeproduto.*, itenstabelapreco.precovenda PrecoTabelaCompra from itensgradeproduto INNER JOIN itenstabelapreco on itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto where  itensgradeproduto.codigo=" & data10.Recordset!CHAVEUNICA & "  and itenstabelapreco.codigo=" & TABELAATIVA
                                           tabeladegrades.Refresh
                                           
                                           NumRegSele = 0
                                                                                        
                                           If IIf(IsNull(data10.Recordset!grade), False, data10.Recordset!grade) = True Or _
                                              IIf(IsNull(data10.Recordset!COR), False, data10.Recordset!COR) = True Then
                                                KeyAscii = 0
                                                estoque = "S"
                                                FrameProdutos.Visible = True
                                                DBGRID5.Visible = True
                                                Text1.Visible = True
                                                 
                                                data10.RecordSource = "select * from CadProduto where CODIGO =" & Val(data1.Recordset!descricao) & " and loja=" & RetornaCodigoLojaMatriz() & " order by nome"
                                                data10.Refresh
                                                Gradedeprodutos.Visible = True
                                                Label12.Visible = True
                                                tabelaPrecoAtiva.Visible = True
                                                NumRegSele = 0
                                                Gradedeprodutos.SetFocus
                                                tabeladegrades.RecordSource = "select itensgradeproduto.*, itenstabelapreco.precovenda PrecoTabelaCompra from itensgradeproduto INNER JOIN itenstabelapreco on itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto where itensgradeproduto.codigo=" & Val(chaveidprod) & " and itenstabelapreco.codigo=" & TABELAATIVA
                                                tabeladegrades.Refresh
                                                Exit Sub
                                            End If
                                            
                                           With tabeladegrades.Recordset
                                                 If .RecordCount > 0 Then
                                                    data1.Recordset!codprod = !CHAVEUNICA
                                                    data1.Recordset!descricao = data10.Recordset!Nome
                                                    
                                                    data1.Recordset!codtam = IIf(IsNull(!Tamanho) = True, "", !Tamanho)
                                                    data1.Recordset!codcor = IIf(IsNull(!COR) = True, "", !COR)
                                                    If tipodocumento = "Registrar Compra" Then
                                                       data1.Recordset!Quantidade = 1
                                                       data1.Recordset!preco = RetornaPrecoCompra()
                                                       data1.Recordset!Total = data1.Recordset!preco
                                                    Else
                                                       data1.Recordset!qtdevolve = 1
                                                       data1.Recordset!precoped = RetornaPrecoCompra()
                                                       data1.Recordset!totalped = data1.Recordset!precoped
                                                    End If
                                                    data1.Recordset!Data = Date
                                                    data1.Recordset!loja = Form1.lojaAtual.Recordset!codigo
                                                    
                                                    data1.Recordset!ICMS = IIf(IsNull(data10.Recordset!ICMS), 0, data10.Recordset!ICMS)
                                                    data1.Recordset!cST = CSTPadrao
                                                    data1.Recordset!ipi = 0
                                                    data1.Recordset.Update
                                                    RecalculaValorInformado
                                                    SendKeys "{right}" + "{right}" + "{right}" + "{right}" + "{right}"
                                                    
                                                 End If
                                            End With
                                           Exit Sub
                                         End With
                                      Else
                                          MsgBox "Produto não cadastrado", vbCritical, "DinnamuS - Estoque"
                                          Exit Sub
                                      End If
                                   End If
                                End If
                          Else
                          
                          End If
                        End If
                    End If
                
                 End If
                 
                       cnomecorp = tabeladegrades.Recordset!COR
                       ccodtamp = tabeladegrades.Recordset!Tamanho
                       ncodChaveid = tabeladegrades.Recordset!CHAVEUNICA
                        
                       crefp = tabeladegrades.Recordset!CodBarraInt
                        
                       data10.RecordSource = "select * from cadproduto where loja=" & RetornaCodigoLojaMatriz() & " and chaveunica=" & ncodproduto '& " and and loja=" & RetornaCodigoLojaMatriz()
                       data10.Refresh
                       data10.Recordset.MoveFirst
                       
                       If Not IsNull(data10.Recordset!Unidade) Then
                          nunidadep = data10.Recordset!Unidade
                       End If
            
                  With data1.Recordset
                       .Update
                       !codprod = ncodChaveid
                       !descricao = data10.Recordset!Nome '& " " & IIf(IsNull(cnomecorp), "", cnomecorp) & "  " & IIf(IsNull(ccodtamp), "", ccodtamp)
                       !codcor = ccodcorp
                       !nomecor = cnomecorp
                       !codtam = ccodtamp
                       !cST = CSTPadrao
                       
                       nPrecoVenda = RetornaPrecoCompra
                       
                       If tipodocumento = "Registrar Compra" Then
                          !preco = nPrecoVenda
                          !precooriginal = nPrecoVenda
                          !totalped = nPrecoVendaPed
                          !Total = nPrecoVenda
                          !qtdevolve = 0
                          !Quantidade = 1
                       Else
                          !precoped = nPrecoVenda
                          !precooriginal = nPrecoVenda
                          !totalped = nPrecoVenda
                          !Total = nPrecoVenda
                          !qtdevolve = 1
                          !Quantidade = 0
                       End If
                       
                       
                       !ref = crefp
                       If IsNumeric(MaskEdBox5(2)) Then
                        !ICMS = CCur(MaskEdBox5(2))
                       Else
                        !ICMS = 0
                       End If
                       !ipi = 0
                       
                       !qtdevolve = 0
                       If Not IsNull(cunidadep) Then
                          !Unidade = cunidadep
                       End If
                        
                       data1.Recordset.Update
                       
                       SendKeys "{right}" + "{right}" + "{right}" + IIf(tipodocumento = "Registrar Compra", "{right}", "")
                       
                  End With
           Else
               KeyAscii = 0
               estoque = "S"
               FrameProdutos.Visible = True
               DBGRID5.Visible = True
               dbgEstoqueFilial.Visible = True
               Text1.Visible = True
               Text1 = data1.Recordset!descricao
               data10.RecordSource = "select codigo,chaveunica,nome,loja,unidade from CadProduto where nome like '" & Text1 & "%' and loja=" & RetornaCodigoLojaMatriz() & " order by nome"
               data10.Refresh
               Gradedeprodutos.Visible = True
               Label12.Visible = True
               tabelaPrecoAtiva.Visible = True
               NumRegSele = 0
               Text1.SetFocus
               SendKeys "{end}"
               tabeladegrades.RecordSource = "select itensgradeproduto.*, itenstabelapreco.precovenda PrecoTabelaCompra from itensgradeproduto INNER JOIN itenstabelapreco on itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto where itensgradeproduto.codigo=" & Val(chaveidprod) & " and itenstabelapreco.codigo=" & TABELAATIVA
               tabeladegrades.Refresh
           End If
End If

If KeyAscii = 13 Then
   If dbgrid1.Col > 9 Then
           If IsNull(data1.Recordset!descricao) Then
               SendKeys "{down}"
               SendKeys "{home}"
               Exit Sub
           End If
           If Len(Trim(data1.Recordset!descricao)) = 0 Then
               MsgBox data1.Recordset.RecordCount
               data1.Recordset.Delete
               data1.Recordset.MoveNext
               Exit Sub
           End If
           SendKeys "{home}" + "{down}"
   ElseIf dbgrid1.Col < 4 Then
           
              SendKeys "{right}"
            
   ElseIf dbgrid1.Col > 3 Then
           If Len(Trim(data1.Recordset!descricao)) > 0 Then
              SendKeys "{right}"
           End If
   End If
   If UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCV" Then
          
          If Not IsNull(data1.Recordset!codprod) Then
          nValorDesconto = CCur(dbgrid1.Columns(dbgrid1.Col).Value)
          nTotalItem = Round(data1.Recordset!Quantidade * data1.Recordset!preco, 2)
          nPercDesconto = (nValorDesconto / IIf(nTotalItem = 0, 1, nTotalItem)) * 100
          With data1.Recordset
               !descp = nPercDesconto
               .Update
          End With
          End If
   ElseIf UCase(dbgrid1.Columns(dbgrid1.Col).DataField) = "DESCP" Then
   If Not IsNull(data1.Recordset!codprod) Then
          If IsNull(data1.Recordset!descp) Then
             nPercDesconto = 0
          Else
              nPercDesconto = CCur(dbgrid1.Columns(dbgrid1.Col).Value)
          End If
          nTotalItem = Round(data1.Recordset!Quantidade * data1.Recordset!preco, 2)
          
          nValorDesconto = (nTotalItem * (nPercDesconto / 100))
          
          With data1.Recordset
               !descv = nValorDesconto
               .Update
          End With
          AtualizaColunasTotais
    End If
          
   End If
   
End If


Exit Sub
errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "DinnamuS"
   SendKeys "{0}"
Else
   MsgBox Err.Number & " - " & Err.Description
End If
Resume Next
End Sub
Private Sub AcionarTeclas(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF11 Then
                    Command3_Click
            ElseIf KeyCode = vbKeyF6 Then
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Pedido" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
                   
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Pedido" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                   Command4_Click
            ElseIf KeyCode = vbKeyF10 Then
                   dbcombo1.SetFocus
                   dbcombo1.SelLength = Len(dbcombo1)
            ElseIf KeyCode = vbKeyEscape Then
                   
            End If
Else
   naoletecla = 0
End If
End Sub
Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo
            AcionarTeclas KeyCode, Shift
                    
            tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
            tabela.Refresh
    
            totalmov = 0
            With tabela.Recordset
                mkTotalPedido = "0"
                totalmov = "0"
                txIPI.Text = "0"
                vTotalDoPedido = 0
                 
                If tabela.Recordset.RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          If txIPI.Visible = True Then
                               txIPI.Text = CStr(Val(txIPI.Text) + (Val(IIf(IsNull(!Total) = True, 0, !Total) * Round(IIf(IsNull(!ipi) = True, 0, !ipi), 2)) / 100))
                          End If
                          mkTotalPedido = CStr(Val(mkTotalPedido) + Round(IIf(IsNull(!totalped) = True, 0, !totalped), 2))
                          vTotalDoPedido = CCur(mkTotalPedido)
                          totalmov = CStr(Val(totalmov) + Round(IIf(IsNull(!Total) = True, 0, !Total), 2))
                          .MoveNext
                    Wend
                 End If
                 
                 Dim nValorFrete As Currency
                 Dim nValorSubst As Currency
                 Dim nValorSeguro As Currency
                 Dim nValorOutras As Currency
                 Dim nValorIPI As Currency
                 If opFreteFOB.Value = True Then
                    If IsNumeric(MaskEdBox5(5)) Then nValorFrete = MaskEdBox5(5)
                 End If
                 If IsNumeric(MaskEdBox5(4)) Then nValorSubst = MaskEdBox5(4)
                 If IsNumeric(MaskEdBox5(6)) Then nValorSeguro = MaskEdBox5(6)
                 If IsNumeric(MaskEdBox5(7)) Then nValorOutras = MaskEdBox5(7)
                 If IsNumeric(txIPI) Then nValorIPI = txIPI
                 
                 If IsNumeric(dcCredorFrete.BoundText) Then
                    nValorFrete = 0
                 End If
                 
                 nOutrasDespesas = nValorFrete + nValorSubst + nValorSeguro + nValorOutras + nValorIPI
                 
                 totalbruto = totalmov + nOutrasDespesas
                 totalmov = totalbruto - CCur(IIf(Not IsNumeric(DescNota), 0, DescNota))
                 RecalculaValorInformado
                 
            End With
                         
Exit Sub
errocampo:
If Err.Number = 524 Then
   MsgBox "Conteudo do campo invalido", vbCritical, "DinnamuS"
   SendKeys "{0}"
Else
   MsgBox Err.Number & " - " & Err.Description
End If
Resume Next
End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo errocampo
        data1.Recordset!codigo = txtFields(0)
        data1.Recordset!idunico = GerarNovoCodigoTabela(data1.ConnectionString, "itensped")
        
Exit Sub
errocampo:
MsgBox Err.Number & " - " & Err.Description
Resume Next
End Sub

Private Sub DBGrid2_GotFocus()
On Error GoTo errocampo

 If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
        If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
        End If

Exit Sub
errocampo:
MsgBox Err.Number & " - " & Err.Description
Resume Next
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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


End Sub

 

 
Private Sub DBGrid2_OnAddNew()
 data7.Recordset!codigo = txtFields(0)
End Sub

Private Sub DBGrid3_dblClick()
On Error GoTo errocampo
            If data5.Recordset.AbsolutePosition > 0 Then
               If data5.Recordset!destino = "Cheques Emitidos" Then
                  naofaz = "S"
                  ChequesOrc3.Show 1
                  naofaz = "S"
               End If
            End If
Exit Sub
errocampo:
MsgBox Err.Number & " - " & Err.Description
Resume Next
End Sub
Function InicializaFormaDePagamento(rstPagtoPed As ADODB.Recordset, nLoja As Integer) As FormaDePagamento_Pedido
On Error GoTo sdsjdksk

Dim fpFormaPagPed As New FormaDePagamento_Pedido

With fpFormaPagPed

        .codigo = rstPagtoPed!codigo
        .CodForma = rstPagtoPed!CodForma
        .valor = rstPagtoPed!valor
        .DataFat = rstPagtoPed!DataFat
        .controle = rstPagtoPed!controle
        .loja = nLoja
        .destino = rstPagtoPed!destino
        .VencimentoInicial = rstPagtoPed!VencimentoInicial
        .IntervaloEntreParcela = rstPagtoPed!IntervaloEntreParcela
        .NumeroDeParcelas = rstPagtoPed!NumeroDeParcelas
         
End With

Set InicializaFormaDePagamento = fpFormaPagPed

Exit Function
sdsjdksk:
MsgBox Err.Description

End Function

Private Sub DBGrid3_KeyPress(KeyAscii As Integer)
On Error GoTo msgErroGrades
            

If KeyAscii = 13 Then
   If dbgrid3.Col < 3 Then
      SendKeys "{right}"
   Else
      
      Dim nValorOriginal As Currency
      nValorOriginal = IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
      Dim nPos As Integer
      nPos = data5.Recordset.AbsolutePosition
      
      If Not AtualizaDadosGrid_FormaPagamento() Then
         data5.Refresh
         SendKeys "{END}"
         Exit Sub
      End If
 
      RecalculaValorInformado
 

      If Not PedidoRegistrar_AlterarFormaDePagamento_Conexao(InicializaFormaDePagamento(data5.Recordset, Form1.lojaAtual.Recordset!codigo)) Then
         MsgBox "Não foi possivel efetuar a alteração dos valores das Parcelas", vbInformation
         data5.Recordset!valor = nValorOriginal
         data5.Recordset.Update
         AtualizaDadosGrid_FormaPagamento
         Exit Sub
      Else
          data7.Refresh
      End If
      
   End If
End If
             
              
Exit Sub

msgErroGrades:

If Err.Number = 524 Then
    MsgBox "Conteudo do campo invalido", vbCritical, "Orçamento"
    SendKeys "{0}"
Else
    MsgBox Err.Number & " - " & Err.Description
End If
Resume Next

End Sub

Private Sub DBGrid3_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
Function RecalculaValorInformado()
On Error GoTo dkjsdks

Dim nValorBaseCalculo As Currency

If fltTipoFormaPagtoNota.Checked Then
    If totalmov = "" Then
       nValorBaseCalculo = 0
    Else
      nValorBaseCalculo = CCur(totalmov)
    End If
Else
    nValorBaseCalculo = MaskEdBox5(5)
End If

With data5.Recordset
     If .RecordCount > 0 Then
        Dim nPos As Integer
        If .AbsolutePosition < 0 Then
            .MoveLast
        End If
        nPos = data5.Recordset.AbsolutePosition
        .MoveFirst
        nvlinf = 0
        While Not .EOF
                 nvlinf = nvlinf + !valor
                 .MoveNext
        Wend
        vlinformado = nvlinf
        
        vlAreceber = nValorBaseCalculo - nvlinf
        data5.Recordset.AbsolutePosition = nPos
     Else
        vlinformado = 0
        vlAreceber = nValorBaseCalculo
     End If
End With
Exit Function
dkjsdks:
MsgBox Err.Description
Resume Next
End Function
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
                If data4.Recordset.AbsolutePosition < 0 Then Exit Sub
               If Not IsNull(data4.Recordset!Nome) Then
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "FORNECEDOR BLOQUEADO - " & Trim(data4.Recordset!motivo)

                     txtFields(2) = 0
                     dbcombo1 = "** Fornecedor **"
                     datPrimaryRs.Recordset.Update
                     dbgrid4.Visible = False
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                     dbcombo1 = data4.Recordset!Nome
                     txtFields(2) = data4.Recordset!codigo
                     'MsgBox "TESTE"
                     dbgrid4.Visible = False
                     If tipodocumento = "Pedido" Then
                        dbgrid1.SetFocus
                        SendKeys "{HOME}"
                        SendKeys "{right}" + "{left}"
                     Else
                        MaskEdBox3.SetFocus
                     End If

                  End If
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

Private Sub DBGRID5_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 And saidagrade = 0 Then
    Text1_KeyPress (13)
    Exit Sub
 Else
    saidagrade = 0
 End If
End Sub

Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro
 
 If KeyCode > 40 Or KeyCode = vbKeyBack Then
   
    Text1.SetFocus
    SendKeys "{" & Chr(KeyCode) & "}"
    naoletecla = 0
 End If
 If KeyCode = vbKeyRight Then
    
    If DBGRID5.Col = 2 And tabeladegrades.Recordset.AbsolutePosition > 0 Then
       Gradedeprodutos.SetFocus
    End If
End If
            
 If KeyCode = 27 And saidagrade = 0 Then
     DBGRID5.Visible = False
     Text1.Visible = False
     dbgEstoqueFilial.Visible = False
     Gradedeprodutos.Visible = False
     FrameProdutos.Visible = False
     Label12.Visible = False
     tabelaPrecoAtiva.Visible = False
     dbgrid1.SetFocus
     Exit Sub
 Else
     saidagrade = 0
 End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DescNota_GotFocus()
  If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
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
                  cmdUpdate.SetFocus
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
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If fraFormaPG.Visible = True Then
                        dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Cotação" Then
                   Command8_Click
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
End Sub

Private Sub DescNota_LostFocus()
On Error GoTo FimDesconto
If data1.Recordset.RecordCount > 0 Then
    If Not IsNumeric(DescNota) Then
       MsgBox "Informe um DESCONTO VÁLIDO !!!!", vbInformation, "Pedido/Compra"
       DescNota = "0"
       Exit Sub
    End If
    If Len(totalbruto) = 0 Then
       totalbruto = 0
    Else
       totalbruto = CCur(totalbruto)
    End If
    If Not IsNumeric(DescNota) Then DescNota = 0
    
    If Len(DescNota) > 0 And Len(totalbruto) > 0 Then
       nPercDesconto = Round((100 * CCur(DescNota)) / totalbruto, 2)
       Perdescnota = nPercDesconto
    Else
       Exit Sub
    End If
    
    cPermiteDesconto = "S"
    
    If cPermiteDesconto = "S" Then
       If Round(CDbl(totalbruto), 2) - CCur(DescNota) < CCur(MaskEdBox5(8)) Then
      '   MsgBox "DESCONTO NÃO PERMITIDO !!!" & vbCrLf & vbCrLf & "O TOTAL BRUTO menos o DESCONTO é diferente do Valor da Nota Fiscal", vbInformation, "Pedido/Compra"
      '    Perdescnota = 0
      '    DescNota = 0
       End If
       totalmov = CCur(totalbruto) - CCur(DescNota)
       ExcluirParcelas
    End If
End If
            
            Exit Sub
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "consignacao"
   DescNota = 0
   DescNota.SetFocus
   DescNota.SelLength = Len(DescNota)
Else
   MsgBox Err.Description & " - " & Err.Number
End If
Resume Next
End Sub
Sub ExcluirParcelas()
On Error GoTo sdkjsdksj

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
sdkjsdksj:
MsgBox Err.Description
Resume Next
End Sub
Private Sub FlatBttn1_Click()
naofaz = "S"
CadastroProdutos.Show 1
End Sub

Private Sub Form_Activate()
On Error GoTo ErroBloqueio
 


If vInicioCompra = True Then
            
    vInicioCompra = False
    If naofaz = "S" Then
       naofaz = ""
       Exit Sub
    End If
    
    tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & RetornaCodigoLojaMatriz()
    tabeladepreco.Refresh
    
    If tabeladepreco.Recordset.RecordCount = 0 Then
       MsgBox "Não existe tabela de Preço.", vbCritical
       Unload Me
       Exit Sub
    Else
       tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
       TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
    End If
    
    Bloqueia_Tudo False
    
    If tipodocumento <> "Pedido" Then
       LiberarBotoesChaves
    End If
    
    If VerificarTabelaFilial(ddaoDinnamus) Then
       dcFilial.Enabled = True
       UI_DCFilial
    
    Else
        dcFilial.Enabled = False
    End If
    If Not UI_DCCredorFrete Then Unload Me
    
    If Not UI_DCCentroCusto() Then Unload Me
    
    If Not UI_DCSituacaoDupli() Then Unload Me
    
    Componentes_Pedidos_Compra
    
    If Len(Trim(vCodigoExibir)) > 0 Then
       Exibir_Click
    End If

    
    
End If
Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub
Function PreencheGrid_ItensGenericos(nCodigoPedido As Long) As Boolean
On Error GoTo kdjskjd

Set dbgItemGenerico.DataSource = ddaoDinnamus.Gerar_ResultSet_Editaval("Select * from itensped_generico where " & IIf(nCodigoPedido = 0, "codigo is null", "codigo=" & nCodigoPedido), adOpenStatic, adLockOptimistic)

PreencheGrid_ItensGenericos = True

Exit Function
kdjskjd:
MsgBox Err.Description
End Function
Sub LimparCamposPedidoCompras()
On Error GoTo sdjsk
dcFilial.BoundText = ""
txtFields(0).Text = ""
totalmov.Text = ""
txtFields(3).Text = ""
dbcombo3 = ""
txtFields(2).Text = ""
txOBS.Text = ""
dbcombo1.Text = ""
txIPI.Text = ""
DescNota.Text = ""
Perdescnota.Text = ""
DescNotaPed.Text = ""
Perdescnotaped.Text = ""
totalbruto.Text = ""
vlinformado.Text = ""
vlAreceber.Text = ""
mkTotalPedido.Text = ""
MaskEdBox3.Mask = ""
MaskEdBox3.Text = ""
MaskEdBox4.Text = ""
MaskEdBox4.Mask = ""
MaskEdBox5(0).Text = ""
MaskEdBox5(1).Text = ""
MaskEdBox5(2).Text = ""
MaskEdBox5(3).Text = ""
MaskEdBox5(4).Text = ""
MaskEdBox5(5).Text = ""
MaskEdBox5(6).Text = ""
MaskEdBox5(7).Text = ""
MaskEdBox5(8).Text = ""
dcCredorFrete.BoundText = ""
opFreteCIF.Value = False
opFreteFOB.Value = False
dcCredorFrete.Enabled = False
cmdAddTransp.Enabled = False
lblCredorFrete.Enabled = False
dbgItemGenerico.Visible = False
Exit Sub

sdjsk:
MsgBox Err.Description
Resume Next
End Sub
Sub Componentes_Pedidos_Compra()
On Error GoTo teste


If tipodocumento = "Pedido" Then
    'Label8.Visible = False
    'Cotacao.Visible = False
    Exibir.Enabled = False
    txIPI.Visible = False
    Label17.Visible = False
    DescNota.Enabled = False
    Perdescnota.Enabled = False
'    Label14.Enabled = False
'    Label16.Enabled = False
    
    'fraFormaPG.Visible = False
    
    fraDatasNF.Left = 5880
    fraDatasNF.Top = 400
    fraICMS.Visible = False
    fraDadosNF.Visible = False
    fraOutros.Visible = False
    txtFields(1).Visible = True
    Command88.Visible = False
    'MaskEdBox6.Visible = False
    txtFields(5).Visible = False
    txtFields(4).Visible = True
    dbgrid1.Columns(5).Visible = False
    dbgrid1.Columns(7).Visible = False
    lblLabels(6).Enabled = False
    MaskEdBox4.Enabled = False
    MaskEdBox5(0).Enabled = False
    MaskEdBox5(1).Enabled = False
    MaskEdBox5(1).Visible = False
    lblLabels1(1).Visible = False
    MaskEdBox5(3).Enabled = False
    MaskEdBox5(3).Visible = False
    lblLabels1(4).Visible = False
    MaskEdBox5(5).Enabled = False
    MaskEdBox5(2).Enabled = False
    MaskEdBox5(4).Enabled = False
    MaskEdBox5(6).Enabled = False
    MaskEdBox5(7).Enabled = False

ElseIf tipodocumento = "Registrar Compra" Then
        txtFields(5).Visible = False
        txtFields(4).Visible = True
        txtFields(1).Visible = False
        reimprimir.Visible = True
        estorno.Visible = True
        Exibir.Visible = True
End If


Exit Sub
teste:
MsgBox Err.Description
Resume Next
End Sub
Private Sub cmdAdd_Click()
On Error GoTo ErroBloqueio
vInicioCompra = False
If txtFields(3).Enabled = False Then
    Libera_Tudo
End If
If tipodocumento = "Pedido" Then
    
End If
Bloqueia_Tudo True

LimparCamposPedidoCompras

If Len(Trim(vCodigoExibir)) > 0 Then
    Exibir_Click
    Exit Sub
End If
MaskEdBox5(4) = "0"
MaskEdBox5(5) = "0"
MaskEdBox5(6) = "0"
MaskEdBox5(7) = "0"
MaskEdBox5(8) = "0"
  
With datPrimaryRs.Recordset
  datPrimaryRs.RecordSource = "select * from dadosPEd where codigo=null"
  datPrimaryRs.Refresh
  .AddNew
  !codigo = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "dadosped")
  !VlrTotalnr = 0
  !ICMS = 0
  !vlrDesconto = 0
  !vlricmsub = 0
  !vlFrete = 0
  !vlSeguro = 0
  !vlOut = 0
  !Feito = "N"
  !Data = Date
  !Hora = Str(Time)
  !codmov = "1"
  !loja = Form1.lojaAtual.Recordset!codigo
  !nomemov = "Entrada Por Compra"
  !tipomov = "E"
  !CodCliente = 0
  !cliente = "** Fornecedor **"
  .Update
  txtFields(5) = !codigo
  txtFields(0).Text = !codigo
  .Requery
End With
CSTPadrao = ""
datPrimaryRs.RecordSource = "select * from dadosPEd where codigo=" & Val(txtFields(5)) & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
datPrimaryRs.Refresh

data7.RecordSource = "select * from parcPED where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data7.Refresh

data1.RecordSource = "select * from ItensPEd where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data1.Refresh

PreencheGrid_ItensGenericos (txtFields(0))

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
               
data5.RecordSource = "select * from pagtoPEd where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data5.Refresh

data11.RecordSource = "SELECT * FROM TIPOSDEPAGAMENTOS WHERE LOJA=" & RetornaCodigoLojaMatriz()
data11.Refresh

data3.RecordSource = "SELECT * FROM VENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
data3.Refresh

totalmov = 0
vInicioCompra = False

MaskEdBox1.SetFocus



Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo Erro

With datPrimaryRs.Recordset
    If .RecordCount > 0 And .AbsolutePosition > 0 Then
        nRet = MsgBox("DESEJA EXCLUIR O << " & tipodocumento & " >> ?", vbYesNo + vbInformation, "Operação de Exclusão")
       If nRet = 6 Then
          datPrimaryRs.Refresh
           .Delete
           datPrimaryRs.Refresh
           vInicioCompra = True
           LimparCamposPedidoCompras
           Bloqueia_Tudo False
           LiberarBotoesChaves
       End If
    End If
End With
  
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Function FecharPedido() As Boolean
On Error GoTo skdjskj

Dim bRetorno As Boolean

If Not AbrirConexaoUniversal() Then Exit Function

bRetorno = FecharPedido_Acao()

FechaConexaoUniversal (bRetorno)

FecharPedido = bRetorno

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function FecharPedido_Acao() As Boolean
On Error GoTo skdjskj

Dim cpCompra  As New Compra

Set cpCompra = InicializaCompra("N")

If Not Pedido_GravarPedido(cpCompra) Then Exit Function

FecharPedido_Acao = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function FechaCompra(Optional bConferencia As Boolean) As Boolean
On Error GoTo UpdateErr:
   
Dim nTipo As Integer
Dim nJuros As Currency
Dim nIncidencia As Integer
Dim nValorFormaSaidaCaixa As Currency
Dim ValoresCaixaPedidoCompra As New ValoresCaixa
 
With Form1.lojaAtual.Recordset
     nJuros = IIf(IsNull(!Juros), 0, !Juros)
     nIncidencia = IIf(IsNull(!Incidencia), 0, !Incidencia)
     nTipo = IIf(IsNull(!tipo), 0, !tipo)
End With
If Not bConferencia Then
With data5.Recordset
      
    If .RecordCount = 0 Then Exit Function
    .MoveFirst
    While Not .EOF
              If !destino = "Saida Caixa" Then
                 nValorFormaSaidaCaixa = nValorFormaSaidaCaixa + IIf(IsNull(!valor), 0, !valor)
              End If
              .MoveNext
    Wend
End With
End If
Dim clItenLoteQtInsuficiente As New Collection
Set clItenLoteQtInsuficiente = Pedido_Registrar_VerificarLoteItens(datPrimaryRs.Recordset!codigo)

With clItenLoteQtInsuficiente
     Dim cMensagemItensLote As String
     If .Count > 0 Then
        For i = 1 To clItenLoteQtInsuficiente.Count
            cMensagemItensLote = cMensagemItensLote + clItenLoteQtInsuficiente(i) & vbCrLf
        Next
        MsgBox "O(s) seguinte(s) item(s) esta(ão) sem a quantidade do lote suficiente" & vbCrLf & vbCrLf & cMensagemItensLote, vbInformation, "Controle de Lote"
        Exit Function
     End If
End With
If nValorFormaSaidaCaixa > 0 Then
   
   If Caixa_VerificarSeExisteCaixasAbertos(Form1.lojaAtual.Recordset!codigo) Then
      Set ValoresCaixaPedidoCompra = SelecionaCaixaParaRetirarDinheiro(nValorFormaSaidaCaixa, Form1.lojaAtual.Recordset!codigo)
      If ValoresCaixaPedidoCompra.codigo = 0 Then
         MsgBox "É necessário informar um caixa aberto, e com saldo suficiente, que permita esta retirada", vbInformation, "Pedido/Compra"
         Exit Function
      End If
   Else
      MsgBox "Não existem nenhum caixa que permita esta retirada ", vbInformation, "Pedido/Compra"
      Exit Function
   End If
End If



Dim cpCompra As New Compra
Dim clDuplicasApagarCompra As New clDuplicatasApagar
Dim clChequesEmitidosCompra As New clCheques
Dim clCaixaPedidoCompra As New clCaixa

Set cpCompra = InicializaCompra()
If IsNull(cpCompra) Then Exit Function

data5.RecordSource = "SELECT * FROM PAGTOPED WHERE CODIGO=" & datPrimaryRs.Recordset!codigo
data5.Refresh
data7.RecordSource = "SELECT * FROM PARCPED WHERE CODIGO=" & datPrimaryRs.Recordset!codigo
data7.Refresh
If data5.Recordset.RecordCount > 0 And Not bConferencia Then
data5.Recordset.MoveFirst
While Not data5.Recordset.EOF
         If data5.Recordset!destino = "Contas a Pagar" Then
            data7.Recordset.MoveFirst
            If IsNull(data5.Recordset!CCusto) Then
               MsgBox "É necessário informar um centro de custo para a duplicata", vbExclamation
               Exit Function
            End If
            While Not data7.Recordset.EOF
                  If data7.Recordset!controle = data5.Recordset!controle Then
                     clDuplicasApagarCompra.Add Trim(CStr(datPrimaryRs.Recordset!codigo)) & "-C", _
                          data7.Recordset!Parcela, _
                          IIf(data7.Recordset!TipoRecebimento = 0, txtFields(2), dcCredorFrete.BoundText), _
                          data5.Recordset!CodForma, _
                          data5.Recordset!Forma, _
                          Round(data7.Recordset!valor, 2), _
                          Round(data7.Recordset!valor, 2), _
                          MaskEdBox5(0), _
                          IIf(Not IsDate(MaskEdBox4), "00:00:00", MaskEdBox4), _
                          IIf(Not IsDate(MaskEdBox1), "00:00:00", MaskEdBox1), _
                          data7.Recordset!Data, _
                          data7.Recordset!Data, _
                          nTipo, _
                          nIncidencia, _
                          Form1.lojaAtual.Recordset!codigo, _
                          "N", _
                          IIf(data7.Recordset!TipoRecebimento = 0, dbcombo1, dcCredorFrete), _
                          nJuros, IIf(IsNull(data5.Recordset!CCusto), 0, data5.Recordset!CCusto), IIf(IsNull(data7.Recordset!SituacaoDupl), 0, data7.Recordset!SituacaoDupl)
                   End If
                   data7.Recordset.MoveNext
             Wend
         ElseIf data5.Recordset!destino = "Cheques Emitidos" Then
                ChequesOrc3.datPrimaryRs.RecordSource = "select * from chequespedido where orc='" & txtFields(0) & "' and controle ='" & data5.Recordset!controle & "'"
                ChequesOrc3.datPrimaryRs.Refresh
                data7.Recordset.MoveFirst
                While Not data7.Recordset.EOF
                      If data7.Recordset!controle = data5.Recordset!controle Then
                         clChequesEmitidosCompra.Add Trim(Str(datPrimaryRs.Recordset!codigo)) & "-C", _
                         ChequesOrc3.datPrimaryRs.Recordset!Orc, _
                         ChequesOrc3.datPrimaryRs.Recordset!Parcela, _
                         data7.Recordset!Data, _
                         MaskEdBox1, _
                         Round(data7.Recordset!valor, 2), _
                         IIf(IsNull(ChequesOrc3.datPrimaryRs.Recordset!Banco), "", ChequesOrc3.datPrimaryRs.Recordset!Banco), _
                         IIf(IsNull(ChequesOrc3.datPrimaryRs.Recordset!Conta), "", ChequesOrc3.datPrimaryRs.Recordset!Conta), _
                         IIf(IsNull(ChequesOrc3.datPrimaryRs.Recordset!Agencia1), "", ChequesOrc3.datPrimaryRs.Recordset!Agencia1), _
                         IIf(IsNull(ChequesOrc3.datPrimaryRs.Recordset!NumeroCheque), "", ChequesOrc3.datPrimaryRs.Recordset!NumeroCheque), _
                         "0", _
                         Form1.lojaAtual.Recordset!codigo, _
                         "A DEPOSITAR", _
                         data7.Recordset!Data, _
                         txtFields(2), _
                         IIf(IsNull(ChequesOrc3.datPrimaryRs.Recordset!CPFCliente), "", ChequesOrc3.datPrimaryRs.Recordset!CPFCliente), _
                         dbcombo1
                         ChequesOrc3.datPrimaryRs.Recordset.MoveNext
                     End If
                     data7.Recordset.MoveNext
                Wend
       
                         
         ElseIf data5.Recordset!destino = "Saida Caixa" Then
                data7.Recordset.MoveFirst
                While Not data7.Recordset.EOF
                      If data7.Recordset!Data = Date Then
                         nValor = data7.Recordset!valor
                          
                         clCaixaPedidoCompra.Add ValoresCaixaPedidoCompra.DescricaoConta, _
                              "Saída", _
                             "P", _
                              ValoresCaixaPedidoCompra.Conta, _
                             Form1.lojaAtual.Recordset!codigo, _
                             data7.Recordset!Data, _
                             Round(CCur(nValor), 2), _
                             txtFields(0) & "-C", _
                             ValoresCaixaPedidoCompra.CodOperadorCaixa, _
                             ValoresCaixaPedidoCompra.codigo, _
                             ValoresCaixaPedidoCompra.ControleCx, _
                             "Compra Registrada Conf. NF:" & MaskEdBox5(0) & " - " & dbcombo1
                      End If
                      data7.Recordset.MoveNext
                 Wend
                       
         End If
    
        data5.Recordset.MoveNext
Wend
End If
If Not AbrirConexaoUniversal() Then Exit Function

If Not FechaConexaoUniversal(Pedido_Registrar_FechaPedidoCompra_Acao(cpCompra, data1.Recordset, clDuplicasApagarCompra, clChequesEmitidosCompra, clCaixaPedidoCompra, dcFilial.BoundText)) Then Exit Function

FechaCompra = True
 
Exit Function
UpdateErr:
MsgBox Err.Description

End Function
Function SelecionaCaixaParaRetirarDinheiro(nValorRetirar As Currency, nLoja As Integer) As ValoresCaixa
On Error GoTo sdkjskj
Dim bRetornoAcao As Boolean
Dim clValoresCaixa As New clValoresCaixa

AbrirConexaoUniversal

Set clValoresCaixa = Caixa_ListaValoresDinheiro_Acao(nLoja)

If clValoresCaixa.Count = 0 Then Exit Function
 
TerminaConexao True

Set SelecionaCaixaParaRetirarDinheiro = ExibeCaixas(clValoresCaixa, nValorRetirar)

Exit Function
sdkjskj:
MsgBox Err.Description
Resume Next
End Function
Function ExibeCaixas(clValoresCaixaPedido As clValoresCaixa, nValorRetirar As Currency) As ValoresCaixa
On Error GoTo dksjdksj
 
naofaz = "S"
nCaixaSelecionadoRetirada = 0
ValoresEmCaixa.nValorARetirar = nValorRetirar
Set ValoresEmCaixa.clValoreEmCaixa = clValoresCaixaPedido
ValoresEmCaixa.Show 1

If nCaixaSelecionadoRetirada > 0 Then
   clValoresCaixaPedido(nCaixaSelecionadoRetirada).Conta = cContaCaixaSelecionadaRetirada
   
   clValoresCaixaPedido(nCaixaSelecionadoRetirada).DescricaoConta = cDescContaCaixaSelecionadaRetirada
   Set ExibeCaixas = clValoresCaixaPedido(nCaixaSelecionadoRetirada)
End If


Exit Function
dksjdksj:
MsgBox Err.Description
Resume Next
End Function

Private Sub AtualizaDataDaCompra(ncodproduto As Long, dData As Date)
On Error GoTo akdjaskjd

CADPRODUTO.RecordSource = "select * from cadproduto where chaveunica in (select codigo from itensgradeproduto where chaveunica=" & ncodproduto & " )"
CADPRODUTO.Refresh
With CADPRODUTO.Recordset
     If .RecordCount > 0 Then
         !dataultpreco = dData
         .Update
     End If
End With

Exit Sub
akdjaskjd:
MsgBox Err.Description
Resume Next
End Sub
Function ValidarDadosCompra() As Boolean
On Error GoTo dksjdksjk

If Not IsNumeric(MaskEdBox5(8)) Then 'VALOR NOTA FISCAL
    MsgBox "É necessário informar um VALOR VÁLIDO na NOTA FISCAL" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Round(CCur(totalmov), 2) <> Round(CCur(MaskEdBox5(8)), 2) Then
   MsgBox "Valor informado " & Round(CCur(MaskEdBox5(8)), 2) & " NÃO CONFERE com o VALOR DA NOTA " & Round(CCur(totalmov), 2) & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
   Exit Function
End If
 
If data5.Recordset.RecordCount = 0 Then
    MsgBox "É necessário informar uma FORMA DE PAGAMENTO" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Not IsNumeric(txtFields(2)) Then
    MsgBox "É necessário informar um FORNECEDOR VÁLIDO" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If


If Len(Trim(MaskEdBox5(0))) = 0 Then 'NOTA FISCAL
    MsgBox "É necessário informar uma NOTA FISCAL VÁLIDA" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If


If Len(Trim(MaskEdBox5(5))) > 0 And Not IsNumeric(MaskEdBox5(5)) Then  'FRETE
    MsgBox "É necessário informar um VALOR VÁLIDO para o FRETE" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Len(Trim(MaskEdBox5(2))) > 0 And Not IsNumeric(MaskEdBox5(2)) Then  'ICMS
    MsgBox "É necessário informar um PERCENTUAL VÁLIDO para o ICMS" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Len(Trim(MaskEdBox5(4))) > 0 And Not IsNumeric(MaskEdBox5(4)) Then  'SUBTITUIÇÃO TRIB.
    MsgBox "É necessário informar um VALOR VÁLIDO para o SUBSTITUIÇÃO TRIBUTÁRIA" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Len(Trim(MaskEdBox5(6))) > 0 And Not IsNumeric(MaskEdBox5(6)) Then  'SEGURO
    MsgBox "É necessário informar um VALOR VÁLIDO para o SEGURO" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Len(Trim(MaskEdBox5(7))) > 0 And Not IsNumeric(MaskEdBox5(7)) Then  'OUTRAS DESPESAS
    MsgBox "É necessário informar um VALOR VÁLIDO para OUTRAS DESPESAS" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Len(Trim(DescNota)) > 0 And Not IsNumeric(DescNota) Then    'DESCONTO DA NOTA
    MsgBox "É necessário informar um VALOR VÁLIDO para o DESCONTO da NOTA" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

If Len(Trim(DescNotaPed)) > 0 And Not IsNumeric(DescNotaPed) Then      'DESCONTO DO PEDIDO
    MsgBox "É necessário informar um VALOR VÁLIDO para o DESCONTO do PEDIDO" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
    Exit Function
End If

fltTipoFormaPagtoNota_Click
If Not ValidaTotalParcelasGeradas(0) Then
   MsgBox "A somatoria do VALOR DAS PARCELAS geradas NÃO CONFERE com o TOTAL DA NOTA" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
   Exit Function
End If

If IsNumeric(dcCredorFrete.BoundText) Then
   fltTipoFormaPagtoFrete_Click
   If Not ValidaTotalParcelasGeradas(1) Then
      fltTipoFormaPagtoNota_Click
      MsgBox "A somatoria do VALOR DAS PARCELAS DO PAGAMENTO DO  F R E T E ,   NÃO CONFERE COM O VALOR TOTAL DO CAMPO  F R E T E" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
      Exit Function
   End If
   fltTipoFormaPagtoNota_Click
End If

If Not ValidarDescontoItem() Then
   MsgBox "O cálculo do desconto do item não confere" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
   Exit Function
End If

ValidarDadosCompra = True

Exit Function
dksjdksjk:
MsgBox Err.Description

End Function
Function ValidarDescontoItem() As Boolean
On Error GoTo sdskjdkj
Dim nValorDesconto As Currency
Dim nSubValorTotal As Currency
With data1.Recordset
     If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
         
              nValorDesconto = IIf(IsNull(data1.Recordset!descv), 0, data1.Recordset!descv)
              
              nSubValorTotal = Round(IIf(IsNull(data1.Recordset!Quantidade), 0, data1.Recordset!Quantidade) * IIf(IsNull(data1.Recordset!preco), 0, data1.Recordset!preco), 2)
              
              If nSubValorTotal - nValorDesconto <> !Total Then Exit Function
              
              .MoveNext
              
         Wend
     End If
End With

ValidarDescontoItem = True
Exit Function
sdskjdkj:
MsgBox Err.Description
End Function
Function ValidaTotalParcelasGeradas(nTipoRecebimento As Integer) As Boolean
On Error GoTo dfkjdkj
Dim nTotalNota As Currency
Dim nTotalParcelas As Currency

If nTipoRecebimento = 0 Then
   nTotalNota = CCur(MaskEdBox5(8))
Else
   nTotalNota = CCur(MaskEdBox5(5))
End If
With data7.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 If Not IsNull(!valor) Then
                    nTotalParcelas = nTotalParcelas + !valor
                 End If
                 .MoveNext
        Wend
     End If
End With

If Round(nTotalNota, 2) = Round(nTotalParcelas, 2) Then ValidaTotalParcelasGeradas = True

Exit Function
dfkjdkj:
MsgBox Err.Description
End Function
Function ValidacoesComuns(Optional bConferencia As Boolean) As Boolean
On Error GoTo dksdkjs


'If Len(Trim(txtFields(3).Text)) = 0 Then
'   MsgBox "Informe o nome do Responsável pela digitação. " & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
'   Exit Function
'End If
If dbgItemGenerico.Visible Then
   Dim rstTmp As ADODB.Recordset
   Set rstTmp = dbgItemGenerico.DataSource
   If rstTmp.RecordCount = 0 Then
       MsgBox "O Pedido/Compra não pode ser fechado sem itens" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
       Exit Function
    End If
Else
    If data1.Recordset.RecordCount = 0 Then
       MsgBox "O Pedido/Compra não pode ser fechado sem itens" & vbCrLf & vbCrLf & cMensagemProcedimentoNaoConcluido, vbInformation, "Pedido/Compra"
       Exit Function
    End If
End If

If Not IsNumeric(dcFilial.BoundText) Then
  MsgBox "Informe o LOCAL DO ESTOQUE, para realizar esta operação", vbInformation, "Pedido/Compra"
  Exit Function
End If
If Not bConferencia Then
    With data1.Recordset
         If .RecordCount > 0 Then
            .MoveFirst
            'While Not .EOF
                    'If ddaoDinnamus.GerarResultSet("select 1 from NFE_PROD_SituacaoTributaria where codigo='" & data1.Recordset.Fields("cst").Value & "'").RecordCount = 0 Then
                    '    MsgBox "CST inválido na linha : " & data1.Recordset.AbsolutePosition & " - Produto : " & data1.Recordset.Fields("Descricao").Value, vbExclamation
                    '    Exit Function
             '       'End If
              '      .MoveNext
            'Wend
            '.MoveFirst
         End If
    End With

End If



ValidacoesComuns = True

Exit Function
dksdkjs:
MsgBox Err.Description

End Function
Function InicializaCompra(Optional cRecebido As String) As Compra
On Error GoTo skjsdksj

Dim cpCompra As New Compra
With cpCompra
    .codigo = txtFields(0)
    .Feito = "S"
    .Recebido = IIf(cRecebido = "N", cRecebido, "S")
    .Vendedor = dbcombo3
    .CodVendedor = txtFields(3).Text
    .cliente = dbcombo1
    .CodCliente = txtFields(2).Text
    If txIPI.Visible = True Then
       .ValorIPI = IIf(Len(Trim(txIPI.Text)) > 0, txIPI.Text, 0)
    Else
       .ValorIPI = 0
    End If
    .VlrTotalnr = IIf(Len(Trim(MaskEdBox5(8).Text)) > 0, MaskEdBox5(8).Text, 0)
    .Entrega = IIf(Len(Trim(txOBS.Text)) > 0, txOBS.Text, "")
    .Desconto = IIf(Len(Trim(DescNota.Text)) > 0, DescNota.Text, 0)
    .PercDesc = IIf(Len(Trim(Perdescnota.Text)) > 0, Perdescnota.Text, 0)
    .DescontoPed = IIf(Len(Trim(DescNotaPed.Text)) > 0, DescNotaPed.Text, 0)
    .PercDescPEd = IIf(Len(Trim(Perdescnotaped.Text)) > 0, Perdescnotaped.Text, 0)
    .totalbruto = IIf(Len(Trim(totalbruto.Text)) > 0, totalbruto.Text, 0)
    .DataPrevDevol = IIf(IsDate(MaskEdBox3.Text), IIf(Not IsDate(MaskEdBox3.Text), "00:00:00", MaskEdBox3.Text), 0)
    .DataDevolucao = IIf(Len(Trim(MaskEdBox4.Text)) > 0, IIf(Not IsDate(MaskEdBox4.Text), "00:00:00", MaskEdBox4.Text), 0)
    .nrNota = IIf(Len(Trim(MaskEdBox5(0).Text)) > 0, MaskEdBox5(0).Text, 0)
    .VlrTotalnr = IIf(Len(Trim(MaskEdBox5(1).Text)) > 0, MaskEdBox5(1).Text, 0)
    .ICMS = IIf(Len(Trim(MaskEdBox5(2).Text)) > 0, Val(MaskEdBox5(2).Text), 0)
    .vlrDesconto = IIf(Len(Trim(MaskEdBox5(3).Text)) > 0, Val(MaskEdBox5(3).Text), 0)
    .vlricmsub = IIf(Len(Trim(MaskEdBox5(4).Text)) > 0, Val(MaskEdBox5(4).Text), 0)
    .vlFrete = IIf(Len(Trim(MaskEdBox5(5).Text)) > 0, Val(MaskEdBox5(5).Text), 0)
    .vlSeguro = IIf(Len(Trim(MaskEdBox5(6).Text)) > 0, Val(MaskEdBox5(6).Text), 0)
    .vlOut = IIf(Len(Trim(MaskEdBox5(7).Text)) > 0, Val(MaskEdBox5(7).Text), 0)
    .Filial = dcFilial.BoundText
    .TipoFrete = IIf(opFreteCIF.Value = True, 0, 1)
    If IsNumeric(dcCredorFrete.BoundText) Then
       .CredorFrete = dcCredorFrete.BoundText
    Else
       .CredorFrete = 0
    End If
    .loja = Form1.lojaAtual.Recordset!codigo
    
End With
Set InicializaCompra = cpCompra

Exit Function
skjsdksj:
MsgBox Err.Description

End Function
Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:
  
  
  Dim bLimparParcelaFrete As Boolean
  
  If Not IsNumeric(dcCredorFrete.BoundText) Then
     bLimparParcelaFrete = True
  End If
  
  If Not Pedido_Registrar_LimparItensErradosGrid_Conexao(txtFields(0), bLimparParcelaFrete) Then Exit Sub
  
  data1.Refresh
  
  dbgrid1_KeyUp 13, 1
  
  Dim bConferencia As Boolean
  If IsNull(datPrimaryRs.Recordset.Fields("nomemov").Value) Then
    bConferencia = False
  Else
    If datPrimaryRs.Recordset.Fields("nomemov").Value = "CONFERENCIA" Then
       bConferencia = True
    End If
  End If
  
  
  If Not ValidacoesComuns(bConferencia) Then Exit Sub
  If Not bConferencia Then
      If tipodocumento = "Registrar Compra" Then If Not ValidarDadosCompra Then Exit Sub
  End If
  
  If Not bConferencia Then
    If data5.Recordset.RecordCount = 0 And tipodocumento <> "Pedido" Then
       MsgBox "Especifique a FORMA DE PAGAMENTO desta Nota", vbInformation, "Forma de Pagamento"
       Exit Sub
    End If
  End If
    
  If Not Pedido_Registrar_ValidarMovimentacaoCompra() Then
     MsgBox "A Movimentação destinada para a Registro de Compra de mercadoria" & vbCrLf & _
     " < < NÃO ESTÁ CORRETAMENTE CONFIGURADA > >" & vbCrLf & vbCrLf & _
     "O Correto é:  Código [1] - Descrição [Entrada por Compra] - Tipo [E]" & vbCrLf & vbCrLf & _
     cMensagemProcedimentoNaoConcluido, vbInformation, "Problemas com o Registro da Compra"
     Exit Sub
  End If
  If tipodocumento = "Pedido" Then
     If FecharPedido() Then
        nRet = Auditar("PEDIDO DE COMPRA", "INCLUIU PEDIDO DE COMPRA Nº " & txtFields(0) & " - DATA " & MaskEdBox1 & " - VALOR " & Trim(totalmov))
     Else
        MsgBox "Não foi possível fechar o pedido", vbInformation, "Pedido Venda"
        Exit Sub
     End If
  Else
    If FechaCompra(bConferencia) Then
       If tipodocumento = "Registrar Compra" Then
          nRet = Auditar("REGISTRAR COMPRA", "INCLUI NOTA DE COMPRA Nº " & txtFields(0) & "-DATA " & MaskEdBox1 & "-VALOR " & Trim(totalmov))
       Else
          nRet = Auditar("PEDIDO DE COMPRA", "INCLUIU PEDIDO DE COMPRA Nº " & txtFields(0) & "-DATA " & MaskEdBox1 & "-VALOR " & Trim(totalmov))
       End If
    Else
        fltTipoFormaPagtoNota_Click
        MsgBox "Operação não realizada. Tente novamente", vbInformation, "Pedido/Compra"
        Exit Sub
    End If
  End If
  
  nRet = MsgBox("Deseja Imprimir " & tipodocumento & " ?", vbYesNo, "Pedido de Compra")
  If nRet = 6 Then
      nRet = ImprimeOrcamentoModoTexto(1)
  End If
  Bloqueia_Tudo False
  LiberarBotoesChaves
  LimparCamposPedidoCompras
  
Exit Sub
UpdateErr:
MsgBox Err.Description

End Sub
Function LiberarBotoesChaves()
On Error Resume Next
If tipodocumento <> "Pedido" Then
    Exibir.Enabled = True
    estorno.Enabled = True
    reimprimir.Enabled = True
End If
End Function

Private Sub cmdClose_Click()
On Error GoTo sakjdsjk
Dim cStatus, T As String

Debug.Print Me.Enabled

  If MsgBox("DESEJA ENCERRAR O MODULO << " & UCase(tipodocumento) & ">> ?", vbYesNo + vbInformation, "Pedido/Compra") = vbYes Then
     Unload Me
  End If
  
Exit Sub
sakjdsjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
On Error GoTo skdjskdj

If tipodocumento = "Pedido" Then
    nRet = VerificaAcesso("Pedido")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
ElseIf tipodocumento = "Registrar Compra" Then
    nRet = VerificaAcesso("Registrar Compra")
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
End If

GeraPrimeiro = 0
vInicioCompra = True

If IsNull(Form1.lojaAtual.Recordset!PrecoRegistrarCompra) Then
   nTipoPreco = 0
Else
   nTipoPreco = Form1.lojaAtual.Recordset!PrecoRegistrarCompra
End If

ddaoDinnamus.AbrirConexaoUniversal True

Exit Sub

skdjskdj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then
       Text1_KeyPress (13)
 End If
End Sub

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = 27 Then
     DBGRID5.Visible = False
     Text1.Visible = False
     dbgEstoqueFilial.Visible = False
     Gradedeprodutos.Visible = False
     FrameProdutos.Visible = False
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
Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ssj
If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If
If KeyCode = 13 Then
    Me.KeyPreview = False
    If IsNull(data11.Recordset!destino) Then
       MsgBox "A forma de pagamento de não possui um DESTINO DEFINIDO. Corrija o problema e tente novamente", vbInformation
       Exit Sub
    Else
       If Len(Trim(data11.Recordset!destino)) = 0 Then
          MsgBox "A forma de pagamento de não possui um DESTINO DEFINIDO. Corrija o problema e tente novamente", vbInformation
          Exit Sub
       End If
    End If
    Dim nTotalavista As Currency
    Dim fpgForma As New FormaDePagamento_Pedido
    Dim cUtilizaGeradorParcelas As String
    Dim nValorForma As Currency
    
    nTotalavista = 0
    If data5.Recordset.RecordCount > 0 Then
        data5.Recordset.MoveFirst
        While Not data5.Recordset.EOF
            nTotalavista = nTotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
            data5.Recordset.MoveNext
        Wend
    Else
        Limpa_Forma_Pagamento
    End If
    cUtilizaGeradorParcelas = IIf(IsNull(data11.Recordset!utilizacheque), "S", data11.Recordset!utilizacheque)
    nParcelasAReceber = 0
    Dim nQtParcelasAutomatica As Integer
    
    nQtParcelasAutomatica = IIf(IsNull(data11.Recordset!Juros), 1, data11.Recordset!Juros)
    
    'If cUtilizaGeradorParcelas = "N" Then
       naofaz = "S"
       vInicioCompra = False
       DetalheForma.nDiasIntervalo = data11.Recordset!intervalo
       DetalheForma.vTipoPagamento = data11.Recordset!destino
       DetalheForma.nQTParcelaAuto = nQtParcelasAutomatica
       DetalheForma.vFormulario = "PedidoRegistrar"
       DetalheForma.Show 1
       If nParcelasAReceber = 0 Then Exit Sub
    'End If
       
    
     
    cControle = Mid(Time, 7, 2)
    nValorForma = IIf(fltTipoFormaPagtoNota.Checked, CCur(totalmov), CCur(MaskEdBox5(5))) - nTotalavista
    With fpgForma
        .codigo = txtFields(0)
        .CodForma = data11.Recordset!codigo
        .Forma = data11.Recordset!GrupoForma
        .GrupoForma = data11.Recordset!descricao
        .valor = nValorForma
        .DataFat = MaskEdBox1
        .destino = IIf(IsNull(data11.Recordset!destino), "", data11.Recordset!destino)
        .Cartao = IIf(IsNull(data11.Recordset!Cartao), "", data11.Recordset!Cartao)
        .Avista = IIf(IsNull(data11.Recordset!Avista), "", data11.Recordset!Avista)
        .Dias = 0
        .controle = cControle
        .loja = RetornaCodigoLojaMatriz()  'Form1.lojaAtual.Recordset!codigo
        .TipoDoc = IIf(IsNull(data11.Recordset!TipoDoc), "", data11.Recordset!TipoDoc)
        'If cUtilizaGeradorParcelas = "N" Then
           .VencimentoInicial = dPrimeiroVencimento
           .IntervaloEntreParcela = data11.Recordset!intervalo
           .NumeroDeParcelas = nParcelasAReceber
        'End If
        If fltTipoFormaPagtoNota.Checked Then
           .TipoRecebimento = 0
        Else
           .TipoRecebimento = 1
        End If
    End With
    
    
    
    If Not PedidoRegistrar_FormaDePagamento_Conexao(fpgForma) Then
       Exit Sub
    Else
       data5.Refresh
       data7.Refresh
       If fpgForma.destino = "Cheques Emitidos" Then
          naofaz = "S"
          ChequesOrc3.Show 1
          data7.Refresh
       End If
       data5.Recordset.MoveLast
    End If
               
    RecalculaValorInformado
               
    grdDataGrid.Visible = False
    
    codpg.Visible = False
    
    
    dbgrid3.SetFocus
    
    SendKeys "{end}" + "{left}"
    
       
       
    If tipodocumento = "Pedido" Then
       MsgBox "Forma de Pagamento Incluida com sucesso!!", vbInformation
       data5.Recordset.MoveLast
    End If
    
    dbgrid3.SetFocus
    
    SendKeys "{end}" + "{left}"
    
    
    
    
    Exit Sub
ElseIf KeyCode = 27 Then
    grdDataGrid.Visible = False
    dbgrid1.SetFocus
    codpg.Visible = False
    Exit Sub
End If

Exit Sub
ssj:
MsgBox Err.Description
 
End Sub

Private Sub LocalBloqueado_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   cmdClose_Click
End If
End Sub

Private Sub LocalBloqueado_LostFocus()
'LocalBloqueado.SetFocus
End Sub

Private Sub MaskEdBox1_GotFocus()
             
               MaskEdBox1.Mask = "99/99/99"
               MaskEdBox1.SelStart = 0
               MaskEdBox1.SelLength = Len(MaskEdBox1)
          
            
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Not IsDate(MaskEdBox1) Then
                  MsgBox "Informe uma data válida", vbCritical
               Else
                  MaskEdBox2.SetFocus
               End If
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
            If KeyAscii = 13 Then
                dcFilial.SetFocus
            End If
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
    MaskEdBox3.Mask = "99/99/9999"
    MaskEdBox3.SelStart = 0
    MaskEdBox3.SelLength = Len(MaskEdBox3)
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    If tipodocumento = "Pedido" Then
        dbgrid1.SetFocus
        SendKeys "{home}"
    Else
        MaskEdBox4.SetFocus
    End If
    
End If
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
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
End Sub

Private Sub MaskEdBox4_GotFocus()
MaskEdBox4.Mask = "99/99/99"
MaskEdBox4.SelStart = 0
MaskEdBox4.SelLength = Len(MaskEdBox4)
End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   MaskEdBox5(0).SetFocus
End If
End Sub

Private Sub MaskEdBox4_LostFocus()
MaskEdBox4.Mask = ""
'MaskEdBox4.DataField = ""
If Not IsDate(MaskEdBox4) Then MaskEdBox4 = Date
End Sub

Private Sub MaskEdBox5_GotFocus(Index As Integer)
If Index = 1 Or Index = 3 Then
    MaskEdBox5(0).SetFocus
    MaskEdBox5(0).SelLength = Len(MaskEdBox5(0))
Else
    MaskEdBox5(Index).SelStart = 0
    MaskEdBox5(Index).SelLength = Len(MaskEdBox5(Index))
End If
End Sub

Private Sub MaskEdBox5_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo Erro
If Index = 1 Or Index = 2 Then
     
End If
If KeyAscii = 13 Then
    If Index = 1 Or Index = 2 Or Index = 8 Then
       If Len(Trim(MaskEdBox5(Index))) = 0 Or Not IsNumeric(MaskEdBox5(Index)) Then
          MsgBox "Digitação do campo e OBRIGATÓRIA", vbInformation, "Registrar Compras"
          MaskEdBox5(Index) = ""
          Exit Sub
       End If
    End If
      
    If Index = 0 Then
          MaskEdBox5(8).SetFocus
'    ElseIf Index = 1 Then
'        If CCur(MaskEdBox5(1)) = 0 Then
'            MsgBox "O valor da Nota Fiscal não pode ser ZERO", vbCritical, "Registrar Compras"
'            MaskEdBox5(1).SetFocus
'            Exit Sub
'        End If
'        MaskEdBox5(3).SetFocus
    ElseIf Index = 8 Then
            txOBS.SetFocus
        
    ElseIf Index = 2 Then
         
        MaskEdBox5(4).SetFocus
'    ElseIf Index = 3 Then
'        MaskEdBox5(2).SetFocus
    ElseIf Index = 4 Then
        MaskEdBox5(6).SetFocus
    ElseIf Index = 5 Then
          opFreteCIF.SetFocus
    ElseIf Index = 6 Then
        MaskEdBox5(7).SetFocus
    ElseIf Index = 7 Then
        dbgrid1.SetFocus
    Else
        dbgrid1.SetFocus
    End If
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Perdescnota_GotFocus()
            If Len(txtFields(3)) > 0 Then
               If CCur(totalmov) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
               Else
                 Perdescnota.SelLength = Len(Perdescnota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If
            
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
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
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



End Sub

Private Sub Perdescnota_LostFocus()
On Error GoTo FimDesconto
If IsNumeric(Perdescnota) Then

            If Len(Trim(totalbruto)) > 0 And Len(Trim(Perdescnota)) > 0 Then
                DescNota = Round((CCur(totalbruto) * CCur(Perdescnota)) / 100, 2)
            End If
Else
    Perdescnota = "0"
End If
            Exit Sub
            
FimDesconto:
If Err.Number = 13 Then
   MsgBox "Conteudo do Campo invalido", vbCritical, "DinnamUS"
   Perdescnota = 0
   Perdescnota.SetFocus
   Perdescnota.SelLength = Len(Perdescnota)
Else
   MsgBox Err.Description
End If
Resume Next
End Sub
Function RetornaPrecoCompra() As Currency
On Error GoTo kdskjdksjk
Dim nPrecoVenda As Currency
If nTipoPreco = 0 Then
   nPrecoVenda = IIf(IsNull(data10.Recordset!precodecompra), 0, data10.Recordset!precodecompra)
ElseIf nTipoPreco = 1 Then
       nPrecoVenda = IIf(IsNull(data10.Recordset!ultimopreco), 0, data10.Recordset!ultimopreco)
ElseIf nTipoPreco = 2 Then
       If IsNull(tabeladegrades.Recordset!PrecoTabelaCompra) Then
          nPrecoVenda = 0
       Else
          nPrecoVenda = tabeladegrades.Recordset!PrecoTabelaCompra
       End If
End If

RetornaPrecoCompra = nPrecoVenda

Exit Function

kdskjdksjk:
MsgBox Err.Description
Resume Next
End Function
Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo ErroText1Press
If KeyAscii = 27 Then
    
     DBGRID5.Visible = False
     Text1.Visible = False
     Gradedeprodutos.Visible = False
     FrameProdutos.Visible = False
     dbgrid1.SetFocus
     
    Exit Sub
 End If
If KeyAscii = 13 Then
  If tabeladegrades.Recordset.AbsolutePosition = 0 Or tabeladegrades.Recordset.RecordCount = 0 Then
     Exit Sub
  End If
  nQuantEscolhida = InputBox("Informe a quantidade desejada:", tipodocumento, "1")
  If nQuantEscolhida = "" Then
     Exit Sub
  End If
  KeyAscii = 0
  With data1.Recordset
         If NumRegSele > 0 Then
            .AddNew
         Else
            NumRegSele = 1
         End If
         !idunico = GerarNovoCodigoTabela(data1.ConnectionString, "itensped")
         !codigo = txtFields(0)
         !codprod = tabeladegrades.Recordset!CHAVEUNICA
         !nomecor = IIf(IsNull(tabeladegrades.Recordset!COR), "", tabeladegrades.Recordset!COR)
         !codtam = IIf(IsNull(tabeladegrades.Recordset!Tamanho), "", tabeladegrades.Recordset!Tamanho)
         !descricao = data10.Recordset!Nome
         !ICMS = IIf(Len(Trim(MaskEdBox5(2))) = 0, 0, MaskEdBox5(2))
         !cST = CSTPadrao
         !ipi = 0
         
         nPrecoVenda = RetornaPrecoCompra()

         If Len(Trim(nQuantEscolhida)) > 0 Then
            If tipodocumento = "Registrar Compra" Then
              !Quantidade = nQuantEscolhida
            Else
              !qtdevolve = nQuantEscolhida
            End If
         Else
            If tipodocumento = "Registrar Compra" Then
              !Quantidade = 1
            Else
              !qtdevolve = 1
            End If
         End If
         If tipodocumento = "Registrar Compra" Then
            !preco = nPrecoVenda
            !precooriginal = nPrecoVenda
            !totalped = nPrecoVendaPed * IIf(Len(Trim(nQuantEscolhida)) = 0, 0, nQuantEscolhida)
            !Total = nPrecoVenda * IIf(Len(Trim(nQuantEscolhida)) = 0, 0, nQuantEscolhida)
         Else
            !precoped = nPrecoVenda
            !precooriginal = nPrecoVenda
            !totalped = nPrecoVenda * IIf(Len(Trim(nQuantEscolhida)) = 0, 0, nQuantEscolhida)
            !Total = nPrecoVenda * IIf(Len(Trim(nQuantEscolhida)) = 0, 0, nQuantEscolhida)
         End If
         If Not IsNull(data10.Recordset!Unidade) Then
            !Unidade = data10.Recordset!Unidade
         End If
         cCodMerc = ""
         If IsNull(tabeladegrades.Recordset!CodBarraInt) = False Then
            cCodMerc = tabeladegrades.Recordset!CodBarraInt
         End If
         If IsNull(tabeladegrades.Recordset!Referencia) = False Then
            cCodMerc = tabeladegrades.Recordset!Referencia
         End If
         
         !ref = cCodMerc
         .Update
 
         dbgrid1_KeyUp 13, 1
  
        End With
    End If
           ' DBGRID5.Visible = False
           ' Text1.Visible = False
           ' gradedeprodutos.Visible = False
           ' Label12.Visible = False
           ' tabelaPrecoAtiva.Visible = False
           ' dbgrid1.SetFocus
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
               Gradedeprodutos.SetFocus
End If
If KeyCode >= 32 Then
               
               If Len(Text1) > 0 Then
                  
                  data10.RecordSource = "select * from cadproduto where nome like '" & Text1 & "%' and loja=" & RetornaCodigoLojaMatriz() & " order by nome"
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
                    Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
            ElseIf KeyCode = vbKeyF5 Then
                    dbgrid3.SetFocus
            ElseIf KeyCode = vbKeyF7 Then
                   Command8_Click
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
End Sub

Private Sub totalbruto_GotFocus()
    cmdUpdate.SetFocus
End Sub

Private Sub totalmov_Change()
    MaskEdBox5(1) = totalmov
End Sub

Private Sub totalmov_GotFocus()
    cmdUpdate.SetFocus
End Sub

Private Sub txIPI_GotFocus()
    cmdUpdate.SetFocus
End Sub

Private Sub txOBS_GotFocus()
    If txOBS.Enabled Then
    txOBS.SetFocus
    txOBS.SelLength = Len(txOBS)
    End If
End Sub

Private Sub txOBS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        SendKeys "{TAB}"
    End If
End Sub

Private Sub txOBS_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Pedido" Then
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Pedido" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Pedido" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Pedido" Then
                      Command1_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Pedido" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Pedido" Then
                   Cotacao.SetFocus
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Pedido" Then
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

Private Sub txtFields_Change(Index As Integer)
On Error GoTo eororj
        If Index = 0 Then
            If LocalBloqueado = "S" Then
               Exit Sub
            End If
           data1.RecordSource = "select * from itensPEd where codigo=" & Val(txtFields(0)) & " order by IDUNICO"
           data1.Refresh
           
           data7.RecordSource = "select * from parcPEd where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
           data7.Refresh
           
           data5.RecordSource = "select * from pagtoPEd where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
           data5.Refresh
           
           PreencheGrid_ItensGenericos (IIf(txtFields(0) = "", 0, txtFields(0)))
           
           Dim rstTmp As ADODB.Recordset
           Set rstTmp = dbgItemGenerico.DataSource
           With rstTmp
                If .RecordCount > 0 Then
                   chkItemGenerico.Value = 1
                Else
                   chkItemGenerico.Value = 0
                End If
           End With
           

        End If
Exit Sub
eororj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo eorkrk
        If KeyAscii = 13 Then
           If Index = 3 Then
                If tipodocumento <> "Pedido" Then
                   If data1.Recordset.RecordCount > 0 Then
                      data1.Recordset.MoveFirst
                   End If
                End If
                
                If Len(txtFields(3)) > 0 Then
                   If data3.Recordset.AbsolutePosition > 0 Then
                   data3.Recordset.MoveFirst
                   data3.Recordset.Find ("codigo='" & txtFields(3) & "'")
                   If data3.Recordset.EOF Then
                      MsgBox "Responsavel não encontrado(a)", vbInformation, "Pedido/Compra"
                      txtFields(3).SetFocus
                      txtFields(3) = ""
                      dbcombo3.Text = ""
                      txtFields(3).SetFocus
                      
                   Else
                      dbcombo3 = data3.Recordset!Nome
                      txtFields(2).SetFocus
                      txtFields(2).SelStart = 0
                      txtFields(2).SelLength = Len(txtFields(2))
                   End If
                   End If
                End If
               
           ElseIf Index = 2 Then
                  If Trim(txtFields(2)) = "0" Then
                     DescD = 0
                     DescC = 0
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                        If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
                           If Len(txtFields(2)) > 0 And txtFields(2) <> "0" Then
                                data4.RecordSource = "select * from fornecedores where codigo=" & Val(txtFields(2)) & " AND LOJA=" & RetornaCodigoLojaMatriz()
                                data4.Refresh
                                If data4.Recordset.RecordCount = 0 Then
                                   MsgBox "Fornecedor não encontrado(a)", vbInformation, "Pedido/Compra"
                                   dbcombo1 = ""
                                   txtFields(2) = ""
                                   DescD = 0
                                   DescC = 0
                                   dbcombo1.SetFocus
                                   dbcombo1.SelLength = Len(dbcombo1)
                                Else
                                   If data4.Recordset!Bloqueio = True Then
                                      MsgBox "Fornecedor BLOQUEADO - " & Trim(data4.Recordset!motivo)
                                      txtFields(2) = 0
                                      dbcombo1 = "** Fornecedor **"
                                      datPrimaryRs.Recordset.Update
                                   Else
                                       If Not IsNull(data4.Recordset!Nome) Then
                                          dbcombo1 = data4.Recordset!Nome
                                          MaskEdBox3.SetFocus
                                          MaskEdBox3.SelLength = Len(MaskEdBox3)
                                       Else
                                          MsgBox "Informe um fornecedor Valido", vbInformation, "Pedido/Compra"
                                          dbcombo1 = ""
                                          txtFields(2) = ""
                                    
                                       End If
                                   End If
                                End If
                           End If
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
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Pedido" Then
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Pedido" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Pedido" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Pedido" Then
                      Command1_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Pedido" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Pedido" Then
                   Cotacao.SetFocus
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Pedido" Then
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
                   data2.Recordset.FindFirst ("sigla='" & txtFields(1) & "'")
                   If data2.Recordset.NoMatch Then
                      MsgBox "Operador(a) não encontrado(a)", vbCritical, "Orçamento"
                      txtFields(1).SetFocus
                   Else
                      dbcombo2 = data2.Recordset!Nome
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
    
    frmImpressao.vDocImpresso = "PedidoCompra"
    frmImpressao.vNomeDocumento = tipodocumento
    frmImpressao.vCodigoOrcamento = datPrimaryRs.Recordset!codigo
    naofaz = "S"
    frmImpressao.Show 1
    naofaz = ""

Exit Function
eorjkrj:
MsgBox Err.Description & " - " & Err.Number
Resume Next
End Function

Function ImprimeOrcamentoModoTexto2(nCopias As Variant) As Integer
On Error GoTo eorjkrj

         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!Nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
         
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
        
         Printer.Print cNomeEmpresaAtiva
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Compra Registrada Nº " & txtFields(0) & "    " & MaskEdBox1 & "   " & MaskEdBox2
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print txtFields(2) & " - " & dbcombo1
         Printer.CurrentY = Printer.CurrentY + 10
         If dbcombo1 <> "** Consumidor **" Then
            
            
            data4.Recordset.MoveFirst
            data4.Recordset.Find ("codigo='" & txtFields(2) & "'")
            Printer.Print "Endereço: " & data4.Recordset!Endereco
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print "Bairro: " & data4.Recordset!Bairro & "    Cidade: " & data4.Recordset!Cidade & "   FONE:" & data4.Recordset!fone1
         End If
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Vendedor " & txtFields(3) & "  " & dbcombo3
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Ref.  Descrição                       Qt.     Preco         Total"
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         data1.Recordset.MoveFirst
         nTotalItens = 0
         While Not data1.Recordset.EOF
               
               Printer.CurrentX = 1
                If Not IsNull(data1.Recordset!Unidade) Then
                  Printer.Print Left(data1.Recordset!descricao, 37) & "-" & Left(data1.Recordset!Unidade, 2)
               Else

                 Printer.Print Left(data1.Recordset!descricao, 40)
               End If
               
               Printer.CurrentY = Printer.CurrentY + 10
               
               Printer.CurrentX = 1
               
               nLinhaAtual = Printer.CurrentY
                  Printer.Print data1.Recordset!ref
               
                              
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 1500
               Printer.Print data1.Recordset!Quantidade
               
               nTotalItens = nTotalItens + data1.Recordset!Quantidade
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 2500
               Printer.Print Format(data1.Recordset!preco, "#,###.00")
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 3500
               Printer.Print Format(data1.Recordset!Total, "#,###.00")
               
               data1.Recordset.MoveNext
               Printer.CurrentY = Printer.CurrentY + 10
         Wend
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "             TOTAL BRUTO R$ " & Format(totalbruto, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "                DESCONTO R$ " & Format(DescNota, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "              TOTAL LIQ. R$ " & Format(totalmov, "##,###.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "             TOTAL DE ITENS " & nTotalItens
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------"
         
         
         Printer.CurrentY = Printer.CurrentY + 10
         
         If tipodocumento = "Registrar Compra" Then
         Printer.Print "Forma de Pagamento"
         Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         With data5.Recordset
              .MoveFirst
              While Not data5.Recordset.EOF
                   Printer.Print !CodForma & "-" & !Forma & "   " & IIf(!Dias > 0, !Dias, " ") & "   R$ " & Format(!valor, "#,###.00")
                   .MoveNext
                   Printer.CurrentY = Printer.CurrentY + 10
              Wend
         End With
         Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "-------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         
               
         With data7.Recordset
              .MoveLast
              If .RecordCount >= 1 And !Data <> Date Then
                 .MoveFirst
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "Detalhes do Pagamento"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "-------------------------------------------------------------------------------------------------"
                 
                 While Not .EOF
                       Printer.CurrentY = Printer.CurrentY + 10
                       Printer.Print !Parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
                      .MoveNext
                 Wend
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print ""
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "-------------------------------------------------------------------------------------------------"
                 Printer.CurrentY = Printer.CurrentY + 10
                 Printer.Print "           ASSINATURA DO CLIENTE        "
              End If
         End With
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "-------------------------------------------------------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         
         If IsNull(datPrimaryRs.Recordset!Entrega) = False Then
            Printer.Print "End. de Entrega"
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print datPrimaryRs.Recordset!Entrega
            Printer.CurrentY = Printer.CurrentY + 10
         End If
         End If
         Printer.Print "-------------------------------------------------------------------------------------------------"
         Printer.Print Chr(14) & "GRATO. VOLTE SEMPRE !" & Chr(18)
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "O ATENDIMENTO QUE CONQUISTA"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "---------------------------------EM VALOR FISCAL -------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.EndDoc
         
         Exit Function
eorjkrj:
         MsgBox Err.Description
         
         
         
End Function
Function imprimeBuleto(Vencimento As Date, valor As Currency, cliente As String)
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
               !Vencimento = Vencimento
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


Private Sub MaskEdBox6_GotFocus()
MaskEdBox6.SelStart = 0
MaskEdBox6.SelLength = Len(MaskEdBox6)
MaskEdBox6.Mask = "99/99/99"
End Sub

Private Sub MaskEdBox6_KeyPress(KeyAscii As Integer)
On Error GoTo sksjskd

If KeyAscii = 13 Then
   If data7.Recordset.AbsolutePosition > 0 Then
      data7.Recordset.MoveNext
      MaskEdBox6.SelStart = 0
      MaskEdBox6.SelLength = Len(MaskEdBox6)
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

Private Sub MaskEdBox6_KeyUp(KeyCode As Integer, Shift As Integer)
If naoletecla = 0 Then
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF6 Then
                   If tipodocumento <> "Pedido" Then
                      Perdescnotaped.SetFocus
                      Perdescnotaped.SelLength = Len(Perdescnotaped)
                    End If
            ElseIf KeyCode = vbKeyF5 Then
                    If tipodocumento <> "Pedido" Then
                    dbgrid3.SetFocus
                    End If
            ElseIf KeyCode = vbKeyF7 Then
                   If tipodocumento <> "Pedido" Then
                   Command8_Click
                   End If
            ElseIf KeyCode = vbKeyF8 Then
                   If tipodocumento <> "Pedido" Then
                      Command1_Click
                   End If
            ElseIf KeyCode = vbKeyF9 Then
                If tipodocumento <> "Pedido" Then
                   Text2.SetFocus
                 End If
            ElseIf KeyCode = vbKeyF12 Then
                    If tipodocumento <> "Pedido" Then
                   Command4_Click
                   End If
            ElseIf KeyCode = vbKeyF10 Then
                   If tipodocumento <> "Pedido" Then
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

Private Sub MaskEdBox6_LostFocus()
    MaskEdBox6.Mask = ""
End Sub
Function UI_DCFilial() As Boolean
On Error GoTo skdjskj

Set dcFilial.RowSource = ddaoDinnamus.GerarResultSet("select codigofilial,nomefilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!codigo)
dcFilial.ListField = "NomeFilial"
dcFilial.BoundColumn = "CodigoFilial"
Exit Function
skdjskj:
MsgBox Err.Description
End Function
'"select * from Apagar_tb_situacao"

Function UI_DCSituacaoDupli() As Boolean
On Error GoTo skjskj


Set dcSituacaoDupl.RowSource = ddaoDinnamus.GerarResultSet("select * from Apagar_tb_situacao")
dcSituacaoDupl.ListField = "Nome"
dcSituacaoDupl.BoundColumn = "Codigo"

UI_DCSituacaoDupli = True

Exit Function
skjskj:
MsgBox Err.Description

End Function

Function UI_DCCentroCusto() As Boolean
On Error GoTo skjskj


Set dcCentroCusto.RowSource = ddaoDinnamus.GerarResultSet("select codigo,nome from apagar_centrodecusto where loja=" & RetornaCodigoLojaMatriz() & "  order by nome")
dcCentroCusto.ListField = "Nome"
dcCentroCusto.BoundColumn = "Codigo"

UI_DCCentroCusto = True

Exit Function
skjskj:
MsgBox Err.Description

End Function

Function UI_DCCredorFrete() As Boolean
On Error GoTo skjskj


Set dcCredorFrete.RowSource = ddaoDinnamus.GerarResultSet("select codigo,nome from fornecedores where TRansportadora=1 and  loja=" & RetornaCodigoLojaMatriz() & "  order by nome")
dcCredorFrete.ListField = "Nome"
dcCredorFrete.BoundColumn = "Codigo"

UI_DCCredorFrete = True

Exit Function
skjskj:
MsgBox Err.Description

End Function
Function PersistirDadosGRidItemGenericos()
On Error GoTo sdjskdjsk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItemGenerico.DataSource

With rstTmp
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

Exit Function

sdjskdjsk:

MsgBox Err.Description
Resume Next

End Function



Function AtualizaCampoTotal(cTabela As String, nCodigoPedido As Long)
On Error GoTo sdjskdjk

tabela.RecordSource = "Select * from " & cTabela & " where codigo=" & nCodigoPedido
tabela.Refresh

totalmov = 0
With tabela.Recordset
    mkTotalPedido = "0"
    totalmov = "0"
    txIPI.Text = "0"
    vTotalDoPedido = 0
     
    If tabela.Recordset.RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
              If txIPI.Visible = True Then
                   txIPI.Text = CStr(Val(txIPI.Text) + (Val(IIf(IsNull(!Total) = True, 0, !Total) * Round(IIf(IsNull(!ipi) = True, 0, !ipi), 2)) / 100))
              End If
              If cTabela <> "itensped_generico" Then
                mkTotalPedido = CStr(Val(mkTotalPedido) + Round(IIf(IsNull(!totalped) = True, 0, !totalped), 2))
                vTotalDoPedido = CCur(mkTotalPedido)
              End If
              totalmov = CStr(Val(totalmov) + Round(IIf(IsNull(!Total) = True, 0, !Total), 2))
              .MoveNext
        Wend
    End If
    Dim nValorFrete As Currency
    Dim nValorSubst As Currency
    Dim nValorSeguro As Currency
    Dim nValorOutras As Currency
    Dim nValorIPI As Currency
    If opFreteFOB.Value = True Then
       If IsNumeric(MaskEdBox5(5)) Then nValorFrete = MaskEdBox5(5)
    End If
    If IsNumeric(MaskEdBox5(4)) Then nValorSubst = MaskEdBox5(4)
    If IsNumeric(MaskEdBox5(6)) Then nValorSeguro = MaskEdBox5(6)
    If IsNumeric(MaskEdBox5(7)) Then nValorOutras = MaskEdBox5(7)
    If IsNumeric(txIPI) Then nValorIPI = txIPI
    
    If IsNumeric(dcCredorFrete.BoundText) Then
       nValorFrete = 0
    End If
    
    nOutrasDespesas = nValorFrete + nValorSubst + nValorSeguro + nValorOutras + nValorIPI
    
    totalbruto = totalmov + nOutrasDespesas
    totalmov = totalbruto - CCur(IIf(Not IsNumeric(DescNota), 0, DescNota))
    RecalculaValorInformado

End With

Exit Function
sdjskdjk:
MsgBox Err.Description
End Function


