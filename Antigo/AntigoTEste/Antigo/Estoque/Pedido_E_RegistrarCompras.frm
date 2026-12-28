VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{48DC3C96-B20F-11D1-A87F-D9394DC38340}#2.4#0"; "FlatBtn2.ocx"
Begin VB.Form PedidoRegistrar 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   5  'Sizable ToolWindow
   ClientHeight    =   8880
   ClientLeft      =   1815
   ClientTop       =   60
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
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton Exibir 
      BackColor       =   &H00E0E0E0&
      Caption         =   "E&xibir Nota"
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
      Left            =   3000
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   104
      Top             =   8535
      Visible         =   0   'False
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
      Left            =   4280
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   103
      Top             =   8535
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
      Left            =   5520
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   102
      Top             =   8535
      Visible         =   0   'False
      Width           =   1270
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":0000
      Height          =   3840
      Left            =   6240
      TabIndex        =   29
      Top             =   4320
      Visible         =   0   'False
      Width           =   5490
      _ExtentX        =   9684
      _ExtentY        =   6773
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
      ColumnCount     =   4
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
         DataField       =   "PrecoTabelaCompra"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "#0.00  "
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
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
         BeginProperty Column00 
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column02 
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1319,811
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
      Left            =   10420
      TabIndex        =   37
      Top             =   4380
      Visible         =   0   'False
      Width           =   1300
   End
   Begin MSDataGridLib.DataGrid grdDataGrid 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":001D
      Height          =   2925
      Left            =   7320
      TabIndex        =   33
      Top             =   4380
      Visible         =   0   'False
      Width           =   4395
      _ExtentX        =   7752
      _ExtentY        =   5159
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
      TabIndex        =   72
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
   Begin MSDataGridLib.DataGrid dbgrid4 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":0032
      Height          =   3345
      Left            =   315
      TabIndex        =   27
      Top             =   1155
      Visible         =   0   'False
      Width           =   5595
      _ExtentX        =   9869
      _ExtentY        =   5900
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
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
      ColumnCount     =   1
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   4995,213
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   360
      Left            =   0
      TabIndex        =   48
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
         Left            =   4080
         Locked          =   -1  'True
         TabIndex        =   56
         Top             =   30
         Width           =   1125
      End
      Begin VB.TextBox Cotacao 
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
         TabIndex        =   49
         Top             =   30
         Width           =   730
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryrs"
         Height          =   330
         Left            =   5745
         TabIndex        =   50
         Top             =   30
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         BackColor       =   0
         ForeColor       =   12648447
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
         Height          =   330
         Left            =   7650
         TabIndex        =   51
         Top             =   30
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         BackColor       =   0
         ForeColor       =   12648447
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
         Left            =   3285
         TabIndex        =   57
         Top             =   60
         Width           =   735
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
         Left            =   5310
         TabIndex        =   55
         Top             =   60
         Width           =   495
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
         TabIndex        =   54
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
         Left            =   240
         TabIndex        =   53
         Top             =   20
         Width           =   3090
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
         TabIndex        =   52
         Top             =   60
         Width           =   1980
      End
   End
   Begin VB.Frame fraDadosPrincipais 
      BackColor       =   &H00C0FFFF&
      Height          =   885
      Left            =   240
      TabIndex        =   45
      Top             =   270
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
         Height          =   270
         Left            =   4170
         MaskColor       =   &H00000000&
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   200
         Width           =   1335
      End
      Begin VB.TextBox txtFields 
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
         Left            =   1710
         TabIndex        =   3
         Top             =   540
         Width           =   660
      End
      Begin VB.TextBox dbcombo1 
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
         Left            =   2400
         TabIndex        =   4
         Top             =   540
         Width           =   3105
      End
      Begin VB.TextBox txtFields 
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
         Left            =   1005
         TabIndex        =   1
         Top             =   192
         Width           =   660
      End
      Begin MSDataListLib.DataCombo dbcombo3 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":0046
         Height          =   285
         Left            =   1680
         TabIndex        =   2
         Top             =   195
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
         Left            =   120
         TabIndex        =   47
         Top             =   577
         Width           =   1365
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
         Left            =   120
         TabIndex        =   46
         Top             =   229
         Width           =   780
      End
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00000000&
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
      Height          =   420
      Left            =   240
      TabIndex        =   23
      Top             =   7755
      Visible         =   0   'False
      Width           =   6045
   End
   Begin DevPowerFlatBttn.FlatBttn FlatBttn1 
      Height          =   255
      Left            =   3600
      TabIndex        =   40
      Top             =   1800
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      AutoSize        =   0   'False
      BorderStyle     =   0
      BackColor       =   0
      Caption         =   "&Novo Produto"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaskColor       =   16777215
      TextColor       =   16777215
      Object.ToolTipText     =   ""
      MousePointer    =   1
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":005A
      Height          =   3435
      Left            =   240
      TabIndex        =   28
      Top             =   4320
      Visible         =   0   'False
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   6059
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
      ColumnCount     =   3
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
            ColumnWidth     =   4094,929
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   599,811
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":006F
      Height          =   2280
      Left            =   240
      TabIndex        =   13
      Top             =   2055
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   4022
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
      ColumnCount     =   12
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
            Type            =   1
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
            Type            =   1
            Format          =   "00.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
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
      BeginProperty Column09 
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
      BeginProperty Column10 
         DataField       =   "TotalPed"
         Caption         =   "Total Ped."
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
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   2610,142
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
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column07 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1065,26
         EndProperty
         BeginProperty Column08 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   659,906
         EndProperty
         BeginProperty Column09 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   540,284
         EndProperty
         BeginProperty Column10 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   929,764
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            ColumnAllowSizing=   0   'False
            ColumnWidth     =   1065,26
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
      Left            =   6795
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8535
      Width           =   1245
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
      TabIndex        =   31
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
      TabIndex        =   24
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
      TabIndex        =   22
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
      TabIndex        =   21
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
      TabIndex        =   20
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
      TabIndex        =   19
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
      TabIndex        =   15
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
      TabIndex        =   14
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
      Left            =   8040
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   16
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
      TabIndex        =   17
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
      TabIndex        =   25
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
      TabIndex        =   26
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
      TabIndex        =   30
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
      TabIndex        =   35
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
   Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
      Bindings        =   "Pedido_E_RegistrarCompras.frx":0083
      Height          =   315
      Left            =   9780
      TabIndex        =   38
      Top             =   1785
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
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
      TabIndex        =   34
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
      TabIndex        =   36
      Top             =   3240
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.TextBox LocalBloqueado 
      Height          =   360
      Left            =   2190
      TabIndex        =   41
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
   Begin VB.TextBox Text3 
      Alignment       =   1  'Right Justify
      Height          =   360
      Left            =   2190
      TabIndex        =   43
      Top             =   3240
      Visible         =   0   'False
      Width           =   1035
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
      Height          =   885
      Left            =   5880
      TabIndex        =   58
      Top             =   270
      Width           =   5850
      Begin VB.TextBox txOBS 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   645
         Left            =   2070
         MaxLength       =   200
         MultiLine       =   -1  'True
         TabIndex        =   105
         Top             =   195
         Width           =   3700
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   0
         Left            =   570
         TabIndex        =   6
         Top             =   195
         Width           =   1095
         _ExtentX        =   1931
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
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   5
         Left            =   1005
         TabIndex        =   7
         Top             =   540
         Width           =   975
         _ExtentX        =   1720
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
         Left            =   1680
         TabIndex        =   106
         Top             =   232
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
         Left            =   90
         TabIndex        =   60
         Top             =   585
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
         TabIndex        =   59
         Top             =   232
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
      Height          =   560
      Left            =   5880
      TabIndex        =   61
      Top             =   1140
      Width           =   2385
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   4
         Left            =   1500
         TabIndex        =   10
         Top             =   210
         Width           =   795
         _ExtentX        =   1402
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
         Index           =   2
         Left            =   301
         TabIndex        =   91
         Top             =   210
         Width           =   580
         _ExtentX        =   1032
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
         Format          =   "#,##0.00;($#,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         TabIndex        =   63
         Top             =   240
         Width           =   135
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
         Left            =   927
         TabIndex        =   62
         Top             =   240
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
      Height          =   555
      Left            =   8310
      TabIndex        =   64
      Top             =   1140
      Width           =   3420
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Index           =   6
         Left            =   720
         TabIndex        =   11
         Top             =   210
         Width           =   930
         _ExtentX        =   1640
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
         Index           =   7
         Left            =   2280
         TabIndex        =   12
         Top             =   210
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
      Begin VB.Label lblLabels1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Outros"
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
         Left            =   1680
         TabIndex        =   66
         Top             =   240
         Width           =   570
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
         Left            =   120
         TabIndex        =   65
         Top             =   240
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
      TabIndex        =   39
      Top             =   4335
      Width           =   1890
   End
   Begin MSMask.MaskEdBox totalmov 
      Height          =   960
      Left            =   7845
      TabIndex        =   71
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
      TabIndex        =   73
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
      TabIndex        =   78
      Top             =   4275
      Width           =   7215
      Begin MSDataGridLib.DataGrid dbgrid3 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":009F
         Height          =   1275
         Left            =   0
         TabIndex        =   81
         Top             =   375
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
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   2865,26
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1019,906
            EndProperty
            BeginProperty Column03 
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton Command2 
         Caption         =   "X"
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
         Left            =   6735
         Style           =   1  'Graphical
         TabIndex        =   83
         Top             =   120
         Width           =   345
      End
      Begin MSMask.MaskEdBox MaskEdBox6 
         DataField       =   "data"
         DataSource      =   "data7"
         Height          =   285
         Left            =   1845
         TabIndex        =   79
         Top             =   1905
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   503
         _Version        =   393216
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSAdodcLib.Adodc data10 
         Height          =   330
         Left            =   2835
         Top             =   795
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
      Begin MSMask.MaskEdBox vlinformado 
         Height          =   300
         Left            =   5910
         TabIndex        =   87
         Top             =   3630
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
      Begin MSMask.MaskEdBox vlAreceber 
         Height          =   300
         Left            =   5910
         TabIndex        =   88
         Top             =   3930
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
      Begin MSDataGridLib.DataGrid dbgrid2 
         Bindings        =   "Pedido_E_RegistrarCompras.frx":00B3
         Height          =   1695
         Left            =   0
         TabIndex        =   80
         Top             =   1905
         Width           =   7095
         _ExtentX        =   12515
         _ExtentY        =   2990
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
               ColumnWidth     =   569,764
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   2505,26
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   2970,142
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton Command5 
         Caption         =   "X"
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
         Left            =   6730
         Style           =   1  'Graphical
         TabIndex        =   82
         Top             =   1620
         Width           =   360
      End
      Begin VB.CommandButton Command8 
         Caption         =   "| F7 | Lista formas de Pgto "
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
         Left            =   0
         TabIndex        =   84
         Top             =   3585
         Width           =   2580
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
         Left            =   4305
         TabIndex        =   90
         Top             =   3960
         Width           =   1620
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
         Left            =   4305
         TabIndex        =   89
         Top             =   3660
         Width           =   1620
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H80000012&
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
         Left            =   0
         TabIndex        =   86
         Top             =   120
         Width           =   7020
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H80000007&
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
         Left            =   0
         TabIndex        =   85
         Top             =   1650
         Width           =   7080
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
      Left            =   250
      TabIndex        =   67
      Top             =   1140
      Width           =   5610
      Begin MSMask.MaskEdBox MaskEdBox3 
         Height          =   285
         Left            =   1005
         TabIndex        =   8
         Top             =   210
         Width           =   1530
         _ExtentX        =   2699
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
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox4 
         Height          =   285
         Left            =   3960
         TabIndex        =   9
         Top             =   210
         Width           =   1530
         _ExtentX        =   2699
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
         TabIndex        =   69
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
         TabIndex        =   68
         Top             =   247
         Width           =   765
      End
   End
   Begin MSMask.MaskEdBox mkTotalPedido 
      Height          =   435
      Left            =   8520
      TabIndex        =   92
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
      TabIndex        =   94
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
      TabIndex        =   97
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
      TabIndex        =   100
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
      TabIndex        =   107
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
      TabIndex        =   108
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
      Left            =   0
      Top             =   0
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
      TabIndex        =   110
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
      TabIndex        =   109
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
      TabIndex        =   101
      Top             =   4920
      Width           =   1635
   End
   Begin VB.Label Label16 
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
      Left            =   10140
      TabIndex        =   99
      Top             =   6345
      Width           =   525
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
      TabIndex        =   98
      Top             =   6345
      Width           =   555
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
      Left            =   10140
      TabIndex        =   96
      Top             =   5790
      Width           =   525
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
      TabIndex        =   95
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
      TabIndex        =   75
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
      TabIndex        =   93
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
      TabIndex        =   77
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
      TabIndex        =   74
      Top             =   4920
      Width           =   1635
   End
   Begin VB.Label Label12 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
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
      Height          =   255
      Left            =   7560
      TabIndex        =   42
      Top             =   1800
      Visible         =   0   'False
      Width           =   2235
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   375
      Left            =   0
      Top             =   8520
      Width           =   11955
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   8955
      Left            =   11760
      Top             =   0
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
      BackColor       =   &H00000000&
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
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   1800
      Width           =   3360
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
      TabIndex        =   76
      Top             =   5505
      Width           =   3195
   End
End
Attribute VB_Name = "PedidoRegistrar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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

Public Sub Bloqueia_Tudo(Exibir As Boolean)
On Error GoTo Erro
    With datPrimaryrs.Recordset
        txtFields(0).Enabled = Exibir
        txtFields(0).Enabled = Exibir
        txtFields(3).Enabled = Exibir
        dbcombo3.Enabled = Exibir
        Command88.Enabled = Exibir
        txOBS.Enabled = Exibir
        Command3.Enabled = Exibir
        txtFields(2).Enabled = Exibir
        dbcombo1.Enabled = Exibir
        totalbruto.Enabled = Exibir
        Perdescnota.Enabled = Exibir
        DescNota.Enabled = Exibir
        Perdescnotaped.Enabled = Exibir
        DescNotaPed.Enabled = Exibir
        txIPI.Enabled = Exibir
        mkTotalPedido.Enabled = Exibir
        totalmov.Enabled = Exibir
        MaskEdBox3.Enabled = Exibir
        MaskEdBox4.Enabled = Exibir
        MaskEdBox5(0).Enabled = Exibir
        MaskEdBox5(1).Enabled = Exibir
        MaskEdBox5(2).Enabled = Exibir
        MaskEdBox5(3).Enabled = Exibir
        MaskEdBox5(4).Enabled = Exibir
        MaskEdBox5(5).Enabled = Exibir
        MaskEdBox5(6).Enabled = Exibir
        MaskEdBox5(7).Enabled = Exibir
        dbgrid1.Enabled = Exibir
        dbgrid3.Enabled = Exibir
        dbgrid2.Enabled = Exibir
        txIPI.Enabled = Exibir
        totalbruto.Enabled = Exibir
        Perdescnotaped.Enabled = Exibir
        Perdescnota.Enabled = Exibir
        DescNotaPed.Enabled = Exibir
        DescNota.Enabled = Exibir
        mkTotalPedido.Enabled = Exibir
        totalmov.Enabled = Exibir
        reimprimir.Enabled = Exibir
        estorno.Enabled = Exibir
        cmdUpdate.Enabled = Exibir
        cmdDelete.Enabled = Exibir
    End With
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Libera_Tudo()
On Error GoTo Erro
    With datPrimaryrs.Recordset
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
    With datPrimaryrs.Recordset
        txtFields(0).Text = ""
        txtFields(0).Text = !codigo
        txtFields(3) = !CODVENDEDOR
        txOBS.Text = IIf(IsNull(!Entrega), "", !Entrega)
        dbcombo3 = !vendedor
        txtFields(2) = !codcliente
        dbcombo1 = !cliente
        Perdescnota = IIf(IsNull(!percdesc), 0, !percdesc)
        DescNota = IIf(IsNull(!DESCONTO), 0, !DESCONTO)
        Perdescnotaped = IIf(IsNull(!percdescped), 0, !percdescped)
        DescNotaPed = IIf(IsNull(!descontoped), 0, !descontoped)
        MaskEdBox3.Text = IIf(IsDate(!dataprevdevol), !dataprevdevol, "")
        MaskEdBox4.Text = IIf(IsDate(!datadevolucao), !datadevolucao, "")
        MaskEdBox5(0).Text = IIf(IsNull(datPrimaryrs.Recordset!nrnota), "", datPrimaryrs.Recordset!nrnota)
        MaskEdBox5(1).Text = IIf(IsNull(datPrimaryrs.Recordset!vlrtotalnr), "0", datPrimaryrs.Recordset!vlrtotalnr)
        MaskEdBox5(2).Text = IIf(IsNull(datPrimaryrs.Recordset!icms), "0", datPrimaryrs.Recordset!icms)
        MaskEdBox5(3).Text = IIf(IsNull(datPrimaryrs.Recordset!vlrdesconto), "0", datPrimaryrs.Recordset!vlrdesconto)
        MaskEdBox5(4).Text = IIf(IsNull(datPrimaryrs.Recordset!vlricmsub), "0", datPrimaryrs.Recordset!vlricmsub)
        MaskEdBox5(5).Text = IIf(IsNull(datPrimaryrs.Recordset!vlfrete), "0", datPrimaryrs.Recordset!vlfrete)
        MaskEdBox5(6).Text = IIf(IsNull(datPrimaryrs.Recordset!vlseguro), "0", datPrimaryrs.Recordset!vlseguro)
        MaskEdBox5(7).Text = IIf(IsNull(datPrimaryrs.Recordset!vlout), "0", datPrimaryrs.Recordset!vlout)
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
        adoConsulta.RecordSource = "select * from chequespedido where orc=" & datPrimaryrs.Recordset!codigo
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount > 0 Then
            adoConsulta.Recordset.MoveFirst
            While Not adoConsulta.Recordset.EOF
                adoConsulta.Recordset.Delete
                adoConsulta.Recordset.MoveNext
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
  datPrimaryrs.Recordset!recebido = "N"
  datPrimaryrs.Recordset!feito = "S"
  datPrimaryrs.Recordset.Update
  datPrimaryrs.Recordset!valor = totalmov
End Function
 
 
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
               tabeladegrades.RecordSource = "select itensgradeproduto.*, itenstabelapreco.precovenda PrecoTabelaCompra from itensgradeproduto INNER JOIN itenstabelapreco on itensgradeproduto.chaveunica=itenstabelapreco.codigoproduto where itensgradeproduto.codigo=" & Val(chaveidprod) & " and itenstabelapreco.codigo=" & TABELAATIVA
               tabeladegrades.Refresh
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
             If data5.Recordset.AbsolutePosition > 0 Then
                With data7.Recordset
                     If data7.Recordset.AbsolutePosition > 0 Then
                     .MoveFirst
                     While Not .EOF
                     If !controle = data5.Recordset!controle Then
                        If data7.Recordset!destino = "Cheques Recebidos" Then
                          ChequesOrc3.datPrimaryrs.RecordSource = "select * from chequesorcamento where orc='" & txtFields(0) & "'"
                          ChequesOrc3.datPrimaryrs.Refresh
                          If ChequesOrc3.datPrimaryrs.Recordset.RecordCount > 0 Then
                           
                             ChequesOrc3.datPrimaryrs.Recordset.MoveFirst
                             While Not ChequesOrc3.datPrimaryrs.Recordset.EOF
                                   ChequesOrc3.datPrimaryrs.Recordset.Delete
                                   ChequesOrc3.datPrimaryrs.Recordset.MoveNext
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
                  
    With data1.Recordset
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
    End With
    
    Limpa_Descontos
    Limpa_Forma_Pagamento
    tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
    tabela.Refresh
    Limpa_Forma_Pagamento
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
            mkTotalPedido.Text = CCur(mkTotalPedido) - CCur(IIf(DescNotaPed = "", "0", DescNotaPed))
            totalmov.Text = CCur(totalmov) - CCur(IIf(DescNota = "", "0", DescNota))
            mkTotalPedido.Refresh
         End If
    End With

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

Private Sub Command8_Click()
On Error GoTo SKJDJKS
If CCur(totalmov) > 0 Then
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
                  !quantidade = !qtdevolve
                  !preco = !precoped
                  !Total = !quantidade * !preco
                  .Update
                  .MoveNext
            Wend
            .MoveFirst
            data1.Refresh
            Limpa_Descontos
            Limpa_Forma_Pagamento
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
          ConsultaOrc.opcao = "P"
          ConsultaOrc.Show 1
          If Len(Trim(Cotacao)) = 0 Then
             Cotacao.SetFocus
             Exit Sub
          End If
    End If
       datPrimaryrs.RecordSource = "select * from dadosped where codigo=" & Val(Cotacao)
       datPrimaryrs.Refresh
        With datPrimaryrs.Recordset
            If .RecordCount = 0 Then
                MsgBox "Pedido de compra NÃO CADASTRADO !!!!!", vbCritical, "Pedido"
                Cotacao = ""
                Cotacao.SetFocus
                Exit Sub
            ElseIf !recebido = "S" Then
                MsgBox "Este pedido já foi efetivado !!!!!", vbCritical, "Pedido"
                Cotacao = ""
                Cotacao.SetFocus
                Exit Sub
            Else
                Bloqueia_Tudo True
                Carrega_Dados_Nota
                MaskEdBox5(0).SetFocus
            End If
        End With
        tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
        tabela.Refresh
        Limpa_Forma_Pagamento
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
                totalmov.Text = CCur(totalmov) - CCur(DescNota)
                mkTotalPedido.Refresh
             End If
        End With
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

Private Sub DescNota_Change()
    MaskEdBox5(3) = DescNota
End Sub

Private Sub DescNotaPed_GotFocus()
    If Len(txtFields(3)) > 0 Then
        If CCur(vTotalDoPedido) = 0 Then
           MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
           dbgrid1.SetFocus
        Else
          DescNotaPed.SelLength = Len(DescNotaPed)
        End If
    Else
        MsgBox "É necessário informar o nome do vendedor"
        txtFields(3).SetFocus
    End If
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
            
            Limpa_Forma_Pagamento
                            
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
       
        nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota.")
        If Len(nRet) > 0 Then
            vCodPed = Trim(nRet)
        Else
            ConsultaOrc.opcao.Text = "PR"
            ConsultaOrc.Show 1
        End If
        
        If Len(vCodPed) > 0 Then
            nRet = Val(vCodPed)
            datPrimaryrs.RecordSource = "select * from dadosped where codigo=" & Val(nRet) & " and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryrs.Refresh
            If datPrimaryrs.Recordset.RecordCount > 0 Then
                data1.RecordSource = "select * from itensPEd where codigo=" & Val(nRet) & " order by IDUNICO"
                data1.Refresh
                            
                data7.RecordSource = "select * from parcPEd where codigo=" & Val(nRet) & "  ORDER BY IDUNICO"
                data7.Refresh
                          
                data5.RecordSource = "select * from pagtoPEd where codigo=" & Val(nRet) & "  ORDER BY IDUNICO"
                data5.Refresh
                 
                Carrega_Dados_Nota
                
                cRet = InputBox("Digite o motivo do Cancelamento da Venda " & vbCr & vbLf & "Nota Extornada não podera ser recuperada OK", "Cancelamento de Venda")
                If MsgBox("Confirma a estorno do Documento Nº " & nRet & " ?", vbYesNo, "Estorno") = vbNo Then
                    cmdAdd_Click
                    Exit Sub
                End If
                  
                nRet = Auditar("COMPRA DE MERCADORIA", "EXTORNOU A NOTA Nº " & txtFields(0) & " no valor de " & datPrimaryrs.Recordset!valor & " -DATA " & MaskEdBox1)
                  
                DadosMov.Refresh
                ItensMoviEstoque.Refresh
                With DadosMov.Recordset
                     .AddNew
                     !codmov = "11"
                     !nomemov = "Saida por Estorno"
                     !tipomov = "S"
                     !Data = Date
                     !valor = totalmov
                     !feito = "S"
                     !Loja = Form1.lojaAtual.Recordset!codigo
                     !codigovenda = Val(txtFields(0))
                     .Update
                     nCodigoMovEstoque = !codigo
                End With
        With data1.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                         nQuantMov = !quantidade
                         nCodProdMov = !codprod
                         nCodprod = !codprod
                         cDescricao = !descricao
                         nQuant = !quantidade
                         nPreco = !preco
                         nTotal = !Total
                         cCodCor = !codcor
                         CCodTam = !codtam
                         cNomeCor = !nomecor
                         cUnidade = !unidade
                         tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodProdMov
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
                                      !codigo = nCodigoMovEstoque
                                      !codprod = nCodprod
                                      !descricao = cDescricao
                                      !codmov = "11"
                                      !nomemov = "Saida por Estorno"
                                      !tipomov = "S"
                                      !Data = Date
                                      !quantidade = nQuant
                                      !preco = nPreco
                                      !Total = nTotal
                                      !codcor = cCodCor
                                      !codtam = CCodTam
                                      !Loja = Form1.lojaAtual.Recordset!codigo
                                      .Update
                                 End With
                              End If
                         End With
                         .MoveNext
               Wend
            End If
        End With
           
           
        DATA8.RecordSource = "select titulo,LOJA from apagar where titulo='" & datPrimaryrs.Recordset!codigo & "' and loja=" & Form1.lojaAtual.Recordset!codigo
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
        'data6.RecordSource = "select codigoorc,LOJA from CAIXA where codigoorc='" & datPrimaryRs.Recordset!codigo & "' and loja=" & Form1.lojaAtual.Recordset!codigo
        'data6.Refresh
        With data6.Recordset
        '      If .RecordCount > 0 Then
        '         .MoveFirst
        '         While Not .EOF
        '                   .Delete
        '                   .MoveNext
        '         Wend
        '      End If
        End With
         
        ChequesOrc3.datPrimaryrs.RecordSource = "select * from chequespedido where orc='" & datPrimaryrs.Recordset!codigo & "'" ' and controle ='" & data5.Recordset!controle & "'"
        ChequesOrc3.datPrimaryrs.Refresh
        With ChequesOrc3.datPrimaryrs.Recordset
              If .RecordCount > 0 Then
                 .MoveFirst
                 While Not .EOF
                           .Delete
                           .MoveNext
                 Wend
              End If
        End With

        datPrimaryrs.Recordset.Delete
    
      Else
          MsgBox "Informação digitada não foi encontrada", vbInformation
      End If
  Else
    MsgBox "Informação digitada não foi encontrada", vbInformation
    Exit Sub
  End If
  cmdAdd_Click

   
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Exibir_Click()
On Error GoTo eorirk
        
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
            datPrimaryrs.RecordSource = "select * from dadosped where codigo=" & Val(nRet) & " and loja=" & Form1.lojaAtual.Recordset!codigo
            datPrimaryrs.Refresh
            If datPrimaryrs.Recordset.RecordCount > 0 Then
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
                Bloqueia_Tudo False
            End If
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation, "DinnamuS"
        End If
    Else
        Bloqueia_Tudo True
        Exibir.Caption = "E&xibir Nota"
        cmdAdd_Click
    End If
Exit Sub
eorirk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub mkTotalPedido_GotFocus()
    cmdUpdate.SetFocus
End Sub

Private Sub Perdescnotaped_GotFocus()
            If Len(txtFields(3)) > 0 Then
               If CCur(totalbruto) = 0 Then
                  MsgBox "Não existem nenhum item faturado !!!", vbCritical, "Orçamento"
                  dbgrid1.SetFocus
               Else
                 Perdescnotaped.SelLength = Len(Perdescnota)
               End If
            Else
               MsgBox "É necessário informar o nome do vendedor"
               txtFields(3).SetFocus
            End If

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
        nRet = InputBox("Digite o numero da Nota para Reimprimir ", "Reimprimir Nota.")
        If Len(nRet) > 0 Then
            vCodPed = Trim(nRet)
        Else
            ConsultaOrc.opcao.Text = "PR"
            naofaz = "S"
            ConsultaOrc.Show 1
            naofaz = ""
        End If
        adoConsulta.RecordSource = "SELECT * FROM dadosped WHERE codigo=" & vCodPed
        adoConsulta.Refresh
        If adoConsulta.Recordset.RecordCount = 1 Then
            adoConsulta.Recordset.MoveFirst
            If MsgBox("Deseja Imprimir nota Nº " & adoConsulta.Recordset!codigo & " ?", vbQuestion + vbYesNo, "Reimpressão DA NOTA") = vbYes Then
                If adoConsulta.Recordset!recebido = "S" Then
                    frmImpressao.vNomeDocumento = "Registrar Compra"
                Else
                    frmImpressao.vNomeDocumento = "Pedido"
                End If
                frmImpressao.vDocImpresso = "PedidoCompra"
                frmImpressao.vCodigoOrcamento = adoConsulta.Recordset!codigo
                naofaz = "S"
                frmImpressao.Show 1
                naofaz = ""
            End If
        Else
            MsgBox "Informação digitada não foi encontrada", vbInformation, "DinnamuS"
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
            If datPrimaryrs.Recordset.AbsolutePosition > 0 Then
               If Len(Trim(txtFields(3))) = 0 Then
                  MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
                  txtFields(3).SetFocus
               End If
            End If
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
               If dbcombo1 <> "** Fornecedor **" And Len(dbcombo1) > 0 Then
                  If data4.Recordset.AbsolutePosition > 0 Then
                     dbgrid1.Refresh
                     dbcombo1 = data4.Recordset!Nome
                     txtFields(2) = data4.Recordset!codigo
                     dbgrid4.Visible = False
                     If tipodocumento = "Registrar Compra" Then
                        MaskEdBox5(0).SetFocus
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
                data4.RecordSource = "select * from fornecedores where nome like '" & dbcombo1 & "%'  AND LOJA=" & Form1.lojaAtual.Recordset!codigo & "  ORDER BY NOME"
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
        If datPrimaryrs.Recordset.AbsolutePosition > 0 Then
            If Len(Trim(txtFields(3))) = 0 Then
               MsgBox "É necessário informa o vendedor", vbCritical, "orçamento"
               txtFields(3).SetFocus
            End If
        End If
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
With data1.Recordset
     If .RecordCount = 0 Then
        .AddNew
        !codigo = Val(txtFields(0))
        .Update
        .MoveFirst
     'Else
       ' If Len(Trim(MaskEdBox5(2))) > 0 Then
       '    .MoveFirst
       '    While Not .EOF
       '          !ICMS = MaskEdBox5(2)
       '          .Update
       '          .MoveNext
      '
         '  Wend
           'data1.Refresh
      '  End If
     End If
End With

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
            If dbgrid1.Col >= 4 And KeyAscii = 13 Then
               Limpa_Descontos
               Limpa_Forma_Pagamento
               nPrecoOriginal = data1.Recordset!precooriginal
               nPrecoAtual = data1.Recordset!preco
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
               
                With data1.Recordset
                    If tipodocumento <> "Pedido" Then
                        If dbgrid1.Col >= 2 Then
                            If .AbsolutePosition + 1 > 0 Then
                                If Not IsNull(!quantidade) And Not IsNull(!preco) Then
                                      data1.Recordset!Total = ((data1.Recordset!quantidade)) * data1.Recordset!preco
                                  .Update
                                End If
                                If Not IsNull(!qtdevolve) And Not IsNull(!precoped) Then
                                      data1.Recordset!totalped = ((data1.Recordset!qtdevolve)) * data1.Recordset!precoped
                                  .Update
                                End If
                            End If
                        End If
                    ElseIf tipodocumento = "Pedido" Then
                        If dbgrid1.Col >= 2 Then
                            If .AbsolutePosition + 1 > 0 Then
                                If Not IsNull(!qtdevolve) And Not IsNull(!precoped) Then
                                      data1.Recordset!totalped = ((data1.Recordset!qtdevolve)) * data1.Recordset!precoped
                                      data1.Recordset!Total = (data1.Recordset!qtdevolve * data1.Recordset!precoped)
                                  .Update
                                End If
                            End If
                        End If
                    End If
                End With
                
              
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
                           totalmov = CStr(Val(totalmov) + IIf(IsNull(!Total) = True, 0, !Total))
                           .MoveNext
                    Wend
                    totalbruto = totalmov
                    'If Val(txIPI.Text) > 0 Then
                    '     totalmov.Text = Val(totalmov) - Val(txIPI.Text)
                    'End If
                End If
             End With
             
             tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
             tabela.Refresh
             
             If txIPI.Visible = True Then
                If KeyAscii = 13 And (dbgrid1.Col = 9) Then
                   Limpa_Descontos
                   Limpa_Forma_Pagamento
                   With tabela.Recordset
                        If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                           .MoveFirst
                           While Not .EOF
                                    txIPI.Text = CStr(Val(txIPI.Text) + (Val(!Total) * Round(IIf(IsNull(!ipi) = True, 0, !ipi), 2)) / 100)
                                    .MoveNext
                           Wend
                        End If
                        'If Val(txIPI.Text) > 0 Then
                        '     totalmov.Text = Val(totalmov) + Val(txIPI.Text)
                        'End If
                    End With
                End If
            End If
            End If
            If KeyAscii = 13 And (dbgrid1.Col = 0) Then
               Limpa_Descontos
               Limpa_Forma_Pagamento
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
                              'SendKeys "{right}"
                              Exit Sub
                           End If
                           If Len(Trim(data1.Recordset!descricao)) = 0 Then
                              'SendKeys "{right}"
                              Exit Sub
                           End If
   
                          If Trim(data1.Recordset!descricao) Like "*#*" And InStr(1, data1.Recordset!descricao, " ") = 0 Then  'And Not Trim(DATA1.Recordset!descricao) Like "*[ABCDEFGHIJKLMNOPQRSTUVXYZ]*" Then
                                ncodproduto = 0
                                tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE REFERENCIA ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                tabeladegrades.Refresh
                                If tabeladegrades.Recordset.RecordCount > 0 Then
                                   ncodproduto = tabeladegrades.Recordset!codigo
                                Else
                                   If tabeladegrades.Recordset.RecordCount = 0 Then
                                     tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAINT ='" & Val(data1.Recordset!descricao) & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                     tabeladegrades.Refresh
                                       
                                      If tabeladegrades.Recordset.RecordCount > 0 Then
                                         ncodproduto = tabeladegrades.Recordset!codigo
                                      Else
                                         If tabeladegrades.Recordset.RecordCount = 0 Then
                                            tabeladegrades.RecordSource = "SELECT itensgradeproduto.CODIGO as CODIGO,itensgradeproduto.REFERENCIA as REFERENCIA,itensgradeproduto.CHAVEUNICA as CHAVEUNICA,itensgradeproduto.CODBARRAFORN as CODBARRAFORN ,itensgradeproduto.CODBARRAINT as CODBARRAINT ,  itensgradeproduto.cor as Cor , itensgradeproduto.tamanho as Tamanho,  itenstabelapreco.precovenda as Venda , itensgradeproduto.estoqueinicial as Estoque FROM itensgradeproduto INNER JOIN itenstabelapreco ON itensgradeproduto.chaveunica = itenstabelapreco.codigoproduto AND itenstabelapreco.codigo=" & Val(TABELAATIVA) & " WHERE CODBARRAFORN ='" & data1.Recordset!descricao & "' AND loja=" & Form1.lojaAtual.Recordset!codigo
                                            tabeladegrades.Refresh
                                            
                                            If tabeladegrades.Recordset.RecordCount > 0 Then
                                               ncodproduto = tabeladegrades.Recordset!codigo
                                            Else
                                               If tabeladegrades.Recordset.RecordCount = 0 Then
                                                  If Len(Trim(data1.Recordset!descricao)) < 10 Then
                                                     data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " and codigo=" & Val(data1.Recordset!descricao) '& "'" ' and loja=" & Form1.lojaAtual.RecordSource!Codigo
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
                                                          
                                                          gradedeprodutos.Visible = True
                                                          gradedeprodutos.SetFocus
                                                          gradedeprodutos.Refresh
                                                          gradedeprodutos.Caption = "<< " & !Nome & " >>"
                                                          TECLAENTER = "N"
                                                          SendKeys "{DOWN}"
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
                                      ccodtamp = tabeladegrades.Recordset!tamanho
                                      ncodChaveid = tabeladegrades.Recordset!CHAVEUNICA
                                      nprecop = tabeladegrades.Recordset!venda
                                      nprecooriginalp = tabeladegrades.Recordset!venda
                                      crefp = tabeladegrades.Recordset!codbarraint
                                      ntotalp = tabeladegrades.Recordset!venda
                                      data10.RecordSource = "select * from cadproduto where loja=" & Form1.lojaAtual.Recordset!codigo & " and chaveunica=" & ncodproduto '& " and and loja=" & Form1.lojaAtual.RecordSource!Codigo
                                      data10.Refresh
                                      data10.Recordset.MoveFirst
                                      
                                      If Not IsNull(data10.Recordset!unidade) Then
                                         nunidadep = data10.Recordset!unidade
                                      End If
                           
                                 With data1.Recordset
                                      .Update
                                      !codprod = ncodChaveid
                                      !descricao = data10.Recordset!Nome '& " " & IIf(IsNull(cnomecorp), "", cnomecorp) & "  " & IIf(IsNull(ccodtamp), "", ccodtamp)
                                      !codcor = ccodcorp
                                      !nomecor = cnomecorp
                                      !codtam = ccodtamp
                                      !precoped = nprecop
                                      !preco = 0
                                      !precooriginal = nprecooriginalp
                                      !ref = crefp
                                      !icms = CCur(MaskEdBox5(2))
                                      !ipi = 0
                                      !quantidade = 0
                                      !qtdevolve = 0
                                      If Not IsNull(cunidadep) Then
                                         !unidade = cunidadep
                                      End If
                                      !Total = ntotalp
                                      data1.Recordset.Update
                                      SendKeys "{right}" + "{right}"
                                 End With
                          Else
                              KeyAscii = 0
                              estoque = "S"
                              DBGRID5.Visible = True
                              Text1.Visible = True
                              Text1 = data1.Recordset!descricao
                              data10.RecordSource = "select codigo,chaveunica,nome,loja,unidade from CadProduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
                              data10.Refresh
                              gradedeprodutos.Visible = True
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
                If dbgrid1.Col > 8 Then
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
                        If tipodocumento = "Registrar Compra" And Len(Trim(data1.Recordset!descricao)) > 0 Then
                           SendKeys "{down}"
                        Else
                           SendKeys "{right}"
                        End If
                ElseIf dbgrid1.Col > 3 Then
                        If Len(Trim(data1.Recordset!descricao)) > 0 Then
                           SendKeys "{right}"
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

Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo errocampo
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
                   If tipodocumento <> "Pedido" Then
                   Command8_Click
                   End If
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
                    
            tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
            tabela.Refresh
    
            totalmov = 0
            Dim nOutrasDespesas As Currency
            With tabela.Recordset
                mkTotalPedido = "0"
                totalmov = "0"
                txIPI.Text = "0"
                vTotalDoPedido = 0
                If tabela.Recordset.AbsolutePosition + 1 > 0 Then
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
                 Dim nValorFrete As Currency
                 Dim nValorSubst As Currency
                 Dim nValorSeguro As Currency
                 Dim nValorOutras As Currency
                 Dim nValorIPI As Currency
                 If IsNumeric(MaskEdBox5(5)) Then nValorFrete = MaskEdBox5(5)
                 If IsNumeric(MaskEdBox5(4)) Then nValorSubst = MaskEdBox5(4)
                 If IsNumeric(MaskEdBox5(6)) Then nValorSeguro = MaskEdBox5(6)
                 If IsNumeric(MaskEdBox5(7)) Then nValorOutras = MaskEdBox5(7)
                 If IsNumeric(txIPI) Then nValorIPI = txIPI
                 
                 
                 
                 nOutrasDespesas = nValorFrete + nValorSubst + nValorSeguro + nValorOutras + nValorIPI
                 
                 totalbruto = totalmov + nOutrasDespesas
                 totalmov = totalbruto
                    'If txIPI.Visible = True Then
                    '    If Val(txIPI.Text) > 0 Then
                    '         totalmov.Text = Val(totalmov) + Val(txIPI.Text)
                    '    End If
                    'End If
                 End If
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
        data1.Recordset!icms = IIf(Len(Trim(MaskEdBox5(2))) > 0, MaskEdBox5(2), 0)
        data1.Recordset!ipi = 0
        
Exit Sub
errocampo:
MsgBox Err.Number & " - " & Err.Description
Resume Next
End Sub

Private Sub DBGrid2_GotFocus()
On Error GoTo errocampo

 If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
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
                 
                    If data5.Recordset.AbsolutePosition + 1 > 0 Then
                       nDias = data5.Recordset!dias
                    Else
                       nDias = 0
                    End If
                    If data5.Recordset.AbsolutePosition + 1 = 0 Or data5.Recordset.RecordCount = 0 Then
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
                    data11.Recordset.Find "codigo=" & data5.Recordset!codforma '& " and loja= " & Form1.vCodigoLoja
                    If Not data11.Recordset.EOF Then
                        tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data11.Recordset!CHAVEUNICA & "'"
                        tabparcelas.Refresh
                    Else
                        MsgBox "Não foi possível recalcular a forma de pagamento"
                        Exit Sub
                    End If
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
                            nPerc = tabparcelas.Recordset!percentual
                            !codigo = txtFields(0)
                            !parcela = nParc
                            !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                            !valor = nValorParcelado * Val(nPerc) / 100
                            !tipodoc = cTipoDoc
                            !destino = cDestino
                             '!valor = Data5.Recordset!valor
                            !controle = data5.Recordset!controle
                            nParc = nParc + 1
                            data7.Recordset.Update
                        End With
                        tabparcelas.Recordset.MoveNext
                     Wend
                  End If
             
            If KeyAscii = 13 And dbgrid3.Col = 0 Then
               With ConsPagamentos.datPrimaryrs.Recordset
                    data5.Recordset.Update
                    ntotalavista = 0
                    If data5.Recordset.RecordCount > 0 Then
                        data5.Recordset.MoveFirst
                        While Not data5.Recordset.EOF
                            ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
                            data5.Recordset.MoveNext
                        Wend
                        .MoveLast
                        If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
                           data5.Recordset.MoveLast
                        End If
                        .MoveFirst
                        .Find ("codigo='" & data5.Recordset!codforma & "'")
                        If .EOF Then
                            MsgBox "Forma de pagamento não cadastrada", vbCritical, "Orçamento"
                            data5.Recordset!forma = " "
                            data5.Recordset!dias = 0
                            data5.Recordset.Update
                        Else
                            data11.Recordset.Find ("codigo='" & data5.Recordset!codforma & "'")
                            grdDataGrid.Visible = True
                            SendKeys "{enter}"
                            grdDataGrid.Visible = False
                            Exit Sub
                            data5.Recordset!GRUPOFORMA = !descricao
                            data5.Recordset!forma = !GRUPOFORMA
                            data5.Recordset!dias = 0
                            data5.Recordset!valor = totalmov - ntotalavista
                            data5.Recordset!datafat = Date
                            cControle = Mid(Time, 7, 2)
                            data5.Recordset!controle = cControle
                            data5.Recordset.Update
                            ConsPagamentos.tabparcelas.RecordSource = "Select * from TabparcPagto where codigo='" & data5.Recordset!codforma & "'"
                            ConsPagamentos.tabparcelas.Refresh
                            nValorParcelado = totalmov - ntotalavista
                            If data7.Recordset.RecordCount > 0 Then
                               data7.Recordset.MoveLast
                               nParc = data7.Recordset!parcela + 1
                            Else
                               nParc = 1
                            End If
                            cFoiCheque = IIf(IsNull(ConsPagamentos.datPrimaryrs.Recordset!utilizacheque) = True, "N", ConsPagamentos.datPrimaryrs.Recordset!utilizacheque)
                            With ConsPagamentos.tabparcelas.Recordset
                                 If .RecordCount > 0 Then
                                    ConsPagamentos.tabparcelas.Recordset.MoveFirst
                                    While Not .EOF
                                        nDias = Val(!dias)
                                        nPerc = !percentual
                                        cTipo = "" ' Duplicata normal
                                        If IsNull(ConsPagamentos.datPrimaryrs.Recordset!contaclient) = False Then
                                           If ConsPagamentos.datPrimaryrs.Recordset!contaclient = "S" Then
                                               cTipo = "CC"
                                           End If
                                        End If
                                       If IsNull(ConsPagamentos.datPrimaryrs.Recordset!utilizacheque) = False Then
                                          If ConsPagamentos.datPrimaryrs.Recordset!utilizacheque = "S" Then
                                              cTipo = "CH"
                                          End If
                                       End If
                                        With data7.Recordset
                                            .AddNew
                                            !codigo = txtFields(0)
                                            !parcela = nParc
                                            !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                                            !valor = nValorParcelado * Val(nPerc) / 100
                                            !controle = data5.Recordset!controle
                                            !tipo = cTipo
                                            data7.Recordset.Update
                                        End With
                                     
                                     If cTipo = "CH" Then
                                           cFoiCheque = "S"
                                           ChequesOrc3.datPrimaryrs.Recordset.AddNew
                                           
                                           ChequesOrc3.datPrimaryrs.Recordset!orc = txtFields(0)
                                           ChequesOrc3.datPrimaryrs.Recordset!parcela = nParc
                                           ChequesOrc3.datPrimaryrs.Recordset!depositar = DateAdd("d", Val(nDias), MaskEdBox1)
                                           ChequesOrc3.datPrimaryrs.Recordset!emissao = Date
                                           ChequesOrc3.datPrimaryrs.Recordset!valor = nValorParcelado * Val(nPerc) / 100
                                           ChequesOrc3.datPrimaryrs.Recordset.Update
                                        
                                         
                                     End If
                                     'End If
                                     .MoveNext
                                     nParc = nParc + 1
                               Wend
                               If cFoiCheque = "S" Then
                                  ChequesOrc3.Show 1
                               End If
                            End If
                       End With
                       
                       End If
                    End If
               End With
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
   End With
End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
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
               If Not IsNull(data4.Recordset!Nome) Then
                  If data4.Recordset!Bloqueio = True Then
                     MsgBox "FORNECEDOR BLOQUEADO - " & Trim(data4.Recordset!motivo)

                     txtFields(2) = 0
                     dbcombo1 = "** Fornecedor **"
                     datPrimaryrs.Recordset.Update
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
                        MaskEdBox5(0).SetFocus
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
       gradedeprodutos.SetFocus
    End If
End If
            
 If KeyCode = 27 And saidagrade = 0 Then
     DBGRID5.Visible = False
     Text1.Visible = False
     gradedeprodutos.Visible = False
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
            If Len(totalbruto) = 0 Then
               totalbruto = 0
            Else
               totalbruto = CCur(totalbruto)
            End If
            If Len(DescNota) > 0 And Len(totalbruto) > 0 Then
               nPercDesconto = Round((100 * CCur(DescNota)) / totalbruto, 2)
               Perdescnota = nPercDesconto
            Else
               Exit Sub
            End If
            
            cPermiteDesconto = "S"
            If cPermiteDesconto = "S" Then
               totalmov = totalbruto - DescNota
               'If txIPI.Visible = True Then
               '      If Val(txIPI.Text) > 0 Then
               '           totalmov.Text = Val(totalmov) + Val(txIPI.Text)
               '      End If
               'End If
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
   MsgBox "Conteudo do Campo invalido", vbCritical, "consignacao"
   DescNota = 0
   DescNota.SetFocus
   DescNota.SelLength = Len(DescNota)
Else
   MsgBox Err.Description & " - " & Err.Number
End If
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
    
    vInicioCompra = False
    If naofaz = "S" Then
       naofaz = ""
       Exit Sub
    End If
    
    tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & Form1.lojaAtual.Recordset!codigo
    tabeladepreco.Refresh
    
    If tabeladepreco.Recordset.RecordCount = 0 Then
       MsgBox "Não existe tabela de Preço.", vbCritical
       Unload Me
       Exit Sub
    Else
       tabelaPrecoAtiva = IIf(IsNull(tabeladepreco.Recordset!descricao), "", tabeladepreco.Recordset!descricao)
       TABELAATIVA = tabeladepreco.Recordset!CHAVEUNICA
    End If
    
    cmdAdd_Click
    
End If
Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub


Private Sub cmdAdd_Click()
On Error GoTo ErroBloqueio
vInicioCompra = False
If txtFields(3).Enabled = False Then
    Libera_Tudo
End If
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
MaskEdBox3.Text = ""
MaskEdBox4.Text = ""
MaskEdBox5(0).Text = ""
MaskEdBox5(1).Text = ""
MaskEdBox5(2).Text = ""
MaskEdBox5(3).Text = ""
MaskEdBox5(4).Text = ""
MaskEdBox5(5).Text = ""
MaskEdBox5(6).Text = ""
MaskEdBox5(7).Text = ""

If tipodocumento = "Pedido" Then
    Label8.Visible = False
    Cotacao.Visible = False
    txIPI.Visible = False
    Label17.Visible = False
    DescNota.Enabled = False
    Perdescnota.Enabled = False
    Label14.Enabled = False
    Label16.Enabled = False
    fraFormaPG.Visible = False
    fraDatasNF.Left = 5880
    fraDatasNF.Top = 400
    fraICMS.Visible = False
    fraDadosNF.Visible = False
    fraOutros.Visible = False
    txtFields(1).Visible = True
    Command88.Visible = False
    MaskEdBox6.Visible = False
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
    
If Len(Trim(vCodigoExibir)) > 0 Then
    Exibir_Click
    Exit Sub
End If
  
  With datPrimaryrs.Recordset
                 datPrimaryrs.RecordSource = "select * from dadosPEd where codigo=null"
                 datPrimaryrs.Refresh
                 .AddNew
                 !vlrtotalnr = 0
                 !icms = 0
                 !vlrdesconto = 0
                 !vlricmsub = 0
                 !vlfrete = 0
                 !vlseguro = 0
                 !vlout = 0
                 !feito = "N"
                 !Data = Date
                 !Hora = Str(Time)
                 !codmov = "1"
                 !Loja = Form1.lojaAtual.Recordset!codigo
                 !nomemov = "Entrada Por Compra"
                 !tipomov = "E"
                 !codcliente = 0
                 !cliente = "** Fornecedor **"
                 .Update
                 txtFields(5) = !codigo
                 txtFields(0).Text = !codigo
                 .Requery
            End With
            
        datPrimaryrs.RecordSource = "select * from dadosPEd where codigo=" & Val(txtFields(5)) & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
        datPrimaryrs.Refresh
        
        data7.RecordSource = "select * from parcPED where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
        data7.Refresh
     
        data1.RecordSource = "select * from ItensPEd where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
        data1.Refresh
               
                 With data1.Recordset
                    If .AbsolutePosition + 1 > 0 Then
                   .MoveFirst
                      totalmov = 0
                   While Not .EOF
                            
                         totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                         .MoveNext
                   Wend
                   
                   If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
                      If Len(Trim(DescNota)) = 0 Then
                         DescNota = 0
                      End If
              
                      totalmov = totalmov - DescNota
                   End If
                   End If
               End With
               
data5.RecordSource = "select * from pagtoPEd where codigo=" & Val(txtFields(0)) & "  ORDER BY IDUNICO"
data5.Refresh

data11.RecordSource = "SELECT * FROM TIPOSDEPAGAMENTOS WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
data11.Refresh

data3.RecordSource = "SELECT * FROM VENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
data3.Refresh

totalmov = 0
vInicioCompra = False

txtFields(3).SetFocus

Exit Sub
ErroBloqueio:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_Click()
On Error GoTo Erro

With datPrimaryrs.Recordset
    If .RecordCount > 0 And .AbsolutePosition > 0 Then
        nRet = MsgBox("Deseja  excluir " & tipodocumento & " ?", vbYesNo)
       If nRet = 6 Then
          datPrimaryrs.Refresh
           .Delete
           datPrimaryrs.Refresh
           vInicioCompra = True
           cmdAdd_Click
       End If
    End If
End With
  
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub FechaVenda()
On Error GoTo UpdateErr:
   ctiponota = "O"
   With datPrimaryrs.Recordset
        !feito = "S"
        !recebido = "S"
        !dataprevdevol = IIf(Len(Trim(MaskEdBox3.Text)) > 0, MaskEdBox3.Text, 0)
        !datadevolucao = IIf(Len(Trim(MaskEdBox4.Text)) > 0, MaskEdBox4.Text, 0)
        !nrnota = IIf(Len(Trim(MaskEdBox5(0).Text)) > 0, MaskEdBox5(0).Text, 0)
        !vlrtotalnr = IIf(Len(Trim(MaskEdBox5(1).Text)) > 0, MaskEdBox5(1).Text, 0)
        !icms = IIf(Len(Trim(MaskEdBox5(2).Text)) > 0, Val(MaskEdBox5(2).Text), 0)
        !vlrdesconto = IIf(Len(Trim(MaskEdBox5(3).Text)) > 0, Val(MaskEdBox5(3).Text), 0)
        !vlricmsub = IIf(Len(Trim(MaskEdBox5(4).Text)) > 0, Val(MaskEdBox5(4).Text), 0)
        !vlfrete = IIf(Len(Trim(MaskEdBox5(5).Text)) > 0, Val(MaskEdBox5(5).Text), 0)
        !vlseguro = IIf(Len(Trim(MaskEdBox5(6).Text)) > 0, Val(MaskEdBox5(6).Text), 0)
        !vlout = IIf(Len(Trim(MaskEdBox5(7).Text)) > 0, Val(MaskEdBox5(7).Text), 0)
        .Update
        cNomeCli = dbcombo1
   End With
   If data5.Recordset.RecordCount = 0 Then
     With data5.Recordset
          .AddNew
          !codigo = txtFields(0)
          !codforma = "1"
          !GRUPOFORMA = "Avista"
          !forma = "1.1"
          !datafat = MaskEdBox1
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
        nTipo = IIf(IsNull(!tipo), 0, !tipo)
  End With


 
  With datPrimaryrs.Recordset
       data5.Recordset.MoveFirst
       While Not data5.Recordset.EOF
                If data5.Recordset!destino = "Contas a Pagar" Then
                   data7.Recordset.MoveFirst
                   DATA8.Refresh
                   While Not data7.Recordset.EOF
                         If data7.Recordset!controle = data5.Recordset!controle Then
                            DATA8.Recordset.AddNew
                            DATA8.Recordset!TITULO = datPrimaryrs.Recordset!codigo
                            DATA8.Recordset!digito = data7.Recordset!parcela
                            DATA8.Recordset!codcliente = txtFields(2)
                            DATA8.Recordset!Nome = dbcombo1
                            DATA8.Recordset!codforma = data5.Recordset!codforma
                            DATA8.Recordset!forma = data5.Recordset!forma
                            DATA8.Recordset!valor = data7.Recordset!valor
                            DATA8.Recordset!valorrestante = data7.Recordset!valor
                            DATA8.Recordset!notafiscal = MaskEdBox5(0)
                            DATA8.Recordset!dataEntrega = MaskEdBox4
                            DATA8.Recordset!valorrestante = data7.Recordset!valor
                            DATA8.Recordset!emissao = MaskEdBox1
                            DATA8.Recordset!vencimento = data7.Recordset!Data
                            DATA8.Recordset!dataresto = data7.Recordset!Data
                            DATA8.Recordset!tipojuros = nTipo
                            DATA8.Recordset!incidencia = nIncidencia
                            DATA8.Recordset!juros = nJuros
                            DATA8.Recordset!Loja = Form1.lojaAtual.Recordset!codigo
                            DATA8.Recordset!Situacao = "N"
                            DATA8.Recordset.Update
                            baixarec.Refresh
                            baixarec.Recordset.AddNew
                            baixarec.Recordset!codigo = DATA8.Recordset!codigo
                            baixarec.Recordset.Update
                          End If
                          data7.Recordset.MoveNext
                    Wend
                ElseIf data5.Recordset!destino = "Cheques Emitidos" Then
                               cheques.Refresh
                               historico.Refresh
                               With cheques.Recordset
                                    ChequesOrc3.datPrimaryrs.RecordSource = "select * from chequespedido where orc='" & txtFields(0) & "' and controle ='" & data5.Recordset!controle & "'"
                                    ChequesOrc3.datPrimaryrs.Refresh
                                    data7.Recordset.MoveFirst
                                    While Not data7.Recordset.EOF
                                         If data7.Recordset!controle = data5.Recordset!controle Then
                                            .AddNew
                                            !numero = datPrimaryrs.Recordset!codigo
                                            !orc = ChequesOrc3.datPrimaryrs.Recordset!orc
                                            !parcela = ChequesOrc3.datPrimaryrs.Recordset!parcela
                                            !depositar = data7.Recordset!Data
                                            !emissao = MaskEdBox1
                                            !valor = data7.Recordset!valor
                                            !Banco = ChequesOrc3.datPrimaryrs.Recordset!Banco
                                            !conta = ChequesOrc3.datPrimaryrs.Recordset!conta
                                            !agencia1 = ChequesOrc3.datPrimaryrs.Recordset!agencia1
                                            !numerocheque = ChequesOrc3.datPrimaryrs.Recordset!numerocheque
                                            !CODSITUACAO = "0"
                                            !Loja = Form1.lojaAtual.Recordset!codigo
                                            !Situacao = "A DEPOSITAR"
                                            !DATAMOV = data7.Recordset!Data
                                            !codcliente = txtFields(2)
                                            !CPFCLIENTE = ChequesOrc3.datPrimaryrs.Recordset!CPFCLIENTE
                                            !nomecliente = dbcombo1
                                            cheques.Recordset.Update
                                            nChaveCheque = !chaveid
                                            With historico.Recordset
                                                .AddNew
                                                !Num = nChaveCheque
                                                !codsituacao1 = "0"
                                                !nomesituacao = "A Depositar"
                                                !Data = data7.Recordset!Data
                                                !valor = ChequesOrc3.datPrimaryrs.Recordset!valor
                                                .Update
                                            End With
                                            ChequesOrc3.datPrimaryrs.Recordset.MoveNext
                                        End If
                                        data7.Recordset.MoveNext
                                   Wend
                                End With
                                
                ElseIf data5.Recordset!destino = "Saida Caixa" Then
                       data7.Recordset.MoveFirst
                       While Not data7.Recordset.EOF
                             If data7.Recordset!Data = Date Then
                                nValor = data7.Recordset!valor
                                data6.Refresh

                                With data6.Recordset
                                    .AddNew
                                    !descricao = "Compra Registrada Nº " & datPrimaryrs.Recordset!codigo
                                    !tipo = "Saída"
                                    !inicio = "P"
                                    !conta = data5.Recordset!forma
                                    !Loja = Form1.lojaAtual.Recordset!codigo
                                    !Data = data7.Recordset!Data
                                    !valor = nValor
                                    !CODIGOORC = txtFields(5)
                                    .Update
                                End With
                             End If
                             data7.Recordset.MoveNext
                        Wend
                              
                End If
           
           data5.Recordset.MoveNext
       Wend
  End With

dbcombo1 = cNomeCli
datPrimaryrs.Recordset.Update
Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub

Sub GeraCartao()
On Error GoTo Erro:
Cartoes.Refresh
With Cartoes.Recordset
              DadosCartao.RecordSource = "select max(codigovenda) as expr1 from vendascartao"
              DadosCartao.Refresh
              DadosCartao.Recordset.MoveFirst
              nCodigoVenda = DadosCartao.Recordset!EXPR1 + 1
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
                                  If !destino = "Cartao de Credito" And !controle = data5.Recordset!controle Then
                                     nTotalParcelas = nTotalParcelas + 1
                                  End If
                                  .MoveNext
                            Wend
                         End If
                    End With
                    
                    With DadosCartao.Recordset
                         .AddNew
                         !codigovenda = nCodigoVenda
                         !doc = datPrimaryrs.Recordset!codigo
                         !emissao = Date
                         !nomecartao = Cartoes.Recordset!Nome
                         !codigocartao = data5.Recordset!Cartao
                         !NumerodeParcelas = nTotalParcelas
                         !valornominal = data5.Recordset!valor
                         !avista = IIf(data5.Recordset!avista = "S", True, False)
                         !intervalo = interv
                         !percentual = nPerc
                         !nomecliente = dbcombo1
                         !Loja = 1
                         .Update
                         nCodId = !idunico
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
                                       
                                           feriados.RecordSource = "select * from feriado where diaferiado='" & Format(dDiaVencimento, "mm/dd/yyyy") & "'"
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
Erro:
MsgBox Err.Description
Resume Next
End Sub
Function AtualizaEstoque() As Integer
On Error GoTo eorirk

        DadosMov.Refresh
        ItensMoviEstoque.Refresh
        With DadosMov.Recordset
             .AddNew
             !codmov = "1"
             !nomemov = "Entrada por Compra"
             !tipomov = "E"
             !Data = Date
             !valor = totalmov
             !feito = "S"
             !Loja = Form1.lojaAtual.Recordset!codigo
             !codigovenda = Val(txtFields(0))
             .Update
             nCodigoMovEstoque = !codigo
        End With
        
        With data1.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                     AtualizaDataDaCompra !codprod, CDate(MaskEdBox4)
                     nQuantMov = !quantidade
                     nCodProdMov = !codprod
                     nCodprod = !codprod
                     cDescricao = !descricao
                     nQuant = !quantidade
                     nPreco = !preco
                     nTotal = !Total
                     cCodCor = !codcor
                     CCodTam = !codtam
                     cNomeCor = !nomecor
                     cUnidade = !unidade
                     
                     tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodProdMov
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
                                    !codigo = nCodigoMovEstoque
                                    !codprod = nCodprod
                                    !descricao = cDescricao
                                    !codmov = "1"
                                    !nomemov = "Entrada por Compra"
                                    !tipomov = "E"
                                    !Data = Date
                                    !quantidade = nQuant
                                    !preco = nPreco
                                    !Total = nTotal
                                    !codcor = cCodCor
                                    !codtam = CCodTam
                                    !Loja = Form1.lojaAtual.Recordset!codigo
                                    '!nomecor = cNomeCor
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
Private Sub cmdUpdate_Click()
On Error GoTo UpdateErr:
  
  If tipodocumento = "Registrar Compra" Then
     If CCur(totalmov) <> CCur(MaskEdBox5(1)) Then
        MsgBox "Valor informado NÃO CONFERE com o VALOR DA NOTA", vbCritical, "Registrar Compras"
        Exit Sub
      End If
  End If
  If Len(Trim(txtFields(3).Text)) = 0 Then
     MsgBox "Informe o VENDEDOR", vbCritical, "Orçamento"
     Exit Sub
   End If
  If data1.Recordset.RecordCount = 0 Then
     MsgBox "Orçamento nao pode ser fechado sem itens", vbCritical, "Orçamento"
     Exit Sub
  End If
 
 If tipodocumento = "Registrar Compra" Then
    If data5.Recordset.RecordCount = 0 Then
        MsgBox "É necessário informar uma forma de pagamento", vbYesNo, "Venda"
        Command8.SetFocus
        Exit Sub
    End If
    
    If Not IsDate(MaskEdBox4) Then
       MaskEdBox4 = Date
       MaskEdBox4.SetFocus
       Exit Sub
    Else
       datPrimaryrs.Recordset!datadevolucao = Date
    End If
  End If
   vInicioCompra = True
   cNomeCli = dbcombo1
   nCodigoCotacao = txtFields(0)
   txtFields(1) = nCodigoCotacao
   datPrimaryrs.Refresh
   With datPrimaryrs.Recordset
        !feito = "S"
        !recebido = "N"
        !vendedor = dbcombo3
        !CODVENDEDOR = txtFields(3).Text
        !cliente = dbcombo1
        !codcliente = txtFields(2).Text
        If txIPI.Visible = True Then
            !valorIPI = IIf(Len(Trim(txIPI.Text)) > 0, txIPI.Text, 0)
        Else
            !valorIPI = 0
        End If
        !Entrega = IIf(Len(Trim(txOBS.Text)) > 0, txOBS.Text, 0)
        !DESCONTO = IIf(Len(Trim(DescNota.Text)) > 0, DescNota.Text, 0)
        !percdesc = IIf(Len(Trim(Perdescnota.Text)) > 0, Perdescnota.Text, 0)
        !descontoped = IIf(Len(Trim(DescNotaPed.Text)) > 0, DescNotaPed.Text, 0)
        !percdescped = IIf(Len(Trim(Perdescnotaped.Text)) > 0, Perdescnotaped.Text, 0)
        !totalbruto = IIf(Len(Trim(totalbruto.Text)) > 0, totalbruto.Text, 0)
        !dataprevdevol = IIf(IsDate(MaskEdBox3.Text), MaskEdBox3.Text, 0)
        .Update
   End With
 
 If data5.Recordset.RecordCount = 0 And tipodocumento <> "Pedido" Then
    MsgBox "Especifique a FORMA DE PAGAMENTO desta Nota", vbInformation, "Forma de Pagamento"
    Exit Sub
   datPrimaryrs.Recordset!recebido = "S"
   datPrimaryrs.Recordset.Update
    naofaz = "S"
    If totalmov > 0 Then
    trococonsig.Show 1
     With data5.Recordset
          .AddNew
          !codigo = txtFields(0)
          !codforma = "1"
          !forma = "1.1"
          !GRUPOFORMA = "Avista"
          !datafat = MaskEdBox1
          !valor = totalmov
          !controle = 1
          !dias = 0
          !destino = "Caixa"
          data5.Recordset.Update
          dbgrid3.SetFocus
     End With
     With data7.Recordset
          .AddNew
          !codigo = txtFields(0)
          !parcela = 1
          !Data = Date
          !valor = totalmov
          !destino = "Caixa"
          !tipodoc = "Cupom Fiscal"
          !controle = 1
           data7.Recordset.Update
      End With
     End If
  Else
     With data5.Recordset
       If .RecordCount > 0 Then
           nInformado = 0
            .MoveFirst
          While Not .EOF
                nInformado = nInformado + !valor
                .MoveNext
          Wend
          .MoveFirst
       End If
     End With
  End If

  dbcombo1 = cNomeCli
  datPrimaryrs.Refresh
  datPrimaryrs.Recordset!valorped = mkTotalPedido
  datPrimaryrs.Recordset!valor = totalmov
  datPrimaryrs.Recordset.Update
  
  With data1.Recordset
       .Update
       .Requery
       If .RecordCount > o Then
          .MoveFirst
          While Not .EOF
                If IsNull(!descricao) Then
                   .Delete
                Else
                    If Len(Trim(!descricao)) = 0 Then
                       .Delete
                    End If
                End If
                
                .MoveNext
          Wend
       End If
  End With
  
  If tipodocumento = "Registrar Compra" Then
     nRet = Auditar("REGISTRAR COMPRA", "INCLUI NOTA DE COMPRA Nº " & txtFields(0) & "-DATA " & MaskEdBox1 & "-VALOR " & Trim(totalmov))
     FechaVenda
     AtualizaEstoque
  Else
     nRet = Auditar("PEDIDO DE COMPRA", "INCLUIU PEDIDO DE COMPRA Nº " & txtFields(0) & "-DATA " & MaskEdBox1 & "-VALOR " & Trim(totalmov))
  End If
  
  nRet = MsgBox("Deseja Imprimir " & tipodocumento & " ?", vbYesNo, "Pedido de Compra")
  If nRet = 6 Then
      nRet = ImprimeOrcamentoModoTexto(1)
  End If
  cmdAdd_Click
  
Exit Sub
UpdateErr:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdClose_Click()
On Error GoTo sakjdsjk
Dim cStatus, T As String
If Form1.lojaAtual.Recordset!impressorafiscal = "Corisco" Then
  cStatus = CTV3.FechaComunicacao(T)
End If
  If MsgBox("Deseja Fechar " & tipodocumento & " ?", vbYesNo) = vbYes Then
    If datPrimaryrs.Recordset!feito = "N" Then
       datPrimaryrs.Refresh
       datPrimaryrs.Recordset.Delete
    End If
     Unload Me
  End If
Exit Sub
sakjdsjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
GeraPrimeiro = 0
vInicioCompra = True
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

Private Sub grdDataGrid_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ssj
If KeyCode = vbKeyBack Then
   codpg.SetFocus
End If
If KeyCode = 13 Then
    ntotalavista = 0
    If data5.Recordset.RecordCount > 0 Then
        data5.Recordset.MoveFirst
        While Not data5.Recordset.EOF
            ntotalavista = ntotalavista + IIf(IsNull(data5.Recordset!valor), 0, data5.Recordset!valor)
            data5.Recordset.MoveNext
        Wend
    Else
        Limpa_Forma_Pagamento
    End If
    With data5.Recordset
         .AddNew
         !codigo = txtFields(0)
         !codforma = data11.Recordset!codigo
         !forma = data11.Recordset!GRUPOFORMA
         !GRUPOFORMA = data11.Recordset!descricao
         !valor = totalmov
         !datafat = MaskEdBox1
         !destino = data11.Recordset!destino
         !Cartao = data11.Recordset!Cartao
         !avista = data11.Recordset!avista
         data5.Recordset.Update
         nIdUnicoPgto = !idunico
         cTipoDoc = data11.Recordset!tipodoc
         cDestino = data11.Recordset!destino
         ncartao = data11.Recordset!Cartao
         cAvista = data11.Recordset!avista
    End With
    data5.Recordset.Update
    If data5.Recordset.RecordCount > 0 And data5.Recordset.AbsolutePosition + 1 = 0 Then
        data5.Recordset.MoveLast
    End If
    data5.Recordset!forma = data11.Recordset!GRUPOFORMA
    data5.Recordset!GRUPOFORMA = data11.Recordset!descricao
    data5.Recordset!dias = 0
    data5.Recordset!datafat = MaskEdBox1
    cControle = Mid(Time, 7, 2)
    data5.Recordset!controle = cControle
    data5.Recordset!valor = totalmov - ntotalavista
    data5.Recordset.Update
    tabparcelas.RecordSource = "Select * from TabparcPagto where codigo=" & data11.Recordset!CHAVEUNICA
    tabparcelas.Refresh
    nValorParcelado = totalmov - ntotalavista
    If data7.Recordset.RecordCount > 0 Then
        data7.Recordset.MoveLast
       nParc = data7.Recordset!parcela + 1
    Else
       nParc = 1
    End If
    With tabparcelas.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                nDias = Val(!dias)
                nPerc = !percentual
                cTipo = "" ' Duplicata normal
                If cDestino = "Cheques Emitidos" Then
                    ChequesOrc3.datPrimaryrs.Recordset.AddNew
                    ChequesOrc3.datPrimaryrs.Recordset!orc = txtFields(0)
                    ChequesOrc3.datPrimaryrs.Recordset!parcela = nParc
                    ChequesOrc3.datPrimaryrs.Recordset!depositar = emissao
                    ChequesOrc3.datPrimaryrs.Recordset!depositar = DateAdd("d", Val(nDias), MaskEdBox1)
                    ChequesOrc3.datPrimaryrs.Recordset!valor = nValorParcelado * Val(nPerc) / 100
                    ChequesOrc3.datPrimaryrs.Recordset!titular = dbcombo1
                    ChequesOrc3.datPrimaryrs.Recordset!controle = cControle
                    ChequesOrc3.datPrimaryrs.Recordset.Update
                    naofaz = "S"
                End If
                With data7.Recordset
                    .AddNew
                    !codigo = txtFields(0)
                    !parcela = nParc
                    !Data = DateAdd("d", Val(nDias), MaskEdBox1)
                    !valor = nValorParcelado * Val(nPerc) / 100
                    !controle = cControle
                    !tipo = cTipo
                    !tipodoc = cTipoDoc
                    !destino = cDestino
                    !Cartao = ncartao
                    !avista = cAvista
                    data7.Recordset.Update
                End With
                nParc = nParc + 1
                .MoveNext
            Wend
        If cDestino = "Cheques Emitidos" Then
            naofaz = "S"
            ChequesOrc3.Show 1
        End If
      End If
End With
          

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
        .Find ("idunico=" & nIdUnicoPgto)
   End With
End If

dbgrid3.SetFocus
SendKeys "{right}" + "{right}" + "{right}"

Exit Sub
End If
If KeyCode = 27 Then

grdDataGrid.Visible = False
dbgrid1.SetFocus
codpg.Visible = False
Exit Sub
End If

Exit Sub
ssj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub LocalBloqueado_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   Unload Me
End If
End Sub

Private Sub LocalBloqueado_LostFocus()
LocalBloqueado.SetFocus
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
                  MaskEdBox3.SetFocus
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
    MaskEdBox3.Mask = "99/99/99"
    MaskEdBox3.SelStart = 0
    MaskEdBox3.SelLength = Len(MaskEdBox3)
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(MaskEdBox3) Then
        MsgBox "Digite uma data válida.", vbInformation, "Dinnamus"
        MaskEdBox3.SetFocus
   Else
        If tipodocumento = "Pedido" Then
            dbgrid1.SetFocus
            SendKeys "{home}"
        Else
            MaskEdBox5(0).SetFocus
        End If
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

Private Sub MaskEdBox3_LostFocus()
If Not IsDate(MaskEdBox3) Then
   MsgBox "É necessário informa a data da Previsão da Entrega", vbInformation, "Data Prevista de Entrega"
   MaskEdBox3.SetFocus
Else
   MaskEdBox3.Mask = ""
End If
End Sub

Private Sub MaskEdBox4_GotFocus()
MaskEdBox4.Mask = "99/99/99"
MaskEdBox4.SelStart = 0
MaskEdBox4.SelLength = Len(MaskEdBox4)
End Sub

Private Sub MaskEdBox4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   cmdUpdate.SetFocus
End If
End Sub

Private Sub MaskEdBox4_LostFocus()
MaskEdBox4.Mask = ""
'MaskEdBox4.DataField = ""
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
    DescNota_LostFocus
End If
If KeyAscii = 13 Then
    If Index = 0 Or Index = 1 Or Index = 2 Then
       If Len(Trim(MaskEdBox5(Index))) = 0 Then
          MsgBox "Digitação do campo e OBRIGATÓRIA", vbCritical, "Registrar Compras"
          Exit Sub
       End If
       If Index = 0 Then
           If VerificaSeNotaJaEstaCadastrada(MaskEdBox5(0), txtFields(0)) Then
               MsgBox "A nota informada JA ESTA CADASTRADA !!!", vbInformation
               Exit Sub
           End If
       End If
    End If
      
    If Index = 0 Then
          MaskEdBox5(5).SetFocus
'    ElseIf Index = 1 Then
'        If CCur(MaskEdBox5(1)) = 0 Then
'            MsgBox "O valor da Nota Fiscal não pode ser ZERO", vbCritical, "Registrar Compras"
'            MaskEdBox5(1).SetFocus
'            Exit Sub
'        End If
'        MaskEdBox5(3).SetFocus
    ElseIf Index = 2 Then
        
        MaskEdBox5(4).SetFocus
'    ElseIf Index = 3 Then
'        MaskEdBox5(2).SetFocus
    ElseIf Index = 4 Then
        MaskEdBox5(6).SetFocus
    ElseIf Index = 5 Then
        txOBS.SetFocus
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
Function VerificaSeNotaJaEstaCadastrada(nNumeroNota As String, nCodigoCompra As String) As Boolean
On Error GoTo dfkdjfkdj


Dim conTeste As New ADODB.Connection
conTeste.CursorLocation = adUseClient
conTeste.Open datPrimaryrs.ConnectionString


If conTeste.Execute("select 1 from dadosped where nrnota='" & nNumeroNota & "' and codigo <> " & nCodigoCompra).RecordCount > 0 Then VerificaSeNotaJaEstaCadastrada = True


conTeste.Close


Exit Function
dfkdjfkdj:
MsgBox Err.Description
Resume Next
End Function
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
            
            If Len(Trim(totalbruto)) > 0 And Len(Trim(Perdescnota)) > 0 Then
                DescNota = Round((CCur(totalbruto) * CCur(Perdescnota)) / 100, 2)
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

Private Sub Text1_KeyPress(KeyAscii As Integer)
On Error GoTo ErroText1Press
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
                 If IsNull(tabeladegrades.Recordset!PrecoTabelaCompra) Then
                    nPrecoVenda = 0
                 Else
                    nPrecoVenda = tabeladegrades.Recordset!PrecoTabelaCompra
                 End If
                 !codigo = txtFields(0)
                 !codprod = tabeladegrades.Recordset!CHAVEUNICA
                 !nomecor = IIf(IsNull(tabeladegrades.Recordset!COR), "", tabeladegrades.Recordset!COR)
                 !codtam = IIf(IsNull(tabeladegrades.Recordset!tamanho), "", tabeladegrades.Recordset!tamanho)
                 !descricao = data10.Recordset!Nome
                 !icms = IIf(Len(Trim(MaskEdBox5(2))) > 0, MaskEdBox5(2), 0)
                 '!icms = IIf(IsNull(data10.Recordset!icms), 0, data10.Recordset!icms)
                 !ipi = 0
        
                 If Len(Trim(nQuantEscolhida)) > 0 Then
                    If tipodocumento = "Registrar Compra" Then
                      !quantidade = nQuantEscolhida
                    Else
                      !qtdevolve = nQuantEscolhida
                    End If
                 Else
                    If tipodocumento = "Registrar Compra" Then
                      !quantidade = 1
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
                 If Len(totalmov) = 0 Then
                     totalmov = nPrecoVenda
                 Else
                     totalmov = totalmov + nPrecoVenda
                     totalbruto = totalmov
                 End If
                 
                  data1.Recordset.Update
                   nPosicaoGrid = !idunico
                  
                               tabela.RecordSource = "Select * from itensped where codigo=" & Val(txtFields(0))
                               tabela.Refresh
                               totalmov = 0
                               With tabela.Recordset
                                    If tabela.Recordset.AbsolutePosition + 1 > 0 Then
                                       .MoveFirst
                                       txIPI.Text = "0"
                                       totalmov.Text = "0"
                                       mkTotalPedido.Text = "0"
                                       While Not .EOF
                                                If txIPI.Visible = True Then
                                                    txIPI.Text = CStr(Val(txIPI.Text) + (Val(!Total) * Round(IIf(IsNull(!ipi) = True, 0, !ipi), 2)) / 100)
                                                End If
                                                totalmov = totalmov + IIf(IsNull(!Total) = True, 0, !Total)
                                                mkTotalPedido.Text = CStr(Val(mkTotalPedido) + IIf(IsNull(!totalped) = True, 0, !totalped))
                                                .MoveNext
                                       Wend
                                       mkTotalPedido.Refresh
                                       totalbruto = totalmov
                                       If txIPI.Visible = True Then
                                            If Val(txIPI.Text) > 0 Then
                                                 totalmov.Text = Val(totalmov) + Val(txIPI.Text)
                                            End If
                                       End If
                                    End If
                                End With
                End With
                
                data1.Recordset.MoveFirst
                data1.Recordset.Find ("idunico=" & nPosicaoGrid)
                If data1.Recordset.EOF Then MsgBox "teste"
                
                
                KeyAscii = 0
                DBGRID5.Visible = False
                Text1.Visible = False
                gradedeprodutos.Visible = False
                Label12.Visible = False
                tabelaPrecoAtiva.Visible = False
                dbgrid1.SetFocus
                SendKeys "{down}" + "{home}" + "{right}" + "{left}"
        
            Else
            
                'DBGRID5.Visible = False
               ' Text1.Visible = False
                'gradedeprodutos.Visible = False
                'Label12.Visible = False
               ' tabelaPrecoAtiva.Visible = False
               ' dbgrid1.SetFocus
        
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
                  
                  data10.RecordSource = "select * from cadproduto where nome like '" & Text1 & "%' and loja=" & Form1.lojaAtual.Recordset!codigo & " order by nome"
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
    txOBS.SetFocus
    txOBS.SelLength = Len(txOBS)
End Sub

Private Sub txOBS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        MaskEdBox5(2).SetFocus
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
                   data3.Recordset.MoveFirst
                   data3.Recordset.Find ("codigo='" & txtFields(3) & "'")
                   If data3.Recordset.EOF Then
                      MsgBox "Vendedor(a) não encontrado(a)", vbCritical, "Orçamento"
                      txtFields(3).SetFocus
                      dbcombo3.Text = ""
                      dbcombo3.SetFocus
                   Else
                      dbcombo3 = data3.Recordset!Nome
                      txtFields(2).SetFocus
                      txtFields(2).SelStart = 0
                      txtFields(2).SelLength = Len(txtFields(2))
                   End If
                End If
               
           ElseIf Index = 2 Then
                  If Trim(txtFields(2)) = "0" Then
                     DescD = 0
                     DescC = 0
                     dbcombo1.SetFocus
                     dbcombo1.SelLength = Len(dbcombo1)
                  Else
                        If datPrimaryrs.Recordset.AbsolutePosition + 1 > 0 Then
                        
                           If Len(txtFields(2)) = 0 Then
                              KeyAscii = 0
                              SendKeys "{TAB}"
                              Exit Sub
                           End If
                        
                           If Len(txtFields(2)) > 0 And txtFields(2) <> 0 Then
                                data4.RecordSource = "select * from fornecedores where codigo=" & Val(txtFields(2)) & " AND LOJA=" & Form1.lojaAtual.Recordset!codigo
                                data4.Refresh
                                If data4.Recordset.RecordCount = 0 Then
                                   MsgBox "Fornecedor não encontrado(a)", vbCritical, "Orçamento"
                                   DescD = 0
                                   DescC = 0
                                   dbcombo1.SetFocus
                                   dbcombo1.SelLength = Len(dbcombo1)
                                Else
                                   If data4.Recordset!Bloqueio = True Then
                                      MsgBox "Fornecedor BLOQUEADO - " & Trim(data4.Recordset!motivo)
                                      txtFields(2) = 0
                                      dbcombo1 = "** Fornecedor **"
                                      datPrimaryrs.Recordset.Update
                                   Else
                                       dbcombo1 = data4.Recordset!Nome
                                       MaskEdBox3.SetFocus
                                       MaskEdBox3.SelLength = Len(MaskEdBox3)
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
    frmImpressao.vCodigoOrcamento = datPrimaryrs.Recordset!codigo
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
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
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
            Printer.Print "Bairro: " & data4.Recordset!bairro & "    Cidade: " & data4.Recordset!Cidade & "   FONE:" & data4.Recordset!fone1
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
                If Not IsNull(data1.Recordset!unidade) Then
                  Printer.Print Left(data1.Recordset!descricao, 37) & "-" & Left(data1.Recordset!unidade, 2)
               Else

                 Printer.Print Left(data1.Recordset!descricao, 40)
               End If
               
               Printer.CurrentY = Printer.CurrentY + 10
               
               Printer.CurrentX = 1
               
               nLinhaAtual = Printer.CurrentY
                  Printer.Print data1.Recordset!ref
               
                              
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 1500
               Printer.Print data1.Recordset!quantidade
               
               nTotalItens = nTotalItens + data1.Recordset!quantidade
               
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
                   Printer.Print !codforma & "-" & !forma & "   " & IIf(!dias > 0, !dias, " ") & "   R$ " & Format(!valor, "#,###.00")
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
                       Printer.Print !parcela & " Venc." & !Data & "  R$ " & Format(!valor, "#,###.00")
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
         
         If IsNull(datPrimaryrs.Recordset!Entrega) = False Then
            Printer.Print "End. de Entrega"
            Printer.CurrentY = Printer.CurrentY + 10
            Printer.Print datPrimaryrs.Recordset!Entrega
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
Function imprimeBuleto(vencimento As Date, valor As Currency, cliente As String)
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

Function VoltaEstoque() As Integer
On Error GoTo eorirk
        
        DadosMov.Refresh
        
        ItensMoviEstoque.Refresh
        With DadosMov.Recordset
              
             .AddNew
             !codmov = "10"
             !nomemov = "Entrada de Pedido"
             !tipomov = "E"
             !Data = Date
             !valor = totalmov
             !feito = "S"
             !codigovenda = Val(txtFields(0))
             .Update
             nCodigoMovEstoque = !codigo
        End With
        
        With data1.Recordset
             
  
       If .RecordCount > 0 Then
          .MoveFirst
          While Not .EOF
             
                nQuantMov = !qtdevolve
                nCodProdMov = !codprod
                nCodprod = !codprod
                cDescricao = !descricao
                nQuant = !quantidade
                nPreco = !preco
                nTotal = !Total
                cCodCor = !codcor
                CCodTam = !codtam
                cNomeCor = !nomecor
                cUnidade = !unidade
                
                tabeladegrades.RecordSource = "select * from itensgradeproduto where chaveunica=" & nCodProdMov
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
                               !codigo = nCodigoMovEstoque
                               !codprod = nCodprod
                               !descricao = cDescricao
                               !codmov = "10"
                               !nomemov = "Entrada de Consignação"
                               !tipomov = "E"
                               !Data = Date
                               !quantidade = nQuant
                               !preco = nPreco
                               !Total = nTotal
                               !codcor = cCodCor
                               !codtam = CCodTam
                               '!nomecor = cNomeCor
                               .Update
                          End With
                        End If
                  End With
                  .MoveNext
            Wend
        End If
   End With
   VoltaEstoque = 1
   
Exit Function
eorirk:
MsgBox Err.Description
Resume Next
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

