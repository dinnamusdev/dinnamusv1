VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form FrmUnificacao 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   ClientHeight    =   8595
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   8595
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox totalmov 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   26.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   990
      Left            =   6585
      Locked          =   -1  'True
      TabIndex        =   51
      Top             =   7095
      Width           =   5235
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
      Left            =   1170
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   8220
      Width           =   1140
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
      Left            =   30
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   42
      Top             =   8220
      Width           =   1140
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
      Left            =   10590
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   8220
      Width           =   1245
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
      Left            =   8100
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   8220
      Width           =   1245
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
      Left            =   9345
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   8220
      Width           =   1245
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
      Left            =   6870
      MaskColor       =   &H00000000&
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   8220
      Width           =   1245
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   870
      Left            =   -15
      TabIndex        =   30
      Top             =   -15
      Width           =   9480
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "UNIFICAÇÃO DE COTAÇÕES"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   405
         Left            =   135
         TabIndex        =   45
         Top             =   300
         Width           =   5070
      End
   End
   Begin VB.Frame frmListarCotacoes 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Cotações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3465
      Left            =   8085
      TabIndex        =   12
      Top             =   855
      Visible         =   0   'False
      Width           =   3780
      Begin VB.CommandButton cmdSelecionarCotacoes 
         Caption         =   "Selecionar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   60
         TabIndex        =   18
         Top             =   3075
         Width           =   1110
      End
      Begin VB.CommandButton cmdFecharFrameCotacoesPendentes 
         Caption         =   "Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   2895
         TabIndex        =   14
         Top             =   3075
         Width           =   810
      End
      Begin VB.ListBox lst_CotacoesPendetes 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2700
         Left            =   75
         Style           =   1  'Checkbox
         TabIndex        =   13
         Top             =   240
         Width           =   3645
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Data / Hora"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   8085
      TabIndex        =   8
      Top             =   855
      Width           =   3795
      Begin VB.TextBox txtHora 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   2340
         TabIndex        =   10
         Top             =   270
         Width           =   1350
      End
      Begin VB.TextBox txtData 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   120
         TabIndex        =   9
         Top             =   285
         Width           =   1725
      End
      Begin VB.Label Label2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "/"
         Height          =   255
         Left            =   2040
         TabIndex        =   11
         Top             =   315
         Width           =   330
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Núm. Unificação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   15
      TabIndex        =   6
      Top             =   855
      Width           =   1680
      Begin VB.TextBox Text3 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   135
         TabIndex        =   7
         Top             =   285
         Width           =   1350
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00E0E0E0&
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
      Left            =   9465
      TabIndex        =   3
      Top             =   -90
      Width           =   2415
      Begin VB.CommandButton cmdListar 
         Caption         =   ">>"
         Height          =   315
         Left            =   1455
         TabIndex        =   15
         Top             =   450
         Width           =   420
      End
      Begin VB.TextBox txtCotacao 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   135
         TabIndex        =   4
         Top             =   480
         Width           =   1305
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Consultar Cotação [ F12 ]"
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
         Left            =   120
         TabIndex        =   5
         Top             =   135
         Width           =   2250
      End
      Begin VB.Image imgConsultar 
         Height          =   480
         Left            =   1830
         Picture         =   "Unificacao2.frx":0000
         Top             =   360
         Width           =   480
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Dados do Cliente [ F10 ]"
      ClipControls    =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   690
      Left            =   1695
      TabIndex        =   0
      Top             =   855
      Width           =   6375
      Begin VB.TextBox txtNomeCliente 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   825
         TabIndex        =   2
         Top             =   285
         Width           =   5460
      End
      Begin VB.TextBox txtCodigoCliente 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   135
         TabIndex        =   1
         Top             =   285
         Width           =   645
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3390
      Left            =   15
      TabIndex        =   16
      Top             =   1455
      Width           =   11865
      Begin VB.CommandButton cmdRemoverNotaDaUnificacao 
         Caption         =   "<< Remover Nota da Unificação"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   8100
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   1140
         Width           =   3645
      End
      Begin MSDataGridLib.DataGrid dbgItens 
         Bindings        =   "Unificacao2.frx":1CFA
         Height          =   1785
         Left            =   105
         TabIndex        =   17
         Top             =   1575
         Width           =   11655
         _ExtentX        =   20558
         _ExtentY        =   3149
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   10
         BeginProperty Column00 
            DataField       =   "seq"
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
         BeginProperty Column06 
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
         BeginProperty Column07 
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
         BeginProperty Column08 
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
         BeginProperty Column09 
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
               ColumnWidth     =   764,787
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   4169,764
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   840,189
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   629,858
            EndProperty
            BeginProperty Column04 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   524,976
            EndProperty
            BeginProperty Column05 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   510,236
            EndProperty
            BeginProperty Column06 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column07 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   870,236
            EndProperty
            BeginProperty Column08 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   810,142
            EndProperty
            BeginProperty Column09 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   915,024
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgNotasUnificadas 
         Height          =   1125
         Left            =   105
         TabIndex        =   46
         Top             =   435
         Width           =   7980
         _ExtentX        =   14076
         _ExtentY        =   1984
         _Version        =   393216
         AllowUpdate     =   0   'False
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "CodigoNota"
            Caption         =   "Nota"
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
         BeginProperty Column02 
            DataField       =   "ValorBruto"
            Caption         =   "Valor Bruto"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "Desconto"
            Caption         =   "Desconto"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "ValorLiquido"
            Caption         =   "Valor Liquido"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   1275,024
            EndProperty
            BeginProperty Column01 
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1260,284
            EndProperty
            BeginProperty Column04 
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame7 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Descontos Concedidos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   8130
         TabIndex        =   47
         Top             =   450
         Width           =   3630
         Begin MSMask.MaskEdBox mskDescontoNotas 
            Height          =   315
            Left            =   1830
            TabIndex        =   48
            Top             =   240
            Width           =   1725
            _ExtentX        =   3043
            _ExtentY        =   556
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
            Format          =   "R$#,##0.00;-R$#,##0.00"
            PromptChar      =   "_"
         End
         Begin VB.Label Label13 
            Appearance      =   0  'Flat
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "Total Desc. Notas"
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
            Height          =   255
            Left            =   90
            TabIndex        =   49
            Top             =   315
            Width           =   1680
         End
      End
      Begin VB.Label Label6 
         BackColor       =   &H80000007&
         Caption         =   "  Notas/Itens Unificados - [ F11 ]"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   255
         Left            =   105
         TabIndex        =   29
         Top             =   180
         Width           =   11700
      End
   End
   Begin VB.Frame Frame9 
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3330
      Left            =   15
      TabIndex        =   19
      Top             =   4755
      Width           =   6525
      Begin VB.CommandButton cmdApagarForma 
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
         Height          =   630
         Left            =   5070
         Picture         =   "Unificacao2.frx":1D0E
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   1410
         Width           =   1305
      End
      Begin VB.CommandButton Command4 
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
         Height          =   630
         Left            =   3750
         Picture         =   "Unificacao2.frx":1E10
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   1410
         Width           =   1305
      End
      Begin MSDataGridLib.DataGrid dbgParcelas 
         Bindings        =   "Unificacao2.frx":2252
         Height          =   1350
         Left            =   90
         TabIndex        =   25
         Top             =   1650
         Width           =   3645
         _ExtentX        =   6429
         _ExtentY        =   2381
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   -2147483624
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
               ColumnWidth     =   659,906
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1349,858
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1080
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgFormasDePagamento 
         Bindings        =   "Unificacao2.frx":2266
         Height          =   990
         Left            =   90
         TabIndex        =   26
         Top             =   375
         Width           =   6285
         _ExtentX        =   11086
         _ExtentY        =   1746
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   -2147483624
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
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "CodigoForma"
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
               ColumnWidth     =   2729,764
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   884,976
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1305,071
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame8 
         BackColor       =   &H00E0E0E0&
         Height          =   1170
         Left            =   3780
         TabIndex        =   22
         Top             =   2070
         Width           =   2655
         Begin VB.TextBox vlinformado 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000FFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   345
            Left            =   1275
            Locked          =   -1  'True
            TabIndex        =   53
            Top             =   150
            Width           =   1335
         End
         Begin VB.TextBox vlAreceber 
            Alignment       =   1  'Right Justify
            BackColor       =   &H0000FFFF&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   345
            Left            =   1275
            Locked          =   -1  'True
            TabIndex        =   52
            Top             =   750
            Width           =   1335
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "A Receber"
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
            Height          =   375
            Left            =   45
            TabIndex        =   24
            Top             =   750
            Width           =   1230
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Informado"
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
            Height          =   360
            Left            =   30
            TabIndex        =   23
            Top             =   150
            Width           =   1260
         End
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   " [ Duplo Click ] Altera Dados Parcela"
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
         Left            =   135
         TabIndex        =   54
         Top             =   3060
         Width           =   3315
      End
      Begin VB.Label Label5 
         BackColor       =   &H80000007&
         Caption         =   "  Descrição das Parcelas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   270
         Left            =   90
         TabIndex        =   28
         Top             =   1380
         Width           =   3690
      End
      Begin VB.Label Label3 
         BackColor       =   &H80000007&
         Caption         =   "  Formas de Pagamento - [ F7 ]"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   240
         Left            =   90
         TabIndex        =   27
         Top             =   150
         Width           =   6285
      End
   End
   Begin MSMask.MaskEdBox DescNota 
      DataField       =   "desconto"
      DataSource      =   "datPrimaryrs"
      Height          =   345
      Left            =   10005
      TabIndex        =   34
      Top             =   6450
      Width           =   1785
      _ExtentX        =   3149
      _ExtentY        =   609
      _Version        =   393216
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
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
      DataField       =   "totalbruto"
      DataSource      =   "datPrimaryrs"
      Height          =   300
      Left            =   9990
      TabIndex        =   31
      Top             =   5160
      Width           =   1785
      _ExtentX        =   3149
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$#,##0.00;-R$#,##0.00"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox Perdescnota 
      DataField       =   "percdesc"
      DataSource      =   "datPrimaryrs"
      Height          =   330
      Left            =   10005
      TabIndex        =   32
      Top             =   5805
      Width           =   1785
      _ExtentX        =   3149
      _ExtentY        =   582
      _Version        =   393216
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;-#,##0.00"
      PromptChar      =   "_"
   End
   Begin VB.Frame Frame10 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      Height          =   855
      Left            =   -450
      TabIndex        =   44
      Top             =   8145
      Width           =   12345
   End
   Begin VB.Label Label12 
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
      ForeColor       =   &H00C0FFFF&
      Height          =   270
      Left            =   6585
      TabIndex        =   38
      Top             =   6825
      Width           =   5235
   End
   Begin VB.Label Label11 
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
      ForeColor       =   &H00C0FFFF&
      Height          =   270
      Left            =   10005
      TabIndex        =   36
      Top             =   6210
      Width           =   1785
   End
   Begin VB.Label Label8 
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
      ForeColor       =   &H00C0FFFF&
      Height          =   270
      Left            =   9990
      TabIndex        =   35
      Top             =   4890
      Width           =   1800
   End
   Begin VB.Label Label4 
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
      ForeColor       =   &H00C0FFFF&
      Height          =   330
      Left            =   10005
      TabIndex        =   33
      Top             =   5520
      Width           =   1785
   End
End
Attribute VB_Name = "FrmUnificacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cControleCx As String, nCodigoCaixa As Integer, nObjetoCaixa As Integer
Private clDadosCotacao As New Collection
Private bJaInicializou As Boolean
Public clDadosClienteSelecionado As New Collection
Private Sub cmdAdd_Click()
On Error GoTo dkjsdkj


Exit Sub
dkjsdkj:
MsgBox Err.Description
End Sub

Private Sub cmdApagarForma_Click()
On Error GoTo skdjsk

Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgFormasDePagamento.DataSource

With rstTmp
     If .RecordCount > 0 Then
        If .AbsolutePosition > 0 Then
           If !AceitaCheque Then
               If Not urUnificacao_RegrasDeNegocio.Unificacao_FormaDePagamento_ChequesRecebidos_Eliminar(!CodigoForma) Then
                  MsgBox "Não foi possível excluir os dados complementares do(s) cheque(s)", vbInformation
               End If
           End If
           If urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Remover(!CodigoForma) Then
              AtualizarDadosFormaPagamento
           Else
               MsgBox "Não foi possível excluir a forma de pagamento", vbInformation
           End If
        End If
     End If
End With




Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
On Error GoTo sfkjskdfj

If MsgBox("Você deseja encerra o módulo de Unificação ?", vbQuestion + vbYesNo, "Unificação") = vbYes Then
   Unload Me
End If




Exit Sub
sfkjskdfj:
MsgBox Err.Description
End Sub

Private Sub cmdFecharFrameCotacoesPendentes_Click()
On Error GoTo djskdjsk
        frmListarCotacoes.Visible = False
        cmdListar.Caption = ">>"
Exit Sub
djskdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdListar_Click()
    On Error GoTo djskdjsk
        frmListarCotacoes.Visible = Not frmListarCotacoes.Visible
        If frmListarCotacoes.Visible Then
            cmdListar.Caption = "\/"
            If Not lst_CotacoesPendetes_UI Then
                MsgBox "Não foi possível iniciar a lista de cotações", vbExclamation
            Else
                lst_CotacoesPendetes.SetFocus
            End If
        Else
           cmdListar.Caption = ">>"
        End If
        
Exit Sub
djskdjsk:
MsgBox Err.Description

End Sub
Function AtualizaValoresDaUnificacao() As Boolean
On Error GoTo dskjk
Dim nValorTotalDesconto As Currency
Dim nValorTotalLiquido As Currency
Dim nDescontoUnificacao As Currency
Dim rstTmp As ADODB.Recordset


If Not dbgNotasUnificadas.DataSource Is Nothing Then
    Set rstTmp = urUnificacao_RegrasDeNegocio.Unificacao_NotasUnificadas_Listar
    With rstTmp
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                  nValorTotalDesconto = nValorTotalDesconto + !Desconto
                  nValorTotalLiquido = nValorTotalLiquido + !ValorLiquido
                  .MoveNext
            Wend
         End If
    End With
Else
    nValorTotalDesconto = 0
    nValorTotalLiquido = 0
End If


mskDescontoNotas = nValorTotalDesconto

If Len(Trim(DescNota)) = 0 Then
   nDescontoUnificacao = 0
Else
  nDescontoUnificacao = Round(CCur(DescNota), 2)
End If
totalbruto = nValorTotalLiquido
totalmov = Format(nValorTotalLiquido - nDescontoUnificacao, "R$ ###,##0.00  ")


vlinformado = Format(urUnificacao_RegrasDeNegocio.Unificacao_FormaDePagamento_SomarValores(), "R$ ###,##0.00 ")

vlAreceber = Format((nValorTotalLiquido - nDescontoUnificacao) - IIf(Trim(vlinformado) = "", 0, CCur(vlinformado)), "R$ ###,##0.00 ")

AtualizaValoresDaUnificacao = True

Exit Function
dskjk:
MsgBox Err.Description
Resume Next
End Function

Function ValorTotalDesconto2() As Currency
On Error GoTo dskjk
If Not dbgNotasUnificadas.DataSource Is Nothing Then
    Dim nValorTotal As Currency
    Dim rstTmp As ADODB.Recordset
    Set rstTmp = urUnificacao_RegrasDeNegocio.Unificacao_NotasUnificadas_Listar
    With rstTmp
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                  nValorTotal = nValorTotal + !Desconto
                  
                  Debug.Print !Desconto
                  .MoveNext
            Wend
         End If
    End With
Else
    nValorTotal = 0
End If

ValorTotalDesconto = nValorTotal

Exit Function
dskjk:
MsgBox Err.Description

End Function


Private Sub cmdRemoverNotaDaUnificacao_Click()
On Error GoTo ADJASKDJK
If Not dbgNotasUnificadas.DataSource Is Nothing Then
    Dim rstTmp As ADODB.Recordset
    Set rstTmp = dbgNotasUnificadas.DataSource
    With rstTmp
         If .AbsolutePosition > 0 Then
            Dim nCodigoNotaExcluida  As Long
            nCodigoNotaExcluida = !CodigoNota
            If Not urUnificacao_RegrasDeNegocio.Unificacao_NotasUnificadas_Excluir(nCodigoNotaExcluida) Then
               MsgBox "Não foi possível preencher o grid", vbExclamation
            Else
               If Not AtualizaValoresDaUnificacao() Then
                   MsgBox "Não foi possível atualizar os valores da unificação", vbExclamation
                   Exit Sub
               End If

               GridNotasUnificadas_Atualizar_UI
            End If
         End If
    End With
End If

Exit Sub
ADJASKDJK:
MsgBox Err.Description

End Sub
Private Sub GridNotasUnificadas_Atualizar_UI()
On Error GoTo DKFJDKJ

Dim rstTmp As ADODB.Recordset

Set rstTmp = urUnificacao_RegrasDeNegocio.Unificacao_NotasUnificadas_Listar()
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
         Set dbgNotasUnificadas.DataSource = rstTmp
     Else
         Set dbgNotasUnificadas.DataSource = Nothing
         Set dbgItens.DataSource = Nothing
     End If
End With

If Not AtualizaValoresDaUnificacao() Then
   MsgBox "Não foi possível atualizar os valores da unificação", vbExclamation
   Exit Sub
End If

If rstTmp.RecordCount > 0 Then rstTmp.MoveFirst
dbgNotasUnificadas.Refresh
dbgItens.Refresh


Exit Sub
DKFJDKJ:
MsgBox Err.Description
End Sub
Private Sub cmdSelecionarCotacoes_Click()
On Error GoTo skfjskdj


Dim clCotacoes As New Collection

Set clCotacoes = MontarLista_CotacoesSelecionadas()

If Not AtualizarRecordSet_NotasUnificadas(clCotacoes) Then
   MsgBox "Não foi possível atualizar o grid ", vbExclamation
   Exit Sub
Else
   GridNotasUnificadas_Atualizar_UI
End If

cmdListar.Caption = ">>"
frmListarCotacoes.Visible = False
Set clCotacoes = Nothing

Exit Sub
skfjskdj:
MsgBox Err.Description
End Sub
Private Function AtualizarRecordSet_NotasUnificadas(clCotacoes As Collection) As Boolean
On Error GoTo sjdksj

Dim rstDadosCotacao As ADODB.Recordset

Set rstDadosCotacao = urUnificacao_RegrasDeNegocio.Unificacao_ListaDadosCotacoes(clCotacoes)

With rstDadosCotacao
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
        
                  Set ueUnificacao_Entidade = New Unificacao.Entidade
                  With ueUnificacao_Entidade
                       .CodigoNota = CDbl(rstDadosCotacao!codigo)
                       .Desconto = CCur(rstDadosCotacao!Desconto)
                       .ValorBruto = CCur(rstDadosCotacao!ValorBruto)
                       .ValorLiquido = CCur(rstDadosCotacao!ValorLiquido)
                       .Vendedor = CStr(rstDadosCotacao!Vendedor)
                  End With
                  
                  If Not urUnificacao_RegrasDeNegocio.Unificacao_NotasUnificadas_Incluir(ueUnificacao_Entidade) Then Exit Function
                  
                  .MoveNext
        Wend
     End If
End With

AtualizarRecordSet_NotasUnificadas = True

Exit Function
sjdksj:
MsgBox Err.Description

End Function

Private Sub Command1_Click()

End Sub

Private Sub Command3_Click()

End Sub
Private Sub dbgFormasDePagamento_DblClick()
On Error GoTo sdjskj

Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgFormasDePagamento.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If !AceitaCheque Then
            Dim rstChequeCapturados As ADODB.Recordset
            Set rstChequeCapturados = CapturarDadosCheques(txtNomeCliente, "", , urUnificacao_RegrasDeNegocio.Unificacao_FormaDePagamento_ChequesRecebidos(!CodigoForma))
            If Not rstChequeCapturados Is Nothing Then
                If rstChequeCapturados.State <> 0 Then
                   urUnificacao_RegrasDeNegocio.Unificacao_FormaDePagamento_ChequesRecebidos_Definir !CodigoForma, rstChequeCapturados
                   AtualizarGridFormaPagamento_Parcelas
                
                End If
            End If
        End If
     End If
End With


Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Private Sub dbgFormasDePagamento_KeyPress(KeyAscii As Integer)
On Error GoTo djkjskd
Exit Sub

Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgFormasDePagamento.DataSource
With rstTmp
     If .RecordCount > 0 Then
        If .AbsolutePosition > 0 Then
            AcionarBuscaFormaDePagamento !Valor
        End If
     End If
End With



Exit Sub
djkjskd:
MsgBox Err.Description
End Sub

Private Sub dbgNotasUnificadas_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgNotasUnificadas_KeyPress(KeyAscii As Integer)
Form_KeyPress KeyAscii
End Sub

Private Sub dbgNotasUnificadas_KeyUp(KeyCode As Integer, Shift As Integer)
Form_KeyUp KeyCode, Shift
End Sub

Private Sub dbgNotasUnificadas_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dbgNotasUnificadas_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo ksjdaksjdk
Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgNotasUnificadas.DataSource
With rstTmp
    If .RecordCount > 0 Then
        If .AbsolutePosition > 0 Then
            If Not dbgItens_Preencher(!CodigoNota) Then
               MsgBox "Não foi possível obter a lista de itens", vbInformation
            End If
        End If
    Else
        Set dbgItens.DataSource = Nothing
    End If
End With

Exit Sub
ksjdaksjdk:
MsgBox Err.Description

End Sub

Private Sub dbgParcelas_DblClick()
On Error GoTo sdkjsk
Dim rstFormaPagamento As New ADODB.Recordset

Set rstFormaPagamento = dbgFormasDePagamento.DataSource
With rstFormaPagamento
     If .AbsolutePosition <= 0 Then Exit Sub
     If !AceitaCheque Then
        MsgBox "Parcela de Cheque não pode ser alterada neste grid. Selecione a forma de Pagamento no Grid Acima", vbInformation
        Exit Sub
    End If
End With

Dim rstTmp_Parcela As New ADODB.Recordset

Set rstTmp_Parcela = dbgParcelas.DataSource
With rstTmp_Parcela

     If .RecordCount > 0 And .AbsolutePosition > 0 Then
        Dim clDadosParcela As Collection
        Dim nPosicao As Integer
        nPosicao = rstTmp_Parcela.AbsolutePosition
        Set clDadosParcela = CapturarDados_Parcelas(!Data, !Valor)
        
        With clDadosParcela
             If .Count > 0 Then
                If urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Parcela_Alterar(rstTmp_Parcela!Parcela, CDate(clDadosParcela(1)), CCur(clDadosParcela(2))) Then
                   AtualizarGridFormaPagamento_Parcelas
                   rstTmp_Parcela.AbsolutePosition = nPosicao
                Else
                    MsgBox "Não foi possível alterar a parcela", vbInformation
                End If
             End If
        End With
     End If
     dbgParcelas.SetFocus
End With



Exit Sub
sdkjsk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgParcelas_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{ENTER}"
    MsgBox "TESTE"
    dbgParcelas_DblClick
End If
End Sub

Private Sub DescNota_GotFocus()
Perdescnota_GotFocus
End Sub

Private Sub DescNota_LostFocus()
On Error GoTo djsdkjsk


CalcularDescontoPercentual (2)

Exit Sub
djsdkjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo SDKSJK
If Not bJaInicializou Then
   If Not Inicializar_UI() Then Unload Me
   bJaInicializou = True
End If

Exit Sub
SDKSJK:
MsgBox Err.Description

End Sub
Private Function Inicializar_UI() As Boolean
On Error GoTo skdjaskdjk


If Not ConsultarCliente_Nome_Inicializa(n_CodigoLoja) Then
   MsgBox "Não foi possível iniciar a grid de busca do cliente", vbInformation
   Exit Function
End If

If Not ConsultarCotacao_Inicializar(n_CodigoLoja, CotacoesSelecionadas_dbgItens()) Then
   MsgBox "Não foi possível iniciar o grid de busca de cotações pendente", vbInformation
   Exit Function
End If

If Not ConsultarFormasPagamento_Inicializar(n_CodigoLoja, IIf(Trim(txtCodigoCliente) = "0", True, False)) Then
   MsgBox "Não foi possível iniciar o grid de busca de formas de pagamento", vbInformation
   Exit Function
End If

If Not CapturarDadosCheques_Iniciar(n_CodigoLoja) Then
    MsgBox "Não foi possível capturar os cheques na unificação", vbInformation
    Exit Function
End If

If Not urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Preparar() Then
   MsgBox "Não foi possível preparar as forma de pagamento", vbExclamation
   Exit Function
End If


Inicializar_UI = True

Exit Function
skdjaskdjk:
MsgBox Err.Description

End Function
Private Sub AcionarBuscaFormaDePagamento(Optional nValorEditado As Currency)
On Error GoTo sdjskj

Dim nValorAReceber As Currency
Dim nvlInformado As Currency
If Trim(vlAreceber) = "" Then
   nValorAReceber = 0
Else
   nValorAReceber = CCur(vlAreceber)
End If

nValorAReceber = nValorAReceber + nValorEditado

If Trim(vlinformado) = "" Then
   nvlInformado = 0
Else
   nvlInformado = CCur(vlinformado)
End If
If nvlInformado = 0 And nValorAReceber = 0 Then
   MsgBox "Não foi informado nenhum valor nesta unificação para possibilitar esta ação", vbExclamation
   Exit Sub
End If

If nValorAReceber > 0 Then
    Dim clFormaPagamento As New Collection
    If ConsultarFormasPagamento_Inicializar(n_CodigoLoja, IIf(Trim(txtCodigoCliente) = "0", True, False)) Then
        Set clFormaPagamento = maGrid_FormaPagto.Exibir_Form("", 0, True, True)
        With clFormaPagamento
             If .Count > 0 Then
                If Not urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Procurar(clFormaPagamento("Codigo")) Then
                   Dim nValorInformado As Currency
                   Dim dDataPrimeiroVencimento As Date
                   Dim bCapturarValoresComplementares As Boolean
                   
                   If Trim(clFormaPagamento("UtilizaCheque")) = "N" Then
                      bCapturarValoresComplementares = True
                      dDataPrimeiroVencimento = Date + clFormaPagamento(4)
                   End If
                   Dim clDadosCapturadosFormaPagamento As New Collection
                   Dim nNumeroParcelas As Integer
                   
                   Set clDadosCapturadosFormaPagamento = CapturarValorFormaDePagamento(clFormaPagamento("Descricao"), CCur(vlAreceber), bCapturarValoresComplementares, dDataPrimeiroVencimento)
                   
                   If clDadosCapturadosFormaPagamento.Count > 1 Then
                      nNumeroParcelas = clDadosCapturadosFormaPagamento(2)
                      dDataPrimeiroVencimento = clDadosCapturadosFormaPagamento(3)
                   ElseIf clDadosCapturadosFormaPagamento.Count = 1 Then
                      dDataPrimeiroVencimento = Date
                      nNumeroParcelas = 1
                   Else
                        Exit Sub
                   End If
                   nValorInformado = clDadosCapturadosFormaPagamento(1)
                   
                   If nValorInformado > 0 Then
                      If nValorInformado <= nValorAReceber Then
                         If nValorEditado > 0 Then
                            If Not urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Remover(clFormaPagamento("Codigo")) Then Exit Sub
                         End If
                         If urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Incluir(CInt(clFormaPagamento("Codigo")), clFormaPagamento("Descricao"), 0, nValorInformado, n_CodigoLoja, dDataPrimeiroVencimento, nNumeroParcelas, IIf(IsNull(clFormaPagamento("TEF")), "", clFormaPagamento("TEF")), IIf(IsNull(clFormaPagamento("Intervalo")), 0, clFormaPagamento("Intervalo")), clFormaPagamento("UtilizaCheque"), IIf(clFormaPagamento("Destino") = "Cheques Recebidos", True, False)) Then
                            If clFormaPagamento("Destino") = "Cheques Recebidos" Then
                               If Not PrepararColecaoDeCheques(clFormaPagamento("Codigo"), txtNomeCliente, "") Then
                                  MsgBox "Não foi possível capturar os dados do cheque", vbInformation
                               End If
                            End If
                            If Not AtualizarDadosFormaPagamento Then Exit Sub
                            'Chamada recursiva
                            If CCur(vlAreceber) > 0 And nValorInformado > 0 Then
                               AcionarBuscaFormaDePagamento
                               Exit Sub
                            End If
                         Else
                            MsgBox "Não foi possível inserir a forma de pagamento", vbExclamation
                         End If
                      Else
                        MsgBox "O VALOR informado para a forma de pagamento : [ " & clFormaPagamento("Descricao") & " ] é SUPERIOR AO SALDO RESTANTE", vbExclamation
                      End If
                   End If
                Else
                    MsgBox "A Forma de Pagamento: [ " & clFormaPagamento("Descricao") & " ]  já foi incluida nesta unificação", vbExclamation
                End If
             End If
        End With
    End If
Else
    MsgBox "Os valores a receber ja foram informado nesta unificação", vbExclamation, "Formas de Pagamento"
End If
Exit Sub
sdjskj:
MsgBox Err.Description
Resume Next

End Sub

Function PrepararColecaoDeCheques(nCodigoForma As Integer, cNomeCliente As String, cCPFCliente As String) As Boolean
On Error GoTo jsadhasjh

Dim rstDadosParcelas As New ADODB.Recordset
Dim rstDadosChequesCapturados As New ADODB.Recordset

Dim clDadosCheques As New Collection
Dim clCheque As Collection

Set rstDadosParcelas = urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Parcelas_Listar(nCodigoForma)
With rstDadosParcelas
     If .RecordCount > 0 Then
        While Not .EOF
                  Set clCheque = New Collection
                  
                  clCheque.Add rstDadosParcelas.Fields("Valor").Value, "Valor"
                  
                  clCheque.Add rstDadosParcelas.Fields("Data").Value, "Vencimento"
                  
                  clDadosCheques.Add clCheque
                  
                  .MoveNext
        Wend
     End If

End With

Set rstDadosChequesCapturados = CapturarDadosCheques(cNomeCliente, cCPFCliente, clDadosCheques)

If rstDadosChequesCapturados.State <> 0 Then
    If Not urUnificacao_RegrasDeNegocio.Unificacao_FormaDePagamento_ChequesRecebidos_Definir(nCodigoForma, rstDadosChequesCapturados) Then
       MsgBox "Não foi possível definir cheques recebidos", vbInformation
       Exit Function
    End If
End If

PrepararColecaoDeCheques = True

Exit Function
jsadhasjh:
MsgBox Err.Description


End Function

Function AtualizarDadosFormaPagamento() As Boolean
On Error GoTo sdkjsk

'vlinformado = urUnificacao_RegrasDeNegocio.Unificacao_FormaDePagamento_SomarValores()

'vlAreceber = CCur(totalmov) - CCur(vlinformado)

If Not AtualizaValoresDaUnificacao() Then Exit Function

If Not AtualizarGridFormaPagamento() Then Exit Function

If Not AtualizarGridFormaPagamento_Parcelas() Then Exit Function


AtualizarDadosFormaPagamento = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function

Function AtualizarGridFormaPagamento() As Boolean
On Error GoTo sdkjsk

Set dbgFormasDePagamento.DataSource = urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Listar()
dbgFormasDePagamento.Refresh

AtualizarGridFormaPagamento = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function

Function AtualizarGridFormaPagamento_Parcelas() As Boolean
On Error GoTo sdkjsk

Set dbgParcelas.DataSource = urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Parcelas_Listar()
dbgParcelas.Refresh

AtualizarGridFormaPagamento_Parcelas = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function

Function InserirFormaDePagamento(nCodigoFormaPagto As Integer, nCodigoLoja As Integer, nValor As Currency) As Boolean
On Error GoTo aksaksjak


Dim rstDetalhesForma As New ADODB.Recordset

Set rstDetalhesForma = urUnificacao_RegrasDeNegocio.Unificacao_FormaDePagamento_ConsultarDetalhes(nCodigoFormaPagto, nCodigoLoja)

With rstDetalhesForma
     If .RecordCount > 0 Then
        'If urUnificacao_RegrasDeNegocio.Unificacao_FormaPagtoCotacao_Incluir( !Codigo, !Descricao, 0, nValor, !AcionaTEF ) Then Exit Function
     End If
End With

InserirFormaDePagamento = True

Exit Function
aksaksjak:
MsgBox Err.Description
End Function
Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo kjsdkj

If KeyAscii = vbKeyReturn Then
   SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
       cmdClose_Click
End If


Exit Sub
kjsdkj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo fdfkdjk


If KeyCode = vbKeyF10 Then
   txtCodigoCliente.SetFocus
ElseIf KeyCode = vbKeyF12 Then
        txtCotacao.SetFocus
ElseIf KeyCode = vbKeyF11 Then
        dbgNotasUnificadas.SetFocus
ElseIf KeyCode = vbKeyF7 Then
         AcionarBuscaFormaDePagamento
    
End If


Exit Sub
fdfkdjk:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo skdjskj


If Not Inicializar_Conexao_Unificacao() Then
    MsgBox "Não foi possível inicializar conexão com o servidor.", vbExclamation
    Unload Me
    Exit Sub
End If

'Set dDaoDinnamusGeral = urUnificacao_RegrasDeNegocio.ConexaoDAO()

If Not AbrirUnificacao() Then
   MsgBox "Não foi possível abrir a unificação", vbExclamation
   Unload Me
End If




Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Function lst_CotacoesPendetes_UI() As Boolean
On Error GoTo skdjskj

Dim clCotacoesSelecionadas As New Collection
Dim rstTmp As ADODB.Recordset

Set clCotacoesSelecionadas = CotacoesSelecionadas_dbgItens()

Set rstTmp = urUnificacao_RegrasDeNegocio.Unificacao_ListarCotacoesPendentes(Date, clCotacoesSelecionadas)
lst_CotacoesPendetes.Clear
With rstTmp
    If .RecordCount > 0 Then
        .MoveFirst
        
        While Not .EOF
                   lst_CotacoesPendetes.AddItem maMetodosAuxiliares.Padl(!codigo, 10, ".") & maMetodosAuxiliares.Padl(Format(!Valor, "R$ ###,###,##0.00"), 20, " ")
                  .MoveNext
        Wend
    End If
    
End With

lst_CotacoesPendetes_UI = True

Exit Function
skdjskj:
MsgBox Err.Description
Resume Next '

End Function


Function MontarLista_CotacoesSelecionadas() As Collection
On Error GoTo skdjskj

Dim clLista As New Collection

For i = 0 To lst_CotacoesPendetes.ListCount - 1
    If lst_CotacoesPendetes.Selected(i) Then
        clLista.Add Trim(Replace(Mid(lst_CotacoesPendetes.List(i), 1, InStr(lst_CotacoesPendetes.List(i), "R$") - 1), ".", ""))
    End If
Next


Set MontarLista_CotacoesSelecionadas = clLista

Exit Function
skdjskj:
MsgBox Err.Description
'

End Function
Function Grids_Preencher(clCotacoes As Collection) As Boolean
On Error GoTo skdjskj


If Not dbgNotasUnificadas_Preencher(clCotacoes) Then Exit Function

Grids_Preencher = True

Exit Function
skdjskj:
MsgBox Err.Description


End Function


Function dbgItens_Preencher(nCodigoVenda As Long) As Boolean
On Error GoTo skdjskj


Set dbgItens.DataSource = urUnificacao_RegrasDeNegocio.Unificacao_ListaDadosCotacoes_Itens(nCodigoVenda)


dbgItens_Preencher = True

Exit Function
skdjskj:
MsgBox Err.Description
'

End Function
Function dbgNotasUnificadas_Preencher(clCotacoes As Collection) As Boolean
On Error GoTo skdjskj


If clCotacoes.Count > 0 Then
    Set dbgNotasUnificadas.DataSource = urUnificacao_RegrasDeNegocio.Unificacao_ListaDadosCotacoes(clCotacoes)
Else
    Set dbgNotasUnificadas.DataSource = Nothing
    dbgNotasUnificadas.Refresh
    Set dbgItens.DataSource = Nothing
    dbgItens.Refresh
End If


dbgNotasUnificadas_Preencher = True

Exit Function
skdjskj:
MsgBox Err.Description
'

End Function


Function CotacoesSelecionadas_dbgItens(Optional nCodigoNotaExcluida As Long) As Collection
On Error GoTo kjskdjsk
Dim rstTmp As ADODB.Recordset
Dim clCotacao As New Collection

If Not dbgNotasUnificadas.DataSource Is Nothing Then
    Set rstTmp = dbgNotasUnificadas.DataSource
    Set rstTmp = rstTmp.Clone
    With rstTmp
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                  If nCodigoNotaExcluida <> !CodigoNota Then
                     clCotacao.Add CStr(!CodigoNota)
                  End If
                  .MoveNext
            Wend
         End If
    End With
End If

Set CotacoesSelecionadas_dbgItens = clCotacao

Exit Function
kjskdjsk:
MsgBox Err.Description
End Function

Private Sub imgConsultar_DblClick()
On Error GoTo ksjdskj

If IsNumeric(txtCotacao) Then
   If urUnificacao_RegrasDeNegocio.Unificacao_VerificarExistenciaCotacao(txtCotacao) Then
      Dim clCotacoesSelecionadas As New Collection
      Set clCotacoesSelecionadas = CotacoesSelecionadas_dbgItens()
      clCotacoesSelecionadas.Add (txtCotacao)
   Else
      MsgBox ""
   End If
End If



Exit Sub
ksjdskj:
MsgBox Err.Description
End Sub

Private Function AbrirUnificacao() As Boolean
On Error GoTo ksjdskj

Dim clDadosClientePadrao As Collection
Set clDadosClientePadrao = maMetodosAuxiliares.RetornaClientePadrao(n_CodigoLoja)

txtCodigoCliente = clDadosClientePadrao(1)
txtNomeCliente = clDadosClientePadrao(2)
txtData = Date
txtHora = Time


If Not AtualizaDadosClienteSelecionado(clDadosClientePadrao) Then Exit Function



AbrirUnificacao = True

Exit Function
ksjdskj:
MsgBox Err.Description

End Function
Function AtualizaDadosClienteSelecionado(ByVal clDados As Collection) As Boolean
On Error GoTo akdjaskdja
If Not clDados Is Nothing Then
    If clDados.Count > 0 Then
        Set clDadosClienteSelecionado = clDados
        AtualizaDadosClienteSelecionado = True
    End If
End If

Exit Function
akdjaskdja:
MsgBox Err.Description
End Function



 

Private Sub Perdescnota_GotFocus()
On Error GoTo skdjskjk

If Not IsNumeric(totalbruto) Or Trim(totalbruto) = "0" Then
    MsgBox "Não existem valores informados na unificação para possibilitarem desconto", vbExclamation, "Unificação"
    txtCotacao.SetFocus
End If

Exit Sub
skdjskjk:
MsgBox Err.Description

End Sub

Private Sub Perdescnota_LostFocus()
On Error GoTo djskdjk

If CalcularDescontoPercentual(1) Then
   DescNota.SetFocus
End If


Exit Sub
djskdjk:
MsgBox Err.Description

End Sub

Function CalcularDescontoPercentual(nTipo As Integer) As Boolean
On Error GoTo sdsjdksjk

Dim nTotalBruto As Currency
Dim nValorDesconto As Currency
Dim nPercDesconto As Currency

If IsNumeric(totalbruto) Then
   nTotalBruto = CCur(totalbruto)
Else
   nTotalBruto = 0
End If

If nTotalBruto > 0 Then
    If nTipo = 1 Then 'Percentual
        If IsNumeric(Perdescnota) Then
           nPercDesconto = Perdescnota
           If nPercDesconto < 100 Then
              nValorDesconto = nTotalBruto * (nPercDesconto / 100)
              DescNota = nValorDesconto
           Else
              MsgBox "Não é possível inserir um desconto acima de 99%", vbInformation, "Unificação"
              Perdescnota = "0"
              DescNota = "0"
              Perdescnota.SetFocus
           End If
        Else
           Perdescnota = 0
           DescNota = 0
        End If
    Else 'Valor
        If IsNumeric(DescNota) Then
            If CCur(DescNota) < nTotalBruto Then
                nValorDesconto = CCur(DescNota)
                nPercDesconto = (nValorDesconto * 100) / nTotalBruto
                Perdescnota = nPercDesconto
            Else
                MsgBox "Não é possível inserir um desconto igual ou superior ao valor da nota", vbInformation, "Unificação"
                Perdescnota = "0"
                DescNota = "0"
                DescNota.SetFocus
            End If
            
        Else
            Perdescnota = 0
            DescNota = 0
        End If
    End If
    
    AtualizaValoresDaUnificacao
    CalcularDescontoPercentual = True
End If


Exit Function
sdsjdksjk:
MsgBox Err.Description
Resume Next

End Function
Private Sub txtCodigoCliente_GotFocus()
txtNomeCliente.SelLength = Len(txtNomeCliente)
txtCodigoCliente.SelLength = Len(txtCodigoCliente)
End Sub

Private Sub txtCodigoCliente_LostFocus()
On Error GoTo sdskdjk

If Not IsNumeric(txtCodigoCliente) Then
   txtCodigoCliente = "0"
   txtNomeCliente = "** Consumidor **"
Else

   If clDadosClienteSelecionado("Codigo") <> txtCodigoCliente Then
      If Not Consultar_Cliente(txtCodigoCliente, "Codigo") Then
         MsgBox "Cliente não localizado !!!!", vbExclamation
         txtCodigoCliente.SetFocus
      End If
   End If
End If


Exit Sub
sdskdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtCotacao_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub txtCotacao_KeyPress(KeyAscii As Integer)
On Error GoTo sdjskdj

If KeyAscii = vbKeyReturn Then
   If IsNumeric(txtCotacao) Then
      Dim clCotacao As New Collection
      Dim rstTmp As ADODB.Recordset
      clCotacao.Add (txtCotacao)
      
      Set rstTmp = urUnificacao_RegrasDeNegocio.Unificacao_ListaDadosCotacoes(clCotacao)
      
      With rstTmp
           .MoveFirst
           
      End With
      
   Else
        If Len(Trim(txtCotacao)) = 0 Then
            If Not ConsultarCotacao_Inicializar(n_CodigoLoja, CotacoesSelecionadas_dbgItens()) Then
                MsgBox "Não foi possível inicializar a consulta de cotação", vbInformation
            Else
                KeyAscii = 0
                Set clDadosCotacao = ConsultarCotacao_Consultar()
                With clDadosCotacao
                     If .Count > 0 Then
                        Set ueUnificacao_Entidade = New Entidade
                        With ueUnificacao_Entidade
                              .CodigoNota = clDadosCotacao("CODIGO")
                              .Desconto = IIf(IsNull(clDadosCotacao("Desconto")), 0, clDadosCotacao("Desconto"))
                              .ValorBruto = IIf(IsNull(clDadosCotacao("TOTALBRUTO")), 0, clDadosCotacao("TOTALBRUTO"))
                              .ValorLiquido = IIf(IsNull(clDadosCotacao("LIQUIDO")), 0, clDadosCotacao("LIQUIDO"))
                              .Vendedor = clDadosCotacao("NOME")
                        End With
                        If Not urUnificacao_RegrasDeNegocio.Unificacao_NotasUnificadas_Incluir(ueUnificacao_Entidade) Then Exit Sub
                        
                        GridNotasUnificadas_Atualizar_UI
                        
                        dbgNotasUnificadas.Refresh
                     End If
                End With
                txtCotacao.SetFocus
            End If
        End If
   End If
   'if urUnificacao_RegrasDeNegocio.Unificacao_ListaDadosCotacoes()
Else
    Form_KeyPress KeyAscii
End If



Exit Sub
sdjskdj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtCotacao_KeyUp(KeyCode As Integer, Shift As Integer)
Form_KeyUp KeyCode, Shift
End Sub

Private Sub txtCotacao_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub txtNomeCliente_GotFocus()
Me.KeyPreview = False
txtNomeCliente.SelStart = 0
txtNomeCliente.SelLength = Len(txtNomeCliente)

End Sub

Private Sub txtNomeCliente_KeyPress(KeyAscii As Integer)
On Error GoTo dkjsdks

If KeyAscii = 13 Then
    
   SendKeys "{tab}"
   
Else
    Form_KeyPress KeyAscii
End If

Exit Sub
dkjsdks:
MsgBox Err.Description


End Sub

Private Sub txtNomeCliente_KeyUp(KeyCode As Integer, Shift As Integer)
'Form_KeyUp KeyCode, Shift
End Sub

Private Sub txtNomeCliente_LostFocus()
On Error GoTo dkjsdks

Me.KeyPreview = True

If Len(Trim(txtNomeCliente)) > 0 Then
    If clDadosClienteSelecionado("Nome") <> txtNomeCliente Then
       If Not Consultar_Cliente(txtNomeCliente, "Nome") Then
          txtNomeCliente.SetFocus
        Else
            txtCotacao.SetFocus
        End If
    End If
End If




Exit Sub
dkjsdks:
MsgBox Err.Description
End Sub
Function Consultar_Cliente(cTextoBusca As String, cTipobusca As String) As Boolean
On Error GoTo dfkjdk
Dim clDadosCliente As New Collection
Dim clDados As New Collection

If cTipobusca = "Codigo" Then
   
   Set clDados = ConsultarCliente_Codigo(CDbl(cTextoBusca), n_CodigoLoja)
      
ElseIf cTipobusca = "Nome" Then
   
       Set clDados = ConsultarCliente_Nome(cTextoBusca, n_CodigoLoja)
End If

If clDados.Count > 0 Then
   clDadosCliente.Add clDados(1), "Codigo"
   clDadosCliente.Add clDados(2), "Nome"
   If AtualizaDadosClienteSelecionado(clDadosCliente) Then
      txtCodigoCliente = clDadosClienteSelecionado("Codigo")
      txtNomeCliente = clDadosClienteSelecionado("Nome")
      Consultar_Cliente = True
   End If
Else
   txtCodigoCliente = clDadosClienteSelecionado("Codigo")
   txtNomeCliente = clDadosClienteSelecionado("Nome")
End If


Exit Function
dfkjdk:
MsgBox Err.Description
Resume Next
End Function

