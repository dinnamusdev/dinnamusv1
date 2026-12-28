VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form Inventario 
   BackColor       =   &H00DDEEF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inventario"
   ClientHeight    =   8520
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11910
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Inventario.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8520
   ScaleWidth      =   11910
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame framePesquisar 
      Caption         =   "Pesquisar Item Digitado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1065
      Left            =   885
      TabIndex        =   43
      Top             =   7320
      Visible         =   0   'False
      Width           =   5385
      Begin VB.OptionButton opPesquisaContagem 
         Caption         =   "Pesq. Contagem"
         Height          =   240
         Left            =   165
         TabIndex        =   48
         Top             =   315
         Value           =   -1  'True
         Width           =   2070
      End
      Begin VB.TextBox txtPesquisarNome 
         Height          =   315
         Left            =   2700
         TabIndex        =   47
         Top             =   660
         Width           =   2460
      End
      Begin VB.TextBox txtCodigo 
         Height          =   315
         Left            =   900
         TabIndex        =   45
         Top             =   660
         Width           =   1020
      End
      Begin VB.Label Label15 
         Caption         =   "Nome"
         Height          =   255
         Left            =   1965
         TabIndex        =   46
         Top             =   705
         Width           =   825
      End
      Begin VB.Label Localizar 
         Caption         =   "C..Barra"
         Height          =   255
         Left            =   135
         TabIndex        =   44
         Top             =   675
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdDesfazer 
      Caption         =   "&Desfazer Invent"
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
      Left            =   270
      Style           =   1  'Graphical
      TabIndex        =   49
      Top             =   8115
      Width           =   1545
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Inventario.frx":1CFA
      Height          =   3600
      Left            =   120
      TabIndex        =   23
      Top             =   960
      Width           =   11325
      _ExtentX        =   19976
      _ExtentY        =   6350
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   14481914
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
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "Itens do Inventário"
      ColumnCount     =   5
      BeginProperty Column00 
         DataField       =   "codigobarra"
         Caption         =   "Codigo de Barra"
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
      BeginProperty Column02 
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
      BeginProperty Column03 
         DataField       =   "tam"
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
      BeginProperty Column04 
         DataField       =   "qt"
         Caption         =   "Qt"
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
            ColumnWidth     =   1844,787
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   5715,213
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   1124,787
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            ColumnWidth     =   884,976
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command7 
      Caption         =   "&Remover Invent."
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
      Height          =   315
      Left            =   270
      Style           =   1  'Graphical
      TabIndex        =   42
      Top             =   7785
      Width           =   1545
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   6
      Left            =   3075
      Locked          =   -1  'True
      TabIndex        =   41
      Top             =   135
      Width           =   5745
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Adicionar Produto - F5"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   120
      TabIndex        =   39
      Top             =   4680
      Width           =   3375
      Begin VB.TextBox Text1 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   2
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   3135
      End
   End
   Begin VB.TextBox computador 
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
      Left            =   8355
      MaxLength       =   2
      TabIndex        =   5
      Top             =   540
      Width           =   495
   End
   Begin MSMask.MaskEdBox MaskEdBox1 
      Height          =   330
      Left            =   5595
      TabIndex        =   7
      Top             =   525
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   582
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   0
      Left            =   1785
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   150
      Width           =   780
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Index           =   4
      Left            =   10380
      TabIndex        =   30
      Top             =   510
      Width           =   1275
   End
   Begin VB.TextBox status 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   10380
      TabIndex        =   31
      Top             =   165
      Width           =   1275
   End
   Begin MSDataGridLib.DataGrid DBGRID5 
      Bindings        =   "Inventario.frx":1D14
      Height          =   1905
      Left            =   75
      TabIndex        =   12
      Top             =   5415
      Visible         =   0   'False
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   3360
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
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
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3479,811
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   720
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid gradedeprodutos 
      Bindings        =   "Inventario.frx":1D2B
      Height          =   1905
      Left            =   5865
      TabIndex        =   13
      Top             =   5415
      Visible         =   0   'False
      Width           =   5880
      _ExtentX        =   10372
      _ExtentY        =   3360
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16352576
      ForeColor       =   16777215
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
         DataField       =   "COR"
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
         Caption         =   "Tam."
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
         DataField       =   "referencia"
         Caption         =   "Ref."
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
         DataField       =   "estoqueinicial"
         Caption         =   "Estoque"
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
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnWidth     =   975,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   854,929
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1725,165
         EndProperty
         BeginProperty Column03 
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command5 
      Caption         =   "Zerar Estoque"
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
      Height          =   765
      Left            =   8520
      Picture         =   "Inventario.frx":1D3F
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   7560
      Width           =   1335
   End
   Begin VB.CommandButton Command4 
      Caption         =   "&Imprimir Inv."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   7080
      Picture         =   "Inventario.frx":43C1
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   7560
      Width           =   1335
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00D9EEF2&
      Caption         =   "F4 - Apagar Item"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   9630
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4560
      Width           =   1815
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Consultar Inventário - F8"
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
      Height          =   850
      Left            =   1920
      TabIndex        =   27
      Top             =   7470
      Width           =   3435
      Begin VB.TextBox Text1 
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
         Index           =   5
         Left            =   1560
         TabIndex        =   2
         Top             =   405
         Width           =   975
      End
      Begin VB.CommandButton btConsultaInv 
         BackColor       =   &H00DCF9FA&
         Height          =   450
         Left            =   2640
         Picture         =   "Inventario.frx":6883
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   285
         Width           =   630
      End
      Begin VB.TextBox Text1 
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
         Index           =   3
         Left            =   140
         TabIndex        =   1
         Top             =   405
         Width           =   1320
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Computador"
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
         Left            =   1560
         TabIndex        =   38
         Top             =   195
         Width           =   1050
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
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
         Left            =   140
         TabIndex        =   37
         Top             =   200
         Width           =   600
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Processar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   5640
      Picture         =   "Inventario.frx":857D
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   7560
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Novo Inventário"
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
      Left            =   270
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   7455
      Width           =   1545
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDEEF2&
      Caption         =   "Quantidade Automatica - F6"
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
      Height          =   735
      Left            =   3600
      TabIndex        =   24
      Top             =   4680
      Width           =   2700
      Begin VB.OptionButton Option2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Não"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   1560
         TabIndex        =   10
         Top             =   330
         Width           =   1050
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00DDECEE&
         Caption         =   "Sim"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   240
         TabIndex        =   9
         Top             =   330
         Value           =   -1  'True
         Width           =   735
      End
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Index           =   1
      Left            =   1770
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   555
      Width           =   2145
   End
   Begin MSAdodcLib.Adodc grade 
      Height          =   330
      Left            =   2580
      Top             =   1635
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
   Begin MSAdodcLib.Adodc produtos 
      Height          =   330
      Left            =   2580
      Top             =   1635
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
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
      RecordSource    =   "select * from cadproduto where codigo=null"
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
   Begin VB.TextBox CHAVEUNICA 
      Alignment       =   2  'Center
      DataField       =   "Codigo"
      DataSource      =   "produtos"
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
      Left            =   2580
      TabIndex        =   28
      Top             =   1635
      Visible         =   0   'False
      Width           =   1080
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "Inventario.frx":AE14
      Height          =   1545
      Left            =   150
      TabIndex        =   25
      Top             =   5760
      Width           =   11595
      _ExtentX        =   20452
      _ExtentY        =   2725
      _Version        =   393216
      BackColor       =   14481914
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
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "codbarra"
         Caption         =   "Cod.Barra"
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
      BeginProperty Column02 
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
      BeginProperty Column03 
         DataField       =   "tam"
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
      BeginProperty Column04 
         DataField       =   "qtestoque"
         Caption         =   "Est.Atual"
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
         DataField       =   "qtinvet"
         Caption         =   "Invent."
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
         DataField       =   "qtdif"
         Caption         =   "Qt.Dif."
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
            ColumnWidth     =   1335,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   4394,835
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1184,882
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   900,284
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox MaskEdBox2 
      DataField       =   "datafim"
      DataSource      =   "dadosinv"
      Height          =   360
      Left            =   10185
      TabIndex        =   20
      Top             =   5460
      Width           =   1545
      _ExtentX        =   2725
      _ExtentY        =   635
      _Version        =   393216
      PromptChar      =   "_"
   End
   Begin Crystal.CrystalReport relinv 
      Left            =   2580
      Top             =   1635
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
      WindowShowRefreshBtn=   -1  'True
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Atualizar Estoque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   9975
      Picture         =   "Inventario.frx":AE2C
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   7560
      Width           =   1455
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   800
      Left            =   2640
      Top             =   1680
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Filial"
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
      Left            =   2610
      TabIndex        =   40
      Top             =   180
      Width           =   360
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Resp. Inventario"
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
      Left            =   300
      TabIndex        =   22
      Top             =   585
      Width           =   1335
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Computador"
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
      Height          =   240
      Left            =   7305
      TabIndex        =   33
      Top             =   585
      Width           =   1050
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Inicio do Inventário"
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
      Left            =   4020
      TabIndex        =   19
      Top             =   600
      Width           =   1560
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cod. Inventario"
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
      Left            =   315
      TabIndex        =   18
      Top             =   195
      Width           =   1245
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Itens Contados"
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
      Height          =   195
      Left            =   8985
      TabIndex        =   29
      Top             =   660
      Width           =   1305
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Status"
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
      Height          =   195
      Left            =   9585
      TabIndex        =   32
      Top             =   195
      Width           =   570
   End
   Begin VB.Label Label12 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   885
      Left            =   120
      TabIndex        =   35
      Top             =   60
      Width           =   8790
   End
   Begin VB.Label Label10 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   975
      Left            =   150
      TabIndex        =   34
      Top             =   7440
      Width           =   11595
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00DCF9FA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Resultado do Inventario"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   140
      TabIndex        =   26
      Top             =   5460
      Width           =   7335
   End
   Begin VB.Label Label8 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   885
      Left            =   8925
      TabIndex        =   36
      Top             =   45
      Width           =   2850
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00DCF9FA&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Data do Processamento:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   7470
      TabIndex        =   21
      Top             =   5460
      Width           =   2700
   End
End
Attribute VB_Name = "Inventario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cQueryFiltro As String
Public clInventarioEmDigitacao As New clInventario
Dim lConsulta As String

Private Sub Atalhos(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjsdk

    If KeyCode = vbKeyF2 Then
        
    ElseIf KeyCode = vbKeyF3 Then
        
    ElseIf KeyCode = vbKeyF4 Then
        Command3_Click
    ElseIf KeyCode = vbKeyF5 Then
        Text1(2).SelLength = Len(Text1(2).Text)
        Text1(2).SetFocus
    ElseIf KeyCode = vbKeyF6 Then
        If Option1.Value = True Then
            Option1.SetFocus
        Else
            Option2.SetFocus
        End If
    ElseIf KeyCode = vbKeyF7 Then
        DataGrid1.SetFocus
    
    ElseIf KeyCode = vbKeyF8 Then
        Text1(3).SetFocus
    ElseIf KeyCode = vbKeyEscape Then
        
    End If
Exit Sub
dkjsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btConsultaInv_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub cmdDesfazer_Click()
On Error GoTo kjskdjsk

Dim cInv As String
cInv = InputBox("Digite o código do inventário", "DESFAZER INVENTÁRIO")
If Not IsNumeric(cInv) Then
    Exit Sub
End If
Dim rstTmp As New ADODB.Recordset

Set rstTmp = cnConexaoUniversal.Execute("select isnull(FEito,'') feito from dadosinvent where  codigo=" & cInv)
If rstTmp.RecordCount > 0 Then
    If rstTmp.Fields("feito").Value <> "P" Then
        MsgBox "A OPERAÇÃO DE DESFAZER SOMENTE PODERÁ SER REALIZADA EM INVENTÁRIOS JA PROCESSADOS", vbExclamation, "INVENTÁRIO NÃO PROCESSADO"
    Else
        Set rstTmp = cnConexaoUniversal.Execute("select isnull(max(codigo),0) UltimoInventario from dadosinvent where loja =" & Form1.lojaAtual.Recordset!codigo)
        If rstTmp.Fields("UltimoInventario").Value <> CDbl(cInv) Then
            MsgBox "A OPERAÇÃO DE DESFAZER SOMENTE PODERÁ SER REALIZADA NO ULTIMO INVENTÁRIO PROCESSADO", vbExclamation, "DESFAZER INVENTÁRIO"
            Exit Sub
        End If
        If VerificaAcesso("ExcluirInvDigitado", CInt(CodUsuario)) = 0 Then
           MsgBox "Você não possui permissão de executar esta função", vbInformation, Me.Caption
        Else
            If MsgBox("TODA A MOVIMENTAÇÃO DE ESTOQUE GERADO POR ESTE INVENTÁRIO SERÁ CANCELADA." & vbCrLf & "UMA VEZ DESFEITO O INVENTARIO SERÁ RE-ABERTO PARA EDIÇÃO" & vbCrLf & vbCrLf & "DESEJA REALMENTE DESFAZER O INVENTÁRIO [ " & cInv & " ] ?", vbQuestion + vbYesNo, "DESFAZER INVENTÁRIO") = vbYes Then
                If Inventario_Desfazer(CDbl(cInv)) Then
                    MsgBox "INVENTÁRIO DESFEITO COM SUCESSO." & vbCrLf & vbCrLf & " A CONTAGEM ESTA RE-ABERTA PARA EDIÇÃO", vbInformation
                Else
                    MsgBox "O INVENTÁRIO NÃO PODE SER DESFEITO", vbExclamation
                End If
            End If
        End If
    End If
    
Else
    MsgBox "INVENTÁRIO NÃO LOCALIZADO", vbExclamation
End If

Exit Sub
kjskdjsk:
MsgBox Err.Description


End Sub

Private Sub Command1_Click()
            On Error GoTo sjkskjsd
            Timer1.Enabled = False
            
            clInventarioEmDigitacao.codigo = 0
            
            InventarioInclusao.Show 1
            
            If clInventarioEmDigitacao.codigo > 0 Then
               limpar_Campos
               Text1(0) = clInventarioEmDigitacao.codigo
               Text1(6) = clInventarioEmDigitacao.NomeFilial
               Text1(1) = clInventarioEmDigitacao.Responsavel
               MaskEdBox1 = clInventarioEmDigitacao.DataInicio
               computador.SetFocus
               Command7.Enabled = True
               Command1.Enabled = False
               AtualizaGridItens clInventarioEmDigitacao.codigo, 1
               status = "Aberto"
               Timer1.Enabled = True
               
            End If
                       
             
            
Exit Sub
sjkskjsd:
MsgBox Err.Description
End Sub
Sub AtualizaGridItens(nCodigoInventario As Long, nComputador As Integer, Optional bMostrarTudo As Boolean)
On Error GoTo skdjsk
Dim tmp_rst As New ADODB.Recordset

tmp_rst.Open "select " & IIf(bMostrarTudo, "", "top 12") & " * from itensinvent where codigoinventario=" & nCodigoInventario & "and computador=" & nComputador & " ORDER BY IDUNICO DESC ", cnConexaoUniversal, adOpenDynamic, adLockBatchOptimistic

Set DataGrid1.DataSource = tmp_rst


Exit Sub
skdjsk:
MsgBox Err.Description

End Sub
Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command2_Click()
On Error GoTo sjdskd
   
    If Not Command2.Enabled Then Exit Sub
    
    If Len(Trim(Text1(4))) = 0 Then
       MsgBox "Não existem itens para o executar esta operação ", vbInformation, Me.Caption
       Exit Sub
    Else
       If Int(Text1(4)) = 0 Then
          MsgBox "Não existem itens para o executar esta operação ", vbInformation, Me.Caption
          Exit Sub
       End If
    End If
     
    
    
    Timer1.Enabled = False
    DoEvents
    Me.Enabled = False
    Command2.Enabled = False
    Command2.Caption = "Aguarde..."
    Dim bRetornoAcao As Boolean
    bRetornoAcao = Processar_Inventario(Text1(0))
          
     
    Command2.Caption = "Processar"
    Command2.Enabled = True
    Me.Enabled = True
    If bRetornoAcao Then
       AtualizaGridResultado Text1(0)
       MsgBox "Inventario processado com sucesso !!!!", vbInformation, "Processamento OK"
    Else
       MsgBox "Não foi possível processar o inventario." & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "Processamento não realizado"
    End If
    
    Exit Sub
sjdskd:
    MsgBox Err.Description
    Resume Next
    
End Sub
Sub AtualizaGridResultado(nCodigoInventario As Long)
On Error GoTo sdkjsdjk


Set DataGrid2.DataSource = cnConexaoUniversal.Execute("Select * from resultadoinv where codigoinvent =" & nCodigoInventario)


Exit Sub
sdkjsdjk:
MsgBox Err.Description

End Sub


Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub
 
Private Sub Command3_Click()
On Error GoTo skjsjksdk
    Timer1.Enabled = False
     
    AtualizaGridItens IIf(Len(Trim(Text1(0))) = 0, 0, Text1(0)), IIf(Len(Trim(computador)) = 0, 0, computador), True
    cQueryFiltro = ""
    DataGrid1.Top = 75
    DataGrid1.Height = 7215
    DataGrid1.Caption = "ITENS DO INVENTÁRIO. <<Pressione ESC para fechar a grade>>"
    
    Command2.Enabled = False
    Command4.Enabled = False
    Timer1.Enabled = False
    Command6.Enabled = False
    btConsultaInv.Enabled = False
    MsgBox "Selecione o item, e pressione DELETE para remove-lo da contagem", vbInformation, "Exclusão de Item"
    DataGrid1.SetFocus
    framePesquisar.Visible = True
Exit Sub
skjsjksdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command3_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command4_Click()
On Error GoTo dkjdfjk
    
    If Not IsNumeric(Text1(0)) Then
       MsgBox "Esta operação não é permitida sem um inventario aberto", vbInformation, Me.Caption
       Exit Sub
    End If
    AtualizaGridResultado Text1(0)
    Dim tmpRst_resultado As New ADODB.Recordset
    Set tmpRst_resultado = DataGrid2.DataSource
    If tmpRst_resultado.RecordCount = 0 Then
       MsgBox "Não existe resultado gerado pelo inventário ", vbInformation, Me.Caption
       Exit Sub
    End If
    Dim nCodigoTabelaPreco As Integer
    nCodigoTabelaPreco = SelecionaTabelaPreco(RetornaCodigoLojaMatriz)
    
    If nCodigoTabelaPreco = 0 Then
       MsgBox "É necessário informar uma tabela de preço para exibição do relatorio", vbInformation, Me.Caption
       Exit Sub
    End If
    
    
    relinv.ReportFileName = "inventario.rpt"
  
    LogarRelatorio relinv
     
    relinv.ParameterFields(0) = "TabelaDePreco;" & nCodigoTabelaPreco & ";true"
    relinv.SelectionFormula = "{resultadoinv.codigoinvent}=" & Text1(0) & " and {tabeladepreco.codigo}={?TabelaDePreco} "
    
    relinv.Action = 1
Exit Sub
dkjdfjk:
MsgBox Err.Description
Resume Next
End Sub
Function SelecionaTabelaPreco(nLoja As Integer) As Integer
On Error GoTo skdskj
Dim cRetorno As String
Dim rst_TabelaDePreco As ADODB.Recordset
Dim cMensagem As String
Set rst_TabelaDePreco = SelecionaTabelaPreco_ListaTabelas_SQL(nLoja)

If rst_TabelaDePreco.RecordCount = 0 Then
   Exit Function
Else
   With rst_TabelaDePreco
        .MoveFirst
        If .RecordCount <> 1 Then
            While Not .EOF
                       cMensagem = cMensagem & "(" & Trim(Str(!codigo)) & ") - " & !descricao & vbCrLf
                      .MoveNext
            Wend
            cRetorno = InputBox("Selecione uma da(s) tabela(s) Abaixo:" & vbCrLf & vbCrLf & cMensagem, "Escolha a tabela de Preço Base do Inventário")
        Else
            cRetorno = !codigo
        End If
   End With
   
   If Not IsNumeric(cRetorno) Then cRetorno = 0
End If

SelecionaTabelaPreco = cRetorno

Exit Function
skdskj:
MsgBox Err.Description
 
End Function
Function SelecionaTabelaPreco_ListaTabelas_SQL(nLoja As Integer) As ADODB.Recordset
On Error GoTo dsjkjks


Set SelecionaTabelaPreco_ListaTabelas_SQL = cnConexaoUniversal.Execute("select codigo,descricao from tabeladepreco where loja=" & nLoja & " order by codigo")


Exit Function
dsjkjks:
MsgBox Err.Description
End Function
Private Sub Command4_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command5_Click()
zerarestoque.fraFornecedor.Enabled = False
zerarestoque.fraProdutos.Enabled = False
zerarestoque.Show 1
End Sub

Private Sub Command5_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub
Private Sub Command6_Click()
On Error GoTo sksksj

If Not Command6.Enabled Then Exit Sub

If VerificaAcesso("InventarioAtualizarEstoque", CInt(CodUsuario)) = 0 Then
   MsgBox "Você não possui permissão para executar esta operação ", vbInformation, Me.Caption
   Exit Sub
End If

Dim tmpResultado As ADODB.Recordset
Set tmpResultado = DataGrid2.DataSource

If tmpResultado.RecordCount = 0 Then
   MsgBox "O inventário ainda não foi PROCESSADO", vbInformation, "Processamento do Inventário"
   Command2.SetFocus
   Exit Sub
End If
Timer1.Enabled = False

Dim cTipoAtualizacao As String
cTipoAtualizacao = InputBox("(1) - ZERAR Todos os produto NÃO CONTADOS" & vbCrLf & _
                            "(2) - ZERAR somente os itens da grade que não foram contados" & vbCrLf & _
                            "(3) - NÃO ZERAR, somente processar inventário", "Escolha o Tipo de Atualização", "1")


If Not IsNumeric(cTipoAtualizacao) Then
   MsgBox "Escolha uma opção válida", vbExclamation
   Exit Sub
End If
If Val(cTipoAtualizacao) < 1 Or Val(cTipoAtualizacao) > 3 Then
    MsgBox "Informe um valor entre 1-3", vbExclamation, "Valor Inválido"
    Exit Sub
End If

If MsgBox("Confirma a atualização dos dados do inventário   Nº " & Text1(0) & " ?", vbInformation + vbYesNo, "Processamento do Inventário") = vbNo Then
   Exit Sub
End If

Command6.Enabled = False
Command6.Caption = "Aguarde ...."
Dim bRetornoInv As Boolean

cnConexaoUniversal.BeginTrans

bRetornoInv = Processar_Inventario_Acao(clInventarioEmDigitacao.codigo, clInventarioEmDigitacao.Filial, Form1.lojaAtual.Recordset!codigo, cTipoAtualizacao)

Command6.Caption = "&Atualizar Estoque"

If Not bRetornoInv Or cnConexaoUniversal.Errors.Count > 0 Then
   cnConexaoUniversal.RollbackTrans
   MsgBox "Não foi possível atualizar o estoque apartir do inventário" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
   
Else
   cnConexaoUniversal.CommitTrans
   limpar_Campos
   AtualizaGridItens 0, 0
   AtualizaGridResultado 0
   computador.Text = ""
   status.Text = ""
   Command1.Enabled = True
   Command7.Enabled = False
   MsgBox "Inventário atualizado com sucesso", vbInformation, "Atualização do Inventário"

End If

Command6.Enabled = True
        

Exit Sub
sksksj:
MsgBox Err.Description
Resume Next
 
End Sub

Private Sub Command6_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Command7_Click()
On Error GoTo kjskdjsk
Dim bPodeExcluir As Boolean

Dim nRetorno As Integer

nRetorno = Inventario_ExcluirInventario_ConsultaItensRegistrados_SQL(Text1(0))

If nRetorno >= 1 Then
    
   If MsgBox("Foi detectado itens digitados no inventário " & Text1(0) & vbCrLf & vbCrLf & "Você deseja excluir este inventario ?", vbInformation + vbYesNo, Me.Caption) = vbYes Then
      If VerificaAcesso("ExcluirInvDigitado", CInt(CodUsuario)) = 0 Then
         MsgBox "Você não possui permissão de executar esta função", vbInformation, Me.Caption
         Exit Sub
      Else
         bPodeExcluir = True
      End If
   Else
      bPodeExcluir = False
   End If
Else
   bPodeExcluir = True
End If

If bPodeExcluir Then
    
    If Inventario_ExcluirInventario_Acao(Text1(0)) Then
        Timer1.Enabled = False
        MsgBox "Inventário excluido com sucesso !!", vbInformation, Me.Caption
        limpar_Campos
        AtualizaGridItens 0, 0
        AtualizaGridResultado 0
        Command7.Enabled = False
        Command1.Enabled = True
        
    Else
        MsgBox "Não foi possível excluir o Inventario", vbInformation, Me.Caption
    End If
    
End If

Exit Sub
kjskdjsk:
MsgBox Err.Description

End Sub
Sub limpar_Campos()
On Error GoTo skdjsk

For i = 0 To Text1.Count - 1
    Text1(i) = ""
Next
MaskEdBox1 = ""
status = ""
computador = ""


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Private Sub computador_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       Text1(2).SetFocus
    End If

End Sub

Private Sub computador_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyDelete And DataGrid1.Top <> 960 Then
        If MsgBox("Confirme a exclusão da do item : << " & DataGrid1.Columns(1).Value & " >> ?", vbYesNo) = vbYes Then
           Dim RST_TMP As New ADODB.Recordset
           
           Set RST_TMP = DataGrid1.DataSource
           If Not Inventario_ExcluirItemInventario_SQL(RST_TMP!idunico) Then
              MsgBox "Não foi possivel excluir o item selecionado", vbInformation, Me.Caption
              Exit Sub
           End If
           'If Not framePesquisar.Visible Then
              AtualizaGridItens Text1(0), computador, True
              QuantInvt
              
              If Len(Trim(cQueryFiltro)) > 0 Then
                 Set DataGrid1.DataSource = cnConexaoUniversal.Execute(cQueryFiltro)
              End If
              
           'Else
           '   txtCodigo_KeyPress 13
           'End If
           
          
            
        End If
    End If
    If KeyCode = vbKeyEscape Then
        DataGrid1.Top = 960
        DataGrid1.Height = 3580
        DataGrid1.Caption = "ITENS DO INVENTÁRIO << F7 >>"
         
        Command2.Enabled = True
        Command4.Enabled = True
         
        Command6.Enabled = True
        btConsultaInv.Enabled = True
        Text1(2).SetFocus
        framePesquisar.Visible = False
        
    End If
    'Atalhos KeyCode, Shift

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGRID5_KeyPress(KeyAscii As Integer)
On Error GoTo SKDJSKJS
If KeyAscii = 27 Then
   DBGRID5.Visible = False
   Gradedeprodutos.Visible = False
   Text1(2).SetFocus
   Exit Sub
End If
If KeyAscii = 13 Then
'   DigitarQuantidadeInventario
End If
Exit Sub
SKDJSKJS:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid5_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyRight Then
       Gradedeprodutos.SetFocus
    End If
    If KeyCode = vbKeyBack Or KeyCode = vbKeyExecute Then
       Text1(2).SetFocus
    End If
    Atalhos KeyCode, Shift
     
End Sub

Private Sub DBGRID5_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo SJKDSK
    
    If lConsulta = "S" Then
       grade.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODIGO=" & Val(PRODUTOS.Recordset!CHAVEUNICA)
       grade.Refresh
    Else
        lConsulta = "S"
    End If

Exit Sub
SJKDSK:
MsgBox Err.Description
End Sub

Private Sub dcFilial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Form_Load()
nRet = VerificaAcesso(Me.Name)
If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If

 lConsulta = "S"
 AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
cnConexaoUniversal.Close
End Sub


Private Sub gradedeprodutos_KeyPress(KeyAscii As Integer)
On Error GoTo SKJDJKS
    If KeyAscii = 27 Then
       DBGRID5.Visible = False
       Gradedeprodutos.Visible = False
       Text1(2).SetFocus
    End If
    If KeyAscii = 13 Then
       'DigitarQuantidadeInventario
    End If
Exit Sub
SKJDJKS:
MsgBox Err.Description
 
End Sub
Function DigitarQuantidadeInventario(pProduto As Produto)
On Error GoTo dkskdjsk

Dim nRet As String
Dim nQt As Currency
If Option2.Value = True Then
   nRet = InputBox("Informe a quantidade:", "Inventario", 1)
   If Not IsNumeric(nRet) Then
      MsgBox "Informe uma quantidade valida!!", vbInformation, Me.Caption
      Exit Function
   End If
   nQt = nRet
Else
   nQt = 1
End If
cnConexaoUniversal.BeginTrans
If Not Inventario_IncluirItem_SQL(SetItensInventario(nQt, pProduto)) Then
   MsgBox "Não foi possível incluir o Item no inventário ", vbInformation, Me.Caption
   cnConexaoUniversal.RollbackTrans
   Exit Function
Else
   cnConexaoUniversal.CommitTrans
End If
QuantInvt

Text1(2) = ""

DBGRID5.Visible = False
Gradedeprodutos.Visible = False
Text1(2).SetFocus

Exit Function
dkskdjsk:
MsgBox Err.Description


End Function
Function SetItensInventario(nQt As Currency, pProduto As Produto) As ItemInventario
On Error GoTo sdkjskd
Dim ivItemInventario As New ItemInventario
With ivItemInventario
    .CodigoInventario = Text1(0)
    .codigo = pProduto.IG_ChaveUnica   'grade.Recordset!CHAVEUNICA
    .descricao = pProduto.CP_Nome   'produtos.Recordset!Nome
    .CodigoBarra = IIf(IsNull(pProduto.IG_CodBarraInt), IIf(IsNull(pProduto.IG_Referencia), "", pProduto.IG_Referencia), pProduto.IG_CodBarraInt)
    .COR = IIf(IsNull(pProduto.IG_NomeCor), "", pProduto.IG_NomeCor)
    .Tam = IIf(IsNull(grade.Recordset!Tamanho), "", pProduto.IG_CodTam)
    .computador = Val(computador)
    .QT = nQt
    .loja = Form1.lojaAtual.Recordset!codigo
End With

Set SetItensInventario = ivItemInventario
Exit Function
sdkjskd:
MsgBox Err.Description
 
End Function

Private Sub gradedeprodutos_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyLeft And Gradedeprodutos.Col = 0 Then
       DBGRID5.SetFocus
    End If
    Atalhos KeyCode, Shift
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub opPesquisaContagem_KeyUp(KeyCode As Integer, Shift As Integer)
 Atalhos KeyCode, Shift
End Sub

Private Sub opPesquisaResultado_KeyUp(KeyCode As Integer, Shift As Integer)
 Atalhos KeyCode, Shift
End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    Text1(2).SetFocus
End If
End Sub

Private Sub Option1_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Option2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   Text1(2).SetFocus
End If
End Sub

Private Sub Option2_KeyUp(KeyCode As Integer, Shift As Integer)
    Atalhos KeyCode, Shift
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    If Index = 1 Then
       Timer1.Enabled = False
    ElseIf Index = 2 Then
            If Len(Trim(computador)) = 0 Then
                MsgBox "Informa o numero do computador", vbInformation, "Inventario"
                computador.SetFocus
                Timer1.Enabled = False
            Else
                Timer1.Enabled = True
            End If
    End If
End Sub
Sub get_Inventario(clInventarioEmDigitacaoConsulta As clInventario)
On Error GoTo kdjskdj

Text1(0) = clInventarioEmDigitacaoConsulta.codigo
Text1(6) = clInventarioEmDigitacaoConsulta.NomeFilial
Text1(1) = clInventarioEmDigitacaoConsulta.Responsavel
MaskEdBox1 = clInventarioEmDigitacaoConsulta.DataInicio
Timer1.Enabled = True
 
Exit Sub
kdjskdj:
MsgBox Err.Description
End Sub
Private Sub btConsultaInv_Click()
    On Error GoTo Erro
    If Len(Trim(Text1(3).Text)) > 0 Then
        If Len(Trim(Text1(5).Text)) > 0 Then
            Dim invInventario As New clInventario
            Set invInventario = Inventario_Consultar_SQL(Text1(3))
            If invInventario.codigo > 0 Then
               Set clInventarioEmDigitacao = invInventario
               get_Inventario invInventario
               computador = Text1(5)
               Text1(2).SetFocus
               Command1.Enabled = False
               Command7.Enabled = True
            Else
                MsgBox "Inventário não encontrado.", vbInformation, "DinnamuS"
            End If
        Else
            MsgBox "Informe o número do compudador a ser consultado.", vbInformation, "DinnamuS"
            Text1(5).SetFocus
            Text1(5).SelText = Len(Text1(5).Text)
        End If
    Else
        MsgBox "Digite o número do inventário.", vbInformation, "DinnamuS"
        Text1(5).SelText = Len(Text1(3).Text)
    End If
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo msdksjdk
    Dim vControle As Boolean
    
    
    If KeyAscii = 13 Then
       If Index = 1 Then
          Text1(2).SetFocus
          Timer1.Enabled = True
       End If
       If Index = 3 Then
          Text1(5).SetFocus
       End If
       If Index = 5 Then
          btConsultaInv.SetFocus
       End If
    End If
    
    If KeyAscii = 27 Then
       If Index = 2 And DBGRID5.Visible = True Then
           DBGRID5.Visible = False
           Gradedeprodutos.Visible = False
       End If
    End If
    If KeyAscii = 13 And Index = 2 Then
    
       If Len(Trim(Text1(2))) = 0 Then
          MsgBox "Campo vazio. Pesquisa nao realizada", vbExclamation
          Exit Sub
       End If
       
       vControle = True
       Dim vCodigoBarras As String
       Dim pProduto As New Produto
       Dim nQt As Currency
       Dim clListaProduto As New Collection
       Set pProduto = FuncoesExtras_LocalizarProduto(RetornaCodigoLojaMatriz, RetornaCodigoTabelaDePreco(cnConexaoUniversal), CStr(Text1(2)), , True)
       If pProduto.CP_Codigo > 0 Then
          lConsulta = "N"
         ' Set pProduto = clListaProduto(1)
          ncodproduto = pProduto.CP_Chaveunica
          PRODUTOS.RecordSource = "select * from cadproduto where loja=" & RetornaCodigoLojaMatriz & " and CHAVEUNICA=" & ncodproduto
          PRODUTOS.Refresh
          If vControle = True Then
             KeyAscii = 0
             DigitarQuantidadeInventario pProduto
          End If
       Else
          MsgBox "PRODUTO NÃO CADASTRADO", vbExclamation
          Text1(2) = ""
          Text1(2).SetFocus
       End If
                        'grade.RecordSource = "select * from itensgradeproduto WHERE REFERENCIA ='" & Text1(2) & "' AND loja=" & RetornaCodigoLojaMatriz
                        'grade.Refresh
                        'If grade.Recordset.RecordCount > 0 Then
                        '   ncodproduto = grade.Recordset!codigo
                        'Else
                        '   If grade.Recordset.RecordCount = 0 Then
                        '      grade.RecordSource = "select * from itensgradeproduto WHERE loja=" & RetornaCodigoLojaMatriz & " and codbarraint ='" & Val(Text1(2)) & "'"
                        '      grade.Refresh
                        '      If grade.Recordset.RecordCount > 0 Then
                        '         ncodproduto = grade.Recordset!codigo
                        '         vCodigoBarras = grade.Recordset!codbarraint
                        '      Else
                        '         If grade.Recordset.RecordCount = 0 Then
                        '            grade.RecordSource = "select * from itensgradeproduto WHERE loja=" & RetornaCodigoLojaMatriz & " and  codbarraforn ='" & Text1(2) & "'"
                        '            grade.Refresh
                        '            If grade.Recordset.RecordCount > 0 Then
                        '               ncodproduto = grade.Recordset!codigo
                        '               vCodigoBarras = grade.Recordset!codbarraforn
                        '            Else
                        '                PRODUTOS.RecordSource = "select * from cadproduto where loja=" & RetornaCodigoLojaMatriz & " and CODIGO=" & Val(Text1(2))
                        '                PRODUTOS.Refresh
                        '                If PRODUTOS.Recordset.RecordCount = 0 Then
                        '                   MsgBox "PRODUTO NÃO CADASTRADO"
                        '                Else
                        '                    grade.RecordSource = "SELECT * FROM ITENSGRADEPRODUTO WHERE CODIGO=" & PRODUTOS.Recordset!CHAVEUNICA
                        '                    grade.Refresh
                        '                    DBGRID5.Visible = True
                        '                    Gradedeprodutos.Visible = True
                        '                    Gradedeprodutos.SetFocus
                        '                    Exit Sub
                        '                End If
                        '                Text1(2) = ""
                        '                Text1(2).SetFocus
                         '               Exit Sub
                         '           End If
                         '        End If
                         '     End If
                         '  End If
                        'End If
            'End If
    End If
Exit Sub
msdksjdk:
MsgBox Err.Description
Resume Next
End Sub
Private Sub QuantInvt()
On Error GoTo ssdjksdk


             
            Dim nEstoqueAtual As Currency
            nEstoqueAtual = cnConexaoUniversal.Execute("select case when sum(qt) is null then 0 else sum(qt) end as expr1 from itensinvent where codigoinventario=" & Text1(0) & " and computador=" & Val(computador))!EXPR1
            Text1(4) = nEstoqueAtual
         
           
            
            Exit Sub
ssdjksdk:
MsgBox Err.Description
End Sub

Private Sub Text1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo SJKDJKSDJK

     'If KeyCode >= 32 And Index = 2 And Not Text1(2) Like "*#*" And Len(Text1(2).Text) > 0 Then
     '   PRODUTOS.RecordSource = "SELECT CODIGO,CHAVEUNICA,UNIDADE,NOME FROM CADPRODUTO WHERE NOME LIKE '" & Text1(2) & "%' AND LOJA =" & RetornaCodigoLojaMatriz & " ORDER BY NOME"
     '   PRODUTOS.Refresh
     '   DBGRID5.Visible = True
     '   Gradedeprodutos.Visible = True
     'End If
     'If KeyCode = vbKeyDown And DBGRID5.Visible = True Then
     '   DBGRID5.SetFocus
     'End If
     Atalhos KeyCode, Shift
     
Exit Sub
SJKDJKSDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Timer1_Timer()
On Error GoTo skjsdjks
 
        If Len(Trim(Text1(0))) > 0 Then
            Dim cSituacao As String
            QuantInvt
            AtualizaGridItens Text1(0), IIf(Len(Trim(computador)) = 0, "0", computador)
            AtualizaGridResultado Text1(0)
        
            cSituacao = cnConexaoUniversal.Execute("select case when feito is null then '' else feito end Feito from dadosinvent where codigo=" & Text1(0))!Feito
            If cSituacao = "P" Then
                   Timer1.Enabled = False
                   MsgBox "O Inventario foi ajustado com sucesso !!!!", vbInformation, "DinnamuS Inventario"
                   
                   If MsgBox("Deseja consultar o relatorio do inventário ?", vbYesNo + vbInformation, "Inventário") = vbYes Then
                        
                      Command4_Click
                      limpar_Campos
                      AtualizaGridItens 0, 0
                      AtualizaGridResultado 0
                      Command7.Enabled = False
                      Command1.Enabled = True
                   Else
                        limpar_Campos
                        AtualizaGridItens 0, 0
                        AtualizaGridResultado 0
                        computador.Text = ""
                        status.Text = ""
                        Command1.Enabled = True
                        Command7.Enabled = False

                   End If
                   
            ElseIf cSituacao = "S" Then
                   'MsgBox "Foi Iniciado o Ajuste do Inventario. É aconselhavel que não seja mais inserido produtos", vbInformation, "DinnamuS Inventario"
                   status = "Em Ajuste"
                   'Timer1.Enabled = False
            Else
                   status = "Aberto"
            End If
         End If
            Exit Sub
skjsdjks:
            MsgBox Err.Description
            Resume Next
End Sub


Function LocalizarItem(TipoBusca As String, cTexto As String)
On Error GoTo skdjskd

If Len(Trim(txtCodigo)) > 0 Then
    Dim rstTmp As New ADODB.Recordset
    'If opPesquisaResultado.value Then
        Set rstTmp = DataGrid2.DataSource
    'Else
        Set rstTmp = DataGrid1.DataSource
   ' End If
    
    If rstTmp.State = adStateClosed Then
        Exit Function
    End If
    'Dim pPesquisar As New FUNCOES_EXTRAS.MetodosDeNegocio
    Dim pProduto As New Produto
    
    Dim cQuery As String
    'If rstTmp.RecordCount > 0 Then
       If TipoBusca = "Codigo" Then
           If cUltimoCodigo <> txtCodigo Then
              cUltimoCodigo = txtCodigo
           Else
              cUltimoCodigo = ""
           End If
           
           If opPesquisaContagem.Value Then
              cQuery = "codigobarra='<Texto>'"
           Else
              cQuery = "codbarra='<Texto>'"
           End If
            Set pProduto = FuncoesExtras_LocalizarProduto(RetornaCodigoLojaMatriz, RetornaCodigoTabelaDePreco(cnConexaoUniversal), txtCodigo)
            'pPesquisar.ConsultarProdutos(Form1.lojaAtual.Recordset.Fields("codigo").value, txtCodigo, True, RetornaCodigoTabelaDePreco())
            If pProduto Is Nothing Then
                MsgBox "Codigo Não localizado", vbExclamation
                Exit Function
            Else
                cQuery = "select * from itensinvent where codigoinventario=" & Text1(0) & " and computador=" & computador & " and codigobarra = '<Texto>' order by idunico desc"
                cQuery = Replace(cQuery, "<Texto>", pProduto.IG_CodBarraInt)
                  
                  
            End If
           
       Else
           cQuery = "select * from itensinvent where codigoinventario=" & Text1(0) & " and computador=" & computador & " and descricao like '<Texto>%' order by idunico desc"
           cQuery = Replace(cQuery, "<Texto>", txtPesquisarNome)
       End If
       
       'If rstTmp.EOF Then
       '   rstTmp.MoveFirst
       'End If
       
       'If Not rstTmp.EOF And cUltimoCodigo = "" Then
       '   rstTmp.MoveNext
       'End If
      '
       Set rstTmp = cnConexaoUniversal.Execute(cQuery)
       cQueryFiltro = cQuery
       Set DataGrid1.DataSource = rstTmp
       'DataGrid1.Refresh
       If rstTmp.RecordCount = 0 Then
          MsgBox "Informação não localizada", vbExclamation
       Else
          Set DataGrid1.DataSource = rstTmp
       End If
       
    'End If
    
End If


Exit Function
skdjskd:
MsgBox Err.Description
Resume Next
End Function

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   LocalizarItem "Codigo", txtCodigo
End If
End Sub

Private Sub txtCodigo_KeyUp(KeyCode As Integer, Shift As Integer)
 Atalhos KeyCode, Shift
End Sub

Private Sub txtPesquisarItem_KeyUp(KeyCode As Integer, Shift As Integer)
 Atalhos KeyCode, Shift
End Sub

Private Sub txtPesquisarNome_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   LocalizarItem "Nome", txtPesquisarNome
End If

End Sub
