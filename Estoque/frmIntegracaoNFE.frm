VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmIntegracaoNFE 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Integração NFE e CTe"
   ClientHeight    =   8235
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11550
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   11550
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab4 
      Height          =   7290
      Left            =   30
      TabIndex        =   9
      Top             =   870
      Width           =   11505
      _ExtentX        =   20294
      _ExtentY        =   12859
      _Version        =   393216
      Tab             =   2
      TabHeight       =   520
      TabCaption(0)   =   "Notas em Edição"
      TabPicture(0)   =   "frmIntegracaoNFE.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "frameSituacaoITem"
      Tab(0).Control(1)=   "Frame5"
      Tab(0).Control(2)=   "cmdImportarNFE"
      Tab(0).Control(3)=   "cmdImprimirDanfe"
      Tab(0).Control(4)=   "cmdLerDoArquivo"
      Tab(0).Control(5)=   "txtChaveDeAcesso"
      Tab(0).Control(6)=   "cmdExportarSped"
      Tab(0).Control(7)=   "cmdREmoverSped"
      Tab(0).Control(8)=   "SSTab1"
      Tab(0).Control(9)=   "Label1"
      Tab(0).Control(10)=   "Label13"
      Tab(0).ControlCount=   11
      TabCaption(1)   =   "Notas Registradas SPED"
      TabPicture(1)   =   "frmIntegracaoNFE.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameNotas"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "CTe"
      TabPicture(2)   =   "frmIntegracaoNFE.frx":0038
      Tab(2).ControlEnabled=   -1  'True
      Tab(2).Control(0)=   "SSTab2"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).ControlCount=   1
      Begin TabDlg.SSTab SSTab2 
         Height          =   6525
         Left            =   120
         TabIndex        =   84
         Top             =   450
         Width           =   11265
         _ExtentX        =   19870
         _ExtentY        =   11509
         _Version        =   393216
         Style           =   1
         Tabs            =   1
         TabsPerRow      =   1
         TabHeight       =   520
         TabCaption(0)   =   "DADOS CTe"
         TabPicture(0)   =   "frmIntegracaoNFE.frx":0054
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "dbgCTE_rem"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "dbgCTE_TomadorServico"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "dbgCTE_ValorServico"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "dbgCTE_imposto"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "dbgCTE_dest"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "dbgCTE_emi"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "dbgCTE_ide"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "cmdLerCTe"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "cmdEnviarCTe"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "Command3"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).Control(10)=   "txtChaveAcesso_CTE"
         Tab(0).Control(10).Enabled=   0   'False
         Tab(0).ControlCount=   11
         Begin VB.TextBox txtChaveAcesso_CTE 
            Height          =   285
            Left            =   1200
            Locked          =   -1  'True
            TabIndex        =   92
            Top             =   15
            Width           =   10020
         End
         Begin VB.CommandButton Command3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Remover Cte"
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
            Height          =   960
            Left            =   2460
            Picture         =   "frmIntegracaoNFE.frx":0070
            Style           =   1  'Graphical
            TabIndex        =   91
            Top             =   585
            Width           =   1335
         End
         Begin VB.CommandButton cmdEnviarCTe 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Enviar p/SPED"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   990
            Left            =   930
            Picture         =   "frmIntegracaoNFE.frx":078F
            Style           =   1  'Graphical
            TabIndex        =   90
            Top             =   555
            Width           =   1530
         End
         Begin VB.CommandButton cmdLerCTe 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Ler Cte"
            BeginProperty Font 
               Name            =   "Small Fonts"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   990
            Left            =   180
            Picture         =   "frmIntegracaoNFE.frx":0A6E
            Style           =   1  'Graphical
            TabIndex        =   89
            Top             =   555
            Width           =   720
         End
         Begin MSDataGridLib.DataGrid dbgCTE_ide 
            Height          =   990
            Left            =   3810
            TabIndex        =   85
            Top             =   555
            Width           =   7275
            _ExtentX        =   12832
            _ExtentY        =   1746
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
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
            Caption         =   "IDENTIFICAÇÃO"
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCTE_emi 
            Height          =   1170
            Left            =   150
            TabIndex        =   86
            Top             =   1710
            Width           =   5715
            _ExtentX        =   10081
            _ExtentY        =   2064
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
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
            Caption         =   "EMITENTE"
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCTE_dest 
            Height          =   1260
            Left            =   105
            TabIndex        =   87
            Top             =   3270
            Width           =   5805
            _ExtentX        =   10239
            _ExtentY        =   2223
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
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
            Caption         =   "DESTINATARIO"
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCTE_imposto 
            Height          =   1500
            Left            =   5010
            TabIndex        =   88
            Top             =   4650
            Width           =   6105
            _ExtentX        =   10769
            _ExtentY        =   2646
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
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
            Caption         =   "IMPOSTO"
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCTE_ValorServico 
            Height          =   1500
            Left            =   135
            TabIndex        =   93
            Top             =   4665
            Width           =   4755
            _ExtentX        =   8387
            _ExtentY        =   2646
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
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
            Caption         =   "VALOR DO SERVIÇO"
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCTE_TomadorServico 
            Height          =   1260
            Left            =   6000
            TabIndex        =   94
            Top             =   3270
            Width           =   5085
            _ExtentX        =   8969
            _ExtentY        =   2223
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   19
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
            Caption         =   "TOMADOR DO SERVIÇO"
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCTE_rem 
            Height          =   1170
            Left            =   5925
            TabIndex        =   97
            Top             =   1710
            Width           =   5175
            _ExtentX        =   9128
            _ExtentY        =   2064
            _Version        =   393216
            AllowUpdate     =   -1  'True
            HeadLines       =   1
            RowHeight       =   19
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
            Caption         =   "REMETENTE"
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame frameSituacaoITem 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Situação do Item"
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
         Height          =   2910
         Left            =   -74925
         TabIndex        =   41
         Top             =   4170
         Width           =   11340
         Begin VB.TextBox txtProduto 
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
            Left            =   90
            Locked          =   -1  'True
            TabIndex        =   46
            Top             =   1365
            Width           =   4020
         End
         Begin VB.ComboBox cbAcao 
            Height          =   315
            ItemData        =   "frmIntegracaoNFE.frx":0E0D
            Left            =   90
            List            =   "frmIntegracaoNFE.frx":0E1D
            Style           =   2  'Dropdown List
            TabIndex        =   45
            Top             =   2025
            Width           =   4005
         End
         Begin VB.TextBox txtQtd 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1320
            Locked          =   -1  'True
            TabIndex        =   44
            Top             =   630
            Width           =   945
         End
         Begin VB.CommandButton cmdGerarCompra 
            Caption         =   "Gerar Compra"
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
            Left            =   60
            TabIndex        =   43
            Top             =   2400
            Visible         =   0   'False
            Width           =   1635
         End
         Begin VB.CommandButton cmdGravar 
            Caption         =   "Gravar Produtos"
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
            Left            =   2325
            TabIndex        =   42
            Top             =   2400
            Visible         =   0   'False
            Width           =   1740
         End
         Begin TabDlg.SSTab tbAcoes 
            Height          =   2580
            Left            =   4140
            TabIndex        =   47
            Top             =   210
            Width           =   7110
            _ExtentX        =   12541
            _ExtentY        =   4551
            _Version        =   393216
            Style           =   1
            Tab             =   2
            TabHeight       =   520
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
            TabCaption(0)   =   "Novo Produto"
            TabPicture(0)   =   "frmIntegracaoNFE.frx":0E6F
            Tab(0).ControlEnabled=   0   'False
            Tab(0).Control(0)=   "cmdRemover"
            Tab(0).Control(1)=   "cmdIncluirDetNovoProduto"
            Tab(0).Control(2)=   "txtNomeNovoProduto"
            Tab(0).Control(3)=   "txtPreco"
            Tab(0).Control(4)=   "dbgDetalhamentoNovoItem"
            Tab(0).Control(5)=   "dcGrade"
            Tab(0).Control(6)=   "dcCor"
            Tab(0).Control(7)=   "Label10"
            Tab(0).Control(8)=   "Label9"
            Tab(0).Control(9)=   "Label8"
            Tab(0).Control(10)=   "Label4"
            Tab(0).ControlCount=   11
            TabCaption(1)   =   "Vincular a Item da Nota"
            TabPicture(1)   =   "frmIntegracaoNFE.frx":0E8B
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "txtSeqITemVinculado"
            Tab(1).Control(1)=   "cbItemPrincipalVinculo"
            Tab(1).Control(2)=   "Label7"
            Tab(1).ControlCount=   3
            TabCaption(2)   =   "Vincular a Prod.Existente"
            TabPicture(2)   =   "frmIntegracaoNFE.frx":0EA7
            Tab(2).ControlEnabled=   -1  'True
            Tab(2).Control(0)=   "frameProdutoVinculado"
            Tab(2).Control(0).Enabled=   0   'False
            Tab(2).ControlCount=   1
            Begin VB.CommandButton cmdRemover 
               Caption         =   "Remover Item"
               Height          =   285
               Left            =   -74880
               TabIndex        =   55
               Top             =   2175
               Width           =   1725
            End
            Begin VB.CommandButton cmdIncluirDetNovoProduto 
               Caption         =   "OK"
               Height          =   285
               Left            =   -68880
               TabIndex        =   54
               Top             =   750
               Width           =   915
            End
            Begin VB.TextBox txtNomeNovoProduto 
               Height          =   285
               Left            =   -74085
               TabIndex        =   53
               Top             =   420
               Width           =   4140
            End
            Begin VB.TextBox txtSeqITemVinculado 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   -73500
               Locked          =   -1  'True
               TabIndex        =   52
               Top             =   435
               Width           =   480
            End
            Begin VB.Frame frameProdutoVinculado 
               Caption         =   "Produto Vinculado ao Item"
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
               Height          =   1920
               Left            =   90
               TabIndex        =   48
               Top             =   480
               Width           =   6915
               Begin VB.TextBox txtPesquisar 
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
                  Left            =   1815
                  TabIndex        =   49
                  Top             =   345
                  Width           =   4980
               End
               Begin VB.Label Label5 
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "Pesquisar Produto"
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
                  Left            =   105
                  TabIndex        =   51
                  Top             =   345
                  Width           =   1695
               End
               Begin VB.Label lblProdutoVinculado 
                  Alignment       =   2  'Center
                  BorderStyle     =   1  'Fixed Single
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
                  Height          =   285
                  Left            =   105
                  TabIndex        =   50
                  Top             =   645
                  Width           =   6705
               End
            End
            Begin MSMask.MaskEdBox txtPreco 
               Height          =   285
               Left            =   -68955
               TabIndex        =   56
               Top             =   405
               Width           =   990
               _ExtentX        =   1746
               _ExtentY        =   503
               _Version        =   393216
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSDataGridLib.DataGrid dbgDetalhamentoNovoItem 
               Height          =   1065
               Left            =   -74865
               TabIndex        =   57
               Top             =   1035
               Width           =   6900
               _ExtentX        =   12171
               _ExtentY        =   1879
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
               ColumnCount     =   5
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
                  DataField       =   "Tamanho"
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
                  DataField       =   "quantidade"
                  Caption         =   "Quantidade"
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
                  DataField       =   "PrecoVenda"
                  Caption         =   "Pr.Venda"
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
                  DataField       =   "TBPRECO"
                  Caption         =   "Tb.Preco"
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
                     ColumnWidth     =   2280,189
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   1860,095
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   929,764
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   975,118
                  EndProperty
                  BeginProperty Column04 
                  EndProperty
               EndProperty
            End
            Begin MSDataListLib.DataCombo dcGrade 
               Height          =   315
               Left            =   -74085
               TabIndex        =   58
               Top             =   720
               Width           =   2475
               _ExtentX        =   4366
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo cbItemPrincipalVinculo 
               Height          =   315
               Left            =   -73020
               TabIndex        =   59
               Top             =   435
               Width           =   4950
               _ExtentX        =   8731
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo dcCor 
               Height          =   315
               Left            =   -70815
               TabIndex        =   60
               Top             =   735
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin VB.Label Label10 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Pr.Venda"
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
               Left            =   -69930
               TabIndex        =   65
               Top             =   405
               Width           =   945
            End
            Begin VB.Label Label9 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Cor"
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
               Left            =   -71610
               TabIndex        =   64
               Top             =   735
               Width           =   765
            End
            Begin VB.Label Label8 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Nome"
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
               Left            =   -74865
               TabIndex        =   63
               Top             =   420
               Width           =   765
            End
            Begin VB.Label Label7 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Item de Vinculo"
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
               Left            =   -74925
               TabIndex        =   62
               Top             =   435
               Width           =   1425
            End
            Begin VB.Label Label4 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Grade"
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
               Left            =   -74865
               TabIndex        =   61
               Top             =   735
               Width           =   765
            End
         End
         Begin VB.Label lblItem 
            BorderStyle     =   1  'Fixed Single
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
            Left            =   90
            TabIndex        =   69
            Top             =   285
            Width           =   4005
         End
         Begin VB.Label lblSituacao 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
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
            Height          =   285
            Left            =   90
            TabIndex        =   68
            Top             =   930
            Width           =   4020
         End
         Begin VB.Label Label3 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Procedimento a Realizar"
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
            Left            =   90
            TabIndex        =   67
            Top             =   1755
            Width           =   2190
         End
         Begin VB.Label Label6 
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Quantidade"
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
            Left            =   90
            TabIndex        =   66
            Top             =   630
            Width           =   1095
         End
      End
      Begin VB.Frame FrameNotas 
         Caption         =   "Identificação da Nota"
         Enabled         =   0   'False
         Height          =   6405
         Left            =   -74895
         TabIndex        =   37
         Top             =   480
         Width           =   11250
         Begin MSDataGridLib.DataGrid dbgNotasEntradas 
            Height          =   1290
            Left            =   225
            TabIndex        =   39
            Top             =   315
            Width           =   10650
            _ExtentX        =   18785
            _ExtentY        =   2275
            _Version        =   393216
            HeadLines       =   1
            RowHeight       =   15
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
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
               BeginProperty Column01 
               EndProperty
            EndProperty
         End
         Begin VB.Frame Frame11 
            Caption         =   "Itens da Nota"
            Height          =   4485
            Left            =   195
            TabIndex        =   38
            Top             =   1635
            Width           =   10800
            Begin VB.CommandButton cmdDesvincular 
               Caption         =   "DesVincular Grupo"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   450
               Left            =   9300
               TabIndex        =   83
               Top             =   3240
               Width           =   1380
            End
            Begin VB.CommandButton cmdVincularVarios 
               Caption         =   "Vincular Grupo"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   450
               Left            =   7770
               TabIndex        =   82
               Top             =   3240
               Width           =   1515
            End
            Begin VB.Frame Frame10 
               Caption         =   "TOTAIS"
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
               Left            =   45
               TabIndex        =   75
               Top             =   3735
               Width           =   10560
               Begin VB.Label lblSituacaoSPED 
                  Alignment       =   2  'Center
                  BackColor       =   &H00C00000&
                  BorderStyle     =   1  'Fixed Single
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   9.75
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H00FFFFFF&
                  Height          =   315
                  Left            =   8175
                  TabIndex        =   81
                  Top             =   315
                  Width           =   2115
               End
               Begin VB.Label lblVinculado 
                  Alignment       =   2  'Center
                  BackColor       =   &H00FFFFFF&
                  BorderStyle     =   1  'Fixed Single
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
                  Left            =   3675
                  TabIndex        =   80
                  Top             =   285
                  Width           =   720
               End
               Begin VB.Label Label18 
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "STATUS"
                  Height          =   255
                  Left            =   7350
                  TabIndex        =   79
                  Top             =   345
                  Width           =   810
               End
               Begin VB.Label Label16 
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "VINCULADOS"
                  Height          =   255
                  Left            =   2535
                  TabIndex        =   78
                  Top             =   300
                  Width           =   1125
               End
               Begin VB.Label lblTotaisItens 
                  Alignment       =   2  'Center
                  BackColor       =   &H00FFFFFF&
                  BorderStyle     =   1  'Fixed Single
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
                  Left            =   720
                  TabIndex        =   77
                  Top             =   270
                  Width           =   720
               End
               Begin VB.Label Label14 
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "ITENS"
                  Height          =   255
                  Left            =   75
                  TabIndex        =   76
                  Top             =   300
                  Width           =   630
               End
            End
            Begin VB.CommandButton cmdVincular 
               Caption         =   "Vincular Individual"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   450
               Left            =   6255
               TabIndex        =   74
               Top             =   3240
               Width           =   1515
            End
            Begin VB.TextBox txtItemDoCadastro 
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   420
               Left            =   60
               TabIndex        =   73
               Top             =   3255
               Width           =   6195
            End
            Begin VB.Frame frameCarregando 
               Height          =   705
               Left            =   3855
               TabIndex        =   70
               Top             =   1800
               Visible         =   0   'False
               Width           =   1920
               Begin VB.Label Label11 
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   "CARREGANDO..."
                  Height          =   255
                  Left            =   195
                  TabIndex        =   71
                  Top             =   255
                  Width           =   1470
               End
            End
            Begin MSDataGridLib.DataGrid dbgItensNota 
               Height          =   2820
               Left            =   60
               TabIndex        =   40
               Top             =   240
               Width           =   10575
               _ExtentX        =   18653
               _ExtentY        =   4974
               _Version        =   393216
               HeadLines       =   1
               RowHeight       =   15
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
               ColumnCount     =   2
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
                  BeginProperty Column01 
                  EndProperty
               EndProperty
            End
            Begin VB.Label Label12 
               Caption         =   "Item do Cadastro Vinculado"
               Height          =   255
               Left            =   75
               TabIndex        =   72
               Top             =   3060
               Width           =   2130
            End
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Dados do Produto"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1635
         Left            =   -74910
         TabIndex        =   35
         Top             =   2535
         Width           =   11370
         Begin MSMask.MaskEdBox mskTotalvProd 
            Height          =   690
            Left            =   9120
            TabIndex        =   95
            Top             =   780
            Width           =   2130
            _ExtentX        =   3757
            _ExtentY        =   1217
            _Version        =   393216
            Enabled         =   0   'False
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSDataGridLib.DataGrid dbgProduto 
            Height          =   1200
            Left            =   75
            TabIndex        =   36
            Top             =   270
            Width           =   8955
            _ExtentX        =   15796
            _ExtentY        =   2117
            _Version        =   393216
            AllowUpdate     =   0   'False
            HeadLines       =   1
            RowHeight       =   20
            BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   1
            BeginProperty Column00 
               DataField       =   ""
               Caption         =   ""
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
               EndProperty
            EndProperty
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            Caption         =   "TOTAL PROD"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   450
            Left            =   9120
            TabIndex        =   96
            Top             =   285
            Width           =   2130
         End
      End
      Begin VB.CommandButton cmdImportarNFE 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Download"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   -64500
         Picture         =   "frmIntegracaoNFE.frx":0EC3
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   480
         Width           =   930
      End
      Begin VB.CommandButton cmdImprimirDanfe 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Danfe"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   -65295
         Picture         =   "frmIntegracaoNFE.frx":131B
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   480
         Width           =   795
      End
      Begin VB.CommandButton cmdLerDoArquivo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Ler XML"
         BeginProperty Font 
            Name            =   "Small Fonts"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   990
         Left            =   -66030
         Picture         =   "frmIntegracaoNFE.frx":1605
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   465
         Width           =   720
      End
      Begin VB.TextBox txtChaveDeAcesso 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -73110
         TabIndex        =   12
         Top             =   435
         Width           =   7005
      End
      Begin VB.CommandButton cmdExportarSped 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Enviar p/SPED"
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
         Height          =   945
         Left            =   -66030
         Picture         =   "frmIntegracaoNFE.frx":19A4
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1485
         Width           =   1530
      End
      Begin VB.CommandButton cmdREmoverSped 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Remover NFE"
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
         Height          =   960
         Left            =   -64500
         Picture         =   "frmIntegracaoNFE.frx":1C83
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1470
         Width           =   930
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   1665
         Left            =   -74895
         TabIndex        =   15
         Top             =   825
         Width           =   8775
         _ExtentX        =   15478
         _ExtentY        =   2937
         _Version        =   393216
         Style           =   1
         Tabs            =   7
         TabsPerRow      =   7
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Emitente"
         TabPicture(0)   =   "frmIntegracaoNFE.frx":23A2
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "frameEmitente"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "Destinatário"
         TabPicture(1)   =   "frmIntegracaoNFE.frx":23BE
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame2"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "Info.Adic."
         TabPicture(2)   =   "frmIntegracaoNFE.frx":23DA
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame3"
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "Totais"
         TabPicture(3)   =   "frmIntegracaoNFE.frx":23F6
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Frame4"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "Frete"
         TabPicture(4)   =   "frmIntegracaoNFE.frx":2412
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Label2"
         Tab(4).Control(1)=   "Frame6"
         Tab(4).Control(2)=   "txtModalidadeFrete"
         Tab(4).ControlCount=   3
         TabCaption(5)   =   "Volume"
         TabPicture(5)   =   "frmIntegracaoNFE.frx":242E
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "Frame7"
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "Dados NFE"
         TabPicture(6)   =   "frmIntegracaoNFE.frx":244A
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "Frame1"
         Tab(6).ControlCount=   1
         Begin VB.Frame frameEmitente 
            Caption         =   "Dados do Emitente"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1140
            Left            =   105
            TabIndex        =   29
            Top             =   405
            Width           =   8535
            Begin MSDataGridLib.DataGrid dbgEmit 
               Height          =   720
               Left            =   120
               TabIndex        =   30
               Top             =   285
               Width           =   8265
               _ExtentX        =   14579
               _ExtentY        =   1270
               _Version        =   393216
               AllowUpdate     =   0   'False
               HeadLines       =   1
               RowHeight       =   20
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Courier New"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   1
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "Dados do Destinatário"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1215
            Left            =   -74925
            TabIndex        =   27
            Top             =   390
            Width           =   8640
            Begin MSDataGridLib.DataGrid dbgDestinatario 
               Height          =   855
               Left            =   90
               TabIndex        =   28
               Top             =   270
               Width           =   8415
               _ExtentX        =   14843
               _ExtentY        =   1508
               _Version        =   393216
               AllowUpdate     =   0   'False
               HeadLines       =   1
               RowHeight       =   20
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Courier New"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   1
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "Info. Adic"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1230
            Left            =   -74895
            TabIndex        =   25
            Top             =   315
            Width           =   8640
            Begin MSDataGridLib.DataGrid dbgInfoAdic 
               Height          =   900
               Left            =   90
               TabIndex        =   26
               Top             =   270
               Width           =   8430
               _ExtentX        =   14870
               _ExtentY        =   1588
               _Version        =   393216
               AllowUpdate     =   0   'False
               HeadLines       =   1
               RowHeight       =   20
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Courier New"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   1
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame4 
            Caption         =   "Totais da Nota"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1155
            Left            =   -74910
            TabIndex        =   23
            Top             =   405
            Width           =   8595
            Begin MSDataGridLib.DataGrid dbgTotais 
               Height          =   765
               Left            =   120
               TabIndex        =   24
               Top             =   270
               Width           =   8340
               _ExtentX        =   14711
               _ExtentY        =   1349
               _Version        =   393216
               AllowUpdate     =   0   'False
               HeadLines       =   1
               RowHeight       =   20
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Courier New"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   1
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame6 
            Caption         =   "Frete"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1155
            Left            =   -73470
            TabIndex        =   21
            Top             =   390
            Width           =   7095
            Begin MSDataGridLib.DataGrid dbgFrete 
               Height          =   750
               Left            =   90
               TabIndex        =   22
               Top             =   270
               Width           =   6900
               _ExtentX        =   12171
               _ExtentY        =   1323
               _Version        =   393216
               AllowUpdate     =   0   'False
               HeadLines       =   1
               RowHeight       =   19
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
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
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   1
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "Volume"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1095
            Left            =   -74895
            TabIndex        =   19
            Top             =   360
            Width           =   8625
            Begin MSDataGridLib.DataGrid dbgVolume 
               Height          =   675
               Left            =   120
               TabIndex        =   20
               Top             =   270
               Width           =   8385
               _ExtentX        =   14790
               _ExtentY        =   1191
               _Version        =   393216
               AllowUpdate     =   0   'False
               HeadLines       =   1
               RowHeight       =   19
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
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
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   1
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
               EndProperty
            End
         End
         Begin VB.TextBox txtModalidadeFrete 
            Height          =   285
            Left            =   -74670
            TabIndex        =   18
            Top             =   945
            Width           =   810
         End
         Begin VB.Frame Frame1 
            Caption         =   "Identificação Nota"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1185
            Left            =   -74940
            TabIndex        =   16
            Top             =   390
            Width           =   8670
            Begin MSDataGridLib.DataGrid dbgIDE 
               Height          =   765
               Left            =   105
               TabIndex        =   17
               Top             =   255
               Width           =   8460
               _ExtentX        =   14923
               _ExtentY        =   1349
               _Version        =   393216
               AllowUpdate     =   0   'False
               HeadLines       =   1
               RowHeight       =   20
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
                  Name            =   "Courier New"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   2
               BeginProperty Column00 
                  DataField       =   ""
                  Caption         =   ""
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
                  DataField       =   ""
                  Caption         =   ""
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
                  EndProperty
                  BeginProperty Column01 
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Label Label2 
            Caption         =   "Modalidade Frete"
            Height          =   195
            Left            =   -74895
            TabIndex        =   31
            Top             =   570
            Width           =   1395
         End
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " Chave de Acesso"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74880
         TabIndex        =   34
         Top             =   435
         Width           =   1770
      End
      Begin VB.Label Label13 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   2100
         Left            =   -66090
         TabIndex        =   33
         Top             =   420
         Width           =   2565
      End
   End
   Begin TabDlg.SSTab SSTab3 
      Height          =   870
      Left            =   -15
      TabIndex        =   1
      Top             =   0
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   1535
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "Tab 0"
      TabPicture(0)   =   "frmIntegracaoNFE.frx":2466
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame9"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "frameMovimentoAtual"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      Begin VB.Frame frameMovimentoAtual 
         Caption         =   "Movimento SPED Atual"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   75
         TabIndex        =   5
         Top             =   90
         Width           =   5310
         Begin VB.CommandButton cmdPesquisarMovSped 
            Caption         =   "Pesquisar"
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
            Left            =   4215
            TabIndex        =   6
            Top             =   300
            Width           =   1035
         End
         Begin MSDataListLib.DataCombo dcMovimento 
            Height          =   315
            Left            =   60
            TabIndex        =   7
            Top             =   300
            Width           =   4170
            _ExtentX        =   7355
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Opções de Envio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   5415
         TabIndex        =   2
         Top             =   90
         Width           =   6120
         Begin VB.CommandButton cmdLimparTudo 
            Caption         =   "Limpar Tudo"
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
            Height          =   420
            Left            =   4710
            TabIndex        =   8
            Top             =   195
            Width           =   1305
         End
         Begin VB.CheckBox chkValidarNotaSaida 
            Caption         =   "NFE-Saida protocolada"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   225
            TabIndex        =   4
            Top             =   300
            Width           =   2355
         End
         Begin VB.CheckBox chkAtualizarNfe 
            Caption         =   "Atual.NFE Existente"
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
            Left            =   2640
            TabIndex        =   3
            Top             =   360
            Width           =   2175
         End
      End
   End
   Begin VB.CheckBox chkNotaManual 
      Caption         =   "Nota Manual"
      Height          =   225
      Left            =   5760
      TabIndex        =   0
      Top             =   7950
      Visible         =   0   'False
      Width           =   1245
   End
End
Attribute VB_Name = "frmIntegracaoNFE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActive As Boolean
Public nIDMov_SPED As Long
Private rstIntegracao As New ADODB.Recordset
Private clAcaoProduto As New Collection
Private bCarregandoItens As Boolean
Private dDaoIntegrarNFe As New DAO_DinnamuS.conexao
Private cArquivoXML  As String
Private xmlNFe As New DOMDocument
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private rstTmp As New ADODB.Recordset

Private Sub cbAcao_Click()
On Error GoTo sdkjsk

txtSeqITemVinculado = ""
cbItemPrincipalVinculo.BoundText = ""

tbAcoes.Enabled = True

If cbAcao = "VINCULAR A ITEM DO CADASTRO" Then
    
    DefinirTabAtual 2
    
ElseIf cbAcao = "NOVO PRODUTO" Then
    
    PrepararTabNovoProduto

    DefinirTabAtual 0
    
ElseIf cbAcao = "VINCULAR A ITEM DA NOTA" Then
    
    IniciarDbgItemVinculo
    DefinirTabAtual 1
ElseIf cbAcao = "MOVIMENTAR ESTOQUE" Then
    
    tbAcoes.Enabled = False
    DefinirTabAtual -1
Else
    DefinirTabAtual -1
End If


Exit Sub
sdkjsk:
MsgBox Err.Description
End Sub
Function PrepararTabNovoProduto() As Boolean
On Error GoTo skdjskj
    
    
    Inicialia_DcGrade RetornaCodigoLojaMatriz
    dcGrade.BoundText = 0
    Inicialia_DcCor RetornaCodigoLojaMatriz
    dcCor.BoundText = 0
    txtNomeNovoProduto = PegarDadosProdutoDaNFE("xProd")
    txtNomeNovoProduto.SetFocus
    
    
    
    

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Function DefinirTabAtual(nid As Integer) As Boolean
On Error GoTo sdjsk

For i = 0 To tbAcoes.Tabs - 1
    If nid = i Then
       tbAcoes.TabEnabled(i) = True
       tbAcoes.Tab = nid
    Else
       tbAcoes.TabEnabled(i) = False
    End If
Next

Exit Function
sdjsk:
MsgBox Err.Description
End Function
Private Sub cbItemPrincipalVinculo_Click(Area As Integer)
txtSeqITemVinculado = cbItemPrincipalVinculo.BoundText
End Sub

Private Sub cmdDesvincular_Click()
On Error GoTo skdjsk

Dim cTexto As String
Dim clRetorno As New Collection
Dim cIntervalo As String
cTexto = "Digite um intervalo de itens a vincular(Exemplo: 1-5 e/ou 1;2;6)"

cIntervalo = InputBox(cTexto, "Desvincular por intervalos", "1-" & lblTotaisItens)

If Len(Trim(cIntervalo)) > 0 Then
   Set clRetorno = SPED_TransformarTextoEmColecion(cIntervalo)
   
   If clRetorno.Count > 0 Then
       SPED_DesVincularGrupo cIntervalo, clRetorno
   End If
End If



Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Function LimparForm_CTE() As Boolean
On Error GoTo sdkjskdsjk

Set dbgCTE_dest.DataSource = Nothing
Set dbgCTE_emi.DataSource = Nothing
Set dbgCTE_ide.DataSource = Nothing
Set dbgCTE_imposto.DataSource = Nothing
txtChaveAcesso_CTE = ""

Exit Function
sdkjskdsjk:
MsgBox Err.Description
End Function
Private Sub cmdEnviarCTe_Click()
On Error GoTo sdkjskdsjk
Dim cChaveDeAcesso As String
If MsgBox("Deseja realmente enviar CTe para o sped?", vbQuestion + vbYesNo) = vbYes Then
    If Len(Trim(txtChaveAcesso_CTE)) > 0 Then
        Dim rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstValorServico As ADODB.Recordset, rstTomador As ADODB.Recordset, rstImposto As ADODB.Recordset
        Dim rstRem As ADODB.Recordset
        Set rstIde = dbgCTE_ide.DataSource
        Set rstDest = dbgCTE_dest.DataSource
        Set rstEmit = dbgCTE_emi.DataSource
         Set rstRem = dbgCTE_rem.DataSource
        Set rstImposto = dbgCTE_imposto.DataSource
        Set rstValorServico = dbgCTE_ValorServico.DataSource
        Set rstTomador = dbgCTE_TomadorServico.DataSource
        If EnviarCTeSPED(nIDMov_SPED, cChaveDeAcesso, rstIde, rstDest, rstEmit, rstImposto, rstValorServico, rstTomador, False, rstRem) Then
            MsgBox "CTe Fiscal Enviado com sucesso", vbInformation
            LimparForm_CTE
        Else
            MsgBox "Não foi possível enviar CTe Fiscal ", vbExclamation
        End If
        
    End If
End If

Exit Sub
sdkjskdsjk:
MsgBox Err.Description
End Sub

Private Sub cmdLerCTe_Click()
On Error GoTo djskjd
Dim clLista As New Collection
Dim cXml As String
Set clLista = BuscaArquivo_2("*.xml", CurDir, "Informe o arquivo xml da CTe")
If clLista.Count > 1 Then
    If MsgBox("Foi selecionado uma lista de arquivos XML. O processo de recebimento dos dados pelo SPED sera automatico. " & vbCrLf & "Confirma o processamento ?", vbQuestion + vbYesNo) = vbYes Then
        ProcessarLotesDeXML_CTe clLista
        MsgBox "Lote processado.Verificar resultado do processmanto", vbExclamation
    End If
Else
    If clLista.Count = 1 Then
        'bCarregandoItens = False
         If (LerXMLCTe(clLista(1))) Then
            'AtivarComponentes True
         End If
         'cArquivoXML = clLista(1)
    End If
End If

Exit Sub
djskjd:
MsgBox Err.Description
End Sub

Private Sub cmdExportarSped_Click()
On Error GoTo sdkjskdsjk
Dim cChaveDeAcesso As String
If MsgBox("Deseja realmente enviar NFe para o sped?", vbQuestion + vbYesNo) = vbYes Then
    Dim rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstTotais As ADODB.Recordset, rstTrans As ADODB.Recordset, rstProd As ADODB.Recordset
    Set rstIde = dbgIDE.DataSource
    Set rstDest = dbgDestinatario.DataSource
    Set rstEmit = dbgEmit.DataSource
    Set rstTotais = dbgTotais.DataSource
    Set rstTrans = dbgFrete.DataSource
    Set rstProd = dbgProduto.DataSource
    dbgProduto.Enabled = False
    
    If EnviarNfeSPED(nIDMov_SPED, cChaveDeAcesso, rstIde, rstDest, rstEmit, rstTotais, rstTrans, CInt(txtModalidadeFrete), rstProd, False) Then
        MsgBox "Nota Fiscal Enviada com sucesso", vbInformation
    Else
        MsgBox "Não foi possível enviar Nota Fiscal ", vbExclamation
    End If
    
    dbgProduto.Enabled = True


End If

Exit Sub
sdkjskdsjk:
MsgBox Err.Description

End Sub

Private Sub cmdFechar_Click()
If MsgBox("Deseja realmente fechar a tela de integração NFe ?", vbQuestion + vbYesNo) = vbYes Then

    Unload Me

End If
End Sub

Private Sub cmdImportarNFE_Click()
On Error GoTo sdkjsk
'Dim cArquivoXML As String

txtChaveDeAcesso = Replace(txtChaveDeAcesso, " ", "")
cArquivoXML = CurDir & "\infe\XmlEntradas\" & txtChaveDeAcesso & "-nfe.xml"

If Len(Trim(UCase(Dir(cArquivoXML)))) > 0 Then
    Kill cArquivoXML
End If

If Len(Trim(txtChaveDeAcesso)) <> 44 Then
   MsgBox "Chave de Acesso invalida", vbExclamation, "Integração NFE"
Else
   cmd = CurDir & "\dinNFE.exe " & CurDir & "\infe\XmlEntradas\ " & txtChaveDeAcesso
   Call ShellModal(cmd, vbNormalFocus)
   If Len(Trim(UCase(Dir(cArquivoXML)))) > 0 Then
     If LerXMLNfe(cArquivoXML) Then AtivarComponentes True
   End If
End If

Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub


Function LerXMLNfe(cNotaFiscal As String, Optional bLote As Boolean) As Boolean
On Error GoTo sdkjsk

Dim rstProdutos As New ADODB.Recordset
xmlNFe.async = False
xmlNFe.Load (cNotaFiscal)

Set dbgIDE.DataSource = LerXMLNfe_Tag("ide") 'LerXMLNfe_IDe()

Set dbgEmit.DataSource = LerXMLNfe_Tag("emit") ''LerXMLNfe_Emit()

Set dbgDestinatario.DataSource = LerXMLNfe_Tag("dest")

Set dbgInfoAdic.DataSource = LerXMLNfe_Tag("infAdic")
If dbgInfoAdic.Columns.Count > 0 Then
   dbgInfoAdic.Columns(0).Width = dbgInfoAdic.Width * 0.95
End If

Set dbgTotais.DataSource = LerXMLNfe_Tag("ICMSTot")

Set dbgFrete.DataSource = LerXMLNfe_Tag("transporta")

Set dbgVolume.DataSource = LerXMLNfe_Tag("vol")

Set rstProdutos = ProcessarTag_Prod()

Set dbgProduto.DataSource = rstProdutos

'dbgProduto.Columns("qCom").NumberFormat = "####"

txtModalidadeFrete = Tag_BuscaValoreSimples("modFrete")

txtChaveDeAcesso = Replace(Tag_BuscarAtributoSimples("infNFe", "Id"), "NFe", "")

If Not bLote Then
Datagrid_AjustarColunas dbgProduto
Datagrid_AjustarColunas dbgIDE
Datagrid_AjustarColunas dbgEmit
Datagrid_AjustarColunas dbgDestinatario
Datagrid_AjustarColunas dbgInfoAdic
Datagrid_AjustarColunas dbgTotais
Datagrid_AjustarColunas dbgFrete
Datagrid_AjustarColunas dbgVolume
End If

'If Not InicializarIntegracao(txtChaveDeAcesso, rstProdutos, RetornaCodigoLojaMatriz) Then
'   MsgBox "Não foi possivel carrega a nfe", vbExclamation
'   LimparForm
'End If

bCarregandoItens = True

LerXMLNfe = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function
Function LerXMLCTe(cNotaFiscal As String, Optional bLote As Boolean) As Boolean
On Error GoTo sdkjsk

Dim rstProdutos As New ADODB.Recordset
xmlNFe.async = False
xmlNFe.Load (cNotaFiscal)

txtChaveAcesso_CTE = Replace(Tag_BuscarAtributoSimples("infCte", "Id"), "CTe", "")

If Len(Trim(txtChaveAcesso_CTE)) = 0 Then
   LerXMLCTe = False
   Exit Function
End If

Set dbgCTE_ide.DataSource = LerXMLNfe_Tag("ide") 'LerXMLNfe_IDe()

Set dbgCTE_emi.DataSource = LerXMLNfe_Tag("emit") ''LerXMLNfe_Emit()

Set dbgCTE_rem.DataSource = LerXMLNfe_Tag("rem") ''LerXMLNfe_Emit()

Set dbgCTE_dest.DataSource = LerXMLNfe_Tag("dest")

Set dbgCTE_ValorServico.DataSource = LerXMLNfe_Tag("vPrest")

If Trim(Tag_BuscaValoreSimples("toma03")) <> "" Then
    Set dbgCTE_TomadorServico.DataSource = LerXMLNfe_Tag("toma03")
ElseIf Trim(Tag_BuscaValoreSimples("toma3")) <> "" Then
    Set dbgCTE_TomadorServico.DataSource = LerXMLNfe_Tag("toma3")
Else
    Set dbgCTE_TomadorServico.DataSource = LerXMLNfe_Tag("toma4")
End If
Dim rstImposto As New ADODB.Recordset

Set rstImposto = LerXMLNfe_Tag("ICMS")

Set dbgCTE_imposto.DataSource = rstImposto

If Not bLote Then
    Datagrid_AjustarColunas dbgCTE_ide
    Datagrid_AjustarColunas dbgCTE_emi
    Datagrid_AjustarColunas dbgCTE_dest
    Datagrid_AjustarColunas dbgCTE_imposto
    
End If


'bCarregandoItens = True

LerXMLCTe = True

Exit Function
sdkjsk:
MsgBox Err.Description
End Function

Function LimparForm() As Boolean
On Error GoTo dksjdksj
Set dbgIDE.DataSource = Nothing

Set dbgEmit.DataSource = Nothing

Set dbgDestinatario.DataSource = Nothing

Set dbgInfoAdic.DataSource = Nothing

Set dbgTotais.DataSource = Nothing

Set dbgFrete.DataSource = Nothing

Set dbgVolume.DataSource = Nothing

Set dbgProduto.DataSource = Nothing
txtChaveDeAcesso = ""
Exit Function
dksjdksj:
MsgBox Err.Description
End Function
Function LerXMLNfe_IDe() As ADODB.Recordset
On Error GoTo skdjsk
Dim no As IXMLDOMNodeList
Dim rstIde As New ADODB.Recordset

Set no = xmlNFe.getElementsByTagName("ide")
If no.Length > 0 Then
    For i = 0 To no.Item(0).childNodes.Length - 1
        If Not CriarResultset_Campo(rstIde, no.Item(0).childNodes(i).nodeName, Len(no.Item(0).childNodes(i).nodeTypedValue)) Then Exit Function
    Next
End If

rstIde.Open , , adOpenStatic, adLockBatchOptimistic
rstIde.AddNew
If no.Length > 0 Then
    For i = 0 To no.Item(0).childNodes.Length - 1
        rstIde.Fields(no.Item(0).childNodes(i).nodeName).Value = no.Item(0).childNodes(i).nodeTypedValue
    Next
End If

Set LerXMLNfe_IDe = rstIde

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function LerXMLNfe_Emit() As ADODB.Recordset
On Error GoTo skdjsk
Dim rstEmit As New ADODB.Recordset

Set rstEmit = LerXMLNfe_Emit_MontarRst()

Set LerXMLNfe_Emit = LerXMLNfe_EmitPrencherValores(Nothing, rstEmit)

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function LerXMLNfe_Emit_MontarRst(Optional node As IXMLDOMNodeList, Optional rstEmitTmp As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk
Dim no As IXMLDOMNodeList
Dim rstEmit As New ADODB.Recordset
If node Is Nothing Then
    Set no = xmlNFe.getElementsByTagName("emit")
  
Else
    Set no = node
    Set rstEmit = rstEmitTmp
End If

For i = 0 To no(0).childNodes.Length - 1
    
    If no.Item(0).childNodes(i).childNodes.Length > 1 Then
        LerXMLNfe_Emit_MontarRst xmlNFe.getElementsByTagName(no.Item(0).childNodes(i).nodeName), rstEmit
    Else
        If Not CriarResultset_Campo(rstEmit, no.Item(0).childNodes(i).nodeName, Len(no.Item(0).childNodes(i).nodeTypedValue)) Then Exit Function
    End If
Next
 

Set LerXMLNfe_Emit_MontarRst = rstEmit

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Function LerXMLNfe_EmitPrencherValores(Optional node As IXMLDOMNodeList, Optional rstEmit As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk
Dim no As IXMLDOMNodeList
If node Is Nothing Then
    Set no = xmlNFe.getElementsByTagName("emit")
Else
    Set no = node
End If

If rstEmit.State <> adStateOpen Then
    rstEmit.Open , , adOpenStatic, adLockBatchOptimistic
    rstEmit.AddNew
End If

For i = 0 To no(0).childNodes.Length - 1
    
    If no.Item(0).childNodes(i).childNodes.Length > 1 Then
        LerXMLNfe_EmitPrencherValores xmlNFe.getElementsByTagName(no.Item(0).childNodes(i).nodeName), rstEmit
    Else
        rstEmit.Fields(no.Item(0).childNodes(i).nodeName).Value = no.Item(0).childNodes(i).nodeTypedValue
    End If
Next
 

Set LerXMLNfe_EmitPrencherValores = rstEmit

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Private Sub Command1_Click()
 LerXMLNfe "D:\DTI\v1\infe\XmlEntradas\" & txtChaveDeAcesso & "-nfe.xml"
End Sub


Public Function VerSeJaExisteCampoRst(rst As ADODB.Recordset, cCampo As String) As Boolean
On Error GoTo skdjsk

For i = 0 To rst.Fields.Count - 1
    If rst.Fields(i).Name = cCampo Then
        VerSeJaExisteCampoRst = True
        Exit For
    End If
Next


Exit Function
skdjsk:
MsgBox Err.Description

End Function
Public Function CriarResultset_Campo(rstTemporario As ADODB.Recordset, cCampo As String, cTamanho As Integer) As Boolean
On Error GoTo dkajskdjask

Dim i As Integer


If Not VerSeJaExisteCampoRst(rstTemporario, cCampo) Then

    rstTemporario.Fields.Append cCampo, adVarChar, 1000

End If


'For i = 1 To clLista.Count
'    rstTmp.AddNew
'    rstTmp.Fields("Codigo_Campo").Value = clLista(i).CodigoCampo
'    rstTmp.Fields("Nome_Campo").Value = clLista(i).NomeCampo
'    rstTmp.Update
'Next

CriarResultset_Campo = True
Exit Function
dkajskdjask:
MsgBox Err.Description

End Function

Public Function CriarResultSet() As ADODB.Recordset
On Error GoTo dkajskdjask
'Dim iItem As New Item
Dim i As Integer

rstTmp.Fields.Append "Codigo_Campo", adVarChar, 20
rstTmp.Fields.Append "Nome_Campo", adVarChar, 50
rstTmp.Fields.Append "Conteudo", adVarChar, 100


For i = 1 To clLista.Count
    
    rstTmp.AddNew
    rstTmp.Fields("Codigo_Campo").Value = clLista(i).CodigoCampo
    rstTmp.Fields("Nome_Campo").Value = clLista(i).NomeCampo
    rstTmp.Update
    
Next


Exit Function
dkajskdjask:
MsgBox Err.Description

End Function


Function LerXMLNfe_Tag(cTag As String) As ADODB.Recordset
On Error GoTo skdjsk
Dim rstXml As New ADODB.Recordset

Set rstXml = LerXMLNfe_MontarRst(cTag, , rstXml)
'If rstXml.State = adStateOpen Then
Set LerXMLNfe_Tag = LerXMLNfe_PrencherValores(cTag, Nothing, rstXml)
'End If

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function LerXMLNfe_MontarRst(Optional cTag As String, Optional node As IXMLDOMNodeList, Optional rstTmpXml As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk
Dim no As IXMLDOMNodeList
Dim rstTmpXml_1 As New ADODB.Recordset
If node Is Nothing Then
    Set no = xmlNFe.getElementsByTagName(cTag)
Else
    Set no = node
    'Set rstTmpXml_1 = rstTmpXml
End If
If no.Length > 0 Then
    For i = 0 To no(0).childNodes.Length - 1
        If no.Item(0).childNodes(i).childNodes.Length > 1 Then
            LerXMLNfe_MontarRst cTag, xmlNFe.getElementsByTagName(no.Item(0).childNodes(i).nodeName), rstTmpXml
            'LerXMLNfe_MontarRst cTag, no.Item(0).childNodes(i), rstTmpXml_1
        Else
            If Not CriarResultset_Campo(rstTmpXml, no.Item(0).childNodes(i).nodeName, Len(no.Item(0).childNodes(i).nodeTypedValue)) Then Exit Function
        End If
    Next
End If
Set LerXMLNfe_MontarRst = rstTmpXml

Exit Function
skdjsk:

MsgBox Err.Description

End Function

Function LerXMLNfe_PrencherValores(Optional cTag As String, Optional node As IXMLDOMNodeList, Optional rstTag As ADODB.Recordset, Optional bNaoManterRegistroEmUmaLinha As Boolean, Optional nIndice As Integer) As ADODB.Recordset
On Error GoTo skdjsk
Dim no As IXMLDOMNodeList
If node Is Nothing Then
    Set no = xmlNFe.getElementsByTagName(cTag)
Else
    Set no = node
End If

If rstTag.State <> adStateOpen Then
    If rstTag.Fields.Count > 0 Then
        rstTag.Open , , adOpenStatic, adLockBatchOptimistic
    Else
        Exit Function
    End If
End If
If bNaoManterRegistroEmUmaLinha Or rstTag.RecordCount = 0 Then
   rstTag.AddNew
End If

For i = 0 To no(nIndice).childNodes.Length - 1
    
    If no.Item(nIndice).childNodes(i).childNodes.Length > 1 Then
        LerXMLNfe_PrencherValores cTag, xmlNFe.getElementsByTagName(no.Item(nIndice).childNodes(i).nodeName), rstTag
    Else
        If PesquisarNaColecao(rstTag.Fields, no.Item(nIndice).childNodes(i).nodeName) Then
            rstTag.Fields(no.Item(nIndice).childNodes(i).nodeName).Value = no.Item(nIndice).childNodes(i).nodeTypedValue
        End If
    End If
Next

Set LerXMLNfe_PrencherValores = rstTag

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function PesquisarNaColecao(fld As ADODB.Fields, cNomeCampo As String) As Boolean
On Error GoTo skdjskj

For i = 0 To fld.Count - 1
    If fld(i).Name = cNomeCampo Then
       PesquisarNaColecao = True
       Exit For
    End If
Next


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function PesquisarNaCollection(CL As Collection, cNomeCampo As String) As Boolean
On Error GoTo skdjskj

For i = 1 To CL.Count
    If CL(i) = cNomeCampo Then
       PesquisarNaCollection = True
       Exit For
    End If
Next


Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function ProcessarTag_Prod() As ADODB.Recordset
On Error GoTo skdjsk
Dim rstProd As New ADODB.Recordset


Dim noDet As IXMLDOMNodeList
Dim noProduto As IXMLDOMNodeList
Dim noImposto As IXMLDOMNodeList
Dim noImpostoIPI As IXMLDOMNodeList
Dim rstTmpXml_1 As New ADODB.Recordset
Set noDet = xmlNFe.getElementsByTagName("det")

For i = 0 To noDet.Length - 1
    Set noProduto = noDet.Item(i).childNodes
    If rstProd.Fields.Count = 0 Then
       rstProd.Fields.Append "Item", adVarChar, 3
       Set rstProd = LerXMLNfe_MontarRst("prod", noDet.Item(i).childNodes, rstProd)
       rstProd.Fields.Append "orig", adVarChar, 2
       rstProd.Fields.Append "CST", adVarChar, 3
       rstProd.Fields.Append "modBC", adVarChar, 2
       rstProd.Fields.Append "vBC", adVarChar, 10
       rstProd.Fields.Append "pICMS", adVarChar, 10
       rstProd.Fields.Append "vICMS", adVarChar, 10
       rstProd.Fields.Append "modBCST", adVarChar, 10
       rstProd.Fields.Append "vBCST", adVarChar, 10
       rstProd.Fields.Append "pICMSST", adVarChar, 10
       rstProd.Fields.Append "vICMSST", adVarChar, 10
       rstProd.Fields.Append "vBCSTRet", adVarChar, 10
       rstProd.Fields.Append "vICMSSTRet", adVarChar, 10
       rstProd.Fields.Append "pMVAST", adVarChar, 10
       rstProd.Fields.Append "pRedBC", adVarChar, 10
       rstProd.Fields.Append "pRedBCST", adVarChar, 10
       rstProd.Fields.Append "CST_IPI", adVarChar, 10
       rstProd.Fields.Append "vIPI", adVarChar, 10
       rstProd.Fields.Append "CSOSN", adVarChar, 10
       rstProd.Fields.Append "pCredSN", adVarChar, 10
       rstProd.Fields.Append "vCredICMSSN", adVarChar, 10
       
       
       
       If Not PesquisarNaColecao(rstProd.Fields, "xPed") Then
          rstProd.Fields.Append "xPed", adVarChar, 100
       End If
       
       If Not PesquisarNaColecao(rstProd.Fields, "nItemPed") Then
          rstProd.Fields.Append "nItemPed", adVarChar, 100
       End If
    End If
    
    If Not PesquisarNaColecao(rstProd.Fields, "vDesc") Then
          rstProd.Fields.Append "vDesc", adVarChar, 10
    End If
       
    
    
    LerXMLNfe_PrencherValores "prod", noDet.Item(i).childNodes, rstProd, True
    rstProd.Fields("Item").Value = i + 1
    Set noImposto = noProduto(1).childNodes(0).childNodes
    
    
    Dim nIndiceNoICms As Integer
    For ji = 0 To noProduto(1).childNodes.Length
         If noProduto(1).childNodes(ji).baseName = "ICMS" Then
             nIndiceNoICms = ji
             Exit For
         End If
    Next
    LerXMLNfe_PrencherValores noImposto(0).baseName, noProduto(1).childNodes(nIndiceNoICms).childNodes, rstProd, False
    
    
    For j = 0 To noProduto(1).childNodes.Length - 1
        
        If noProduto(1).childNodes(j).baseName = "IPI" Then
            Dim cValorIPI As String
            Set noImpostoIPI = noProduto(1).childNodes(j).childNodes
            
            
            For w = 0 To noImpostoIPI.Length - 1
               If noImpostoIPI(w).baseName = "IPINT" Or noImpostoIPI(w).baseName = "IPITrib" Then
                    rstProd.Fields("CST_IPI").Value = noImpostoIPI(w).selectSingleNode("CST").nodeTypedValue
                    If noImpostoIPI(w).baseName = "IPINT" Then
                        rstProd.Fields("vIPI").Value = 0
                    Else
                        rstProd.Fields("vIPI").Value = noImpostoIPI(w).selectSingleNode("vIPI").nodeTypedValue
                    End If
               End If
            Next
            
            Exit For
        End If
    Next
    
    
    

Next

Set ProcessarTag_Prod = rstProd


Exit Function
skdjsk:
MsgBox Err.Description

End Function

Private Sub cmdImprimirDanfe_Click()

If Len(Trim(cArquivoXML)) > 0 Then
   If Len(Trim(UCase(Dir(cArquivoXML)))) > 0 Then
      Call ShellModal("iDanfe.exe " & """" & cArquivoXML & """" & " <PROTOCOLO>", vbNormalFocus)
   Else
      MsgBox "Arquivo de nfe " & cArquivoXML & " não localizado", vbExclamation
   End If
Else
    MsgBox "Nenhum arquivo de nfe aberto", vbExclamation
End If
End Sub

Private Sub cmdIncluirDetNovoProduto_Click()
On Error GoTo skdjsk


If Not IncluirItemDetalhe() Then
    MsgBox "Não foi possível incluir o item", vbExclamation, Me.Caption
End If
   



Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Function IncluirItemDetalhe() As Boolean
On Error GoTo skdjsk

If dDaoIntegrarNFe.IniciarTransaction() Then
   If IncluirItemDetalhe_Acao() Then
      IncluirItemDetalhe = dDaoIntegrarNFe.GravarTransacao()
   Else
      dDaoIntegrarNFe.DefazerTransacao
   End If
End If
    
IncluirItemDetalhe = True
Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function IncluirItemDetalhe_Acao() As Boolean
On Error GoTo skdjsk
Dim rstDetalheIntegracao As New ADODB.Recordset
Dim cGTim As String
cGTim = PegarDadosProdutoDaNFE("cEAN")
Set rstDetalheIntegracao = DetalheIntegracao(txtChaveDeAcesso, cGTim)

If rstDetalheIntegracao.RecordCount = 0 Then
    If DetalheIntegracao_Incluir(txtChaveDeAcesso, cGTim, dcGrade.BoundText, cbAcao.ListIndex, 0, dcCor.BoundText) Then
        Set rstDetalheIntegracao = DetalheIntegracao(txtChaveDeAcesso, cGTim)
    Else
        MsgBox "Não foi possível incluir detalhe do item ", vbExclamation, Me.Caption
    End If
Else
    If rstTmpIntegracaoItem.RecordCount > 0 Then
       If rstTmpIntegracaoItem.Fields("CodigoGrade").Value = 0 Or rstTmpIntegracaoItem.Fields("cor").Value = 0 Then
          MsgBox "O Item já foi iniciado sem Tamanho e/ou Cor.", vbExclamation, "Integração NFE"
          Exit Function
       End If
    End If
End If

If Not DetalheIntegracaoItem_Incluir(RetornaCodigoLojaMatriz, rstDetalheIntegracao.Fields("Id_Nfe_Int_Compra").Value, CInt(dcGrade.BoundText), CInt(dcCor.BoundText), CCur(txtQtd), CCur(txtPreco)) Then Exit Function


IncluirItemDetalhe_Acao = True
Exit Function
skdjsk:
MsgBox Err.Description

End Function
Private Sub cmdLerDoArquivo_Click()
On Error GoTo djskjd
Dim clLista As New Collection
Dim cXml As String
Set clLista = BuscaArquivo_2("*.xml", CurDir, "Informe o arquivo xml da NFE")
If clLista.Count > 1 Then

    If MsgBox("Foi selecionado uma lista de arquivos XML. O processo de recebimento dos dados pelo SPED sera automatico. " & vbCrLf & "Confirma o processamento ?", vbQuestion + vbYesNo) = vbYes Then
        dbgProduto.Enabled = False
        ProcessarLotesDeXML clLista
        MsgBox "Lote processado.Verificar resultado do processmanto", vbExclamation
        dbgProduto.Enabled = True
    End If
    

    LimparForm
    
Else
    If clLista.Count = 1 Then
         
        bCarregandoItens = False
         If (LerXMLNfe(clLista(1))) Then
            AtivarComponentes True
         End If
         cArquivoXML = clLista(1)
         dbgEmit_RowColChange 0, 0
    End If
End If

Exit Sub
djskjd:
MsgBox Err.Description
End Sub
Function ProcessarLotesDeXML(clLista As Collection) As Boolean
On Error GoTo djskjd

frmResultadoProcessar.Show

'Dim rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstTotais As ADODB.Recordset, rstTrans As ADODB.Recordset, rstProd As ADODB.Recordset


Dim vrLista As Variant
Dim cArquivo As String
vrLista = Split(cLista, "|")
For i = 1 To clLista.Count
        Dim rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstTotais As ADODB.Recordset, rstTrans As ADODB.Recordset, rstProd As ADODB.Recordset
        cArquivo = clLista(i)
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & cArquivo & vbCrLf
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "LENDO :"
        If LerXMLNfe(cArquivo, True) Then
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "OK" & vbCrLf
        Else
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "NAO LIDO" & vbCrLf
        End If
        
        Set rstIde = dbgIDE.DataSource
        Set rstDest = dbgDestinatario.DataSource
        Set rstEmit = dbgEmit.DataSource
        Set rstTotais = dbgTotais.DataSource
        Set rstTrans = dbgFrete.DataSource
        Set rstProd = dbgProduto.DataSource
        If rstProd.State = 0 Then
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "OCORRERAM PROBLEMAS NA CARGA DOS PRODUTOS. VERIFICAR NFE" & vbCrLf
        Else
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "IMPORTANDO REGISTROS SPED :" & vbCrLf
        If EnviarNfeSPED(nIDMov_SPED, txtChaveDeAcesso, rstIde, rstDest, rstEmit, rstTotais, rstTrans, CInt(txtModalidadeFrete), rstProd, True) Then
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "OK" & vbCrLf
        Else
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "NAO ENVIADO" & vbCrLf
        End If
        End If
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "*********************" & vbCrLf & vbCrLf
                
Next


Exit Function
djskjd:
MsgBox Err.Description

End Function
Function ProcessarLotesDeXML_CTe(clLista As Collection) As Boolean
On Error GoTo djskjd

frmResultadoProcessar.Show

'Dim rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstTotais As ADODB.Recordset, rstTrans As ADODB.Recordset, rstProd As ADODB.Recordset


Dim vrLista As Variant
Dim cArquivo As String
vrLista = Split(cLista, "|")
For i = 1 To clLista.Count
        Dim rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstRem As ADODB.Recordset, rstImposto As ADODB.Recordset, rstValorServico As ADODB.Recordset, rstTomador As ADODB.Recordset
        cArquivo = clLista(i)
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & cArquivo & vbCrLf
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "LENDO :"
        If LerXMLCTe(cArquivo, True) Then
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "OK" & vbCrLf
        Else
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "NAO LIDO" & vbCrLf
        End If
        Set rstIde = dbgCTE_ide.DataSource
        Set rstDest = dbgCTE_dest.DataSource
        Set rstEmit = dbgCTE_emi.DataSource
        Set rstRem = dbgCTE_rem.DataSource
        Set rstImposto = dbgCTE_imposto.DataSource
        Set rstValorServico = dbgCTE_ValorServico.DataSource
        Set rstTomador = dbgCTE_TomadorServico.DataSource
        
        
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "IMPORTANDO REGISTROS SPED :" & vbCrLf
        If EnviarCTeSPED(nIDMov_SPED, txtChaveDeAcesso, rstIde, rstDest, rstEmit, rstImposto, rstValorServico, rstTomador, True, rstRem) Then
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "OK" & vbCrLf
        Else
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "NAO ENVIADO" & vbCrLf
        End If
        
        frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "*********************" & vbCrLf & vbCrLf
                
Next


Exit Function
djskjd:
MsgBox Err.Description
Resume Next
End Function


Function Datagrid_AjustarColunas(dbgGrid As DataGrid) As Boolean
On Error GoTo djskjd
Dim rstDataSource As New ADODB.Recordset
Set rstDataSource = dbgGrid.DataSource

If rstDataSource.State <> adStateClosed Then
    Max_Row = rstDataSource.RecordCount
    For c = 0 To dbgGrid.Columns.Count - 1
       Max_Wid = 0
       'For r = 0 To Max_Row
          rstDataSource.MoveFirst
          'While Not rstDataSource.EOF
                Wid = TextWidth(IIf(Len(dbgGrid.Columns(c).Value) < Len(dbgGrid.Columns(c).Caption), dbgGrid.Columns(c).Caption, dbgGrid.Columns(c).Value))
                Wid = Wid * 1.2
                If Max_Wid < Wid Then Max_Wid = Wid
         '       rstDataSource.MoveNext
         ' Wend
       'Next r
       dbgGrid.Columns(c).Width = Max_Wid + 240
    Next c
End If
Exit Function
djskjd:
MsgBox Err.Description

End Function


Function Tag_BuscaValoreSimples(cTag As String) As String
On Error GoTo sfksjdsk

    Dim no As IXMLDOMNodeList
    Set no = xmlNFe.getElementsByTagName(cTag)
    If no.Length > 0 Then
       Tag_BuscaValoreSimples = no.Item(0).nodeTypedValue
    End If
    
    
Exit Function
sfksjdsk:
MsgBox Err.Description

End Function


Function Tag_BuscarAtributoSimples(cTag As String, cAtributo As String) As String
On Error GoTo sfksjdsk

    Dim no As IXMLDOMNodeList
    Set no = xmlNFe.getElementsByTagName(cTag)
    If no.Length > 0 Then

       For i = 0 To no.Item(0).Attributes.Length - 1
            If no.Item(0).Attributes(i).baseName = cAtributo Then
               Tag_BuscarAtributoSimples = no.Item(0).Attributes(i).nodeTypedValue
            End If
       Next
    End If
    
    
Exit Function
sfksjdsk:
MsgBox Err.Description

End Function

Private Sub cmdLimparTudo_Click()
AtivarComponentes False
LimparForm
cArquivoXML = ""
txtChaveDeAcesso = ""

SSTab1.Tab = 0
End Sub
Sub AtivarComponentes(bStatus As Boolean)

cmdGerarCompra.Enabled = bStatus
cmdGravar.Enabled = bStatus
cmdLimparTudo.Enabled = bStatus
cmdREmoverSped.Enabled = bStatus
cmdExportarSped.Enabled = bStatus

cmdImportarNFE.Enabled = Not bStatus
cmdLerDoArquivo.Enabled = Not bStatus
txtChaveDeAcesso.Enabled = Not bStatus



End Sub

Private Sub cmdPesquisarMovSped_Click()
On Error GoTo skdjskjdk

If IsNumeric(dcMovimento.BoundText) And cmdPesquisarMovSped.Caption = "Pesquisar" Then
    nIDMov_SPED = CInt(dcMovimento.BoundText)
    Me.Caption = "Integração NFE  - Consultando Movimento : " & nIDMov_SPED & " - " & dcMovimento
    cmdPesquisarMovSped.Caption = "Terminar"
    dcMovimento.Enabled = False
    'SSTab1.TabEnabled(1) = True
    FrameNotas.Enabled = True
Else
    cmdPesquisarMovSped.Caption = "Pesquisar"
    'SSTab1.TabEnabled(1) = False
    nIDMov_SPED = 0
    dcMovimento.BoundText = "0"
    Me.Caption = "Integração NFE"
    dcMovimento.Enabled = True
    Set dbgNotasEntradas.DataSource = Nothing
    Set dbgItensNota.DataSource = Nothing
    FrameNotas.Enabled = False
    txtItemDoCadastro = ""
    lblTotaisItens = ""
    lblVinculado = ""
    lblSituacaoSPED = ""
End If

InicializarGridNota nIDMov_SPED

Exit Sub
skdjskjdk:
MsgBox Err.Description
End Sub

Private Sub cmdREmoverSped_Click()
On Error GoTo skdjsk


If PesquisarMovimentoSPED_ChaveDeAcesso(nIDMov_SPED, txtChaveDeAcesso).RecordCount > 0 Then
    Set rstMovimento = PesquisarMovimentoSPED(nIDMov_SPED)
    If Not IsNull(rstMovimento.Fields("Data_Geracao").Value) Then
         MsgBox "Nota fiscal faz parte do movimento que ja teve o arquivo Gerado", vbExclamation
    Else
        If MsgBox("Deseja realmente remover NFe do movimento sped atual?", vbQuestion + vbYesNo) = vbYes Then
            If (RemoverMovimentoSPED_ChaveDeAcesso(nIDMov_SPED, txtChaveDeAcesso)) Then
                MsgBox "Nota fiscal removido do movimento atual com sucesso", vbInformation
            Else
                MsgBox "Não foi possivel remover nota fiscal", vbExclamation
            End If
        End If
    
    End If
Else
    MsgBox "Nota fiscal ainda não faz parte do movimento", vbExclamation
End If


Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

Private Sub cmdVincular_Click()
On Error GoTo sdjskjdk
Dim rstTmpNotas As New ADODB.Recordset
Dim rstTmpItens As New ADODB.Recordset

Set rstTmpItens = dbgItensNota.DataSource
If rstTmpItens.AbsolutePosition > 0 Then
   Set rstTmpNotas = dbgNotasEntradas.DataSource
   Dim pProduto As New Produto
    
   Set pProduto = Sped_PesquisarProduto()
    
   If pProduto.CP_Codigo > 0 Then
      Dim cMsgPergunta As String
      cMsgPergunta = "VINCULANDO O ITEM DA NOTA :" & vbCrLf & vbCrLf & "( " & _
      rstTmpItens.Fields("num_item").Value & _
      " )" & rstTmpItens.Fields("cod_item").Value & vbCrLf & vbCrLf & _
      " AO ITEM DO CADASTRO ABAIXO :" & vbCrLf & vbCrLf & _
       "( " & pProduto.CP_Codigo & "  ) - " & pProduto.CP_Nome & vbCrLf & vbCrLf & _
      "CONFIRMA A OPERAÇÃO ?"

      If MsgBox(cMsgPergunta, vbQuestion + vbYesNo) = vbYes Then
         Dim nItem As Long
         
         nItem = rstTmpItens.AbsolutePosition
         
         If Sped_VincularProduto_SQL(nIDMov_SPED, rstTmpNotas.Fields("chv_nfe").Value, rstTmpItens.Fields("num_item").Value, pProduto.IG_ChaveUnica) Then
            txtItemDoCadastro = pProduto.CP_Codigo & " - " & pProduto.CP_Nome
            AtualizaUI_ItensNota_Acao
            
            Dim rstTmp As New ADODB.Recordset
            
            Set rstTmp = dbgItensNota.DataSource
            
            rstTmp.AbsolutePosition = nItem
            
            Set dbgItensNota.DataSource = rstTmp
            
            MsgBox "Item vinculado com sucesso", vbInformation
         Else
            MsgBox "Não foi possível realizar o vinculo do item da nota", vbExclamation
         End If
      End If
   End If

End If
Exit Sub
sdjskjdk:
MsgBox Err.Description
End Sub

Function Sped_VincularProduto_SQL(nIdMov As Long, cChaveDeAcesso As String, nItem As String, nCodigoSistema As Long) As Boolean
On Error GoTo sdjskjdk
'Dim pProduto  As New Produto

Dim cSQL As String

dDaoIntegrarNFe.ExecutaSQL "delete NFe_Integracao_Compra where itemvinculo='" & nItem & "' and id_mov=" & nIdMov & " and chavedeacesso='" & cChaveDeAcesso & "'"

cSQL = "INSERT INTO NFe_Integracao_Compra" & _
"(Id_Nfe_Int_Compra, Id_mov, Chavedeacesso, Procedimento, ItemVinculo, CodigoCompraSistema) " & _
"VALUES(" & dDaoIntegrarNFe.GerarNovoCodigoTabela(dDaoIntegrarNFe.GetObjetoConexao, "NFe_Integracao_Compra") & _
", " & nIdMov & ", '" & cChaveDeAcesso & "', 'VINCULAR A ITEM DO CADASTRO', '" & nItem & "', " & nCodigoSistema & ")"

Sped_VincularProduto_SQL = dDaoIntegrarNFe.ExecutaSQL(cSQL)

Exit Function
sdjskjdk:
MsgBox Err.Description

End Function

Function Sped_DesVincularProduto_SQL(nIdMov As Long, cChaveDeAcesso As String, nItem As String, nCodigoSistema As Long) As Boolean
On Error GoTo sdjskjdk
'Dim pProduto  As New Produto

Dim cSQL As String

cSQL = "delete NFe_Integracao_Compra where itemvinculo='" & nItem & "' and id_mov=" & nIdMov & " and chavedeacesso='" & cChaveDeAcesso & "'"

Sped_DesVincularProduto_SQL = dDaoIntegrarNFe.ExecutaSQL(cSQL)

Exit Function
sdjskjdk:
MsgBox Err.Description

End Function


Function Sped_PesquisarProduto() As Produto
On Error GoTo sdjskjdk
Dim pProduto  As New Produto
SendKeys "{backspace}"
Set Sped_PesquisarProduto = FuncoesExtras_LocalizarProdutoRapida(RetornaCodigoLojaMatriz, RetornaCodigoTabelaDePreco(dDaoIntegrarNFe.GetObjetoConexao, True), ".", RetornaCodigoFilialPadrao(Form1.lojaAtual.Recordset.Fields("codigo").Value))
Exit Function
sdjskjdk:
MsgBox Err.Description

End Function

Function AtualizarDadosItens(nIdMov As Long) As Boolean
On Error GoTo sdjskdjk

Dim rstTmpItens As New ADODB.Recordset

Set rstTmpItens = dbgItensNota.DataSource

If rstTmpItens.AbsolutePosition > 0 Then
   Dim rstTmpNotas  As New ADODB.Recordset
   
   Set rstTmpNotas = dbgNotasEntradas.DataSource
   
   Dim rstTmpDadosVinculo As New ADODB.Recordset
   
   Set rstTmpDadosVinculo = dDaoIntegrarNFe.GerarResultSet("select * from NFe_Integracao_Compra where chavedeacesso='" & rstTmpNotas.Fields("chv_nfe").Value & "' and id_mov=" & nIdMov & " and itemvinculo='" & rstTmpItens.Fields("num_item").Value & "'")
   txtItemDoCadastro = ""
   If rstTmpDadosVinculo.RecordCount > 0 Then
      Dim nCodigoProduto As Long
      nCodigoProduto = rstTmpDadosVinculo.Fields("CodigoCompraSistema").Value
      
      Dim rstDadosProduto As New ADODB.Recordset
      
      Set rstDadosProduto = dDaoIntegrarNFe.GerarResultSet("SELECT  cp.Codigo, cp.nome " & _
                "FROM itensgradeproduto ig INNER JOIN " & _
                      "cadproduto cp ON ig.codigo = cp.chaveunica " & _
                      " where ig.chaveunica=" & nCodigoProduto)
      If rstDadosProduto.RecordCount > 0 Then
         txtItemDoCadastro = rstDadosProduto.Fields("codigo").Value & " - " & rstDadosProduto.Fields("nome").Value
    
      End If
   End If

End If

Exit Function
sdjskdjk:
MsgBox Err.Description
End Function

Private Sub cmdVincularVarios_Click()
On Error GoTo skdjsk

Dim cTexto As String
Dim clRetorno As New Collection
Dim cIntervalo As String
cTexto = "Digite um intervalo de itens a vincular(Exemplo: 1-5 e/ou 1;2;6)"

cIntervalo = InputBox(cTexto, "Vincular por intervalos", "1-" & lblTotaisItens)

If Len(Trim(cIntervalo)) > 0 Then
   Set clRetorno = SPED_TransformarTextoEmColecion(cIntervalo)
   
   If clRetorno.Count > 0 Then
       SPED_VincularGrupo cIntervalo, clRetorno
   End If
End If



Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Function SPED_TransformarTextoEmColecion(cTexto As String) As Collection
On Error GoTo skdjskj
Dim clRetorno As New Collection
Dim vrIntervalos As Variant

vrIntervalos = Split(cTexto, ",")

For i = 0 To UBound(vrIntervalos)
    If vrIntervalos(i) Like "*-*" Then
       Dim vrIntervalosContinuos As Variant
       
       vrIntervalosContinuos = Split(vrIntervalos(i), "-")
       
       If UBound(vrIntervalosContinuos) >= 0 Then
          If IsNumeric(vrIntervalosContinuos(0)) And IsNumeric(vrIntervalosContinuos(1)) Then
             For j = vrIntervalosContinuos(0) To vrIntervalosContinuos(1)
                 If Not PesquisarNaCollection(clRetorno, CStr(j)) Then
                    
                    clRetorno.Add CStr(j)
                 End If
              Next
          Else
              MsgBox "O valor do intervalo precisa ser numerico", vbExclamation
              Exit Function
          End If
       End If
    ElseIf vrIntervalos(i) Like "*;*" Then
            Dim vrIntervalosNaoContinuos As Variant
            
            vrIntervalosNaoContinuos = Split(vrIntervalos(i), ";")
            
            For k = 0 To UBound(vrIntervalosNaoContinuos)
                If Not PesquisarNaCollection(clRetorno, CStr(vrIntervalosNaoContinuos(k))) Then
                   If IsNumeric(CStr(vrIntervalosNaoContinuos(k))) Then
                      clRetorno.Add CStr(vrIntervalosNaoContinuos(k))
                   Else
                      MsgBox "O valor do intervalo precisa ser numerico", vbExclamation
                      Exit Function
                   End If
                     
                End If
            Next
    Else
       If Not PesquisarNaCollection(clRetorno, CStr(vrIntervalos(i))) Then
          If IsNumeric(vrIntervalos(i)) Then
              clRetorno.Add vrIntervalos(i)
          Else
              MsgBox "O valor do intervalo precisa ser numerico", vbExclamation
              Exit Function
          End If
       End If
    End If
Next

Set SPED_TransformarTextoEmColecion = clRetorno

Exit Function
skdjskj:
MsgBox "Intervalo informado invalido : " & Err.Description
End Function
Function SPED_VincularGrupo(cTexto As String, clItens As Collection) As Boolean
On Error GoTo sdjskjdk

Dim rstTmpNotas As New ADODB.Recordset
Dim rstTmpItens As New ADODB.Recordset


Set rstTmpItens = dbgItensNota.DataSource
If rstTmpItens.AbsolutePosition > 0 Then
   Set rstTmpNotas = dbgNotasEntradas.DataSource
   Dim pProduto As New Produto
    
   Set pProduto = Sped_PesquisarProduto()
    
   If pProduto.CP_Codigo > 0 Then
      Dim cMsgPergunta As String
      cMsgPergunta = "VINCULANDO O(S) ITEM(S) DA NOTA :" & vbCrLf & vbCrLf & "( " & _
      cTexto & _
      " )" & vbCrLf & vbCrLf & _
      " AO ITEM DO CADASTRO ABAIXO :" & vbCrLf & vbCrLf & _
       "( " & pProduto.CP_Codigo & "  ) - " & pProduto.CP_Nome & vbCrLf & vbCrLf & _
      "CONFIRMA A OPERAÇÃO ?"

      If MsgBox(cMsgPergunta, vbQuestion + vbYesNo) = vbYes Then
         Dim nItem As Long
         
         nItem = rstTmpItens.AbsolutePosition
         Dim bOk As Boolean
         bOk = True
         For i = 1 To clItens.Count
            rstTmpItens.MoveFirst
            rstTmpItens.Find "num_item='" & clItens(i) & "'"
            If Not rstTmpItens.EOF Then
                If Not Sped_VincularProduto_SQL(nIDMov_SPED, rstTmpNotas.Fields("chv_nfe").Value, rstTmpItens.Fields("num_item").Value, pProduto.IG_ChaveUnica) Then
                   MsgBox "Não foi possível realizar o vinculo do item " & clItens(i) & " da nota", vbExclamation
                    bOk = False
                   Exit For
                End If
            End If
         Next
         If bOk Then
            txtItemDoCadastro = pProduto.CP_Codigo & " - " & pProduto.CP_Nome
            
            AtualizaUI_ItensNota_Acao
            
            MsgBox "Item vinculado com sucesso", vbInformation
          End If
       
      End If
   End If

End If
Exit Function
sdjskjdk:
MsgBox Err.Description

End Function
Function SPED_DesVincularGrupo(cTexto As String, clItens As Collection) As Boolean
On Error GoTo sdjskjdk

Dim rstTmpNotas As New ADODB.Recordset
Dim rstTmpItens As New ADODB.Recordset


Set rstTmpItens = dbgItensNota.DataSource
If rstTmpItens.AbsolutePosition > 0 Then
   Set rstTmpNotas = dbgNotasEntradas.DataSource
 '  If pProduto.CP_Codigo > 0 Then
      Dim cMsgPergunta As String
      cMsgPergunta = "DESVINCULANDO O(S) ITEM(S) DA NOTA :" & vbCrLf & vbCrLf & "( " & _
      cTexto & _
      " )" & vbCrLf & vbCrLf & _
      "CONFIRMA A OPERAÇÃO ?"

      If MsgBox(cMsgPergunta, vbQuestion + vbYesNo) = vbYes Then
         Dim nItem As Long
         
         nItem = rstTmpItens.AbsolutePosition
         Dim bOk As Boolean
         bOk = True
         For i = 1 To clItens.Count
            rstTmpItens.MoveFirst
            rstTmpItens.Find "num_item='" & clItens(i) & "'"
            If Not rstTmpItens.EOF Then
                If Not Sped_DesVincularProduto_SQL(nIDMov_SPED, rstTmpNotas.Fields("chv_nfe").Value, rstTmpItens.Fields("num_item").Value, 0) Then
                   MsgBox "Não foi possível realizar o vinculo do item " & clItens(i) & " da nota", vbExclamation
                    bOk = False
                   Exit For
                End If
            End If
         Next
         If bOk Then
            'txtItemDoCadastro = ""
            
            AtualizaUI_ItensNota_Acao
            
            MsgBox "Item(s) desvinculado(s) com sucesso", vbInformation
            
            SPED_DesVincularGrupo = True
            
          End If
       
      End If
   'End If

End If


Exit Function
sdjskjdk:
MsgBox Err.Description

End Function

Private Sub Command2_Click()

End Sub

Private Sub dbgEmit_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dkjsk

Dim rstTmpProd As New ADODB.Recordset
Dim rstTmpEmit As New ADODB.Recordset

Set rstTmpEmit = dbgEmit.DataSource
mskTotalvProd = "0"
If rstTmpEmit.AbsolutePosition > 0 And Not dbgProduto.DataSource Is Nothing Then
   Set rstTmpProd = dbgProduto.DataSource
   If rstTmpProd.RecordCount > 0 Then
      Dim vProd As Currency
      While Not rstTmpProd.EOF
            vProd = vProd + CCur(IIf(IsNull(rstTmpProd.Fields("vProd").Value), 0, rstTmpProd.Fields("vProd").Value))
            rstTmpProd.MoveNext
      Wend
      mskTotalvProd = vProd
   End If
End If


Exit Sub
dkjsk:
MsgBox Err.Description
End Sub


Private Sub dbgItensNota_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
   AtualizarDadosItens nIDMov_SPED
End If
End Sub

Private Sub dbgItensNota_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskj

AtualizarDadosItens nIDMov_SPED


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub dbgNotasEntradas_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
    AtualizaUI_ItensNota
    AtualizarDadosItens nIDMov_SPED
End If
End Sub

Private Sub dbgNotasEntradas_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo sdkjskdj

AtualizaUI_ItensNota

Exit Sub
sdkjskdj:
MsgBox Err.Description
End Sub
Function AtualizaUI_ItensNota()
frameCarregando.Visible = True
DoEvents
AtualizaUI_ItensNota_Acao
dbgItensNota.Refresh
frameCarregando.Visible = False
End Function
Function AtualizaUI_ItensNota_Acao()
On Error GoTo sdkjskdj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNotasEntradas.DataSource

'Debug.Print rstTmp.AbsolutePosition

If rstTmp.AbsolutePosition > 0 Then
   Dim arCamposFilhos  As Variant
   
   arCamposFilhos = Array("COD_ITEM|0200|3")
   
   Dim cChaveDeAcesso As String
   cChaveDeAcesso = rstTmp.Fields("chv_nfe").Value
   'Set dbgItensNota.DataSource = Sped_GerarResultSet_Preencher(nIDMov_SPED, "C170", cChaveDeAcesso, arCamposFilhos)
   Dim rstTmpItens As New ADODB.Recordset
   Set rstTmpItens = Sped_GerarResultSet_Preencher(nIDMov_SPED, "C170", cChaveDeAcesso, arCamposFilhos)
   
   Set dbgItensNota.DataSource = rstTmpItens
   If rstTmpItens.RecordCount > 0 Then
      Datagrid_AjustarColunas dbgItensNota
      
   End If
   lblTotaisItens = rstTmpItens.RecordCount
   
   lblVinculado = dDaoIntegrarNFe.GerarResultSet("select count(*) TotalVinculado from NFe_Integracao_Compra where id_mov=" & nIDMov_SPED & " and chavedeacesso='" & cChaveDeAcesso & "'").Fields("TotalVinculado").Value
   
   lblSituacaoSPED = IIf(Trim(lblTotaisItens) = Trim(lblVinculado), "OK", "PENDENTE")
   If lblSituacaoSPED = "OK" Then
      lblSituacaoSPED.BackColor = &HC00000
   Else
      lblSituacaoSPED.BackColor = &HFF&
   End If
   
End If
Exit Function
sdkjskdj:
MsgBox Err.Description


End Function
Private Sub dbgProduto_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjsk
If bCarregandoItens Then
    Dim rstTmpProdutos As New ADODB.Recordset
    Dim cChaveDeAcesso As String
    Set rstTmpProdutos = dbgProduto.DataSource
    With rstTmpProdutos
         If .AbsolutePosition > 0 Then
            frameSituacaoITem.Enabled = True
            
            lblItem = "[ " & .Fields("item").Value & " ] - " & .Fields("xProd").Value
            txtProduto = PesquisarGTin(.Fields("cEAN").Value, RetornaCodigoLojaMatriz)
            
            txtQtd = .Fields("qCom").Value
            
           
            

            lblSituacao.ForeColor = &H0&
            If cbAcao.ListCount > 4 Then
               cbAcao.RemoveItem (4)
            End If
            cbAcao.Enabled = True
            
            AtualizarDadosDetalhamento txtChaveDeAcesso, .Fields("cEAN").Value
            
            If Len(Trim(txtProduto)) = 0 Then
               lblSituacao = "<NAO LOCALIZADO>"
               clAcaoProduto.Add "NOVO PRODUTO"
               lblSituacao.ForeColor = &HFF&
               
            Else
               lblSituacao = "<LOCALIZADO>"
               cbAcao.AddItem "MOVIMENTAR ESTOQUE"
               cbAcao.ListIndex = cbAcao.ListCount - 1
               cbAcao.Enabled = False
               clAcaoProduto.Add "PRODUTO CADASTRADO"
               lblSituacao.ForeColor = &HFF0000
            End If
         End If
    End With
End If
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()

If Not bFormActive Then
    
    IniciarDCMovSped
    dcMovimento.BoundText = nIDMov_SPED
    bFormActive = True
    If nIDMov_SPED > 0 Then
       dcMovimento.Enabled = False
       
       'cmdPesquisarMovSped_Click
        
        frameMovimentoAtual.Enabled = False
    End If
    
    
    

End If

End Sub

Private Sub Form_Load()
dDaoIntegrarNFe.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
dDaoIntegrarNFe.FechaConexaoUniversal , True
End
End Sub
Function PesquisarGTin(cGtin As String, nLoja As Integer) As String
On Error GoTo sdjskj
If Len(Trim(cGtin)) > 0 Then
Dim rstTmpPesquisa As New ADODB.Recordset
Set rstTmpPesquisa = dDaoIntegrarNFe.GerarResultSet("select cp.codigo,cp.nome,isnull(ig.cor,'') cor ,isnull(ig.tamanho,'') tamanho from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where cp.loja=" & nLoja & " and ig.codbarraforn='" & cGtin & "' and ig.jafeito='S'")
With rstTmpPesquisa
    If .AbsolutePosition > 0 Then
        PesquisarGTin = rstTmpPesquisa.Fields("codigo").Value & " - " & rstTmpPesquisa.Fields("nome").Value & " " & rstTmpPesquisa.Fields("cor").Value & " " & rstTmpPesquisa.Fields("tamanho").Value
    End If
End With
End If
Exit Function
sdjskj:
MsgBox Err.Description
End Function

Function CarregarSituacaoProduto() As Boolean
On Error GoTo sdjskj
    Dim rstTmpProdutos As New ADODB.Recordset
    
    Set rstTmpProdutos = dbgProduto.DataSource
    With rstTmpProdutos
         If .AbsolutePosition > 0 Then
            lblItem = "Situação do Item : [ " & .Fields("item").Value & " ] - " & .Fields("xProd").Value
            txtProduto = PesquisarGTin(.Fields("cEAN").Value, RetornaCodigoLojaMatriz)
            lblSituacao.ForeColor = &H0&
            If Len(Trim(txtProduto)) = 0 Then
               lblSituacao = "<NAO LOCALIZADO>"
               clAcaoProduto.Add "NOVO PRODUTO"
               lblSituacao.ForeColor = &HFF&
            Else
               lblSituacao = "<LOCALIZADO>"
               clAcaoProduto.Add "PRODUTO CADASTRADO"
               lblSituacao.ForeColor = &HFF0000
            End If
         End If
    End With

Exit Function
sdjskj:
MsgBox Err.Description

End Function

Private Sub txtPesquisar_KeyPress(KeyAscii As Integer)
On Error GoTo sdjskj

If KeyAscii = 13 Then
    If Len(Trim(txtPesquisar)) > 0 Then
        'If txtPesquisar Like Repli("[0-9]", Len(Trim(txtPesquisar))) And Not Trim(txtPesquisar) Like " " Then
            Dim pProdutoSelecionado As New Produto
            Set pProdutoSelecionado = brMetodosDeNegocio.ConsultarProdutos(RetornaCodigoLojaMatriz, txtPesquisar, True, RetornaCodigoTabelaDePreco(dDaoIntegrarNFe.GetObjetoConexao, True))
            If pProdutoSelecionado.CP_Codigo > 0 Then
               lblProdutoVinculado = "[ " & pProdutoSelecionado.CP_Codigo & " ] - " & pProdutoSelecionado.CP_Nome & pProdutoSelecionado.IG_NomeCor & " " & pProdutoSelecionado.IG_CodTam
            End If
         'End If
     End If
End If

Exit Sub
sdjskj:
MsgBox Err.Description

End Sub

Function IniciarDbgItemVinculo() As Boolean
On Error GoTo skdjsk

Dim rstTmpProd As New ADODB.Recordset
Set rstTmpProd = dbgProduto.DataSource
With rstTmpProd
    If .AbsolutePosition > 0 Then
       Set cbItemPrincipalVinculo.RowSource = rstTmpProd
       cbItemPrincipalVinculo.BoundColumn = "Item"
       cbItemPrincipalVinculo.ListField = "xProd"
    End If
End With


Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function InicializarIntegracao(cChaveDeAcesso As String, rstProduto As ADODB.Recordset, nLoja As Integer) As Boolean
On Error GoTo skdjsk

If dDaoIntegrarNFe.IniciarTransaction Then
   If InicializarIntegracao_Acao(cChaveDeAcesso, rstProduto, nLoja) Then
      InicializarIntegracao = dDaoIntegrarNFe.GravarTransacao()
   Else
      dDaoIntegrarNFe.DefazerTransacao
   End If
End If

InicializarIntegracao = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
Function InicializarIntegracao_Acao(cChaveDeAcesso As String, rstProduto As ADODB.Recordset, nLoja As Integer) As Boolean
On Error GoTo skdjsk

Set rstIntegracao = dDaoIntegrarNFe.GerarResultSet("select * from NFe_Integracao_Compra where chavedeacesso='" & cChaveDeAcesso & "'")
If rstIntegracao.RecordCount = 0 Then
    With rstProduto
        rstProduto.MoveFirst
        If .AbsolutePosition > 0 Then
           .MoveFirst
           Dim cDadosProduto As String
           Dim Procedimento As String
           Dim cGtin As String
           While Not .EOF
                     cGtin = .Fields("cEAN").Value
                     cDadosProduto = PesquisarGTin(cGtin, nLoja)
                     
                     If Len(Trim(cDadosProduto)) = 0 Then
                        cDadosProduto = "NOVO PRODUTO"
                     End If
                     If Not dDaoIntegrarNFe.ExecutaSQL("insert into NFe_Integracao_Compra(Id_Nfe_Int_Compra,Chavedeacesso,Gtin,Procedimento) values " & _
                     "(" & GerarNovoCodigoTabela(dDaoIntegrarNFe.GetObjetoConexao, "NFe_Integracao_Compra") & ",'" & cChaveDeAcesso & "','" & cGtin & "','" & cDadosProduto & "')") Then Exit Function
                     .MoveNext
           Wend
        End If
    End With
End If

InicializarIntegracao_Acao = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function Inicialia_DcGrade(nLoja As Integer) As Boolean
On Error GoTo sdkjskj

Set dcGrade.RowSource = dDaoIntegrarNFe.GerarResultSet("select 0 codigo , '<SEM GRADE>' descricao  union  select codigo, descricao from grade where loja=" & nLoja)
dcGrade.ListField = "Descricao"
dcGrade.BoundColumn = "Codigo"

Inicialia_DcGrade = True
Exit Function
sdkjskj:
MsgBox Err.Description
End Function
Function Inicialia_DcCor(nLoja As Integer) As Boolean
On Error GoTo sdkjskj

Set dcCor.RowSource = dDaoIntegrarNFe.GerarResultSet("select 0 codigo , '<SEM COR>' descricao  union  select codigo, descricao from cores where loja=" & nLoja & " order by descricao")
dcCor.ListField = "Descricao"
dcCor.BoundColumn = "Codigo"

dcCor = True
Exit Function
sdkjskj:
MsgBox Err.Description
End Function


Function AtualizarDadosDetalhamento(cChaveDeAcesso As String, Gtim As String) As Boolean
On Error GoTo skdjsk


Dim rstNFe_Integracao_Compra As New ADODB.Recordset

Set rstNFe_Integracao_Compra = dDaoIntegrarNFe.GerarResultSet("select * from NFe_Integracao_Compra where chavedeacesso='" & cChaveDeAcesso & "' and gtin='" & Gtim & "'")
txtNomeNovoProduto = ""
If rstNFe_Integracao_Compra.RecordCount > 0 Then
   Dim rstNFe_Integracao_Compra_Detalhamento As New ADODB.Recordset
   cbAcao.ListIndex = IIf(IsNull(rstNFe_Integracao_Compra.Fields("Procedimento").Value), -1, rstNFe_Integracao_Compra.Fields("Procedimento").Value)
   If cbAcao = "NOVO PRODUTO" Then
      txtNomeNovoProduto = PegarDadosProdutoDaNFE("xProd")
      InicializarGridDetalhamento rstNFe_Integracao_Compra.Fields("Id_Nfe_Int_Compra").Value
   End If
   cbAcao.Enabled = False
Else
    cbAcao.Enabled = True
End If


AtualizarDadosDetalhamento = True
Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function DetalheIntegracaoItem_Incluir(nLojas As Integer, Id_Nfe_Int_Compra As Long, nCodigoGrade As Integer, nCor As Integer, nQuantidade As Currency, nPreco As Currency) As Boolean
On Error GoTo skdjsk

Dim cSQL As String
Dim rstTmpItensGrade As New ADODB.Recordset
If nCodigoGrade > 0 And nCor > 0 Then
    Set rstTmpItensGrade = dDaoIntegrarNFe.GerarResultSet("select isnull(ig.tamanho,'') tamanho " & _
                            "from grade g " & _
                                "inner join itenstabgrade ig " & _
                                    "on g.chaveunica=ig.codigo " & _
                                    "where g.codigo=" & nCodigoGrade & " and g.loja=" & nLojas & _
                            " order by ig.sequencia")
    With rstTmpItensGrade
         If .AbsolutePosition > 0 Then
            Dim cTamanho As String
            .MoveFirst
            While Not .EOF
                      cTamanho = .Fields("Tamanho").Value
                      cSQL = "insert into NFe_Integracao_Compra_Detalhamento(Id_Nfe_Int_Compra,Cor,Tamanho,Quantidade,Preco) values " & _
                            "(" & GerarNovoCodigoTabela(dDaoIntegrarNFe.GetObjetoConexao, "NFe_Integracao_Compra_Detalhamento") & "," & nCor & ",'" & cTamanho & "',0," & Replace(CStr(nPreco), ",", ".") & ")"
                        
                      If Not dDaoIntegrarNFe.ExecutaSQL(cSQL) Then Exit Function
                      .MoveNext
            Wend
            
         End If
    End With
Else
    
    
    cSQL = "insert into NFe_Integracao_Compra_Detalhamento(id,Id_Nfe_Int_Compra,Cor,Tamanho,Quantidade,Preco) values " & _
          "(" & GerarNovoCodigoTabela(dDaoIntegrarNFe.GetObjetoConexao, "NFe_Integracao_Compra_Detalhamento") & "," & Id_Nfe_Int_Compra & "," & nCor & ",''," & IIf(nCor = 0, Replace(CStr(nQuantidade), ",", "."), "0") & "," & Replace(CStr(nPreco), ",", ".") & ")"
          
    If Not dDaoIntegrarNFe.ExecutaSQL(cSQL) Then Exit Function
    
End If


DetalheIntegracaoItem_Incluir = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Function DetalheIntegracao(cChaveDeAcesso As String, Gtim As String) As ADODB.Recordset
On Error GoTo skdjsk
Dim nId_Nfe_Int_Compra As Long
Dim rstNFe_Integracao_Compra As New ADODB.Recordset

Set DetalheIntegracao = dDaoIntegrarNFe.GerarResultSet("select * from NFe_Integracao_Compra where chavedeacesso='" & cChaveDeAcesso & "' and gtin='" & Gtim & "'")

Exit Function
skdjsk:
MsgBox Err.Description

End Function


Function DetalheIntegracao_Incluir(cChaveDeAcesso As String, Gtim As String, nCodigoGrade As Integer, cProcedimento As String, nItemVinculo As Integer, nCor As Integer) As Boolean
On Error GoTo skdjsk
Dim nId_Nfe_Int_Compra As Long
Dim rstNFe_Integracao_Compra As New ADODB.Recordset

Set rstNFe_Integracao_Compra = DetalheIntegracao(cChaveDeAcesso, Gtim)

If rstNFe_Integracao_Compra.RecordCount = 0 Then
   nId_Nfe_Int_Compra = GerarNovoCodigoTabela(dDaoIntegrarNFe.GetObjetoConexao, "NFe_Integracao_Compra")
   If Not dDaoIntegrarNFe.ExecutaSQL("insert into NFe_Integracao_Compra(Id_Nfe_Int_Compra,Chavedeacesso,Gtin,Procedimento,ItemVinculo,CodigoGrade,cor) values " & _
     "(" & GerarNovoCodigoTabela(dDaoIntegrarNFe.GetObjetoConexao, "NFe_Integracao_Compra") & ",'" & cChaveDeAcesso & "','" & Gtim & "','" & cProcedimento & "'," & nItemVinculo & "," & nCodigoGrade & "," & nCor & ")") Then
      Exit Function
   End If
End If

DetalheIntegracao_Incluir = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Function PegarDadosProdutoDaNFE(cCampo As String) As String
On Error GoTo skdjsk

Dim rstTmpDadosProduto As New ADODB.Recordset
Set rstTmpDadosProduto = dbgProduto.DataSource
With rstTmpDadosProduto
     If .AbsolutePosition > 0 Then
         PegarDadosProdutoDaNFE = rstTmpDadosProduto.Fields(cCampo).Value
     End If
End With

Exit Function
skdjsk:
MsgBox Err.Description

End Function

Private Sub txtPreco_LostFocus()
If Not IsNumeric(txtPreco) Then
    MsgBox "Valor do preco inválido ", vbExclamation, Me.Caption
    txtPreco = "0"
    txtPreco.SetFocus
End If
End Sub


Function InicializarGridDetalhamento(nIdDetalhamento As Long) As Boolean
On Error GoTo skdjsk
Dim cSQL As String

cSQL = "SELECT     ISNULL(cores.descricao, '<SEM COR>') AS COR, " & _
"Case WHEN " & _
    "ISNULL(NFe_Integracao_Compra_Detalhamento.Tamanho, '') ='' " & _
       "THEN '< SEM TAMANHO >' " & _
       "Else NFe_Integracao_Compra_Detalhamento.Tamanho " & _
       "END AS TAMANHO, " & _
"NFe_Integracao_Compra_Detalhamento.Quantidade," & _
"NFe_Integracao_Compra_Detalhamento.preco  , TP.descricao TBPRECO " & _
"From NFe_Integracao_Compra_Detalhamento " & _
    "LEFT OUTER JOIN Cores " & _
        "ON NFe_Integracao_Compra_Detalhamento.Cor = cores.codigo" & _
    " CROSS JOIN TABELADEPRECO TP " & _
    "WHERE NFe_Integracao_Compra_Detalhamento.Id_Nfe_Int_Compra=" & nIdDetalhamento
    
Set dbgDetalhamentoNovoItem.DataSource = dDaoIntegrarNFe.GerarResultSet(cSQL)
        
InicializarGridDetalhamento = True
        
Exit Function
skdjsk:
MsgBox Err.Description
        
End Function



Function FormatarCamposNFe(cValor As String) As String
On Error GoTo sdjskdjk
Dim cValorFormatado As String
Dim nPosSeparador As Integer

nPosSeparador = IIf(InStr(cValor, ",") = 0, InStr(cValor, "."), InStr(cValor, ","))

cValorFormatado = Mid(cValor, 1, nPosSeparador - 1) & Get_AgrupamentoDinheiro & CDbl(Mid(cValor, nPosSeparador + 1, Len(cValor) - nPosSeparador))

FormatarCamposNFe = cValorFormatado

Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

Function EnviarCTeSPED(nIdMov As Long, cChaveDeAcesso As String, rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstImposto As ADODB.Recordset, rstValorServico As ADODB.Recordset, rstTomador As ADODB.Recordset, bLote As Boolean, rstRem As ADODB.Recordset) As Boolean
On Error GoTo sdjskdjk


Dim nIDMovAtual As Integer
Dim cChaveDeAcessoAtual As String
If rstIde.RecordCount > 0 Then
   rstIde.MoveFirst
End If
    
cChaveDeAcessoAtual = Replace(Tag_BuscarAtributoSimples("infCte", "Id"), "CTe", "")

If dDaoIntegrarNFe.IniciarTransaction Then
   If EnviarCTeSPED_Acao(nIdMov, cChaveDeAcessoAtual, rstIde, rstDest, rstEmit, rstImposto, rstValorServico, rstTomador, bLote, rstRem) Then
      dDaoIntegrarNFe.GravarTransacao
      EnviarCTeSPED = True
    Else
      dDaoIntegrarNFe.DefazerTransacao
    End If
End If

Exit Function

sdjskdjk:
MsgBox Err.Description
End Function
Function EnviarCTeSPED_Acao(nIdMov As Long, cChaveDeAcesso As String, rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstImposto As ADODB.Recordset, rstValorServico As ADODB.Recordset, rstTomador As ADODB.Recordset, bLote As Boolean, rstRem As ADODB.Recordset) As Boolean
On Error GoTo sdjskdjk
Dim rstMovSPed As New ADODB.Recordset
Dim dDataEmissao As Date
Dim dDataEntradaESaida As Date
Dim cDataEntradaESaida As String
Dim nLojasMovimento As Integer
Dim rstDadosLojaMovimento As New ADODB.Recordset
Dim cCNPJNFe As String
Dim cTipoNFe As String
Dim UFLoja As String
Dim UFEmitente As String

If PesquisarMovimentoSPED_ChaveDeAcesso_CTE(nIdMov, "CTe" & cChaveDeAcesso).RecordCount > 0 Then
    If bLote Then
       frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "CTE fiscal ja foi importado para o movimento" & vbCrLf
       
       frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "Atualizando CTE fiscal ja foi importado para o movimento" & vbCrLf
       If Not PesquisarMovimentoSPED_ExcluirChaveDeAcesso(nIdMov, "CTe" & cChaveDeAcesso) Then
          frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "Nao foi possivel atualizar a CTe" & vbCrLf
          Exit Function
       End If
    Else
        If MsgBox("CTE fiscal ja foi importado para o movimento. Deseja reimportar a nota ?", vbQuestion + vbYesNo) = vbYes Then
           If Not PesquisarMovimentoSPED_ExcluirChaveDeAcesso(nIdMov, "CTe" & cChaveDeAcesso) Then
              MsgBox "Não foi possivel cancelar o movimento", vbExclamation
              Exit Function
           End If
        Else
            Exit Function
        End If
        
    End If
    
End If

If rstIde.AbsolutePosition < 0 Then
   rstIde.MoveFirst
End If

cTipoNFe = rstIde.Fields("tpCTe").Value

dDataEmissao = Format(Left(rstIde.Fields("dhEmi").Value, 10), "dd/mm/yyyy")
 
dDataEntradaESaida = dDataEmissao

Set rstMovSPed = PesquisarMovimentoSPED(nIdMov)

nLojasMovimento = rstMovSPed.Fields("Loja").Value

Set rstDadosLojaMovimento = dDaoIntegrarNFe.GerarResultSet("select * from lojas where codigo=" & nLojasMovimento)

If rstDest.AbsolutePosition < 0 Then
   rstDest.MoveFirst
End If
If rstEmit.AbsolutePosition < 0 Then
   rstEmit.MoveFirst
End If

UFLoja = rstDadosLojaMovimento.Fields("Estado").Value

UFEmitente = rstEmit.Fields("UF").Value

If IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF")) <> DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) Or cTipoNFe = "0" Then  'entrada
    If dDataEmissao > rstMovSPed.Fields("Data_fim").Value Then
        If bLote Then
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "A data de entrada da CTe fiscal de entrada é superior a data final do movimento : " & rstMovSPed.Fields("Data_fim").Value & ". A nota não pode ser inserida no movimento sped de " & rstMovSPed.Fields("Data_ini").Value & " - " & rstMovSPed.Fields("Data_fim").Value & vbCrLf
        Else
            MsgBox "A data de entrada da CTe fiscal [ " & dDataEmissao & " ] de entrada é superior a data final do movimento : " & rstMovSPed.Fields("Data_fim").Value & ". O CTe não pode ser inserida no movimento sped de " & rstMovSPed.Fields("Data_ini").Value & " - " & rstMovSPed.Fields("Data_fim").Value
        End If
        Exit Function
    End If
End If


If DeixarSomenteNumero(BuscarCampoNoRstSemError(rstDest, "CNPJ")) <> DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) And DeixarSomenteNumero(BuscarCampoNoRstSemError(rstEmit, "CNPJ")) <> DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) Then
   If bLote Then
       frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "O dest/emitente desse CTe de é diferente da vinculado ao movimento SPED [" & rstDadosLojaMovimento.Fields("CNPJ") & " - " & rstDadosLojaMovimento.Fields("nome") & "]" & vbCrLf
   Else
     MsgBox "O destinatário/emitente desse CTe é diferente do vinculado ao movimento SPED [" & rstDadosLojaMovimento.Fields("CNPJ") & " - " & rstDadosLojaMovimento.Fields("nome") & "]", vbExclamation
   End If
   Exit Function
End If

Dim IND_EMIT  As String

If IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF")) = DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) Then
    IND_EMIT = "0"
Else
    IND_EMIT = "1"
End If

Dim COD_SIT As String

'If COD_SIT = "00" Then
    If Not EnviarNfeSPED_Registro_0150(nIdMov, rstIde, rstEmit, rstDest, "CTe" & cChaveDeAcesso) Then Exit Function
'End If
If Not EnviarCTeSPED_Registro_D100(nIdMov, rstIde, rstEmit, rstImposto, "CTe" & cChaveDeAcesso, rstValorServico, rstTomador, rstRem, rstDest) Then Exit Function

Dim cTomador As String

cTomador = Trim(rstTomador.Fields("toma").Value)

If Not EnviarCTeSPED_Registro_D190(nIdMov, UFEmitente, UFLoja, rstImposto, "CTe" & cChaveDeAcesso, rstValorServico, cTomador) Then Exit Function

EnviarCTeSPED_Acao = True

Exit Function

sdjskdjk:
MsgBox Err.Description
Resume Next
End Function


Function EnviarNfeSPED(nIdMov As Long, cChaveDeAcesso As String, rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstTotais As ADODB.Recordset, rstTrans As ADODB.Recordset, nModFrete As Integer, rstProduto As ADODB.Recordset, bLote As Boolean) As Boolean
On Error GoTo sdjskdjk


Dim nIDMovAtual As Integer
Dim cChaveDeAcessoAtual As String
If rstIde.RecordCount > 0 Then
   rstIde.MoveFirst
End If
    
cChaveDeAcessoAtual = Replace(Tag_BuscarAtributoSimples("infNFe", "Id"), "NFe", "")

If dDaoIntegrarNFe.IniciarTransaction Then
   If EnviarNfeSPED_Acao(nIdMov, cChaveDeAcessoAtual, rstIde, rstDest, rstEmit, rstTotais, rstTrans, nModFrete, rstProduto, bLote) Then
      dDaoIntegrarNFe.GravarTransacao
      EnviarNfeSPED = True
    Else
      dDaoIntegrarNFe.DefazerTransacao
    End If
End If

Exit Function

sdjskdjk:
MsgBox Err.Description
End Function
Function EnviarNfeSPED_Acao(nIdMov As Long, cChaveDeAcesso As String, rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstTotais As ADODB.Recordset, rstTrans As ADODB.Recordset, nModFrete As Integer, rstProduto As ADODB.Recordset, bLote As Boolean) As Boolean
On Error GoTo sdjskdjk
Dim rstMovSPed As New ADODB.Recordset
Dim dDataEmissao As Date
Dim dDataEntradaESaida As Date
Dim cDataEntradaESaida As String
Dim nLojasMovimento As Integer
Dim rstDadosLojaMovimento As New ADODB.Recordset
Dim cCNPJNFe As String
Dim cTipoNFe As String
Dim UFLoja As String
Dim UFEmitente As String
'Dim cTPNF As String

'if rstProduto.'



If PesquisarMovimentoSPED_ChaveDeAcesso(nIdMov, cChaveDeAcesso).RecordCount > 0 Then
    If bLote Then
       frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "Nota fiscal ja foi importada para o movimento" & vbCrLf
       If chkAtualizarNfe.Value = 0 Then
           Exit Function
       End If
       frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "Atualizando Nota fiscal ja foi importada para o movimento" & vbCrLf
       If Not PesquisarMovimentoSPED_ExcluirChaveDeAcesso(nIdMov, cChaveDeAcesso) Then
          frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "Nao foi possivel atualizar a nfe" & vbCrLf
          Exit Function
       End If
    Else
        If MsgBox("Nota fiscal ja foi importada para o movimento. Deseja reimportar a nota ?", vbQuestion + vbYesNo) = vbYes Then
           If Not PesquisarMovimentoSPED_ExcluirChaveDeAcesso(nIdMov, cChaveDeAcesso) Then
              MsgBox "Não foi possivel cancelar o movimento", vbExclamation
              Exit Function
           End If
        Else
            Exit Function
        End If
        
    End If
    
End If

If rstIde.AbsolutePosition < 0 Then
   rstIde.MoveFirst
End If

cTipoNFe = rstIde.Fields("tpNF").Value
cDataEmissao = BuscarCampoNoRstSemError(rstIde, "dEmi")  'rstIde.Fields("dEmi").Value
If Len(Trim(cDataEmissao)) = 0 Then
   cDataEmissao = BuscarCampoNoRstSemError(rstIde, "dhEmi")  'rstIde.Fields("dEmi").Value
   dDataEmissao = CDate(Left(cDataEmissao, 10))
Else
   dDataEmissao = cDataEmissao
End If
'dDataEmissao = BuscarCampoNoRstSemError(rstIde, "dEmi")  'rstIde.Fields("dEmi").Value
cDataEntradaESaida = BuscarCampoNoRstSemError(rstIde, "dSaiEnt")
If Len(Trim(cDataEntradaESaida)) > 0 Then
    cDataEntradaESaida = BuscarCampoNoRstSemError(rstIde, "dhSaiEnt")
End If
If IsDate(cDataEntradaESaida) Then
   dDataEntradaESaida = CDate(cDataEntradaESaida)
Else
   dDataEntradaESaida = dDataEmissao
End If

Set rstMovSPed = PesquisarMovimentoSPED(nIdMov)

nLojasMovimento = rstMovSPed.Fields("Loja").Value

Set rstDadosLojaMovimento = dDaoIntegrarNFe.GerarResultSet("select * from lojas where codigo=" & nLojasMovimento)


'If dDataEmissao < rstMovSPed.Fields("Data_ini").Value Or dDataEmissao > rstMovSPed.Fields("Data_fim").Value Then
'    MsgBox "A Nota fiscal emitida em  : " & dDataEmissao & " não pode ser inserida no movimento sped de " & rstMovSPed.Fields("Data_ini").Value & " - " & rstMovSPed.Fields("Data_fim").Value
'    Exit Function
'End If

If Not rstDest Is Nothing Then
    If rstDest.AbsolutePosition < 0 Then
       rstDest.MoveFirst
    End If
End If
If rstEmit.AbsolutePosition < 0 Then
   rstEmit.MoveFirst
End If

UFLoja = rstDadosLojaMovimento.Fields("Estado").Value

UFEmitente = rstEmit.Fields("UF").Value


If IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF")) = DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) And cTipoNFe = "1" Then  'saida
    If chkValidarNotaSaida.Value = 1 Then
        If VerificarNFE_Saida_Autorizada(txtChaveDeAcesso).RecordCount = 0 Then
            If bLote Then
                frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "A nota fiscal eletrõnica de saída não esta autorizada pela SEFA" & vbCrLf
            Else
                MsgBox "A nota fiscal eletrõnica de saída não esta autorizada pela SEFA", vbExclamation
            End If
            
            Exit Function
        End If
    End If
    If (dDataEmissao < rstMovSPed.Fields("Data_ini").Value Or dDataEmissao > rstMovSPed.Fields("Data_fim").Value) _
         And (dDataEntradaESaida < rstMovSPed.Fields("Data_ini").Value Or dDataEntradaESaida > rstMovSPed.Fields("Data_fim").Value) Then
        If bLote Then
            frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "A Nota fiscal de saida emitida em  : " & dDataEmissao & " não pode ser inserida no movimento sped de " & rstMovSPed.Fields("Data_ini").Value & " - " & rstMovSPed.Fields("Data_fim").Value & vbCrLf
        Else
            MsgBox "A Nota fiscal de saida emitida em  : " & dDataEmissao & " não pode ser inserida no movimento sped de " & rstMovSPed.Fields("Data_ini").Value & " - " & rstMovSPed.Fields("Data_fim").Value
        End If
        Exit Function
    End If
End If

If IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF")) <> DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) Or cTipoNFe = "0" Then  'entrada
    'Dim cDataEntSaidaNFE As String
    'cDataEntSaida = BuscarCampoNoRstSemError(rstIde, "dSaiEnt")
    'If Len(Trim(cDataEntSaidaNFE)) > 0 Then
        'dDataEntradaESaida = CDate(cDataEntSaidaNFE)
        If dDataEmissao > rstMovSPed.Fields("Data_fim").Value Then
            If bLote Then
                frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "A data de entrada da nota fiscal de entrada é superior a data final do movimento : " & rstMovSPed.Fields("Data_fim").Value & ". A nota não pode ser inserida no movimento sped de " & rstMovSPed.Fields("Data_ini").Value & " - " & rstMovSPed.Fields("Data_fim").Value & vbCrLf
            Else
                MsgBox "A data de entrada da nota fiscal [ " & dDataEmissao & " ] de entrada é superior a data final do movimento : " & rstMovSPed.Fields("Data_fim").Value & ". A nota não pode ser inserida no movimento sped de " & rstMovSPed.Fields("Data_ini").Value & " - " & rstMovSPed.Fields("Data_fim").Value
            End If
            Exit Function
        End If
    'End If


End If
Dim serie As String
serie = rstIde.Fields("mod").Value
If Trim(serie) <> "65" Then
   If DeixarSomenteNumero(BuscarCampoNoRstSemError(rstDest, "CNPJ")) <> DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) And DeixarSomenteNumero(BuscarCampoNoRstSemError(rstEmit, "CNPJ")) <> DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) Then
      If bLote Then
          frmResultadoProcessar.txtResultado.Text = frmResultadoProcessar.txtResultado.Text & "O dest/emitente dessa nota de é diferente da vinculado ao movimento SPED [" & rstDadosLojaMovimento.Fields("CNPJ") & " - " & rstDadosLojaMovimento.Fields("nome") & "]" & vbCrLf
      Else
        MsgBox "O destinatário/emitente dessa nota  é diferente do vinculado ao movimento SPED [" & rstDadosLojaMovimento.Fields("CNPJ") & " - " & rstDadosLojaMovimento.Fields("nome") & "]", vbExclamation
      End If
      Exit Function
   End If 'End If
End If
If rstProduto.AbsolutePosition < 0 Then
   rstProduto.MoveFirst
End If


If rstTotais.AbsolutePosition < 0 Then
   rstTotais.MoveFirst
End If

If Not rstTrans Is Nothing Then
    If rstTrans.RecordCount > 0 Then
       rstTotais.MoveFirst
    End If
End If
Dim IND_EMIT  As String



If IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF")) = DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) Then
    IND_EMIT = "0"
Else
    IND_EMIT = "1"
End If

Dim COD_SIT As String

If VerificarNFE_SaidaCancelada(cChaveDeAcesso).RecordCount > 0 Then
    COD_SIT = "02" 'cancelado
Else
    COD_SIT = "00" 'regular
End If


If COD_SIT = "00" Then
    If Not EnviarNfeSPED_Registro_0150(nIdMov, rstIde, rstEmit, rstDest, cChaveDeAcesso) Then Exit Function
End If


Dim IDEmitente  As String
Dim COD_PART As String
IDEmitente = IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF"))
If DeixarSomenteNumero(IDEmitente) = DeixarSomenteNumero(rstDadosLojaMovimento.Fields("CNPJ").Value) Then
   If Not rstDest Is Nothing Then
        COD_PART = BuscarCampoNoRstSemError(rstDest, "CNPJ")
        If COD_PART = "" Then
           COD_PART = BuscarCampoNoRstSemError(rstDest, "CPF")
        End If
   End If
Else
     COD_PART = IDEmitente
    'COD_PART = BuscarCampoNoRstSemError(rstEmit, "CNPJ")
     If COD_PART = "" Then
         COD_PART = BuscarCampoNoRstSemError(rstEmit, "CPF")
     End If
End If

If COD_SIT = "00" And IND_EMIT = 1 Or chkNotaManual.Value = 1 Then
    
    If Not EnviarNfeSPED_Registro_0200(nIdMov, rstProduto, cChaveDeAcesso, IND_EMIT, COD_PART) Then Exit Function
End If

If Not EnviarNfeSPED_Registro_C100(nIdMov, cChaveDeAcesso, rstIde, rstDest, rstEmit, rstTotais, rstTrans, nModFrete, IIf(chkNotaManual.Value = 1, True, False), cTipoNFe) Then Exit Function

If COD_SIT = "00" And IND_EMIT = 1 Or chkNotaManual.Value = 1 Then
    If Not EnviarNfeSPED_Registro_C170(nIdMov, rstProduto, txtChaveDeAcesso, IND_EMIT, "", COD_PART, UFLoja, UFEmitente) Then Exit Function
End If

If COD_SIT = "00" Then
    If Not EnviarNfeSPED_Registro_C190(nIdMov, rstProduto, txtChaveDeAcesso, IND_EMIT, UFLoja, UFEmitente) Then Exit Function
End If



EnviarNfeSPED_Acao = True

Exit Function

sdjskdjk:
MsgBox Err.Description
Resume Next
End Function
Function BuscarCampoNoRstSemError(rstTmp As ADODB.Recordset, cCampo As String) As String
On Error GoTo sdjskdjk

For i = 0 To rstTmp.Fields.Count - 1
    If rstTmp(i).Name = cCampo Then
       BuscarCampoNoRstSemError = rstTmp(cCampo).Value
       Exit Function
    End If
Next


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function
Function VerificarNFE_SaidaCancelada(cChaveDeAcesso As String) As ADODB.Recordset
On Error GoTo djskj

Dim cSQL As String
cSQL = "SELECT     NFE_Cancelamento.*" & _
"FROM         NFE_Cancelamento INNER JOIN " & _
                      "Nfe_IDE ON NFE_Cancelamento.CodigoNFe = Nfe_IDE.CodigoNFE where not NFE_Cancelamento.protocolodecancelamento  is null and NFE_Cancelamento.chNFe='" & cChaveDeAcesso & "'"

Set VerificarNFE_SaidaCancelada = dDaoIntegrarNFe.GerarResultSet(cSQL)


Exit Function
djskj:
MsgBox Err.Description
End Function

Function VerificarNFE_Saida_Autorizada(cChaveDeAcesso As String) As ADODB.Recordset
On Error GoTo djskj

Dim cSQL As String
cSQL = "SELECT     *  " & _
"FROM         nfe_ide " & _
                      " where chavedeacesso='NFe" & cChaveDeAcesso & "' and not protocolo is null"

Set VerificarNFE_Saida_Autorizada = dDaoIntegrarNFe.GerarResultSet(cSQL)


Exit Function
djskj:
MsgBox Err.Description
End Function

Function EnviarNfeSPED_Registro_C190(nIdMov As Long, rstProduto As ADODB.Recordset, cChaveDeAcesso As String, IND_EMIT As String, UFLoja As String, UFEmitente As String) As Boolean
On Error GoTo djskj
Dim cRegistros_190 As String
Dim rstTmpRegistro_C190 As New ADODB.Recordset
rstTmpRegistro_C190.Fields.Append "Totalizador", adVarChar, 100
rstTmpRegistro_C190.Fields.Append "VL_OPR", adCurrency
rstTmpRegistro_C190.Fields.Append "VL_BC_ICMS", adCurrency
rstTmpRegistro_C190.Fields.Append "VL_ICMS", adCurrency
rstTmpRegistro_C190.Fields.Append "VL_BC_ICMS_ST", adCurrency
rstTmpRegistro_C190.Fields.Append "VL_ICMS_ST", adCurrency
rstTmpRegistro_C190.Fields.Append "VL_RED_BC", adCurrency
rstTmpRegistro_C190.Fields.Append "VL_IPI", adCurrency
rstTmpRegistro_C190.Fields.Append "COD_OBS", adVarChar, 6




rstTmpRegistro_C190.Open , , adOpenStatic, adLockOptimistic

Dim clTotReg190 As New Collection
Dim cTotReg190 As String
With rstProduto
     .MoveFirst
     Dim cCFOP As String
     Dim nValorRedBC As Currency
     While Not .EOF
             
             
            If IND_EMIT = "0" Then
                cCFOP = rstProduto.Fields("CFOP").Value
            Else
                 cCFOP = rstProduto.Fields("CFOP").Value
                If UFLoja = UFEmitente Then
                    cCFOP = "1102" '& Mid(cCFOP, 2, 4) '"1102" ' compras para comercialização  - dentro do estado
                Else
                   cCFOP = "2102" '& Mid(cCFOP, 2, 4) '"2102" ' compras para comercialização  - dentro do estado
                End If
            End If
            
            CSOSN = IIf(BuscarCampoNoRstSemError(rstProduto, "CSOSN") = "", "", BuscarCampoNoRstSemError(rstProduto, "CSOSN"))
            If CSOSN <> "" Then
               CST_ICMS = CSOSN
               ALIQ_ICMS = "0,00"  'Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("PCREDSN").Value = "", FormatarNumeroPadraoRegional_2("0,00"), rstProduto.Fields("PCREDSN").Value)))
               cTotReg190 = CST_ICMS & "|" & cCFOP & "|" & ALIQ_ICMS
            Else
                CST_ICMS = rstProduto.Fields("CST").Value
                ALIQ_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("pICMS").Value = "", FormatarNumeroPadraoRegional_2("0,00"), rstProduto.Fields("pICMS").Value)))
                cTotReg190 = "0" & CST_ICMS & "|" & cCFOP & "|" & ALIQ_ICMS
            End If
            
            
            
            
            If rstTmpRegistro_C190.RecordCount > 0 Then
                rstTmpRegistro_C190.MoveFirst
            End If
            
            rstTmpRegistro_C190.Find "Totalizador='" & cTotReg190 & "'"
            
            If rstTmpRegistro_C190.EOF Then
                rstTmpRegistro_C190.AddNew
                rstTmpRegistro_C190.Fields("Totalizador").Value = cTotReg190
            End If
                        
            If CSOSN <> "" Then
                'rstTmpRegistro_C190.Fields("VL_BC_ICMS").Value =  'IIf(IsEmpty(rstTmpRegistro_C190.Fields("VL_BC_ICMS").Value), 0, rstTmpRegistro_C190.Fields("VL_BC_ICMS").Value) + FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("vProd").Value = "", FormatarNumeroPadraoRegional_2("0,00"), rstProduto.Fields("vProd").Value))
                'rstTmpRegistro_C190.Fields("VL_ICMS").Value = IIf(IsEmpty(rstTmpRegistro_C190.Fields("VL_ICMS").Value), 0, rstTmpRegistro_C190.Fields("VL_ICMS").Value) + FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("VCREDICMSSN").Value = "", FormatarNumeroPadraoRegional_2("0,00"), rstProduto.Fields("VCREDICMSSN").Value))
            Else
                rstTmpRegistro_C190.Fields("VL_BC_ICMS").Value = IIf(IsEmpty(rstTmpRegistro_C190.Fields("VL_BC_ICMS").Value), 0, rstTmpRegistro_C190.Fields("VL_BC_ICMS").Value) + FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("vBC").Value = "", FormatarNumeroPadraoRegional_2("0,00"), rstProduto.Fields("vBC").Value))
                rstTmpRegistro_C190.Fields("VL_ICMS").Value = IIf(IsEmpty(rstTmpRegistro_C190.Fields("VL_ICMS").Value), 0, rstTmpRegistro_C190.Fields("VL_ICMS").Value) + FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("vICMS").Value = "", FormatarNumeroPadraoRegional_2("0,00"), rstProduto.Fields("vICMS").Value))
            
            End If
            
            rstTmpRegistro_C190.Fields("VL_BC_ICMS_ST").Value = 0
            rstTmpRegistro_C190.Fields("VL_ICMS_ST").Value = 0
            rstTmpRegistro_C190.Fields("VL_RED_BC").Value = 0
            Dim nValorIPIItem As Currency
            Dim nValorDescItem As Currency
            If Not IsEmpty(rstProduto.Fields("vIPI").Value) Then
                If Not IsNumeric(rstProduto.Fields("vIPI").Value) Then
                    nValorIPIItem = 0
                Else
                    nValorIPIItem = CCur(FormatarNumeroPadraoRegional_2(rstProduto.Fields("vIPI").Value))
                End If
            Else
                 nValorIPIItem = 0
            End If
            Dim nValorProd As Currency
            
            If Not IsNumeric(BuscarCampoNoRstSemError(rstProduto, "vDesc")) Then
                nValorDescItem = 0
            Else
                nValorDescItem = CCur(FormatarNumeroPadraoRegional_2(BuscarCampoNoRstSemError(rstProduto, "vDesc")))
            End If
            
            If Not IsNumeric(rstProduto.Fields("vProd").Value) Then
                nValorProd = 0
            Else
                nValorProd = CCur(FormatarNumeroPadraoRegional_2(rstProduto.Fields("vProd").Value))
            End If
                
            If CST_ICMS = "20" Or CST_ICMS = "70" Then
                rstTmpRegistro_C190.Fields("VL_RED_BC").Value = CCur(rstTmpRegistro_C190.Fields("VL_RED_BC").Value) + (nValorProd - CCur(FormatarNumeroPadraoRegional_2(rstProduto.Fields("vBC").Value)))
            End If
               
        
            
            rstTmpRegistro_C190.Fields("VL_IPI").Value = CCur(rstTmpRegistro_C190.Fields("VL_IPI").Value) + nValorIPIItem
             
            rstTmpRegistro_C190.Fields("VL_OPR").Value = CCur(rstTmpRegistro_C190.Fields("VL_OPR").Value) + nValorIPIItem + nValorProd - nValorDescItem
            
            .MoveNext
     Wend
End With
With rstTmpRegistro_C190
If .RecordCount > 0 Then
    .MoveFirst
    While Not .EOF
            
            
             cRegistros_190 = "|C190|" & .Fields("TOTALIZADOR").Value & "|" & _
             Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTmpRegistro_C190.Fields("VL_OPR").Value)) & "|" & _
             Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTmpRegistro_C190.Fields("VL_BC_ICMS").Value)) & "|" & _
             Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTmpRegistro_C190.Fields("VL_ICMS").Value)) & "|" & _
             Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTmpRegistro_C190.Fields("VL_BC_ICMS_ST").Value)) & "|" & _
             Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTmpRegistro_C190.Fields("VL_ICMS_ST").Value)) & "|" & _
             Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTmpRegistro_C190.Fields("VL_RED_BC").Value)) & "|" & _
             Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTmpRegistro_C190.Fields("VL_IPI").Value)) & "||"
             If Not IncluirRegistroMovimentoSPED("C190", nIdMov, cRegistros_190, cChaveDeAcesso) Then
                Exit Function
             End If
                 
    
            .MoveNext
    Wend
End If
End With



EnviarNfeSPED_Registro_C190 = True

Exit Function
djskj:
MsgBox Err.Description


End Function
Function EnviarCTeSPED_Registro_D190(nIdMov As Long, UFEmitente As String, UFDestinario As String, rstImposto As ADODB.Recordset, CHV_CTE As String, rstValorServico As ADODB.Recordset, Tomador As String) As Boolean
On Error GoTo sdskjdk
Dim RegistroD190 As String

Dim Reg_01 As String
Dim CST_ICMS As String
Dim CFOP As String
Dim ALIQ_ICMS As String
Dim VL_OPR As String
Dim VL_BC_ICMS As String
Dim VL_ICMS As String
Dim VL_RED_Bc As String
Dim COD_OBS As String
Reg_01 = "D190"
If UFDestinario = UFEmitente Then
    CFOP = "1353"
Else
    CFOP = "2353"
End If



If rstImposto.Fields.Count > 1 Then
    CST_ICMS = "0" & rstImposto.Fields("cst")
    If rstImposto.Fields("cst") = "00" And Tomador = "3" Then
        ALIQ_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstImposto.Fields("pICMS")))
        VL_OPR = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstValorServico.Fields("vTPrest")))
        VL_BC_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstImposto.Fields("vBC")))
        VL_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstImposto.Fields("vICMS")))
    Else
        CST_ICMS = "041"
        ALIQ_ICMS = "0,00"
        VL_OPR = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstValorServico.Fields("vTPrest")))
        VL_BC_ICMS = "0,00"
        VL_ICMS = "0,00"
    End If
Else
    CST_ICMS = "041"
    ALIQ_ICMS = "0,00"
    VL_OPR = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstValorServico.Fields("vTPrest")))
    VL_BC_ICMS = "0,00"
    VL_ICMS = "0,00"
    
End If
VL_RED_Bc = "0,00"
COD_OBS = ""

RegistroD190 = "|" & Reg_01 & "|" & CST_ICMS & "|" & CFOP & "|" & ALIQ_ICMS & "|" & VL_OPR & "|" & VL_BC_ICMS & "|" & VL_ICMS & "|" & VL_RED_Bc & "|" & COD_OBS & "|"

If Not IncluirRegistroMovimentoSPED("D190", nIdMov, RegistroD190, CHV_CTE) Then Exit Function

EnviarCTeSPED_Registro_D190 = True
Exit Function
sdskjdk:
MsgBox Err.Description
End Function


Function EnviarCTeSPED_Registro_D100(nIdMov As Long, rstIde As ADODB.Recordset, rstEmit As ADODB.Recordset, rstImposto As ADODB.Recordset, CHV_CTE As String, rstValorServico As ADODB.Recordset, rstTomador As ADODB.Recordset, rstRem As ADODB.Recordset, rstDest As ADODB.Recordset) As Boolean
On Error GoTo sdskjdk
Dim RegistroD100 As String
Dim Reg_01 As String
Dim IND_OPER_02 As String
Dim IND_EMIT_03 As String
Dim COD_PART_04 As String
Dim COD_MOD_05 As String
Dim COD_SIT_06 As String
Dim SER_07 As String
Dim SUB_08 As String
Dim NUM_DOC_09 As String
Dim CHV_CTE_10 As String
Dim DT_DOC_11 As String
Dim DT_A_P_12 As String
Dim TP_CTE_13 As String
Dim CHV_CTE_REF_14 As String
Dim VL_DOC_15 As String
Dim VL_DESC_16 As String
Dim IND_FRT_17 As String
Dim VL_SERV_18 As String
Dim VL_BC_ICMS_19 As String
Dim VL_ICMS_20 As String
Dim VL_NT_21 As String
Dim COD_INF_22 As String
Dim COD_CTA_23 As String
Dim COD_MUNIC_ORIGEM As String
Dim COD_MUNIC_DEST As String

Dim rstTmpMov  As New ADODB.Recordset

Set rstTmpMov = PesquisarMovimentoSPED(nIdMov)

Dim dDataEmissao As Date
Dim dData_Ini As Date
Dim dData_fin As Date
dData_Ini = rstTmpMov.Fields("Data_ini").Value
dData_fim = rstTmpMov.Fields("Data_Fim").Value

Reg_01 = "D100"
IND_OPER_02 = "0"
IND_EMIT_03 = "1"
COD_PART_04 = IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF"))
COD_MOD_05 = IIf(Not bNotaManual, rstIde.Fields("mod").Value, "01")
COD_SIT_06 = "00"
SER_07 = rstIde.Fields("serie").Value
SUB_08 = ""
NUM_DOC_09 = rstIde.Fields("nCT").Value
CHV_CTE_10 = DeixarSomenteNumero(CHV_CTE)
DT_DOC_11 = Format(Left(rstIde.Fields("dhEmi").Value, 10), "ddmmyyyy")
DT_A_P_12 = Format(dData_fim, "ddmmyyyy")
TP_CTE_13 = rstIde.Fields("tpCTe").Value
CHV_CTE_REF_14 = ""
VL_DOC_15 = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstValorServico.Fields("vTPrest")))
VL_DESC_16 = "0,00"
IND_FRT_17 = rstTomador.Fields("toma").Value
If IND_FRT_17 = "0" Or IND_FRT_17 = "2" Or IND_FRT_17 = "3" Then
  IND_FRT_17 = "1"
ElseIf IND_FRT_17 = "1" Then
   IND_FRT_17 = "0"
Else
    IND_FRT_17 = "2"
End If
   
Dim cTomador As String

cTomador = Trim(rstTomador.Fields("toma").Value)
   
VL_SERV_18 = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstValorServico.Fields("vTPrest")))
If rstImposto.Fields.Count > 1 Then
    If rstImposto.Fields("CST").Value = "00" And cTomador = "3" Then
        VL_BC_ICMS_19 = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstImposto.Fields("vBC")))
        VL_ICMS_20 = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstImposto.Fields("vICMS")))
    Else
        VL_BC_ICMS_19 = "0,00"
        VL_ICMS_20 = "0,00"
    End If
        
Else
    VL_ICMS_20 = "0,00"
    VL_BC_ICMS_19 = "0,00"
End If
VL_NT_21 = "0,00"
COD_INF_22 = ""
COD_CTA_23 = ""
COD_MUNIC_DEST = rstDest.Fields("cMun").Value
COD_MUNIC_ORIGEM = rstRem.Fields("cMun").Value
RegistroD100 = "|" & Reg_01 & "|" & IND_OPER_02 & "|" & IND_EMIT_03 & "|" & COD_PART_04 & "|" & COD_MOD_05 & "|" & COD_SIT_06 & "|" & SER_07 & "|" & _
 SUB_08 & "|" & NUM_DOC_09 & "|" & CHV_CTE_10 & "|" & DT_DOC_11 & "|" & DT_A_P_12 & "|" & TP_CTE_13 & "|" & CHV_CTE_REF_14 & "|" & VL_DOC_15 & "|" & _
 VL_DESC_16 & "|" & IND_FRT_17 & "|" & VL_SERV_18 & "|" & VL_BC_ICMS_19 & "|" & VL_ICMS_20 & "|" & VL_NT_21 & "|" & COD_INF_22 & "|" & _
 COD_CTA_23 & "|" & COD_MUNIC_ORIGEM & "|" & COD_MUNIC_DEST & "|"

If Not IncluirRegistroMovimentoSPED("D100", nIdMov, RegistroD100, CHV_CTE) Then Exit Function


EnviarCTeSPED_Registro_D100 = True
Exit Function
sdskjdk:
MsgBox Err.Description
Resume Next
End Function

Function EnviarNfeSPED_Registro_0150(nIdMov As Long, rstIde As ADODB.Recordset, rstEmit As ADODB.Recordset, rstDest As ADODB.Recordset, cChaveDeAcesso As String) As Boolean
On Error GoTo djskj
Dim cRegistro_0150 As String
Dim IDEmitente As String
Dim COD_PART As String
Dim rsDadosLoja  As New ADODB.Recordset
Set rsDadosLoja = dDaoIntegrarNFe.GerarResultSet("select * from lojas where codigo=" & PesquisarMovimentoSPED(nIdMov).Fields("Loja").Value)
Dim serie As String
serie = Trim(rstIde.Fields("mod").Value)
IDEmitente = IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF"))
If DeixarSomenteNumero(IDEmitente) = DeixarSomenteNumero(rsDadosLoja.Fields("CNPJ").Value) Then
   If serie <> "65" Then
        COD_PART = BuscarCampoNoRstSemError(rstDest, "CNPJ")
        'COD_PART = BuscarCampoNoRstSemError(rstDest, "CNPJ")
        If COD_PART = "" Then
            COD_PART = BuscarCampoNoRstSemError(rstDest, "CPF")
        End If
        COD_PART = DeixarSomenteNumero(COD_PART)
        Nome = Replace(rstDest.Fields("xNome").Value, "'", "")
        COD_PAIS = BuscarCampoNoRstSemError(rstDest, "cPais")
         If COD_PAIS = "" Then
           COD_PAIS = "1058"
        End If
        CNPJ = BuscarCampoNoRstSemError(rstDest, "CNPJ")
        CPF = BuscarCampoNoRstSemError(rstDest, "CPF")
        IE = BuscarCampoNoRstSemError(rstDest, "IE")
        If Trim(UCase(IE)) = "ISENTO" Then
            IE = ""
        End If
        
    
        
        COD_MUN = rstDest.Fields("cMun").Value
        SUFRAMA = BuscarCampoNoRstSemError(rstDest, "SUFRAMA")
        ENDER = rstDest.Fields("xLgr").Value
        NUM = Left(rstDest.Fields("nro").Value, 10)
        COMPL = ""
        Bairro = rstDest.Fields("xBairro").Value
    End If
Else
   COD_PART = IDEmitente
   'COD_PART = BuscarCampoNoRstSemError(rstEmit, "CNPJ")
    If COD_PART = "" Then
        COD_PART = BuscarCampoNoRstSemError(rstEmit, "CPF")
    End If
    COD_PART = DeixarSomenteNumero(CStr(COD_PART))
    Nome = Replace(rstEmit.Fields("xNome").Value, "'", "")
    COD_PAIS = BuscarCampoNoRstSemError(rstEmit, "cPais")
    If COD_PAIS = "" Then
       COD_PAIS = "1058"
    End If
    CNPJ = BuscarCampoNoRstSemError(rstEmit, "CNPJ")
    CPF = BuscarCampoNoRstSemError(rstEmit, "CPF")
    IE = BuscarCampoNoRstSemError(rstEmit, "IE")
    COD_MUN = rstEmit.Fields("cMun").Value
    SUFRAMA = BuscarCampoNoRstSemError(rstEmit, "SUFRAMA")
    ENDER = rstEmit.Fields("xLgr").Value
    NUM = Left(rstEmit.Fields("nro").Value, 10)
    COMPL = ""
    Bairro = rstEmit.Fields("xBairro").Value
End If


cRegistro_0150 = "|0150|" & COD_PART & "|" & Nome & "|" & COD_PAIS & "|" & CNPJ & "|" & CPF & "|" & _
                    IE & "|" & COD_MUN & "|" & SUFRAMA & "|" & ENDER & "|" & NUM & "|" & COMPL & "|" & Bairro & "|"


If dDaoIntegrarNFe.GerarResultSet("select 1  from sped_mov_det where id_mov=" & nIdMov & " and codigo_registro='0150' and conteudo like '|0150|" & COD_PART & "%|%'").RecordCount = 0 Then
    If Not IncluirRegistroMovimentoSPED("0150", nIdMov, Replace(cRegistro_0150, "'", " "), cChaveDeAcesso) Then Exit Function
End If


EnviarNfeSPED_Registro_0150 = True
Exit Function
djskj:
MsgBox Err.Description
Resume Next
End Function
Function EnviarNfeSPED_Registro_0190(nIDMod As Long, cUN As String, cChaveDeAcesso As String) As Boolean
On Error GoTo djskj

'/cUN = DeixarSomenteAlfaNum(cUN)


If dDaoIntegrarNFe.GerarResultSet("select 1  from sped_mov_det where id_mov=" & nIDMod & " and codigo_registro='0190' and conteudo like '|0190|" & cUN & "|%'").RecordCount = 0 Then
   If Not IncluirRegistroMovimentoSPED("0190", nIDMod, "|0190|" & cUN & "|" & cUN & "..|", cChaveDeAcesso) Then
       Exit Function
   End If
End If

EnviarNfeSPED_Registro_0190 = True


Exit Function
djskj:
MsgBox Err.Description


End Function

Function EnviarNfeSPED_Registro_0200(nIdMov As Long, rstProduto As ADODB.Recordset, cChaveDeAcesso As String, IND_EMIT As String, COD_PART As String) As Boolean
On Error GoTo djskj


Dim cRegistro_0200 As String
With rstProduto
     If .RecordCount > 0 Then
        .MoveFirst
        Dim cCodProd As String
        While Not .EOF
            If IND_EMIT = "1" Then
                cCodProd = rstProduto.Fields("cProd").Value & "-" & COD_PART
            Else
                cCodProd = rstProduto.Fields("cProd").Value & "DTI"
            End If
            DESCR_ITEM = Replace(Replace(rstProduto.Fields("xProd").Value, "'", ""), "|", "-")
            COD_BARRA = ""
            COD_ANT_ITEM = ""
            UNID_INV = DeixarSomenteAlfaNum(rstProduto.Fields("uCom").Value)
            TIPO_ITEM = "00"
            COD_NCM = BuscarCampoNoRstSemError(rstProduto, "NCM")
            If Len(Trim(COD_NCM)) = 0 Then
                COD_NCM = "56031290"
            End If
            EX_IPI = ""
            COD_GEN = ""
            COD_LST = ""
            ALIQ_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("pICMS").Value = "", "0,00", rstProduto.Fields("pICMS").Value)))
            If PesquisarMovimentoSPED_0200(nIdMov, cCodProd, cChaveDeAcesso).RecordCount = 0 Then
            
               cRegistro_0200 = "|0200|" & cCodProd & "|" & Replace(DESCR_ITEM, "'", " ") & "|" & codbarra & "|" & COD_ANT_ITEM & "|" & _
               UNID_INV & "|" & TIPO_ITEM & "|" & COD_NCM & "|" & EX_IPI & "|" & COD_GEN & "|" & COD_LST & "|" & ALIQ_ICMS & "||"
               If Not IncluirRegistroMovimentoSPED("0200", nIdMov, cRegistro_0200, cChaveDeAcesso) Then Exit Function
               
            End If
            
            If Not EnviarNfeSPED_Registro_0190(nIdMov, CStr(UNID_INV), cChaveDeAcesso) Then Exit Function
            
            .MoveNext
        Wend

     End If
End With


EnviarNfeSPED_Registro_0200 = True


Exit Function
djskj:
MsgBox Err.Description


End Function
Function Sped_CFOPEntrada(CFOPOrigem As String) As String
On Error GoTo djskj





Exit Function
djskj:
MsgBox Err.Description


End Function
Function EnviarNfeSPED_Registro_C170(nIdMov As Long, rstProduto As ADODB.Recordset, cChaveDeAcesso As String, IND_EMIT As String, IND_OPER As String, COD_PART As String, UFLoja As String, UFEmitente As String) As Boolean
On Error GoTo djskj

Dim cDadosRegistro_C170 As String
With rstProduto
    
     If .RecordCount > 0 Then
        .MoveFirst
        
        While Not .EOF
        
            
            NUM_ITEM = rstProduto.Fields("Item").Value
            If IND_EMIT = "0" Then
                COD_ITEM = rstProduto.Fields("cProd").Value & "DTI"
            Else
                COD_ITEM = rstProduto.Fields("cProd").Value & "-" & COD_PART
            End If
            DESCR_COMPL = ""
            Qtd = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstProduto.Fields("qCom").Value))
            Unid = DeixarSomenteAlfaNum(rstProduto.Fields("uCom").Value)
            VL_ITEM = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstProduto.Fields("vProd").Value))
            VL_DESC = Sped_AjustarCamposValores_PadraoSped(BuscarCampoNoRstSemError(rstProduto, "vDesc"))
            If VL_DESC = "" Then
                VL_DESC = "0,00"
            Else
                 VL_DESC = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(CStr(VL_DESC)))
            End If
            IND_MOV = "1"
            CST_ICMS = "0" & rstProduto.Fields("CST").Value
            If IND_EMIT = "0" Then
                CFOP = rstProduto.Fields("CFOP").Value
            Else
                'set rst
                CFOP = rstProduto.Fields("CFOP").Value
                
                If UFLoja = UFEmitente Then
                    CFOP = "1102" '& Mid(CFOP, 2, 4) '"1102" ' compras para comercialização  - dentro do estado
                Else
                   CFOP = "2102" '& Mid(CFOP, 2, 4)  '"2102" ' compras para comercialização  - dentro do estado
                End If
            End If
            COD_NAT = ""
            CSOSN = IIf(BuscarCampoNoRstSemError(rstProduto, "CSOSN") = "", "", BuscarCampoNoRstSemError(rstProduto, "CSOSN"))
            If CSOSN <> "" Then
                PCREDSN = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("PCREDSN").Value = "", "0,00", rstProduto.Fields("PCREDSN").Value)))
                VCREDICMSSN = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("VCREDICMSSN").Value = "", "0,00", rstProduto.Fields("VCREDICMSSN").Value)))
                CST_ICMS = CSOSN
                ALIQ_ICMS = "0,00"
                VL_ICMS = "0,00"
                VL_BC_ICMS = "0,00" 'Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("vProd").Value = "", "0,00", rstProduto.Fields("vProd").Value)))
                
            Else
                ALIQ_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("pICMS").Value = "", "0,00", rstProduto.Fields("pICMS").Value)))
                VL_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("vICMS").Value = "", "0,00", rstProduto.Fields("vICMS").Value)))
                VL_BC_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(IIf(rstProduto.Fields("vBC").Value = "", "0,00", rstProduto.Fields("vBC").Value)))
            End If
            
            
            
            
            VL_ICMS_ST = ""
            ALIQ_ST = ""
            VL_ICMS_ST = ""
            IND_APUR = "0"
            COD_ENQ = ""
            CST_IPI = ""
            VL_BC_IPI = ""
            ALIQ_IPI = ""
            VL_IPI = ""
            CST_PIS = ""
            VL_BC_PIS = ""
            ALIQ_PIS = ""
            QUANT_BC_PIS = ""
            ALIQ_PIS_VL = ""
            VL_PIS = ""
            CST_COFINS = ""
            VL_BC_COFINS = ""
            ALIQ_COFINS_P = ""
            QUANT_BC_COFINS = ""
            ALIQ_COFINS_VL = ""
            VL_COFINS = ""
            COD_CTA = ""
            cDadosRegistro_C170 = "|C170|" & NUM_ITEM & "|" & COD_ITEM & "|" & DESCR_COMPL & "|" & Qtd & "|" & _
                                    Unid & "|" & VL_ITEM & "|" & VL_DESC & "|" & IND_MOV & "|" & CST_ICMS & "|" & _
                                    CFOP & "|" & COD_NAT & "|" & VL_BC_ICMS & "|" & ALIQ_ICMS & "|" & VL_ICMS & "|" & _
                                    VL_ICMS_ST & "|" & ALIQ_ST & "|" & VL_ICMS_ST & "|" & IND_APUR & "|" & CST_IPI & "|" & _
                                    COD_ENQ & "|" & VL_BC_IPI & "|" & ALIQ_IPI & "|" & VL_IPI & "|" & CST_PIS & "|" & VL_BC_PIS & "|" & _
                                    ALIQ_PIS & "|" & QUANT_BC_PIS & "|" & ALIQ_PIS_VL & "|" & VL_PIS & "|" & CST_COFINS & "|" & _
                                    VL_BC_COFINS & "|" & ALIQ_COFINS_P & "|" & QUANT_BC_COFINS & "|" & ALIQ_COFINS_VL & "|" & VL_COFINS & "|" & _
                                    COD_CTA & "|"
                                    
                                    

            Var = Split(cDadosRegistro_C170, "|")
            
            If Not IncluirRegistroMovimentoSPED("C170", nIdMov, cDadosRegistro_C170, cChaveDeAcesso) Then
                Exit Function
            End If
          
  
  
            
            .MoveNext
        Wend
     End If
End With

EnviarNfeSPED_Registro_C170 = True
    



Exit Function
djskj:
MsgBox Err.Description

End Function
Function EnviarNfeSPED_Registro_C100(nIdMov As Long, cChaveDeAcesso As String, rstIde As ADODB.Recordset, rstDest As ADODB.Recordset, rstEmit As ADODB.Recordset, rstTotais As ADODB.Recordset, rstTrans As ADODB.Recordset, nModFrete As Integer, bNotaManual As Boolean, cTPNF As String) As Boolean
On Error GoTo sdjskdjk

Dim cDadosRegistro_C100 As String
Dim IND_OPER As String
Dim IND_EMIT As String
Dim COD_PART As String
Dim COD_MOD As String
Dim COD_SIT As String
Dim SER As String
Dim NUM_DOC As String
Dim DT_DOC As String
Dim DT_E_S As String
Dim VL_DOC As String
Dim IND_PGTO As String
Dim VL_DESC As String
Dim VL_ABAT_NT As String
Dim VL_MERC As String
Dim IND_FRT As String
Dim VL_FRT As String
Dim VL_SEG As String
Dim VL_OUT_DA As String
Dim VL_BC_ICMS As String
Dim VL_ICMS As String
Dim VL_BC_ICMS_ST As String
Dim rsDadosLoja As New ADODB.Recordset



'cChaveDeAcesso =
If VerificarNFE_SaidaCancelada(cChaveDeAcesso).RecordCount > 0 Then
    COD_SIT = "02" 'cancelado
Else
    Dim rstTmpMov As New ADODB.Recordset
    Set rstTmpMov = PesquisarMovimentoSPED(nIdMov)
    Dim dDataEmissao As Date
    Dim dData_Ini As Date
    Dim dData_fin As Date
    dData_Ini = rstTmpMov.Fields("Data_ini").Value
    dData_fim = rstTmpMov.Fields("Data_Fim").Value
    
    cDataEmissao = BuscarCampoNoRstSemMSGError(rstIde, "dEmi")
    If Len(Trim(cDataEmissao)) > 0 Then
       dDataEmissao = cDataEmissao
    Else
        cDataEmissao = BuscarCampoNoRstSemMSGError(rstIde, "dhEmi") 'CDate(rstIde.Fields("dEmi").Value)
        If Len(Trim(cDataEmissao)) > 0 Then
           dDataEmissao = CDate(Left(cDataEmissao, 10))
        End If
    End If
    
    'If dDataEmissao < dData_Ini Or dDataEmissao > dData_fim Then
    '    COD_SIT = "01" ' extemporaneo
    'Else
     COD_SIT = "00" 'regular
    'End If
End If


IND_OPER = "1"
Set rsDadosLoja = dDaoIntegrarNFe.GerarResultSet("select * from lojas where codigo=" & PesquisarMovimentoSPED(nIdMov).Fields("Loja").Value)
Dim IDEmitente As String
'If IND_OPER = "0" Then 'Entrada

IDEmitente = IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF"))
If DeixarSomenteNumero(IDEmitente) = DeixarSomenteNumero(rsDadosLoja.Fields("CNPJ").Value) Then
   If Not rstDest Is Nothing Then
      COD_PART = IIf(BuscarCampoNoRstSemError(rstDest, "CNPJ") <> "", BuscarCampoNoRstSemError(rstDest, "CNPJ"), BuscarCampoNoRstSemError(rstDest, "CPF"))
   End If
   
Else

   COD_PART = IDEmitente
   
End If

If IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF")) = DeixarSomenteNumero(rsDadosLoja.Fields("CNPJ").Value) And cTPNF = "1" Then
    IND_EMIT = "0"
    IND_OPER = "1"
Else
   
    IND_EMIT = IIf(IDEmitente = IIf(BuscarCampoNoRstSemError(rstEmit, "CNPJ") <> "", BuscarCampoNoRstSemError(rstEmit, "CNPJ"), BuscarCampoNoRstSemError(rstEmit, "CPF")), "0", "1") ' emitente
    IND_OPER = "0"
    If cTPNF = "1" Then
       IND_EMIT = "1"
    End If
End If

COD_MOD = IIf(Not bNotaManual, rstIde.Fields("mod").Value, "01")

'If VerificarNFE_SaidaCancelada(cChaveDeAcesso).RecordCount > 0 Then
'    COD_SIT = "02" 'cancelado
'Else
'    COD_SIT = "00" 'regular
'End If
SER = rstIde.Fields("serie").Value
NUM_DOC = rstIde.Fields("nNf").Value
'DT_DOC = Format(CDate(rstIde.Fields("dEmi").Value), "ddmmyyyy")

DT_DOC = BuscarCampoNoRstSemMSGError(rstIde, "dEmi")
If Len(Trim(DT_DOC)) = 0 Then
    DT_DOC = BuscarCampoNoRstSemMSGError(rstIde, "dhEmi") 'CDate(rstIde.Fields("dEmi").Value)
    If Len(Trim(DT_DOC)) > 0 Then
       DT_DOC = Format(CDate(Left(DT_DOC, 10)), "ddmmyyyy")
    End If
Else
   DT_DOC = Format(CDate(Left(DT_DOC, 10)), "ddmmyyyy")
End If

If IND_EMIT = "1" Then
    DT_E_S = BuscarCampoNoRstSemError(rstIde, "dSaiEnt")
Else
    DT_E_S = BuscarCampoNoRstSemError(rstIde, "dEmi")
End If


If DT_E_S = "" Then
   If IND_EMIT = "1" Then
      DT_E_S = Format(dData_fim, "ddmmyyyy")
   Else
      
      DT_E_S = BuscarCampoNoRstSemMSGError(rstIde, "dEmi")
      If Len(Trim(DT_E_S)) = 0 Then
        DT_E_S = BuscarCampoNoRstSemMSGError(rstIde, "dhEmi")
      End If
      
          DT_E_S = Format(Left(DT_E_S, 10), "ddmmyyyy")
   End If
Else
  If Not IsDate(DT_E_S) Then
      DT_E_S = FormatarStringEmData(DT_E_S, "99/99/9999", "/")
  End If
    
  If DeixarSomenteNumero(IDEmitente) <> DeixarSomenteNumero(rsDadosLoja.Fields("CNPJ").Value) Then
        If CDate(DT_E_S) < dData_Ini Or CDate(DT_E_S) > dData_fim Then
           DT_E_S = Format(dData_fim, "ddmmyyyy")
        Else
           DT_E_S = Format(CDate(DT_E_S), "ddmmyyyy")
        End If
  Else
     DT_E_S = Format(DT_E_S, "ddmmyyyy")
  End If
End If
Dim nTotalDOC As Currency
nTotalDOC = CCur(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vProd").Value)) + CCur(IIf(IsNumeric(rstTotais.Fields("vIPI").Value), FormatarNumeroPadraoRegional_2(rstTotais.Fields("vIPI")), "0")) - CCur(IIf(IsNumeric(rstTotais.Fields("vDesc").Value), FormatarNumeroPadraoRegional_2(rstTotais.Fields("vDesc")), "0"))
VL_DOC = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(CStr(nTotalDOC)))
IND_PGTO = BuscarCampoNoRstSemError(rstIde, "indPag")

If IND_PGTO = "2" Then
    IND_PGTO = "1"
Else
    IND_PGTO = "0"
End If




VL_DESC = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vDesc")))
VL_ABAT_NT = "0,00"
VL_MERC = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vProd")))
IND_FRT = nModFrete
VL_FRT = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vFrete")))
VL_SEG = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vSeg")))
VL_OUT_DA = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vOutro")))

VL_BC_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vBC")))
VL_ICMS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vICMS")))
If Trim(COD_MOD) <> "65" Then
    VL_BC_ICMS_ST = "0,00"  ''Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vBCST")))
    VL_ICMS_ST = "0,00" ' Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vST")))
    VL_IPI = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vIPI")))
    VL_PIS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vPIS")))
    VL_COFINS = Sped_AjustarCamposValores_PadraoSped(FormatarNumeroPadraoRegional_2(rstTotais.Fields("vCOFINS")))
    VL_PIS_ST = "0,00"
    VL_COFINS_ST = "0,00"
End If


If COD_SIT = "00" Or COD_SIT = "01" Then
    cDadosRegistro_C100 = "|C100|" & IND_OPER & "|" & IND_EMIT & "|" & COD_PART & "|" & COD_MOD & "|" & COD_SIT & "|" & SER & "|" & NUM_DOC & "|" & IIf(Not bNotaManual, cChaveDeAcesso, "") & "|" & DT_DOC & "|" & DT_E_S & "|" & VL_DOC & "|" & IND_PGTO & "|" & VL_DESC & "|" & VL_ABAT_NT & "|" & VL_MERC & "|" & IND_FRT & "|" & VL_FRT & "|" & VL_SEG & "|" & VL_OUT_DA & "|" & VL_BC_ICMS & "|" & VL_ICMS & "|" & VL_BC_ICMS_ST & "|" & VL_ICMS_ST & "|" & VL_IPI & "|" & VL_PIS & "|" & VL_COFINS & "|" & VL_PIS_ST & "|" & VL_COFINS_ST & "|"
Else
    cDadosRegistro_C100 = "|C100|" & IND_OPER & "|" & IND_EMIT & "||" & COD_MOD & "|" & COD_SIT & "|" & SER & "|" & NUM_DOC & "|" & cChaveDeAcesso & "|||||||||||||||||||||"
End If

If IncluirRegistroMovimentoSPED("C100", nIdMov, cDadosRegistro_C100, cChaveDeAcesso) Then
    EnviarNfeSPED_Registro_C100 = True
End If

Exit Function

sdjskdjk:
MsgBox Err.Description
Resume Next

End Function

Function IncluirRegistroMovimentoSPED(cRegistro As String, nIdMov As Long, cConteudo As String, cChaveDeAcesso As String) As Boolean
On Error GoTo sdjskdjk


IncluirRegistroMovimentoSPED = dDaoIntegrarNFe.ExecutaSQL("insert into SPED_MOV_DET(ID_MOV_DET,ID_MOV,CODIGO_REGISTRO,CONTEUDO,CHAVEDEACESSO) VALUES " & _
                    "(" & GerarNovoCodigoTabela(dDaoIntegrarNFe.GetObjetoConexao, "SPED_MOV_DET", True) & "," & nIdMov & ",'" & cRegistro & "','" & cConteudo & "','" & cChaveDeAcesso & "')")


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

Function PesquisarMovimentoSPED_ExcluirChaveDeAcesso(nIdMov As Long, cChaveDeAcesso As String) As Boolean
On Error GoTo sdjskdjk


 PesquisarMovimentoSPED_ExcluirChaveDeAcesso = dDaoIntegrarNFe.ExecutaSQL("delete  SPED_MOV_det where id_mov=" & nIdMov & "  AND chavedeacesso='" & cChaveDeAcesso & "'")


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function


Function PesquisarMovimentoSPED_ChaveDeAcesso(nIdMov As Long, cChaveDeAcesso As String) As ADODB.Recordset
On Error GoTo sdjskdjk


Set PesquisarMovimentoSPED_ChaveDeAcesso = dDaoIntegrarNFe.GerarResultSet("SELECT * FROM   SPED_MOV_det where id_mov=" & nIdMov & " and codigo_registro='C100' AND chavedeacesso='" & cChaveDeAcesso & "'")


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function
Function PesquisarMovimentoSPED_ChaveDeAcesso_CTE(nIdMov As Long, cChaveDeAcesso As String) As ADODB.Recordset
On Error GoTo sdjskdjk


Set PesquisarMovimentoSPED_ChaveDeAcesso_CTE = dDaoIntegrarNFe.GerarResultSet("SELECT * FROM   SPED_MOV_det where id_mov=" & nIdMov & " and codigo_registro='D100' AND chavedeacesso='" & cChaveDeAcesso & "'")


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

Function RemoverMovimentoSPED_ChaveDeAcesso(nIdMov As Long, cChaveDeAcesso As String) As Boolean
On Error GoTo sdjskdjk


 RemoverMovimentoSPED_ChaveDeAcesso = dDaoIntegrarNFe.ExecutaSQL("delete SPED_MOV_det where id_mov=" & nIdMov & "  AND chavedeacesso ='" & cChaveDeAcesso & "'")


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function




Function PesquisarMovimentoSPED(nIdMov As Long) As ADODB.Recordset
On Error GoTo sdjskdjk


Set PesquisarMovimentoSPED = dDaoIntegrarNFe.GerarResultSet("SELECT * FROM   SPED_MOV where id_mov=" & nIdMov)


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function



Function PesquisarMovimentoSPED_0200(nIdMov As Long, cCOD_ITEM As String, cChaveDeAcesso As String) As ADODB.Recordset
On Error GoTo sdjskdjk


Set PesquisarMovimentoSPED_0200 = dDaoIntegrarNFe.GerarResultSet("SELECT * FROM   SPED_MOV_det where id_mov=" & nIdMov & "  and codigo_registro='0200' AND CONTEUDO LIKE '|0200|" & cCOD_ITEM & "|%'")


Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

Function Sped_AjustarCamposValores_PadraoSped(cValor As String) As String
On Error GoTo sdjskdjk

Sped_AjustarCamposValores_PadraoSped = Replace(cValor, ".", ",")



Exit Function

sdjskdjk:
MsgBox Err.Description

End Function

Function IniciarDCMovSped() As Boolean
On Error GoTo sdjskjdk

Set dcMovimento.RowSource = dDaoIntegrarNFe.GerarResultSet("select id_mov,mes + '/' + cast(year(data_ini)  as varchar)+ '  ->  (' + case when  isnull(cod_fin,0)=0 then 'ARQUIVO ORIGINAL )' ELSE  'ARQUIVO SUBSTITUTO )' END DESCRICAO from sped_mov where loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & "  order by data_ini desc")
dcMovimento.ListField = "descricao"
dcMovimento.BoundColumn = "id_mov"

IniciarDCMovSped = True

Exit Function
sdjskjdk:
MsgBox Err.Description
End Function

Function InicializarGridNota(nIdMov As Long) As Boolean
On Error GoTo sdjskjdk
Dim arCamposFilhos As Variant
Dim rstTmp As New ADODB.Recordset
arCamposFilhos = Array("COD_PART|0150|3")

Set rstTmp = Sped_GerarResultSet_Preencher(nIdMov, "C100", "", arCamposFilhos)

Set dbgNotasEntradas.DataSource = rstTmp  'Sped_GerarResultSet_Preencher(nIDMov, "C100", "", arCamposFilhos)
If rstTmp.RecordCount > 0 Then
    rstTmp.Filter = "IND_EMIT='1'"
    Datagrid_AjustarColunas dbgNotasEntradas
Else
    Set dbgNotasEntradas.DataSource = Nothing
End If
InicializarGridNota = True




Exit Function
sdjskjdk:
MsgBox Err.Description
Resume Next
End Function

Function PesquisarEmArray(vrDados As Variant, cTexto As String) As String
On Error GoTo akjdakjska

Dim cRetorno As String

For i = 0 To UBound(vrDados)

    If vrDados(i) Like cTexto Then
        PesquisarEmArray = vrDados(i)
        Exit For
    End If

Next


'PesquisarEmArray = cRetorno

Exit Function
akjdakjska:
MsgBox Err.Description

End Function

Function Sped_GerarResultSet_Preencher(nIdMov As Long, cRegistro As String, cChaveDeAcesso As String, vrCampoFilhos As Variant) As ADODB.Recordset
On Error GoTo sdjskjdk

Dim rstMovimento As New ADODB.Recordset
'Dim rstRegistrosC100  As New ADODB.Recordset

Set rstMovimento = Sped_GerarResultSet(cRegistro)

Dim cConteudo As String
Dim vrCampos As Variant
Dim rstRegistros As New ADODB.Recordset

Set rstRegistros = dDaoIntegrarNFe.GerarResultSet("select * from sped_mov_det where id_mov=" & nIdMov & " and codigo_registro in ('" & cRegistro & "') " & IIf(cChaveDeAcesso <> "", " and chavedeacesso='" & cChaveDeAcesso & "'", ""))

If rstRegistros.RecordCount > 0 Then
    With rstRegistros
         While Not .EOF
                cConteudo = .Fields("conteudo").Value
                vrCampos = Split(cConteudo, "|")
                Dim cCampo As String
                rstMovimento.AddNew
                For i = 1 To UBound(vrCampos) - 2
                    cCampo = vrCampos(i)
                    If UBound(vrCampoFilhos) + 1 > 0 Then
                        Dim cResultadoBusca As String
                        cResultadoBusca = PesquisarEmArray(vrCampoFilhos, "*" & rstMovimento(i - 1).Name & "*")
                        
                        If cResultadoBusca <> "" Then
                           Dim cRetornoCampoFilho As String
                           Dim vrDadosCampoFilho As Variant
                           vrDadosCampoFilho = Split(cResultadoBusca, "|")
                           cRetornoCampoFilho = SPED_ProcurarCampos(nIdMov, CStr(vrDadosCampoFilho(1)), CStr(vrDadosCampoFilho(2)), CStr(vrCampos(i)))
                           cCampo = cCampo & " - " & cRetornoCampoFilho
                        End If
                    End If
                    rstMovimento(i - 1).Value = cCampo
                Next
                rstMovimento.Update
                .MoveNext
         Wend
    End With
End If

Set Sped_GerarResultSet_Preencher = rstMovimento
'InicializarGridNota = True

Exit Function
sdjskjdk:
MsgBox Err.Description
Resume Next
End Function

Function Sped_GerarResultSet(cCodigoRegistro As String) As ADODB.Recordset
On Error GoTo sdjskjdk

Dim cSQL As String
cSQL = "select campos.* " & _
    "from sped_blocos_registros reg " & _
        "inner join sped_blocos_registros_campos campos " & _
        "on reg.codigo_registro=campos.codigo_registro " & _
    "where reg.codigo_registro='" & cCodigoRegistro & "' " & _
    "order  by campos.sequencia"


Dim rstTmp As New ADODB.Recordset
Dim rstTabela As New ADODB.Recordset
Set rstTmp = dDaoIntegrarNFe.GerarResultSet(cSQL)



If rstTmp.RecordCount > 0 Then
   With rstTmp
        .MoveFirst
        
        While Not .EOF
              'If UCase(.Fields("nome_campo").value) <> "REG" Then
                 rstTabela.Fields.Append .Fields("codigo_campo").Value, adVarChar, 255
              'End If
              .MoveNext
        Wend
        
        rstTabela.Open , , adOpenStatic, adLockBatchOptimistic
        
   End With
   
End If
Set Sped_GerarResultSet = rstTabela
Exit Function
sdjskjdk:
MsgBox Err.Description
Resume Next
End Function

Function SPED_ProcurarCampos(nIdMov As Long, cRegistro As String, nOrdemDoCampo As String, cValorPesquisar As String) As String
On Error GoTo sdkjskdj
Dim cRetorno As String

Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
cSQL = "select * from sped_mov_det where id_mov=" & nIdMov & " and codigo_registro='" & cRegistro & "' and conteudo like '%|" & cValorPesquisar & "|%'"

Set rstTmp = dDaoIntegrarNFe.GerarResultSet(cSQL)
If rstTmp.RecordCount > 0 Then
   Dim vrDados As Variant
   vrDados = Split(rstTmp.Fields("conteudo").Value, "|")
   If UBound(vrDados) > 0 Then
      cRetorno = vrDados(CInt(nOrdemDoCampo))
   End If
End If

SPED_ProcurarCampos = cRetorno

Exit Function
sdkjskdj:
MsgBox Err.Description
End Function
