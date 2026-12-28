VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{2200CD23-1176-101D-85F5-0020AF1EF604}#1.7#0"; "barcod32.ocx"
Begin VB.Form Transferencia 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Controle de transferências entre lojas"
   ClientHeight    =   9000
   ClientLeft      =   1095
   ClientTop       =   435
   ClientWidth     =   11880
   Icon            =   "Transferencia.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9000
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Loja Atual"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   195
      TabIndex        =   22
      Top             =   60
      Width           =   4800
      Begin VB.Label CODIGOLOJADESTINO 
         Alignment       =   2  'Center
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   330
         Left            =   60
         TabIndex        =   25
         Top             =   405
         Width           =   345
      End
      Begin VB.Label LOJAORIGEM 
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Left            =   420
         TabIndex        =   23
         Top             =   405
         Width           =   4110
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00DDECEE&
      Caption         =   "Detalhes da Transferência"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1020
      Left            =   5025
      TabIndex        =   27
      Top             =   60
      Width           =   6750
      Begin MSDataListLib.DataCombo DCombo 
         Height          =   330
         Index           =   0
         Left            =   1335
         TabIndex        =   6
         Top             =   540
         Width           =   5250
         _ExtentX        =   9260
         _ExtentY        =   582
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   ""
         BoundColumn     =   ""
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo DCombo 
         Height          =   330
         Index           =   5
         Left            =   1350
         TabIndex        =   5
         Top             =   195
         Width           =   5250
         _ExtentX        =   9260
         _ExtentY        =   582
         _Version        =   393216
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   ""
         BoundColumn     =   "codigo"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Origem"
         Height          =   195
         Index           =   9
         Left            =   105
         TabIndex        =   62
         Top             =   240
         Width           =   495
      End
      Begin VB.Label txtCodigoLocalOrigem 
         Alignment       =   2  'Center
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
         DataSource      =   "datPrimaryRs"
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
         Height          =   330
         Left            =   690
         TabIndex        =   61
         Top             =   210
         Width           =   615
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Destino"
         Height          =   195
         Index           =   8
         Left            =   105
         TabIndex        =   60
         Top             =   615
         Width           =   540
      End
      Begin VB.Label CODIGOLOJA 
         Alignment       =   2  'Center
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
         DataField       =   "lojadestino"
         DataSource      =   "datPrimaryRs"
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
         Height          =   330
         Left            =   690
         TabIndex        =   28
         Top             =   540
         Width           =   615
      End
   End
   Begin VB.Frame famImpressao 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1905
      Left            =   6285
      TabIndex        =   29
      Top             =   6960
      Visible         =   0   'False
      Width           =   4155
      Begin VB.Frame famEtiquetas 
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         Height          =   810
         Left            =   90
         TabIndex        =   34
         Top             =   1110
         Width           =   2775
         Begin VB.ComboBox Combo1 
            Height          =   315
            ItemData        =   "Transferencia.frx":1CFA
            Left            =   75
            List            =   "Transferencia.frx":1D0D
            TabIndex        =   35
            Top             =   315
            Width           =   2640
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "Modelos de Etiquetas:"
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
            Height          =   195
            Index           =   3
            Left            =   75
            TabIndex        =   36
            Top             =   75
            Width           =   1905
         End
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
         Left            =   3870
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   15
         Width           =   255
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
         Left            =   240
         TabIndex        =   32
         Top             =   735
         Width           =   1935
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
         Left            =   240
         TabIndex        =   31
         Top             =   465
         Value           =   -1  'True
         Width           =   2610
      End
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
         Height          =   360
         Left            =   2835
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   1425
         Width           =   1215
      End
      Begin VB.Label lblCodigoTransferencia 
         Caption         =   "Label2"
         Height          =   150
         Left            =   75
         TabIndex        =   70
         Top             =   1050
         Visible         =   0   'False
         Width           =   555
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Modelos do Comprovante"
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
         Height          =   195
         Index           =   7
         Left            =   75
         TabIndex        =   47
         Top             =   180
         Width           =   2265
      End
      Begin VB.Image Image1 
         Height          =   1350
         Left            =   30
         Picture         =   "Transferencia.frx":1D6C
         Top             =   30
         Width           =   4125
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00DDECEE&
      BorderStyle     =   0  'None
      Height          =   3300
      Left            =   180
      TabIndex        =   50
      Top             =   1020
      Width           =   11760
      Begin VB.CommandButton Command4 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Apaga Todos - F7"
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
         Left            =   9930
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   3300
         Width           =   1710
      End
      Begin VB.CommandButton Command3 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Apaga Item - F8"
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
         Left            =   8205
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   3300
         Width           =   1710
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codigo"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Index           =   0
         Left            =   150
         Locked          =   -1  'True
         TabIndex        =   7
         Top             =   330
         Width           =   960
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "data"
         DataSource      =   "datPrimaryRs"
         Height          =   330
         Left            =   1230
         TabIndex        =   8
         Top             =   330
         Width           =   1830
         _ExtentX        =   3228
         _ExtentY        =   582
         _Version        =   393216
         Format          =   "dd/mm/yyyy hh:MM:ss"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo DCombo 
         Bindings        =   "Transferencia.frx":4B1C
         DataField       =   "motorista"
         DataSource      =   "datPrimaryRs"
         Height          =   330
         Index           =   1
         Left            =   6765
         TabIndex        =   10
         Top             =   330
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "Nome"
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
      Begin MSDataListLib.DataCombo DCombo 
         Bindings        =   "Transferencia.frx":4B34
         DataField       =   "carro"
         DataSource      =   "datPrimaryRs"
         Height          =   330
         Index           =   2
         Left            =   8280
         TabIndex        =   11
         Top             =   330
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   582
         _Version        =   393216
         ListField       =   "Placa"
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
      Begin MSDataListLib.DataCombo DCombo 
         Bindings        =   "Transferencia.frx":4B48
         DataField       =   "resposavel"
         DataSource      =   "datPrimaryRs"
         Height          =   330
         Index           =   3
         Left            =   3090
         TabIndex        =   9
         Top             =   330
         Width           =   3555
         _ExtentX        =   6271
         _ExtentY        =   582
         _Version        =   393216
         BackColor       =   -2147483643
         ListField       =   "Nome"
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
      Begin MSDataListLib.DataCombo tabelaPrecoAtiva 
         Bindings        =   "Transferencia.frx":4B5F
         Height          =   330
         Left            =   9645
         TabIndex        =   12
         Top             =   345
         Width           =   1860
         _ExtentX        =   3281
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
      Begin MSDataGridLib.DataGrid dbgrid1 
         Bindings        =   "Transferencia.frx":4B7B
         Height          =   2400
         Left            =   30
         TabIndex        =   13
         Top             =   855
         Width           =   11565
         _ExtentX        =   20399
         _ExtentY        =   4233
         _Version        =   393216
         AllowUpdate     =   -1  'True
         BackColor       =   16777215
         ForeColor       =   0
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
         ColumnCount     =   6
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
         BeginProperty Column04 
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
         BeginProperty Column05 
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
            BeginProperty Column00 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   4800,189
            EndProperty
            BeginProperty Column01 
               ColumnAllowSizing=   -1  'True
               Locked          =   -1  'True
            EndProperty
            BeginProperty Column02 
               ColumnAllowSizing=   -1  'True
               Locked          =   -1  'True
               ColumnWidth     =   675,213
            EndProperty
            BeginProperty Column03 
               ColumnAllowSizing=   -1  'True
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column04 
               ColumnAllowSizing=   -1  'True
            EndProperty
            BeginProperty Column05 
               ColumnAllowSizing=   -1  'True
               Locked          =   -1  'True
            EndProperty
         EndProperty
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Código:"
         Height          =   195
         Index           =   0
         Left            =   150
         TabIndex        =   58
         Top             =   135
         Width           =   540
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Data:"
         Height          =   195
         Index           =   1
         Left            =   1230
         TabIndex        =   57
         Top             =   135
         Width           =   390
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Motorista"
         Height          =   195
         Index           =   2
         Left            =   6765
         TabIndex        =   56
         Top             =   135
         Width           =   645
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Carro"
         Height          =   195
         Index           =   4
         Left            =   8295
         TabIndex        =   55
         Top             =   135
         Width           =   375
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Responsável"
         Height          =   195
         Index           =   5
         Left            =   3105
         TabIndex        =   54
         Top             =   135
         Width           =   1290
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DDECEE&
         Caption         =   "Tabela de Preço"
         Height          =   195
         Index           =   6
         Left            =   9645
         TabIndex        =   53
         Top             =   135
         Width           =   1185
      End
      Begin VB.Label Label1 
         BackColor       =   &H00DDECEE&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   720
         Left            =   30
         TabIndex        =   59
         Top             =   105
         Width           =   11565
      End
   End
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   615
      Left            =   2895
      ScaleHeight     =   615
      ScaleWidth      =   1815
      TabIndex        =   49
      Top             =   2730
      Visible         =   0   'False
      Width           =   1815
   End
   Begin Crystal.CrystalReport GuiadeTransferencia 
      Left            =   5025
      Top             =   3255
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "GuiaDeTransf.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Left            =   5895
      Top             =   3045
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00DDECEE&
      Caption         =   "Consulta Transferencia (Escolha a Loja e TECLE <ENTER>) "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   165
      TabIndex        =   44
      Top             =   5460
      Width           =   11610
      Begin VB.CheckBox chkConsultarPendentes 
         Caption         =   "Consultar Pendentes"
         Height          =   270
         Left            =   5730
         TabIndex        =   67
         Top             =   255
         Width           =   2325
      End
      Begin MSDataListLib.DataCombo DCombo 
         Height          =   330
         Index           =   4
         Left            =   870
         TabIndex        =   45
         Top             =   240
         Width           =   4815
         _ExtentX        =   8493
         _ExtentY        =   582
         _Version        =   393216
         Style           =   2
         BackColor       =   16777215
         ForeColor       =   0
         ListField       =   ""
         BoundColumn     =   ""
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label codlojaconsulta 
         Alignment       =   2  'Center
         BackColor       =   &H00C8E4EA&
         BorderStyle     =   1  'Fixed Single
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
         Height          =   330
         Left            =   105
         TabIndex        =   46
         Top             =   195
         Width           =   615
      End
   End
   Begin VB.Frame fmButoes 
      BackColor       =   &H00DDECEE&
      Height          =   3000
      Left            =   10515
      TabIndex        =   41
      Top             =   5820
      Width           =   1260
      Begin VB.CommandButton cmdEditarTransf 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Editar Trx"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   68
         Top             =   2160
         Width           =   1095
      End
      Begin VB.CommandButton cmdReenviar 
         BackColor       =   &H00C0FFFF&
         Caption         =   "R&e-enviar"
         Height          =   765
         Left            =   75
         Picture         =   "Transferencia.frx":4B8F
         Style           =   1  'Graphical
         TabIndex        =   43
         Top             =   1290
         Width           =   1095
      End
      Begin VB.CommandButton Command7 
         Caption         =   "&Re-Imprimir Comprovante"
         Height          =   855
         Left            =   105
         Picture         =   "Transferencia.frx":57B5
         Style           =   1  'Graphical
         TabIndex        =   42
         Top             =   330
         Width           =   1095
      End
   End
   Begin VB.TextBox Situacao 
      Height          =   285
      Left            =   1350
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   2625
      Visible         =   0   'False
      Width           =   420
   End
   Begin VB.TextBox tipome 
      Height          =   315
      Left            =   2250
      Locked          =   -1  'True
      TabIndex        =   18
      Top             =   2640
      Visible         =   0   'False
      Width           =   690
   End
   Begin VB.TextBox ret 
      Height          =   285
      Left            =   615
      TabIndex        =   19
      Top             =   2745
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.TextBox Caminho 
      Height          =   285
      Left            =   645
      TabIndex        =   21
      Top             =   2085
      Visible         =   0   'False
      Width           =   1470
   End
   Begin MSComDlg.CommonDialog imprime 
      Left            =   945
      Top             =   3225
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Arq02 
      Caption         =   "Itens"
      Height          =   315
      Left            =   1590
      TabIndex        =   20
      Top             =   3075
      Visible         =   0   'False
      Width           =   510
   End
   Begin MSAdodcLib.Adodc itenstransconsulta 
      Height          =   330
      Left            =   2940
      Top             =   2850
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ItensMovtrans where codigo=null"
      Caption         =   "Itens"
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
   Begin MSAdodcLib.Adodc dadostransconsulta 
      Height          =   390
      Left            =   3045
      Top             =   2805
      Width           =   1860
      _ExtentX        =   3281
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosTransf where codigo=null"
      Caption         =   "DadosTrans"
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
   Begin VB.TextBox CODIGOCONSULTA 
      DataField       =   "codigo"
      DataSource      =   "dadostransconsulta"
      Height          =   285
      Left            =   2295
      TabIndex        =   24
      Text            =   "Text1"
      Top             =   3525
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.CommandButton Command1 
      Caption         =   "+"
      Height          =   300
      Left            =   1590
      TabIndex        =   14
      Top             =   3075
      Visible         =   0   'False
      Width           =   345
   End
   Begin MSAdodcLib.Adodc itensproduto 
      Height          =   330
      Left            =   3015
      Top             =   2535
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensgradeproduto where codigo=null"
      Caption         =   "Itens"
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
   Begin MSAdodcLib.Adodc grupos 
      Height          =   330
      Left            =   3765
      Top             =   2790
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grupo where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc subGrO 
      Height          =   330
      Left            =   1845
      Top             =   2970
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from subgrupo where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc subGrD 
      Height          =   330
      Left            =   1590
      Top             =   3075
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from subgrupo where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc grade 
      Height          =   330
      Left            =   1590
      Top             =   3075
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from grade where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc itensgrade 
      Height          =   330
      Left            =   1590
      Top             =   3075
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itenstabgrade where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc itensgrade2 
      Height          =   330
      Left            =   1590
      Top             =   3075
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itenstabgrade where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc CORES 
      Height          =   330
      Left            =   1590
      Top             =   3075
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from CORES where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc dadosmovest 
      Height          =   540
      Left            =   4215
      Top             =   3180
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   953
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosmoviestoque WHERE CODIGO = NULL order by codigo"
      Caption         =   "dadosMov"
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
   Begin VB.TextBox caminhodestino 
      Height          =   285
      Left            =   1590
      TabIndex        =   26
      Top             =   3075
      Visible         =   0   'False
      Width           =   1470
   End
   Begin MSAdodcLib.Adodc TABELAATIVA 
      Height          =   330
      Left            =   1590
      Top             =   3075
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from TABELADEPRECO"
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
   Begin MSAdodcLib.Adodc ITENSTABPRECO 
      Height          =   330
      Left            =   1590
      Top             =   3075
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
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
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   345
      Top             =   1035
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
      LockType        =   2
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadostransf where codigo=null"
      Caption         =   "Itens"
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
   Begin VB.Frame Frame4 
      BackColor       =   &H00DDECEE&
      Height          =   1230
      Left            =   195
      TabIndex        =   37
      Top             =   4245
      Width           =   11565
      Begin VB.CommandButton cmdImportarItens 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Importar Itens de Trx"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   7305
         Style           =   1  'Graphical
         TabIndex        =   69
         Top             =   180
         Width           =   1305
      End
      Begin VB.CommandButton cmdConsultarContagem 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Consultar Cont. Coletor"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   4425
         Style           =   1  'Graphical
         TabIndex        =   66
         Top             =   180
         Width           =   1305
      End
      Begin VB.CheckBox chkDeixarPendente 
         Caption         =   "Manter Pendente"
         Height          =   270
         Left            =   1350
         TabIndex        =   65
         Top             =   930
         Width           =   1725
      End
      Begin VB.CommandButton Command5 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Apagar Item"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   5880
         Style           =   1  'Graphical
         TabIndex        =   63
         Top             =   180
         Width           =   1305
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   10365
         Picture         =   "Transferencia.frx":68AC
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   3120
         Picture         =   "Transferencia.frx":74AE
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   1575
         Picture         =   "Transferencia.frx":8124
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   165
         Width           =   1095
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
         Left            =   135
         Picture         =   "Transferencia.frx":8B98
         Style           =   1  'Graphical
         TabIndex        =   0
         Top             =   165
         Width           =   1095
      End
      Begin BarcodLib.Barcod Barcod1 
         Height          =   495
         Left            =   5460
         TabIndex        =   48
         Top             =   345
         Visible         =   0   'False
         Width           =   1575
         _Version        =   65543
         _ExtentX        =   2778
         _ExtentY        =   873
         _StockProps     =   75
         Caption         =   "8060000000686"
         BackColor       =   16777215
         BarWidth        =   0
         Direction       =   0
         Style           =   13
         UPCNotches      =   2
         Alignment       =   0
         Extension       =   ""
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid2 
      Bindings        =   "Transferencia.frx":9757
      Height          =   1455
      Left            =   165
      TabIndex        =   39
      Top             =   7530
      Width           =   10335
      _ExtentX        =   18230
      _ExtentY        =   2566
      _Version        =   393216
      AllowUpdate     =   0   'False
      BackColor       =   16777215
      ForeColor       =   0
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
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
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   6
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
      BeginProperty Column04 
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
      BeginProperty Column05 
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
         MarqueeStyle    =   3
         BeginProperty Column00 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   3585,26
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   629,858
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   1409,953
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "Transferencia.frx":9778
      Height          =   1425
      Left            =   165
      TabIndex        =   40
      Top             =   6090
      Width           =   10320
      _ExtentX        =   18203
      _ExtentY        =   2514
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      BackColor       =   16777215
      ForeColor       =   0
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
         DataField       =   "data"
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
      BeginProperty Column01 
         DataField       =   "resposavel"
         Caption         =   "Responsável"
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
         DataField       =   "motorista"
         Caption         =   "Motorista"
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
         Caption         =   "Total"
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
         DataField       =   "codigo"
         Caption         =   "Código"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "R$ ##,##0.00 "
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
            Locked          =   -1  'True
            ColumnWidth     =   1379,906
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   2415,118
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
            ColumnWidth     =   2880
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   -1  'True
            Locked          =   -1  'True
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc tabetiqueta 
      Height          =   330
      Left            =   420
      Top             =   1080
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosetiqueta where id=null"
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
   Begin MSAdodcLib.Adodc dadosetiqueta 
      Height          =   330
      Left            =   960
      Top             =   1935
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from dadosetiqueta where id=null"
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
      Left            =   480
      Top             =   2190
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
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
   Begin MSAdodcLib.Adodc Loja 
      Height          =   390
      Left            =   990
      Top             =   1935
      Width           =   1860
      _ExtentX        =   3281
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from lojas"
      Caption         =   "Loja"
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
   Begin MSAdodcLib.Adodc Usuarios 
      Height          =   330
      Left            =   3060
      Top             =   2910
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from Usuario"
      Caption         =   "Usuarios"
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
   Begin MSAdodcLib.Adodc Motorista 
      Height          =   330
      Left            =   2400
      Top             =   2805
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from motorista"
      Caption         =   "Motorista"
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
      Height          =   330
      Left            =   3405
      Top             =   2445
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ItensMovtrans where codigo=null"
      Caption         =   "Itens"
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
      Height          =   330
      Left            =   4185
      Top             =   2805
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from ITENSGRADEPRODUTO where codigo=null"
      Caption         =   "Grade"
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
      Height          =   330
      Left            =   5100
      Top             =   3525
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
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from CADPRODUTO where codigo=null"
      Caption         =   "Produtos"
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
   Begin MSAdodcLib.Adodc Carro 
      Height          =   330
      Left            =   5175
      Top             =   2640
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
      LockType        =   2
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from carro"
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
   Begin MSAdodcLib.Adodc itensmovest 
      Height          =   540
      Left            =   4095
      Top             =   2085
      Visible         =   0   'False
      Width           =   1965
      _ExtentX        =   3466
      _ExtentY        =   953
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
      Connect         =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBString     =   "FILE NAME=cnxdinnamus.cnx"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from itensmovestoque where codigo=null"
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
   Begin VB.Frame frameOpTipoTransf 
      BackColor       =   &H00DDECEE&
      Caption         =   "Tipo de Transf"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1020
      Left            =   600
      TabIndex        =   64
      Top             =   3105
      Visible         =   0   'False
      Width           =   6975
      Begin VB.OptionButton opTrx1 
         BackColor       =   &H00DDECEE&
         Caption         =   "(2) - Cadastros + Preços"
         Height          =   225
         Index           =   3
         Left            =   4590
         TabIndex        =   2
         Top             =   240
         Width           =   2250
      End
      Begin VB.OptionButton opTrx1 
         BackColor       =   &H00DDECEE&
         Caption         =   "(3) - Normal (S-Origem) + Cad. + Preços"
         Height          =   225
         Index           =   2
         Left            =   120
         TabIndex        =   3
         Top             =   630
         Width           =   3225
      End
      Begin VB.OptionButton opTrx1 
         BackColor       =   &H00DDECEE&
         Caption         =   "(4) - Normal (E - Destino) + Cad. + Preços"
         Height          =   225
         Index           =   1
         Left            =   3375
         TabIndex        =   4
         Top             =   645
         Width           =   3375
      End
      Begin VB.OptionButton opTrx1 
         BackColor       =   &H00DDECEE&
         Caption         =   "(1) - Normal (S-Origem/E-Destino) + Cadastros + Preços"
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Value           =   -1  'True
         Width           =   4230
      End
   End
End
Attribute VB_Name = "Transferencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ddaoDinnamus As New DAO_DinnamuS.conexao
'CAMPO DADOSTRANSF.SITUACAO

'0 - INICIADA
'1 - ESTOQUE - OK
'2 - ARQUIVOS COPIADOS - OK
'3 - CONFIRMADA TOTAL
'4 - CONFIRMADA PARCIALMENTE
'5 - CANCELADA
 
Public faznoInicio, nTemProdutoNovo As Integer
Public vImprimeComprovante As Boolean
Public nHandleCRC As Integer
Public nCodigoTransferenciaSelecionada As Long

Public nGrupo, nSubgrupo, nGrade, nTabGrade, nCores As Integer

'Public cNomeArquivoProduto, cNomeArquivoGrade, cNomeArquivoGrupo, cNomeArquivoSubGrupo, cNomeArquivoItensGrade, cNomeArquivoCORES, cNomeArquivoTABGrade As String

Function GerarArquivo_De_DadosTransferidos() As String
On Error GoTo djkdfjk
Dim cnTmp As New ADODB.Connection
Dim cConteudoArquivo As String
Caminho = CurDir()


cTexto = "DADOSTRANS" & txtFields(0).text & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"

cnTmp.Open Transferencia.datPrimaryRs.ConnectionString

Dim teste As ADODB.Recordset

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cnTmp.Execute(Transferencia.datPrimaryRs.RecordSource))

bRetGrav = GravaArquivoComConteudo(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto, cConteudoArquivo)

FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cTexto
GerarArquivo_De_DadosTransferidos = cTexto
 
Exit Function
djkdfjk:
MsgBox Err.Description
 
End Function

Private Sub Arq02_Click()
On Error GoTo SKJSDJK
nArquivoLivre = FreeFile

Dim cConteudoDoArquivo  As String
cTexto = "ITENSTRANS" & txtFields(0).text & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"

Open Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto For Binary As #nArquivoLivre


'With data1.Recordset
'     If .RecordCount > 0 Then
'        .MoveFirst
''         While Not .EOF
'
'             Write #nArquivoLivre, !codigopai & ";" & !descricao & ";" & !codcor & ";" & !codtam & ";" & !quantidade & ";" & !Preco & ";" & !Total & ";" & !codprod
'
'                   .MoveNext
'        Wend
'
'     End If'
'
'End With
cConteudoDoArquivo = Recordset_Para_XML_Via_DOM(Data1.Recordset)
Put #nArquivoLivre, , cConteudoDoArquivo
 
Close #nArquivoLivre

FileCopy Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cTexto, caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cTexto


 Exit Sub
SKJSDJK:
 MsgBox Err.Description
 Resume Next
 
End Sub

Private Sub btImprimir_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyEscape Then
        datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
        datPrimaryRs.Refresh
        Data1.RecordSource = "select * from itensmovestoque where codigo=null"
        Data1.Refresh
        famImpressao.Visible = False
        cmdAdd.SetFocus
    ElseIf KeyCode = vbKeyF9 Then
        btImprimir_Click
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next

End Sub

Private Sub chkConsultarPendentes_Click()
ConsultaTransferencias
End Sub

Private Sub cmdConsultarContagem_Click()
On Error GoTo kjskdjsk

Dim cCodigoTransf As String

cCodigoTransf = InputBox("Digite o codigo da transferÊncia", "Consultar")
If IsNumeric(cCodigoTransf) Then
    If CDbl(cCodigoTransf) > 0 Then
        Travar_Destravar_Componentes True
        Dim rstTMp As New ADODB.Recordset
        Set rstTMp = ddaoDinnamus.GerarResultSet("select * from dadostransf where codigo=" & cCodigoTransf & " and feito='C'")
        With rstTMp
             If .AbsolutePosition > 0 Then
             
                datPrimaryRs.LockType = adLockPessimistic
                datPrimaryRs.RecordSource = "select * from dadosTRANSF WITH(HOLDLOCK ROWLOCK UPDLOCK) where codigo=" & rstTMp.Fields("codigo").Value
                datPrimaryRs.Refresh
                
                DCombo(5).BoundText = .Fields("lojadestino").Value
                
                DCombo(0).BoundText = .Fields("localestoquedestino").Value
                
                DCombo(3) = .Fields("resposavel").Value
                                                
                                                 
                
                
                'CODIGOLOJA = ""
                nTemProdutoNovo = 0
                opTrx1(0).Value = True
                opTrx1(0).SetFocus
                
             End If
        End With
        
        
    
    Else
        MsgBox "Digite um codigo válido", vbExclamation
    End If
Else
    MsgBox "Digite um codigo válido", vbExclamation
End If


Exit Sub
kjskdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdEditarTransf_Click()
On Error GoTo skdjskjd

     If dadostransconsulta.Recordset.RecordCount = 0 Then
        MsgBox "Não existe nenhuma transferencia selecionada !!!", vbExclamation
        Exit Sub
     End If
     
     If IIf(IsNull(dadostransconsulta.Recordset.Fields("feito").Value), "", dadostransconsulta.Recordset.Fields("feito").Value) = "S" Then
        MsgBox "Função disponível somente para transferências PENDENTES", vbExclamation
        Exit Sub
     End If

    datPrimaryRs.RecordSource = "SELECT * FROM DADOSTRANSF WHERE CODIGO=" & dadostransconsulta.Recordset.Fields("codigo").Value
    datPrimaryRs.Refresh
    
    Data1.RecordSource = "select * from itensmovtrans where codigo=" & dadostransconsulta.Recordset.Fields("codigo").Value
    Data1.Refresh
    
    Travar_Destravar_Componentes True
    
    DCombo(5).BoundText = IIf(IsNull(dadostransconsulta.Recordset.Fields("LocalEstoqueDestino").Value), 0, dadostransconsulta.Recordset.Fields("LocalEstoqueDestino").Value)
    DCombo(0).BoundText = IIf(IsNull(dadostransconsulta.Recordset.Fields("LojaDestino").Value), 0, dadostransconsulta.Recordset.Fields("LojaDestino").Value)
    tabelaPrecoAtiva = IIf(IsNull(dadostransconsulta.Recordset.Fields("tabelapreco").Value), 0, dadostransconsulta.Recordset.Fields("tabelapreco").Value)
    chkDeixarPendente.Value = 1
    

Exit Sub
skdjskjd:
MsgBox Err.Description
End Sub

Private Sub cmdImportarItens_Click()
On Error GoTo skjdskjk

If datPrimaryRs.Recordset.RecordCount > 0 Then

   Dim cRetorno As String

   cRetorno = InputBox("Digite o código da transferência ?", "Importar Itens")
   If IsNumeric(cRetorno) Then
       Dim nCodigoTrxe As Long
       nCodigoTrxe = CDbl(cRetorno)
       If nCodigoTrxe <= 0 Then
          MsgBox "Codigo informado inválido", vbExclamation
          Exit Sub
       End If
       ddaoDinnamus.ExecutaSQL "insert into itensmovtrans(codigo,codprod,codigopai,descricao,data,quantidade,preco,total,codcor,codtam,ref,loja) select " & datPrimaryRs.Recordset.Fields("codigo").Value & ",codprod,codigopai,descricao,data,quantidade,preco,isnull(preco,0)*isnull(quantidade,0),codcor,codtam,ref,loja from itensmovtrans where codigo=" & nCodigoTrxe
       Data1.RecordSource = "select * from itensmovtrans where codigo=" & datPrimaryRs.Recordset.Fields("codigo").Value
       Data1.Refresh
    End If
End If

Exit Sub
skjdskjk:
MsgBox Err.Description
End Sub

Private Sub cmdReenviar_Click()
On Error GoTo skdjskjj
     If dadostransconsulta.Recordset.RecordCount = 0 Then
        MsgBox "Não existe nenhuma transferencia selecionada !!!", vbExclamation
        Exit Sub
     End If
     
     If IIf(IsNull(dadostransconsulta.Recordset.Fields("feito").Value), "", dadostransconsulta.Recordset.Fields("feito").Value) = "N" Then
        MsgBox "Função disponível somente para transferências CONCLUIDAS", vbExclamation
        Exit Sub
     End If
 
     ReenviarArquivos dadostransconsulta.Recordset.Fields("codigo").Value
     
     datPrimaryRs.RecordSource = "select * from dadosTRANSF where codigo=null"
     datPrimaryRs.Refresh
     
     
Exit Sub
skdjskjj:
MsgBox Err.Description
End Sub

Private Sub CODIGOLOJA_Change()
On Error Resume Next

DCombo(0).BoundText = CODIGOLOJA

End Sub

Private Sub Command5_Click()
On Error GoTo skdjsk

With Data1.Recordset
     If .AbsolutePosition > 0 Then
        If MsgBox("Confirma a exclusão do item ?", vbQuestion + vbYesNo, "Remoção do Item") = vbYes Then
           .Delete
           .MoveNext
        End If
     End If

End With


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Command9_Click()
On Error GoTo Erro
        
        For i = 0 To DCombo.Count - 1
           ' DCombo(i) = ""
        Next
        
        datPrimaryRs.RecordSource = "select * from dadostransf where codigo=null"
        datPrimaryRs.Refresh
        Data1.RecordSource = "select * from ItensMovtrans where codigo=null"
        Data1.Refresh
        famImpressao.Visible = False
        Travar_Destravar_Componentes False
        cmdAdd.SetFocus
Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub

 
 

Private Sub DCombo_Change(Index As Integer)
If Index = 4 Then
   codlojaconsulta = DCombo(Index).BoundText
     
   ConsultaTransferencias
   
End If
If Index = 5 Then
   txtCodigoLocalOrigem = DCombo(5).BoundText
End If
If Index = 0 Then
   CODIGOLOJA = DCombo(0).BoundText
End If

End Sub

Private Sub g_Click(Index As Integer, area As Integer)

End Sub

 
Private Sub Form_Load()
On Error GoTo ksjdskj

ddaoDinnamus.AbrirConexaoUniversal True

Inicializa_UI


Exit Sub
ksjdskj:
MsgBox Err.Description
End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And Len(MaskEdBox1.text) > 0 Then
     DCombo(3).SetFocus
End If
End Sub

Private Sub optImpressora_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo Erro

    If KeyCode = vbKeyEscape Then
        datPrimaryRs.RecordSource = "select * from dadostransf where codigo=null"
        datPrimaryRs.Refresh
        Data1.RecordSource = "select * from ItensMovtrans where codigo=null"
        Data1.Refresh
        famImpressao.Visible = False
        cmdAdd.SetFocus
    ElseIf KeyCode = vbKeyF9 Then
        btImprimir_Click
    End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Private Sub btImprimir_Click()
Imprimir lblCodigoTransferencia
End Sub

Private Sub Imprimir(Codigo As Double)
On Error GoTo Erro
        
Dim rstdatPrimaryRs As New ADODB.Recordset
Dim rstdata As New ADODB.Recordset
        
        Set rstdatPrimaryRs = ddaoDinnamus.GerarResultSet("select * from dadostransf where codigo=" & Codigo)
        Set rstdata = ddaoDinnamus.GerarResultSet("select * from itensmovtrans where codigo=" & rstdatPrimaryRs!Codigo)
                
        Dim vTotalLinhas As Integer
        If optImpressora(0).Value = True Then
             
                Dim vPortaImpressora As String
                vPortaImpressora = GetImpressoraComprovante()
                If Len(Trim(vPortaImpressora)) > 0 Then
                    Open Trim(vPortaImpressora) For Output As #1
                Else
                    Open "LPT1" For Output As #1
                End If
                Print #1, ""
                Print #1, "Controle de Transferencia nº" & Codigo
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, "DATA: " & CStr(Format(date, "dd/mm/yyyy"))
                Print #1, "De: " & Form1.lojaAtual.Recordset!Nome
                Print #1, "Para: " & RetornaNomeLoja(rstdatPrimaryRs!LojaDestino)
                
                
                
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, "Responsável: " & IIf(IsNull(Trim(rstdatPrimaryRs!resposavel)) = True, "", rstdatPrimaryRs!resposavel)
                Print #1, "Motorista: " & IIf(IsNull(Trim(rstdatPrimaryRs!Motorista)) = True, "", rstdatPrimaryRs!Motorista)
                Print #1, "Carro: " & IIf(IsNull(Trim(rstdatPrimaryRs!Carro)) = True, "", rstdatPrimaryRs!Carro)
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, "ITENS DA TRANSFERÊNCIA:"
                Print #1, ""
                Print #1, "PRODUTO                             QUANTIDADE"
                
                Dim strValor As String
                With rstdata
                     .MoveFirst
                     While Not .EOF
                            cDescricao = Padl(IIf(IsNull(!codigopai), " ", Trim(!codigopai)), 3, " ")
                            cDescricao = cDescricao & "  " & Trim(Left(Trim(!descricao), 25))
                            strValor = Padl(IIf(IsNull(!Quantidade), 0, !Quantidade), 0)
                            cDescricao = cDescricao & Space(45 - (Len(cDescricao) + Len(strValor)))
                            cDescricao = cDescricao & strValor
                            Print #1, cDescricao
                            .MoveNext
                     Wend
                 End With
                Print #1, ""
                
                Dim vCodTransf As Currency
                vCodTransf = rstdatPrimaryRs!Codigo
                grupos.RecordSource = "select COUNT(Codigo) AS QT from ItensMovTrans where Codigo=" & vCodTransf
                grupos.Refresh
                If grupos.Recordset.RecordCount > 0 Then
                    Print #1, "NÚMERO DE ITENS: " & CStr(grupos.Recordset!qt)
                End If
                grupos.RecordSource = "select SUM(Quantidade) AS Total from ItensMovTrans where Codigo=" & vCodTransf
                grupos.Refresh
                If grupos.Recordset.RecordCount > 0 Then
                    Print #1, "TOTAL DE PRODUTOS: " & CStr(grupos.Recordset!Total)
                End If
                Print #1, ""
                Print #1, "----------------------------------------------"
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, ""
                Print #1, "    --------------------------------------    "
                Print #1, "       Responsável: " & IIf(IsNull(Trim(rstdatPrimaryRs!resposavel)) = True, "", rstdatPrimaryRs!resposavel)
                Print #1, ""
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
             
        ElseIf optImpressora(1).Value = True Then
               LogarRelatorio GuiadeTransferencia
               If rstdatPrimaryRs.AbsolutePosition > 0 Then
                  GuiadeTransferencia.SelectionFormula = "{Dadostransf.codigo}=" & rstdatPrimaryRs!Codigo
               Else
                  GuiadeTransferencia.SelectionFormula = "{Dadostransf.codigo}=" & nCodigoTransferenciaSelecionada
               End If
               GuiadeTransferencia.Action = 1
        End If
        famImpressao.Visible = False
  
If Trim(Combo1.text) <> "<< Sem Etiqueta >>" Then
        If Combo1 <> "1º-(1x1 - 4 cm)" And Combo1 <> "2º-(10 x 3 10 cm)" And Combo1 <> "3º-(1 x 2 6 cm)" And Combo1 <> "4º-(5 x 8 10 cm)" Then
           Exit Sub
        End If

        dadosetiqueta.Refresh
        With dadosetiqueta.Recordset
             .AddNew
             !Data = date
             .Update
             nCodigoChaveUnica = !ID
        End With
        tabetiqueta.RecordSource = "select * from codigobarra where sequencia = " & nCodigoChaveUnica
        tabetiqueta.Refresh
    
        rstdata.MoveFirst
        
        With rstdata
            
             cMensagem = Trim(RetornaMensagemLoja(rstdatPrimaryRs!LojaDestino))
             
             If .RecordCount > 0 Then
                .MoveFirst
                While Not .EOF
                         nQtEtiqueta = !Quantidade
                         produtos.RecordSource = "select itensgradeproduto.codbarraint from cadproduto inner join itensgradeproduto  on itensgradeproduto.codigo=cadproduto.chaveunica where itensgradeproduto.chaveunica=" & rstdata!codprod & " and cadproduto.loja= " & RetornaCodigoLojaMatriz
                         produtos.Refresh
                         
                         While nQtEtiqueta > 0
                              With tabetiqueta.Recordset
                                  
                                  If produtos.Recordset.RecordCount > 0 Then
                          
                                     'If ItensGrade.Recordset.RecordCount > 0 Then
                                        vrDados = Split(cMensagem, "|")
                                        Barcod1.Caption = Trim(produtos.Recordset!codbarraint)
                                        .AddNew
                                        !sequencia = nCodigoChaveUnica
                                        !Codigo = rstdata!codigopai
                                        !descricao = rstdata!descricao
                                        !tam = rstdata!codtam
                                        !COR = rstdata!codcor
                                        !Preco = !Preco
                                        '!msg1 = vrDados(1)
                                        '!msg2 = vrDados(0)
                                        !codbarra = Trim(produtos.Recordset!codbarraint)
                                        
                                        
                                        TransfereParaControlePicture
                                        FileToBlob !imagem, App.Path & "\SavedBarcode.bmp"
                                        
                                        
                                        .Update
                                     'End If
                                  End If
                              End With
                              nQtEtiqueta = nQtEtiqueta - 1
                         Wend
                        .MoveNext
                Wend
             End If
        End With
        
        
        
        CrystalReport1.WindowState = crptMaximized
        CrystalReport1.WindowShowPrintSetupBtn = True
        
        CrystalReport1.WindowState = crptMaximized
        If Combo1 = "1º-(1x1 - 4 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta01.rpt"
        ElseIf Combo1 = "2º-(10 x 3 10 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta02.rpt"
        ElseIf Combo1 = "3º-(1 x 2 6 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta03.rpt"
        ElseIf Combo1 = "4º-(5 x 8 10 cm)" Then
           CrystalReport1.ReportFileName = "etiqueta04.rpt"
        End If
        LogarRelatorio CrystalReport1
        CrystalReport1.SelectionFormula = "{codigobarra.sequencia}=" & nCodigoChaveUnica
         
        CrystalReport1.Action = 1
        With tabetiqueta.Recordset
              If .RecordCount > 0 Then .MoveFirst
              
              While Not .EOF
                        .Delete
                        .MoveNext
              Wend
            
        End With
        tabetiqueta.Refresh
       
        famImpressao.Visible = False

        
        
End If
 
datPrimaryRs.RecordSource = "select * from dadostransf where codigo=null"
datPrimaryRs.Refresh
Data1.RecordSource = "select * from ItensMovtrans where codigo=null"
Data1.Refresh
Travar_Destravar_Componentes False

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub
Function TransfereParaControlePicture()
On Error GoTo kfjdkfj
   Picture1.Width = Barcod1.Width
   Picture1.height = Barcod1.height
   Picture1.AutoRedraw = True
   DoEvents
   
   Barcod1.PrinterHeight = Barcod1.height
   Barcod1.PrinterWidth = Barcod1.Width
   Barcod1.PrinterLeft = 0
   Barcod1.PrinterTop = 0
   Barcod1.PrinterScaleMode = 1
   Barcod1.PrinterHDC = Picture1.hDC
   Picture1.Refresh
   If Dir(App.Path & "\SavedBarcode.bmp") <> "" Then
      Kill App.Path & "\SavedBarcode.bmp"
   End If
   SavePicture Picture1.Image, App.Path & "\SavedBarcode.bmp"
   
Exit Function
kfjdkfj:
MsgBox Err.Description
Resume Next
   
   
End Function

Private Sub CODIGOCONSULTA_Change()
On Error GoTo ASHJASHJSD

If dadostransconsulta.Recordset.AbsolutePosition > 0 Then
   itenstransconsulta.RecordSource = "SELECT * FROM ITENSMOVTRANS WHERE CODIGO=" & Val(CODIGOCONSULTA)
   itenstransconsulta.Refresh
End If

Exit Sub
ASHJASHJSD:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command7_Click()
On Error GoTo DKFJDKFJDK
  
  If dadostransconsulta.Recordset.RecordCount = 0 Then
     MsgBox "Não existe nenhuma transferencia selecionada !!!", vbExclamation
     Exit Sub
  End If
   
  If IIf(IsNull(dadostransconsulta.Recordset.Fields("feito").Value), "", dadostransconsulta.Recordset.Fields("feito").Value) = "N" Then
    MsgBox "Função disponível somente para transferências concluidas", vbExclamation
    Exit Sub
  End If
 
   
  ConsultaTransferencia (dadostransconsulta.Recordset!Codigo)
    
   
Exit Sub
DKFJDKFJDK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub ConsultaTransferencia(nCodigoTransf As Long)

On Error GoTo dkfjdkfjd

  datPrimaryRs.RecordSource = "select * from dadostransf where codigo=" & nCodigoTransf
  datPrimaryRs.Refresh
  If datPrimaryRs.Recordset.RecordCount > 0 Then
     Data1.RecordSource = "select * from ItensMovTrans where codigo=" & nCodigoTransf
     
     Data1.Refresh
     
     
     If MsgBox("Confirma a impressão do Comprovante de Transferencia ?", vbYesNo + vbInformation, "Impressão do Comprovante") = vbYes Then
        nCodigoTransferenciaSelecionada = nCodigoTransf
        lblCodigoTransferencia = nCodigoTransf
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
     Else
        datPrimaryRs.RecordSource = "select * from dadostransf where codigo is null"
        datPrimaryRs.Refresh
        Data1.RecordSource = "select * from ItensMovTrans where codigo is null"
        Data1.Refresh
     End If
     
   End If


Exit Sub
dkfjdkfjd:
MsgBox Err.Description
Resume Next

End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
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
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                    
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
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
                    
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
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
                 
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Function ReenviarArquivos(nCodigoTrxe As Long) As Boolean
On Error GoTo dfkfdkj
         
    If Not DefineLocalDaGravacaoDosArquivos() Then
       Exit Function
    End If
     
     Dim vrArquivos As Variant
     'ConsultaTransferencia (dadostransconsulta.Recordset!Codigo)
     'consulta a transferencia
     datPrimaryRs.RecordSource = "select * from dadostransf where codigo=" & nCodigoTrxe
     datPrimaryRs.Refresh
     
     Dim cNomeArquivoTrxe As String
     
     cNomeArquivoTrxe = GerarArquivosTransf(True)
    
     If MsgBox("Deseja colocar o arquivo da transferencia [" & datPrimaryRs.Recordset.Fields("Codigo").Value & "] no TRANSMISSOR ONLINE?", vbQuestion + vbYesNo) = vbYes Then
         Dim nLojaDestino As Integer
        
         nLojaDestino = ddaoDinnamus.GerarResultSet("select codigoloja from filial where codigofilial=" & datPrimaryRs.Recordset.Fields("lojadestino").Value).Fields("codigoloja").Value
    
         TransmitirArquivo datPrimaryRs.Recordset.Fields("Codigo").Value, cNomeArquivoTrxe, nLojaDestino, Form1.lojaAtual.Recordset.Fields("codigo").Value, datPrimaryRs.Recordset.Fields("data").Value
        
     End If
       
     MsgBox "O Arquivo foi gerado em: " & vbCrLf & vbCrLf & " [" & UCase(cNomeArquivoTrxe) & "]", vbInformation, "Transferencia"
     
    ReenviarArquivos = True
    
Exit Function
dfkfdkj:
MsgBox Err.Description

        
        
        
End Function

Private Sub Command2_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

Private Sub Command3_Click()
            On Error GoTo dfkdjfkdjk
             With Data1.Recordset
            If .RecordCount > 0 Then
               If datPrimaryRs.Recordset!feito = "N" Then
                   If .AbsolutePosition + 1 > 0 Then
                       .Delete
                       .MoveNext
                 End If
                End If
               
            End If
              datPrimaryRs_Reposition
        
             End With
            
Exit Sub
dfkdjfkdjk:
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
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub Command4_Click()
On Error GoTo DKFJDKFJDK
            With Data1.Recordset
            If .RecordCount > 0 Then
               If datPrimaryRs.Recordset!feito = "N" Then
                  .MoveFirst
                  While Not .EOF
                        .Delete
                       .MoveNext
                   Wend
                End If
            End If
              datPrimaryRs_Reposition
        
             End With
Exit Sub
DKFJDKFJDK:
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
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If

End Sub

Private Sub ImprimirComprovantesTransferencias(CodigoTranf As Double)

On Error GoTo SKJFDJK

famEtiquetas.Left = 0
famEtiquetas.Width = 2775
famImpressao.Visible = True
famEtiquetas.Visible = True
lblCodigoTransferencia = CodigoTranf
Combo1.text = "1º-(1x1 - 4 cm)"
btImprimir.SetFocus

Exit Sub
SKJFDJK:
MsgBox Err.Description
Resume Next
End Sub


Private Sub Data1_Reposition()
            Data1.Caption = "Registro " & Data1.Recordset.AbsolutePosition + 1
End Sub

Private Sub datPrimaryRs_Reposition()
            datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
              
               With Data1.Recordset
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
            
End Sub



Private Sub dbcombo1_GotFocus()

If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
If datPrimaryRs.Recordset!feito = "S" Then
    MsgBox "Movimentação feita não pode ser modificada"
    cmdUpdate.SetFocus
End If
End If
End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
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
                    
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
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
            If Len(dbcombo1) > 0 Then
               With data2.Recordset
                     .MoveFirst
                     .Find ("Descricao='" & dbcombo1 & "'")
                     If .EOF Then
                        MsgBox "Movimentação não encontrada", vbCritical, "Estoque"
                        dbcombo1 = ""
                        dbcombo1.SetFocus
                     Else
                        txtFields(2) = !Codigo
                        tipome = !tipo
                     End If
               End With
            End If
            With datPrimaryRs.Recordset
                    
                    
                   nTotal = .RecordCount
                   nRegistroAtual = .AbsolutePosition
                
                  .Update
                  
                
            End With
            Exit Sub
skdsj:
            MsgBox Err.Description
           
End Sub

Private Sub ConsultaTransferencias()
On Error GoTo sdjkdjk
If Len(Trim(codlojaconsulta)) > 0 Then
   dadostransconsulta.RecordSource = "SELECT D.* FROM DADOSTRANSF D INNER JOIN FILIAL F ON F.CODIGOFILIAL=D.LOJADESTINO WHERE F.CODIGOLOJA=" & Val(codlojaconsulta) & " AND D.FEITO='" & IIf(chkConsultarPendentes.Value = 1, "N", "S") & "' ORDER BY D.CODIGO DESC"
   dadostransconsulta.Refresh
   'itenstransconsulta.RE
   If dadostransconsulta.Recordset.RecordCount = 0 Then
      itenstransconsulta.RecordSource = "select * from itensmovtrans where codigo=null"
      itenstransconsulta.Refresh

      MsgBox "Não existem transferencias para os critérios informados", vbInformation, "Tranferências Anteriores"
      'DCombo(0).SetFocus
   Else
      itenstransconsulta.RecordSource = "select * from itensmovtrans where codigo=" & dadostransconsulta.Recordset.Fields("codigo").Value
      itenstransconsulta.Refresh
   End If
'Else
'   MsgBox "Escolha uma Loja de Destino.", vbInformation, "Tranferências Anteriores"
End If

Exit Sub
sdjkdjk:
MsgBox Err.Description
Resume Next
End Sub
Public Function VerSeProdutoJaEstaNoGrid(nChaveunica As Long) As Boolean
On Error GoTo sdjskdjks

Dim nPosicao As Long

  
 

With Data1.Recordset
    
    If .RecordCount > 0 Then
        nPosicao = !CHAVEUNICA
        .MoveFirst
        .Find ("codprod=" & nChaveunica)
        If Not .EOF Then
            VerSeProdutoJaEstaNoGrid = True
        End If
        .MoveFirst
        .Find ("chaveunica=" & nPosicao)
        
    End If
End With

Exit Function
sdjskdjks:
MsgBox Err.Description
Resume Next
End Function

Public Function AdicionaMercadoriaAoGRID(nChaveunica As Long, nQt As Integer) As Boolean
On Error GoTo sdjskdjks

Dim nPosicao As Long

  
 

With Data1.Recordset
    
    If .RecordCount > 0 Then
        nPosicao = !CHAVEUNICA
        .MoveFirst
        .Find ("codprod=" & nChaveunica)
        If Not .EOF Then
            !Quantidade = IIf(IsNull(!Quantidade), nQt, !Quantidade + nQt)
        End If
        .MoveFirst
        .Find ("chaveunica=" & nPosicao)
        
        
    End If
End With

Exit Function
sdjskdjks:
MsgBox Err.Description
Resume Next
End Function


Function bVerificaCamposPrincipal() As Boolean

On Error GoTo dsdksjdk

bVerificaCamposPrincipal = True

If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then
   MsgBox "Clique o botão <<NOVO>>, para iniciar a transferência ?", vbInformation, "Transferências"
   cmdAdd.SetFocus
   bVerificaCamposPrincipal = False
End If

If Len(Trim(tabelaPrecoAtiva)) = 0 Then
    MsgBox "Selecione uma TABELA DE PREÇO", vbInformation
    bVerificaCamposPrincipal = False
    tabelaPrecoAtiva.SetFocus

End If

If Len(Trim(CODIGOLOJA)) = 0 Then
    MsgBox "Selecione a LOJA DE DESTINO", vbInformation
    bVerificaCamposPrincipal = False
    DCombo(0).SetFocus

End If



Exit Function
dsdksjdk:
MsgBox Err.Description
Resume Next

End Function
Private Sub dbgrid1_GotFocus()
On Error GoTo kjsdsj
Me.KeyPreview = False


If Not bVerificaCamposPrincipal Then
   Exit Sub
End If

If Len(Trim(txtFields(0))) = 0 Then
    'bret = IncluirRegistroDadosTransf()
End If
If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
                  
                 If Data1.Recordset.RecordCount = 0 Then
                    
                    Data1.Recordset.AddNew
                    Data1.Recordset!Codigo = datPrimaryRs.Recordset!Codigo
                    Data1.Recordset.Update
                    
                    Data1.RecordSource = "select * from itensmovtrans where codigo = " & datPrimaryRs.Recordset!Codigo
                    Data1.Refresh
                    
                    Data1.Recordset.MoveFirst
                 End If

End If
            Exit Sub
kjsdsj:
            MsgBox Err.Description
            Resume Next
End Sub
Function VerSeOEstoqueDaParaBaixar(CodigoFilial As Integer, nChaveUnicaProduto As Long, nQtEstoqueABaixar As Currency) As Variant

On Error GoTo skdsjdkj
Dim cSQLProdutos As String
Dim nEstoqueAtual As Currency
cSQLProdutos = produtos.RecordSource
produtos.RecordSource = "select estoque from estoquefilial where  codigofilial=" & CodigoFilial & " and codigoproduto=" & nChaveUnicaProduto
produtos.Refresh
If produtos.Recordset.RecordCount > 0 Then
    If IsNull(produtos.Recordset!estoque) Then
        nEstoqueAtual = 0
    Else
        nEstoqueAtual = produtos.Recordset!estoque
    End If
    
    produtos.RecordSource = cSQLProdutos
    produtos.Refresh
    
    If nEstoqueAtual >= nQtEstoqueABaixar Then
        VerSeOEstoqueDaParaBaixar = Array(True, nEstoqueAtual)
    Else
        VerSeOEstoqueDaParaBaixar = Array(False, nEstoqueAtual)
    End If
End If
Exit Function
skdsjdkj:
MsgBox Err.Description
Resume Next

End Function
Private Function IncluirItemNoGrid(CodigoVenda As Double, CodigoFilial As Integer, IG_ChaveUnica As Double, _
                        CP_Codigo As Double, CP_Nome As String, IG_CodTam As String, _
                        IG_NomeCor As String, quant As Currency, Optional bLista As Boolean) As Boolean
On Error GoTo kdsjkkj
'bSituacaoEstoque = VerSeOEstoqueDaParaBaixar(CodigoFilial, p.IG_ChaveUnica, Quantidade)
Dim p As New Produto
Dim nPosAtual As Integer
nPosAtual = Data1.Recordset.AbsolutePosition
Dim bIncluir As Boolean

bIncluir = False
If Data1.Recordset.RecordCount > 0 Then
   Dim nRegistroAtual As Integer
   nRegistroAtual = Data1.Recordset.AbsolutePosition
   'Data1.Recordset.MoveFirst
   'Data1.Recordset.Find "codprod=" & IG_ChaveUnica
  
   'If Data1.Recordset.EOF Then
       'Data1.Recordset.AddNew
       If bLista Then
          'Data1.Recordset.AddNew
       'Else
       '   Data1.Recordset.AbsolutePosition = nRegistroAtual
       End If
       Data1.Recordset!Codigo = CodigoVenda
       Data1.Recordset!codprod = IG_ChaveUnica
       Data1.Recordset!codigopai = CP_Codigo
       Data1.Recordset!descricao = CP_Nome
       Data1.Recordset!Preco = RetornaPrecoVenda(CCur(IG_ChaveUnica), tabelaPrecoAtiva)
       Data1.Recordset!codtam = IG_CodTam  ' IIf(IsNull(GRADEPRODUTOS.Recordset!Tamanho) = True, "", GRADEPRODUTOS.Recordset!Tamanho)
       Data1.Recordset!codcor = IG_NomeCor  ' IIf(IsNull(GRADEPRODUTOS.Recordset!codicorprod) = True, "", GRADEPRODUTOS.Recordset!codicorprod)
       Data1.Recordset!Quantidade = quant
       Data1.Recordset!Data = MaskEdBox1
       Data1.Recordset!Loja = Form1.lojaAtual.Recordset!Codigo
      
    'Else
    '   Data1.Recordset!descricao = CP_Nome
    '   Data1.Recordset!Quantidade = Data1.Recordset!Quantidade + quant
    '
    'End If
    Data1.Recordset!Total = Data1.Recordset!Quantidade * Data1.Recordset!Preco
    Data1.Recordset.UpdateBatch adAffectAllChapters
    If Not bLista Then
        If Data1.Recordset.AbsolutePosition <> nRegistroAtual Then
            'Data1.Recordset.AbsolutePosition = nRegistroAtual
            ' Data1.Recordset.Delete
            'Data1.Recordset.AbsolutePosition = nRegistroAtual
            'Data1.Recordset.Delete
            'Data1.Recordset.MoveNext
            
        End If
    
        
    End If
    
     
Else
    bIncluir = True
End If

If Data1.Recordset.RecordCount > 0 Then
    Data1.Recordset.MoveLast
End If
'Data1.Refresh

IncluirItemNoGrid = True

Exit Function
kdsjkkj:
MsgBox Err.Description
Resume Next
End Function

Private Function Incluir_Lista_NoGrid(CodigoVenda As Double, CodigoFilial As Integer, Lista As Collection) As Boolean
On Error GoTo kdsjkkj
'bSituacaoEstoque = VerSeOEstoqueDaParaBaixar(CodigoFilial, p.IG_ChaveUnica, Quantidade)
Dim p As New Produto
 
If Data1.Recordset.RecordCount > 0 Then
If IsNull(Data1.Recordset!codprod) Then
   'data1.Recordset.Delete
   'data1.Recordset.MoveNext
End If
End If
For i = 1 To Lista.Count
    Set p = Lista(i)
    If i > 0 Then
        Data1.Recordset.AddNew
    End If
    If Not IncluirItemNoGrid(CodigoVenda, CodigoFilial, p.IG_ChaveUnica, p.CP_Codigo, p.CP_Nome, p.IG_CodTam, p.IG_NomeCor, p.IG_QuantidadeInformada, True) Then Exit Function

Next

With Data1.Recordset
      .MoveFirst
      While Not .EOF
            If IsNull(.Fields("codprod").Value) Then
               .Delete
               
            End If
            .MoveNext
      Wend
      If .RecordCount > 0 Then
         .MoveLast
      End If
End With

Incluir_Lista_NoGrid = True

Exit Function
kdsjkkj:
MsgBox Err.Description

End Function

Private Function AtualizarDigitacaoDoGrid() As Boolean
On Error GoTo asdjaskjd

With Data1.Recordset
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

AtualizarDigitacaoDoGrid = True

Exit Function
asdjaskjd:
MsgBox Err.Description

End Function


Private Sub DBGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo eorori
If KeyAscii = vbKeyEscape Then
   
   KeyAscii = 0
   cmdClose_Click
End If
If KeyAscii = 13 Then
   If datPrimaryRs.Recordset!feito = "S" Then
      cmdUpdate.SetFocus
      Exit Sub
   End If
   If (dbgrid1.Col >= 2) Then
       AtualizarDigitacaoDoGrid
       If Not IIf(IsNull(Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia), False, Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia) Then
          If Data1.Recordset!codprod > 0 Then
            If Data1.Recordset!Quantidade > 0 Then
               bSituacaoEstoque = VerSeOEstoqueDaParaBaixar(txtCodigoLocalOrigem, Data1.Recordset!codprod, Data1.Recordset!Quantidade)
               If Not IsEmpty(bSituacaoEstoque) Then
                  If Not bSituacaoEstoque(0) Then
                     MsgBox "ESTOQUE INSUFICIENTE " & vbCrLf & String(15, "=") & String(2, vbCrLf) & "PARA REALIZAR A TRANSFERENCIA DESEJADA " & String(2, vbCrLf) & "O ESTOQUE ATUAL É : " & bSituacaoEstoque(1), vbInformation
                     KeyAscii = 0
                     Data1.Recordset!Total = 0
                     SendKeys "0" & "{enter}"
                     Exit Sub
                  Else
                      Data1.Recordset!Total = Data1.Recordset!Quantidade * Data1.Recordset!Preco
                      Data1.Recordset.UpdateBatch adAffectAllChapters
                  End If
               End If
            End If
          End If
        Else
           Data1.Recordset!Total = Data1.Recordset!Quantidade * Data1.Recordset!Preco
           Data1.Recordset.UpdateBatch adAffectAllChapters
        End If
        If dbgrid1.Col = 4 Then
           SendKeys "{home}" + "{down}"
        Else
            SendKeys "{right}"
        End If
   ElseIf dbgrid1.Col = 0 Then
          AtualizarDigitacaoDoGrid
          If Data1.Recordset.AbsolutePosition = -1 Then
             Data1.Recordset.MoveLast
          End If
          If IsNull(Data1.Recordset!descricao) Then
             Exit Sub
          End If
          If Len(Trim(Data1.Recordset!descricao)) = 0 Then
              Exit Sub
          End If
          
          
          Dim cTexto As String
          cTexto = Data1.Recordset!descricao
          
          KeyAscii = 0
          
            Dim bPodeBaixarSemEStoque As Boolean
            bPodeBaixarSemEStoque = IIf(IsNull(Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia), False, Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia)
            
          If LCase(Trim(cTexto)) = DeixarSomenteNumero(LCase(Trim(cTexto))) Then
             Dim p As Produto
             
             Set p = FuncoesExtras_LocalizarProdutoRapida(RetornaCodigoLojaMatriz, tabeladepreco.Recordset!CHAVEUNICA, cTexto, CInt(txtCodigoLocalOrigem), bPodeBaixarSemEStoque)
             If p.IG_ChaveUnica > 0 Then
                If Not bPodeBaixarSemEStoque Then
                     bSituacaoEstoque = VerSeOEstoqueDaParaBaixar(txtCodigoLocalOrigem, p.IG_ChaveUnica, 1)
                     If Not IsEmpty(bSituacaoEstoque) Then
                       
                       If Not bSituacaoEstoque(0) And bPodeBaixarSemEStoque Then
                          MsgBox "ESTOQUE INSUFICIENTE " & vbCrLf & String(15, "=") & String(2, vbCrLf) & p.CP_Nome & String(2, vbCrLf) & "O ESTOQUE ATUAL É : " & bSituacaoEstoque(1), vbInformation
                          KeyAscii = 0
                          LimparLinha
                          'SendKeys "0" & "{enter}"
                          Exit Sub
                       Else
                           Data1.Recordset!Total = Data1.Recordset!Quantidade * Data1.Recordset!Preco
                           Data1.Recordset.UpdateBatch adAffectAllChapters
                           
                       End If
                    End If
                End If
                If Not IncluirItemNoGrid(CDbl(txtFields(0)), CInt(txtCodigoLocalOrigem), p.IG_ChaveUnica, p.CP_Codigo, p.CP_Nome, p.IG_CodTam, p.IG_NomeCor, 1) Then
                    MsgBox "Não foi possível incluir o produto no grid", vbExclamation
                Else
                    SendKeys "{right}" + "{right}" + "{right}"
                End If
             Else
                LimparLinha
                MsgBox "PRODUTO NÃO LOCALIZADO", vbInformation
             End If
          Else
             Dim clListaProduto As New Collection
             Set clListaProduto = FuncoesExtras_LocalizarListaProduto_ValidandoEstoque(RetornaCodigoLojaMatriz, tabeladepreco.Recordset!CHAVEUNICA, CStr(cTexto), CInt(txtCodigoLocalOrigem), , bPodeBaixarSemEStoque)
         
             If clListaProduto.Count > 0 Then
                If Not Incluir_Lista_NoGrid(CDbl(txtFields(0)), CInt(txtCodigoLocalOrigem), clListaProduto) Then
                   MsgBox "Não foi possível incluir o produto no grid", vbExclamation
                   Exit Sub
                Else
                  Set clListaProduto = New Collection
                  SendKeys "{down}" + "{home}"
                End If
             End If
          End If
   End If
End If
Exit Sub
eorori:
MsgBox Err.Description

End Sub
Function LimparLinha()
On Error GoTo skdjskj
Data1.Recordset!codprod = 0
Data1.Recordset!descricao = ""
Data1.Recordset!Quantidade = 0
Data1.Recordset!Preco = 0
Data1.Recordset!Total = 0
Data1.Recordset.UpdateBatch adAffectAllChapters
Exit Function
skdjskj:
MsgBox Err.Description
End Function
 
Private Sub DBGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
        If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF8 Then
                   Command3_Click
            End If
End Sub

Private Sub dbgrid1_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub DBGrid1_OnAddNew()
On Error GoTo saaskjd
             
        Data1.Recordset!Codigo = Val(txtFields(0))
Exit Sub
saaskjd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub DBGrid2_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

Private Sub DCombo_GotFocus(Index As Integer)
On Error GoTo skdskjk
        
        DCombo(Index).BackColor = &HC0FFFF
        If Index = 5 Then
           If IsNumeric(DCombo(0).BoundText) Then
              Inicializa_UI_ComboEstoqueOrigem DCombo(0).BoundText
           Else
               Inicializa_UI_ComboEstoqueOrigem
           End If
        End If
        
        If Index = 0 Then
           If IsNumeric(txtCodigoLocalOrigem) Then
              Inicializa_UI_ComboEstoqueDestino IIf(DCombo(5).enabled, txtCodigoLocalOrigem, CODIGOLOJADESTINO)
           Else
             
             Inicializa_UI_ComboEstoqueDestino IIf(DCombo(5).enabled, 0, CODIGOLOJADESTINO)
           End If
        End If
        
Exit Sub
skdskjk:
MsgBox Err.Description
End Sub

Private Sub DCombo_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
    If Index = 0 Then
        MaskEdBox1.SetFocus
    ElseIf Index = 3 Then
        DCombo(1).SetFocus
    ElseIf Index = 1 Then
        DCombo(2).SetFocus
    ElseIf Index = 2 Then
        tabelaPrecoAtiva.SetFocus
    Else
       SendKeys "{tab}"
    End If
End If
End Sub

Private Sub DCombo_LostFocus(Index As Integer)
On Error GoTo djkdfjk
    Dim nFilialPadrao As Integer
           
    DCombo(Index).BackColor = &HFFFFFF
    
    
    If Index = 2 Then
        If Data1.Recordset.RecordCount > 0 Then
           Data1.Refresh
           Data1.Recordset.MoveFirst
           dbgrid1.SetFocus
        End If
        SendKeys "{END}" + "{HOME}"
    ElseIf Index = 4 Then
           codlojaconsulta = DCombo(Index).BoundText
    ElseIf Index = 0 Then
           If IsNumeric(CODIGOLOJA) Then
                nFilialPadrao = Form1.lojaAtual.Recordset!filialpadrao
                If CInt(CODIGOLOJA) = nFilialPadrao Then
                   MsgBox "A filial destino não pode ser a filial padrão", vbExclamation
                   CODIGOLOJA = ""
                   DCombo(0) = ""
                   DCombo(0).SetFocus
                End If
           End If
    ElseIf Index = 5 Then
           If IsNumeric(txtCodigoLocalOrigem) Then
                nFilialPadrao = Form1.lojaAtual.Recordset!filialpadrao
                If CInt(txtCodigoLocalOrigem) <> nFilialPadrao Then
                   MsgBox "Essa não é a filial padrão de transferência", vbExclamation
                   txtCodigoLocalOrigem = ""
                   DCombo(5) = ""
                   DCombo(5).SetFocus
                End If
           End If
    End If
        
Exit Sub
djkdfjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()
On Error GoTo eorork

'nRet = VerificaAcesso(Me.name)

'If nRet = 0 Then
'    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
'    Unload Me
'    Exit Sub
'End If
  
  CODIGOLOJADESTINO = "  " & Form1.lojaAtual.Recordset!Codigo
  LOJAORIGEM = "  " & Form1.lojaAtual.Recordset!Nome
 
 If faznoInicio = 0 Then
    datPrimaryRs.RecordSource = "select * from dadosTRANSF where codigo=null"
    datPrimaryRs.Refresh
    Data1.RecordSource = "select * from ItensMovTrans where codigo=" & Val(txtFields(0))
    Data1.Refresh
    Loja.RecordSource = "select * from lojas where codigo<>" & Form1.lojaAtual.Recordset!Codigo
    Loja.Refresh
    tabeladepreco.RecordSource = "select * from tabeladepreco where loja=" & RetornaCodigoLojaMatriz
    tabeladepreco.Refresh
    itensgrade2.Refresh
    tabelaativa.Refresh
    itenstabpreco.Refresh
    If DCombo(5).enabled Then
       DCombo(5).DataField = "LocalEstoqueDestino"
    End If
     cmdAdd.SetFocus
     Travar_Destravar_Componentes False
 End If

      
Exit Sub
eorork:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
  
  ddaoDinnamus.FechaConexaoUniversal , True
  
  Screen.MousePointer = vbDefault
End Sub


Private Sub cmdAdd_Click()

  On Error GoTo AddErr
 
  Travar_Destravar_Componentes True
  
  datPrimaryRs.RecordSource = "select * from dadosTRANSF WITH(HOLDLOCK ROWLOCK UPDLOCK) where codigo=null"
  datPrimaryRs.Refresh
  With datPrimaryRs.Recordset
       .AddNew
       !Loja = Form1.lojaAtual.Recordset!Codigo
       !feito = "N"
       !Data = date & " " & Time
       .Update
       
       nCodigoTr = !Codigo
  End With
  
  
  datPrimaryRs.LockType = adLockPessimistic
  datPrimaryRs.RecordSource = "select * from dadosTRANSF WITH(HOLDLOCK ROWLOCK UPDLOCK) where codigo=" & nCodigoTr
  datPrimaryRs.Refresh

  CODIGOLOJA = ""
  nTemProdutoNovo = 0
  opTrx1(0).Value = True
  'opTrx1(0).SetFocus
  chkDeixarPendente.Value = 0
  DCombo(5).SetFocus
  
                 
  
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
    If !feito = "N" Then
        If .RecordCount > 0 And .AbsolutePosition > 0 Then
           nRet = MsgBox("Confirma exclusão da transferencia ?", vbYesNo + vbInformation, "Transferencia")
          If nRet = 6 Then
             
             .Delete
          End If
        End If
        datPrimaryRs.Refresh
        Data1.Refresh
    Else
        MsgBox "Movimentação de estoque gravada não pode ser apagada", vbCritical, "Estoque"
    End If
    Travar_Destravar_Componentes False
 End With
  Exit Sub
DeleteErr:
  MsgBox Err.Description
End Sub
Function ValidaCampoDescricao(nCodigoProduto As Long) As String
On Error GoTo skdjskdjk

Dim cSQL As String
cSQL = gradeprodutos.RecordSource
gradeprodutos.RecordSource = "SELECT     cadproduto.nome " & _
              "FROM         cadproduto INNER JOIN " & _
              "itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo " & _
              "where itensgradeproduto.chaveunica=" & nCodigoProduto
gradeprodutos.Refresh

If gradeprodutos.Recordset.RecordCount > 0 Then
  ValidaCampoDescricao = gradeprodutos.Recordset!Nome
End If
 gradeprodutos.RecordSource = cSQL
 gradeprodutos.Refresh
 

Exit Function
skdjskdjk:
MsgBox Err.Description
Resume Next

End Function
Function ValidaGrid() As Boolean
On Error GoTo sjdsjdhsj
    Data1.Refresh
    With Data1.Recordset
        If .RecordCount > 0 Then
            .MoveFirst
          
           
           Dim nQtSemEstoque As Integer
           Dim bProdutosZerados  As Boolean
           Dim bProdutosNomesErrados  As Boolean
           
           While Not .EOF
                  If IsNull(!codprod) Then
                      .Delete adAffectCurrent
                      .Resync
                      .MoveFirst
                  Else
                      .MoveNext
                  End If
            Wend
            If .RecordCount = 0 Then
                ValidaGrid = False
                MsgBox UCase("Não foi informado nenhum item para ser transferido!!!"), vbInformation
                Exit Function
            End If
            .MoveFirst
         
            While Not .EOF
                      If Left(ValidaCampoDescricao(!codprod), Len(!descricao)) <> !descricao Then
                         MsgBox "EXISTEM  PRODUTO(S) COM: " & String(2, vbCrLf) & "DESCRIÇÃO ERRADA" & vbCrLf & String(13, "=") & String(2, vbCrLf) & !descricao & String(2, vbCrLf) & "CORRIJA O PROBLEMA E TENTE NOVAMENTE", vbInformation
                         ValidaGrid = False
                         Exit Function
                      End If
                      
                      If IsNull(!Quantidade) Then
                         bProdutosZerados = True
                         MsgBox " PRODUTO(S) COM: " & !descricao & String(2, vbCrLf) & "QUANTIDADE INVÁLIDA" & vbCrLf & String(13, "=") & String(2, vbCrLf) & "CORRIJA O PROBLEMA E TENTE NOVAMENTE", vbInformation
                         ValidaGrid = False
                         Exit Function
                         
                      Else
                         If !Quantidade <= 0 Then
                            MsgBox " PRODUTO(S) COM: " & !descricao & String(2, vbCrLf) & "QUANTIDADE (ZERO)" & vbCrLf & String(13, "=") & String(2, vbCrLf) & "CORRIJA O PROBLEMA E TENTE NOVAMENTE", vbInformation
                            ValidaGrid = False
                            Exit Function
                         End If
                      End If
                      If IIf(IsNull(Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia), False, Form1.lojaAtual.Recordset!BloqueiaProdutoZeradoTransferencia) Then
                          bSituacaoEstoque = VerSeOEstoqueDaParaBaixar(txtCodigoLocalOrigem, Data1.Recordset!codprod, Data1.Recordset!Quantidade)
                          If Not bSituacaoEstoque(0) Then
                              MsgBox "ESTOQUE INSUFICIENTE " & vbCrLf & String(15, "=") & String(2, vbCrLf) & "< " & !descricao & ">" & String(3, vbCrLf) & "O ESTOQUE ATUAL É : " & bSituacaoEstoque(1), vbInformation
                              Exit Function
                          End If
                     End If
                   
                  .MoveNext
           Wend
            ValidaGrid = True
      End If
    End With
Exit Function
sjdsjdhsj:
MsgBox Err.Description


End Function

Function VerificarTipoDeMovimentacoesUtilizadas() As Boolean
On Error GoTo dsdkjksj


Dim tmp_conn As New ADODB.Connection




Exit Function
dsdkjksj:
MsgBox Err.Description
Resume Next

End Function
Function ValidaTransferenciaASerGravada() As Boolean
On Error GoTo dkjskdjs
Data1.Refresh
With Data1.Recordset
     If .RecordCount = 0 Then
         MsgBox UCase("Não foi informado nenhum item para ser transferido!!!"), vbInformation
         Exit Function
     Else
         If Not ValidaGrid Then
            Exit Function
         End If
    End If
End With




ValidaTransferenciaASerGravada = True
  
Exit Function
  
dkjskdjs:
  MsgBox Err.Description
End Function
Function DefineLocalDaGravacaoDosArquivos() As Boolean
On Error GoTo dskjskdj

Dim cCaminhoPreDefinido As String

cCaminhoPreDefinido = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("transferencia_pasta_padrao").Value), "", Form1.lojaAtual.Recordset.Fields("transferencia_pasta_padrao").Value)
If Len(Trim(cCaminhoPreDefinido)) = 0 Then
    faznoInicio = 1
    cCaminhoOriginal = CurDir
    Caminho = ""
    SalvarArqMov.Show 1
    caminhodestino = Caminho
    Caminho = cCaminhoOriginal
Else
    If Left(Trim(cCaminhoPreDefinido), 1) = "." Then
       cCaminhoPreDefinido = CurDir & Mid(cCaminhoPreDefinido, 2)
    End If
    If Trim(Dir(cCaminhoPreDefinido, vbDirectory)) <> "" Then
        caminhodestino = cCaminhoPreDefinido
    End If
End If
If Len(Trim(caminhodestino)) = 0 Then
   MsgBox IIf(Trim(cCaminhoPreDefinido) <> "", "CAMINHO INVÁLIDO [" & cCaminhoPreDefinido & "]", "") & vbCrLf & "SELECIONE UM CAMINHO VALIDO!!!", vbInformation, "Falha na Transferencia"
   Exit Function
End If
     
DefineLocalDaGravacaoDosArquivos = True
     
Exit Function
dskjskdj:
MsgBox Err.Description

End Function
Function CompactarArquivosTransferencias(nNumeroTransferencia As Long, cLista As Variant, cCaminhoArquivos As String, cCaminhosDestino As String) As String
On Error GoTo kjdksjdk
Dim clListaArquivo As New Collection
Dim cNomeArquivo As String

For i = 0 To UBound(cLista)
    clListaArquivo.Add cLista(i)
Next

cNomeArquivo = Replace(cCaminhosDestino & "\" & "TRXE_" & nNumeroTransferencia & "_" & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".ZIP", "\\", "\")

If ZipArquivo(clListaArquivo, cNomeArquivo) Then
   
    CompactarArquivosTransferencias = cNomeArquivo

End If

Exit Function
kjdksjdk:
MsgBox Err.Description
End Function

Function GravarTransferencia(nTipoTrans As Integer, Optional bManterPendente As Boolean) As Boolean
On Error GoTo kdjskjdsk

If Not ValidaTransferenciaASerGravada() Then Exit Function

If MsgBox("CONFIRMA A TRANSFÊRENCIA ENTRE " & String(2, vbCrLf) & String(30, "=") & String(1, vbCrLf) & " ORIGEM ->> " & IIf(DCombo(5).enabled, DCombo(5).enabled, LOJAORIGEM) & "   " & vbCrLf & " DESTINO ->> " & DCombo(0) & vbCrLf & String(30, "=") & String(2, vbCrLf) & " DOS PRODUTOS ACIMA ESCOLHIDOS ?", vbYesNo + vbInformation, "Tranferência entre Loja " & IIf(bManterPendente, "[ MANTER PENDENTE ]", "")) = vbYes Then
   If Not bManterPendente Then
      If Not DefineLocalDaGravacaoDosArquivos() Then Exit Function
   End If
     'recicla o ado.grupo
     grupos.RecordSource = GerarQueryBaixa(txtFields(0))
     grupos.Refresh
        
     '15 - Saida por Transferencia
 
     Dim teTransEst As New TransferenciaEstoque
     teTransEst.Codigo = txtFields(0)
     teTransEst.Data = MaskEdBox1
     teTransEst.TABELAPRECO = tabelaPrecoAtiva
     teTransEst.LOJAORIGEM = CODIGOLOJADESTINO
     teTransEst.LojaDestino = CODIGOLOJA
     teTransEst.Responsavel = DCombo(3)
     teTransEst.Motorista = DCombo(1)
     teTransEst.Carro = DCombo(2)
     teTransEst.TipoTrans = nTipoTrans
     teTransEst.LocalEstoqueOrigem = IIf(txtCodigoLocalOrigem = "", 0, txtCodigoLocalOrigem)
     If Not TransferenciaEstoque_Controle(teTransEst, Data1.Recordset, teTransEst.LocalEstoqueOrigem, Val(CODIGOLOJA), bManterPendente) Then
        MsgBox cMensagemProcedimentoNaoConcluido, vbInformation, "Transferência não Concluida"
        Exit Function
     End If
     datPrimaryRs.Refresh
 
    '1- Inicio do bloco de Transferencia de Arquivos
    '2 - Efetuando copia dos arquivos para o Destino Selecionado
    
    If Not bManterPendente Then
        Dim cNomeArquivoTrxe As String
        cNomeArquivoTrxe = GerarArquivosTransf(True)
        If MsgBox("Deseja colocar o arquivo transferencia [" & teTransEst.Codigo & "] no TRANSMISSOR ONLINE?", vbQuestion + vbYesNo) = vbYes Then
            Dim nLojaDestino As Integer
            nLojaDestino = ddaoDinnamus.GerarResultSet("select codigoloja from filial where codigofilial=" & CODIGOLOJA).Fields("codigoloja").Value
            
            TransmitirArquivo teTransEst.Codigo, cNomeArquivoTrxe, nLojaDestino, Form1.lojaAtual.Recordset.Fields("codigo").Value, datPrimaryRs.Recordset.Fields("data").Value
        End If
        MsgBox "Arquivo de transferencia gerado em: " & vbCrLf & "[" & cNomeArquivoTrxe & "]", vbInformation
        
    End If
    
    ConsultaTransferencias
Else
   Exit Function
End If
       
GravarTransferencia = True

Exit Function
kdjskjdsk:
MsgBox Err.Description
 
End Function
Function TransmitirArquivo(nCodigoTransferencia As Long, cNomeArquivoTrxe As String, nLojaDestino As Integer, nLojaAtual As Integer, dDataEnvio As Date) As Boolean
On Error GoTo skdjksj

If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("transmissor").Value), False, Form1.lojaAtual.Recordset.Fields("transmissor").Value) Then
    If Len(Trim(cNomeArquivoTrxe)) > 0 Then
        If Not Transmissor_ColocarArquivoNaFila("TRANSFERENCIA", nCodigoTransferencia, cNomeArquivoTrxe, nLojaDestino, nLojaAtual, dDataEnvio) Then
           MsgBox "Não foi possível enviar o  Arquivo para o TRANSMISSOR ONLINE", vbExclamation
        Else
            MsgBox "O Arquivo foi enviado para o TRANSMISSOR ONLINE com sucesso", vbInformation
            TransmitirArquivo = True
        End If
    End If
Else
    MsgBox "O TRANSMISSOR não esta ativado no cadastro de Lojas", vbExclamation
End If
    
Exit Function

skdjksj:
MsgBox Err.Description
End Function

Private Function GerarArquivosTransf(Optional bColocarNaFila As Boolean) As String
On Error GoTo sdkjskj
Dim cNomeArquivos  As Variant
Dim cNomeArquivoCompactado As String
cNomeArquivos = GeracaoDosArquivosDaTransferencia(CDbl(txtFields(0)), , True)
    
CopiaDosArquivosDaTransferencia (cNomeArquivos)
    
              
'Verificando arquivos copiados
 'bRetornoVerificacao = VerificaArquivosNoDestino(cNomeArquivos)
    
'If Not bRetornoVerificacao(0) Or Len(Trim(bRetornoVerificacao(1))) = 0 Then
'  datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
 ' datPrimaryRs.Refresh
 ' data1.RecordSource = "select * from itensmovestoque where codigo=null"
 ' data1.Refresh
 ' 'FALHA NA COPIA DOS ARQUIVOS
 ' MsgBox "A transferência foi PROCESSADA COM SUCESSO!!!" & vbCrLf & vbCrLf & "*** ATENÇÃO *** " & vbCrLf & vbCrLf & "Porêm os arquivos gerados ESTÃO CORROMPIDOS." & Repli(vbCrLf, 3) & "Isso geralmente ocorre por falha no dispositivo <<Destino>> " & Repli(vbCrLf, 2) & UCase("Substitua o mesmo e Repita o procedimento.") & Repli(vbCrLf, 2) & "Favor RE-ENVIAR or arquivos !!!!", vbExclamation
 ' Me.enabled = True
 ' Exit Function
 '
'Else

    'cNomeArquivoMestreCRCTrans = bRetornoVerificacao(1)
    
    
    cNomeArquivoCompactado = CompactarArquivosTransferencias(CDbl(txtFields(0)), cNomeArquivos, Caminho, caminhodestino)

    'copia arquivo mestre crc
    'FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoMestreCRCTrans, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoMestreCRCTrans, "\\", "\")
    
    'exclui arquivos mestre
    'Kill Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoMestreCRCTrans, "\\", "\")

    'exclui arquivos de dados
    ExcluirArquivoDados (cNomeArquivos)
    
    'Kill Replace(caminhodestino & "\" & cNomeArquivoMestreCRCTrans, "\\", "\")
    
    ExcluirArquivoDados cNomeArquivos, caminhodestino
'End If

GerarArquivosTransf = cNomeArquivoCompactado
        
Exit Function
sdkjskj:
MsgBox Err.Description


End Function
Private Sub cmdUpdate_Click()

On Error GoTo UpdateErr

If Not cmdUpdate.enabled Then Exit Sub

Dim bRetornoGravarTransf As Boolean

Travar_Destravar_Componentes False
Dim CodigoTRansferencia As Double
CodigoTRansferencia = datPrimaryRs.Recordset.Fields("codigo").Value
bRetornoGravarTransf = GravarTransferencia(VerificarTipoTransfForm(), IIf(chkDeixarPendente.Value = 1, True, False))

If bRetornoGravarTransf Then
   If chkDeixarPendente.Value = 0 Then
      ImprimirComprovantesTransferencias CodigoTRansferencia
   End If
   LimparGrids
   Travar_Destravar_Componentes False
   
Else
   Travar_Destravar_Componentes True
   
   cmdUpdate.SetFocus
End If
     
Exit Sub
  
UpdateErr:
MsgBox Err.Description & "  cmdUpdate_Click"
Resume Next
End Sub
Function VerificarTipoTransfForm() As Integer
On Error GoTo sdjskjk

Dim nTipoTrans As Integer

If opTrx1(0).Value Then
    nTipoTrans = 0
ElseIf opTrx1(1).Value Then
       nTipoTrans = 1
ElseIf opTrx1(2).Value Then
       nTipoTrans = 2
ElseIf opTrx1(3).Value Then
       nTipoTrans = 3
End If

VerificarTipoTransfForm = nTipoTrans

Exit Function
sdjskjk:
MsgBox Err.Description
End Function
Function TransferenciaEstoque_Controle(teTransfEstoque As TransferenciaEstoque, rstItensTrans As ADODB.Recordset, nCodigoFilialOrigem As Integer, nCodigoFilialDestino As Integer, Optional bManterPendente As Boolean) As Boolean
On Error GoTo fkjdfkdjk

Dim bRetornoProcessamentoTransEstoque As Boolean

InicializaConexao "FILE NAME=cnxdinnamus.cnx"

bRetornoProcessamentoTransEstoque = ProcessaTransferenciaEstoque(teTransfEstoque, rstItensTrans, nCodigoFilialOrigem, nCodigoFilialDestino, bManterPendente)
                            
TerminaConexao Not bRetornoProcessamentoTransEstoque

TransferenciaEstoque_Controle = bRetornoProcessamentoTransEstoque

Exit Function
fkjdfkdjk:
MsgBox Err.Description

End Function
Function ProcessaTransferenciaEstoque(teTransfEstoque As TransferenciaEstoque, rstItemABaixa As ADODB.Recordset, nCodigoFilialOrigem As Integer, nCodigoFilialDestino As Integer, Optional bManterPendente As Boolean) As Boolean
On Error GoTo fkjdfkdjk

If Not VerificaMovimentacaoDeEstoqueParaTransferencia() Then
   MsgBox "A Movimentação destinada para a transferência de mercadoria" & vbCrLf & _
   " < < NÃO ESTÁ CORRETAMENTE CONFIGURADA > >" & vbCrLf & vbCrLf & _
   "O Correto é:  Código [15] - Descrição [Saida por Transferencia] - Tipo [S]" & vbCrLf & vbCrLf & _
   "O Correto é:  Código [16] - Descrição [Entrada por Transferencia] - Tipo [E]" & vbCrLf & vbCrLf & _
   cMensagemProcedimentoNaoConcluido, vbInformation, "Problemas com Transferência"
        
   Exit Function
End If
        
If Not ConfirmaTransferencia(teTransfEstoque, bManterPendente) Then Exit Function

If Not bManterPendente Then
    If teTransfEstoque.TipoTrans = 0 Or teTransfEstoque.TipoTrans = 2 Then
       If Not BaixaEstoque("", rstItemABaixa, teTransfEstoque.Codigo, 15, "Saida por Transferencia", "S", teTransfEstoque.LOJAORIGEM, True, , , IIf(nCodigoFilialOrigem = 0, 0, nCodigoFilialOrigem), False, True) Then Exit Function
    End If
    
    If teTransfEstoque.TipoTrans = 0 Or teTransfEstoque.TipoTrans = 1 Then
        If IIf(IsNull(Form1.lojaAtual.Recordset.Fields("multifilial_local").Value), False, Form1.lojaAtual.Recordset.Fields("multifilial_local").Value) Then
           If Not BaixaEstoque("", rstItemABaixa, teTransfEstoque.Codigo, 16, "Entrada por Transferencia", "E", teTransfEstoque.LOJAORIGEM, True, , , nCodigoFilialDestino) Then Exit Function
        End If
    End If
End If


ProcessaTransferenciaEstoque = True


Exit Function
fkjdfkdjk:
MsgBox Err.Description

End Function

Sub ImprimirComprovante()
On Error GoTo sdjkhsjdhs
            
            
            If MsgBox("Confirma a impressão do Comprovante de Transferência ?", vbYesNo + vbInformation, "Impressão do Comprovante") = vbYes Then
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
            End If

Exit Sub
sdjkhsjdhs:
MsgBox Err.Description
Resume Next


End Sub
Function ExcluirArquivoDados(vrListaArquivos As Variant, Optional cCaminho As String)

On Error GoTo sdkjskdjsk

 'Excluindo arquivos de dados da transferencia
 If Len(Trim(cCaminho)) = 0 Then
    cCaminho = Caminho
 End If
 
 For i = 0 To UBound(vrListaArquivos)
    If Len(Trim(vrListaArquivos(i))) > 0 Then
     Kill Replace(cCaminho & IIf(Len(Trim(cCaminho)) > 3, "\", "") & vrListaArquivos(i), "\\", "\")
    End If
 Next
 
 
 

Exit Function
sdkjskdjsk:
MsgBox Err.Description
Resume Next


End Function

Function CopiaDosArquivosDaTransferencia(vrListaArquivos As Variant)
On Error GoTo DKFJDKFJK

If IsEmpty(vrListaArquivos) Then Exit Function

 
For i = 0 To UBound(vrListaArquivos)
    If Len(Trim(vrListaArquivos(i))) > 0 Then
       FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & vrListaArquivos(i), "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & vrListaArquivos(i), "\\", "\")
       
    End If
Next
    
Exit Function
DKFJDKFJK:
MsgBox Err.Description
 


End Function

Public Function GeracaoDosArquivosDaTransferencia(nNumeroTransferencia As Long, Optional bNaoGerarArquivoDadosTrans As Boolean, Optional bMultiFilial As Boolean) As Variant
On Error GoTo sdkjsdksjk
  If Not bNaoGerarArquivoDadosTrans Then
    cNomeArquivoDadosTransferidos = GerarArquivo_De_DadosTransferidos()
  Else
     cNomeArquivoDadosTransferidos = ""
  End If
  'If cNomeArquivoDadosTransferidos = "" Then Exit Function
  cNomeArquivoProduto = GerarArquivoDeProdutos(nNumeroTransferencia)
  cNomeArquivoGrade = GerarArquivo_De_Grade_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoGrupo = GerarArquivo_De_Grupo_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoSubGrupo = GerarArquivo_De_SubGrupo_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoTABGrade = GerarArquivo_De_TabelaGrade_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoItensGrade = GerarArquivo_De_ItensTabGrade_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoCORES = GerarArquivo_De_Cores_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoFabricante = GerarArquivo_De_Fabricantes_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoForneceProduto = GerarArquivo_De_ForneceProduto_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoFornecedores = GerarArquivo_De_Fornecedores_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoLoja = GerarArquivo_De_Lojas_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoTabelaDePrecos = GerarArquivo_De_TabelaDePreco_ItensTransferidos(nNumeroTransferencia)
  cNomeArquivoItensTabelaDePrecos = GerarArquivo_De_ItensTabelaDePreco_ItensTransferidos(nNumeroTransferencia)
  'cNomeArquivoItensTabelaDePrecos = GerarArquivo_De_ItensTabelaDePreco_ItensTransferidos(nNumeroTransferencia)
  
  'If bMultiFilial Then
     
     cNomeArquivoEstoqueFilial = GerarArquivo_De_EstoqueFilial_ItensTransferidos(nNumeroTransferencia)
     cNomeArquivoFilial = GerarArquivo_De_Filial_ItensTransferidos(nNumeroTransferencia)
  'End If
  cNomeArquivos = Array(cNomeArquivoDadosTransferidos, _
                                cNomeArquivoProduto, _
                                cNomeArquivoGrade, _
                                cNomeArquivoGrupo, _
                                cNomeArquivoSubGrupo, _
                                cNomeArquivoTABGrade, _
                                cNomeArquivoItensGrade, _
                                cNomeArquivoCORES, _
                                cNomeArquivoFabricante, _
                                cNomeArquivoForneceProduto, _
                                cNomeArquivoFornecedores, _
                                cNomeArquivoTabelaDePrecos, _
                                cNomeArquivoItensTabelaDePrecos, _
                                cNomeArquivoLoja, _
                                cNomeArquivoFilial, _
                                cNomeArquivoEstoqueFilial)
       
 'Efetuando copia dos arquivos para o Destino Selecionado
 
 'If nTemProdutoNovo = 1 Then
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoProduto, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoProduto, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrade, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoGrade, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrupo, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoGrupo, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoSubGrupo, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoSubGrupo, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoCORES, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoCORES, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoTABGrade, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoTABGrade, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoItensGrade, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoItensGrade, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoFabricante, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoFabricante, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoForneceProduto, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoForneceProduto, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoFornecedores, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoFornecedores, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoTabelaDePrecos, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoTabelaDePrecos, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoItensTabelaDePrecos, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoItensTabelaDePrecos, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoLoja, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoLoja, "\\", "\")
    'If bMultiFilial Then
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoEstoqueFilial, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoEstoqueFilial, "\\", "\")
    FileCopy Replace(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoFilial, "\\", "\"), Replace(caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & cNomeArquivoFilial, "\\", "\")
   ' End If
 'End If
 GeracaoDosArquivosDaTransferencia = cNomeArquivos
 Exit Function
sdkjsdksjk:
 MsgBox Err.Description

 
 
 
 
End Function
Private Sub limparCampos()
      datPrimaryRs.RecordSource = "select * from dadosmoviestoque where codigo=null"
      datPrimaryRs.Refresh
      Data1.RecordSource = "select * from itensmovestoque where codigo=null"
      Data1.Refresh
       For i = 0 To DCombo.Count - 1
          DCombo(i) = ""
      Next

End Sub
Function VerSeProdutoExisteNaLojaDestino()
On Error GoTo djkdfjk


With Data1.Recordset
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  
                  
                  produtos.RecordSource = "select * from cadproduto where codigo=" & !codigopai & " and loja=" & Val(CODIGOLOJA)
                  produtos.Refresh
                  'If produtos.Recordset.RecordCount = 0 Then
                     nRet = CopiarProdutoLojaDestino(Data1.Recordset!codigopai, Form1.lojaAtual.Recordset!Codigo, Val(CODIGOLOJA))
                     nTemProdutoNovo = 1
                  'Else
                     'nRet = VerSeHouveModificacaoes(data1.Recordset!codigopai, Form1.lojaAtual.Recordset!codigo, Int(CODIGOLOJA))
                  'End If
                  .MoveNext
        Wend
        
     End If
End With


Exit Function
djkdfjk:
MsgBox Err.Description & " - VerSeProdutoExisteNaLojaDestino"
Resume Next


End Function
Function VerificaArquivosNoDestino(ByVal aNomeArquivos As Variant, Optional nNumeroTransferencia As Long) As Variant
On Error GoTo sdkjsdkdjsk

'aNomeArquivos possui 13 (onze) nomes de arquivos
Dim cNomeArquivos As String
Dim rstRecordSetDestino As ADODB.Recordset
Dim rstRecordSetOriginal As ADODB.Recordset
Dim cConteudoArquivo As String
Dim cCRCArquivos As String
Dim cNomeArquivoCRC  As String

arquivos.Clear
arquivos.Visible = True
Frame3.Visible = True
Frame3.enabled = False


For i = 0 To UBound(aNomeArquivos)
    If Len(Trim(aNomeArquivos(i))) > 0 Then
        Debug.Print aNomeArquivos(i)
        cNomeArquivos = caminhodestino & IIf(Len(Trim(caminhodestino)) > 3, "\", "") & aNomeArquivos(i)
        cConteudoArquivo = LerArquivo(cNomeArquivos)
        nPos = Rat(cNomeArquivos, "\")
        cNomeArquivoAtual = Mid(cNomeArquivos, nPos + 1, Len(cNomeArquivos) - nPos + 1)
        'nRet = mensagem_tef("O Arquivo << " & cNomeArquivoAtual & " >> esta sendo analizado. Aguarde...", 1, "S")
         Set rstRecordSetOriginal = RetornoRecordSetOriginal(cNomeArquivos, nNumeroTransferencia)
         Set rstRecordSetDestino = XML_Para_Recordset(cConteudoArquivo) ' Recordset Obtido do arquivo gravado no destino
         arquivos.AddItem (cNomeArquivoAtual)
         cCRCArquivos = cCRCArquivos & cNomeArquivoAtual & "=" & CRC_DinnamuS(cConteudoArquivo, True) & vbCrLf
         arquivos.Selected(arquivos.ListCount - 1) = True
         
         DoEvents
        If rstRecordSetOriginal.RecordCount > 0 Then
           rstRecordSetOriginal.MoveFirst
           rstRecordSetDestino.MoveFirst
           
          ' If rstRecordSetOriginal.RecordCount <> rstRecordSetDestino.RecordCount Then
          '
           '
           '     Frame3.Visible = False
           '     VerificaArquivosNoDestino = Array(False, "")
           '     Exit Function
           '
           'End If
           While Not rstRecordSetOriginal.EOF
               For j = 0 To rstRecordSetOriginal.Fields.Count - 1
                   If rstRecordSetOriginal.Fields(j).Type <> 205 Then 'Campo Foto
                      If Replace(Replace(IIf(IsNull(rstRecordSetOriginal.Fields(j)), "", rstRecordSetOriginal.Fields(j)), Chr(10), ""), Chr(13), "") <> Replace(Replace(IIf(IsNull(rstRecordSetDestino.Fields(j)), "", rstRecordSetDestino.Fields(j)), Chr(10), ""), Chr(13), "") Then
                         Frame3.Visible = False
                         VerificaArquivosNoDestino = Array(False, "")
                         Exit Function
                      End If
                    End If
               Next
               rstRecordSetDestino.MoveNext
               rstRecordSetOriginal.MoveNext
            Wend
        End If
    End If
    
    
Next
cNomeArquivoCRC = MestreCRC(cCRCArquivos)
Frame3.Visible = False
VerificaArquivosNoDestino = Array(True, cNomeArquivoCRC)

Exit Function

sdkjsdkdjsk:
MsgBox Err.Description
Frame3.Visible = False
Resume Next
VerificaArquivosNoDestino = Array(False, "")

End Function
Function MestreCRC(cCRC As String) As String
On Error GoTo djskdjsk

cNomeArquivo = "MESTRE_CRC" & txtFields(0).text & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"

cCRCMestre = CRC_DinnamuS(cCRC, True)



cCRC = "MESTRE_CRC=" & cCRCMestre & vbCrLf & cCRC


bRetGrav = GravaArquivoComConteudo(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivo, cCRC)
MestreCRC = cNomeArquivo

'verifica o conteudo do arquivo mestre crc
cConteudoArquivoMestre = LerArquivo(Caminho & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivo)

aArquivosTransf = Split(cConteudoArquivoMestre, Chr(10) + Chr(13))
cCRCMestre = ""
cConteudoASerTestado = ""
For i = 0 To UBound(aArquivosTransf) - 1
    If i = 0 Then
       cCRCMestre = aArquivosTransf(i)
    Else
       cConteudoASerTestado = cConteudoASerTestado & aArquivosTransf(i) & vbCrLf
    End If
Next

aCRCMestre = Split(cCRCMestre, "=")
If aCRCMestre(1) <> CRC_DinnamuS(cConteudoASerTestado, True) Then
   'MsgBox "O arquivo mestre esta corrompido . A transferencia não foi processada!", vbExclamation
   MestreCRC = ""
Else
   MestreCRC = cNomeArquivo
End If




Exit Function
djskdjsk:
MsgBox Err.Description
Resume Next
End Function
Function RetornoRecordSetOriginal(cNomeArquivo As String, Optional nNumeroTransferencia As Long) As ADODB.Recordset
On Error GoTo jdkfjdkj
Dim cQuery As String
Dim rstTMp As ADODB.Recordset
Dim nNumeroTransferenciaQuery As Long
nNumeroTransferenciaQuery = IIf(nNumeroTransferencia = 0, txtFields(0), nNumeroTransferencia)

If cNomeArquivo Like "*\CORES*.DIN" Then
   cQuery = GerarQueryCores(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\DADOSTRANS*.DIN" Then
       cQuery = GerarQueryDadosTransf(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\FABRICANTE*.DIN" Then
       cQuery = GerarQueryFabricantes(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\FORNECEDORES*.DIN" Then
       cQuery = GerarQueryFornecedores(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\FORNECEPRODUTOS*.DIN" Then
       cQuery = GerarQueryForneceProduto(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\ITENSGRADE*.DIN" Then
        cQuery = GerarQueryGrade(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\GRUPO*.DIN" Then
       cQuery = GerarQueryGrupo(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\TABGRADE*.DIN" Then
       cQuery = GerarQueryItensTabGrade(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\SUBGRUPO*.DIN" Then
       cQuery = GerarQuerySubGrupo(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\GRADE*.DIN" Then
       cQuery = GerarQueryTabelaGrade(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\PRODUTO*.DIN" Then
       cQuery = GerarQueryProdutos(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\TABELADEPRECO*.DIN" Then
       cQuery = GerarQueryTabelaDePreco()
ElseIf cNomeArquivo Like "*\ITENSTABELADEPRECO*.DIN" Then
       cQuery = GerarQueryItensTabelaDePreco(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\FILIAL*.DIN" Then
       cQuery = GerarQueryFilial()
ElseIf cNomeArquivo Like "*\ESTOQUEFILIAL*.DIN" Then
       cQuery = GerarQueryTabelaEstoqueFilial(nNumeroTransferenciaQuery)
ElseIf cNomeArquivo Like "*\LOJA*.DIN" Then
       cQuery = GerarQueryLoja()
       
End If

   itensgrade2.RecordSource = cQuery
   itensgrade2.Refresh
   Set RetornoRecordSetOriginal = itensgrade2.Recordset




Exit Function
jdkfjdkj:
MsgBox Err.Description
Resume Next

End Function
Private Sub cmdClose_Click()
If MsgBox(UCase("Confirma a saida da tela de Transferencia ?"), vbYesNo + vbInformation, "Transferencia") = vbYes Then
  Unload Me
End If
End Sub

Private Sub MaskEdBox1_GotFocus()
MaskEdBox1.BackColor = &H80000018
'Me.KeyPreview = True
On Error GoTo KFJKDJK
   If datPrimaryRs.Recordset.RecordCount > 0 Then
            If datPrimaryRs.Recordset!feito = "N" Then
            MaskEdBox1.Mask = "99/99/99 99:99:99"
            MaskEdBox1.SelStart = 0
            MaskEdBox1.SelLength = Len(MaskEdBox1)
            Else
               MsgBox "Movimentação confirmada não pode ser modificada"
               cmdUpdate.SetFocus
            End If
    End If
Exit Sub
KFJKDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub MaskEdBox1_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                    cmdDelete_Click
            ElseIf KeyCode = vbKeyF5 Then
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub

 

Private Sub MaskEdBox1_LostFocus()
    MaskEdBox1.BackColor = &H80000005
    MaskEdBox1.Mask = ""
    If Not IsDate(MaskEdBox1) Then
        MaskEdBox1 = date & " " & Time
    End If
    
End Sub

Private Sub Text1_Change()
On Error GoTo DFKJDFJKD

itenstransconsulta.RecordSource = "SELECT * FROM ITENSMOVTRANF WHERE CODIGO=" & Val(Text1)


Exit Sub
DFKJDFJKD:
MsgBox Err.Description
Resume Next
End Sub



 

Private Sub SSTab1_DblClick()

End Sub


Private Sub opTrx1_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo dfkjdk

If KeyAscii = 13 Then
    If DCombo(0).enabled Then
       DCombo(5).SetFocus
    Else
       MaskEdBox1.SetFocus
    End If
End If

Exit Sub
dfkjdk:
MsgBox Err.Description

End Sub

Private Sub tabelaPrecoAtiva_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    dbgrid1.SetFocus
    SendKeys "{HOME}" + "{right}" + "{LEFT}"
End If
End Sub


 
Private Sub txtCodigoLocalOrigem_Click()
DCombo(5).BoundText = txtCodigoLocalOrigem
End Sub

Private Sub txtFields_Change(Index As Integer)
        On Error GoTo eoeork
            If Index = 0 Then
               If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
                  Data1.RecordSource = "select * from ItensMovTrans where codigo=" & datPrimaryRs.Recordset!Codigo
                  Data1.Refresh
                  DCombo(0) = ""
               Else
                  Data1.RecordSource = "select * from ItensMovTrans where codigo=0"
                  Data1.Refresh
               End If
            End If
            Exit Sub
eoeork:
            MsgBox Err.Description
            
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
Me.KeyPreview = True
txtFields(Index).BackColor = &H80000018
            
            If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
            If datPrimaryRs.Recordset!feito = "S" Then
                MsgBox "Movimentação feita não pode ser modificada"
                cmdUpdate.SetFocus
            End If
            End If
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
                   
            ElseIf KeyCode = vbKeyF6 Then
                   cmdReenviar_Click
            ElseIf KeyCode = vbKeyF7 Then
                    Command4_Click
            ElseIf KeyCode = vbKeyF7 Then
                   Command3_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
            End Sub

 

Private Sub txtFields_LostFocus(Index As Integer)
txtFields(Index).BackColor = &H80000005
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



Function ImprimeComprovanteMovimentacao(nCopias As Variant) As Integer
 On Error GoTo eorjkrj
         
         
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!Nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
          
         'printer.Port=
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
          
        
         Printer.Print cNomeEmpresaAtiva
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cEndeEmpresaAtiva & " - Fone: " & cFoneEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Codigo Nº " & txtFields(0) & "    " & MaskEdBox1
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Movimentação  " & Trim(txtFields(2)) & " - " & dbcombo1
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Ref.  Descrição      Qt.     Preco         Total"
                       ' 123456 12345678901234567890  9999 9999.99 99999.99
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Data1.Recordset.MoveFirst
         nTotalItens = 0
         
         While Not Data1.Recordset.EOF
               
               
               
               
               Printer.CurrentX = 1
                
                  Printer.Print Left(Data1.Recordset!descricao, 37)
               
               
               Printer.CurrentY = Printer.CurrentY + 10
               
               Printer.CurrentX = 1
               
               nLinhaAtual = Printer.CurrentY
                  Printer.Print Data1.Recordset!ref
               
                              
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 3500
               Printer.Print Data1.Recordset!Quantidade
               
               nTotalItens = nTotalItens + Data1.Recordset!Quantidade
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 4500
               Printer.Print Format(Data1.Recordset!Preco, "#,###.00")
               
               Printer.CurrentY = nLinhaAtual
               Printer.CurrentX = 5500
               Printer.Print Format(Data1.Recordset!Total, "#,###.00")
               
               Data1.Recordset.MoveNext
               Printer.CurrentY = Printer.CurrentY + 10
         Wend
         Printer.CurrentY = Printer.CurrentY + 10
         
         
         Printer.Print "------------------------------------------------"
         
         
         Printer.CurrentY = Printer.CurrentY + 10
         
         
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
         
         Resume Next
         
End Function

Function GerarQueryDadosTransf(nCodigoTransf) As String
On Error GoTo skdjsjdksj

GerarQueryDadosTransf = "SELECT    *  " & _
                     " FROM DadosTransf where codigo=" & nCodigoTransf




Exit Function
skdjsjdksj:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryProdutos(nCodigoTransf) As String
On Error GoTo skdjsjdksj

GerarQueryProdutos = "SELECT     cadproduto.* From cadproduto " & _
                       "WHERE     (chaveunica IN " & _
                       "(SELECT DISTINCT itensgradeproduto.codigo " & _
                       "FROM          itensmovtrans INNER JOIN " & _
                       "itensgradeproduto ON itensgradeproduto.chaveunica = itensmovtrans.codprod " & _
                       "WHERE      itensmovtrans.codigo = " & nCodigoTransf & ")) order by cadproduto.codigo"




Exit Function
skdjsjdksj:
MsgBox Err.Description
Resume Next
End Function
Function GerarArquivoDeProdutos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'"select distinct cadproduto.* from cadproduto inner join itensgradeproduto on cadproduto.chaveunica=itensgradeproduto.codigo where itensgradeproduto.chaveunica in( select itensmovtrans.codprod from itensmovtrans where codigo=" & txtFields(0) & ")"

produtos.RecordSource = GerarQueryProdutos(nNumeroTransferencia)
produtos.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(produtos.Recordset)

'Novo Processo de Geral Padrao XML - Produtos

nProduto = FreeFile

cNomeArquivoProduto = "PRODUTO" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"

bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoProduto, cConteudoArquivo)

GerarArquivoDeProdutos = cNomeArquivoProduto


Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryGrupo(nCodigoTranf) As String
On Error GoTo dfkjdkfdjk


GerarQueryGrupo = "SELECT DISTINCT grupo.CHAVEUNICA, grupo.Codigo, grupo.Descricao,grupo.loja " & _
"   FROM         cadproduto INNER JOIN " & _
"itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
"grupo ON cadproduto.loja = grupo.loja AND cadproduto.grupo = grupo.Codigo " & _
"WHERE     (itensgradeproduto.chaveunica IN " & _
"    (SELECT     ItensMovTrans.codprod " & _
" FROM          DadosTransf INNER JOIN " & _
" ItensMovTrans ON DadosTransf.codigo = ItensMovTrans.codigo " & _
"WHERE      (DadosTransf.codigo =" & nCodigoTranf & "))) order by grupo.Codigo"



Exit Function
dfkjdkfdjk:
MsgBox Err.Description
Resume Next
End Function

Function GerarArquivo_De_Grupo_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String


grupos.RecordSource = GerarQueryGrupo(nNumeroTransferencia)
grupos.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(grupos.Recordset)

'Novo Processo de Geral Padrao XML - Grupo

cNomeArquivoGrupo = "GRUPO" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"

bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrupo, cConteudoArquivo)

GerarArquivo_De_Grupo_ItensTransferidos = cNomeArquivoGrupo

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryItensTabGrade(nCodigoTranf) As String
On Error GoTo dfjdkjfdkj

GerarQueryItensTabGrade = "SELECT DISTINCT itenstabgrade.* " & _
                      "FROM         cadproduto INNER JOIN " & _
                      "itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                      "grade ON cadproduto.loja = grade.loja AND cadproduto.codgrade = grade.codigo INNER JOIN " & _
                      "itenstabgrade ON grade.chaveunica = itenstabgrade.codigo " & _
                      "WHERE     (itensgradeproduto.chaveunica IN (SELECT DISTINCT codprod " & _
                      "From ItensMovTrans WHERE      codigo = " & nCodigoTranf & "))"


Exit Function
dfjdkjfdkj:
MsgBox Err.Description
Resume Next

End Function

Function GerarArquivo_De_ItensTabGrade_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

ItensGrade.RecordSource = GerarQueryItensTabGrade(nNumeroTransferencia)
ItensGrade.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(ItensGrade.Recordset)

'Novo Processo de Geral Padrao XML - itens tabela grade

cNomeArquivoItensGrade = "TABGRADE" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
     
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoItensGrade, cConteudoArquivo)

GerarArquivo_De_ItensTabGrade_ItensTransferidos = cNomeArquivoItensGrade


Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryFabricantes(nCodigoTransf) As String
On Error GoTo dfjdkfjkd

GerarQueryFabricantes = "SELECT DISTINCT fabricante.LOJA, fabricante.codigo, fabricante.nome " & _
                        "FROM         cadproduto INNER JOIN " & _
                        "fabricante ON cadproduto.loja = fabricante.loja AND cadproduto.FABRICANTE = fabricante.codigo INNER JOIN " & _
                        "itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                        "ItensMovTrans ON itensgradeproduto.chaveunica = ItensMovTrans.codprod AND ItensMovTrans.codigo = " & nCodigoTransf & " order by fabricante.codigo"




Exit Function
dfjdkfjkd:
MsgBox Err.Description
Resume Next
End Function

Function GerarArquivo_De_Fabricantes_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = GerarQueryFabricantes(nNumeroTransferencia)
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - Fabricantes

cNomeArquivoFabricante = "FABRICANTES" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoFabricante, cConteudoArquivo)
GerarArquivo_De_Fabricantes_ItensTransferidos = cNomeArquivoFabricante
Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryForneceProduto(nCodigoTransf) As String
On Error GoTo dkfjdfkdjk


GerarQueryForneceProduto = " SELECT DISTINCT forneceproduto.* " & _
                     " FROM         cadproduto INNER JOIN " & _
                     " itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                     " ItensMovTrans ON itensgradeproduto.chaveunica = ItensMovTrans.codprod AND ItensMovTrans.codigo = " & nCodigoTransf & " INNER JOIN " & _
                     " forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo AND NOT (forneceproduto.codigoforn IS NULL) order by forneceproduto.codigo"


Exit Function
dkfjdfkdjk:
MsgBox Err.Description
Resume Next

End Function

Function GerarArquivo_De_ForneceProduto_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = " SELECT DISTINCT forneceproduto.* " & _
                     " FROM         cadproduto INNER JOIN " & _
                     " itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                     " ItensMovTrans ON itensgradeproduto.chaveunica = ItensMovTrans.codprod AND ItensMovTrans.codigo = " & nNumeroTransferencia & " INNER JOIN " & _
                     " forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo AND NOT (forneceproduto.codigoforn IS NULL) order by forneceproduto.codigo"
                     
cores.Refresh
cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - Fornecedores do Produto

cNomeArquivoForneceProduto = "FORNECEPRODUTOS" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"

bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoForneceProduto, cConteudoArquivo)

GerarArquivo_De_ForneceProduto_ItensTransferidos = cNomeArquivoForneceProduto

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function

Function GerarQueryCores(nCodigoTranf) As String
On Error GoTo kdjskdjsk


GerarQueryCores = "SELECT DISTINCT cores.* " & _
                     "FROM         cadproduto INNER JOIN " & _
                     "itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                     "cores ON itensgradeproduto.codicorprod = cores.codigo AND cadproduto.loja = cores.loja INNER JOIN " & _
                     "ItensMovTrans ON itensgradeproduto.chaveunica = ItensMovTrans.codprod AND ItensMovTrans.codigo = " & nCodigoTranf & " order by cores.codigo"



Exit Function

kdjskdjsk:
MsgBox Err.Description
Resume Next

End Function



Function GerarArquivo_De_Cores_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String


cores.RecordSource = GerarQueryCores(nNumeroTransferencia)
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)


'Novo Processo de Geral Padrao XML - Cores

cNomeArquivoCORES = "CORES" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoCORES, cConteudoArquivo)

GerarArquivo_De_Cores_ItensTransferidos = cNomeArquivoCORES

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarQuerySubGrupo(nCodigoTrans) As String
On Error GoTo DKFJDKJ

GerarQuerySubGrupo = "SELECT DISTINCT SUBGRUPO.*" & _
" FROM         cadproduto INNER JOIN " & _
                      "itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                      "grupo ON cadproduto.loja = grupo.loja AND cadproduto.grupo = grupo.Codigo INNER JOIN " & _
                      "subgrupo ON cadproduto.idsubgrupo = subgrupo.chaveunica AND grupo.chaveunica = subgrupo.codgrupo " & _
"WHERE     (itensgradeproduto.chaveunica IN " & _
"(SELECT     ItensMovTrans.codprod FROM          DadosTransf INNER JOIN " & _
"ItensMovTrans ON DadosTransf.codigo = ItensMovTrans.codigo " & _
"WHERE      (DadosTransf.codigo = " & nCodigoTrans & "))) order by subgrupo.codigo"



Exit Function
DKFJDKJ:
MsgBox Err.Description
Resume Next
End Function

Function GerarArquivo_De_SubGrupo_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

subGrO.RecordSource = GerarQuerySubGrupo(nNumeroTransferencia)
subGrO.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(subGrO.Recordset)

'Novo Processo de Geral Padrao XML - subGrupo

cNomeArquivoSubGrupo = "SUBGRUPO" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
        
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoSubGrupo, cConteudoArquivo)

GerarArquivo_De_SubGrupo_ItensTransferidos = cNomeArquivoSubGrupo


Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function

Function GerarQueryTabelaGrade(nCodigoTrans) As String
On Error GoTo sdkjskj

GerarQueryTabelaGrade = "SELECT DISTINCT grade.* " & _
                      "FROM         cadproduto INNER JOIN " & _
                      "itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                      "grade ON cadproduto.loja = grade.loja AND cadproduto.codgrade = grade.codigo " & _
                      "WHERE     (itensgradeproduto.chaveunica IN " & _
                      "(SELECT DISTINCT codprod From ItensMovTrans " & _
                      "WHERE      codigo = " & nCodigoTrans & ")) order by grade.codigo"


Exit Function
sdkjskj:
MsgBox Err.Description
Resume Next
End Function

Function GerarQueryTabelaEstoqueFilial(nCodigoTrans) As String
On Error GoTo sdkjskj

GerarQueryTabelaEstoqueFilial = "SELECT DISTINCT EstoqueFilial.* " & _
                      "FROM         EstoqueFilial INNER JOIN " & _
                      "itensgradeproduto ON EstoqueFilial.CodigoProduto = itensgradeproduto.chaveunica " & _
                      "WHERE     (itensgradeproduto.chaveunica IN " & _
                      "(SELECT DISTINCT codprod From ItensMovTrans " & _
                      "WHERE      codigo = " & nCodigoTrans & "))"


Exit Function
sdkjskj:
MsgBox Err.Description
Resume Next
End Function


Function GerarArquivo_De_TabelaGrade_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

grade.RecordSource = GerarQueryTabelaGrade(nNumeroTransferencia)
grade.Refresh


cConteudoArquivo = Recordset_Para_XML_Via_DOM(grade.Recordset)

'Novo Processo de Geral Padrao XML - grade
cNomeArquivoGrade = "GRADE" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
    
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoGrade, cConteudoArquivo)

GerarArquivo_De_TabelaGrade_ItensTransferidos = cNomeArquivoGrade

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function

Function GerarQueryGrade(nCodigoTransf) As String
On Error GoTo sdjskdjsk

GerarQueryGrade = "select itensgradeproduto.* ,itensmovtrans.quantidade  from itensgradeproduto inner join itensmovtrans on itensmovtrans.codprod=itensgradeproduto.chaveunica  where itensmovtrans.codigo=" & nCodigoTransf & " order by itensgradeproduto.chaveunica"

Exit Function
sdjskdjsk:
MsgBox Err.Description
Resume Next
End Function
Public Function GerarQueryBaixa(nCodigoTransf) As String
On Error GoTo sdjskdjsk

GerarQueryBaixa = "select  itensmovtrans.codprod,itensmovtrans.quantidade  from itensmovtrans where itensmovtrans.codigo=" & nCodigoTransf

Exit Function
sdjskdjsk:
MsgBox Err.Description
Resume Next
End Function



Function GerarArquivo_De_Grade_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

gradeprodutos.RecordSource = GerarQueryGrade(nNumeroTransferencia)
gradeprodutos.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(gradeprodutos.Recordset)

'Novo Processo de Geral Padrao XML - Grade

cNomeArquivoTABGrade = "ITENSGRADE" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"

nRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoTABGrade, cConteudoArquivo)

GerarArquivo_De_Grade_ItensTransferidos = cNomeArquivoTABGrade
Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryLoja() As String
On Error GoTo skdjskj

GerarQueryLoja = "select CODIGO,NOME from Lojas"



Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryFilial() As String
On Error GoTo skdjskj

GerarQueryFilial = "select *  from Filial where CodigoLoja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, datPrimaryRs.ConnectionString) & ")"



Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function

Function GerarQueryTabelaDePreco() As String
On Error GoTo skdjskj

GerarQueryTabelaDePreco = "select * from TabelaDePreco where loja=" & Form1.lojaAtual.Recordset!Codigo



Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function
Function GerarQueryItensTabelaDePreco(nCodigoTransf)
On Error GoTo skdjskj

GerarQueryItensTabelaDePreco = "SELECT  DISTINCT   Itenstabelapreco.* " & _
                         "FROM         Tabeladepreco INNER JOIN " & _
                         "Itenstabelapreco ON Tabeladepreco.chaveunica = Itenstabelapreco.Codigo INNER JOIN " & _
                         "ItensMovTrans ON Itenstabelapreco.Codigoproduto = ItensMovTrans.codprod where itensmovtrans.codigo=" & nCodigoTransf & " AND TABELADEPRECO.LOJA=" & Form1.lojaAtual.Recordset!Codigo



Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function

Function GerarQueryFornecedores(nCodigoTransf)
On Error GoTo skdjskj

GerarQueryFornecedores = "SELECT DISTINCT Fornecedores.* FROM         cadproduto INNER JOIN " & _
                     "itensgradeproduto ON cadproduto.chaveunica = itensgradeproduto.codigo INNER JOIN " & _
                     "ItensMovTrans ON itensgradeproduto.chaveunica = ItensMovTrans.codprod AND ItensMovTrans.codigo = " & nCodigoTransf & " INNER JOIN " & _
                     "forneceproduto ON cadproduto.chaveunica = forneceproduto.codigo AND NOT (forneceproduto.codigoforn IS NULL) INNER JOIN " & _
                     "Fornecedores ON forneceproduto.codigoforn = Fornecedores.idunico  order by fornecedores.codigo"



Exit Function
skdjskj:
MsgBox Err.Description
Resume Next
End Function

Function GerarArquivo_De_ItensTabelaDePreco_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = GerarQueryItensTabelaDePreco(nNumeroTransferencia)
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - itens tabela de preco

cNomeArquivoItensTabelaDePreco = "ITENSTABELADEPRECO" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoItensTabelaDePreco, cConteudoArquivo)
  
GerarArquivo_De_ItensTabelaDePreco_ItensTransferidos = cNomeArquivoItensTabelaDePreco

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarArquivo_De_EstoqueFilial_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = GerarQueryTabelaEstoqueFilial(nNumeroTransferencia)
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - itens tabela de preco

cNomeArquivoEstoqueFilial = "ESTOQUEFILIAL" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoEstoqueFilial, cConteudoArquivo)
  
GerarArquivo_De_EstoqueFilial_ItensTransferidos = cNomeArquivoEstoqueFilial

Exit Function
dkjdkfjdk:
MsgBox Err.Description

End Function

Function GerarArquivo_De_TabelaDePreco_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = GerarQueryTabelaDePreco()
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - tabela de preco

cNomeArquivoTabelaDePreco = "TABELADEPRECO" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoTabelaDePreco, cConteudoArquivo)
  
GerarArquivo_De_TabelaDePreco_ItensTransferidos = cNomeArquivoTabelaDePreco

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function

Function GerarArquivo_De_Lojas_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = GerarQueryLoja()
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - LOJAS

cNomeArquivoLoja = "LOJAS" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoLoja, cConteudoArquivo)
  
GerarArquivo_De_Lojas_ItensTransferidos = cNomeArquivoLoja

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function
Function GerarArquivo_De_Filial_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String
Dim cNomeArquivoFilial As String
'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = GerarQueryFilial()
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - LOJAS

cNomeArquivoFilial = "FILIAL" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoFilial, cConteudoArquivo)
  
GerarArquivo_De_Filial_ItensTransferidos = cNomeArquivoFilial

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function


Function GerarArquivo_De_Fornecedores_ItensTransferidos(nNumeroTransferencia As Long) As String
On Error GoTo dkjdkfjdk

Dim cConteudoArquivo As String

'ado cores Reciclado
cStringCores = cores.RecordSource

cores.RecordSource = GerarQueryFornecedores(nNumeroTransferencia)
cores.Refresh

cConteudoArquivo = Recordset_Para_XML_Via_DOM(cores.Recordset)

'Restaura o ado cores
cores.RecordSource = cStringCores
cores.Refresh

'Novo Processo de Geral Padrao XML - Fornecedores

cNomeArquivoFornecedores = "FORNECEDORES" & nNumeroTransferencia & Format(Day(date), "00") & Format(Month(date), "00") & Year(date) & ".DIN"
 
bRetGrav = GravaArquivoComConteudo(Trim(Caminho) & IIf(Len(Trim(Caminho)) > 3, "\", "") & cNomeArquivoFornecedores, cConteudoArquivo)
  
GerarArquivo_De_Fornecedores_ItensTransferidos = cNomeArquivoFornecedores

Exit Function
dkjdkfjdk:
MsgBox Err.Description
Resume Next
End Function





Function CopiarProdutoLojaDestino(nCodigoProduto As Integer, nLojaOrigem As Integer, nLojaDestino As Integer)
On Error GoTo dndfkjd
 
     
      
        
        
    itensproduto.Refresh
    produtos.RecordSource = "select * from cadproduto where codigo=" & nCodigoProduto & " and loja=" & nLojaOrigem
    produtos.Refresh
    
    
    nChaveOrigem = produtos.Recordset!CHAVEUNICA
    With produtos.Recordset
             xCodProduto = nCodigoProduto
             DoEvents
             xcodigo = !Codigo
             xnome = !Nome
             xminino = !minimo
             xcomissaoadicional = !ComissaoAdicional
             xmargemdelucro = !margemdelucro
             xdatacad = date
             xcodgrade = !CODGRADE
             xunidade = !Unidade
             xgrupo = !Grupo
             xsubgrupo = !subgrupo
             xultimopreco = !ultimopreco
             xtributacao = ![tributaçãoicms]
             xcodaliquota = IIf(IsNull(!Percentualdeicms) = True, "17", !Percentualdeicms)
             xCor = !COR
             xgrade = !grade
             xdetautpreco = !dataultpreco
              
             produtos.RecordSource = "select * from cadproduto where codigo=" & xcodigo & " and loja=" & nLojaDestino
             produtos.Refresh
             
             
             With produtos.Recordset
                  
                  If produtos.Recordset.RecordCount = 0 Then
                     .AddNew
                  End If
                  
                  !Codigo = xcodigo
                  !Loja = nLojaDestino
                  !Nome = xnome
                  !minimo = xminino
                  !ComissaoAdicional = xcomissaoadicional
                  !margemdelucro = xmargemdelucro
                  !DATACAD = xdatacad
                  If Not IsNull(xcodgrade) Then
                     !CODGRADE = xcodgrade
                     If Len(Trim(xcodgrade)) > 0 Then
                        nRet = VerSeExisteGrade(xcodgrade, nLojaDestino, nLojaOrigem)
                     End If
                  End If
                  !grade = xgrade
                  !COR = xCor
                  !Unidade = xunidade
                  !Grupo = xgrupo
                  If Not IsNull(xgrupo) Then
                     nRet = VerSeExisteGrupo(xgrupo, nLojaDestino, nLojaOrigem)
                  End If
                  If Not IsNull(xsubgrupo) Then
                     xidsubgrupo = VerSeExisteSubGrupo(xsubgrupo, xgrupo, nLojaDestino, nLojaOrigem)
                  Else
                     xidsubgrupo = Null
                  End If
                  
                  !subgrupo = Trim(xsubgrupo)
                  !idsubgrupo = Trim(xidsubgrupo)
                  !ultimopreco = Trim(xultimopreco)
                  ![tributaçãoicms] = Trim(xtributacao)
                  !Percentualdeicms = Trim(xcodaliquota)
                  !dataultpreco = Trim(xdetautpreco)
                  !feito = 1
                  .Update
            End With
            'geracao antiga
            'Write #nProduto, PRODUTOS.Recordset!CHAVEUNICA & " ; " & PRODUTOS.Recordset!Codigo & " ; " & nLojaDestino & " ; " & PRODUTOS.Recordset!Nome & " ; " & xminimo & " ; " & xcomissaoadicional & " ; " & xmargemdelucro & " ; " & xdatacad & " ; " & xgrade & " ; " & xCor & " ; " & xunidade & " ; " & xgrupo & " ; " & xsubgrupo & " ; " & xultimopreco & " ; " & xtributacao & " ; " & xcodaliquota & " ; " & xdetautpreco
            ' copiando grade
            gradeprodutos.RecordSource = "select * from itensgradeproduto where codigo=" & nChaveOrigem
            gradeprodutos.Refresh
            With gradeprodutos.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                              
                              
                              cTamProd = gradeprodutos.Recordset!Tamanho
                              cCodCorProd = gradeprodutos.Recordset!codicorprod
                              cCorProd = gradeprodutos.Recordset!COR
                              nPrecoCompra = gradeprodutos.Recordset!precocompra
                              nPrecoVenda = gradeprodutos.Recordset!precovenda
                              cCodBarraInt = gradeprodutos.Recordset!codbarraint
                              cCodBarraForn = gradeprodutos.Recordset!codbarraforn
                              cReferencia = gradeprodutos.Recordset!Referencia
                              nChaveUnicaOrigem = gradeprodutos.Recordset!CHAVEUNICA
                              
                              itensproduto.RecordSource = "select * from itensgradeproduto where chavelojaorigem=" & nChaveUnicaOrigem & " and loja=" & nLojaDestino
                              itensproduto.Refresh
                              
                              With itensproduto.Recordset
                                   If itensproduto.Recordset.RecordCount = 0 Then
                                      .AddNew
                                   End If
                                   !Codigo = produtos.Recordset!CHAVEUNICA
                                   !codicorprod = cCodCorProd
                                   If Not IsNull(!codicorprod) Then
                                      nRet = VerSeExisteCor(!codicorprod, nLojaDestino, nLojaOrigem)
                                   End If
                                   !COR = cCorProd
                                   !Tamanho = cTamProd
                                   !Loja = nLojaDestino
                                   !precocompra = nPrecoCompra
                                   !precovenda = nPrecoVenda
                                   !estoqueinicial = 0
                                   !codbarraint = cCodBarraInt
                                   !codbarraforn = cCodBarraForn
                                   !Referencia = cReferencia
                                   !chavelojaorigem = nChaveUnicaOrigem
                                   !jafeito = "S"
                                   .Update
                                    
                                   itenstabpreco.Refresh
                                   tabelaativa.Refresh

                                   With tabelaativa.Recordset
                                   
                                        .MoveFirst
                                        With itenstabpreco.Recordset
                                            .AddNew
                                            !Codigo = tabelaativa.Recordset!CHAVEUNICA
                                            !codigoproduto = itensproduto.Recordset!CHAVEUNICA
                                            !precovenda = Data1.Recordset!Preco
                                            .Update
                                        End With
                                    End With
                                   
                                   
                              End With
                              'Write #nItensGrade, PRODUTOS.Recordset!CHAVEUNICA & " ; " & !codicorprod & " ; " & !COR & " ; " & !Tamanho & " ; " & data1.Recordset!Preco & " ; " & !precocompra & " ; " & !codbarraint & " ; " & !codbarraforn & " ; " & !Referencia & " ; " & !CHAVEUNICA
                              .MoveNext
                              Wend
                          End If
                          
                   End With
                                      
                   
End With
         
  

  
  


Exit Function
dndfkjd:
MsgBox Err.Description & " - CopiarProdutoLojaDestino"
Resume Next
End Function



Function VerSeExisteGrupo(ByVal cGrupo As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer)
        On Error GoTo sdjkdjk
        
        
        grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' and loja=" & nLojaDestino
        grupos.Refresh
        If grupos.Recordset.RecordCount = 0 Then
           grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' and loja=" & nLojaOrigem
           grupos.Refresh
           If grupos.Recordset.RecordCount > 0 Then
           With grupos.Recordset
                cDescricaoGrupo = !descricao
                .AddNew
                !Codigo = cGrupo
                !descricao = cDescricaoGrupo
                !Loja = nLojaDestino
                .Update
           End With
           End If
           'Write #nGrupo, cGrupo & " ; " & nLojaDestino & " ; " & cDescricaoGrupo
           
        End If
        
                
        
        Exit Function
sdjkdjk:
        MsgBox Err.Description & "-VerSeExisteGrupo"
        Resume Next
End Function


Function VerSeExisteSubGrupo(ByVal cSubGrupo As String, ByVal cGrupo As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer) As Integer
        On Error GoTo sdjkdjk
        Dim nChavePrimaria As Integer
        nChavePrimaria = 0
       
        
        grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' And Loja = " & nLojaDestino
        grupos.Refresh
        
        If grupos.Recordset.RecordCount > 0 Then
           nCodChaveGrupoO = grupos.Recordset!CHAVEUNICA
        Else
           Exit Function
        End If
        subGrO.RecordSource = "select * from subgrupo where codigo='" & Trim(cSubGrupo) & "' and codgrupo=" & nCodChaveGrupoO & " and loja=" & nLojaDestino
        subGrO.Refresh
        If subGrO.Recordset.RecordCount = 0 Then
           
           grupos.RecordSource = "select * from grupo where codigo='" & Trim(cGrupo) & "' And Loja = " & nLojaOrigem
           grupos.Refresh
           If grupos.Recordset.RecordCount > 0 Then
              nCodChaveGrupo = grupos.Recordset!CHAVEUNICA
           Else
              Exit Function
           End If
           subGrO.RecordSource = "select * from subgrupo where codigo='" & Trim(cSubGrupo) & "' and codgrupo=" & nCodChaveGrupo & " and loja=" & nLojaOrigem
           subGrO.Refresh
           If subGrO.Recordset.RecordCount > 0 Then
              cDescricaoSubGrupo = subGrO.Recordset!descricao
           With subGrO.Recordset
               
                .AddNew
                !Codigo = cSubGrupo
                !CODGRUPO = nCodChaveGrupoO
                !descricao = cDescricaoSubGrupo
                !Loja = nLojaDestino
                .Update
                nChavePrimaria = !CHAVEUNICA
           End With
           VerSeExisteSubGrupo = nChavePrimaria
           'Write #nSubgrupo, cGrupo & " ; " & cSubGrupo & " ; " & cDescricaoSubGrupo
           
           End If
              

           
        End If
        
                
        
        Exit Function
sdjkdjk:
        MsgBox Err.Description & " VerSeExisteSubGrupo"
        Resume Next
End Function


Function VerSeExisteGrade(ByVal cGrade As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer)
        On Error GoTo sdjkdjk
        
        
        grade.RecordSource = "select * from grade where codigo='" & Trim(cGrade) & "' and loja=" & nLojaDestino
        grade.Refresh
        If grade.Recordset.RecordCount = 0 Then
           grade.RecordSource = "select * from grade where codigo='" & Trim(cGrade) & "' and loja=" & nLojaOrigem
           grade.Refresh
           If grade.Recordset.RecordCount > 0 Then
           With grade.Recordset
                nCodigo = !Codigo
                cDescricaoGrade = !descricao
                .AddNew
                !Codigo = nCodigo
                !descricao = cDescricaoGrade
                !Loja = nLojaDestino
                .Update
                nChaveUnicaDestino = !CHAVEUNICA
           End With
           End If
            
           'Write #nGrade, cGrade & " ; " & nLojaDestino & " ; " & cDescricaoGrade
            
           
           grade.RecordSource = "select * from grade where codigo='" & Trim(cGrade) & "' and loja=" & nLojaOrigem
           grade.Refresh
           itensgrade2.Refresh
           If grade.Recordset.RecordCount > 0 Then
              ItensGrade.RecordSource = "select * from itenstabgrade where codigo=" & grade.Recordset!CHAVEUNICA
              ItensGrade.Refresh
              
              With ItensGrade.Recordset
                   If .RecordCount > 0 Then
                      
                      .MoveFirst
                      While Not .EOF
                                cSequencia = !sequencia
                                cTamanho = !Tamanho
                                With itensgrade2.Recordset
                                      .AddNew
                                      !Codigo = nChaveUnicaDestino
                                      !sequencia = cSequenciacadp
                                      !Tamanho = cTamanho
                                      !feito = "S"
                                      
                                      
                                       
                                      .Update
                                      'Write #nTabGrade, cGrade & " ; " & cSequencia & " ; " & cTamanho
                                       
                                      
                                      
                                End With
                                
                                .MoveNext
                      Wend
                   End If
              End With
           End If
           
           
           
           
        End If
        
                
        
        Exit Function
sdjkdjk:
        MsgBox Err.Description & " VerSeExisteGrade"
        Resume Next
        
End Function



Function VerSeExisteCor(ByVal cCor As String, ByVal nLojaDestino As Integer, ByVal nLojaOrigem As Integer)
On Error GoTo jdfjkdf

        If cCor = "" Then
           Exit Function
        End If
        cores.RecordSource = "select * from CORES where codigo=" & IIf(Len(Trim(cCor)) > 0, Trim(cCor), 0) & " And Loja = " & nLojaDestino
        cores.Refresh
        
        If cores.Recordset.RecordCount > 0 Then
           Exit Function
        End If

        With cores.Recordset
             If .RecordCount > 0 Then
                .MoveFirst
                cNomeCor = !descricao
                .AddNew
                !Codigo = cCor
                !descricao = cNomeCor
                !Loja = nLojaDestino
                .Update
               ' Write #nCores, !Codigo & " ; " & nLojaDestino & " ; " & !descricao
             End If
        End With
        








Exit Function
jdfjkdf:
MsgBox Err.Description & " VerSeExisteCor"
Resume Next
End Function

Sub teste()

Dim teste As ADODB.Recordset
Set conexao = New ADODB.Recordset

Set teste = New ADODB.Recordset



End Sub


'area de mensagens
Function Mensagens(nIdNumeroMensagem As Integer) As String
On Error GoTo smdsjdkj


Dim clMensagens As New Collection

clMensagens.Add ("O PRODUTO ESCOLHIDO" & String(2, vbCrLf) & "NÃO POSSUI ALIQUOTA DE ICMS CADASTRADA" & vbCrLf & String("=", 30))

Mensagens = clMensagens.Item(nIdNumeroMensagem)

Exit Function
smdsjdkj:
MsgBox Err.Description
Resume Next


End Function

Sub Travar_Destravar_Componentes(bSituacao As Boolean)
On Error Resume Next

Frame6.enabled = bSituacao
Frame1.enabled = bSituacao
Frame2.enabled = bSituacao
'Frame4.enabled = bSituacao
frameOpTipoTransf.enabled = bSituacao

End Sub

Function Inicializa_UI() As Boolean
On Error GoTo kdskjkd

If Not Inicializa_UI_ComboEstoqueOrigem() Then Exit Function

If Not Inicializa_UI_ComboEstoqueDestino() Then Exit Function

If Not Inicializa_UI_ComboBuscaPorLocal() Then Exit Function

Inicializa_UI = True

Exit Function

kdskjkd:
MsgBox Err.Description

End Function

Function Inicializa_UI_ComboEstoqueOrigem(Optional nLocalEstoqueEscolhido As Integer) As Boolean
On Error GoTo dkjsjdks

If VerificarTabelaFilial(ddaoDinnamus) Then
   DCombo(5).BoundColumn = "CodigoFilial"
   DCombo(5).ListField = "NomeFilial"
   Set DCombo(5).RowSource = ddaoDinnamus.GerarResultSet("select codigofilial,nomefilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & IIf(nLocalEstoqueEscolhido > 0, " and CodigoFilial <>" & nLocalEstoqueEscolhido, ""))
   DCombo(5).enabled = True
Else
   DCombo(5).enabled = False
End If
Inicializa_UI_ComboEstoqueOrigem = True

Exit Function
dkjsjdks:
MsgBox Err.Description
End Function

Function Inicializa_UI_ComboEstoqueDestino(Optional nLocalEstoqueEscolhido As Integer) As Boolean
On Error GoTo dkjsjdks

DCombo(0).BoundColumn = "CodigoFilial"
DCombo(0).ListField = "NomeFilial"

If VerificarTabelaFilial(ddaoDinnamus) Then
    Set DCombo(0).RowSource = ddaoDinnamus.GerarResultSet("select codigofilial,nomefilial from filial where codigoloja IN(" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, ddaoDinnamus.GetObjetoConexao.ConnectionString) & ") " & IIf(nLocalEstoqueEscolhido > 0, " and CodigoFilial <>" & nLocalEstoqueEscolhido, ""))
Else
    Set DCombo(0).RowSource = ddaoDinnamus.GerarResultSet("select Codigo codigofilial,Nome nomefilial from Lojas where Codigo <>" & nLocalEstoqueEscolhido)
End If

Inicializa_UI_ComboEstoqueDestino = True

Exit Function
dkjsjdks:
MsgBox Err.Description
End Function



Function Inicializa_UI_ComboBuscaPorLocal() As Boolean
On Error GoTo dkjsjdks

DCombo(4).BoundColumn = "CodigoFilial"
DCombo(4).ListField = "NomeFilial"
'If VerificarTabelaFilial(dDaoDinnamus) Then
'    Set DCombo(4).RowSource = dDaoDinnamus.GerarResultSet("select codigofilial,nomefilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo)
'Else
    Set DCombo(4).RowSource = ddaoDinnamus.GerarResultSet("select Codigo codigofilial,isnull(nomefantasia,'') +' - '  + Nome nomefilial from Lojas ")
'End If

Inicializa_UI_ComboBuscaPorLocal = True

Exit Function
dkjsjdks:
MsgBox Err.Description
End Function



Function LimparGrids() As Boolean
On Error GoTo skjdksj

datPrimaryRs.RecordSource = "select * from dadostransf where codigo=null"
datPrimaryRs.Refresh
Data1.RecordSource = "select * from ItensMovtrans where codigo=null"
Data1.Refresh
LimparGrids = True
        
Exit Function
skjdksj:
MsgBox Err.Description
End Function
