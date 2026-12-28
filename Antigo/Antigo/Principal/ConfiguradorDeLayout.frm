VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form ConfiguradorLayOut 
   Caption         =   "Configurador de LayOut"
   ClientHeight    =   7620
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12630
   LinkTopic       =   "Form4"
   ScaleHeight     =   7620
   ScaleWidth      =   12630
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   4140
      TabIndex        =   7
      Top             =   6645
      Width           =   2325
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Gravar LayOut"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   795
      Left            =   7125
      TabIndex        =   6
      Top             =   6645
      Width           =   2325
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6045
      Left            =   45
      TabIndex        =   0
      Top             =   165
      Width           =   12435
      _ExtentX        =   21934
      _ExtentY        =   10663
      _Version        =   393216
      TabHeight       =   520
      TabCaption(0)   =   "Módulo de Venda"
      TabPicture(0)   =   "ConfiguradorDeLayout.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Estoque"
      TabPicture(1)   =   "ConfiguradorDeLayout.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label1"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Financeiro"
      TabPicture(2)   =   "ConfiguradorDeLayout.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Label2"
      Tab(2).ControlCount=   1
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "LayOut dos Grid's"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5115
         Left            =   195
         TabIndex        =   3
         Top             =   675
         Width           =   12075
         Begin TabDlg.SSTab SSTab2 
            Height          =   3930
            Left            =   210
            TabIndex        =   4
            Top             =   555
            Width           =   11655
            _ExtentX        =   20558
            _ExtentY        =   6932
            _Version        =   393216
            Tab             =   1
            TabHeight       =   520
            BackColor       =   16777215
            TabCaption(0)   =   "Cotação"
            TabPicture(0)   =   "ConfiguradorDeLayout.frx":0054
            Tab(0).ControlEnabled=   0   'False
            Tab(0).Control(0)=   "Label3"
            Tab(0).Control(1)=   "Label4"
            Tab(0).Control(2)=   "Label5"
            Tab(0).Control(3)=   "dbgrid1"
            Tab(0).Control(4)=   "lstCamposOcultosCotacao"
            Tab(0).Control(5)=   "lstCamposVisiveisCotacao"
            Tab(0).Control(6)=   "cmdRight"
            Tab(0).Control(7)=   "Command1"
            Tab(0).Control(8)=   "Command2"
            Tab(0).Control(9)=   "Command3"
            Tab(0).ControlCount=   10
            TabCaption(1)   =   "Orçamento"
            TabPicture(1)   =   "ConfiguradorDeLayout.frx":0070
            Tab(1).ControlEnabled=   -1  'True
            Tab(1).Control(0)=   "Label6"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).Control(1)=   "Label7"
            Tab(1).Control(1).Enabled=   0   'False
            Tab(1).Control(2)=   "Label8"
            Tab(1).Control(2).Enabled=   0   'False
            Tab(1).Control(3)=   "DataGrid1"
            Tab(1).Control(3).Enabled=   0   'False
            Tab(1).Control(4)=   "Command4"
            Tab(1).Control(4).Enabled=   0   'False
            Tab(1).Control(5)=   "Command5"
            Tab(1).Control(5).Enabled=   0   'False
            Tab(1).Control(6)=   "Command6"
            Tab(1).Control(6).Enabled=   0   'False
            Tab(1).Control(7)=   "Command7"
            Tab(1).Control(7).Enabled=   0   'False
            Tab(1).Control(8)=   "lstCamposVisiveisOrcamento"
            Tab(1).Control(8).Enabled=   0   'False
            Tab(1).Control(9)=   "lstCamposOcultosOrcamento"
            Tab(1).Control(9).Enabled=   0   'False
            Tab(1).ControlCount=   10
            TabCaption(2)   =   "Venda"
            TabPicture(2)   =   "ConfiguradorDeLayout.frx":008C
            Tab(2).ControlEnabled=   0   'False
            Tab(2).Control(0)=   "lstCamposOcultosVenda"
            Tab(2).Control(1)=   "lstCamposVisiveisVenda"
            Tab(2).Control(2)=   "Command11"
            Tab(2).Control(3)=   "Command10"
            Tab(2).Control(4)=   "Command9"
            Tab(2).Control(5)=   "Command8"
            Tab(2).Control(6)=   "DataGrid2"
            Tab(2).Control(7)=   "Label11"
            Tab(2).Control(8)=   "Label10"
            Tab(2).Control(9)=   "Label9"
            Tab(2).ControlCount=   10
            Begin VB.ListBox lstCamposOcultosVenda 
               Height          =   1620
               Left            =   -69765
               TabIndex        =   32
               Top             =   1965
               Width           =   1890
            End
            Begin VB.ListBox lstCamposVisiveisVenda 
               Height          =   1620
               Left            =   -72135
               TabIndex        =   31
               Top             =   1950
               Width           =   1890
            End
            Begin VB.CommandButton Command11 
               Caption         =   ">>"
               Height          =   345
               Left            =   -70185
               TabIndex        =   30
               Top             =   2250
               Width           =   375
            End
            Begin VB.CommandButton Command10 
               Caption         =   "<<"
               Height          =   345
               Left            =   -70185
               TabIndex        =   29
               Top             =   2745
               Width           =   375
            End
            Begin VB.CommandButton Command9 
               Caption         =   "Sobe"
               Height          =   345
               Left            =   -72840
               TabIndex        =   28
               Top             =   2265
               Visible         =   0   'False
               Width           =   645
            End
            Begin VB.CommandButton Command8 
               Caption         =   "Desce"
               Height          =   345
               Left            =   -72840
               TabIndex        =   27
               Top             =   2760
               Visible         =   0   'False
               Width           =   630
            End
            Begin VB.ListBox lstCamposOcultosOrcamento 
               Height          =   1620
               Left            =   5355
               TabIndex        =   22
               Top             =   1965
               Width           =   1890
            End
            Begin VB.ListBox lstCamposVisiveisOrcamento 
               Height          =   1620
               Left            =   2985
               TabIndex        =   21
               Top             =   1950
               Width           =   1890
            End
            Begin VB.CommandButton Command7 
               Caption         =   ">>"
               Height          =   345
               Left            =   4935
               TabIndex        =   20
               Top             =   2250
               Width           =   375
            End
            Begin VB.CommandButton Command6 
               Caption         =   "<<"
               Height          =   345
               Left            =   4935
               TabIndex        =   19
               Top             =   2745
               Width           =   375
            End
            Begin VB.CommandButton Command5 
               Caption         =   "Sobe"
               Height          =   345
               Left            =   2280
               TabIndex        =   18
               Top             =   2265
               Visible         =   0   'False
               Width           =   645
            End
            Begin VB.CommandButton Command4 
               Caption         =   "Desce"
               Height          =   345
               Left            =   2280
               TabIndex        =   17
               Top             =   2760
               Visible         =   0   'False
               Width           =   630
            End
            Begin VB.CommandButton Command3 
               Caption         =   "Desce"
               Height          =   345
               Left            =   -73035
               TabIndex        =   16
               Top             =   2685
               Visible         =   0   'False
               Width           =   630
            End
            Begin VB.CommandButton Command2 
               Caption         =   "Sobe"
               Height          =   345
               Left            =   -73035
               TabIndex        =   15
               Top             =   2190
               Visible         =   0   'False
               Width           =   645
            End
            Begin VB.CommandButton Command1 
               Caption         =   "<<"
               Height          =   345
               Left            =   -70380
               TabIndex        =   14
               Top             =   2670
               Width           =   375
            End
            Begin VB.CommandButton cmdRight 
               Caption         =   ">>"
               Height          =   345
               Left            =   -70380
               TabIndex        =   13
               Top             =   2175
               Width           =   375
            End
            Begin VB.ListBox lstCamposVisiveisCotacao 
               Height          =   1620
               Left            =   -72330
               TabIndex        =   11
               Top             =   1875
               Width           =   1890
            End
            Begin VB.ListBox lstCamposOcultosCotacao 
               Height          =   1620
               Left            =   -69960
               TabIndex        =   9
               Top             =   1890
               Width           =   1890
            End
            Begin MSDataGridLib.DataGrid dbgrid1 
               Bindings        =   "ConfiguradorDeLayout.frx":00A8
               Height          =   750
               Left            =   -74940
               TabIndex        =   5
               Top             =   780
               Width           =   11535
               _ExtentX        =   20346
               _ExtentY        =   1323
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
                  Caption         =   "Produto [Alt+P] ORDENA(*)"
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
                  Caption         =   "Qt.(*)"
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
                  Caption         =   "Preço(*)"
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
                  Caption         =   "Total(*)"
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
                     ColumnWidth     =   3915,213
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
                     ColumnWidth     =   884,976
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
            Begin MSDataGridLib.DataGrid DataGrid1 
               Bindings        =   "ConfiguradorDeLayout.frx":00BC
               Height          =   780
               Left            =   75
               TabIndex        =   23
               Top             =   810
               Width           =   11535
               _ExtentX        =   20346
               _ExtentY        =   1376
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
                  Caption         =   "Produto [Alt+P] ORDENA(*)"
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
                  Caption         =   "Qt.(*)"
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
                  Caption         =   "Preço(*)"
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
                  Caption         =   "Total(*)"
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
                     ColumnWidth     =   3915,213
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
                     ColumnWidth     =   884,976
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
            Begin MSDataGridLib.DataGrid DataGrid2 
               Bindings        =   "ConfiguradorDeLayout.frx":00D0
               Height          =   765
               Left            =   -74940
               TabIndex        =   33
               Top             =   780
               Width           =   11535
               _ExtentX        =   20346
               _ExtentY        =   1349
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
                  Caption         =   "Produto [Alt+P] ORDENA(*)"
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
                  Caption         =   "Qt.(*)"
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
                  Caption         =   "Preço(*)"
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
                  Caption         =   "Total(*)"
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
                     ColumnWidth     =   3915,213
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
                     ColumnWidth     =   884,976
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
            Begin VB.Label Label11 
               Caption         =   "(*) Campos Obrigatórios"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   -74835
               TabIndex        =   36
               Top             =   480
               Width           =   2085
            End
            Begin VB.Label Label10 
               Caption         =   "Campos Ocultos"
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
               Left            =   -69780
               TabIndex        =   35
               Top             =   1695
               Width           =   1815
            End
            Begin VB.Label Label9 
               Caption         =   "Campos Moveis"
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
               Left            =   -72150
               TabIndex        =   34
               Top             =   1680
               Width           =   1815
            End
            Begin VB.Label Label8 
               Caption         =   "(*) Campos Obrigatórios"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   180
               TabIndex        =   26
               Top             =   510
               Width           =   2085
            End
            Begin VB.Label Label7 
               Caption         =   "Campos Ocultos"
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
               Left            =   5355
               TabIndex        =   25
               Top             =   1710
               Width           =   1815
            End
            Begin VB.Label Label6 
               Caption         =   "Campos Moveis"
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
               Left            =   2970
               TabIndex        =   24
               Top             =   1680
               Width           =   1815
            End
            Begin VB.Label Label5 
               Caption         =   "Campos Moveis"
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
               Left            =   -72345
               TabIndex        =   12
               Top             =   1605
               Width           =   1815
            End
            Begin VB.Label Label4 
               Caption         =   "Campos Ocultos"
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
               Left            =   -69975
               TabIndex        =   10
               Top             =   1620
               Width           =   1815
            End
            Begin VB.Label Label3 
               Caption         =   "(*) Campos Obrigatórios"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   240
               Left            =   -74835
               TabIndex        =   8
               Top             =   480
               Width           =   2085
            End
         End
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Em desenvolvimento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   495
         Left            =   -72675
         TabIndex        =   2
         Top             =   2490
         Width           =   7125
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Em desenvolvimento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   495
         Left            =   -72345
         TabIndex        =   1
         Top             =   2580
         Width           =   7125
      End
   End
End
Attribute VB_Name = "ConfiguradorLayOut"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cStringConexao As String

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()

InicializaConexao Form1.lojaAtual.ConnectionString

If Not GravarConfiguracao(Form1.lojaAtual.Recordset!Codigo) Then
   TerminaConexao True
   MsgBox "Não foi possível gravar o LAYOUT", vbInformation
Else
   TerminaConexao
   MsgBox "LayOut Gravado com sucesso !!!", vbInformation
End If

End Sub
Function GravarConfiguracao(nCodigoLoja As Integer) As Boolean
On Error GoTo dfdjfkdj

If Not GravaConfiguracaoGrid(nCodigoLoja) Then
   Exit Function
End If

GravarConfiguracao = True

Exit Function
dfdjfkdj:
MsgBox Err.Description


End Function
Function GravaConfiguracaoGrid(nCodigoLoja As Integer) As Boolean
On Error GoTo sdsjdksj

Dim clListaCodigoLayOut As New Collection

Set clListaCodigoLayOut = IniciaLizaEstruturaGrid_CodigoLayOut_SQL(1)
For i = 0 To DBGRID1.Columns.Count - 1
    If Not GravaConfiguracaoGrid_SQL(clListaCodigoLayOut(1), DBGRID1.Columns(i).DataField, DBGRID1.Columns(i).Width, DBGRID1.Columns(i).Visible) Then
       Exit Function
    End If
Next

For i = 0 To DataGrid1.Columns.Count - 1
    If Not GravaConfiguracaoGrid_SQL(clListaCodigoLayOut(2), DataGrid1.Columns(i).DataField, DataGrid1.Columns(i).Width, DataGrid1.Columns(i).Visible) Then
       Exit Function
    End If
Next

For i = 0 To DataGrid2.Columns.Count - 1
    If Not GravaConfiguracaoGrid_SQL(clListaCodigoLayOut(3), DataGrid2.Columns(i).DataField, DataGrid2.Columns(i).Width, DataGrid2.Columns(i).Visible) Then
       Exit Function
    End If
Next


GravaConfiguracaoGrid = True

Exit Function
sdsjdksj:
MsgBox Err.Description

End Function
Function GravaConfiguracaoGrid_SQL(nIDLayOut As Integer, cNomeCampo As String, nTamanhoColuna As Currency, bVisivel As Boolean) As Boolean
On Error GoTo djskjdsk

Dim cStringSQL As String

cStringSQL = "update ConfiguradorLayout_Detail_Grid SET TAMANHOCOLUNA=" & Replace(CStr(nTamanhoColuna), ",", ".") & ",visivel=" & IIf(bVisivel, 1, 0) & " where NomeCampo='" & cNomeCampo & "' and idlayout=" & nIDLayOut

cnConexaoUniversal.Execute cStringSQL


GravaConfiguracaoGrid_SQL = True

Exit Function
djskjdsk:
MsgBox Err.Description


End Function
Private Sub cmdRight_Click()
If lstCamposVisiveisCotacao.ListIndex > -1 Then
    If OcultarColunaCotacao(lstCamposVisiveisCotacao.List(lstCamposVisiveisCotacao.ListIndex)) Then
       lstCamposVisiveisCotacao.RemoveItem lstCamposVisiveisCotacao.ListIndex
    End If
End If
End Sub

Function ExibirColunaCotacao(cNomeColuna As String) As Boolean
On Error GoTo sdkjsdksk
'dbgrid1.Columns.Item(cNomeColuna).Visible = True
For i = 0 To DBGRID1.Columns.Count - 1
   If DBGRID1.Columns(i).Caption = cNomeColuna Then
        
       DBGRID1.Columns(i).Visible = True
        
       
   End If
Next
 

lstCamposOcultosCotacao.RemoveItem lstCamposOcultosCotacao.ListIndex

lstCamposVisiveisCotacao.AddItem cNomeColuna



ExibirColunaCotacao = True

Exit Function
sdkjsdksk:
MsgBox Err.Description

End Function
Function ExibirColunaOrcamento(cNomeColuna As String) As Boolean
On Error GoTo sdkjsdksk
 
For i = 0 To DataGrid1.Columns.Count - 1
   If DataGrid1.Columns(i).Caption = cNomeColuna Then
       DataGrid1.Columns(i).Visible = True
   End If
Next
 
lstCamposOcultosOrcamento.RemoveItem lstCamposOcultosOrcamento.ListIndex

lstCamposVisiveisOrcamento.AddItem cNomeColuna

ExibirColunaOrcamento = True

Exit Function
sdkjsdksk:
MsgBox Err.Description

End Function
Function ExibirColunaVenda(cNomeColuna As String) As Boolean
On Error GoTo sdkjsdksk
 
For i = 0 To DataGrid2.Columns.Count - 1
   If DataGrid2.Columns(i).Caption = cNomeColuna Then
       DataGrid2.Columns(i).Visible = True
   End If
Next
 
lstCamposOcultosVenda.RemoveItem lstCamposOcultosVenda.ListIndex

lstCamposVisiveisVenda.AddItem cNomeColuna

ExibirColunaVenda = True

Exit Function
sdkjsdksk:
MsgBox Err.Description

End Function


Function OcultarColunaCotacao(cNomeColuna As String) As Boolean
On Error GoTo djdfkjdk

DBGRID1.Columns.Item(cNomeColuna).Visible = False

lstCamposOcultosCotacao.AddItem cNomeColuna

OcultarColunaCotacao = True

Exit Function
djdfkjdk:
MsgBox Err.Description

End Function
Function OcultarColunaVenda(cNomeColuna As String) As Boolean
On Error GoTo djdfkjdk

DataGrid2.Columns.Item(cNomeColuna).Visible = False

lstCamposOcultosVenda.AddItem cNomeColuna

OcultarColunaVenda = True

Exit Function
djdfkjdk:
MsgBox Err.Description

End Function

Function OcultarColunaOrcamento(cNomeColuna As String) As Boolean
On Error GoTo djdfkjdk

DataGrid1.Columns.Item(cNomeColuna).Visible = False

lstCamposOcultosOrcamento.AddItem cNomeColuna

OcultarColunaOrcamento = True

Exit Function
djdfkjdk:
MsgBox Err.Description

End Function
Private Sub Command1_Click()
If lstCamposOcultosCotacao.ListIndex > -1 Then
    If Not ExibirColunaCotacao(lstCamposOcultosCotacao.List(lstCamposOcultosCotacao.ListIndex)) Then
       MsgBox "Não foi possivel exibir a coluna"
    End If
End If
End Sub

Private Sub Command10_Click()
If lstCamposOcultosVenda.ListIndex > -1 Then
    If Not ExibirColunaVenda(lstCamposOcultosVenda.List(lstCamposOcultosVenda.ListIndex)) Then
       MsgBox "Não foi possivel exibir a coluna"
    End If
End If

End Sub

Private Sub Command11_Click()
If lstCamposVisiveisVenda.ListIndex > -1 Then
    If OcultarColunaVenda(lstCamposVisiveisVenda.List(lstCamposVisiveisVenda.ListIndex)) Then
       lstCamposVisiveisVenda.RemoveItem lstCamposVisiveisVenda.ListIndex
    End If
End If
End Sub

Private Sub Command2_Click()
On Error Resume Next

If lstCamposVisiveisCotacao.ListIndex > 0 Then
   nPos = lstCamposVisiveisCotacao.ListIndex
   cCampo = lstCamposVisiveisCotacao.List(lstCamposVisiveisCotacao.ListIndex)
   lstCamposVisiveisCotacao.AddItem cCampo, lstCamposVisiveisCotacao.ListIndex - 1
   lstCamposVisiveisCotacao.RemoveItem lstCamposVisiveisCotacao.ListIndex
   lstCamposVisiveisCotacao.ListIndex = nPos - 1
End If
  
  
End Sub

Private Sub Command3_Click()

    If lstCamposVisiveisCotacao.ListIndex < lstCamposVisiveisCotacao.ListCount - 1 Then
   nPos = lstCamposVisiveisCotacao.ListIndex + 1
   cCampo = lstCamposVisiveisCotacao.List(nPos)
   lstCamposVisiveisCotacao.AddItem cCampo, nPos - 1
   lstCamposVisiveisCotacao.RemoveItem nPos + 1
   lstCamposVisiveisCotacao.ListIndex = nPos
End If

End Sub

Private Sub Command6_Click()
If lstCamposOcultosOrcamento.ListIndex > -1 Then
    If Not ExibirColunaOrcamento(lstCamposOcultosOrcamento.List(lstCamposOcultosOrcamento.ListIndex)) Then
       MsgBox "Não foi possivel exibir a coluna"
    End If
End If
End Sub

Private Sub Command7_Click()
If lstCamposVisiveisOrcamento.ListIndex > -1 Then
    If OcultarColunaOrcamento(lstCamposVisiveisOrcamento.List(lstCamposVisiveisOrcamento.ListIndex)) Then
       lstCamposVisiveisOrcamento.RemoveItem lstCamposVisiveisOrcamento.ListIndex
    End If
End If

End Sub

Private Sub Form_Activate()
ConfiguradoLayOut_Dinnamus (Form1.lojaAtual.Recordset!Codigo)
End Sub

Private Sub Form_Load()
        cStringConexao = Form1.lojaAtual.ConnectionString
End Sub
Function ConfiguradoLayOut_Dinnamus(nCodigoLoja As Integer) As Boolean
On Error GoTo dkjsjkdsk

Dim bRetornoInicializaConfigurador As Boolean

If Not InicializaConexao(cStringConexao) Then
   MsgBox cMensagemServidorBancoSemComunicacao, vbInformation, "Contate o Suporte DTI"
   Exit Function
End If

bRetornoInicializaConfigurador = Configurador_LayOut(nCodigoLoja)

TerminaConexao Not bRetornoInicializaConfigurador

ConfiguradoLayOut_Dinnamus = bRetornoInicializaConfigurador

Exit Function
dkjsjkdsk:

End Function
Function Configurador_LayOut(nCodigoLoja As Integer) As Boolean
On Error GoTo dkfjdk
If Not Configurador_LayOut_VerificaLayOutInicial_SQL(nCodigoLoja) Then
   If Not InserirLayInicialVendaGrid_SQL(nCodigoLoja) Then
      MsgBox "Não foi possivel INICIAR o LAYOUT INICIAL do CONFIGURADOR(Venda/Grids)" & vbCrLf & cMensagemContateOSuporte, vbInformation
      Exit Function
   End If
End If

If Not VerificarEstruturasGrid_SQL(nCodigoLoja) Then
    If Not IniciaLizaEstruturaGrid(nCodigoLoja) Then
        MsgBox "Não foi possivel INICIAR ESTRUTURA DO GRID (Venda/Grids)" & vbCrLf & cMensagemContateOSuporte, vbInformation
        Exit Function
    End If
  
End If

If Not CarregarLayOutVenda_Grid(nCodigoLoja) Then
  MsgBox "Não foi possivel CARREGAR ESTRUTURA DO GRID (Venda/Grids)" & vbCrLf & cMensagemContateOSuporte, vbInformation
  Exit Function
End If

Configurador_LayOut = True

Exit Function
dkfjdk:
MsgBox Err.Description

End Function
Function Configurador_LayOut_VerificaLayOutInicial_SQL(nCodigoLoja As Integer) As Boolean
On Error GoTo dfkhdjfhd



If cnConexaoUniversal.Execute("select 1 from ConfiguradorLayout_Header where loja=" & nCodigoLoja & " and Modulo=1 and Componente=1").RecordCount = 0 Then
    Configurador_LayOut_VerificaLayOutInicial_SQL = False
Else
    Configurador_LayOut_VerificaLayOutInicial_SQL = True
End If

Exit Function
dfkhdjfhd:
MsgBox Err.Description

End Function

Function CarregarLayOutVenda_Grid(nCodigoLoja As Integer) As Boolean
On Error GoTo dfkjdk

Dim clListaCodigoLayOut As Collection
Dim cNomeCampo As String
Dim cNomeColuna As String
Dim nTamanho As Currency
Set clListaCodigoLayOut = IniciaLizaEstruturaGrid_CodigoLayOut_SQL(nCodigoLoja)
Dim tmp_rst_LayOutGrid As New ADODB.Recordset
 

For i = 1 To clListaCodigoLayOut.Count
    Set tmp_rst_LayOutGrid = CarregarLayOutVenda_Grid_Estrutura_SQL(clListaCodigoLayOut(i))

    With tmp_rst_LayOutGrid
         If .RecordCount > 0 Then
            .MoveFirst
             
                                 
            While Not .EOF
                      cNomeCampo = !nomecampo
                      cNomeColuna = !nomecoluna
                      nTamanho = !tamanhocoluna
                                
                      If !IdComponente = 1 Then
                         If !visivel = 0 Then
                            DBGRID1.Columns(!ordem).Visible = False
                            lstCamposOcultosCotacao.AddItem cNomeColuna
                         Else
                            DBGRID1.Columns(!ordem).Caption = cNomeColuna
                            DBGRID1.Columns(!ordem).DataField = cNomeCampo
                            DBGRID1.Columns(!ordem).Width = nTamanho
                            If Not cNomeColuna Like "*(*)*" Then
                               lstCamposVisiveisCotacao.AddItem cNomeColuna
                            End If
                         End If
                         
                      ElseIf !IdComponente = 2 Then
                             If !visivel = 0 Then
                                DataGrid1.Columns(!ordem).Visible = False
                                lstCamposOcultosOrcamento.AddItem cNomeColuna
                             Else
                                DataGrid1.Columns(!ordem).Caption = cNomeColuna
                                DataGrid1.Columns(!ordem).DataField = cNomeCampo
                                DataGrid1.Columns(!ordem).Width = nTamanho
                                If Not cNomeColuna Like "*(*)*" Then
                                   lstCamposVisiveisOrcamento.AddItem cNomeColuna
                                End If
                             End If
                      ElseIf !IdComponente = 3 Then
                             If !visivel = 0 Then
                                DataGrid2.Columns(!ordem).Visible = False
                                lstCamposOcultosVenda.AddItem cNomeColuna
                             Else
                                DataGrid2.Columns(!ordem).Caption = cNomeColuna
                                DataGrid2.Columns(!ordem).DataField = cNomeCampo
                                DataGrid2.Columns(!ordem).Width = nTamanho
                                If Not cNomeColuna Like "*(*)*" Then
                                   lstCamposVisiveisVenda.AddItem cNomeColuna
                                End If
                             End If
                      End If
                      
                      .MoveNext
            Wend
         End If
    End With

Next

  
  
  

CarregarLayOutVenda_Grid = True


Exit Function
dfkjdk:
 
End Function
Public Function CarregarLayOutVenda_Grid_Estrutura_SQL(nCodigoLayOut As Integer) As ADODB.Recordset
On Error GoTo ksdjskjk
Dim cStringSQL As String




cStringSQL = "SELECT ConfiguradorLayout_Header.idComponente, ConfiguradorLayout_Detail_Grid.NomeColuna, ConfiguradorLayout_Detail_Grid.NomeCampo, " & _
            "ConfiguradorLayout_Detail_Grid.TamanhoColuna, ConfiguradorLayout_Detail_Grid.Ordem, " & _
            "ConfiguradorLayout_Detail_Grid.Visivel FROM ConfiguradorLayout_Detail_Grid INNER JOIN " & _
            "ConfiguradorLayout_Header ON ConfiguradorLayout_Detail_Grid.IdLayout " & _
            "= ConfiguradorLayout_Header.CodigoLayout  " & _
            "where ConfiguradorLayout_Detail_Grid.idLayOut=" & nCodigoLayOut & " order by ConfiguradorLayout_Detail_Grid.ordem"


Set CarregarLayOutVenda_Grid_Estrutura_SQL = cnConexaoUniversal.Execute(cStringSQL)

Exit Function
ksdjskjk:
MsgBox Err.Description

End Function
Function IniciaLizaEstruturaGrid(nCodigoLoja As Integer) As Boolean
On Error GoTo dsdjskj
 
 
Dim cNomeColuna As String: Dim cNomeCampo As String: Dim nTamanhoColuna As Long: Dim nOrdem As Integer
Dim clListaCodigoLayOut As Collection
Set clListaCodigoLayOut = IniciaLizaEstruturaGrid_CodigoLayOut_SQL(nCodigoLoja)

If clListaCodigoLayOut.Count > 0 Then
   For i = 1 To clListaCodigoLayOut.Count
       
       For j = 0 To DBGRID1.Columns.Count - 1
           If Not IniciaLizaEstruturaGrid_InserirColunaGrid_SQL(clListaCodigoLayOut(i), DBGRID1.Columns(j).Caption, DBGRID1.Columns(j).DataField, DBGRID1.Columns(j).Width, CInt(j)) Then
              Exit Function
           End If
       Next
   Next
    
Else
   Exit Function
End If

IniciaLizaEstruturaGrid = True

Exit Function
dsdjskj:
MsgBox Err.Description

End Function

Function IniciaLizaEstruturaGrid_InserirColunaGrid_SQL(nIDLayOut As Integer, cNomeColuna As String, cNomeCampo As String, nTamanhoColuna As Currency, nOrdem As Integer) As Boolean
On Error GoTo skjskdjk

Dim cStringSQL As String

cStringSQL = "INSERT INTO ConfiguradorLayout_Detail_Grid " & _
            "(IdLayout, NomeColuna, NomeCampo, TamanhoColuna, Ordem) " & _
            "VALUES     (" & nIDLayOut & ",'" & cNomeColuna & "','" & cNomeCampo & "'," & Replace(CStr(nTamanhoColuna), ",", ".") & "," & nOrdem & ")"
cnConexaoUniversal.Execute cStringSQL

IniciaLizaEstruturaGrid_InserirColunaGrid_SQL = True

Exit Function
skjskdjk:
MsgBox Err.Description

End Function

Public Function IniciaLizaEstruturaGrid_CodigoLayOut_SQL(nCodigoLoja As Integer, Optional nIDComponente As Integer) As Collection
On Error GoTo sdksjdsk

Dim tmp_rst_LayOut As ADODB.Recordset
Dim clListaCodigoLayOut As New Collection

Set tmp_rst_LayOut = cnConexaoUniversal.Execute("select CodigoLayout from ConfiguradorLayout_Header where modulo=1 and componente=1 and loja=" & nCodigoLoja & IIf(nIDComponente = 0, "", " and idcomponente=" & nIDComponente) & " order  by codigolayout")

With tmp_rst_LayOut
     If .RecordCount > 0 Then
        Dim nCodigoLayOut As Integer
        .MoveFirst
        
        While Not .EOF
                nCodigoLayOut = !codigoLayOut
                clListaCodigoLayOut.Add nCodigoLayOut
                .MoveNext
        Wend
     End If
End With

Set IniciaLizaEstruturaGrid_CodigoLayOut_SQL = clListaCodigoLayOut

Exit Function
sdksjdsk:
MsgBox Err.Description

End Function
Function VerificarEstruturasGrid_SQL(nCodigoLoja As Integer) As Boolean
On Error GoTo sdkfjsdkj

Dim cStringSQL As String

cStringSQL = "SELECT 1 FROM ConfiguradorLayout_Detail_Grid INNER JOIN " & _
            "ConfiguradorLayout_Header ON ConfiguradorLayout_Detail_Grid.IdLayout " & _
            "= ConfiguradorLayout_Header.CodigoLayout  " & _
            "where ConfiguradorLayout_Header.Modulo=1 and ConfiguradorLayout_Header.Componente=1 " & _
            " and ConfiguradorLayout_Header.Loja=" & nCodigoLoja

If cnConexaoUniversal.Execute(cStringSQL).RecordCount > 0 Then
    VerificarEstruturasGrid_SQL = True
Else
    VerificarEstruturasGrid_SQL = False
End If
Exit Function
sdkfjsdkj:
MsgBox Err.Description & "-" & cStringSQL

End Function

Function InserirLayInicialVendaGrid_SQL(nCodigoLoja As Integer) As Boolean
On Error GoTo dfkjdk


cnConexaoUniversal.Execute "INSERT INTO ConfiguradorLayout_Header " & _
                           "(Modulo, Componente, IdComponente, Loja) " & _
                           " VALUES     ('1','1','1'," & nCodigoLoja & ") ; " & _
                           "INSERT INTO ConfiguradorLayout_Header " & _
                           "(Modulo, Componente, IdComponente, Loja) " & _
                           " VALUES     ('1','1','2'," & nCodigoLoja & ") ;" & _
                           "INSERT INTO ConfiguradorLayout_Header " & _
                           "(Modulo, Componente, IdComponente, Loja) " & _
                           " VALUES     ('1','1','3'," & nCodigoLoja & ")"



InserirLayInicialVendaGrid_SQL = True

Exit Function
dfkjdk:
MsgBox Err.Description
 
End Function


