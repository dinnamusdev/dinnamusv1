VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form PerfilComissao 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Perfil de Comissão de Vendedores"
   ClientHeight    =   8010
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10125
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8010
   ScaleWidth      =   10125
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   7920
      Left            =   45
      TabIndex        =   6
      Top             =   45
      Width           =   9990
      _ExtentX        =   17621
      _ExtentY        =   13970
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Perfil  de Comissão - ( PADRÃO )"
      TabPicture(0)   =   "PerfilComissao.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame9"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Perfil de Comissão do Vendedor"
      TabPicture(1)   =   "PerfilComissao.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Text2"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Frame4"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H00D7EBF0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   -74910
         MultiLine       =   -1  'True
         OLEDragMode     =   1  'Automatic
         TabIndex        =   23
         Text            =   "PerfilComissao.frx":0038
         Top             =   450
         Width           =   9645
      End
      Begin VB.Frame Frame9 
         BackColor       =   &H00D7EBF0&
         Height          =   1050
         Left            =   135
         TabIndex        =   11
         Top             =   6750
         Width           =   9735
         Begin VB.CommandButton cmdNovo 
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
            Left            =   510
            Picture         =   "PerfilComissao.frx":0079
            Style           =   1  'Graphical
            TabIndex        =   15
            Top             =   180
            Width           =   1095
         End
         Begin VB.CommandButton cmdEditar 
            BackColor       =   &H00C0FFFF&
            Caption         =   "&Editar - F3"
            Enabled         =   0   'False
            Height          =   765
            Left            =   3045
            Picture         =   "PerfilComissao.frx":0C38
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   180
            Width           =   1095
         End
         Begin VB.CommandButton cmdApagar 
            Caption         =   "&Apagar - F4"
            Height          =   765
            Left            =   5580
            Picture         =   "PerfilComissao.frx":23EA
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   180
            Width           =   1095
         End
         Begin VB.CommandButton cmdFechar 
            Caption         =   "&Fechar - Esc"
            Height          =   765
            Left            =   8115
            Picture         =   "PerfilComissao.frx":3060
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   180
            Width           =   1095
         End
         Begin VB.Label Label6 
            BackColor       =   &H00C0FFFF&
            Height          =   885
            Left            =   30
            TabIndex        =   16
            Top             =   135
            Width           =   9660
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Gerenciamento de Perfil de Comissão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6300
         Left            =   105
         TabIndex        =   7
         Top             =   450
         Width           =   9765
         Begin VB.TextBox txtBusca 
            Height          =   315
            Left            =   1560
            TabIndex        =   1
            Top             =   510
            Width           =   3375
         End
         Begin VB.CommandButton Command1 
            Caption         =   "&Localizar"
            Height          =   585
            Left            =   5055
            Picture         =   "PerfilComissao.frx":3C62
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   375
            Width           =   945
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H80000004&
            Caption         =   "Definição de Percentuais"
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
            Left            =   6045
            TabIndex        =   8
            Top             =   225
            Width           =   3600
            Begin VB.CommandButton Command3 
               Caption         =   "Grupo/&Serviço"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   1740
               TabIndex        =   5
               Top             =   270
               Width           =   1560
            End
            Begin VB.CommandButton Command2 
               Caption         =   "Grupo/&Produto"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   150
               TabIndex        =   4
               Top             =   270
               Width           =   1560
            End
         End
         Begin MSDataListLib.DataCombo dcCamposBusca 
            Height          =   315
            Left            =   180
            TabIndex        =   0
            Top             =   510
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin MSDataGridLib.DataGrid dbgPerfil 
            Height          =   5040
            Left            =   180
            TabIndex        =   3
            Top             =   1125
            Width           =   9465
            _ExtentX        =   16695
            _ExtentY        =   8890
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
            ColumnCount     =   2
            BeginProperty Column00 
               DataField       =   "CodPerfilComissao"
               Caption         =   "Codigo Perfil"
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
               DataField       =   "NomePerfilComissao"
               Caption         =   "Nome Perfil"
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
                  ColumnWidth     =   1904,882
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   6749,858
               EndProperty
            EndProperty
         End
         Begin VB.Label Label1 
            Caption         =   "Localizar"
            Height          =   285
            Left            =   210
            TabIndex        =   9
            Top             =   285
            Width           =   1185
         End
      End
      Begin VB.Frame Frame4 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   7095
         Left            =   -74910
         TabIndex        =   10
         Top             =   735
         Width           =   9645
         Begin VB.Frame Frame10 
            Caption         =   "Perfil do Vendedor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2340
            Left            =   60
            TabIndex        =   26
            Top             =   1380
            Width           =   9525
            Begin VB.Frame Frame8 
               BackColor       =   &H00C0FFFF&
               Caption         =   "Perfíl(s) de Comissionamento Disponível(s)"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   2025
               Left            =   5265
               TabIndex        =   28
               Top             =   210
               Width           =   4170
               Begin VB.CommandButton cmdImportarPadraoVendedor 
                  BackColor       =   &H00C0FFFF&
                  Caption         =   "<<< &Aplicar Perfíl p/ Vendedor"
                  CausesValidation=   0   'False
                  BeginProperty Font 
                     Name            =   "MS Sans Serif"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   390
                  Left            =   120
                  Style           =   1  'Graphical
                  TabIndex        =   34
                  Top             =   1575
                  Width           =   3930
               End
               Begin MSDataListLib.DataCombo dcPerfil 
                  Height          =   315
                  Left            =   1140
                  TabIndex        =   32
                  Top             =   510
                  Width           =   2940
                  _ExtentX        =   5186
                  _ExtentY        =   556
                  _Version        =   393216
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
               Begin MSDataListLib.DataCombo dcModulo 
                  Height          =   315
                  Left            =   1140
                  TabIndex        =   33
                  Top             =   1035
                  Width           =   2940
                  _ExtentX        =   5186
                  _ExtentY        =   556
                  _Version        =   393216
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
               Begin VB.Label Label2 
                  BackColor       =   &H00D7EBF0&
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   " Módulo"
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
                  Left            =   135
                  TabIndex        =   30
                  Top             =   1035
                  Width           =   990
               End
               Begin VB.Label Label4 
                  BackColor       =   &H00D7EBF0&
                  BorderStyle     =   1  'Fixed Single
                  Caption         =   " Perfil"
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
                  Left            =   135
                  TabIndex        =   29
                  Top             =   510
                  Width           =   990
               End
            End
            Begin VB.CommandButton cmdRemoverPadraoVendedor 
               BackColor       =   &H00C0FFFF&
               Caption         =   "( - ) &Remover Perfíl de Comissionamento"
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
               Left            =   135
               Style           =   1  'Graphical
               TabIndex        =   35
               Top             =   1920
               Width           =   5025
            End
            Begin MSDataGridLib.DataGrid dbgPerfilModuloVendedor 
               Height          =   1635
               Left            =   150
               TabIndex        =   27
               Top             =   285
               Width           =   5010
               _ExtentX        =   8837
               _ExtentY        =   2884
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
               ColumnCount     =   2
               BeginProperty Column00 
                  DataField       =   "NomePerfilComissao"
                  Caption         =   "Perfil"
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
                  DataField       =   "NomeModulo"
                  Caption         =   "Módulo"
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
                     ColumnWidth     =   2264,882
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2025,071
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame2 
            Height          =   135
            Left            =   45
            TabIndex        =   22
            Top             =   825
            Width           =   9555
         End
         Begin VB.TextBox Text1 
            Alignment       =   2  'Center
            BackColor       =   &H00D7EBF0&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   30
            TabIndex        =   21
            Text            =   $"PerfilComissao.frx":452C
            Top             =   3885
            Width           =   9585
         End
         Begin TabDlg.SSTab SSTab2 
            Height          =   2595
            Left            =   60
            TabIndex        =   36
            Top             =   4200
            Width           =   9540
            _ExtentX        =   16828
            _ExtentY        =   4577
            _Version        =   393216
            Tabs            =   2
            Tab             =   1
            TabsPerRow      =   2
            TabHeight       =   520
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            TabCaption(0)   =   "Produtos"
            TabPicture(0)   =   "PerfilComissao.frx":457A
            Tab(0).ControlEnabled=   0   'False
            Tab(0).Control(0)=   "Frame5"
            Tab(0).ControlCount=   1
            TabCaption(1)   =   "Serviço"
            TabPicture(1)   =   "PerfilComissao.frx":4596
            Tab(1).ControlEnabled=   -1  'True
            Tab(1).Control(0)=   "Frame6"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).ControlCount=   1
            Begin VB.Frame Frame5 
               Caption         =   "Comissão Grupo/Produto"
               Height          =   1965
               Left            =   -74805
               TabIndex        =   18
               Top             =   360
               Width           =   8820
               Begin MSDataGridLib.DataGrid dbgPercentualVendedorProduto 
                  Height          =   1530
                  Left            =   135
                  TabIndex        =   37
                  Top             =   285
                  Width           =   8505
                  _ExtentX        =   15002
                  _ExtentY        =   2699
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
                     DataField       =   "percentual"
                     Caption         =   "Percentual"
                     BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                        Type            =   1
                        Format          =   "##0.00"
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
                        ColumnWidth     =   1244,976
                     EndProperty
                     BeginProperty Column01 
                        ColumnWidth     =   4680
                     EndProperty
                     BeginProperty Column02 
                        ColumnWidth     =   1800
                     EndProperty
                  EndProperty
               End
            End
            Begin VB.Frame Frame6 
               Caption         =   "Comissão Grupo/Servico"
               Height          =   1890
               Left            =   195
               TabIndex        =   17
               Top             =   405
               Width           =   8895
               Begin MSDataGridLib.DataGrid dbgPercentualVendedorServico 
                  Height          =   1530
                  Left            =   105
                  TabIndex        =   38
                  Top             =   270
                  Width           =   8505
                  _ExtentX        =   15002
                  _ExtentY        =   2699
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
                     DataField       =   "percentual"
                     Caption         =   "Percentual"
                     BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                        Type            =   1
                        Format          =   "##0.00"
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
                        ColumnWidth     =   1244,976
                     EndProperty
                     BeginProperty Column01 
                        ColumnWidth     =   4680
                     EndProperty
                     BeginProperty Column02 
                        ColumnWidth     =   1800
                     EndProperty
                  EndProperty
               End
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "Consultar Perfíl do Vendedor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   630
            Left            =   60
            TabIndex        =   24
            Top             =   210
            Width           =   4800
            Begin MSDataListLib.DataCombo dcVendedor 
               Height          =   315
               Left            =   1365
               TabIndex        =   31
               Top             =   255
               Width           =   3345
               _ExtentX        =   5900
               _ExtentY        =   556
               _Version        =   393216
               Text            =   ""
            End
            Begin VB.Label Label3 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " Vendedor"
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
               TabIndex        =   25
               Top             =   255
               Width           =   1305
            End
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "< Enter > - Edita Percentual"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   45
            TabIndex        =   20
            Top             =   6750
            Width           =   9495
         End
         Begin VB.Label Label7 
            Alignment       =   2  'Center
            BackColor       =   &H00D7EBF0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " Perfil(s) de comissionamento do VENDEDOR"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   60
            TabIndex        =   19
            Top             =   990
            Width           =   9570
         End
      End
   End
End
Attribute VB_Name = "PerfilComissao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim FuncoesUI As New DinnamuS_UI.UI_CRUD
Dim Dao_ConexaoDinnamuS As New DAO_DinnamuS.Conexao
Dim pcvPerfilComissao As New br_Comissao.ComissaoVendedor

Private Sub cmdApagar_Click()
On Error GoTo skdjskj

If IsNumeric(dbgPerfil.Columns(0)) Then
   If MsgBox("Confirma a exclusão do perfil ?", vbInformation + vbYesNo, Me.Caption) = vbYes Then
        
      If pcvPerfilComissao.PerfilComissao_Excluir(dbgPerfil.Columns(0)) Then
         Command1_Click
         MsgBox "Perfil excluido com sucesso !!", vbInformation, Me.Caption
         InicializaUI_Form_AtualizaDC_Perfil
      Else
         MsgBox "Não foi possível excluir o perfil", vbInformation, Me.Caption
      End If
   End If

End If


Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdImportarPadraoVendedor_Click()
On Error GoTo sdkjsk

If Not VendedorPerfil_VerificarParametros_VerificaPerfil() Then
   MsgBox "Informe um perfil para executar esta ação !!!", vbExclamation, Me.Caption
   Exit Sub
End If
If Not VendedorPerfil_VerificarParametros_VerificaVendedor() Then
   MsgBox "Informe um Vendedor para executar esta ação !!!", vbExclamation, Me.Caption
   Exit Sub
End If
If Not IsNumeric(dcModulo.BoundText) Then
   MsgBox "Informe um módulo para executar esta ação", vbExclamation, Me.Caption
   Exit Sub
End If

If pcvPerfilComissao.PerfilComissao_VerificaPerfilModulosVendedor(dcVendedor.BoundText, dcPerfil.BoundText, dcModulo.BoundText) Then
   MsgBox "O Perfíl/Módulo ja foi incluido !!!", vbExclamation, Me.Caption
   Exit Sub
End If
 
   
If pcvPerfilComissao.PerfilComissao_ImportaPerfilParaVendedor(Val(dcVendedor.BoundText), Val(dcPerfil.BoundText), dcModulo.BoundText) Then
   MsgBox "Perfil incluido com sucesso!!!!", vbInformation, Me.Caption
   dcPerfil = ""
   dcModulo = ""
   dcVendedor_Change
Else
   MsgBox "O Perfil não pode ser incluido !!!", vbExclamation, Me.Caption
End If
 
Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub
Function VendedorPerfil_VerificarParametros_VerificaPerfil() As Boolean
On Error GoTo gjkjkfjks

If Not IsNumeric(dcPerfil.BoundText) Then
 
   Exit Function
End If
 

VendedorPerfil_VerificarParametros_VerificaPerfil = True

Exit Function
gjkjkfjks:
MsgBox Err.Description
End Function
Function VendedorPerfil_VerificarParametros_VerificaVendedor() As Boolean
On Error GoTo jkdjsk

If Not IsNumeric(dcVendedor.BoundText) Then
   Exit Function
End If
VendedorPerfil_VerificarParametros_VerificaVendedor = True

Exit Function
jkdjsk:
MsgBox Err.Description

End Function

Private Sub cmdNovo_Click()
On Error GoTo skdjsk

PerfilComissaoIncluirEditar.Show 1

InicializaUI_Form_AtualizaDC_Perfil

Exit Sub
skdjsk:
MsgBox Err.Description

End Sub



Private Sub cmdRemoverPadraoVendedor_Click()
On Error GoTo sdkjsk

Dim nCodPerfilComissaoModulo As Integer
If Not VendedorPerfil_VerificarParametros_VerificaVendedor() Then
   MsgBox "Selecione um vendedor para executar esta ação ", vbInformation, Me.Caption
   Exit Sub
End If
nCodPerfilComissaoModulo = Retorna_PerfilModuloVendedor()

If MsgBox("Deseja remover a definição dos percentuais do vendedor ?", vbInformation + vbYesNo, Me.Caption) = vbNo Then Exit Sub

If pcvPerfilComissao.PerfilComissao_RemoverPerfilVendedor(nCodPerfilComissaoModulo) Then
   dcVendedor_Change
   MsgBox "Os percentuais de comissão do perfil do vendedor foram removidos!!!!", vbInformation, Me.Caption
Else
   MsgBox "Não foi possível remover os percentuais de comissão do perfil do vendedor  !!!", vbExclamation, Me.Caption
End If
 
Exit Sub
sdkjsk:
MsgBox Err.Description

End Sub

Private Sub Command1_Click()
On Error GoTo sdjskj
    If Len(Trim(txtBusca)) = 0 Then
       Exit Sub
    End If
    
    If FuncoesUI.UI_ValidaCampoBusca(dcCamposBusca.BoundText, txtBusca, dcCamposBusca.RowSource) Then
        Set dbgPerfil.DataSource = Dao_ConexaoDinnamuS.GerarResultSet(FuncoesUI.UI_LocalizaTexto("PerfilComissao", dcCamposBusca.BoundText, txtBusca, dcCamposBusca.RowSource))
    Else
        MsgBox "A informação digitada é inconsistente !!!!", vbInformation
    End If
Exit Sub
sdjskj:
MsgBox Err.Description

End Sub

Private Sub Command2_Click()
On Error GoTo dkjskj
If IsNumeric(dbgPerfil.Columns(0)) Then
   PerfilComissaoDefinirPercentuais.nTipoPerfil = 0
   PerfilComissaoDefinirPercentuais.cNomePerfilComissao = dbgPerfil.Columns(1)
   PerfilComissaoDefinirPercentuais.nCodigoPerfilComissao = dbgPerfil.Columns(0)
   PerfilComissaoDefinirPercentuais.Show 1
Else
    MsgBox "Informe um perfil para executar esta ação ", vbInformation, Me.Caption
End If

Exit Sub
dkjskj:
MsgBox Err.Description

End Sub

Private Sub Command3_Click()
On Error GoTo dkjskj
If IsNumeric(dbgPerfil.Columns(0)) Then
    
   PerfilComissaoDefinirPercentuais.nTipoPerfil = 1
   PerfilComissaoDefinirPercentuais.cNomePerfilComissao = dbgPerfil.Columns(1)
   PerfilComissaoDefinirPercentuais.nCodigoPerfilComissao = dbgPerfil.Columns(0)
   PerfilComissaoDefinirPercentuais.Show 1
Else
    MsgBox "Informe um perfil para executar esta ação ", vbInformation, Me.Caption
End If

Exit Sub
dkjskj:
MsgBox Err.Description

End Sub

Private Sub Command4_Click()
End Sub

Private Sub Command5_Click()

End Sub

 
Private Sub dbgPercentualVendedorProduto_GotFocus()
Me.KeyPreview = False
End Sub

Function EditarGridPercentuaisVendedor(rstTmp_PerfilVendedorModulo As ADODB.Recordset, rstTMP_PercentuaisVendProd As ADODB.Recordset, nTipoPerfil As Integer) As Integer
On Error GoTo jdsjdjshj


Dim cPercentual As String
cPercentual = InputBox("Digite o percentual:", "Alterar Percentual", "0")
If Not IsNumeric(cPercentual) Then
   MsgBox "Informe uma valor válido !!!!", vbInformation, Me.Caption
   Exit Function
End If
Dim nRegistroAtual As Integer: Dim nTotalRegistro As Integer
nRegistroAtual = rstTMP_PercentuaisVendProd.AbsolutePosition
nTotalRegistro = rstTMP_PercentuaisVendProd.RecordCount
If rstTMP_PercentuaisVendProd.AbsolutePosition > 0 And rstTMP_PercentuaisVendProd.AbsolutePosition > 0 Then
    If Not EditarPercentualComissaoVendedor_Grid(nTipoPerfil, rstTmp_PerfilVendedorModulo!CodPerfilComissaoModulo, rstTMP_PercentuaisVendProd!codigo, CCur(cPercentual)) Then
        MsgBox "Não foi possível alterar o percentual do grupo/Perfil Comissão do vendedor", vbInformation, Me.Caption
    Else
       
       If nRegistroAtual < nTotalRegistro Then EditarGridPercentuaisVendedor = nRegistroAtual + 1
    End If
End If

Exit Function
jdsjdjshj:
MsgBox Err.Description

End Function
Private Sub dbgPercentualVendedorProduto_KeyPress(KeyAscii As Integer)
On Error GoTo dkjkjsdk
   
If KeyAscii = 13 Then
   KeyAscii = 0
   Dim nRetorno As Integer
   nRetorno = EditarGridPercentuaisVendedor(dbgPerfilModuloVendedor.DataSource, dbgPercentualVendedorProduto.DataSource, 1)
   dbgPerfilModuloVendedor_RowColChange 0, 0
   If nRetorno > 0 Then
      dbgPercentualVendedorProduto.Row = nRetorno - 1
   End If
Else
  Form_KeyPress KeyAscii
End If


Exit Sub
dkjkjsdk:
MsgBox Err.Description

End Sub
Function EditarPercentualComissaoVendedor_Grid(nTipoPerfil As Integer, nCodigoPerfilComissaoModulo As Integer, nCodigoGrupo As Integer, nPercentual As Currency) As Boolean
On Error GoTo skdskjdksj

Dim bRetornoAcao As Boolean

If nTipoPerfil = 1 Then
   bRetornoAcao = pcvPerfilComissao.PerfilComissao_AlterarPercentual_GrupoProduto_PerfilComissaoVendedor(nCodigoPerfilComissaoModulo, nCodigoGrupo, nPercentual)
Else
   bRetornoAcao = pcvPerfilComissao.PerfilComissao_AlterarPercentual_GrupoServico_PerfilComissaoVendedor(nCodigoPerfilComissaoModulo, nCodigoGrupo, nPercentual)
End If

EditarPercentualComissaoVendedor_Grid = bRetornoAcao
   
Exit Function
skdskjdksj:
MsgBox Err.Description

End Function

Private Sub dbgPercentualVendedorProduto_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dbgPercentualVendedorServico_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dbgPercentualVendedorServico_KeyPress(KeyAscii As Integer)
On Error GoTo kfdfjdkj

If KeyAscii = 13 Then
   KeyAscii = 0
   Dim nRetorno As Integer
   nRetorno = EditarGridPercentuaisVendedor(dbgPerfilModuloVendedor.DataSource, dbgPercentualVendedorServico.DataSource, 2)
   dbgPerfilModuloVendedor_RowColChange 0, 0
   If nRetorno > 0 Then
      dbgPercentualVendedorServico.Row = nRetorno - 1
   End If
Else
  Form_KeyPress KeyAscii
End If

Exit Sub

kfdfjdkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgPercentualVendedorServico_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub dbgPerfilModuloVendedor_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo kjskdj
Dim nCodigoPerfilComissaoModulo As Integer

nCodigoPerfilComissaoModulo = Retorna_PerfilModuloVendedor()

If nCodigoPerfilComissaoModulo > 0 Then
   Set dbgPercentualVendedorProduto.DataSource = _
        Dao_ConexaoDinnamuS.GerarResultSet( _
                                          pcvPerfilComissao.PerfilComissao_ListaPercentuaisGrupoProd_Vendedor(nCodigoPerfilComissaoModulo) _
                                          )
        
   Set dbgPercentualVendedorServico.DataSource = _
        Dao_ConexaoDinnamuS.GerarResultSet( _
                                          pcvPerfilComissao.PerfilComissao_ListaPercentuaisGrupoServ_Vendedor(nCodigoPerfilComissaoModulo) _
                                          )
                                          
    
Else
   Set dbgPercentualVendedorServico.DataSource = Nothing
   Set dbgPercentualVendedorProduto.DataSource = Nothing
End If


Exit Sub
kjskdj:
MsgBox Err.Description

End Sub
Function Retorna_PerfilModuloVendedor() As Integer
On Error GoTo dkjskdjsk

Dim rstTeste As New ADODB.Recordset

Set rstTeste = dbgPerfilModuloVendedor.DataSource
If rstTeste.AbsolutePosition > 0 Then
   Retorna_PerfilModuloVendedor = rstTeste!CodPerfilComissaoModulo
End If

Set rstTeste = Nothing

Exit Function
dkjskdjsk:
MsgBox Err.Description
End Function
Private Sub dcVendedorPerfil_Change()
On Error GoTo kdjskj

If IsNumeric(dcVendedor.BoundText) Then
   AtualizaGridComissaoVendedor dcVendedor.BoundText
End If


Exit Sub

kdjskj:
MsgBox Err.Description
Resume Next
End Sub
Sub AtualizaGridComissaoVendedor(nCodigoVendedor As Integer)
On Error GoTo skjdskjk


Set dbgPerfilModuloVendedor.DataSource = Dao_ConexaoDinnamuS.GerarResultSet(pcvPerfilComissao.PerfilComissao_ListaPerfilModulosVendedor(nCodigoVendedor))



Exit Sub
skjdskjk:
MsgBox Err.Description
End Sub

Private Sub dcVendedor_Change()
On Error GoTo kjskdjsk
If IsNumeric(dcVendedor.BoundText) Then
   Dim rst_TMP As New ADODB.Recordset
   Set rst_TMP = Dao_ConexaoDinnamuS.GerarResultSet(pcvPerfilComissao.PerfilComissao_ListaPerfilModulosVendedor(dcVendedor.BoundText))
   Set dbgPerfilModuloVendedor.DataSource = rst_TMP
   If rst_TMP.RecordCount = 0 Then
      Set dbgPercentualVendedorProduto.DataSource = Nothing
      Set dbgPercentualVendedorServico.DataSource = Nothing
      dbgPercentualVendedorProduto.Refresh
      dbgPercentualVendedorServico.Refresh
   End If
   
   
End If

Exit Sub
kjskdjsk:
MsgBox Err.Description

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
If KeyAscii = 27 Then Unload Me
End Sub

Private Sub Form_Load()
        Dao_ConexaoDinnamuS.AbrirConexaoUniversal True
        
        InicializaUI_Form
        
End Sub
Function InicializaUI_Form() As Boolean
On Error GoTo SDJSKJK

SSTab1.Tab = 0
dcCamposBusca.BoundColumn = "name"
dcCamposBusca.ListField = "descricao"
Set dcCamposBusca.RowSource = Dao_ConexaoDinnamuS.GerarResultSet(FuncoesUI.UI_PreecheComboBusca("PerfilComissao"))

InicializaUI_Form_AtualizaDC_Vendedor

InicializaUI_Form_AtualizaDC_Perfil

InicializaUI_Form_AtualizaDC_Modulo

InicializaUI_Form = True

Exit Function
SDJSKJK:
MsgBox Err.Description
Resume Next
End Function
Function InicializaUI_Form_AtualizaDC_Modulo() As Boolean
On Error GoTo kjdfkjdk

dcModulo.BoundColumn = "CodModulo"
dcModulo.ListField = "NomeModulo"
Set dcModulo.RowSource = Dao_ConexaoDinnamuS.GerarResultSet("select * from Vendedor_ModuloVenda")

Exit Function

kjdfkjdk:
MsgBox Err.Description

End Function


Function InicializaUI_Form_AtualizaDC_Vendedor() As Boolean
On Error GoTo kjdfkjdk
 
dcVendedor.BoundColumn = "chaveunica"
dcVendedor.ListField = "Nome"
Set dcVendedor.RowSource = Dao_ConexaoDinnamuS.GerarResultSet("select chaveunica ,nome from vendedor where loja=" & Form1.lojaAtual.Recordset!codigo)

Exit Function

kjdfkjdk:
MsgBox Err.Description

End Function

Function InicializaUI_Form_AtualizaDC_Perfil() As Boolean
On Error GoTo dkkjkfjdk

dcPerfil.BoundColumn = "CodPerfilComissao"
dcPerfil.ListField = "NomePerfilComissao"
Set dcPerfil.RowSource = Dao_ConexaoDinnamuS.GerarResultSet("select CodPerfilComissao,NomePerfilComissao from PerfilComissao where loja=" & Form1.lojaAtual.Recordset!codigo)
InicializaUI_Form_AtualizaDC_Perfil = True


Exit Function
dkkjkfjdk:
MsgBox Err.Description

End Function
Private Sub Form_Unload(Cancel As Integer)
            Dao_ConexaoDinnamuS.FechaConexaoUniversal False, True
End Sub


Function GDin_Incluir_Acao(ControlesForm As Form) As Boolean
On Error GoTo dksjdkjs

Dim clListaCampos As New Collection

Set clListaCampos = PerfilComissao_Incluir_GerarListaCampos(ControlesForm)



GDin_Incluir_Acao = True

Exit Function
dksjdkjs:
MsgBox Err.Description
End Function

Function GDin_Incluir_Gerar_SQL_Insert(clListaCampo As Collection) As String
On Error GoTo dkjskdjsk







Exit Function
dkjskdjsk:
MsgBox Err.Description

End Function
Function PerfilComissao_Incluir_GerarListaCampos(ControlesForm As Form) As Collection
On Error GoTo sdkjskdjsk
Dim clListaCampo As New Collection

For Each frmControl In ControlesForm.Controls
   If TypeOf frmControl Is TextBox Then
      clListaCampo.Add Right(frmControl.Name, Len(frmControl.Name) - 3)
   ElseIf TypeOf frmControl Is MaskEdBox Then
          clListaCampo.Add Right(frmControl.Name, Len(frmControl.Name) - 3)
   End If
Next frmControl

Set PerfilComissao_Incluir_GerarListaCampos = clListaCampo

Exit Function

sdkjskdjsk:
MsgBox Err.Description

End Function

