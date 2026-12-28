VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmRevenda 
   Caption         =   "Revenda"
   ClientHeight    =   7875
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11910
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7875
   ScaleWidth      =   11910
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame6 
      Caption         =   "(2) Saldo Revenda"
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
      Left            =   9000
      TabIndex        =   52
      Top             =   -30
      Width           =   1710
      Begin MSMask.MaskEdBox mskSaldoRevenda 
         Height          =   555
         Left            =   60
         TabIndex        =   53
         Top             =   210
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   979
         _Version        =   393216
         BackColor       =   16761024
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;-R$#,##0.00"
         PromptChar      =   "_"
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "(1) Prestou Conta"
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
      Left            =   7185
      TabIndex        =   50
      Top             =   -15
      Width           =   1800
      Begin MSMask.MaskEdBox mskSaldoPrestouConta 
         Height          =   510
         Left            =   45
         TabIndex        =   51
         Top             =   210
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   900
         _Version        =   393216
         BackColor       =   8454143
         ForeColor       =   255
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;-R$#,##0.00"
         PromptChar      =   "_"
      End
   End
   Begin VB.CommandButton cmdLimpar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Limpar"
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
      Left            =   10755
      Picture         =   "frmRevenda.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   42
      Top             =   90
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   7185
      TabIndex        =   10
      Top             =   765
      Width           =   4680
      Begin VB.Label lblCaixa 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " "
         Height          =   315
         Left            =   765
         TabIndex        =   15
         Top             =   165
         Width           =   1260
      End
      Begin VB.Label Label8 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " CAIXA"
         Height          =   315
         Left            =   60
         TabIndex        =   14
         Top             =   165
         Width           =   675
      End
      Begin VB.Label lblOperador 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   " "
         Height          =   315
         Left            =   3150
         TabIndex        =   13
         Top             =   150
         Width           =   1470
      End
      Begin VB.Label Label7 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " OPERADOR"
         Height          =   315
         Left            =   2040
         TabIndex        =   12
         Top             =   165
         Width           =   1095
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6390
      Left            =   60
      TabIndex        =   6
      Top             =   1410
      Width           =   11835
      _ExtentX        =   20876
      _ExtentY        =   11271
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   16777215
      TabCaption(0)   =   "&Revenda"
      TabPicture(0)   =   "frmRevenda.frx":11C2
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label6"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "dbgItensRevenda"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdRemoverItem"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cmdGravaRevenda"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cmdPesquisarUnificacao"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame2"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "VISAO"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "&Itens/Revendedor"
      TabPicture(1)   =   "frmRevenda.frx":11DE
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "SSTab4"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "&Recebimento"
      TabPicture(2)   =   "frmRevenda.frx":11FA
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame3"
      Tab(2).ControlCount=   1
      Begin TabDlg.SSTab SSTab4 
         Height          =   5805
         Left            =   -74910
         TabIndex        =   29
         Top             =   495
         Width           =   11625
         _ExtentX        =   20505
         _ExtentY        =   10239
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "ITENS COM O REVENDEDOR"
         TabPicture(0)   =   "frmRevenda.frx":1216
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label9"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label4"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "dbgItensEmProcessamento"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "dbgItensRevendedor"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "cmdImprimir"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "cmdDevolverItem"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "cmdTransferirItem"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "cmdTransferirItemTodos"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).Control(8)=   "cmdRemoverItemProcessamento"
         Tab(0).Control(8).Enabled=   0   'False
         Tab(0).Control(9)=   "cmdLerCodigo"
         Tab(0).Control(9).Enabled=   0   'False
         Tab(0).ControlCount=   10
         TabCaption(1)   =   "PROCEDIMENTO REALIZADOS"
         TabPicture(1)   =   "frmRevenda.frx":1232
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "SSTab2"
         Tab(1).ControlCount=   1
         Begin VB.CommandButton cmdLerCodigo 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Ler Codigo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1035
            Left            =   1215
            Picture         =   "frmRevenda.frx":124E
            Style           =   1  'Graphical
            TabIndex        =   48
            Top             =   4695
            Width           =   1215
         End
         Begin VB.CommandButton cmdRemoverItemProcessamento 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Rem.Item"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1035
            Left            =   90
            Picture         =   "frmRevenda.frx":17BB
            Style           =   1  'Graphical
            TabIndex        =   44
            Top             =   4695
            Width           =   1095
         End
         Begin VB.CommandButton cmdTransferirItemTodos 
            Caption         =   "Transferir TODOS Item p/ Proc."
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
            Left            =   8535
            TabIndex        =   43
            Top             =   2730
            Width           =   3015
         End
         Begin VB.CommandButton cmdTransferirItem 
            Caption         =   "Transferir ITEM p/ Proc."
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
            Left            =   6135
            TabIndex        =   41
            Top             =   2730
            Width           =   2400
         End
         Begin VB.CommandButton cmdDevolverItem 
            BackColor       =   &H00FFFFFF&
            Caption         =   "&Processar Itens"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   10020
            Picture         =   "frmRevenda.frx":1BB9
            Style           =   1  'Graphical
            TabIndex        =   37
            Top             =   4710
            Width           =   1530
         End
         Begin VB.CommandButton cmdImprimir 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Imprimir Rev."
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1050
            Left            =   10200
            Picture         =   "frmRevenda.frx":36FB
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   960
            Width           =   1260
         End
         Begin TabDlg.SSTab SSTab2 
            Height          =   4860
            Left            =   -74865
            TabIndex        =   30
            Top             =   450
            Width           =   11310
            _ExtentX        =   19950
            _ExtentY        =   8573
            _Version        =   393216
            Style           =   1
            Tabs            =   1
            TabsPerRow      =   1
            TabHeight       =   520
            TabCaption(0)   =   "PROC.REALIZADOS"
            TabPicture(0)   =   "frmRevenda.frx":39E6
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "dbgProcessamentos"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "SSTab3"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "cmdImprimirComprovanteProcessamento"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "cmdDesfazerProcessamento"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).ControlCount=   4
            Begin VB.CommandButton cmdDesfazerProcessamento 
               BackColor       =   &H00FFFFFF&
               Caption         =   "&Desfazer Proc"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1110
               Left            =   6255
               Picture         =   "frmRevenda.frx":3A02
               Style           =   1  'Graphical
               TabIndex        =   45
               Top             =   600
               Width           =   1635
            End
            Begin VB.CommandButton cmdImprimirComprovanteProcessamento 
               BackColor       =   &H00FFFFFF&
               Caption         =   "Imp.Comprovante"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1110
               Left            =   4440
               Picture         =   "frmRevenda.frx":4154
               Style           =   1  'Graphical
               TabIndex        =   31
               Top             =   600
               Width           =   1665
            End
            Begin TabDlg.SSTab SSTab3 
               Height          =   2700
               Left            =   75
               TabIndex        =   32
               Top             =   1995
               Width           =   11085
               _ExtentX        =   19553
               _ExtentY        =   4763
               _Version        =   393216
               Tabs            =   2
               TabsPerRow      =   2
               TabHeight       =   520
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               TabCaption(0)   =   "VENDIDO"
               TabPicture(0)   =   "frmRevenda.frx":443F
               Tab(0).ControlEnabled=   -1  'True
               Tab(0).Control(0)=   "dbgItensVendidos"
               Tab(0).Control(0).Enabled=   0   'False
               Tab(0).ControlCount=   1
               TabCaption(1)   =   "DEVOLVIDO"
               TabPicture(1)   =   "frmRevenda.frx":445B
               Tab(1).ControlEnabled=   0   'False
               Tab(1).Control(0)=   "dbgItensDevolvidos"
               Tab(1).ControlCount=   1
               Begin MSDataGridLib.DataGrid dbgItensVendidos 
                  Height          =   2160
                  Left            =   60
                  TabIndex        =   33
                  Top             =   390
                  Width           =   10590
                  _ExtentX        =   18680
                  _ExtentY        =   3810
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
                  ColumnCount     =   8
                  BeginProperty Column00 
                     DataField       =   "codigorevenda"
                     Caption         =   "Cod.Revenda"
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
                  BeginProperty Column03 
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
                  BeginProperty Column04 
                     DataField       =   "referencia"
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
                  BeginProperty Column05 
                     DataField       =   "quantidade"
                     Caption         =   "QTD"
                     BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                        Type            =   1
                        Format          =   "###0.00"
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
                        Format          =   "##,##0.00 "
                        HaveTrueFalseNull=   0
                        FirstDayOfWeek  =   0
                        FirstWeekOfYear =   0
                        LCID            =   1046
                        SubFormatType   =   0
                     EndProperty
                  EndProperty
                  BeginProperty Column07 
                     DataField       =   "Total"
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
                     MarqueeStyle    =   3
                     BeginProperty Column00 
                        ColumnWidth     =   1200,189
                     EndProperty
                     BeginProperty Column01 
                        ColumnWidth     =   975,118
                     EndProperty
                     BeginProperty Column02 
                        ColumnWidth     =   510,236
                     EndProperty
                     BeginProperty Column03 
                        ColumnWidth     =   3674,835
                     EndProperty
                     BeginProperty Column04 
                        ColumnWidth     =   1005,165
                     EndProperty
                     BeginProperty Column05 
                        ColumnWidth     =   720
                     EndProperty
                     BeginProperty Column06 
                        ColumnWidth     =   1005,165
                     EndProperty
                     BeginProperty Column07 
                        ColumnWidth     =   975,118
                     EndProperty
                  EndProperty
               End
               Begin MSDataGridLib.DataGrid dbgItensDevolvidos 
                  Height          =   2205
                  Left            =   -74910
                  TabIndex        =   34
                  Top             =   360
                  Width           =   10560
                  _ExtentX        =   18627
                  _ExtentY        =   3889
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
                  ColumnCount     =   8
                  BeginProperty Column00 
                     DataField       =   "codigorevenda"
                     Caption         =   "Cod.Revenda"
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
                  BeginProperty Column03 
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
                  BeginProperty Column04 
                     DataField       =   "referencia"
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
                  BeginProperty Column05 
                     DataField       =   "quantidade"
                     Caption         =   "QTD"
                     BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                        Type            =   1
                        Format          =   "###0.00"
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
                        Format          =   "##,##0.00 "
                        HaveTrueFalseNull=   0
                        FirstDayOfWeek  =   0
                        FirstWeekOfYear =   0
                        LCID            =   1046
                        SubFormatType   =   0
                     EndProperty
                  EndProperty
                  BeginProperty Column07 
                     DataField       =   "Total"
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
                     MarqueeStyle    =   3
                     BeginProperty Column00 
                        ColumnWidth     =   1200,189
                     EndProperty
                     BeginProperty Column01 
                        ColumnWidth     =   975,118
                     EndProperty
                     BeginProperty Column02 
                        ColumnWidth     =   510,236
                     EndProperty
                     BeginProperty Column03 
                        ColumnWidth     =   3614,74
                     EndProperty
                     BeginProperty Column04 
                        ColumnWidth     =   1005,165
                     EndProperty
                     BeginProperty Column05 
                        ColumnWidth     =   720
                     EndProperty
                     BeginProperty Column06 
                        ColumnWidth     =   1005,165
                     EndProperty
                     BeginProperty Column07 
                        ColumnWidth     =   975,118
                     EndProperty
                  EndProperty
               End
            End
            Begin MSDataGridLib.DataGrid dbgProcessamentos 
               Height          =   1440
               Left            =   75
               TabIndex        =   35
               Top             =   405
               Width           =   4305
               _ExtentX        =   7594
               _ExtentY        =   2540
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
                  DataField       =   "CodigoProcessamento"
                  Caption         =   "Codigo Proc."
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
                  DataField       =   "Dataprocessamento"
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
                  DataField       =   "qtvendidos"
                  Caption         =   "Vendidos"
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
                  DataField       =   "qtdevolvidos"
                  Caption         =   "Devolvidos"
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
                     ColumnWidth     =   1049,953
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   989,858
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   794,835
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   900,284
                  EndProperty
               EndProperty
            End
         End
         Begin MSDataGridLib.DataGrid dbgItensRevendedor 
            Height          =   2295
            Left            =   75
            TabIndex        =   38
            Top             =   405
            Width           =   10050
            _ExtentX        =   17727
            _ExtentY        =   4048
            _Version        =   393216
            AllowUpdate     =   -1  'True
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
            ColumnCount     =   8
            BeginProperty Column00 
               DataField       =   "codigo"
               Caption         =   "Cod.Revenda"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "0"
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
            BeginProperty Column03 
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
            BeginProperty Column04 
               DataField       =   "referencia"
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
            BeginProperty Column05 
               DataField       =   "quantidade"
               Caption         =   "QTD"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###0.00"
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
                  Format          =   "##,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column07 
               DataField       =   "Total"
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
               MarqueeStyle    =   3
               BeginProperty Column00 
                  Locked          =   -1  'True
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column01 
                  Locked          =   -1  'True
                  ColumnWidth     =   884,976
               EndProperty
               BeginProperty Column02 
                  Locked          =   -1  'True
                  ColumnWidth     =   510,236
               EndProperty
               BeginProperty Column03 
                  Locked          =   -1  'True
                  ColumnWidth     =   3585,26
               EndProperty
               BeginProperty Column04 
                  Locked          =   -1  'True
                  ColumnWidth     =   1005,165
               EndProperty
               BeginProperty Column05 
                  Locked          =   -1  'True
                  ColumnWidth     =   599,811
               EndProperty
               BeginProperty Column06 
                  Locked          =   -1  'True
                  ColumnWidth     =   780,095
               EndProperty
               BeginProperty Column07 
                  Locked          =   -1  'True
                  ColumnWidth     =   945,071
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgItensEmProcessamento 
            Height          =   1590
            Left            =   60
            TabIndex        =   39
            Top             =   3075
            Width           =   11490
            _ExtentX        =   20267
            _ExtentY        =   2805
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
               DataField       =   "seq"
               Caption         =   "ITEM"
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
               DataField       =   "status"
               Caption         =   "Status"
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
               Caption         =   "QTD"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###0.00"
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
                  Format          =   "##,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column05 
               DataField       =   "Total"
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
            BeginProperty Column06 
               DataField       =   "CodigoRevenda"
               Caption         =   "Cod.Revenda"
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
               MarqueeStyle    =   2
               BeginProperty Column00 
                  ColumnWidth     =   615,118
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   5520,189
               EndProperty
               BeginProperty Column02 
                  Locked          =   -1  'True
                  ColumnWidth     =   959,811
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   720
               EndProperty
               BeginProperty Column04 
                  Locked          =   -1  'True
                  ColumnWidth     =   840,189
               EndProperty
               BeginProperty Column05 
                  Locked          =   -1  'True
                  ColumnWidth     =   945,071
               EndProperty
               BeginProperty Column06 
                  Locked          =   -1  'True
                  ColumnWidth     =   1065,26
               EndProperty
            EndProperty
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "[ ESPAÇO ] - MUDA STATUS"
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
            Height          =   315
            Left            =   3210
            TabIndex        =   46
            Top             =   5055
            Width           =   6075
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "PROCESSAR ITENS"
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
            Left            =   60
            TabIndex        =   40
            Top             =   2715
            Width           =   6075
         End
      End
      Begin Crystal.CrystalReport VISAO 
         Left            =   3375
         Top             =   5805
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowTitle     =   "REVENDA"
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Frame Frame3 
         Caption         =   "Recebimento"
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
         Height          =   5640
         Left            =   -74850
         TabIndex        =   22
         Top             =   435
         Width           =   11505
         Begin VB.CommandButton cmdRecibo 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Imprimir Recibo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1260
            Left            =   4980
            Picture         =   "frmRevenda.frx":4477
            Style           =   1  'Graphical
            TabIndex        =   49
            Top             =   4305
            Width           =   2190
         End
         Begin VB.CommandButton cmdDesfazerRecebimento 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Desfazer Recebimento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1260
            Left            =   2580
            Picture         =   "frmRevenda.frx":4762
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   4305
            Width           =   2355
         End
         Begin VB.CommandButton cmdRecebimento 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Realizar Recebimento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1260
            Left            =   195
            Picture         =   "frmRevenda.frx":8464
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   4320
            Width           =   2355
         End
         Begin VB.Frame Frame4 
            Caption         =   "Itens Pagos"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2820
            Left            =   165
            TabIndex        =   24
            Top             =   1470
            Width           =   11295
            Begin MSDataGridLib.DataGrid dbgItensPagos 
               Height          =   2250
               Left            =   135
               TabIndex        =   25
               Top             =   420
               Width           =   10995
               _ExtentX        =   19394
               _ExtentY        =   3969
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
               ColumnCount     =   8
               BeginProperty Column00 
                  DataField       =   "codigo"
                  Caption         =   "Cod.Revenda"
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
               BeginProperty Column03 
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
               BeginProperty Column04 
                  DataField       =   "referencia"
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
               BeginProperty Column05 
                  DataField       =   "quantidade"
                  Caption         =   "QTD"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   1
                     Format          =   "###0.00"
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
                     Format          =   "##,##0.00 "
                     HaveTrueFalseNull=   0
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   0
                  EndProperty
               EndProperty
               BeginProperty Column07 
                  DataField       =   "Total"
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
                  MarqueeStyle    =   3
                  BeginProperty Column00 
                     ColumnWidth     =   1200,189
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   975,118
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   510,236
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   4229,858
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   1005,165
                  EndProperty
                  BeginProperty Column05 
                     ColumnWidth     =   720
                  EndProperty
                  BeginProperty Column06 
                     ColumnWidth     =   1005,165
                  EndProperty
                  BeginProperty Column07 
                     ColumnWidth     =   975,118
                  EndProperty
               EndProperty
            End
         End
         Begin MSDataGridLib.DataGrid dbgFormaPagto 
            Height          =   960
            Left            =   5835
            TabIndex        =   23
            Top             =   435
            Width           =   5610
            _ExtentX        =   9895
            _ExtentY        =   1693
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
               DataField       =   "grupoforma"
               Caption         =   "Forma de Pagto"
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
               DataField       =   "valor"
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
                  ColumnWidth     =   3495,118
               EndProperty
               BeginProperty Column01 
                  Alignment       =   1
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgRecebimento 
            Height          =   960
            Left            =   180
            TabIndex        =   26
            Top             =   420
            Width           =   5610
            _ExtentX        =   9895
            _ExtentY        =   1693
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
               DataField       =   "codigo"
               Caption         =   "Codigo Rec."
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
               Caption         =   "Valor Pagto"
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
                  ColumnWidth     =   1484,787
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1635,024
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   1649,764
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame2 
         Enabled         =   0   'False
         Height          =   930
         Left            =   9090
         TabIndex        =   19
         Top             =   5385
         Width           =   2640
         Begin MSMask.MaskEdBox mskTotaisItens 
            Height          =   615
            Left            =   105
            TabIndex        =   20
            Top             =   210
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   1085
            _Version        =   393216
            BackColor       =   16777215
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
      End
      Begin VB.CommandButton cmdPesquisarUnificacao 
         BackColor       =   &H00FFFFFF&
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
         Height          =   1035
         Left            =   6630
         Picture         =   "frmRevenda.frx":C168
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   5175
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdGravaRevenda 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Efetivar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   7815
         Picture         =   "frmRevenda.frx":D992
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   5160
         Width           =   1095
      End
      Begin VB.CommandButton cmdRemoverItem 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Rem.Item"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1035
         Left            =   120
         Picture         =   "frmRevenda.frx":F4D4
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   5175
         Width           =   1095
      End
      Begin MSDataGridLib.DataGrid dbgItensRevenda 
         Height          =   4680
         Left            =   105
         TabIndex        =   4
         Top             =   405
         Width           =   11580
         _ExtentX        =   20426
         _ExtentY        =   8255
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         AllowAddNew     =   -1  'True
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
            DataField       =   "referencia"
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
         BeginProperty Column03 
            DataField       =   "quantidade"
            Caption         =   "QTD"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "###0.00"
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
               Format          =   "##,##0.00 "
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "desconto"
            Caption         =   "Desconto"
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
         BeginProperty Column06 
            DataField       =   "Total"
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
               ColumnWidth     =   615,118
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4589,858
            EndProperty
            BeginProperty Column02 
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   720
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1110,047
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1244,976
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1230,236
            EndProperty
         EndProperty
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "TOTAL DOS ITENS"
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
         Left            =   9075
         TabIndex        =   11
         Top             =   5085
         Width           =   2655
      End
   End
   Begin VB.Frame fraRevenda 
      Caption         =   "DADOS DA REVENDA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1380
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   4380
      Begin MSMask.MaskEdBox mskData 
         Height          =   315
         Left            =   1575
         TabIndex        =   3
         Top             =   990
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dcVendedor 
         Height          =   315
         Left            =   1575
         TabIndex        =   2
         Top             =   645
         Width           =   2640
         _ExtentX        =   4657
         _ExtentY        =   556
         _Version        =   393216
         Enabled         =   0   'False
         Style           =   2
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dcVendedorLoja 
         Height          =   315
         Left            =   1575
         TabIndex        =   1
         Top             =   270
         Width           =   2640
         _ExtentX        =   4657
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin VB.Label Label3 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " VENDEDOR"
         Height          =   315
         Left            =   195
         TabIndex        =   47
         Top             =   270
         Width           =   1380
      End
      Begin VB.Label Label2 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " DATA"
         Height          =   315
         Left            =   195
         TabIndex        =   7
         Top             =   990
         Width           =   1365
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   " REVENDEDOR"
         Height          =   315
         Left            =   195
         TabIndex        =   5
         Top             =   645
         Width           =   1380
      End
   End
   Begin VB.Frame fraTotais 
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
      Left            =   4440
      TabIndex        =   8
      Top             =   330
      Width           =   2715
      Begin MSMask.MaskEdBox mskSaldoDevedor 
         Height          =   720
         Left            =   105
         TabIndex        =   9
         Top             =   180
         Width           =   2520
         _ExtentX        =   4445
         _ExtentY        =   1270
         _Version        =   393216
         BackColor       =   16711680
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$#,##0.00;R$#,##0.00"
         PromptChar      =   "_"
      End
   End
   Begin VB.Label lblTituloSaldo 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "SALDO REVENDEDOR (1+2)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4440
      TabIndex        =   21
      Top             =   75
      Width           =   2715
   End
End
Attribute VB_Name = "frmRevenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Revenda_ValorAReceber As Currency
Public Revenda_ValorComissao As Currency
Public nCodigoRevendaAtual As Double
Public Processo_Concluido As Boolean
Public nCodigoRecebimento As Double
Private rstItensRevenda As New ADODB.Recordset
Private rstItensEmProcessamento As New ADODB.Recordset
Private bActiveForm As Boolean
Private nFilialVenda As Integer
Private DaoRevenda As New DAO_DinnamuS.conexao
Private cControleCX As String
Private nCodigoCaixa As Double
Private nObjetoCaixa As Double

Private Sub cmdGravar_Click()
End Sub

Private Sub cmdPesquisar_Click()

End Sub

Private Sub cmdDesfazerProcessamento_Click()
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgProcessamentos.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If MsgBox("Confirma a cancelamento do procedimento", vbQuestion + vbYesNo) = vbYes Then
            Dim nCodigoProcessamento As Double
            If Revenda_ProcessarItens_Cancelar(.Fields("codigoprocessamento").Value, .Fields("CodigoRevendedor").Value, Form1.lojaAtual.Recordset.Fields("codigo").Value, nFilialVenda, CDbl(TratarNulo(.Fields("codigorecebimento").Value, "0")), IIf(IsNull(.Fields("prestouconta").Value), 0, .Fields("prestouconta").Value), IIf(IsNull(.Fields("comissao").Value), 0, .Fields("comissao").Value)) Then
               AtualizarDadosRevendedor dcVendedor.BoundText
               dbgProcessamentos_RowColChange 0, 0
               MsgBox "Procedimento cancelado com sucesso!", vbInformation
            Else
                MsgBox "Não foi possivel cancelar o procedimento", vbExclamation
            End If
        End If
     End If
End With




Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDesfazerRecebimento_Click()
On Error GoTo sdkjskdj
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgRecebimento.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
       Dim rstTmpItensPagos As New ADODB.Recordset
       Set rstTmpItensPagos.DataSource = dbgItensPagos.DataSource
       If rstTmpItensPagos.RecordCount > 0 Then
          MsgBox "O recebimento possue(m) item(s) pago(s). Cancele o procedimento e o recebimento sera extornado", vbExclamation
          Exit Sub
       End If
        If MsgBox("Confirma a exclusão do recebimento ?", vbQuestion + vbYesNo) = vbYes Then
           Dim nPrestouConta As Currency
           Dim rstDadosRec As New ADODB.Recordset
           
           Set rstDadosRec = DaoRevenda.GerarResultSet("select isnull(prestouconta,0) prestouconta from revenda_processamento where codigorecebimento=" & .Fields("codigo").Value)
           If rstDadosRec.RecordCount > 0 Then
               nPrestouConta = rstDadosRec.Fields("prestouconta").Value
           End If
           If Revenda_DesfazerRecebimento(.Fields("codigo").Value, Form1.lojaAtual.Recordset.Fields("codigo").Value, .Fields("valor").Value, CDbl(dcVendedor.BoundText), nPrestouConta) Then
               AtualizarDadosRevendedor dcVendedor.BoundText
               MsgBox "RECEBIMENTO CANCELADO COM SUCESSO", vbInformation
               
           Else
                MsgBox "Não foi possível cancelar o recebimento", vbExclamation
           End If
        End If
     End If
End With



Exit Sub
sdkjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdDevolverItem_Click()
On Error GoTo skjskdjsk

Dim rstTmp As New ADODB.Recordset
Dim nCodigoRevendedor As Double
Set rstTmp = dbgItensEmProcessamento.DataSource

nCodigoRevendedor = IIf(IsNumeric(dcVendedor.BoundText), CDbl(dcVendedor.BoundText), 0)


If MsgBox("Confirma o processamentos dos itens selecionados?", vbYesNo + vbQuestion, "Processamento de Itens") = vbYes Then
    If nCodigoRevendedor > 0 And rstTmp.RecordCount > 0 Then
        Dim nCodigoProcessamento As Double
        nCodigoProcessamento = Revenda_ProcessarItens(dcVendedor.BoundText, rstTmp, Form1.lojaAtual.Recordset.Fields("codigo").Value, nFilialVenda, dbgItensRevendedor.DataSource, CDbl(dcVendedorLoja.BoundText))
        If nCodigoProcessamento > 0 Then
            rstTmp.UpdateBatch adAffectAllChapters
            AtualizarDadosRevendedor nCodigoRevendedor
            Set dbgItensRevendedor.DataSource = PesquisarRevendas(CDbl(dcVendedor.BoundText))
            LimparProcessamento
            SSTab1_Click 1
            MsgBox "Procedimento realizado com sucesso", vbInformation
            
            If MsgBox("Deseja imprimir o comprovante desta operação?", vbQuestion + vbYesNo) = vbYes Then
               Revenda_Processamento_Imprimir nCodigoProcessamento
            End If
            
        Else
            MsgBox "Não foi possível realizar o procedimento solicitado", vbExclamation
        End If
    
    End If
End If


Exit Sub
skjskdjsk:
MsgBox Err.Description
End Sub
Sub LimparProcessamento()
On Error GoTo kjdfkdjk

Set rstItensEmProcessamento = New ADODB.Recordset
Set rstItensEmProcessamento = rstItensProcessamento_get

Set dbgItensEmProcessamento.DataSource = rstItensEmProcessamento
Set dbgItensRevendedor.DataSource = Nothing

Exit Sub
kjdfkdjk:
MsgBox Err.Description
End Sub
Private Sub cmdGravaRevenda_Click()
On Error GoTo dkjfdkjfk

Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dbgItensRevenda.DataSource
   If rstTmp.RecordCount = 0 Then
      Exit Sub
   End If

If MsgBox("Confirma o registro da Revenda?", vbQuestion + vbYesNo) = vbYes Then
    nCodigoRevendaAtual = 0
   
   If ProcessarRevenda(nFilialVenda, Form1.lojaAtual.Recordset.Fields("codigo").Value, mskData, CInt(dcVendedor.BoundText), rstItensRevenda, cControleCX, CDbl(nObjetoCaixa), CDbl(nCodigoCaixa), CDbl(dcVendedorLoja.BoundText)) Then
      
      MsgBox "Revenda realizada com sucesso", vbInformation
      
      Dim nCodigoRevendedor As Double, nCodigoVendedor As Double
      nCodigoRevendedor = dcVendedor.BoundText
      nCodigoVendedor = dcVendedorLoja.BoundText
      
      LimparRevenda
      
      dcVendedor.BoundText = nCodigoRevendedor
      
      dcVendedorLoja.BoundText = nCodigoVendedor
      
      If MsgBox("Deseja imprimir a revenda?", vbQuestion + vbYesNo) = vbYes Then
         Revenda_Imprimir nCodigoRevendaAtual
      End If
      
      'Set dbgItensRevenda.DataSource = Nothing
      
   Else
      MsgBox "Não foi possível realizar a revenda", vbExclamation
   End If
End If

Exit Sub
dkjfdkjfk:
MsgBox Err.Description

End Sub

Private Sub cmdImprimir_Click()
On Error GoTo sdkjskjdk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgItensRevendedor.DataSource
With rstTmp
    If .AbsolutePosition > 0 Then
        Revenda_Imprimir .Fields("codigo").Value
    End If
End With

Exit Sub
sdkjskjdk:
MsgBox Err.Description
End Sub

Private Sub cmdImprimirComprovanteProcessamento_Click()
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgProcessamentos.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        Revenda_Processamento_Imprimir .Fields("codigoprocessamento").Value
     End If
End With




Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdLerCodigo_Click()
On Error GoTo sdskdjsk


Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItensRevendedor.DataSource

If rstTmp.RecordCount > 0 Then
    frmRevendaPegarCodigo.Show 1
End If


Exit Sub
sdskdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdLimpar_Click()
On Error GoTo fkjskdjsk

If rstItensRevenda.RecordCount > 0 Or mskSaldoDevedor <> "0" Then

    If MsgBox("Confirma a limpeza da revenda ?", vbYesNo + vbQuestion) = vbYes Then

        LimparRevenda
        LimparProcessamento
        
        SSTab1.Tab = 0
        dcVendedorLoja.SetFocus
    End If

End If


Exit Sub
fkjskdjsk:
MsgBox Err.Description
End Sub
Function LimparRevenda() As Boolean
On Error GoTo fkjskdjsk

With rstItensRevenda
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                .Delete
                .MoveNext
        Wend
     End If
End With
mskSaldoDevedor = ""

dcVendedor.BoundText = "0"

dcVendedorLoja.BoundText = "0"
TotalizarItens

Exit Function
fkjskdjsk:
MsgBox Err.Description

End Function

Private Function ChamarRecebimento(nValor As Currency) As Boolean
On Error GoTo dsdksjdk

        FormasPG.Revenda_nValorVendido = 0
        If nValor > 0 Then
            Dim nComissao As Currency
            
            nComissao = DaoRevenda.GerarResultSet("select isnull(comissao ,0) comissao from revendedor where codigo=" & dcVendedor.BoundText).Fields("comissao").Value
            
            Revenda_ValorAReceber = 0
            frmRevenda_CalcularComissao.lblRevendedor = dcVendedor
            frmRevenda_CalcularComissao.mskValorRecebimento = nValor
            frmRevenda_CalcularComissao.mskComissao = nComissao
            frmRevenda_CalcularComissao.Show 1
            
            FormasPG.Revenda_nValorVendido = nValor
            
            If Revenda_ValorAReceber = 0 Then
                Exit Function
            Else
                nValor = Revenda_ValorAReceber
            End If
        Else
            FormasPG.Revenda_nValorVendido = nValor
        End If
        
        
        
        FormasPG.Revenda_PrestouConta = Revenda_ValorAReceber
        
        FormasPG.nFilial = nFilialVenda
        'FormasPG.vCodigoControle = -Val(Replace(doc, "D", ""))
        FormasPG.nCodigoVendedorRevenda = dcVendedorLoja.BoundText
        FormasPG.cParcela = ""
        FormasPG.vValorPG = nValor
        FormasPG.vDataPG = date
        FormasPG.nCodigoRevendedor = dcVendedor.BoundText
        FormasPG.vCodCliente = dcVendedor.BoundText
        FormasPG.vNomeCliente = dcVendedor
        FormasPG.vFormulario = "frmRevenda"
        FormasPG.Cod_Controle_Caixa = cControleCX
        FormasPG.Cod_Objeto_Caixa = nObjetoCaixa
        FormasPG.Cod_Operador_Caixa = nCodigoCaixa
        
        FormasPG.Show 1
        
        AtualizarDadosRevendedor dcVendedor.BoundText
        
        If Processo_Concluido = False Then
            cmdRecebimento.SetFocus
            Exit Function
        End If
        
Exit Function
dsdksjdk:
MsgBox Err.Description

        
End Function

Private Sub cmdRecebimento_Click()
nCodigoRecebimento = 0
ChamarRecebimento 0

If nCodigoRecebimento > 0 Then
    If MsgBox("Deseja imprimir o recibo desta operação?", vbQuestion + vbYesNo) = vbYes Then
        Revenda_Recibo_Imprimir nCodigoRecebimento
    End If
End If

End Sub

Private Sub cmdRecibo_Click()
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgRecebimento.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        Revenda_Recibo_Imprimir .Fields("codigo").Value
     End If
End With




Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdRemoverItem_Click()
On Error GoTo sdjskd
If rstItensRevenda.AbsolutePosition > 0 Then
    If MsgBox("Confirma a exclusão do Item [" & rstItensRevenda.Fields("seq").Value & "] ?", vbQuestion + vbYesNo) = vbYes Then
        rstItensRevenda.Delete
        TotalizarItens
        ResequenciarItens
    End If
End If


Exit Sub
sdjskd:
MsgBox Err.Description

End Sub

Private Sub cmdTransferir_Click()
On Error GoTo kjkdjks




Exit Sub
kjkdjks:
MsgBox Err.Description

End Sub

Private Sub cmdRemoverItemProcessamento_Click()
On Error GoTo sdjskd
If rstItensEmProcessamento.AbsolutePosition > 0 Then
    If MsgBox("Confirma a exclusão do Item [" & rstItensEmProcessamento.Fields("seq").Value & "] ?", vbQuestion + vbYesNo) = vbYes Then
        rstItensEmProcessamento.Delete
        'TotalizarIten
        ResequenciarItensProcessamento
        If rstItensEmProcessamento.RecordCount > 0 Then
            rstItensEmProcessamento.MoveFirst
        End If
    End If
End If


Exit Sub
sdjskd:
MsgBox Err.Description

End Sub

Private Sub cmdTransferirItem_Click()
On Error GoTo skdjskjd
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItensRevendedor.DataSource
'Set rstTmpProcessamento = dbgItensEmProcessamento.DataSource

If rstTmp.AbsolutePosition > 0 Then
   If Not TransferirItensParaProcessamento(rstTmp) Then
     MsgBox "Item ja incluido na lista", vbExclamation
   End If
End If

Exit Sub
skdjskjd:
MsgBox Err.Description
End Sub
Function Revenda_IncluirItemParaOProcessamento(rstItensEmProcessamentoAtual As ADODB.Recordset, rstItem As ADODB.Recordset, nQuantidade As Currency, cStatus As String) As ADODB.Recordset
On Error GoTo dkjsdk

rstItensEmProcessamentoAtual.AddNew
rstItensEmProcessamentoAtual.Fields("seq").Value = rstItem.Fields("seq").Value
rstItensEmProcessamentoAtual.Fields("codprod").Value = rstItem.Fields("codprod").Value
rstItensEmProcessamentoAtual.Fields("descricao").Value = rstItem.Fields("descricao").Value
If nQuantidade = 0 Then
    rstItensEmProcessamentoAtual.Fields("quantidade").Value = rstItem.Fields("quantidade").Value
    rstItensEmProcessamentoAtual.Fields("preco").Value = rstItem.Fields("preco").Value
    'rstItensEmProcessamento.Fields("desconto").Value = rstItem.Fields("desconto").Value
    rstItensEmProcessamentoAtual.Fields("total").Value = rstItem.Fields("total").Value
Else
    rstItensEmProcessamentoAtual.Fields("quantidade").Value = nQuantidade
    rstItensEmProcessamentoAtual.Fields("preco").Value = rstItem.Fields("preco").Value
    'rstItensEmProcessamento.Fields("desconto").Value = rstItem.Fields("desconto").Value
    rstItensEmProcessamentoAtual.Fields("total").Value = Round2(nQuantidade * rstItem.Fields("preco").Value, 2)
End If
rstItensEmProcessamentoAtual.Fields("ChaveUnicaItemRevendedor").Value = rstItem.Fields("idunico").Value
rstItensEmProcessamentoAtual.Fields("codigorevenda").Value = rstItem.Fields("codigo").Value
rstItensEmProcessamentoAtual.Fields("STATUS").Value = cStatus
'rstItensEmProcessamento.Fields.Append "ChaveUnicaItemRevendedor", adInteger, 20, adFldIsNullable
'rstItensEmProcessamento.Fields.Append "CodigoRevendaDoItem", adInteger, 20, adFldIsNullable
rstItensEmProcessamentoAtual.UpdateBatch adAffectAllChapters

'ResequenciarItensProcessamento
If rstItensEmProcessamentoAtual.AbsolutePosition > 0 Then
    rstItensEmProcessamentoAtual.MoveLast
End If

Set Revenda_IncluirItemParaOProcessamento = rstItensEmProcessamentoAtual

Exit Function
dkjsdk:
MsgBox Err.Description

End Function
Function TransferirItensParaProcessamento(rstItem As ADODB.Recordset, Optional nQuantidade As Currency) As Boolean
On Error GoTo skdjskjd

Dim rstTmpProcessamento As New ADODB.Recordset

Set rstTmpProcessamento = dbgItensEmProcessamento.DataSource

With rstItem

    If rstTmpProcessamento.RecordCount > 0 Then
        rstTmpProcessamento.MoveFirst
        rstTmpProcessamento.Find "ChaveUnicaItemRevendedor=" & rstItem.Fields("idunico").Value
    End If
    
    'If Not rstTmpProcessamento.EOF And rstTmpProcessamento.RecordCount > 0 Then
        'MsgBox "O item ja foi incluido na lista", vbExclamation
        'TransferirItensParaProcessamento = False
        'Exit Function
    'End If

    If .AbsolutePosition > 0 Then
        Set rstItensEmProcessamento = Revenda_IncluirItemParaOProcessamento(rstItensEmProcessamento, rstItem, nQuantidade, "VENDIDO")
        
        Set dbgItensEmProcessamento.DataSource = rstItensEmProcessamento
    End If
End With

TransferirItensParaProcessamento = True

Exit Function
skdjskjd:
MsgBox Err.Description

End Function

Private Sub Command1_Click()

End Sub

Private Sub cmdTransferirItemTodos_Click()
On Error GoTo skdjskjd
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItensRevendedor.DataSource
'Set rstTmpProcessamento = dbgItensEmProcessamento.DataSource

If rstTmp.AbsolutePosition > 0 Then
   With rstTmp
        .MoveFirst
        While Not .EOF
            TransferirItensParaProcessamento rstTmp
            'If Not TransferirItensParaProcessamento(rstTmp) Then
            '    MsgBox "Item ja incluido na lista", vbExclamation
            'End 'If
           .MoveNext
        Wend
   End With
End If

Exit Sub
skdjskjd:
MsgBox Err.Description

End Sub

Private Sub dbgItensEmProcessamento_KeyPress(KeyAscii As Integer)
On Error GoTo skdjskjk

If KeyAscii = 13 And rstItensEmProcessamento.AbsolutePosition > 0 Then
   If dbgItensEmProcessamento.Col >= 0 Then
        SendKeys "{right}+{left}"
        rstItensEmProcessamento.UpdateBatch adAffectAllChapters
        
        If dbgItensEmProcessamento.Columns(dbgItensEmProcessamento.Col).DataField = "descricao" Then
           'Dim pProduto As New Produto
           'If dbgItensEmProcessamento.Text = "" Then
           '   Exit Sub
           'End If
           'Set pProduto = PesquisarProduto(dbgItensEmProcessamento.Text)
            '
           'If pProduto.CP_Codigo > 0 Then
           '   If Not IncluirItemEmProcessamento(pProduto) Then
           '      rstItensEmProcessamento.Delete
           '      MsgBox "Não foi possível incluir o item", vbExclamation
           '      Exit Sub
           '   End If
           'Else
           '    'MsgBox "Não foi possível localizar o Item", vbExclamation
           '    dbgItensEmProcessamento.Col = 0
           '    SendKeys "{right}"
           '    Exit Sub
           'End If
        End If
   End If
   SendKeys "{right}"
   
    
End If

Exit Sub
skdjskjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgItensEmProcessamento_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skdjskjdk

If KeyCode = 32 Then
    If dbgItensEmProcessamento.Col >= 0 Then
        If LCase(dbgItensEmProcessamento.Columns(dbgItensEmProcessamento.Col).DataField) = "status" Then
            Dim rstTmp As New ADODB.Recordset
            Dim cStatus As String
            Set rstTmp = dbgItensEmProcessamento.DataSource
            If rstTmp.AbsolutePosition > 0 Then
                cStatus = IIf(IsNull(rstTmp.Fields("status").Value), "VENDIDO", rstTmp.Fields("status").Value)
                If cStatus = "VENDIDO" Then
                       cStatus = "DEVOLVER"
                Else
                    cStatus = "VENDIDO"
                End If
                rstTmp.Fields("status").Value = cStatus
                Dim nCol As Integer
                nCol = dbgItensEmProcessamento.Col
                rstTmp.UpdateBatch adAffectAllChapters
                Set dbgItensEmProcessamento.DataSource = rstTmp
                dbgItensEmProcessamento.Col = nCol
            End If
        End If
    End If
End If

If rstItensEmProcessamento.AbsolutePosition > 0 Then
    With rstItensEmProcessamento
         Dim nPreco As Currency, nQt As Currency, nDesconto As Currency
         nPreco = IIf(IsNull(rstItensEmProcessamento.Fields("preco").Value), 0, rstItensEmProcessamento.Fields("preco").Value)
         nQt = IIf(IsNull(rstItensEmProcessamento.Fields("quantidade").Value), 0, rstItensEmProcessamento.Fields("quantidade").Value)
         nDesconto = IIf(IsNull(rstItensEmProcessamento.Fields("desconto").Value), 0, rstItensEmProcessamento.Fields("desconto").Value)
         rstItensEmProcessamento.Fields("total").Value = Round2(nPreco * nQt, 2) - Round2(nDesconto, 2)
         rstItensEmProcessamento.UpdateBatch adAffectAllChapters
         'TotalizarItens
    End With
End If



Exit Sub
skdjskjdk:
MsgBox Err.Description
'Resume Next

End Sub

Private Sub dbgItensEmProcessamento_OnAddNew()
On Error GoTo dksdkjsk
'If rstItensRevenda_get.RecordCount = 1 Then
rstItensProcessamento_get.AddNew
'Else
    'Exit Sub
'End If
If rstItensEmProcessamento.RecordCount > 1 Then
    rstItensEmProcessamento.MovePrevious
    If rstItensEmProcessamento.Fields("descricao").Value = "" Then
       rstItensEmProcessamento.MoveNext
       rstItensEmProcessamento.Delete
       Exit Sub
    Else
       rstItensEmProcessamento.MoveNext
    End If
End If

If rstItensEmProcessamento.AbsolutePosition > 0 Then
    
   If rstItensEmProcessamento.AbsolutePosition = 1 Then
      rstItensEmProcessamento.Fields("seq").Value = 1
   Else
      Dim nSEq As Integer
      
      rstItensEmProcessamento.MovePrevious
      nSEq = rstItensEmProcessamento.Fields("seq").Value + 1
      rstItensEmProcessamento.MoveNext
      rstItensEmProcessamento.Fields("seq").Value = nSEq
      
   End If
   rstItensEmProcessamento.UpdateBatch adAffectAllChapters
End If
    
Set dbgItensEmProcessamento.DataSource = rstItensEmProcessamento
Exit Sub
dksdkjsk:
MsgBox Err.Description

End Sub

Private Sub dbgItensEmProcessamento_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dhshdjh
If dbgItensEmProcessamento.Col >= 0 Then
   If LCase(dbgItensEmProcessamento.Columns(dbgItensEmProcessamento.Col).DataField) = "seq" Then
      SendKeys "{right}"
   
   ElseIf LCase(dbgItensEmProcessamento.Columns(dbgItensEmProcessamento.Col).DataField) = "total" Or _
          LCase(dbgItensEmProcessamento.Columns(dbgItensEmProcessamento.Col).DataField) = "codigorevendadoitem" Then
             SendKeys "{down}"
             dbgItensEmProcessamento.Col = 0
   End If
End If

Exit Sub
dhshdjh:
MsgBox Err.Description

End Sub

Private Sub dbgItensRevenda_KeyPress(KeyAscii As Integer)
On Error GoTo skdjskjk

If KeyAscii = 13 And rstItensRevenda.AbsolutePosition > 0 Then
   If dbgItensRevenda.Col >= 0 Then
        SendKeys "{right}+{left}"
        rstItensRevenda.UpdateBatch adAffectAllChapters
        
        If dbgItensRevenda.Columns(dbgItensRevenda.Col).DataField = "descricao" Then
           Dim pProduto As New Produto
           If dbgItensRevenda.Text = "" Then
              Exit Sub
           End If
           Set pProduto = PesquisarProduto(dbgItensRevenda.Text)
           
           If pProduto.CP_Codigo > 0 Then
              If Not IncluirItem(pProduto) Then
                 rstItensRevenda.Delete
                 MsgBox "Não foi possível incluir o item", vbExclamation
                 Exit Sub
              Else
                                 
                 
              End If
           Else
               MsgBox "Não foi possível localizar o Item", vbExclamation
               dbgItensRevenda.Col = 0
               SendKeys "{home}+{right}"
               Exit Sub
           End If
        End If
        If dbgItensRevenda.Col = 1 Then
            SendKeys "{enter}"
            MsgBox ""
            dbgItensRevenda.Columns(1).Value = pProduto.CP_Nome
            dbgItensRevenda.Refresh
        End If
   End If
   SendKeys "{right}"
   'dbgItensRevenda.Text = pProduto.CP_Nome
    
End If

Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub
Function IncluirItem(pProduto As Produto) As Boolean
On Error GoTo kdfjdkjfk
'rstItensRevenda.Fields("seq").Value = 1
rstItensRevenda.Fields("referencia").Value = pProduto.IG_Referencia
rstItensRevenda.Fields("codprod").Value = pProduto.IG_ChaveUnica
rstItensRevenda.Fields("descricao").Value = pProduto.CP_Nome
rstItensRevenda.Fields("quantidade").Value = 1
rstItensRevenda.Fields("preco").Value = pProduto.ITP_PrecoVenda
rstItensRevenda.Fields("desconto").Value = 0
rstItensRevenda.Fields("total").Value = pProduto.ITP_PrecoVenda
rstItensRevenda.UpdateBatch adAffectAllChapters

IncluirItem = True

Exit Function
kdfjdkjfk:
MsgBox Err.Description

End Function
Function IncluirItemEmProcessamento(pProduto As Produto) As Boolean
On Error GoTo kdfjdkjfk

rstItensEmProcessamento.Fields("referencia").Value = pProduto.IG_Referencia
rstItensEmProcessamento.Fields("codprod").Value = pProduto.IG_ChaveUnica
rstItensEmProcessamento.Fields("descricao").Value = pProduto.CP_Nome
rstItensEmProcessamento.Fields("quantidade").Value = 1
rstItensEmProcessamento.Fields("preco").Value = pProduto.ITP_PrecoVenda
rstItensEmProcessamento.Fields("desconto").Value = 0
rstItensEmProcessamento.Fields("total").Value = pProduto.ITP_PrecoVenda
rstItensEmProcessamento.Fields("status").Value = "VENDIDO"

rstItensEmProcessamento.UpdateBatch adAffectAllChapters

ResequenciarItensProcessamento
Dim nCol As Integer

nCol = dbgItensEmProcessamento.Col
rstItensEmProcessamento.MoveLast
Set dbgItensEmProcessamento.DataSource = rstItensEmProcessamento
dbgItensEmProcessamento.Col = nCol
IncluirItemEmProcessamento = True

Exit Function
kdfjdkjfk:
MsgBox Err.Description

End Function

Private Sub dbgItensRevenda_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo dkjsdkjsk


If rstItensRevenda.AbsolutePosition > 0 Then
    With rstItensRevenda
         Dim nPreco As Currency, nQt As Currency, nDesconto As Currency
         nPreco = IIf(IsNull(rstItensRevenda.Fields("preco").Value), 0, rstItensRevenda.Fields("preco").Value)
         nQt = IIf(IsNull(rstItensRevenda.Fields("quantidade").Value), 0, rstItensRevenda.Fields("quantidade").Value)
         nDesconto = IIf(IsNull(rstItensRevenda.Fields("desconto").Value), 0, rstItensRevenda.Fields("desconto").Value)
         rstItensRevenda.Fields("total").Value = Round2(nPreco * nQt, 2) - Round2(nDesconto, 2)
         rstItensRevenda.UpdateBatch adAffectAllChapters
         TotalizarItens
    End With
End If



Exit Sub
dkjsdkjsk:
MsgBox Err.Description
End Sub
Function TotalizarItens()
On Error GoTo kdjskdjk
Dim nTotalRevenda As Currency
Dim rstTmp As New ADODB.Recordset
Set rstTmp = CopiarRecordset(rstItensRevenda)
With rstTmp
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
               nTotalRevenda = nTotalRevenda + .Fields("total").Value
              .MoveNext
        Wend
    End If
    mskTotaisItens = nTotalRevenda
End With

Exit Function
kdjskdjk:
MsgBox Err.Description
End Function


Private Sub dbgItensRevenda_OnAddNew()
On Error GoTo dksdkjsk
'If rstItensRevenda_get.RecordCount = 1 Then
    rstItensRevenda_get.AddNew
'Else
    'Exit Sub
'End If
If rstItensRevenda.RecordCount > 1 Then
    rstItensRevenda.MovePrevious
    If rstItensRevenda.Fields("descricao").Value = "" Then
       rstItensRevenda.MoveNext
       rstItensRevenda.Delete
       Exit Sub
    Else
       rstItensRevenda.MoveNext
    End If
End If

If rstItensRevenda.AbsolutePosition > 0 Then
    
   If rstItensRevenda.AbsolutePosition = 1 Then
      rstItensRevenda.Fields("seq").Value = 1
   Else
      Dim nSEq As Integer
      
      rstItensRevenda.MovePrevious
      nSEq = rstItensRevenda.Fields("seq").Value + 1
      rstItensRevenda.MoveNext
      rstItensRevenda.Fields("seq").Value = nSEq
      
   End If
   rstItensRevenda_get.UpdateBatch adAffectAllChapters
End If
    
Exit Sub
dksdkjsk:
MsgBox Err.Description

End Sub

Private Sub dbgItensRevenda_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dhshdjh
If dbgItensRevenda.Col >= 0 Then
   If LCase(dbgItensRevenda.Columns(dbgItensRevenda.Col).DataField) = "seq" Then
      SendKeys "{right}"
   ElseIf LCase(dbgItensRevenda.Columns(dbgItensRevenda.Col).DataField) = "referencia" Then
          If LastCol = 1 Then
             SendKeys "{right}"
          Else
             SendKeys "{left}"
          End If
   ElseIf LCase(dbgItensRevenda.Columns(dbgItensRevenda.Col).DataField) = "total" Then
          SendKeys "{down}"
          dbgItensRevenda.Col = 0
   End If

End If

Exit Sub
dhshdjh:
MsgBox Err.Description
End Sub

Private Sub dbgItensRevendedor_KeyPress(KeyAscii As Integer)
On Error GoTo skfjdkjk

'If KeyAscii = 32 Then
'    Dim rstTmp As New ADODB.Recordset
'    Dim cStatus As String
'    Set rstTmp = dbgItensRevendedor.DataSource
'    If rstTmp.AbsolutePosition > 0 Then
'    cStatus = IIf(IsNull(rstTmp.Fields("nomemov").Value), "MANTER", rstTmp.Fields("nomemov").Value)
'
'    If cStatus = "MANTER" Then
'       cStatus = "VENDIDO"
''    ElseIf cStatus = "VENDIDO" Then
'           cStatus = "DEVOLVER"
'    Else
'        cStatus = "MANTER"
'    End If
'    dbgItensRevendedor.Columns("QTD OP").Locked = True
'    rstTmp.Fields("nomemov").Value = cStatus
'    rstTmp.Fields("codmov").Value = rstTmp.Fields("quantidade").Value
'    dbgItensRevendedor.Columns("QTD OP").Locked = False
'    Dim nCol As Integer
'    nCol = dbgItensRevendedor.Col
'    rstTmp.UpdateBatch adAffectAllChapters
'    Set dbgItensRevendedor.DataSource = rstTmp
'    dbgItensRevendedor.Col = nCol
'    End If
'End If
Exit Sub
skfjdkjk:
MsgBox Err.Description
'Resume Next
End Sub

Private Sub dbgItensRevendedor_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo aksjdkajsdk

If dbgItensRevendedor.Col >= 0 Then
If UCase(dbgItensRevendedor.Columns(dbgItensRevendedor.Col).DataField) = "CODMOV" Then
   Dim nQTDOp As Currency
   Dim nQTDDisponivel As Currency
   'If IsNumeric(dbgItensRevendedor.Columns(dbgItensRevendedor.Col).Value) Then
       Dim rstTmp As New ADODB.Recordset
       
       Set rstTmp = dbgItensRevendedor.DataSource
       
       If IsNull(rstTmp.Fields("codmov").Value) Then
          nQTD = 0
       Else
          nQTD = CCur(rstTmp.Fields("codmov").Value)
       End If
       
       nQTDDisponivel = CCur(dbgItensRevendedor.Columns("qtd").Value)
       
       If nQTD <= 0 Or nQTD >= 99999 Then
           MsgBox "A Quantidade informada é inválida [1-99999]", vbExclamation
           dbgItensRevendedor.Columns(dbgItensRevendedor.Col).Value = nQTDDisponivel
           rstTmp.UpdateBatch adAffectAllChapters
       Else
           If UCase(rstTmp.Fields("nomemov").Value) = "VENDIDO" Then
              If nQTD > nQTDDisponivel Then
                 MsgBox "A Quantidade informada é superior a disponível", vbExclamation, "Vender"
                 dbgItensRevendedor.Columns(dbgItensRevendedor.Col).Value = nQTDDisponivel
                 rstTmp.UpdateBatch adAffectAllChapters
              End If
           End If
       End If
   'End If
End If
End If

Exit Sub
aksjdkajsdk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub dbgItensRevendedor_Validate(Cancel As Boolean)
'MsgBox "teste"
End Sub

Private Sub dbgProcessamentos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjsk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgProcessamentos.DataSource
If rstTmp.AbsolutePosition > 0 Then
    Set dbgItensDevolvidos.DataSource = PesquisarRevendas_Devolucoes(rstTmp.Fields("codigoprocessamento").Value)
    
    Set dbgItensVendidos.DataSource = PesquisarRevendas_Vendidos(rstTmp.Fields("codigoprocessamento").Value)
Else
    Set dbgItensDevolvidos.DataSource = Nothing
    Set dbgItensVendidos.DataSource = Nothing
End If

dbgItensDevolvidos.Refresh
dbgItensVendidos.Refresh
Exit Sub

skdjsk:
MsgBox Err.Description
End Sub

Private Sub dbgRecebimento_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo djskdjsk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgRecebimento.DataSource

If rstTmp.AbsolutePosition > 0 Then
    Set dbgFormaPagto.DataSource = Revenda_Rebimento_Pagtoorc(rstTmp.Fields("codigo").Value)
    
    Set dbgItensPagos.DataSource = Revenda_PesquisarItensPagos(rstTmp.Fields("codigo").Value)
Else
    Set dbgFormaPagto.DataSource = Nothing
    dbgFormaPagto.Refresh
    Set dbgItensPagos.DataSource = Nothing
    dbgItensPagos.Refresh
End If

Exit Sub
djskdjsk:
MsgBox Err.Description
End Sub

Private Sub dcVendedor_Change()
On Error GoTo dsdjsk
 
If IsNumeric(dcVendedor.BoundText) Then
   AtualizarDadosRevendedor (CDbl(dcVendedor.BoundText))
   If dcVendedor.BoundText = "0" Then
      SSTab1.Enabled = False
   Else
    SSTab1.Enabled = True
   End If
Else
 Set dbgItensRevendedor.DataSource = Nothing
 
End If


Exit Sub
dsdjsk:
MsgBox Err.Description
End Sub

Private Sub dcVendedorLoja_Change()
On Error GoTo dsdjsk
 
If IsNumeric(dcVendedorLoja.BoundText) Then
   
   If dcVendedorLoja.BoundText = "0" Then
      dcVendedor.Enabled = False
      LimparProcessamento
      LimparRevenda
      SSTab1.Tab = 0
   Else
      dcVendedor.Enabled = True
   End If
End If


Exit Sub
dsdjsk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
If Not bActiveForm Then
   If Not InicializarUI Then Unload Me
   
   bActiveForm = True
   
End If
End Sub

Private Sub Form_Load()
On Error GoTo jdjskdjk
DaoRevenda.AbrirConexaoUniversal True
Set cnConexaoUniversal = DaoRevenda.GetObjetoConexao
Exit Sub
jdjskdjk:
MsgBox Err.Description
End Sub
Private Sub Form_Unload(Cancel As Integer)
DaoRevenda.FechaConexaoUniversal , True
End Sub


Function InicializarUI() As Boolean
On Error GoTo kfjskdjk

Set dcVendedor.RowSource = DaoRevenda.GerarResultSet("select 0 codigo, '<SELECIONE REVENDEDOR>' nome union select codigo,nome from revendedor where loja =" & Form1.lojaAtual.Recordset!Codigo)
dcVendedor.BoundColumn = "codigo"
dcVendedor.ListField = "nome"

Set dcVendedorLoja.RowSource = DaoRevenda.GerarResultSet("select 0 codigo, '<SELECIONE VENDEDOR>' nome union select codigo,nome from vendedor where loja =" & Form1.lojaAtual.Recordset!Codigo)
dcVendedorLoja.BoundColumn = "codigo"
dcVendedorLoja.ListField = "nome"




Set dbgItensRevenda.DataSource = rstItensRevenda_get

Set dbgItensEmProcessamento.DataSource = rstItensProcessamento_get


If Not VerificarCaixaAberto() Then Exit Function

mskData = date

SSTab1.Tab = 0

dcVendedor.BoundText = 0
dcVendedorLoja.BoundText = 0


InicializarUI = True

Exit Function
kfjskdjk:
MsgBox Err.Description
End Function

Function rstItensRevenda_get() As ADODB.Recordset
On Error GoTo kfjskdjk

If rstItensRevenda.State <> 1 Then
   Set rstItensRevenda = New ADODB.Recordset
   rstItensRevenda.Fields.Append "CodigoRevenda", adInteger, , adFldIsNullable
   rstItensRevenda.Fields.Append "Seq", adInteger, , adFldIsNullable
   rstItensRevenda.Fields.Append "Codprod", adInteger, , adFldIsNullable
   rstItensRevenda.Fields.Append "Referencia", adVarChar, 50
   rstItensRevenda.Fields.Append "Descricao", adVarChar, 100
   rstItensRevenda.Fields.Append "Codigo", adVarChar, 50
   rstItensRevenda.Fields.Append "Quantidade", adCurrency, , adFldIsNullable
   rstItensRevenda.Fields.Append "Preco", adCurrency, , adFldIsNullable
   rstItensRevenda.Fields.Append "Desconto", adCurrency, , adFldIsNullable
   rstItensRevenda.Fields.Append "Total", adCurrency, , adFldIsNullable
   rstItensRevenda.Fields.Append "Status", adVarChar, 20, adFldIsNullable
   'rstItensRevenda.Fields.Append "Status",  adVarChar , 20, adFldIsNullable
   
   rstItensRevenda.Open , , adOpenStatic, adLockBatchOptimistic
   
End If

Set rstItensRevenda_get = rstItensRevenda

Exit Function
kfjskdjk:
MsgBox Err.Description

End Function
Function rstItensProcessamento_get() As ADODB.Recordset
On Error GoTo kfjskdjk

If rstItensEmProcessamento.State <> 1 Then
   Set rstItensEmProcessamento = New ADODB.Recordset
   rstItensEmProcessamento.Fields.Append "CodigoRevenda", adInteger, , adFldIsNullable
   rstItensEmProcessamento.Fields.Append "Seq", adInteger, , adFldIsNullable
   rstItensEmProcessamento.Fields.Append "Codprod", adInteger, , adFldIsNullable
   rstItensEmProcessamento.Fields.Append "Referencia", adVarChar, 50
   rstItensEmProcessamento.Fields.Append "Descricao", adVarChar, 100
   rstItensEmProcessamento.Fields.Append "Codigo", adVarChar, 50
   rstItensEmProcessamento.Fields.Append "Quantidade", adCurrency, , adFldIsNullable
   rstItensEmProcessamento.Fields.Append "Preco", adCurrency, , adFldIsNullable
   rstItensEmProcessamento.Fields.Append "Desconto", adCurrency, , adFldIsNullable
   rstItensEmProcessamento.Fields.Append "Total", adCurrency, , adFldIsNullable
   rstItensEmProcessamento.Fields.Append "Status", adVarChar, 20, adFldIsNullable
   rstItensEmProcessamento.Fields.Append "ChaveUnicaItemRevendedor", adInteger, 20, adFldIsNullable
   rstItensEmProcessamento.Fields.Append "CodigoRevendaDoItem", adInteger, 20, adFldIsNullable
   'rstItensRevenda.Fields.Append "Status",  adVarChar , 20, adFldIsNullable
   
   rstItensEmProcessamento.Open , , adOpenStatic, adLockBatchOptimistic
   
End If

Set rstItensProcessamento_get = rstItensEmProcessamento

Exit Function
kfjskdjk:
MsgBox Err.Description

End Function

Function ResequenciarItens() As Boolean
On Error GoTo kfjskdjk

If rstItensRevenda.RecordCount > 0 Then
   rstItensRevenda.MoveFirst
   Dim nSEq  As Integer
   nSEq = 1
   While Not rstItensRevenda.EOF
        
        rstItensRevenda.Fields("seq").Value = nSEq
        
        rstItensRevenda.UpdateBatch adAffectAllChapters
        
        rstItensRevenda.MoveNext
        nSEq = nSEq + 1
        
   Wend
End If

Exit Function
kfjskdjk:
MsgBox Err.Description

End Function
Function ResequenciarItensProcessamento() As Boolean
On Error GoTo kfjskdjk

If rstItensEmProcessamento.RecordCount > 0 Then
   rstItensEmProcessamento.MoveFirst
   Dim nSEq  As Integer
   nSEq = 1
   While Not rstItensEmProcessamento.EOF
        
        rstItensEmProcessamento.Fields("seq").Value = nSEq
        
        rstItensEmProcessamento.UpdateBatch adAffectAllChapters
        
        rstItensEmProcessamento.MoveNext
        nSEq = nSEq + 1
        
   Wend
End If

Exit Function
kfjskdjk:
MsgBox Err.Description

End Function

Function PesquisarProduto(cTexto As String) As FUNCOES_EXTRAS.Produto
On Error GoTo skdjskjdk
Dim pProdutoSelecionado  As New FUNCOES_EXTRAS.Produto
Dim bControlaEstoque As Boolean

bControlaEstoque = IIf(IsNull(Form1.lojaAtual.Recordset!BloqueiaProdutoZerado), False, Form1.lojaAtual.Recordset!BloqueiaProdutoZerado)

Set pProdutoSelecionado = brMetodosDeNegocio.ConsultarProdutos(RetornaCodigoLojaMatriz, cTexto, bControlaEstoque, RetornaCodigoTabelaDePreco(DaoRevenda.GetObjetoConexao), , , , nFilialVenda, CDbl(CodUsuario))

Set PesquisarProduto = pProdutoSelecionado

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function


Function VerificarCaixaAberto() As Boolean
On Error GoTo sdkjskjk
Dim abrir As New ADODB.Recordset

Set abrir = DaoRevenda.GerarResultSet("SELECT * FROM caixas WHERE Status = 'A' " & IIf(vTipoUsuario <> "vendedor", " and codigo = " & cCodCaixa, "") & " and loja=" & RetornaCodigoLojaMatriz & "  and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")")

If abrir.RecordCount = 0 Then
   MsgBox "O caixa não esta aberto", vbInformation, Me.Caption
   Unload Me
   Exit Function
End If

If IIf(IsNull(abrir.Fields("caixaoff").Value), False, abrir.Fields("caixaoff").Value) Then
   MsgBox "O Caixa selecionado é um CAIXA OFFLINE. ACESSO SOMENTE NO PDV", vbExclamation
   Unload Me
   Exit Function
End If


lblCaixa = abrir.Fields("nome").Value
lblOperador = RetornaNomeUsuario(CDbl(CodUsuario))
nFilialVenda = IIf(IsNull(abrir!Filial), 0, abrir!Filial)
cControleCX = IIf(IsNull(abrir!controlecx), "", abrir!controlecx)
nObjetoCaixa = IIf(IsNull(abrir!Codigo), "", abrir!Codigo)
nCodigoCaixa = CDbl(CodUsuario)

If nFilialVenda = 0 Then
   MsgBox "Não existe filial vinculada ao caixa", vbExclamation
   
   Exit Function
End If


VerificarCaixaAberto = True

Exit Function

sdkjskjk:
MsgBox Err.Description
End Function

Function ProcessarRevenda(nFilial As Integer, nLoja As Integer, dData As Date, nCodigoRevendedor As Double, rstItens As ADODB.Recordset, cControleCX As String, nObjetoCaixa As Double, nCodCaixa As Double, nCodigoVendedor As Double) As Boolean
On Error GoTo kfjdkjfk


If DaoRevenda.IniciarTransaction Then
    If ProcessarRevenda_Acao(nFilialVenda, nLoja, dData, nCodigoRevendedor, rstItens, cControleCX, nObjetoCaixa, nCodCaixa, nCodigoVendedor) Then
       DaoRevenda.GravarTransacao
       ProcessarRevenda = True
    Else
       DaoRevenda.DefazerTransacao
    End If
End If

Exit Function
kfjdkjfk:
MsgBox Err.Description

End Function

Function ProcessarRevenda_Acao(nFilial As Integer, nLoja As Integer, dData As Date, nCodigoRevendedor As Double, rstItens As ADODB.Recordset, cControleCX As String, nObjetoCaixa As Double, nCodCaixa As Double, nCodigoVendedor As Double) As Boolean
On Error GoTo kfjdkjfk

Dim nCodigoDadosorc As Double, nCodigoRevenda As Double, nIdUnico As Double, nIdPagtoorc As Double, nIDParcorc As Double
Dim cSQL As String, cNomeVendedor As String
Dim clDadosFormaPagto As New Collection
cNomeVendedor = RetornaNomeReVendedor(nCodigoRevendedor, DaoRevenda.GetObjetoConexao)


nCodigoRevenda = GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "dadosorc.revenda")

nCodigoDadosorc = Revenda_InserirDadosorc(nCodigoRevenda, nCodigoRevendedor, cNomeVendedor, dData, "", 0, 0, nLoja, "C", "C", 0, nCodigoVendedor)

nCodigoRevendaAtual = nCodigoDadosorc

If nCodigoDadosorc = 0 Then Exit Function

With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        Dim nTotalItens As Currency
        While Not .EOF
              
              
              nIdUnico = Revenda_InserirItensorc(.Fields("seq").Value, nCodigoDadosorc, .Fields("codprod").Value, .Fields("descricao").Value, _
                        .Fields("quantidade").Value, .Fields("preco").Value, .Fields("desconto").Value, .Fields("total").Value)
                                        
               If nIdUnico = 0 Then Exit Function
             
              nTotalItens = nTotalItens + .Fields("total").Value
              
              .MoveNext
                           
        Wend
     End If
End With

Set clDadosFormaPagto = RetornarDadosFormasDePagamentoRevenda()

If clDadosFormaPagto.Count = 0 Then
    MsgBox "Não foi configurado a forma de pagamento da REVENDA", vbExclamation
    Exit Function
End If

nIdPagtoorc = GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "pagtoorc")
nIDParcorc = Revenda_InserirPagtoOrc(nCodigoDadosorc, CInt(clDadosFormaPagto("codigo")), clDadosFormaPagto("grupoforma"), _
 nTotalItens, clDadosFormaPagto("descricao"), "** CONDICIONAL **", nLoja, 0, 0, "")

If nIDParcorc = 0 Then Exit Function

nIDParcorc = Revenda_InserirParcorc(nCodigoDadosorc, nTotalItens, "** CONDICIONAL **", nLoja)

If nIDParcorc = 0 Then Exit Function

If Not Revenda_AtualizarSaldo_Revendedor(nCodigoRevendedor, nLoja, nTotalItens) Then Exit Function

Set cnConexaoUniversal = DaoRevenda.GetObjetoConexao

Dim rstItensOrc As New ADODB.Recordset

Set rstItensOrc = DaoRevenda.GerarResultSet("select * from itensorc where codigo=" & nCodigoDadosorc)

If Not BaixaEstoque("", rstItensOrc, nCodigoDadosorc, "9", "Saida para Consignação", "S", nLoja, , , , nFilial) Then Exit Function


ProcessarRevenda_Acao = True

Exit Function
kfjdkjfk:
MsgBox Err.Description
Resume Next
End Function
Function Revenda_AtualizarSaldo_Revendedor(nCodigoRevendedor As Double, nLoja As Integer, nSaldo As Currency, Optional nPrestouConta As Currency) As Boolean
On Error GoTo kjdskjks

Dim cSQL As String
cSQL = "update revendedor set " & IIf(nPrestouConta > 0, "prestouconta=isnull(prestouconta,0) + " & FormatarNumeroQuery(nPrestouConta) & ",", "") & "  saldorevenda = isnull(saldorevenda,0) " & IIf(nSaldo > 0, "+", "-") & FormatarNumeroQuery(Abs(nSaldo)) & " where codigo=" & nCodigoRevendedor & " and loja =" & nLoja
Revenda_AtualizarSaldo_Revendedor = DaoRevenda.ExecutaSQL(cSQL)


Exit Function
kjdskjks:
MsgBox Err.Description
End Function
Function Revenda_ProcessarVendas(nFilial As Integer, nLoja As Integer, dData As Date, nCodigoRevendedor As Double, rstItens As ADODB.Recordset, cControleCX As String, nObjetoCaixa As Double, nCodCaixa As Double, nCodigoProcessamento As Double) As Boolean
On Error GoTo sdkjskdj

Dim nCodigoDadosorc  As Double
Dim cNomeVendedor  As String

cNomeVendedor = RetornaNomeReVendedor(nCodigoRevendedor, DaoRevenda.GetObjetoConexao)

nCodigoDadosorc = Revenda_InserirDadosorc(0, nCodigoRevendedor, cNomeVendedor, dData, cControleCX, nObjetoCaixa, nCodCaixa, nLoja, "S", "S", nCodigoProcessamento, 0)

If nCodigoDadosorc = 0 Then Exit Function

With rstItens
     rstItens.Filter = ""
     rstItens.Filter = "status='VENDIDO'"

     If .RecordCount > 0 Then
        .MoveFirst
        Dim nTotalVendido As Currency
        Dim nTotalItens As Currency
        Dim nValorOperacao As Currency
        While Not .EOF
              nTotalVendido = nTotalVendido + .Fields("total").Value
              .MoveNext
        Wend
        nValorOperacao = nTotalVendido
        .MoveFirst
        
        nCodigoRecebimento = 0
        
        If MsgBox("Deseja realizar algum recebimento ?", vbYesNo + vbQuestion, "Recebimento Revenda") = vbYes Then
            ChamarRecebimento nTotalVendido
            If nCodigoRecebimento = 0 Then
                MsgBox "Procedimento Cancelado!!!", vbExclamation
                Exit Function
            End If
        End If
        
        While Not .EOF
              
              nIdUnico = Revenda_InserirItensorc(.Fields("seq").Value, nCodigoDadosorc, .Fields("codprod").Value, .Fields("descricao").Value, _
                        .Fields("quantidade").Value, .Fields("preco").Value, CCur(TratarNulo(.Fields("desconto").Value, "0")), .Fields("total").Value, nCodigoRecebimento, nCodigoProcessamento, .Fields("codigorevenda").Value)
                                        
                                        
              If nIdUnico = 0 Then Exit Function
              
              'nTotalVendido = nTotalVendido + .Fields("total").Value
              
              If Not IsNull(.Fields("ChaveUnicaItemRevendedor").Value) Then
                 If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET quantidade  = quantidade - " & .Fields("quantidade").Value & " where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
                                
                 If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET total= Round2(quantidade * preco,2) where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
              End If
              
                            
              'If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET codigo_processamento_revenda=" & nCodigoProcessamento & ", codigo_recebimento_revenda=" & nCodigoRecebimento & " ,situacao_def_consig='VENDIDO' where idunico=" & .Fields("idunico").Value) Then Exit Function
                            
              .MoveNext
                           
        Wend
        
        If nCodigoRecebimento > 0 Then
            If Not DaoRevenda.ExecutaSQL("update revenda_processamento set comissao=" & FormatarNumeroQuery((nValorOperacao - Revenda_ValorAReceber)) & ",codigorecebimento=" & nCodigoRecebimento & " where codigoprocessamento=" & nCodigoProcessamento) Then Exit Function
        Else
        
            Dim nComissao As Currency
            nComissao = DaoRevenda.GerarResultSet("select isnull(comissao ,0) comissao from revendedor where codigo=" & nCodigoRevendedor).Fields("comissao").Value
            Revenda_ValorAReceber = 0
            frmRevenda_CalcularComissao.lblRevendedor = dcVendedor
            frmRevenda_CalcularComissao.mskValorRecebimento = nValorOperacao
            frmRevenda_CalcularComissao.mskComissao = nComissao
            frmRevenda_CalcularComissao.Show 1
            If Revenda_ValorAReceber = 0 Then Exit Function
        
            If Not DaoRevenda.ExecutaSQL("update revendedor set  saldorevenda=isnull(saldorevenda,0) -  " & FormatarNumeroQuery(nValorOperacao - Revenda_ValorAReceber) & " , prestouconta = isnull(prestouconta,0) + " & FormatarNumeroQuery(Revenda_ValorAReceber) & " where codigo=" & nCodigoRevendedor) Then Exit Function
            
            If Not DaoRevenda.ExecutaSQL("update revenda_processamento set comissao=" & FormatarNumeroQuery(nValorOperacao - Revenda_ValorAReceber) & ",prestouconta=" & FormatarNumeroQuery((nValorOperacao)) & " where codigoprocessamento=" & nCodigoProcessamento) Then Exit Function
        End If
                            

        
     End If
End With


'If Not Revenda_AtualizarSaldo_Revendedor(nCodigoRevendedor, nLoja, -nTotalVendido) Then Exit Function

'If Not DaoRevenda.ExecutaSQL("update pagtoorc set valor = isnull(valor,0) - " & rstItens.Fields("total").Value & " where codigo=" & rstItens.Fields("codigo").Value) Then Exit Function


Revenda_ProcessarVendas = True

Exit Function
sdkjskdj:
MsgBox Err.Description
Resume Next
End Function

Function Revenda_ProcessarVendas_Cancelar(nCodigoProcessamento As Double, rstItens As ADODB.Recordset) As Boolean
On Error GoTo sdkjskdj


If Not DaoRevenda.ExecutaSQL("delete from dadosorc where codigoprocessamento=" & nCodigoProcessamento) Then Exit Function


With rstItens
     rstItens.Filter = ""
     rstItens.Filter = "status='VENDIDO'"

     If .RecordCount > 0 Then
        .MoveFirst
        Dim nTotalVendido As Currency
        Dim nTotalItens As Currency
                
        While Not .EOF
              
              
              If Not IsNull(.Fields("ChaveUnicaItemRevendedor").Value) Then
                 If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET quantidade  = quantidade  + " & .Fields("quantidade").Value & " where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
                                
                 If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET total= Round2(quantidade * preco,2) where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
              End If
                            
                            
              .MoveNext
                           
        Wend
     End If
End With

Revenda_ProcessarVendas_Cancelar = True

Exit Function
sdkjskdj:
MsgBox Err.Description
Resume Next
End Function


Function Revenda_InserirParcorc(nCodigoDadosorc As Double, nTotalItens As Currency, cDestino As String, nLoja As Integer) As Double
On Error GoTo dsjdskjdk

Dim nIDParcorc As Double
Dim cSQL  As String
nIDParcorc = GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "parcorc")

cSQL = "insert into parcorc(idunico,codigo,valor,parcela,destino,loja) values " & _
"(" & nIDParcorc & "," & nCodigoDadosorc & "," & FormatarNumeroQuery(nTotalItens) & ",'1','" & cDestino & "'," & nLoja & ")"

If DaoRevenda.ExecutaSQL(cSQL) Then
    Revenda_InserirParcorc = nIDParcorc
End If

Exit Function
dsjdskjdk:
MsgBox Err.Description

End Function

Function Revenda_InserirPagtoOrc(nCodigoDadosorc As Double, nCodigoFormaPagto As Integer, cGrupoForma As String, _
nTotalItens As Currency, cDescricaoFormaPagto As String, cDestinoForma As String, nLoja As Integer, _
nObjetoCaixa As Double, nCodCaixa As Double, cControleCX As String) As Double

On Error GoTo kfjdkfjk
Dim cSQL  As String
Dim nIdPagtoorc  As Double
nIdPagtoorc = GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "pagtoorc")

cSQL = "insert into pagtoorc(idunico,codigo,codforma,forma,valor,grupoforma,destino,loja,objetocaixa,codcaixa,controlecx) values " & _
"(" & nIdPagtoorc & "," & nCodigoDadosorc & "," & nCodigoFormaPagto & ",'" & cGrupoForma & _
"'," & FormatarNumeroQuery(nTotalItens) & ",'" & cDescricaoFormaPagto & "','" & cDestinoForma & "'," & nLoja & "," & nObjetoCaixa & _
"," & nCodCaixa & ",'" & cControleCX & "')"

If DaoRevenda.ExecutaSQL(cSQL) Then
    Revenda_InserirPagtoOrc = nIdPagtoorc
End If

Exit Function
kfjdkfjk:
MsgBox Err.Description
End Function

Function Revenda_InserirItensorc(nSEq As Double, nCodigoDadosorc As Double, nCodProd As Double, cDescricao As String, _
nQuantidade As Currency, nPreco As Currency, nDesconto As Currency, nTotal As Currency, Optional nCodigo_recebimento_revenda As Double, Optional nCodigoProcessamento As Double, Optional nCodigoRevenda As Double) As Double
On Error GoTo dkjfdkjfk

Dim cSQL As String

Dim nIdUnico  As Double
nIdUnico = GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "itensorc")

cSQL = "insert into itensorc(seq,codigo,idunico,codprod,descricao,quantidade,preco,descv,total,codigo_recebimento_revenda,codigorevenda ,codigoprocessamento ) values (" & nSEq & "," & _
nCodigoDadosorc & "," & nIdUnico & "," & nCodProd & ",'" & cDescricao & "'," & _
FormatarNumeroQuery(CStr(nQuantidade)) & "," & FormatarNumeroQuery(CStr(nPreco)) & "," & FormatarNumeroQuery(CStr(nDesconto)) & "," & _
FormatarNumeroQuery(CStr(nTotal)) & "," & nCodigo_recebimento_revenda & "," & nCodigoRevenda & "," & nCodigoProcessamento & ")"

If DaoRevenda.ExecutaSQL(cSQL) Then
    Revenda_InserirItensorc = nIdUnico
End If

Exit Function
dkjfdkjfk:
MsgBox Err.Description
End Function

Function Revenda_InserirDadosorc(nCodigoRevenda As Double, nCodigoRevendedor As Double, cNomeVendedor As String, _
dData As Date, cControleCX As String, nObjetoCaixa As Double, nCodCaixa As Double, nLoja As Integer, cFeito As String, cRecebido As String, nCodigoProcessamento As Double, nCodigoVendedor As Double) As Double
On Error GoTo sdjskdjsk

Dim nCodigoDadosorc  As Double
Dim cSQL As String
nCodigoDadosorc = GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "dadosorc")

cSQL = "insert into dadosorc(CodigoProcessamento,codigorevenda,codigo,codvendedor,vendedor,data,feito,recebido,controlecx,objetocaixa,codcaixa,loja,codoperador) values " & _
"(" & nCodigoProcessamento & "," & nCodigoRevenda & "," & nCodigoDadosorc & "," & nCodigoRevendedor & ",'" & cNomeVendedor & _
"','" & Format(dData, "mm/dd/yy") & "','" & cFeito & "','" & cRecebido & "','" & cControleCX & "'," & nObjetoCaixa & "," & nCodCaixa & "," & nLoja & "," & nCodigoVendedor & ")"
If DaoRevenda.ExecutaSQL(cSQL) Then
   Revenda_InserirDadosorc = nCodigoDadosorc
End If

Exit Function
sdjskdjsk:
MsgBox Err.Description
End Function

Function PesquisarRevendasSaldoDevedor(nCodigoRevendedor As Double, nLoja As Integer) As Collection
On Error GoTo kfjdkjfk
Dim clTemp As New Collection
Dim rstTmp As New ADODB.Recordset
Dim nSaldoRevendedor As Currency
Dim nPrestouConta As Currency
Dim cSQL As String

cSQL = "select v.saldorevenda  valor , v.prestouconta " & _
            "from revendedor v " & _
               "where v.loja=" & nLoja & " and v.codigo=" & nCodigoRevendedor
      
Set rstTmp = DaoRevenda.GerarResultSet(cSQL)

If rstTmp.RecordCount > 0 Then
   nSaldoRevendedor = IIf(IsNull(rstTmp.Fields("valor").Value), 0, rstTmp.Fields("valor").Value)
   nPrestouConta = IIf(IsNull(rstTmp.Fields("prestouconta").Value), 0, rstTmp.Fields("prestouconta").Value)
   clTemp.Add nSaldoRevendedor, "saldorevendedor"
   clTemp.Add nPrestouConta, "prestouconta"
End If

Set PesquisarRevendasSaldoDevedor = clTemp

Exit Function
kfjdkjfk:
MsgBox Err.Description

End Function

Function PesquisarProcessamentoRevenda(nCodigoRevendedor As Double) As ADODB.Recordset
On Error GoTo kfjdkjfk
Dim rstTmp As New ADODB.Recordset

Dim cSQL As String


cSQL = "select rp.* " & _
    "from Revenda_Processamento rp Where (isnull(rp.qtdevolvidos,0) + isnull(rp.qtvendidos,0))>0  and rp.codigorevendedor = " & nCodigoRevendedor & "  order by rp.codigoprocessamento desc"

Set rstTmp = DaoRevenda.GerarResultSet(cSQL)

Set PesquisarProcessamentoRevenda = rstTmp

Exit Function
kfjdkjfk:
MsgBox Err.Description


End Function
Function PesquisarRevendas_Abertas(nCodigoRevendedor As Double, Optional cSituacao As String, Optional nCodigoProcessamento As Double) As ADODB.Recordset
On Error GoTo kfjdkjfk
Dim rstTmp As New ADODB.Recordset
Dim cSQL As String
cSQL = "select do.data,io.* " & _
    "from dadosorc do " & _
        "inner join itensorc io " & _
            "on io.codigo=do.codigo  inner join pagtoorc po on po.codigo=do.codigo " & _
    "where  io.quantidade >0 and  po.destino='** CONDICIONAL **'  and " & IIf(nCodigoProcessamento > 0, "io.codigo_processamento_revenda=" & nCodigoProcessamento & " and ", " io.codigo_processamento_revenda is null and ") & "  io.situacao_def_consig " & IIf(cSituacao = "", "is null", "='" & cSituacao & "'") & IIf(nCodigoRevendedor > 0, " and do.codvendedor=" & nCodigoRevendedor, "") & _
            " order by do.codigo,io.idunico "

Set rstTmp = DaoRevenda.Gerar_ResultSet_Editaval(cSQL, adOpenStatic, adLockBatchOptimistic)
'With rstTmp
'    If .RecordCount > 0 And cSituacao = "" Then
'       .MoveFirst
'       While Not .EOF
'                .Fields("nomemov").Value = "MANTER"
'                .UpdateBatch adAffectAllChapters
'                .MoveNext
'       Wend
'       .MoveFirst
'    End If
'End With
Set PesquisarRevendas_Abertas = rstTmp


Exit Function
kfjdkjfk:
MsgBox Err.Description

End Function


Function PesquisarRevendas(nCodigoRevendedor As Double, Optional cSituacao As String, Optional nCodigoProcessamento As Double) As ADODB.Recordset
On Error GoTo kfjdkjfk
Dim rstTmp As New ADODB.Recordset
Dim cSQL As String
cSQL = "select do.data,io.* " & _
    "from dadosorc do " & _
        "inner join itensorc io " & _
            "on io.codigo=do.codigo " & _
    "where  do.recebido='C' and io.quantidade > 0 " & IIf(nCodigoRevendedor > 0, " and do.codvendedor=" & nCodigoRevendedor, "") & _
            " order by do.codigo,io.idunico "

Set rstTmp = DaoRevenda.Gerar_ResultSet_Editaval(cSQL, adOpenStatic, adLockBatchOptimistic)
With rstTmp
'    If .RecordCount > 0 And cSituacao = "" Then
'       .MoveFirst
'       While Not .EOF
'                .Fields("nomemov").Value = "MANTER"
'                .Fields("codmov").Value = .Fields("quantidade").Value
'                .UpdateBatch adAffectAllChapters
'                .MoveNext
'       Wend
'       .MoveFirst
'    End If
End With
Set PesquisarRevendas = rstTmp


Exit Function
kfjdkjfk:
MsgBox Err.Description

End Function
Function PesquisarRevendas_Devolucoes(nCodigoProcessamento As Double) As ADODB.Recordset
On Error GoTo kfjdkjfk
Dim rstTmp As New ADODB.Recordset
Dim cSQL As String
cSQL = "select do.data,io.*, cp.nome " & _
    "from dadosmoviestoque do " & _
        "inner join itensmovestoque io " & _
            "on io.codigo=do.codigo " & _
         "inner join itensgradeproduto ig on ig.chaveunica=io.codprod " & _
         "inner join cadproduto cp on cp.chaveunica=ig.codigo " & _
    "where  isnull(do.codigo_processamento_revenda,0) <> 0 and do.codigo_processamento_revenda =" & nCodigoProcessamento & _
            " order by do.codigo,io.chaveunica "

Set rstTmp = DaoRevenda.Gerar_ResultSet_Editaval(cSQL, adOpenStatic, adLockBatchOptimistic)
With rstTmp
'    If .RecordCount > 0 And cSituacao = "" Then
'       .MoveFirst
'       While Not .EOF
'                .Fields("nomemov").Value = "MANTER"
'                .Fields("codmov").Value = .Fields("quantidade").Value
'                .UpdateBatch adAffectAllChapters
'                .MoveNext
'       Wend
'       .MoveFirst
'    End If
End With
Set PesquisarRevendas_Devolucoes = rstTmp


Exit Function
kfjdkjfk:
MsgBox Err.Description

End Function
Function PesquisarRevendas_Vendidos(nCodigoProcessamento As Double) As ADODB.Recordset
On Error GoTo kfjdkjfk
Dim rstTmp As New ADODB.Recordset
Dim cSQL As String
cSQL = "select do.data,io.*, cp.nome " & _
    "from dadosorc do " & _
        "inner join itensorc io " & _
            "on io.codigo=do.codigo " & _
         "inner join itensgradeproduto ig on ig.chaveunica=io.codprod " & _
         "inner join cadproduto cp on cp.chaveunica=ig.codigo " & _
    "where  io.codigoprocessamento =" & nCodigoProcessamento & _
            " order by do.codigo,io.idunico "

Set rstTmp = DaoRevenda.Gerar_ResultSet_Editaval(cSQL, adOpenStatic, adLockBatchOptimistic)
With rstTmp
'    If .RecordCount > 0 And cSituacao = "" Then
'       .MoveFirst
'       While Not .EOF
'                .Fields("nomemov").Value = "MANTER"
'                .Fields("codmov").Value = .Fields("quantidade").Value
'                .UpdateBatch adAffectAllChapters
'                .MoveNext
'       Wend
'       .MoveFirst
'    End If
End With
Set PesquisarRevendas_Vendidos = rstTmp


Exit Function
kfjdkjfk:
MsgBox Err.Description

End Function

Private Sub mskSaldoDevedor_Change()
On Error GoTo aksjdkasjd

If IsNumeric(mskSaldoDevedor) Then
   If CCur(mskSaldoDevedor) > 0 Then
      mskSaldoDevedor.BackColor = &HFF&
      lblTituloSaldo = "SALDO DEVEDOR"
   ElseIf CCur(mskSaldoDevedor) < 0 Then
      mskSaldoDevedor.BackColor = &HC00000
      lblTituloSaldo = "SALDO CREDOR"
   Else
      mskSaldoDevedor.BackColor = &HFFFFFF
      lblTituloSaldo = "SALDO"
   End If
   
End If


Exit Sub
aksjdkasjd:
MsgBox Err.Description
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo dkjskdjs

If SSTab1.Tab = 1 Or SSTab1.Tab = 2 Then
    If Not IsNumeric(dcVendedor.BoundText) Then
        MsgBox "Selecione um revendedor para realizar esta operação", vbExclamation
        SSTab1.Tab = 0
        dcVendedor.SetFocus
    Else
        If SSTab1.Tab = 1 Then
            Set dbgItensRevendedor.DataSource = PesquisarRevendas(CDbl(dcVendedor.BoundText))
            Set dbgItensEmProcessamento.DataSource = rstItensProcessamento_get
        End If
    End If
End If

Exit Sub
dkjskdjs:
MsgBox Err.Description
End Sub

Function AtualizarDadosRevendedor(nCodigoRevendedor As Double) As Boolean
On Error GoTo dkjskdjs
Dim rstTmp As New ADODB.Recordset

Set rstTmp = PesquisarRevendas_Abertas(nCodigoRevendedor)

Set dbgItensRevendedor.DataSource = rstTmp

Set dbgRecebimento.DataSource = Revenda_Recebimento_Dadosorc(nCodigoRevendedor)

Set dbgProcessamentos.DataSource = PesquisarProcessamentoRevenda(nCodigoRevendedor)

dbgRecebimento_RowColChange 0, 0
Dim clRetornoSaldo As New Collection
Set clRetornoSaldo = PesquisarRevendasSaldoDevedor(nCodigoRevendedor, Form1.lojaAtual.Recordset.Fields("codigo").Value)
If clRetornoSaldo.Count > 0 Then
    mskSaldoDevedor = clRetornoSaldo("saldorevendedor")
    mskSaldoPrestouConta = clRetornoSaldo("prestouconta")
    mskSaldoRevenda = CCur(clRetornoSaldo("saldorevendedor")) - CCur(clRetornoSaldo("prestouconta"))
Else
    mskSaldoDevedor = 0
    mskSaldoPrestouConta = 0
    mskSaldoRevenda = 0
End If

Exit Function
dkjskdjs:
MsgBox Err.Description
Resume Next
End Function

Function Revenda_ProcessarItens(nCodigoRevendedor As Double, rstItens As ADODB.Recordset, nLojas As Integer, nFilial As Integer, rstItensComORevendedor As ADODB.Recordset, nCodigoVendedor As Double) As Double
On Error GoTo dhajfd

If DaoRevenda.IniciarTransaction Then
   Dim nCodigoProcessamento As Double
   nCodigoProcessamento = Revenda_ProcessarItens_Acao(nCodigoRevendedor, rstItens, nLojas, nFilial, rstItensComORevendedor, nCodigoVendedor)
   If nCodigoProcessamento > 0 Then
      If DaoRevenda.GravarTransacao Then
         Revenda_ProcessarItens = nCodigoProcessamento
      End If
      
   Else
      DaoRevenda.DefazerTransacao
   End If
End If

Exit Function
dhajfd:
MsgBox Err.Description

End Function
Function Revenda_ProcessarItens_Acao_Validar(rstItensComORevendedor As ADODB.Recordset, rstItensAProcessar As ADODB.Recordset) As Boolean
On Error GoTo dhajfd
Dim rstTmpTotalizador As New ADODB.Recordset

rstTmpTotalizador.Fields.Append "Chaveunica", adInteger
rstTmpTotalizador.Fields.Append "QT", adCurrency
rstTmpTotalizador.Open , , adOpenStatic, adLockBatchOptimistic


With rstItensAProcessar
    Dim nChaveunica As Double
    Dim nQt As Currency
    Dim clQtItens As New Collection
    .MoveFirst
    While Not .EOF
                
              nChaveunica = rstItensAProcessar.Fields("ChaveUnicaItemRevendedor").Value
              
              nQt = rstItensAProcessar.Fields("quantidade").Value
              
              If nQt <= 0 Then
                MsgBox "A quantidade do item [ " & .Fields("seq").Value & " ] não pode ser menor ou igual a zero", vbExclamation
                Exit Function
                
              End If
              Debug.Print nChaveunica
              
              If rstTmpTotalizador.RecordCount > 0 Then
                 rstTmpTotalizador.MoveFirst
              End If
              
              rstTmpTotalizador.Find "chaveunica=" & nChaveunica
              
              If rstTmpTotalizador.EOF Then
                 rstTmpTotalizador.AddNew
                 rstTmpTotalizador.Fields("chaveunica").Value = nChaveunica
              End If
              
              rstTmpTotalizador.Fields("qt").Value = rstTmpTotalizador.Fields("qt").Value + nQt
               
              .MoveNext
    Wend
End With
With rstTmpTotalizador
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  rstItensComORevendedor.MoveFirst
                  rstItensComORevendedor.Find "idunico=" & .Fields("chaveunica").Value
                  
                  If Not rstItensComORevendedor.EOF Then
                     If rstItensComORevendedor.Fields("quantidade").Value < .Fields("qt").Value Then
                        MsgBox "A quantidade do item [ " & rstItensComORevendedor.Fields("seq").Value & " ] é superior a quantidade com o revendedor", vbExclamation
                        Exit Function
                     End If
                  End If
                
                  .MoveNext
        Wend
    End If
End With

Revenda_ProcessarItens_Acao_Validar = True

Exit Function
dhajfd:
MsgBox Err.Description
Resume Next
End Function
Function Revenda_ProcessarItens_Acao(nCodigoRevendedor As Double, rstItens As ADODB.Recordset, nLojas As Integer, nFilial As Integer, rstItensComORevendedor As ADODB.Recordset, nCodigoVendedorLoja As Double) As Double
On Error GoTo dhajfd

Dim nCodigoProcessamentoRevenda As Double

If Not Revenda_ProcessarItens_Acao_Validar(rstItensComORevendedor, rstItens) Then Exit Function

Set cnConexaoUniversal = DaoRevenda.GetObjetoConexao

With rstItens
      If .RecordCount > 0 Then
         .MoveFirst

         nCodigoProcessamentoRevenda = Revenda_Processar_IniciarProcessamento(nCodigoRevendedor, rstItens, nCodigoVendedorLoja)
         
         If nCodigoProcessamentoRevenda <= 0 Then Exit Function
                  
         If Not Revenda_ProcessarDevolucoes(nCodigoRevendedor, rstItensEmProcessamento, nLojas, nFilial, nCodigoProcessamentoRevenda) Then Exit Function
         
         If Not Revenda_ProcessarVendas(nFilial, nLojas, date, nCodigoRevendedor, rstItens, cControleCX, nObjetoCaixa, nCodigoCaixa, nCodigoProcessamentoRevenda) Then Exit Function
         
      Else
      
         MsgBox "Não existem itens a processar", vbExclamation
         
         Exit Function
         
      End If
End With

Revenda_ProcessarItens_Acao = nCodigoProcessamentoRevenda

Exit Function
dhajfd:
MsgBox Err.Description
End Function
Function Revenda_ProcessarItens_Cancelar_Acao(nCodigoProcessamento As Double, nCodigoRevendedor As Double, nLojas As Integer, nFilial As Integer, nCodigoRecebimentoVinculadoAoProcedimento As Double, nPrestouConta As Currency, nComissao As Currency) As Boolean
On Error GoTo dhajfd
Dim rstItens As ADODB.Recordset

Set cnConexaoUniversal = DaoRevenda.GetObjetoConexao

Set rstItens = DaoRevenda.GerarResultSet("select * from revenda_processamento_itens where codigoprocessamento=" & nCodigoProcessamento)

With rstItens
      If .RecordCount > 0 Then
         .MoveFirst
                  
         If Not Revenda_Devolucoes_Cancelar(nCodigoRevendedor, rstItens, nLojas, nFilial, nCodigoProcessamento) Then Exit Function
         
         If Not Revenda_ProcessarVendas_Cancelar(nCodigoProcessamento, rstItens) Then Exit Function
         
         If Not DaoRevenda.ExecutaSQL("delete revenda_processamento where codigoprocessamento=" & nCodigoProcessamento) Then Exit Function
         
         If nCodigoRecebimentoVinculadoAoProcedimento > 0 Then
            Dim nValor As Currency
            nValor = DaoRevenda.GerarResultSet("select sum(valor) valor from pagtoorc where codigo=" & nCodigoRecebimentoVinculadoAoProcedimento).Fields("valor").Value
            
            If Not Revenda_DesfazerRecebimento_Acao(nCodigoRecebimentoVinculadoAoProcedimento, nLojas, nValor + nComissao, nCodigoRevendedor, nPrestouConta) Then Exit Function
         Else
            
            
            If Not DaoRevenda.ExecutaSQL("update revendedor set saldorevenda=isnull(saldorevenda,0) +  " & FormatarNumeroQuery(nComissao) & " , prestouconta=isnull(prestouconta,0) - " & FormatarNumeroQuery(nPrestouConta - nComissao) & " where codigo=" & nCodigoRevendedor & " and loja =" & nLojas) Then Exit Function
            
         End If
         
      End If
End With

Revenda_ProcessarItens_Cancelar_Acao = True

Exit Function
dhajfd:
MsgBox Err.Description
End Function
Function Revenda_ProcessarItens_Cancelar(nCodigoProcessamento As Double, nCodigoRevendedor As Double, nLojas As Integer, nFilial As Integer, nCodigoRecebimentoVinculadoAoProcedimento As Double, nPrestouConta As Currency, nComissao As Currency) As Boolean
On Error GoTo dhajfd

If DaoRevenda.IniciarTransaction() Then
    If Revenda_ProcessarItens_Cancelar_Acao(nCodigoProcessamento, nCodigoRevendedor, nLojas, nFilial, nCodigoRecebimentoVinculadoAoProcedimento, nPrestouConta, nComissao) Then
        Revenda_ProcessarItens_Cancelar = DaoRevenda.GravarTransacao
    Else
        DaoRevenda.DefazerTransacao
    End If
End If

Revenda_ProcessarItens_Cancelar = True

Exit Function
dhajfd:
MsgBox Err.Description
End Function


Function Revenda_Processar_IniciarProcessamento(nCodigoRevendedor As Double, rstProcessamento As ADODB.Recordset, nCodigoVendedorLoja As Double) As Double
On Error GoTo kdjskdjk
Dim nQtDevolucao As Currency
Dim nQtVendidos As Currency

Dim nCodigoProcessamento As Double


With rstProcessamento
     If .AbsolutePosition > 0 Then
        .MoveFirst
        While Not .EOF
            
            If .Fields("status").Value = "VENDIDO" Then
                nQtVendidos = nQtVendidos + .Fields("QUANTIDADE").Value
            Else
                nQtDevolucao = nQtDevolucao + .Fields("QUANTIDADE").Value
            End If
            .MoveNext
        Wend
     End If
End With

nCodigoProcessamento = GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "Revenda_Processamento")

If DaoRevenda.ExecutaSQL("insert into Revenda_Processamento(CodigoProcessamento,DataProcessamento,codigorevendedor,qtdevolvidos,QtVendidos,CodigoVendedor) values (" & nCodigoProcessamento & ",'" & Format(date, "mm/dd/yy") & "'," & nCodigoRevendedor & "," & nQtDevolucao & "," & nQtVendidos & "," & nCodigoVendedorLoja & ")") Then
    Revenda_Processar_IniciarProcessamento = nCodigoProcessamento
End If

With rstProcessamento
     If .RecordCount > 0 Then
        .MoveFirst
     End If
     If .AbsolutePosition > 0 Then
        
        Dim cSQL As String
        While Not .EOF
            cSQL = "insert into Revenda_Processamento_Itens (ChaveUnicaItemRevendedor,codigorevenda,id, CodigoProcessamento, Seq, Codprod, Referencia, Descricao, Codigo, Quantidade, Preco, Desconto, Total, Status) values " & _
            "(" & .Fields("ChaveUnicaItemRevendedor").Value & "," & .Fields("codigorevenda").Value & "," & GerarNovoCodigoTabela(DaoRevenda.GetObjetoConexao, "Revenda_Processamento_Itens") & _
            ", " & nCodigoProcessamento & ", " & .Fields("seq").Value & ", " & .Fields("codprod").Value & _
            ", '" & .Fields("referencia").Value & "', '" & .Fields("descricao").Value & "', '" & .Fields("codigo").Value & _
            "', " & FormatarNumeroQuery(.Fields("quantidade").Value) & ", " & FormatarNumeroQuery(.Fields("preco").Value) & _
            ", " & FormatarNumeroQuery(TratarNulo(.Fields("desconto").Value, "0")) & _
            ", " & FormatarNumeroQuery(.Fields("TOTAL").Value) & ", '" & .Fields("STATUS").Value & "')"
            
            If Not DaoRevenda.ExecutaSQL(cSQL) Then Exit Function
            
            
            .MoveNext
        Wend
     End If
End With



Exit Function
kdjskdjk:
MsgBox Err.Description
End Function
Function Revenda_Devolucoes_Cancelar(nCodigoRevendedor As Double, rstItens As ADODB.Recordset, nLoja As Integer, nFilial As Integer, nCodigoProcessamento As Double) As Boolean
On Error GoTo dhajfd

With rstItens
      rstItens.Filter = ""
      rstItens.Filter = "status='DEVOLVER'"
      If .RecordCount > 0 Then
         .MoveFirst
         If BaixaEstoque("", rstItens, 0, 9, "Saida Para Consiganção", "S", nLoja, , , , nFilial, , True, nCodigoRevendedor, nCodigoProcessamento) Then
           .MoveFirst
           While Not .EOF
           
                If Not IsNull(.Fields("ChaveUnicaItemRevendedor").Value) Then
                    If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET quantidade  = quantidade + " & .Fields("quantidade").Value & " where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
                                
                    If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET total= Round2(quantidade * preco,2) where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
                End If
                
                If Not Revenda_AtualizarSaldo_Revendedor(nCodigoRevendedor, nLoja, rstItens.Fields("total").Value) Then Exit Function
                
                .MoveNext
           Wend
           
         Else
            Exit Function
         End If
      End If
End With

Revenda_Devolucoes_Cancelar = True

Exit Function
dhajfd:
MsgBox Err.Description
Resume Next
End Function

Function Revenda_ProcessarDevolucoes(nCodigoRevendedor As Double, rstItens As ADODB.Recordset, nLoja As Integer, nFilial As Integer, nCodigoProcessamento As Double) As Boolean
On Error GoTo dhajfd

With rstItens
      rstItens.Filter = ""
      rstItens.Filter = "status='DEVOLVER'"
      If .RecordCount > 0 Then
         .MoveFirst
         If BaixaEstoque("", rstItens, 0, 10, "Entrada de Consiganção", "E", nLoja, , , , nFilial, , True, nCodigoRevendedor, nCodigoProcessamento) Then
           .MoveFirst
           While Not .EOF
           
                If Not IsNull(.Fields("ChaveUnicaItemRevendedor").Value) Then
                    If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET quantidade  = quantidade - " & .Fields("quantidade").Value & " where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
                                
                    If Not DaoRevenda.ExecutaSQL("UPDATE itensorc SET total= Round2(quantidade * preco,2) where idunico=" & .Fields("ChaveUnicaItemRevendedor").Value) Then Exit Function
                End If
                
                If Not Revenda_AtualizarSaldo_Revendedor(nCodigoRevendedor, nLoja, -rstItens.Fields("total").Value) Then Exit Function
                
                'If Not DaoRevenda.ExecutaSQL("update pagtoorc set valor = isnull(valor,0) - " & rstItens.Fields("total").Value & " where codigo=" & rstItens.Fields("codigo").Value) Then Exit Function
                
                .MoveNext
           Wend
           
         Else
            Exit Function
         End If
      End If
End With

Revenda_ProcessarDevolucoes = True

Exit Function
dhajfd:
MsgBox Err.Description
Resume Next
End Function


Function Revenda_Recebimento_Dadosorc(nCodigoRevendedor As Double) As ADODB.Recordset
On Error GoTo dhajfd

Dim rstTmp As New ADODB.Recordset

Dim cSQL As String

cSQL = "select do.codigo,do.data, sum(po.valor) valor from dadosorc do inner join pagtoorc po on po.codigo=do.codigo where po.destino<>'** CONDICIONAL **' and do.codvendedor='" & nCodigoRevendedor & "' group by do.codigo,do.data order by do.codigo"

Set rstTmp = DaoRevenda.GerarResultSet(cSQL)

Set Revenda_Recebimento_Dadosorc = rstTmp

Exit Function
dhajfd:
MsgBox Err.Description

End Function

Function Revenda_Rebimento_Pagtoorc(nCodigoRecebimento As Double) As ADODB.Recordset
On Error GoTo dhajfd

Dim rstTmp As New ADODB.Recordset

Dim cSQL As String

cSQL = "select po.grupoforma ,po.valor from dadosorc do inner join pagtoorc po on po.codigo=do.codigo where do.codigo=" & nCodigoRecebimento

Set rstTmp = DaoRevenda.GerarResultSet(cSQL)

Set Revenda_Rebimento_Pagtoorc = rstTmp

Exit Function
dhajfd:
MsgBox Err.Description


End Function

Function Revenda_PesquisarItensPagos(nCodigoRecebimento As Double) As ADODB.Recordset
On Error GoTo kdfjsdkjsk

Dim rstTmp As New ADODB.Recordset

Dim cSQL As String

cSQL = "select do.data, io.* from dadosorc do inner join itensorc io on io.codigo=do.codigo where io.codigo_recebimento_revenda =" & nCodigoRecebimento

Set rstTmp = DaoRevenda.GerarResultSet(cSQL)

Set Revenda_PesquisarItensPagos = rstTmp
Exit Function
kdfjsdkjsk:
MsgBox Err.Description
End Function

Function Revenda_DesfazerRecebimento_Acao(nCodigoVenda As Double, nLoja As Integer, nValor As Currency, nCodigoRevendedor As Double, Optional nPrestouConta As Currency) As Boolean
On Error GoTo dskdjsk


If Not Atendimento_DesfazerFinanceiro_Acao(nCodigoVenda, nLoja) Then Exit Function

If Not DaoRevenda.ExecutaSQL("update itensorc set codigo_recebimento_revenda=null where codigo_recebimento_revenda=" & nCodigoVenda) Then Exit Function

If Not DaoRevenda.ExecutaSQL("delete dadosorc where codigo=" & nCodigoVenda) Then Exit Function

If Not Revenda_AtualizarSaldo_Revendedor(nCodigoRevendedor, nLoja, nValor, nPrestouConta) Then Exit Function

Revenda_DesfazerRecebimento_Acao = True
Exit Function
dskdjsk:
MsgBox Err.Description
End Function

Function Revenda_DesfazerRecebimento(nCodigoVenda As Double, nLoja As Integer, nValor As Currency, nCodigoRevendedor As Double, Optional nPrestouConta As Currency) As Boolean
On Error GoTo dskdjsk

If DaoRevenda.IniciarTransaction Then
   If Revenda_DesfazerRecebimento_Acao(nCodigoVenda, nLoja, nValor, nCodigoRevendedor, nPrestouConta) Then
       DaoRevenda.GravarTransacao
       Revenda_DesfazerRecebimento = True
   Else
       DaoRevenda.DefazerTransacao
   End If
End If

Exit Function
dskdjsk:
MsgBox Err.Description
End Function


Function Revenda_Imprimir(nCodigoRevenda As Double) As Boolean
On Error GoTo dskjdksj

Visao.ReportFileName = "revenda.rpt"
Visao.ParameterFields(0) = "codigorevenda;" & nCodigoRevenda & ";true"
LogarRelatorio Visao
Visao.Action = 1

Revenda_Imprimir = True
Exit Function
dskjdksj:
MsgBox Err.Description
End Function
Function Revenda_Processamento_Imprimir(nCodigoProcessamento As Double) As Boolean
On Error GoTo dskjdksj

Visao.ReportFileName = "revenda_processamento.rpt"
Visao.ParameterFields(0) = "codigoprocessamento;" & nCodigoProcessamento & ";true"
LogarRelatorio Visao
Visao.Action = 1

Revenda_Processamento_Imprimir = True
Exit Function
dskjdksj:
MsgBox Err.Description
End Function
Function Revenda_Recibo_Imprimir(nCodigoRecibo As Double) As Boolean
On Error GoTo dskjdksj

Visao.ReportFileName = "revenda_recibo_avulso.rpt"
Visao.ParameterFields(0) = "codigorecibo;" & nCodigoRecibo & ";true"
LogarRelatorio Visao
Visao.Action = 1

Revenda_Recibo_Imprimir = True
Exit Function
dskjdksj:
MsgBox Err.Description
End Function

Private Sub SSTab3_Click(PreviousTab As Integer)
On Error GoTo sdjskjjdk

SSTab3.TabCaption(PreviousTab) = Replace(Replace(SSTab3.TabCaption(PreviousTab), ">", ""), "<", "")
SSTab3.TabCaption(SSTab3.Tab) = "<" & SSTab3.TabCaption(SSTab3.Tab) & ">"


Exit Sub
sdjskjjdk:
MsgBox Err.Description
End Sub

