VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "mschrt20.ocx"
Begin VB.Form PagarDoc2 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Recebimento de Crediario"
   ClientHeight    =   9075
   ClientLeft      =   4680
   ClientTop       =   4035
   ClientWidth     =   8025
   Icon            =   "PagarDocumento.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   9075
   ScaleWidth      =   8025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      BackColor       =   &H00000000&
      Height          =   9090
      Left            =   -30
      TabIndex        =   2
      Top             =   0
      Width           =   8070
      Begin VB.TextBox codigocli 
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
         Left            =   120
         TabIndex        =   0
         Top             =   360
         Width           =   945
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "PagarDocumento.frx":1CFA
         Height          =   360
         Left            =   1185
         TabIndex        =   1
         Top             =   360
         Width           =   6765
         _ExtentX        =   11933
         _ExtentY        =   635
         _Version        =   393216
         ListField       =   "nome"
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   8280
         Left            =   90
         TabIndex        =   5
         Top             =   795
         Width           =   7920
         _ExtentX        =   13970
         _ExtentY        =   14605
         _Version        =   393216
         Style           =   1
         TabHeight       =   520
         TabCaption(0)   =   "Documentos Pendentes"
         TabPicture(0)   =   "PagarDocumento.frx":1D0E
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Shape1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label31"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "fraAmortiza"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "DataGrid1"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Frame6"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "fraEfetiva"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Frame7"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).Control(7)=   "Frame5"
         Tab(0).Control(7).Enabled=   0   'False
         Tab(0).ControlCount=   8
         TabCaption(1)   =   "Documentos Pagos"
         TabPicture(1)   =   "PagarDocumento.frx":1D2A
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame12"
         Tab(1).Control(1)=   "Command2"
         Tab(1).Control(2)=   "Command4"
         Tab(1).Control(3)=   "Frame8"
         Tab(1).Control(4)=   "Frame1"
         Tab(1).Control(5)=   "dbgCredPagos"
         Tab(1).Control(6)=   "mskCodigoDuplicata"
         Tab(1).Control(7)=   "Label21"
         Tab(1).ControlCount=   8
         TabCaption(2)   =   "Analise Financeira"
         TabPicture(2)   =   "PagarDocumento.frx":1D46
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame11"
         Tab(2).Control(1)=   "Frame10"
         Tab(2).Control(2)=   "Frame9"
         Tab(2).ControlCount=   3
         Begin VB.Frame Frame12 
            Caption         =   "Forma do Recebimento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1710
            Left            =   -74970
            TabIndex        =   78
            Top             =   4095
            Width           =   7845
            Begin MSDataGridLib.DataGrid dbgFormasPagamentos 
               Height          =   1335
               Left            =   105
               TabIndex        =   79
               Top             =   270
               Width           =   7365
               _ExtentX        =   12991
               _ExtentY        =   2355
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
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   3
               BeginProperty Column00 
                  DataField       =   "forma"
                  Caption         =   "Conta"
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
                  Caption         =   "Forma de Pagamento"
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
                  BeginProperty Column00 
                     ColumnWidth     =   1094,74
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   3899,906
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1635,024
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Frame Frame11 
            Caption         =   "Período da Amostragem"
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
            Left            =   -74940
            TabIndex        =   70
            Top             =   7440
            Width           =   4890
            Begin VB.CommandButton Command5 
               Caption         =   "Atualizar Graficos"
               Height          =   315
               Left            =   3315
               TabIndex        =   73
               Top             =   405
               Width           =   1425
            End
            Begin MSMask.MaskEdBox mskDataInicialAmostragem 
               Height          =   300
               Left            =   585
               TabIndex        =   71
               Top             =   405
               Width           =   1080
               _ExtentX        =   1905
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   8
               Mask            =   "99/99/99"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDataFinalAmostragem 
               Height          =   300
               Left            =   2205
               TabIndex        =   72
               Top             =   405
               Width           =   1080
               _ExtentX        =   1905
               _ExtentY        =   529
               _Version        =   393216
               MaxLength       =   8
               Mask            =   "99/99/99"
               PromptChar      =   "_"
            End
            Begin VB.Label Label29 
               Caption         =   " Até"
               Height          =   210
               Left            =   1710
               TabIndex        =   75
               Top             =   450
               Width           =   330
            End
            Begin VB.Label Label28 
               Caption         =   "De"
               Height          =   210
               Left            =   90
               TabIndex        =   74
               Top             =   450
               Width           =   330
            End
         End
         Begin VB.Frame Frame10 
            Caption         =   "Endividamento - Total de Parcelas"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3420
            Left            =   -74955
            TabIndex        =   68
            Top             =   4005
            Width           =   7800
            Begin MSChart20Lib.MSChart grafico2 
               Height          =   3165
               Left            =   45
               OleObjectBlob   =   "PagarDocumento.frx":1D62
               TabIndex        =   69
               Top             =   180
               Width           =   7695
            End
            Begin VB.Label Label30 
               Alignment       =   2  'Center
               BackColor       =   &H00000000&
               Caption         =   "SEM DADOS PARA O PERIODO INFORMADO"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C0C0C0&
               Height          =   795
               Left            =   120
               TabIndex        =   77
               Top             =   1500
               Width           =   7470
            End
         End
         Begin VB.Frame Frame5 
            BackColor       =   &H00000000&
            Height          =   1695
            Left            =   15
            TabIndex        =   9
            Top             =   2850
            Width           =   7845
            Begin VB.TextBox codcli 
               DataField       =   "codcliente"
               DataSource      =   "ctareceber"
               Height          =   330
               Left            =   1320
               TabIndex        =   13
               Top             =   920
               Width           =   1020
            End
            Begin VB.TextBox parcela 
               DataField       =   "digito"
               DataSource      =   "ctareceber"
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
               Left            =   3645
               TabIndex        =   12
               Top             =   525
               Width           =   675
            End
            Begin VB.TextBox doc 
               DataField       =   "titulo"
               DataSource      =   "ctareceber"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   330
               Left            =   1320
               TabIndex        =   11
               Top             =   525
               Width           =   1200
            End
            Begin VB.TextBox nome 
               DataField       =   "nome"
               DataSource      =   "ctareceber"
               Height          =   330
               Left            =   2415
               TabIndex        =   10
               Top             =   920
               Width           =   5325
            End
            Begin MSMask.MaskEdBox emissao 
               DataField       =   "emissao"
               DataSource      =   "ctareceber"
               Height          =   300
               Left            =   1320
               TabIndex        =   14
               Top             =   1320
               Width           =   1200
               _ExtentX        =   2117
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   14286847
               ForeColor       =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox vencimento 
               DataField       =   "dataresto"
               DataSource      =   "ctareceber"
               Height          =   300
               Left            =   4080
               TabIndex        =   15
               Top             =   1320
               Width           =   1320
               _ExtentX        =   2328
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   14286847
               ForeColor       =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox valor 
               DataField       =   "valorrestante"
               DataSource      =   "ctareceber"
               Height          =   300
               Left            =   6480
               TabIndex        =   16
               Top             =   1305
               Width           =   1245
               _ExtentX        =   2196
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   14286847
               ForeColor       =   0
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
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Cliente"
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
               Height          =   240
               Left            =   105
               TabIndex        =   23
               Top             =   965
               Width           =   675
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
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
               Height          =   240
               Left            =   5880
               TabIndex        =   22
               Top             =   1335
               Width           =   510
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Vencimento"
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
               Height          =   240
               Left            =   2865
               TabIndex        =   21
               Top             =   1350
               Width           =   1140
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Emissão"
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
               Height          =   240
               Left            =   105
               TabIndex        =   20
               Top             =   1350
               Width           =   780
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Parcela"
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
               Height          =   240
               Left            =   2805
               TabIndex        =   19
               Top             =   570
               Width           =   735
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Documento"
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
               Height          =   240
               Left            =   105
               TabIndex        =   18
               Top             =   570
               Width           =   1080
            End
            Begin VB.Label Label18 
               Alignment       =   2  'Center
               BackColor       =   &H00808080&
               Caption         =   "Detalhes da Parcela"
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
               Left            =   15
               TabIndex        =   17
               Top             =   0
               Width           =   8010
            End
         End
         Begin VB.Frame Frame9 
            Caption         =   "Curva de Inadimplência - Por dias de atraso "
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3420
            Left            =   -74970
            TabIndex        =   66
            Top             =   540
            Width           =   7800
            Begin MSChart20Lib.MSChart grafico 
               Height          =   3165
               Left            =   45
               OleObjectBlob   =   "PagarDocumento.frx":41FE
               TabIndex        =   67
               Top             =   180
               Width           =   7695
            End
            Begin VB.Label lblGrafico1 
               Alignment       =   2  'Center
               BackColor       =   &H00000000&
               Caption         =   "SEM DADOS PARA O PERIODO INFORMADO"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00C0C0C0&
               Height          =   795
               Left            =   120
               TabIndex        =   76
               Top             =   1095
               Width           =   7470
            End
         End
         Begin VB.CommandButton Command2 
            Caption         =   "&Reimprimir"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1320
            Left            =   -70155
            Picture         =   "PagarDocumento.frx":669A
            Style           =   1  'Graphical
            TabIndex        =   65
            Top             =   5820
            Width           =   1605
         End
         Begin VB.CommandButton Command4 
            Caption         =   "&Extornar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1320
            Left            =   -73575
            Picture         =   "PagarDocumento.frx":6F29
            Style           =   1  'Graphical
            TabIndex        =   64
            Top             =   5820
            Width           =   1605
         End
         Begin VB.Frame Frame8 
            Height          =   1005
            Left            =   -74970
            TabIndex        =   60
            Top             =   7185
            Width           =   7815
            Begin VB.CommandButton Command3 
               Caption         =   "&Sair"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   750
               Left            =   3562
               Picture         =   "PagarDocumento.frx":7B9F
               Style           =   1  'Graphical
               TabIndex        =   61
               Top             =   195
               Width           =   1080
            End
            Begin VB.Label Label27 
               BackColor       =   &H00808080&
               Height          =   825
               Left            =   30
               TabIndex        =   62
               Top             =   135
               Width           =   7740
            End
         End
         Begin VB.Frame Frame1 
            Caption         =   "Informações Complementares do Pagamento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1350
            Left            =   -74970
            TabIndex        =   52
            Top             =   2730
            Width           =   7800
            Begin MSMask.MaskEdBox MaskEdBox1 
               DataField       =   "emissao"
               DataSource      =   "ctRecebidos"
               Height          =   330
               Left            =   105
               TabIndex        =   57
               Top             =   840
               Width           =   1725
               _ExtentX        =   3043
               _ExtentY        =   582
               _Version        =   393216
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
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox MaskEdBox2 
               DataField       =   "valorsemjuros"
               DataSource      =   "ctRecebidos"
               Height          =   330
               Left            =   2100
               TabIndex        =   58
               Top             =   840
               Width           =   1725
               _ExtentX        =   3043
               _ExtentY        =   582
               _Version        =   393216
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
               Format          =   "R$#,##0.00;R$#,##0.00"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox MaskEdBox4 
               DataField       =   "valorcomjuros"
               DataSource      =   "ctRecebidos"
               Height          =   330
               Left            =   5910
               TabIndex        =   59
               Top             =   840
               Width           =   1725
               _ExtentX        =   3043
               _ExtentY        =   582
               _Version        =   393216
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
               Format          =   "R$#,##0.00;R$#,##0.00"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox MaskEdBox3 
               DataField       =   "valorjuros"
               DataSource      =   "ctRecebidos"
               Height          =   330
               Left            =   3990
               TabIndex        =   63
               Top             =   855
               Width           =   1725
               _ExtentX        =   3043
               _ExtentY        =   582
               _Version        =   393216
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
               Format          =   "R$#,##0.00;R$#,##0.00"
               PromptChar      =   "_"
            End
            Begin VB.Label Label26 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Emissão"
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
               Left            =   105
               TabIndex        =   56
               Top             =   420
               Width           =   1725
            End
            Begin VB.Label Label25 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Juros"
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
               Left            =   3990
               TabIndex        =   55
               Top             =   420
               Width           =   1725
            End
            Begin VB.Label Label24 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Valor com Juros"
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
               Left            =   5910
               TabIndex        =   54
               Top             =   420
               Width           =   1725
            End
            Begin VB.Label Label23 
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Valor Devido"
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
               Left            =   2100
               TabIndex        =   53
               Top             =   420
               Width           =   1725
            End
         End
         Begin VB.Frame Frame7 
            BackColor       =   &H00000000&
            Height          =   945
            Left            =   0
            TabIndex        =   42
            Top             =   7305
            Width           =   7815
            Begin VB.CommandButton Command1 
               Caption         =   "&Confirma "
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   750
               Left            =   2220
               Picture         =   "PagarDocumento.frx":8848
               Style           =   1  'Graphical
               TabIndex        =   44
               Top             =   165
               Width           =   1080
            End
            Begin VB.CommandButton cmdClose 
               Caption         =   "&Sair"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   750
               Left            =   5100
               Picture         =   "PagarDocumento.frx":9431
               Style           =   1  'Graphical
               TabIndex        =   43
               Top             =   165
               Width           =   1080
            End
            Begin VB.Label Label15 
               BackColor       =   &H00808080&
               Height          =   765
               Left            =   30
               TabIndex        =   45
               Top             =   135
               Width           =   7740
            End
         End
         Begin VB.Frame fraEfetiva 
            BackColor       =   &H00000000&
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
            Height          =   1110
            Left            =   1605
            TabIndex        =   38
            Top             =   6225
            Width           =   4695
            Begin MSMask.MaskEdBox valorpago 
               Height          =   420
               Left            =   1800
               TabIndex        =   39
               Top             =   435
               Width           =   2055
               _ExtentX        =   3625
               _ExtentY        =   741
               _Version        =   393216
               BackColor       =   14286847
               ForeColor       =   0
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
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor Pago"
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
               Left            =   720
               TabIndex        =   40
               Top             =   540
               Width           =   915
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               BackColor       =   &H00404040&
               Caption         =   "Evetivação do Pagamento"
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
               Height          =   945
               Left            =   45
               TabIndex        =   41
               Top             =   135
               Width           =   4620
            End
         End
         Begin VB.Frame Frame6 
            BackColor       =   &H00000000&
            Height          =   1630
            Left            =   15
            TabIndex        =   24
            Top             =   4575
            Width           =   7860
            Begin VB.Frame Frame2 
               BackColor       =   &H00000000&
               Caption         =   "Pagamento em Atraso"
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
               Height          =   840
               Left            =   3210
               TabIndex        =   30
               Top             =   705
               Width           =   4425
               Begin MSMask.MaskEdBox juros 
                  Height          =   300
                  Left            =   2205
                  TabIndex        =   31
                  Top             =   420
                  Width           =   1500
                  _ExtentX        =   2646
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
               Begin MSMask.MaskEdBox valorcomjuros 
                  Height          =   300
                  Left            =   450
                  TabIndex        =   32
                  Top             =   420
                  Width           =   1410
                  _ExtentX        =   2487
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
               Begin VB.Label Label4 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Juros de Atraso"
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
                  Left            =   2280
                  TabIndex        =   34
                  Top             =   210
                  Width           =   1365
               End
               Begin VB.Label Label5 
                  Alignment       =   2  'Center
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Valor Com Juros"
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
                  Left            =   450
                  TabIndex        =   33
                  Top             =   210
                  Width           =   1410
               End
            End
            Begin VB.Frame Frame3 
               BackColor       =   &H00000000&
               Caption         =   "Pagamento Em Dia"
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
               Height          =   840
               Left            =   120
               TabIndex        =   25
               Top             =   720
               Width           =   2685
               Begin MSMask.MaskEdBox valorsemjuros 
                  Height          =   300
                  Left            =   480
                  TabIndex        =   26
                  Top             =   450
                  Width           =   1575
                  _ExtentX        =   2778
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   14286847
                  ForeColor       =   0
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
               Begin VB.Label Label3 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Valor Sem Juros"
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
                  Left            =   570
                  TabIndex        =   27
                  Top             =   240
                  Width           =   1380
               End
            End
            Begin MSMask.MaskEdBox datapagamento 
               Height          =   300
               Left            =   1530
               TabIndex        =   28
               Top             =   440
               Width           =   1320
               _ExtentX        =   2328
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   14871533
               ForeColor       =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox situacaotitulo 
               Height          =   300
               Left            =   5655
               TabIndex        =   29
               Top             =   420
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   -2147483639
               ForeColor       =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin VB.Label Label19 
               Alignment       =   2  'Center
               BackColor       =   &H00808080&
               Caption         =   "Pagamento de Conta"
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
               Left            =   15
               TabIndex        =   37
               Top             =   135
               Width           =   7980
            End
            Begin VB.Label Label8 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Situação do Titulo"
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
               Height          =   240
               Left            =   3855
               TabIndex        =   36
               Top             =   420
               Width           =   1755
            End
            Begin VB.Label Label22 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Data do Pgto"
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
               Height          =   240
               Left            =   120
               TabIndex        =   35
               Top             =   440
               Width           =   1230
            End
         End
         Begin MSDataGridLib.DataGrid DataGrid1 
            Bindings        =   "PagarDocumento.frx":A0DA
            Height          =   2070
            Left            =   30
            TabIndex        =   6
            Top             =   510
            Width           =   7830
            _ExtentX        =   13811
            _ExtentY        =   3651
            _Version        =   393216
            AllowUpdate     =   0   'False
            BackColor       =   14871533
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
            ColumnCount     =   7
            BeginProperty Column00 
               DataField       =   "titulo"
               Caption         =   "Doc"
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
               DataField       =   "digito"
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
            BeginProperty Column02 
               DataField       =   "valorrestante"
               Caption         =   "Valor"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#,##0.00 "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column03 
               DataField       =   "emissao"
               Caption         =   "Emissão"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column04 
               DataField       =   "dataresto"
               Caption         =   "Vencimento"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column05 
               DataField       =   "Detalhe"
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
            BeginProperty Column06 
               DataField       =   "mostrar"
               Caption         =   "< * >"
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
               MarqueeStyle    =   4
               BeginProperty Column00 
                  ColumnWidth     =   1080
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   780,095
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   1170,142
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1170,142
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   1154,835
               EndProperty
               BeginProperty Column05 
                  ColumnWidth     =   1349,858
               EndProperty
               BeginProperty Column06 
                  Alignment       =   2
                  ColumnWidth     =   510,236
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCredPagos 
            Bindings        =   "PagarDocumento.frx":A0F3
            Height          =   1935
            Left            =   -74955
            TabIndex        =   7
            Top             =   765
            Width           =   7845
            _ExtentX        =   13838
            _ExtentY        =   3413
            _Version        =   393216
            AllowUpdate     =   0   'False
            BackColor       =   14871533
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
            ColumnCount     =   6
            BeginProperty Column00 
               DataField       =   "titulo"
               Caption         =   "Doc"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   "dd/MM/yy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column01 
               DataField       =   "digito"
               Caption         =   "Pc"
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
               DataField       =   "VALORSEMJUROS"
               Caption         =   "Valor Devido"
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
            BeginProperty Column03 
               DataField       =   "VENCIMENTO"
               Caption         =   "Vencimento"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column04 
               DataField       =   "datapagamento"
               Caption         =   "Data Pgto"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "dd/MM/yy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
            EndProperty
            BeginProperty Column05 
               DataField       =   "valorpago"
               Caption         =   "Valor Pgto"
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
            SplitCount      =   1
            BeginProperty Split0 
               MarqueeStyle    =   4
               BeginProperty Column00 
                  ColumnWidth     =   1365,165
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   494,929
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   1319,811
               EndProperty
               BeginProperty Column03 
                  Alignment       =   2
                  ColumnWidth     =   1335,118
               EndProperty
               BeginProperty Column04 
                  Alignment       =   2
                  ColumnWidth     =   1365,165
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   1335,118
               EndProperty
            EndProperty
         End
         Begin VB.Frame fraAmortiza 
            BackColor       =   &H80000007&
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
            Height          =   950
            Left            =   2520
            TabIndex        =   46
            Top             =   6435
            Visible         =   0   'False
            Width           =   3030
            Begin MSMask.MaskEdBox saldorestante 
               Height          =   300
               Left            =   120
               TabIndex        =   47
               Top             =   555
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   14286847
               ForeColor       =   0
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
            Begin MSMask.MaskEdBox datapgrestante 
               Height          =   300
               Left            =   1560
               TabIndex        =   48
               Top             =   555
               Width           =   1335
               _ExtentX        =   2355
               _ExtentY        =   529
               _Version        =   393216
               BackColor       =   14286847
               ForeColor       =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin VB.Label Label7 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Data do Pagto"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   195
               Left            =   1560
               TabIndex        =   51
               Top             =   360
               Width           =   1275
            End
            Begin VB.Label Label6 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Restante"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H8000000E&
               Height          =   195
               Left            =   120
               TabIndex        =   50
               Top             =   360
               Width           =   780
            End
            Begin VB.Label Label20 
               Alignment       =   2  'Center
               BackColor       =   &H00404040&
               Caption         =   "Em caso de Amortização"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00D9FFFF&
               Height          =   795
               Left            =   30
               TabIndex        =   49
               Top             =   120
               Width           =   2955
            End
         End
         Begin MSMask.MaskEdBox mskCodigoDuplicata 
            DataField       =   "IdBaixaRec"
            DataSource      =   "ctRecebidos"
            Height          =   330
            Left            =   -73230
            TabIndex        =   80
            Top             =   6240
            Visible         =   0   'False
            Width           =   945
            _ExtentX        =   1667
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "R$#,##0.00;R$#,##0.00"
            PromptChar      =   "_"
         End
         Begin VB.Label Label31 
            Caption         =   "[Espaço] Marca/Desmarcar documento"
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
            Left            =   75
            TabIndex        =   81
            Top             =   2580
            Width           =   3570
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            Height          =   2340
            Left            =   30
            Top             =   6180
            Width           =   7830
         End
         Begin VB.Label Label21 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "RELAÇÃO DE DOCUMENTOS PAGOS - POR ORDEM DE PAGAMENTO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00E0E0E0&
            Height          =   300
            Left            =   -74985
            TabIndex        =   8
            Top             =   405
            Width           =   7845
         End
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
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
         Height          =   240
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   675
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome do Cliente"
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
         Height          =   240
         Left            =   1200
         TabIndex        =   3
         Top             =   120
         Width           =   1590
      End
   End
   Begin MSComDlg.CommonDialog IMPRESSORA 
      Left            =   6360
      Top             =   720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc data5 
      Height          =   330
      Left            =   735
      Top             =   1680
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
   Begin MSAdodcLib.Adodc tabela 
      Height          =   330
      Left            =   960
      Top             =   1845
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
      RecordSource    =   "select * from baixarec where codigo=null"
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
   Begin MSAdodcLib.Adodc ctareceber 
      Height          =   330
      Left            =   825
      Top             =   1845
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
      RecordSource    =   $"PagarDocumento.frx":A10D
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
      Height          =   330
      Left            =   465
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
      RecordSource    =   "select * from clientes where codigo=null order by nome"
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
   Begin MSAdodcLib.Adodc ctRecebidos 
      Height          =   330
      Left            =   615
      Top             =   1380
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
      RecordSource    =   $"PagarDocumento.frx":A1BA
      Caption         =   "ctRecebidos"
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
End
Attribute VB_Name = "PagarDoc2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nFilial As Integer
Public bCancela_EventoActiveForm As Boolean
Public Processo_Concluido As Boolean
Public bLiberarExtorno As Boolean


Private Sub cmdClose_Click()
            Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub codigocli_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Len(Trim(codigocli)) > 0 Then
      DataGrid1.SetFocus
   Else
      DataCombo1.SetFocus
   End If
ElseIf KeyAscii = 27 Then
       KeyAscii = 0
       Unload Me

End If
End Sub

Private Sub codigocli_LostFocus()
On Error GoTo skjdfkjs
 
If Len(Trim(codigocli)) > 0 Then
data1.RecordSource = "select * from clientes where codigo=" & Val(codigocli) & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
data1.Refresh
If data1.Recordset.RecordCount > 0 Then
   DataCombo1 = IIf(IsNull(data1.Recordset!nome), "", data1.Recordset!nome)
      
   MontaRecordset Val(codigocli), Form1.lojaAtual.Recordset!Codigo
   
   MontaGraficos
    
Else
   MsgBox "Cliente não cadastrado !!!", vbInformation, "Consulta de Cliente"
   codigocli = ""
   codigocli.SetFocus
End If
End If
Exit Sub
skjdfkjs:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command1_Click()

On Error GoTo errocommand1
    
    Dim cSequencia As String
    Dim vAmortizacao As Boolean

    If CCur(valorpago) < (CCur(valorsemjuros) + CCur(juros)) Then
        If Len(Trim(datapgrestante.Text)) > 0 And IsNumeric(saldorestante.Text) And Val(saldorestante.Text) > 0 Then
            If MsgBox("Confirma AMORTIZAÇÃO DO TÍTULO", vbYesNo, "Contas a Receber") = vbYes Then
                vAmortizacao = True
                nRet = 6
            Else
                saldorestante.SetFocus
                saldorestante.SelLength = Len(saldorestante.Text)
                Exit Sub
            End If
        Else
            nRet = MsgBox("O valor informado é MENOR do que o valor da parcela." & vbCrLf & "Você desejar << AMORTIZAR >> a conta ?", vbYesNoCancel, "Condições de Baixa")
            If nRet = vbYes Then
                fraEfetiva.Left = 120
                fraEfetiva.Width = 4335
                Label1.Width = 4275
                Label2.Left = 600
                valorpago.Left = 1560
                fraAmortiza.Visible = True
                fraAmortiza.Left = 4560
                saldorestante.Text = (CCur(valorsemjuros) + CCur(juros)) - CCur(valorpago)
                saldorestante.SetFocus
                saldorestante.SelLength = Len(saldorestante.Text)
                Exit Sub
            ElseIf nRet = vbNo Then
                nRet = 6
            ElseIf nRet = vbCancel Then
                Command1.SetFocus
                Exit Sub
            End If
        End If
    Else
        nRet = MsgBox("Confirma O VALOR DO PAGAMENTO ?", vbYesNo, "Contas a Receber")
    End If
    If nRet = 6 Then
        bCancela_EventoActiveForm = True
        FormasPG.nFilial = nFilial
        FormasPG.vCodigoControle = -Val(Replace(doc, "D", ""))
        FormasPG.cParcela = parcela
        FormasPG.vValorPG = valorpago
        FormasPG.vDataPG = datapagamento
        FormasPG.vCodCliente = codigocli.Text
        FormasPG.vNomeCliente = DataCombo1.Text
        FormasPG.vFormulario = Me.name
        FormasPG.Show 1
        
        If Processo_Concluido = False Then
            Command1.SetFocus
            Exit Sub
        End If
        
        If MsgBox("Deseja Emitir o RECIBO?", vbYesNo, "Recibo de Quitação") = vbYes Then
           impressora.ShowPrinter
           ImprimeRecibo doc, parcela, codcli, DataCombo1, vencimento, datapagamento, valorsemjuros, juros, valorpago
        End If
        If MsgBox("Deseja Emitir outra VIA?", vbYesNo, "Recibo de Quitação") = vbYes Then
        
           ImprimeRecibo doc, parcela, codcli, DataCombo1, vencimento, datapagamento, valorsemjuros, juros, valorpago
           
        End If
        
              
        fraEfetiva.Left = 1440
        fraEfetiva.Width = 4695
        Label1.Width = 4635
        Label2.Left = 720
        valorpago.Left = 1800
        fraAmortiza.Left = 2160
        saldorestante.Text = 0
        fraAmortiza.Visible = True
        
        doc = ""
        parcela = ""
        datapagamento = ""
        valorsemjuros = 0
        valorcomjuros = 0
        valorpago = 0
        situacaotitulo = ""
        
        MontaRecordset Val(codigocli), Form1.lojaAtual.Recordset!Codigo
        'ctareceber.RecordSource = "select * from areceber where codcliente=" & Val(codigocli) & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
        'ctareceber.Refresh
        
       ' ctRecebidos.RecordSource = "SELECT     Areceber.CODIGO, Areceber.titulo, Areceber.digito, BaixaRec.datapagamento, BaixaRec.valorpago, Areceber.emissao, BaixaRec.vencimento, " & _
                      "baixarec.valorjuros , baixarec.valorcomjuros, baixarec.valorsemjuros,baixarec.valorjuros " & _
                      "FROM  Areceber INNER JOIN " & _
                      "BaixaRec ON Areceber.CODIGO = BaixaRec.CODIGO " & _
                      "WHERE     (NOT (BaixaRec.datapagamento IS NULL)) and " & _
                      "areceber.codcliente=" & Val(codcli) & " and loja=" & Form1.lojaAtual.Recordset!Codigo & " ORDER BY BaixaRec.datapagamento DESC"
       ' ctRecebidos.Refresh
        
        
        DataGrid1.SetFocus
           
    End If

Exit Sub
errocommand1:
MsgBox Err.Description
Resume Next
End Sub
 
Private Sub ImprimeRecibo(cDoc As String, cParcela As String, nCodCliente As Integer, cNomeCliente As String, _
                          dVencimento As Date, dDataPagamento As Date, nValorSemJuros As Currency, _
                          nValorJuros As Currency, nValorPago As Currency)
On Error GoTo eorjkrj
         
         
         
         cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
         cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
         cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
         cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
         cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado
         
         Printer.ScaleMode = 1
         Printer.CurrentX = 1
         Printer.CurrentY = 1
          
        
         Printer.Print cNomeEmpresaAtiva
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cEndeEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Fone: " & cFoneEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "----------**   R  E  C  I  B  O   **------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "Documento       : " & cDoc & "-" & cParcela
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "CLIENTE         : " & nCodCliente & "-" & cNomeCliente
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "VENCIMENTO      : " & dVencimento
         Printer.CurrentY = Printer.CurrentY + 10
                 
         
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "DATA            : " & dDataPagamento
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "VALOR SEM JUROS : R$ " & Format(nValorSemJuros, "###0.00")
         Printer.CurrentY = Printer.CurrentY + 10
         
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "JUROS           : R$ " & Format(nValorJuros, "###0.00")
         Printer.CurrentY = Printer.CurrentY + 10
                
                 
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "VALOR           : R$ " & Format(nValorPago, "###0.00")
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------------------------------------------------"
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print "------******* " & Trim(cNomeEmpresaAtiva) & " *******------------"
         Printer.Print " "
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         Printer.Print "IMPRESSO EM:" & Format(date, "DD/MM/YYYY") & " AS " & Time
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
         Printer.CurrentY = Printer.CurrentY + 10
         Printer.Print " "
         
         Printer.EndDoc
         
         
         
Exit Sub
eorjkrj:
MsgBox Err.Description
End Sub
Private Sub Command1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub Data9_Validate(Action As Integer, Save As Integer)

End Sub

Private Sub Command2_Click()
On Error GoTo djhsdjsh

With ctRecebidos.Recordset
     If .AbsolutePosition > 0 Then
        impressora.ShowPrinter
        ImprimeRecibo !TITULO, !Digito, codcli, DataCombo1, !vencimento, !datapagamento, !valorsemjuros, !valorjuros, !valorpago
     End If


End With
Exit Sub
djhsdjsh:
MsgBox Err.Description

End Sub

Private Sub Command2_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
End If
End Sub

Private Sub Command3_Click()
Unload Me
End Sub

Private Sub Command4_Click()
On Error GoTo skdjskdj

With ctRecebidos.Recordset
     If .AbsolutePosition > 0 Then
        
        If AutorizarExtorno(!TITULO, !Digito) Then
            If MsgBox("CONFIRMA O EXTORNO DO RECEBIMENTO REFERENTE AO TITULO  " & !TITULO & "." & !Digito & " ?", vbYesNo + vbInformation, "Extorno de Recebimento") = vbYes Then
               If Not ExtornarRecebimento(!TITULO, !Digito, Form1.lojaAtual.Recordset!Codigo, CInt(cCodCaixa), !vencimento, !valorsemjuros, !idBaixaRec, ctRecebidos.ConnectionString) Then
                  MsgBox "Não foi realizado o extorno recebimento do documento!!!", vbInformation
               Else
                  MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo
                  If Len(Trim(!TITULO)) > 0 Then
                      Set dbgFormasPagamentos.DataSource = RetornaFormaDePagamento(!TITULO, !Digito, ctRecebidos.ConnectionString)
                  Else
                     Set dbgFormasPagamentos.DataSource = RetornaFormaDePagamento("-", "-", ctRecebidos.ConnectionString)
                  End If
                  
                  mskCodigoDuplicata_Change
                  
                  MsgBox "O Recebimento do Documento " & !TITULO & "." & !Digito & " extornado com sucesso !!!", vbInformation, "Extorno de Recebimento"
               End If
            End If
        Else
             MsgBox "Você NÃO POSSUI PERMISSÃO para Extornar este recebimento", vbInformation, "Extorno de Recebimento"
        End If
     End If
End With

Exit Sub
skdjskdj:
MsgBox Err.Description
Resume Next
End Sub
Function AutorizarExtorno(cTitulo As String, cDigito As String) As Boolean

On Error GoTo sdjskdjsk
bLiberarExtorno = False
bCancela_EventoActiveForm = True
LiberarComSenha.dados = "Duplicata " & cTitulo & " - Parcela " & cDigito
LiberarComSenha.vLiberarExtornoRecebimentoDuplicata = "S"
LiberarComSenha.Show 1

AutorizarExtorno = bLiberarExtorno

nRet = Auditar("Extorno de Recebimento", "Liberou o extorno da duplicata " & cTitulo & "-Parcela " & cDigito)

Exit Function
sdjskdjsk:
MsgBox Err.Description

End Function
Function ExtornarRecebimento(cTitulo As String, cDigito As String, nLoja As Integer, nCodCaixa As Integer, dVencimento As Date, nValorPago As Currency, nIdBaixaRec As Double, cStringConexao As String) As Boolean
On Error GoTo skdjskdjsk

Dim bRetorno As Boolean
           
InicializaConexao cStringConexao

bRetorno = Controle_ExtornarRecebimento(cTitulo, cDigito, nLoja, nCodCaixa, dVencimento, nValorPago, nIdBaixaRec)
          
TerminaConexao Not bRetorno

ExtornarRecebimento = bRetorno

Exit Function
skdjskdjsk:
MsgBox Err.Description

End Function
Function Controle_ExtornarRecebimento(cTitulo As String, cDigito As String, nLoja As Integer, nCodCaixa As Integer, dVencimento As Date, nValorPago As Currency, nIdBaixaRec As Double) As Boolean
On Error GoTo skdjskdjk

Dim cIdRecebimento As String
Dim cNumeroParcelaGerada As String
Dim cControleCX As String

cControleCX = ObtemControleCX(nCodCaixa, nLoja)

cIdRecebimento = nIdBaixaRec

If VerificaControleCX_Vinculado_ao_Recebimento(cIdRecebimento, cControleCX) Then
   If Not Excluir_RegistroCaixa_Recebimento(cIdRecebimento) Then Exit Function
End If
   
cNumeroParcelaGerada = ObtemNumeroParcelasGeradas(cIdRecebimento)

If Len(Trim(cNumeroParcelaGerada)) = 0 Then Exit Function

If Not Excluir_DadosOrc_Vinculado_Ao_Recebimento(cNumeroParcelaGerada) Then Exit Function

If Not Atendimento_ExcluirVendaCartao(0, nLoja, cIdRecebimento) Then Exit Function

If Not Atendimento_ExcluirCheques(0, nLoja, cIdRecebimento) Then Exit Function

If Not Atendimento_ExcluirCrediario(0, nLoja, cNumeroParcelaGerada) Then Exit Function

If Not ExtornaDuplicata_AtualizaSituacaoDuplicata(cTitulo, cDigito, CDbl(cIdRecebimento), nValorPago, dVencimento) Then Exit Function

Controle_ExtornarRecebimento = True

Exit Function
skdjskdjk:
 
End Function
Function ExtornaDuplicata_AtualizaSituacaoDuplicata(cTitulo As String, cDigito As String, nIdBaixa As Double, nValorPago As Currency, dVencimento As Date) As Boolean
On Error GoTo sdkjsjkd

Dim cStringSQL As String
Dim nNumeroBaixas As Integer
Dim cNovaSituacaoDuplicata As String

cStringSQL = "delete from baixarec where chaveunica=" & nIdBaixa

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "select count(*) NumeroBaixas from baixarec where titulo='" & cTitulo & "' and digito='" & cDigito & "' and valorpago >0"

nNumeroBaixas = cnConexaoUniversal.Execute(cStringSQL)!NumeroBaixas

If nNumeroBaixas > 0 Then 'Exclusao de amortização
   cNovaSituacaoDuplicata = "A"
Else
   cNovaSituacaoDuplicata = "N"
End If

cStringSQL = "update areceber set situacao='" & cNovaSituacaoDuplicata & "' , " & IIf(cNovaSituacaoDuplicata = "N", "valorrestante=valor", "valorrestante=valorrestante+" & Replace(CStr(nValorPago), ",", ".")) & ",dataresto='" & Format(dVencimento, "mm/dd/yy") & "' where titulo='" & cTitulo & "' and digito='" & cDigito & "' and loja=" & Form1.lojaAtual.Recordset!Codigo

cnConexaoUniversal.Execute cStringSQL

ExtornaDuplicata_AtualizaSituacaoDuplicata = True

Exit Function
sdkjsjkd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ExtornaDuplicata_AtualizaSituacaoDuplicata", vbInformation
End Function
Function Excluir_DadosOrc_Vinculado_Ao_Recebimento(cIdRecebimento As String) As Boolean
On Error GoTo fskjdskj

Dim cStringSQL As String

cStringSQL = "delete from dadosorc where codigo='" & cIdRecebimento & "'"

cnConexaoUniversal.Execute cStringSQL

Excluir_DadosOrc_Vinculado_Ao_Recebimento = True

Exit Function
fskjdskj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Excluir_DadosOrc_Vinculado_Ao_Recebimento", vbInformation

End Function
Function Excluir_RegistroCaixa_Recebimento(cIdBaixaRec) As Boolean
On Error GoTo sdkskj

Dim cStringSQL As String

cStringSQL = "delete from caixa where CODIGOORC='" & cIdBaixaRec & "-R'"

cnConexaoUniversal.Execute cStringSQL

Excluir_RegistroCaixa_Recebimento = True

Exit Function
sdkskj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Excluir_RegistroCaixa_Recebimento", vbInformation
End Function
Function ObtemNumeroParcelasGeradas(cIdRecebimento As String) As String
On Error GoTo fkjdkj

Dim cNumeroParcelaGerada As String
Dim cStringSQL As String

cStringSQL = "select codigo from dadosorc where innomeorc='" & cIdRecebimento & "-R'"

cNumeroParcelaGerada = cnConexaoUniversal.Execute(cStringSQL)!Codigo

ObtemNumeroParcelasGeradas = cNumeroParcelaGerada

Exit Function
fkjdkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ObtemIdRecebimento", vbInformation
End Function

Function ObtemIdRecebimento(cTitulo As String, cDigito As String, nLoja As Integer, cControleCX As String) As String
On Error GoTo fkjdkj

Dim cIdRecebimento As String
Dim cStringSQL As String

cStringSQL = "select codigoorc from caixa where numero_duplicata='" & cTitulo & "' and parcela_duplicata='" & cDigito & "' and controlecx='" & cControleCX & "' and loja=" & nLoja

cIdRecebimento = cnConexaoUniversal.Execute(cStringSQL)!CodigoOrc

ObtemIdRecebimento = cIdRecebimento

Exit Function
fkjdkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ObtemIdRecebimento", vbInformation
End Function
Function ObtemControleCX(nCodigoCaixa As Integer, nLoja As Integer) As String
On Error GoTo dkfjdkfj
Dim cStringSQL As String

cStringSQL = "SELECT controlecx FROM caixas WHERE codigo=" & nCodigoCaixa & " AND Loja=" & nLoja & " ORDER BY codigo"

ObtemControleCX = cnConexaoUniversal.Execute(cStringSQL)!controleCx

Exit Function
dkfjdkfj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ObtemControleCX", vbInformation

End Function
Function VerificaControleCX_Vinculado_ao_Recebimento(cIdBaixaRec As String, cControleCX As String) As Boolean
On Error GoTo kfjdskjsk

Dim cStringSQL As String
Dim RST_TMP As New ADODB.Recordset

cStringSQL = "select controlecx from caixa where codigoorc='" & cIdBaixaRec & "-R' and not numero_duplicata is null"

Set RST_TMP = cnConexaoUniversal.Execute(cStringSQL)

If RST_TMP.RecordCount > 0 Then
   If IIf(IsNull(RST_TMP!controleCx), "", RST_TMP!controleCx) = cControleCX Then
      VerificaControleCX_Vinculado_ao_Recebimento = True
   End If
End If

Exit Function
kfjdskjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "VerificaControleCX_Vinculado_Ao_Recebimento", vbInformation
End Function

Private Sub Command4_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
End If
End Sub

Private Sub Command5_Click()
On Error GoTo dksjdskj

If Not IsDate(mskDataFinalAmostragem) Then
   MsgBox "Data final da amostragem INVALIDA !!!", vbInformation
   Exit Sub
End If
If Not IsDate(mskDataInicialAmostragem) Then
   MsgBox "Data inicial da amostragem INVALIDA !!!", vbInformation
       Exit Sub
End If
If Not IsNumeric(codcli) Then
   MsgBox "Cliente informado invalido !!!", vbInformation
   Exit Sub
End If

MontaGraficoCurvaAtraso GeraDadosGrafico_CurvaAtraso(codigocli, ctRecebidos.ConnectionString, mskDataInicialAmostragem, mskDataFinalAmostragem)
      
MontaGraficoEndividamento GeraDadosGrafico_Endividamento(codigocli, ctRecebidos.ConnectionString, mskDataInicialAmostragem, mskDataFinalAmostragem)
      

Exit Sub
dksjdskj:
MsgBox Err.Description

End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  If Len(Trim(DataCombo1)) > 0 Then
     DataGrid1.SetFocus
  Else
     doc.SetFocus
  End If
End If
End Sub

Private Sub DataCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdkjfdkj

If KeyCode >= 32 And KeyCode <> vbKeyUp And KeyCode <> vbKeyDown Then
    
    data1.RecordSource = "select codigo,nome from clientes where nome like '" & DataCombo1 & "%' and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
    data1.Refresh


End If

Exit Sub
sdkjfdkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo skjdfkjs
If Len(Trim(DataCombo1)) > 0 Then

data1.RecordSource = "select * from clientes where nome='" & DataCombo1 & "' and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
data1.Refresh

If data1.Recordset.RecordCount > 0 Then
   codigocli = data1.Recordset!Codigo
   
   MontaRecordset Val(codigocli), Form1.lojaAtual.Recordset!Codigo
   
   If ctareceber.Recordset.RecordCount = 0 Then
      MsgBox "Cliente não possui duplicatas em aberto", vbInformation, "Cliente sem Débito"
      DataGrid1.SetFocus
   End If
   
   If ctRecebidos.Recordset.RecordCount > 0 Then
      MontaGraficos
   Else
      grafico.Visible = False
      grafico2.Visible = False
   End If
   
Else
   MsgBox "Cliente não cadastrado !!!", vbInformation, "Consulta de Cliente"
   codigocli = ""
   codigocli.SetFocus
End If
End If
Exit Sub
skjdfkjs:
MsgBox Err.Description
Resume Next

End Sub
Function MontaGraficos()
On Error GoTo sdkjskdj
      Dim dDataVencimentoFinal  As Date
      Dim dDataVencimentoInicial  As Date
      
      dDataVencimentoFinal = DateAdd("d", -1, CDate("01/" & Month(DateAdd("m", 1, date)) & "/" & Year(DateAdd("m", 1, date))))
      dDataVencimentoInicial = CDate("01/" & Month(DateAdd("m", -12, date)) & "/" & Year(DateAdd("m", -12, date)))
 
      mskDataInicialAmostragem.Mask = ""
      mskDataInicialAmostragem = dDataVencimentoInicial
        
      mskDataFinalAmostragem.Mask = ""
      mskDataFinalAmostragem = dDataVencimentoFinal

      MontaGraficoCurvaAtraso GeraDadosGrafico_CurvaAtraso(codigocli, ctRecebidos.ConnectionString, dDataVencimentoInicial, dDataVencimentoFinal)
      
      MontaGraficoEndividamento GeraDadosGrafico_Endividamento(codigocli, ctRecebidos.ConnectionString, dDataVencimentoInicial, dDataVencimentoFinal)
      
Exit Function
sdkjskdj:
MsgBox Err.Description

End Function
Function MontaRecordset(nCodigoCliente As Integer, nLoja As Integer, Optional cIndice As String)
On Error GoTo SDJSKJK
   
   
   ctareceber.RecordSource = "select * , Detalhe = CASE WHEN situacao = 'Q' THEN 'Quitado' WHEN situacao = 'A' THEN 'Amortizado' WHEN situacao = 'N' THEN 'Pendente' END " & _
                             "from areceber where codcliente=" & nCodigoCliente & " and loja=" & nLoja & " and situacao <>'Q'"
   ctareceber.Refresh
   With ctareceber.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           While Not .EOF
                     !mostrar = ""
                     .Update
                     .MoveNext
           Wend
           .MoveFirst
        End If
   End With
   
    
   ctRecebidos.RecordSource = "SELECT     Areceber.CODIGO, Areceber.titulo, Areceber.digito, BaixaRec.datapagamento, BaixaRec.valorpago, Areceber.emissao, BaixaRec.vencimento, " & _
                      "baixarec.valorjuros , baixarec.valorcomjuros, baixarec.valorsemjuros,baixarec.valorjuros, baixarec.chaveunica idBaixaRec " & _
                      "FROM  Areceber INNER JOIN " & _
                      "BaixaRec ON Areceber.CODIGO = BaixaRec.CODIGO " & _
                      "WHERE     (NOT (BaixaRec.datapagamento IS NULL)) and " & _
                      "areceber.codcliente=" & nCodigoCliente & " and loja=" & nLoja & " ORDER BY  " & IIf(Len(Trim(cIndice)) = 0, " BaixaRec.datapagamento DESC", cIndice)
   ctRecebidos.Refresh
   
Exit Function
SDJSKJK:
MsgBox Err.Description

End Function
Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo errodatapagamento
    
    If KeyAscii = 27 Then
       MontaRecordset -1, -1
       grafico.Visible = False
       grafico2.Visible = False
       codigocli.SetFocus
       codigocli = ""
       DataCombo1 = ""
       KeyAscii = 0
    End If
    If KeyAscii = 32 Then
       If ctareceber.Recordset.AbsolutePosition > 0 Then
          If DataGrid1.Columns(6).Value = "*" Then
             DataGrid1.Columns(6).Value = ""
          Else
             DataGrid1.Columns(6).Value = "*"
          End If
       End If
    End If
    
    If KeyAscii = 13 And ctareceber.Recordset.AbsolutePosition > 0 Then
        KeyAscii = 0
        Dim nCodigoDupl As Double
        With ctareceber.Recordset
              nCodigoDupl = !Codigo
             .MoveFirst
             .Find "mostrar='*'"
             If Not .EOF Then
                .Filter = "mostrar='*'"
             Else
                .MoveFirst
                .Find "codigo=" & nCodigoDupl
             End If
        End With
        If IsNull(ctareceber.Recordset!TITULO) = False Then
            
            doc = ctareceber.Recordset!TITULO
        Else
            MsgBox "O campo 'Numero do Documento' é inválido.", vbInformation, "DinnamuS"
            Exit Sub
        End If
        parcela = ctareceber.Recordset!Digito
        parcela.SetFocus
    End If

Exit Sub
errodatapagamento:
MsgBox Err.Description
Resume Next
End Sub

Private Sub datapagamento_GotFocus()
            datapagamento = date
            datapagamento.Mask = "99/99/99"
            datapagamento.SelLength = 8
End Sub

Private Sub datapagamento_KeyPress(KeyAscii As Integer)
On Error GoTo errodatapagamento

If KeyAscii = 27 Then
    Unload Me
End If


            If KeyAscii = 13 Then
               nJuros = 0
               nIncidencia = 1
               nTipoJuros = 1
               nValorResto = 0
               nValorDoc = valor
               dVencimento = vencimento
               nValorJurosAtraso = 0
                
               nJuros = IIf(IsNull(Form1.lojaAtual.Recordset!juros), 0, Form1.lojaAtual.Recordset!juros)
               nTipoJuros = IIf(IsNull(Form1.lojaAtual.Recordset!TIPO), 2, Form1.lojaAtual.Recordset!TIPO)
               nIncidencia = IIf(IsNull(Form1.lojaAtual.Recordset!Incidencia), 2, Form1.lojaAtual.Recordset!Incidencia)
               
               nDiasAtraso = DateDiff("d", dVencimento, datapagamento)
               
               If nDiasAtraso > 0 Then
                
                  situacaotitulo = "Atraso de " & nDiasAtraso & " Dia(s)"
                  If nTipoJuros = 1 Then
                     nValorJuros = nJuros * nDiasAtraso
                  Else
                     nValorJuros = (((nValorDoc * nJuros) / 100) / 30) * nDiasAtraso
                  End If
                  valorsemjuros = nValorDoc
                  
                  valorcomjuros = nValorDoc + Round2(nValorJuros, 2)
                  juros = Round2(nValorJuros, 2)
                  valorpago = valorcomjuros
                  juros.Visible = True
                  valorcomjuros.Visible = True
                  juros.SetFocus
                  juros.SelLength = Len(juros)
                  
               Else
                  situacaotitulo = "Titulo não Venceu"
                  valorsemjuros = nValorDoc
                  juros = 0
                  valorcomjuros = 0
                  valorpago = nValorDoc
                  valorpago.SelLength = Len(valorpago)
                  valorpago.SetFocus
               End If
            End If
Exit Sub
errodatapagamento:
MsgBox Err.Description
Resume Next
End Sub

Private Sub datapagamento_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub datapagamento_LostFocus()
datapagamento.Mask = ""
End Sub

Private Sub datapgrestante_GotFocus()
            datapgrestante.Mask = "99/99/99"
            datapgrestante.SelLength = Len(datapgrestante)
End Sub

Private Sub datapgrestante_KeyPress(KeyAscii As Integer)
On Error GoTo dtapgrestante
    If KeyAscii = 13 Then
        If Not IsDate(datapgrestante) Then
           MsgBox "É Necessário digitar um Data valida", vbInformation
           Exit Sub
        Else
            Command1.SetFocus
            Command1_Click
        End If
    End If
Exit Sub
dtapgrestante:
MsgBox Err.Description
Resume Next
End Sub

Private Sub datapgrestante_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub datapgrestante_LostFocus()
    If IsDate(datapgrestante.Text) = False Then
        MsgBox "Data inválida.", vbInformation, "Automação DinnamuS"
        datapgrestante.SetFocus
        Exit Sub
    End If
    datapgrestante.Mask = ""
End Sub

Private Sub dbgCredPagos_HeadClick(ByVal ColIndex As Integer)
On Error Resume Next

If Len(Trim(codcli)) > 0 Then

ordena_consulta ColIndex, codcli, Form1.lojaAtual.Recordset!Codigo

End If

End Sub

Private Sub dbgCredPagos_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
End If
End Sub

Private Sub dbgFormasPagamentos_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
End If
End Sub

Private Sub doc_KeyPress(KeyAscii As Integer)
On Error GoTo skjsadjksa


If KeyAscii = 13 Then
   parcela.SetFocus
End If
If KeyAscii = 27 Then
    Unload Me
End If




Exit Sub
skjsadjksa:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()

On Error Resume Next

If Not bCancela_EventoActiveForm Then
    
    
    tabela.Refresh
    SSTab1.Tab = 0
    
    codigocli.SetFocus
Else
    bCancela_EventoActiveForm = False
End If
End Sub

 
Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
End If

End Sub

Private Sub Form_Load()
nRet = VerificaAcesso(Me.name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
End Sub

Private Sub juros_GotFocus()
        If Len(Trim(juros)) = 0 Then
            juros = 0
         End If
End Sub

Private Sub juros_KeyPress(KeyAscii As Integer)
On Error GoTo ERROJUROS
            If KeyAscii = 13 Then
               valorpago = CCur(valorsemjuros) + CCur(juros)
               valorpago.SetFocus
               valorpago.SelLength = Len(valorpago)
            End If
Exit Sub
ERROJUROS:
MsgBox Err.Description
End Sub

Private Sub juros_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
   Unload Me
End If
End Sub

Private Sub MaskEdBox5_Change()

End Sub

Private Sub MaskEdBox5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub mskCodigoDuplicata_Change()
On Error GoTo sdkjskdjs


If ctRecebidos.Recordset.AbsolutePosition > 0 Then
    If IsNumeric(mskCodigoDuplicata) Then
       Set dbgFormasPagamentos.DataSource = RetornaFormaDePagamento(mskCodigoDuplicata, ctRecebidos.Recordset!Digito, ctRecebidos.ConnectionString)
    Else
       Set dbgFormasPagamentos.DataSource = Nothing
    End If
End If

Exit Sub
sdkjskdjs:
MsgBox Err.Description
End Sub

Private Sub mskDataFinalAmostragem_GotFocus()
mskDataFinalAmostragem.Mask = "99/99/99"
mskDataFinalAmostragem.SelStart = 0
mskDataFinalAmostragem.SelLength = 8

End Sub

Private Sub mskDataFinalAmostragem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskDataInicialAmostragem_GotFocus()
mskDataInicialAmostragem.Mask = "99/99/99"
mskDataInicialAmostragem.SelStart = 0
mskDataInicialAmostragem.SelLength = 8
End Sub

Private Sub mskDataInicialAmostragem_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub
Function RetornaFormaDePagamento(cTitulo As String, cDigito As String, cStringConexao As String) As ADODB.Recordset
On Error GoTo sdkjskdjs

Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String

cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

cStringSQL = "select distinct pagtoorc.forma,pagtoorc.grupoforma,pagtoorc.valor " & _
             "From dadosorc " & _
             "inner join pagtoorc on dadosorc.codigo=pagtoorc.codigo " & _
             "inner join caixa on caixa.codigoorc=dadosorc.innomeorc " & _
             "where caixa.codigoorc='" & cTitulo & "-R' and parcela_duplicata='" & cDigito & "'"

Set RetornaFormaDePagamento = cnConexao.Execute(cStringSQL)

Exit Function
sdkjskdjs:
MsgBox Err.Description

End Function
Private Sub parcela_KeyPress(KeyAscii As Integer)
On Error GoTo dkjdkf
If KeyAscii = 13 Then
   'ctareceber.RecordSource = "select * from areceber where titulo ='" & doc & "' and digito='" & parcela & "' and loja=" & Form1.lojaAtual.Recordset!Codigo & " and situacao <>'Q'"
   'ctareceber.Refresh
   
   With ctareceber.Recordset
        If .RecordCount = 0 Then
            MsgBox "Documento não cadastradado ou já está pago"
            parcela = ""
            doc = ""
            doc.SetFocus
        Else
           datapagamento.SetFocus
        End If
   End With
   
   
End If

If KeyAscii = 27 Then
    Unload Me
End If

   Exit Sub
   
dkjdkf:
   MsgBox Err.Description

End Sub

Private Sub saldorestante_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       datapgrestante.SetFocus
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub saldorestante_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = 27 Then
       Unload Me
    End If
End Sub

Private Sub SSTab1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
End If
End Sub

Private Sub valorcomjuros_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub valorpago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
            Command1.SetFocus
            Command1_Click
    End If
End Sub

Private Sub valorpago_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then
   Unload Me
End If
End Sub
Function GeraDadosGrafico_Endividamento(nCodigoCliente As Double, cStringConexao As String, Optional dDataVencimentoIncial As Date, Optional dDataVencimentoFinal As Date) As ADODB.Recordset
On Error GoTo sdkjsk
Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String
 

cStringSQL = "SELECT     Areceber.codcliente, REPLICATE(0, 2 - LEN(CAST(MONTH(Areceber.VENCIMENTO) AS VARCHAR(2)))) + CAST(MONTH(Areceber.VENCIMENTO) " & _
                 "AS VARCHAR(2)) + '/' + CAST(YEAR(Areceber.VENCIMENTO) AS VARCHAR(4)) AS MES_ANO, " & _
                 "COUNT(Areceber.CODIGO) AS COMPRAS" & _
                 " FROM         Areceber " & _
                 "Where codcliente = " & nCodigoCliente & _
                 " and Areceber.vencimento >='" & Format(dDataVencimentoIncial, "mm/dd/yy") & "' and Areceber.vencimento <='" & Format(dDataVencimentoFinal, "mm/dd/yy") & "'" & _
                 " GROUP BY Areceber.codcliente,      REPLICATE(0, 2 - LEN(CAST(MONTH(Areceber.VENCIMENTO) AS VARCHAR(2)))) + CAST(MONTH(Areceber.VENCIMENTO) " & _
                 " AS VARCHAR(2)) + '/' + CAST(YEAR(Areceber.VENCIMENTO) AS VARCHAR(4)) ORDER BY MES_ano"
                 
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

Set GeraDadosGrafico_Endividamento = cnConexao.Execute(cStringSQL)



Exit Function
sdkjsk:
MsgBox Err.Description
Resume Next
End Function


Function GeraDadosGrafico_CurvaAtraso(nCodigoCliente As Double, cStringConexao As String, Optional dDataVencimentoIncial As Date, Optional dDataVencimentoFinal As Date) As ADODB.Recordset
On Error GoTo sdkjsk
Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String
 
 

cStringSQL = "SELECT     Areceber.codcliente, REPLICATE(0, 2 - LEN(CAST(MONTH(BaixaRec.VENCIMENTO) AS VARCHAR(2)))) + CAST(MONTH(BaixaRec.VENCIMENTO) " & _
                 "AS VARCHAR(2)) + '/' + CAST(YEAR(BaixaRec.VENCIMENTO) AS VARCHAR(4)) AS MES_ANO, " & _
                 "COUNT(Areceber.CODIGO) AS COMPRAS, MAX(DATEDIFF(dd, " & _
                 "BaixaRec.VENCIMENTO, BaixaRec.datapagamento)) AS maior, MIN(DATEDIFF(dd, BaixaRec.VENCIMENTO, BaixaRec.datapagamento)) AS menor, " & _
                 "AVG(DateDiff(dd, baixarec.vencimento, baixarec.datapagamento)) As media " & _
                 "FROM         Areceber INNER JOIN " & _
                 "BaixaRec ON Areceber.CODIGO = BaixaRec.CODIGO " & _
                 "Where codcliente = " & nCodigoCliente & _
                 "and baixarec.vencimento >='" & Format(dDataVencimentoIncial, "mm/dd/yy") & "' and baixarec.vencimento <='" & Format(dDataVencimentoFinal, "mm/dd/yy") & "'" & _
                 "GROUP BY Areceber.codcliente,      REPLICATE(0, 2 - LEN(CAST(MONTH(BaixaRec.VENCIMENTO) AS VARCHAR(2)))) + CAST(MONTH(BaixaRec.VENCIMENTO) " & _
                 "AS VARCHAR(2)) + '/' + CAST(YEAR(BaixaRec.VENCIMENTO) AS VARCHAR(4)) ORDER BY MES_ano"
                 
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

Set GeraDadosGrafico_CurvaAtraso = cnConexao.Execute(cStringSQL)



Exit Function
sdkjsk:
MsgBox Err.Description
Resume Next
End Function
Function MontaGraficoCurvaAtraso(rstDados As ADODB.Recordset)
On Error GoTo skdjsk
 

With rstDados
     If .RecordCount > 0 Then
        Dim nNumeroRegistros As Integer
        nNumeroRegistros = rstDados.RecordCount
        Dim arrValues()
        ReDim arrValues(1 To nNumeroRegistros, 1 To 4)
                
        Dim i As Integer
        i = 1
        .MoveFirst
        While Not .EOF
               
              arrValues(.AbsolutePosition, 1) = !mes_ano
              arrValues(.AbsolutePosition, 2) = !maior
              arrValues(.AbsolutePosition, 3) = !menor
              arrValues(.AbsolutePosition, 4) = !media
              
               
              i = i + 1
              
              .MoveNext
        Wend
        grafico.Visible = True
         
        
        grafico.ChartData = arrValues
        grafico.Column = 1
        grafico.ColumnLabel = "Maior"
        grafico.Column = 2
        grafico.ColumnLabel = "Media"
        grafico.Column = 3
        grafico.ColumnLabel = "Menor"
        
         
   Else
        grafico.Visible = False
         
   End If
End With
 

Exit Function
skdjsk:
MsgBox Err.Description
End Function
Function MontaGraficoEndividamento(rstDados As ADODB.Recordset)
On Error GoTo skdjsk
 

With rstDados
     If .RecordCount > 0 Then
        Dim nNumeroRegistros As Integer
        nNumeroRegistros = rstDados.RecordCount
        Dim arrValues()
        
        ReDim arrValues(1 To nNumeroRegistros, 1 To 2)
        Dim i As Integer
        i = 1
        .MoveFirst
        While Not .EOF
              
              arrValues(.AbsolutePosition, 1) = !mes_ano
              arrValues(.AbsolutePosition, 2) = !compras
              
              i = i + 1
              
              .MoveNext
        Wend
         
        grafico2.Visible = True
       
        
        grafico2.ChartData = arrValues
   Else
        
        grafico2.Visible = False
   End If
End With
 

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Function ordena_consulta(nIdCol As Integer, nCodigoCliente As Integer, nLoja As Integer) As ADODB.Recordset
On Error GoTo kjsdksjkj

Dim cIndice As String
   ctRecebidos.RecordSource = "SELECT     Areceber.CODIGO, Areceber.titulo, Areceber.digito, BaixaRec.datapagamento, BaixaRec.valorpago, Areceber.emissao, BaixaRec.vencimento, " & _
                      "baixarec.valorjuros , baixarec.valorcomjuros, baixarec.valorsemjuros,baixarec.valorjuros, baixarec.chaveunica idBaixaRec " & _
                      "FROM  Areceber INNER JOIN " & _
                      "BaixaRec ON Areceber.CODIGO = BaixaRec.CODIGO " & _
                      "WHERE     (NOT (BaixaRec.datapagamento IS NULL)) and " & _
                      "areceber.codcliente=" & nCodigoCliente & " and loja=" & nLoja & IIf(Len(Trim(cIndice)) = 0, " ORDER BY BaixaRec.datapagamento DESC", cIndice)
 
If nIdCol = 0 Then
   cIndice = " Areceber.titulo , Areceber.digito , BaixaRec.datapagamento"
ElseIf nIdCol = 2 Then
       cIndice = " baixarec.valorsemjuros "
ElseIf nIdCol = 3 Then
       cIndice = " BaixaRec.vencimento "
ElseIf nIdCol = 4 Then
       cIndice = " BaixaRec.datapagamento "
ElseIf nIdCol = 5 Then
       cIndice = " baixarec.valorpago "
End If

MontaRecordset nCodigoCliente, nLoja, cIndice

Exit Function
kjsdksjkj:
MsgBox Err.Description
End Function
