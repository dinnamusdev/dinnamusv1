VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "mschrt20.ocx"
Begin VB.Form PagarDoc 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Recebimento de Crediario"
   ClientHeight    =   8505
   ClientLeft      =   4680
   ClientTop       =   4035
   ClientWidth     =   11865
   Icon            =   "PagarDocumentosMultiplos.frx":0000
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8505
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdImprimirExtrato 
      Caption         =   "&Imprimir Extrato"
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
      Left            =   7215
      TabIndex        =   76
      Top             =   750
      Width           =   1575
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00E0E0E0&
      Height          =   8370
      Left            =   135
      TabIndex        =   0
      Top             =   120
      Width           =   11625
      Begin VB.CommandButton cmdLocalizaPeloCodigo 
         Caption         =   "Localizar Pela &N.Fiscal"
         Height          =   300
         Left            =   3270
         TabIndex        =   75
         Top             =   705
         Width           =   1980
      End
      Begin VB.TextBox txtNotaFiscal 
         Height          =   315
         Left            =   5250
         TabIndex        =   70
         Top             =   705
         Width           =   1605
      End
      Begin MSDataListLib.DataCombo dcFormaPagto 
         Height          =   315
         Left            =   9015
         TabIndex        =   68
         Top             =   180
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   556
         _Version        =   393216
         Text            =   ""
      End
      Begin VB.CommandButton cmdBiometria 
         Caption         =   "&Fidelidade [F1]"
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
         Left            =   8625
         TabIndex        =   67
         Top             =   630
         Width           =   1605
      End
      Begin VB.Frame Frame20 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Visualizar Docs. Pend."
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
         Left            =   135
         TabIndex        =   60
         Top             =   570
         Width           =   3015
         Begin VB.OptionButton opTodas 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&Todos"
            Height          =   225
            Left            =   2175
            TabIndex        =   63
            Top             =   255
            Value           =   -1  'True
            Width           =   765
         End
         Begin VB.OptionButton opaVencer 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&A Vencer"
            Height          =   225
            Left            =   1155
            TabIndex        =   62
            Top             =   240
            Width           =   1125
         End
         Begin VB.OptionButton OpAtrasadas 
            BackColor       =   &H00E0E0E0&
            Caption         =   "&Vencidos"
            Height          =   225
            Left            =   120
            TabIndex        =   61
            Top             =   240
            Width           =   1125
         End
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
         Height          =   765
         Left            =   10245
         Picture         =   "PagarDocumentosMultiplos.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   615
         Width           =   1080
      End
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
         Left            =   1380
         TabIndex        =   1
         Top             =   165
         Width           =   690
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "PagarDocumentosMultiplos.frx":29A3
         Height          =   360
         Left            =   2085
         TabIndex        =   3
         Top             =   165
         Width           =   5205
         _ExtentX        =   9181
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
         Height          =   7125
         Left            =   120
         TabIndex        =   4
         Top             =   1125
         Width           =   11310
         _ExtentX        =   19950
         _ExtentY        =   12568
         _Version        =   393216
         Style           =   1
         TabHeight       =   520
         BackColor       =   14737632
         TabCaption(0)   =   "Documentos Pendentes"
         TabPicture(0)   =   "PagarDocumentosMultiplos.frx":29B7
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label31"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "visao"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "DataGrid1"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Frame5"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "Frame2"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "Frame7"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "frameAmortizacao"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).ControlCount=   7
         TabCaption(1)   =   "Documentos Pagos"
         TabPicture(1)   =   "PagarDocumentosMultiplos.frx":29D3
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label21"
         Tab(1).Control(1)=   "mskCodigoDuplicata"
         Tab(1).Control(2)=   "dbgCredPagos"
         Tab(1).Control(3)=   "Frame12"
         Tab(1).Control(4)=   "Command2"
         Tab(1).Control(5)=   "Command4"
         Tab(1).Control(6)=   "crReciboA4"
         Tab(1).ControlCount=   7
         TabCaption(2)   =   "Analise Financeira"
         TabPicture(2)   =   "PagarDocumentosMultiplos.frx":29EF
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame9"
         Tab(2).Control(1)=   "Frame10"
         Tab(2).Control(2)=   "Frame11"
         Tab(2).ControlCount=   3
         Begin Crystal.CrystalReport crReciboA4 
            Left            =   -64395
            Top             =   6585
            _ExtentX        =   741
            _ExtentY        =   741
            _Version        =   348160
            ReportFileName  =   "ReciboBaixaContaCliente.rpt"
            WindowControlBox=   -1  'True
            WindowMaxButton =   -1  'True
            WindowMinButton =   -1  'True
            WindowState     =   2
            PrintFileLinesPerPage=   60
            WindowShowPrintSetupBtn=   -1  'True
         End
         Begin VB.Frame frameAmortizacao 
            BorderStyle     =   0  'None
            Caption         =   "N"
            Enabled         =   0   'False
            Height          =   3345
            Left            =   7515
            TabIndex        =   51
            Top             =   3675
            Width           =   3390
            Begin VB.Frame Frame18 
               BorderStyle     =   0  'None
               Height          =   960
               Left            =   225
               TabIndex        =   52
               Top             =   90
               Width           =   3300
               Begin VB.Label lblTituloAmortizar 
                  Alignment       =   2  'Center
                  BackColor       =   &H00404040&
                  BackStyle       =   0  'Transparent
                  Caption         =   "HAVER / AMORTIZAÇÃO"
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
                  ForeColor       =   &H00000000&
                  Height          =   330
                  Left            =   15
                  TabIndex        =   53
                  Top             =   210
                  Width           =   2730
               End
               Begin VB.Image Image4 
                  Enabled         =   0   'False
                  Height          =   945
                  Left            =   0
                  Picture         =   "PagarDocumentosMultiplos.frx":2A0B
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   2850
               End
            End
            Begin VB.Frame Frame19 
               Height          =   2265
               Left            =   210
               TabIndex        =   54
               Top             =   810
               Width           =   2835
               Begin VB.CommandButton cmdAmortizar 
                  BackColor       =   &H00C0C0C0&
                  Caption         =   "A&mortizar"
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
                  Height          =   450
                  Left            =   30
                  MaskColor       =   &H00808080&
                  Style           =   1  'Graphical
                  TabIndex        =   59
                  Top             =   1770
                  Width           =   2790
               End
               Begin MSMask.MaskEdBox saldorestante 
                  Height          =   300
                  Left            =   1380
                  TabIndex        =   55
                  Top             =   270
                  Width           =   1230
                  _ExtentX        =   2170
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  Format          =   "R$#,##0.00;(R$#,##0.00)"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox datapgrestante 
                  Height          =   300
                  Left            =   1365
                  TabIndex        =   56
                  Top             =   1080
                  Width           =   1230
                  _ExtentX        =   2170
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
                  Format          =   "dd/mm/yyyy"
                  PromptChar      =   "_"
               End
               Begin VB.Label lblValorResto 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "VALOR REST."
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
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Left            =   135
                  TabIndex        =   58
                  Top             =   330
                  Width           =   1215
               End
               Begin VB.Label lblDataResto 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "DT. VENC. REST."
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
                  ForeColor       =   &H00000000&
                  Height          =   210
                  Left            =   60
                  TabIndex        =   57
                  Top             =   1140
                  Width           =   1275
               End
            End
         End
         Begin VB.Frame Frame7 
            BorderStyle     =   0  'None
            Caption         =   "nnnnn"
            Height          =   3345
            Left            =   3795
            TabIndex        =   40
            Top             =   3675
            Width           =   3390
            Begin VB.Frame Frame15 
               BorderStyle     =   0  'None
               Height          =   960
               Left            =   225
               TabIndex        =   41
               Top             =   90
               Width           =   3300
               Begin VB.Label Label1 
                  Alignment       =   2  'Center
                  BackColor       =   &H00404040&
                  BackStyle       =   0  'Transparent
                  Caption         =   "DADOS DO PAGAMENTO"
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
                  Height          =   330
                  Left            =   15
                  TabIndex        =   42
                  Top             =   210
                  Width           =   2595
               End
               Begin VB.Image Image3 
                  Height          =   945
                  Left            =   0
                  Picture         =   "PagarDocumentosMultiplos.frx":2EAB
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   2850
               End
            End
            Begin VB.Frame Frame16 
               Height          =   2265
               Left            =   225
               TabIndex        =   43
               Top             =   825
               Width           =   2835
               Begin VB.CommandButton Command1 
                  BackColor       =   &H00C0C0C0&
                  Caption         =   "&Receber"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  Height          =   450
                  Left            =   30
                  MaskColor       =   &H00808080&
                  Style           =   1  'Graphical
                  TabIndex        =   50
                  Top             =   1770
                  Width           =   2775
               End
               Begin MSMask.MaskEdBox mskApagar 
                  Height          =   300
                  Left            =   1350
                  TabIndex        =   44
                  Top             =   285
                  Width           =   1230
                  _ExtentX        =   2170
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  Format          =   "R$#,##0.00;(R$#,##0.00)"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskDesconto 
                  Height          =   300
                  Left            =   1365
                  TabIndex        =   45
                  Top             =   765
                  Width           =   1230
                  _ExtentX        =   2170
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
               Begin MSMask.MaskEdBox mskPago 
                  Height          =   300
                  Left            =   1365
                  TabIndex        =   46
                  Top             =   1230
                  Width           =   1230
                  _ExtentX        =   2170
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
               Begin VB.Label Label7 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "PAGO"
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
                  Left            =   840
                  TabIndex        =   49
                  Top             =   1275
                  Width           =   465
               End
               Begin VB.Label Label6 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "DESCONTO"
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
                  Left            =   465
                  TabIndex        =   48
                  Top             =   810
                  Width           =   870
               End
               Begin VB.Label Label2 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "A PAGAR"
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
                  Left            =   585
                  TabIndex        =   47
                  Top             =   345
                  Width           =   735
               End
            End
         End
         Begin VB.Frame Frame2 
            BorderStyle     =   0  'None
            Caption         =   "Frame2"
            Height          =   3345
            Left            =   15
            TabIndex        =   22
            Top             =   3660
            Width           =   3390
            Begin VB.Frame Frame6 
               BorderStyle     =   0  'None
               Height          =   960
               Left            =   225
               TabIndex        =   23
               Top             =   90
               Width           =   3300
               Begin VB.Label Label3 
                  Alignment       =   2  'Center
                  BackColor       =   &H00404040&
                  BackStyle       =   0  'Transparent
                  Caption         =   "RESUMO DOS DOCUMENTOS"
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
                  Height          =   330
                  Left            =   15
                  TabIndex        =   24
                  Top             =   210
                  Width           =   2595
               End
               Begin VB.Image Image1 
                  Height          =   945
                  Left            =   0
                  Picture         =   "PagarDocumentosMultiplos.frx":334B
                  Stretch         =   -1  'True
                  Top             =   0
                  Width           =   2850
               End
            End
            Begin VB.Frame Frame3 
               Height          =   2265
               Left            =   225
               TabIndex        =   25
               Top             =   825
               Width           =   2835
               Begin MSMask.MaskEdBox txtNumeroDoc 
                  Height          =   300
                  Left            =   1515
                  TabIndex        =   26
                  Top             =   360
                  Width           =   1230
                  _ExtentX        =   2170
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  Format          =   "0"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskValorDevido 
                  Height          =   300
                  Left            =   1515
                  TabIndex        =   27
                  Top             =   1080
                  Width           =   1230
                  _ExtentX        =   2170
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  Format          =   "R$#,##0.00;(R$#,##0.00)"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskTotalJuros 
                  Height          =   300
                  Left            =   1515
                  TabIndex        =   28
                  Top             =   1440
                  Width           =   1230
                  _ExtentX        =   2170
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  Format          =   "R$#,##0.00;(R$#,##0.00)"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskValorComJuros 
                  Height          =   300
                  Left            =   1515
                  TabIndex        =   29
                  Top             =   1830
                  Width           =   1230
                  _ExtentX        =   2170
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  Format          =   "R$#,##0.00;(R$#,##0.00)"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskVlrCancelado 
                  Height          =   300
                  Left            =   1515
                  TabIndex        =   71
                  Top             =   720
                  Width           =   1230
                  _ExtentX        =   2170
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  Format          =   "R$#,##0.00;(R$#,##0.00)"
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskQtCancelado 
                  Height          =   300
                  Left            =   1095
                  TabIndex        =   73
                  Top             =   720
                  Width           =   420
                  _ExtentX        =   741
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  PromptChar      =   "_"
               End
               Begin MSMask.MaskEdBox mskQtDevido 
                  Height          =   300
                  Left            =   1095
                  TabIndex        =   74
                  Top             =   1080
                  Width           =   420
                  _ExtentX        =   741
                  _ExtentY        =   529
                  _Version        =   393216
                  BackColor       =   16777215
                  ForeColor       =   255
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
                  PromptChar      =   "_"
               End
               Begin VB.Label Label13 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Cancelado"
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
                  Left            =   150
                  TabIndex        =   72
                  Top             =   780
                  Width           =   885
               End
               Begin VB.Label Label4 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Nro. de Doc."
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
                  Left            =   195
                  TabIndex        =   33
                  Top             =   420
                  Width           =   1125
               End
               Begin VB.Label Label5 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Total Devidos"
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
                  Left            =   -30
                  TabIndex        =   32
                  Top             =   1140
                  Width           =   1230
               End
               Begin VB.Label Label8 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Total/Juros"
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
                  Left            =   60
                  TabIndex        =   31
                  Top             =   1485
                  Width           =   1230
               End
               Begin VB.Label Label11 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "Valor C/ Juros"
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
                  Left            =   120
                  TabIndex        =   30
                  Top             =   1875
                  Width           =   1170
               End
            End
         End
         Begin VB.CommandButton Command4 
            BackColor       =   &H00C0FFFF&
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
            Height          =   1005
            Left            =   -65400
            Picture         =   "PagarDocumentosMultiplos.frx":37EB
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   5655
            Width           =   1290
         End
         Begin VB.CommandButton Command2 
            BackColor       =   &H00C0C0C0&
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
            Height          =   1005
            Left            =   -66705
            Picture         =   "PagarDocumentosMultiplos.frx":4461
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   5655
            Width           =   1290
         End
         Begin VB.Frame Frame5 
            Height          =   135
            Left            =   45
            TabIndex        =   19
            Top             =   3495
            Width           =   11115
         End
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
            Height          =   1365
            Left            =   -74850
            TabIndex        =   17
            Top             =   5610
            Width           =   8055
            Begin VB.Frame frameDesconto 
               Caption         =   "Desconto"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   630
               Left            =   4875
               TabIndex        =   64
               Top             =   195
               Visible         =   0   'False
               Width           =   2910
               Begin MSMask.MaskEdBox mskDescontoDuplicataPaga 
                  Height          =   300
                  Left            =   1695
                  TabIndex        =   65
                  Top             =   255
                  Width           =   1170
                  _ExtentX        =   2064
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
               Begin VB.Label Label10 
                  Alignment       =   1  'Right Justify
                  AutoSize        =   -1  'True
                  BackStyle       =   0  'Transparent
                  Caption         =   "(-) Valor Concedido"
                  BeginProperty Font 
                     Name            =   "Arial"
                     Size            =   8.25
                     Charset         =   0
                     Weight          =   700
                     Underline       =   0   'False
                     Italic          =   0   'False
                     Strikethrough   =   0   'False
                  EndProperty
                  ForeColor       =   &H000000FF&
                  Height          =   210
                  Left            =   60
                  TabIndex        =   66
                  Top             =   300
                  Width           =   1590
               End
            End
            Begin MSDataGridLib.DataGrid dbgFormasPagamentos 
               Height          =   915
               Left            =   105
               TabIndex        =   18
               Top             =   270
               Width           =   4695
               _ExtentX        =   8281
               _ExtentY        =   1614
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
                     ColumnWidth     =   540,284
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   2355,024
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1184,882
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
            Height          =   1140
            Left            =   -67710
            TabIndex        =   11
            Top             =   1470
            Width           =   3135
            Begin VB.CommandButton Command5 
               Caption         =   "Atualizar Graficos"
               Height          =   315
               Left            =   1665
               TabIndex        =   12
               Top             =   690
               Width           =   1425
            End
            Begin MSMask.MaskEdBox mskDataInicialAmostragem 
               Height          =   300
               Left            =   585
               TabIndex        =   13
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
               Left            =   585
               TabIndex        =   14
               Top             =   720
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
               Left            =   75
               TabIndex        =   16
               Top             =   765
               Width           =   330
            End
            Begin VB.Label Label28 
               Caption         =   "De"
               Height          =   210
               Left            =   90
               TabIndex        =   15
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
            Height          =   3060
            Left            =   -74955
            TabIndex        =   8
            Top             =   3585
            Width           =   10560
            Begin MSChart20Lib.MSChart grafico2 
               Height          =   2790
               Left            =   45
               OleObjectBlob   =   "PagarDocumentosMultiplos.frx":4CF0
               TabIndex        =   9
               Top             =   180
               Width           =   10470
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
               TabIndex        =   10
               Top             =   1500
               Width           =   7470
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
            Height          =   3195
            Left            =   -74970
            TabIndex        =   5
            Top             =   405
            Width           =   7065
            Begin MSChart20Lib.MSChart grafico 
               Height          =   2925
               Left            =   30
               OleObjectBlob   =   "PagarDocumentosMultiplos.frx":718C
               TabIndex        =   6
               Top             =   210
               Width           =   7035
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
               TabIndex        =   7
               Top             =   1095
               Width           =   7470
            End
         End
         Begin MSDataGridLib.DataGrid DataGrid1 
            Bindings        =   "PagarDocumentosMultiplos.frx":9628
            Height          =   2700
            Left            =   180
            TabIndex        =   34
            Top             =   540
            Width           =   11010
            _ExtentX        =   19420
            _ExtentY        =   4763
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
            ColumnCount     =   11
            BeginProperty Column00 
               DataField       =   "titulo"
               Caption         =   "Doc"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "######## "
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
               DataField       =   "nota_numero"
               Caption         =   "Nr.Nota"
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
               DataField       =   "atraso"
               Caption         =   "Atraso(d)"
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
            BeginProperty Column07 
               DataField       =   "valorrestante"
               Caption         =   "Valor Doc."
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
            BeginProperty Column08 
               DataField       =   "valor_juros_duplicata"
               Caption         =   "Juros"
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
            BeginProperty Column09 
               DataField       =   "valor_com_Juros_duplicata"
               Caption         =   "Valor c/Juros"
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
            BeginProperty Column10 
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
                  Alignment       =   1
                  ColumnWidth     =   1035,213
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   390,047
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   989,858
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   989,858
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   870,236
               EndProperty
               BeginProperty Column06 
               EndProperty
               BeginProperty Column07 
                  Alignment       =   1
                  ColumnWidth     =   1019,906
               EndProperty
               BeginProperty Column08 
                  Alignment       =   1
                  ColumnWidth     =   870,236
               EndProperty
               BeginProperty Column09 
                  Alignment       =   1
                  ColumnWidth     =   1110,047
               EndProperty
               BeginProperty Column10 
                  Alignment       =   2
                  ColumnWidth     =   510,236
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgCredPagos 
            Bindings        =   "PagarDocumentosMultiplos.frx":9641
            Height          =   4800
            Left            =   -74940
            TabIndex        =   35
            Top             =   735
            Width           =   11160
            _ExtentX        =   19685
            _ExtentY        =   8467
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
            ColumnCount     =   10
            BeginProperty Column00 
               DataField       =   "titulo"
               Caption         =   "Doc"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "###### "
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
               DataField       =   "emissao"
               Caption         =   "Emissão"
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
               DataField       =   "valorsemjuros"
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
            BeginProperty Column06 
               DataField       =   "valorjuros"
               Caption         =   "Juros"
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
            BeginProperty Column07 
               DataField       =   "valorcomjuros"
               Caption         =   "Valor c/ Juros"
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
            BeginProperty Column08 
               DataField       =   "idRecebimento"
               Caption         =   "Baixa Nro."
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "####### "
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column09 
               DataField       =   "TipoBaixa"
               Caption         =   "Tipo Baixa"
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
                  Alignment       =   1
                  ColumnWidth     =   1035,213
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   374,74
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1110,047
               EndProperty
               BeginProperty Column03 
                  Alignment       =   2
                  ColumnWidth     =   1065,26
               EndProperty
               BeginProperty Column04 
                  Alignment       =   2
                  ColumnWidth     =   1065,26
               EndProperty
               BeginProperty Column05 
                  Alignment       =   1
                  ColumnWidth     =   1170,142
               EndProperty
               BeginProperty Column06 
                  Alignment       =   1
                  ColumnWidth     =   780,095
               EndProperty
               BeginProperty Column07 
                  Alignment       =   1
                  ColumnWidth     =   1305,071
               EndProperty
               BeginProperty Column08 
                  Alignment       =   1
                  ColumnWidth     =   1065,26
               EndProperty
               BeginProperty Column09 
                  Alignment       =   2
                  ColumnWidth     =   1560,189
               EndProperty
            EndProperty
         End
         Begin MSMask.MaskEdBox mskCodigoDuplicata 
            DataField       =   "IdBaixaRec"
            DataSource      =   "ctRecebidos"
            Height          =   330
            Left            =   -67785
            TabIndex        =   36
            Top             =   2130
            Visible         =   0   'False
            Width           =   945
            _ExtentX        =   1667
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "R$#,##0.00;R$#,##0.00"
            PromptChar      =   "_"
         End
         Begin Crystal.CrystalReport visao 
            Left            =   0
            Top             =   0
            _ExtentX        =   741
            _ExtentY        =   741
            _Version        =   348160
            ReportFileName  =   "ExtratoContasClientes.rpt"
            WindowControlBox=   -1  'True
            WindowMaxButton =   -1  'True
            WindowMinButton =   -1  'True
            WindowState     =   2
            PrintFileLinesPerPage=   60
            WindowShowSearchBtn=   -1  'True
            WindowShowPrintSetupBtn=   -1  'True
         End
         Begin VB.Label Label31 
            Caption         =   $"PagarDocumentosMultiplos.frx":965B
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   120
            TabIndex        =   38
            Top             =   3270
            Width           =   11115
         End
         Begin VB.Label Label21 
            Alignment       =   2  'Center
            BackColor       =   &H00404040&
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
            TabIndex        =   37
            Top             =   405
            Width           =   11145
         End
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Filtrar Forma Pagto"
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
         Left            =   7335
         TabIndex        =   69
         Top             =   240
         Width           =   1710
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "C L I E N T E"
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
         Height          =   240
         Left            =   150
         TabIndex        =   39
         Top             =   225
         Width           =   1170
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
      RecordSource    =   $"PagarDocumentosMultiplos.frx":96F8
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
      RecordSource    =   $"PagarDocumentosMultiplos.frx":97A5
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
Attribute VB_Name = "PagarDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cRetornoCartaoFidelidade As New Collection
Public cCartaoDinnamuSCrediario As New CartaoDinnamuS.CartaoFidelidade
Public Processo_Concluido As Boolean
Private fBloqSpid As New FUNCOES_EXTRAS.BloquearSPID
Public cControleCaixa As String
Public nCodigoOpCaixa As Integer
Public nCodigoObjetoCaixa As Integer
Public nCodigoIdRecebimento As Double
Public nFilial As Integer
Public bCancela_EventoActiveForm As Boolean
Public bLiberarExtorno As Boolean
Public dDao As New DAO_DinnamuS.conexao



Private Sub cmdBiometria_Click()
On Error GoTo dsdsj

bCancela_EventoActiveForm = True

TratarRetornoCartaoFidelidade ConsultarCartaoFidelidade()

Exit Sub
dsdsj:
MsgBox Err.Description
End Sub
Function ConsultarCartaoFidelidade(Optional cForcaConsultarCartao As String) As Collection
On Error GoTo skdjskjk
Dim cCodigoConsultar As String

If Len(Trim(cForcaConsultarCartao)) = 0 Then
    If cRetornoCartaoFidelidade.Count = 0 Then
       cCodigoConsultar = ""
       SetarClienteCartao New Collection
    Else
       cCodigoConsultar = cRetornoCartaoFidelidade("CartaoFidelidade")
    End If
Else
    cCodigoConsultar = cForcaConsultarCartao
End If
Set cRetornoCartaoFidelidade = cCartaoDinnamuSCrediario.ConsultarCliente(Form1.lojaAtual.Recordset!Codigo, CodUsuario, vTipoUsuario, IIf(IsNull(Form1.lojaAtual.Recordset!nomecartaofidelidade), "CARTÃO FIDELIDADE", Form1.lojaAtual.Recordset!nomecartaofidelidade), cCodigoConsultar)

Set ConsultarCartaoFidelidade = cRetornoCartaoFidelidade

Exit Function
skdjskjk:
MsgBox Err.Description
End Function
Function SetarClienteCartao(clCliente As Collection) As Boolean
On Error GoTo skfjskjk

Set cRetornoCartaoFidelidade = clCliente

cCartaoDinnamuSCrediario.set_clRetornoConsultar cRetornoCartaoFidelidade

nValorResgateCartao = 0

Exit Function
skfjskjk:
MsgBox Err.Description
End Function
Function TratarRetornoCartaoFidelidade(clDadosRetorno As Collection) As Boolean
On Error GoTo skdjskjk


If clDadosRetorno.Count > 0 Then
    codigocli = clDadosRetorno("Codigo")
    DataCombo1 = clDadosRetorno("Nome")
    'If clDadosRetorno("ValorResgate") > 0 Then
       'nValorResgateCartao = clDadosRetorno("ValorResgate")
       'DescNota = nValorResgateCartao
     'escNota_LostFocus
     
    'End If
    
    DataCombo1_LostFocus
Else
    codigocli = ""
    DataCombo1 = ""
    'DBCombo1_KeyPress 13
    codigocli.SetFocus
End If
'clRetornoCartaoFidelidade.Add "Resgate", "Tipo"
'clRetornoCartaoFidelidade.Add cCliente.codigo, "Codigo"
'clRetornoCartaoFidelidade.Add cCliente.CartaoFidelidade, "CartaoFidelidade"
'clRetornoCartaoFidelidade.Add CCur(txtValorResgate), "ValorResgate"

TratarRetornoCartaoFidelidade = True

Exit Function
skdjskjk:
MsgBox Err.Description
Resume Next
End Function

Private Sub cmdClose_Click()
            Unload Me
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
            If KeyCode = 27 Then
               Unload Me
            End If
End Sub

Private Sub cmdImprimirExtrato_Click()
On Error GoTo akdjaskj

If IsNumeric(codigocli) Then
    LogarRelatorio Visao
    Visao.ParameterFields(0) = "Cliente;" & codigocli & ";True"
    Visao.Action = 1
End If

Exit Sub

akdjaskj:
MsgBox Err.Description

End Sub

Private Sub cmdLocalizaPeloCodigo_Click()
txtNotaFiscal.SetFocus
txtNotaFiscal.SelStart = 0
txtNotaFiscal.SelLength = Len(txtNotaFiscal)
End Sub

Private Sub codigocli_GotFocus()
 mskApagar = ""
    mskDesconto = ""
    mskPago = ""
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
Function VerificaPermissaoDeBaixaInferiorAoValorSemJuros() As Boolean
On Error GoTo KFJDKJ
Dim nIdusuario As Integer
bCancela_EventoActiveForm = True
nIdusuario = FormularioIdentificarUsuario()
If nIdusuario > 0 Then
   If VerificaAcesso("RecCredAbaiVlrSemJuros", CDbl(nIdusuario), True) > 0 Then
      VerificaPermissaoDeBaixaInferiorAoValorSemJuros = True
   End If
End If


Exit Function
KFJDKJ:
MsgBox Err.Description
Resume Next
End Function

Private Sub codigocli_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF1 Then
cmdBiometria_Click
End If
End Sub

Private Sub codigocli_LostFocus()
On Error GoTo skjdfkjs
 
If Len(Trim(codigocli)) > 0 Then
data1.RecordSource = "select * from clientes where codigo='" & Val(codigocli) & "' and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
data1.Refresh
If data1.Recordset.RecordCount > 0 Then
   DataCombo1 = IIf(IsNull(data1.Recordset!nome), "", data1.Recordset!nome)
      
   MontaRecordset Val(codigocli), Form1.lojaAtual.Recordset!Codigo
   
   MontaGraficos
    
Else
   MsgBox "Cliente não cadastrado !!!", vbInformation, "Consulta de Cliente"
   codigocli = ""
   codigocli.SetFocus
   DataCombo1 = ""
      MontaRecordset -100001, Form1.lojaAtual.Recordset!Codigo, , , IIf(dcFormaPagto = "<< TODAS >>", "", dcFormaPagto.BoundText)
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
    If Not ProcurarDuplicataSelecionadas() Then Exit Sub
    
    ctareceber.Recordset.MoveFirst
    
    If Not IsNumeric(mskPago) Then
       MsgBox "Informe uma valor pago válido !!!! ", vbInformation, Me.Caption
       Exit Sub
    End If
    If CCur(mskPago) = 0 Then
       MsgBox "Informe um valor pago que seja maior que 0 (zero) !!!", vbInformation, Me.Caption
       Exit Sub
    End If
    
    If IsNumeric(mskApagar) Then
        If CCur(mskApagar) <= 0 Then
            MsgBox "Não existem valores a receber", vbExclamation, "Baixar Duplicata"
            Exit Sub
        End If
    Else
        MsgBox "Não existem valores a receber", vbExclamation, "Baixar Duplicata"
        Exit Sub
    End If
    
     
    If IsNumeric(mskDesconto) Then
        If CCur(mskDesconto) < 0 Then
            MsgBox "Desconto não pode ser negativo", vbExclamation, "Baixar Duplicata"
            Exit Sub
        End If
    End If
    
    If IsNumeric(mskDesconto) Then
       Dim Desconto As Currency
       Desconto = CCur(mskDesconto)
       If Desconto > 0 Then
        bCancela_EventoActiveForm = True
        If Not VerificarAutorizacao("LiberarDescontoCrediario", CInt(CodUsuario)) Then
           MsgBox "Usuario NÃO AUTORIZADO a conceder desconto !!!", vbInformation, Me.Caption
           mskDesconto = "0"
           Exit Sub
        End If
       End If
    End If
    If CCur(mskPago) <= 0 Then
        MsgBox "Valor a receber inválido", vbExclamation, "Baixar Duplicata"
        Exit Sub
    End If
    
    If CCur(mskPago) > (CCur(mskApagar) - CCur(mskDesconto)) Then
        MsgBox "Valor pago não pode ser maior que o valor da operação", vbExclamation, "Baixar Duplicata"
        Exit Sub
    End If
    
    If CCur(mskPago) < (CCur(mskApagar) - CCur(mskDesconto)) Then
        If IsDate(datapgrestante.Text) And IsNumeric(saldorestante.Text) And CCur(saldorestante.Text) > 0 Then
            If MsgBox("CONFIRMA O HAVER/AMORTIZAÇÃO DO(S) TÍTULO(S) ?", vbYesNo + vbInformation, "Contas a Receber") = vbYes Then
                vAmortizacao = True
                nRet = 6
            Else
                mskPago = ""
                mskDesconto = ""
                mskApagar = ""
                datapgrestante.Mask = ""
                datapgrestante = ""
                saldorestante = ""
                LiberarCamposAmortizacao False
                DataGrid1.SetFocus
                Exit Sub
            End If
        Else
            nRet = MsgBox("O valor informado é MENOR do que o valor da(s) parcela(s)." & vbCrLf & "Você desejar << AMORTIZAR >> a conta ?", vbYesNo + vbInformation, "Condições de Baixa")
            If nRet = vbYes Then
                LiberarCamposAmortizacao True
                saldorestante.Text = (CCur(mskApagar) - CCur(mskDesconto)) - CCur(mskPago)
                datapgrestante.SetFocus
                Exit Sub
            ElseIf nRet = vbNo Then
                Command1.SetFocus
                Exit Sub
                       If VerificaAcesso("RecCredAbaiVlrSemJuros", CInt(CodUsuario)) = 0 Then
                          MsgBox "Esta operação necessita de LIBERAÇÃO DE UM USUARIO AUTORIZADO", vbInformation, "Autorização de Procedimento"
                          If Not VerificaPermissaoDeBaixaInferiorAoValorSemJuros Then
                             MsgBox "Você não possui permissão de realizar esta operação", vbInformation, "Usuário não autorizado"
                             Exit Sub
                          End If
                       End If
                    nRet = 6
            ElseIf nRet = vbCancel Then
                Command1.SetFocus
                Exit Sub
            End If
        End If
    Else
        nRet = MsgBox("Confirma o valor do pagamento informado ?", vbYesNo + vbInformation, "Contas a Receber")
    End If
    
    If VerificaAcesso("BaixaDocRecOrc", CInt(CodUsuario)) = 0 Then
       MsgBox "Você não possui autorização para efetuar está operação", vbInformation, "Operação Restrita"
       Exit Sub
    End If
    
    If nRet = 6 Then
        nCodigoIdRecebimento = 0
        bCancela_EventoActiveForm = True
        FormasPG.nFilial = nFilial
        FormasPG.vCodigoControle = -Val(Replace(doc, "D", ""))
        FormasPG.cParcela = parcela
        FormasPG.vValorPG = mskPago
        FormasPG.vDataPG = date
        FormasPG.vCodCliente = codigocli.Text
        FormasPG.vNomeCliente = DataCombo1.Text
        FormasPG.vFormulario = Me.name
        FormasPG.Cod_Controle_Caixa = cControleCaixa
        FormasPG.Cod_Objeto_Caixa = cCodCaixa
        FormasPG.Cod_Operador_Caixa = nCodigoOpCaixa
        
        FormasPG.Show 1
        
        If Processo_Concluido = False Then
            Command1.SetFocus
            Exit Sub
        End If
        
        SetarClienteCartao New Collection
        
        Dim cNumeroVias As String
        Dim cTipoSaida As String
        cTipoSaida = LTrim(LTrim(InputBox("Digite o tipo formulário:" & vbCrLf & vbCrLf & "(1) Bobina / (2) Papel A4", "Tipo de Impressão", "1")))
        
        If cTipoSaida <> "1" And cTipoSaida <> "2" Then
            MsgBox "Informe uma opção válida", vbExclamation
        Else
            
            If cTipoSaida = "1" Then
               cNumeroVias = InputBox("Informe o quantidade de vias :" & vbCrLf & vbCrLf & "<ESC> Não Imprime", "IMPRESSÃO DO RECIBO DE PAGAMENTO", "1")
            End If
            If Not IsNumeric(cNumeroVias) <= 0 Then
               If CInt(cNumeroVias) <= 0 Then
                  MsgBox "Informe um numero de via", vbExclamation
                  Exit Sub
                End If
             End If
               
            AbrirConexaoUniversal
            ImprimeRecibo nCodigoIdRecebimento, mskDesconto, Val(cNumeroVias), cTipoSaida
            FechaConexaoUniversal
            
          
        End If
              
        
        saldorestante.Text = 0
        mskPago = 0
        mskDesconto = 0
        mskApagar = 0
        datapgrestante.Mask = ""
        datapgrestante = ""
        datapgrestante.Mask = "99/99/99"
        
        MontaRecordset Val(codigocli), Form1.lojaAtual.Recordset!Codigo
        
        DataGrid1.SetFocus
           
    End If

Exit Sub
errocommand1:
MsgBox Err.Description
Resume Next
End Sub
Sub LiberarCamposAmortizacao(bValue As Boolean)
On Error GoTo sdkjskjk

frameAmortizacao.Enabled = bValue
lblDataResto.Enabled = bValue
lblValorResto.Enabled = bValue
cmdAmortizar.Enabled = bValue
lblTituloAmortizar.Enabled = bValue


Exit Sub
sdkjskjk:
MsgBox Err.Description
End Sub
Private Sub ImprimeRecibo(nIdRecebimento As Double, nDesconto As Currency, nVias As Integer, nTipoSaida As String)
On Error GoTo eorjkrj

Dim cTipoComprovante As String

If LTrim(RTrim(nTipoSaida)) = "1" Then
   
   cTipoComprovante = InputBox("Informe o Tipo de Saida" & vbCrLf & vbCrLf & "(1) - Não Fiscal / (2) - Fiscal", "Saída do comprovante", "1")
   If Trim(cTipoComprovante) <> "1" And Trim(cTipoComprovante) <> "2" Then
      MsgBox "Saída inválida", vbExclamation
      Exit Sub
   End If
End If


Dim nTotalDocumentos As Currency
Dim rstDocumentoPago As ADODB.Recordset
Dim rstFormaPagamento As ADODB.Recordset
      
cNomeEmpresaAtiva = Form1.lojaAtual.Recordset!nome
cEndeEmpresaAtiva = Form1.lojaAtual.Recordset!Endereco
cFoneEmpresaAtiva = Form1.lojaAtual.Recordset!Fone
cCidadeEmpresaAtiva = Form1.lojaAtual.Recordset!Cidade
cEstadoEmpresaAtiva = Form1.lojaAtual.Recordset!estado

Dim vPortaImpressora As String
vPortaImpressora = GetImpressoraOrcamento()

If Len(Trim(vPortaImpressora)) > 0 And (Left(Trim(vPortaImpressora), 3) = "LPT") Then
   Open Trim(vPortaImpressora) For Output As #1
Else
   Open "DinArquivImpresso.dai" For Output As #1
   ArvImpresso1 = CurDir & "\" & "DinArquivImpresso.dai"
End If

          
Print #1, cNomeEmpresaAtiva
Print #1, cEndeEmpresaAtiva
Print #1, "Fone: " & cFoneEmpresaAtiva
Print #1, cCidadeEmpresaAtiva & " - " & cEstadoEmpresaAtiva
Print #1, "------------------------------------------------"
Print #1, "----------**   R  E  C  I  B  O   **------------"
Print #1, "------------------------------------------------"
Print #1, "             DOCUMENTO(S) PAGO(S)               "
Print #1, "------------------------------------------------"
Print #1, "CLIENTE: ( " & Trim(codigocli) & " )-" & DataCombo1
'Print #1, "------------------------------------------------"
 
Set rstDocumentoPago = cnConexaoUniversal.Execute(Query_DocPagos(0, 0, "", nIdRecebimento))


Set rstFormaPagamento = cnConexaoUniversal.Execute("select datafat,grupoforma,valor from pagtoorc where codigo=" & nIdRecebimento & " order by idunico")

Print #1, "DATA DA COMPRA: " & Format(rstDocumentoPago.Fields("Emissao").Value, "dd/mm/yyyy")
Print #1, "------------------------------------------------"
Print #1, "Doc     Pc     Vlr    C/Juros   Vencto  Pagto   "
Print #1, "------------------------------------------------"
 
With rstDocumentoPago
    While Not .EOF
           Print #1, NomeComEspacos(!TITULO, 7) & " " & Padl(Left(!Digito, 2), 2, " ") & "  " & AlinhaNumero(Format(!valorsemjuros, "####.00"), 7) & "   " & AlinhaNumero(Format(!valorcomjuros, "####.00"), 7) & " " & Format(!vencimento, "DD/MM/YY") & "  " & Format(rstFormaPagamento!datafat, "DD/MM/YY")
           nTotalDocumentos = nTotalDocumentos + IIf(IsNull(!valorcomjuros), 0, !valorcomjuros)
           .MoveNext
    Wend
    Print #1, "------------------------------------------------"
    Print #1, "Nro. DE DOCUMENTOS     " & Padl(AlinhaNumero(Trim(CStr(rstDocumentoPago.RecordCount)), 7), 24, " ")
    Print #1, "(=) VLR TOTAL DE DOC.  " & Padl(AlinhaNumero(Format(IIf(IsNull(nTotalDocumentos), 0, nTotalDocumentos), "R$####0.00"), 7), 24, " ")
    Print #1, "(-) DESCONTO CONCEDIDO " & Padl(AlinhaNumero(Format(IIf(IsNull(nDesconto), 0, nDesconto), "R$####0.00"), 7), 24, " ")
End With
Print #1, "------------------------------------------------"
Print #1, "-----------**  FORMA DE PAGAMENTO  **-----------"
Print #1, "DESCRICAO                                  VALOR"
Print #1, "------------------------------------------------"

Dim ntotalPago As Currency
With rstFormaPagamento
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 Print #1, Padr(!GRUPOFORMA, 38) & AlinhaNumero(Format(IIf(IsNull(!valor), 0, !valor), "R$####0.00"), 7)
                 ntotalPago = ntotalPago + IIf(IsNull(!valor), 0, !valor)
                 .MoveNext
        Wend
     End If
End With
Print #1, "------------------------------------------------"
Print #1, " "
Print #1, " "
Print #1, " "
If cTipoComprovante = "1" Then
    Print #1, " "
    Print #1, " "
    Print #1, " "
End If
Print #1, "---------******* " & Trim(cNomeEmpresaAtiva) & " *******------------"
If cTipoComprovante = "1" Then
    Print #1, " "
    Print #1, " "
End If
Print #1, "IMPRESSO EM:" & Format(date, "DD/MM/YYYY") & " AS " & Time
If cTipoComprovante = "1" Then
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
    Print #1, " "
End If
Close #1

 

If Len(ArvImpresso1) > 0 Then
    Open ArvImpresso1 For Input As #1
         ArvImpresso2 = Input(LOF(1), #1)
    Close
    If LTrim(RTrim(nTipoSaida)) = "1" Then
       If cTipoComprovante = "1" Or cTipoComprovante = "2" Then
          If cTipoComprovante = "1" Then
              If Len(Trim(vPortaImpressora)) = 0 Or (Left(Trim(vPortaImpressora), 3) = "LPT") Then
                 impressora.ShowPrinter
              End If
          End If
          For i = 1 To nVias
             If cTipoComprovante = "1" Then
                Printer.Print ArvImpresso2
                Printer.EndDoc
             Else
                If vECF = "Bematech MP20 FII" Then
                   ReciboFiscal CStr(ArvImpresso2), ntotalPago
                End If
             End If
          Next
       End If
    Else
         MontarReciboPapelA4 CStr(ArvImpresso2), nIdRecebimento
    End If
End If


         
         
Exit Sub
eorjkrj:
MsgBox Err.Description

End Sub
Function RetornarTotalizadorCaixa(cTipo As String, dDaoConsulta As DAO_DinnamuS.conexao, nCodigoCaixa As Integer) As String
On Error GoTo kjkdjk

Dim cTotalizador As String

cTotalizador = dDaoConsulta.GerarResultSet("select isnull(" & cTipo & ",'') " & cTipo & " from caixas where codigo=" & nCodigoCaixa).Fields(cTipo).Value

RetornarTotalizadorCaixa = cTotalizador

Exit Function
kjkdjk:
MsgBox Err.Description
End Function
Function ReciboFiscal(cTexto As String, nValor As Currency) As Boolean
On Error GoTo smdskj
Dim cTotalizadorCaixaEntrada As String
Dim cNumeroCupomFiscal As String
Dim REtornoNumeroCupom As String
cNumeroCupomFiscal = Space(6)

cTotalizadorCaixaEntrada = RetornarTotalizadorCaixa("tot_suprimento", dDao, CInt(cCodCaixa))
If Len(Trim(cTotalizadorCaixaEntrada)) > 0 Then
    
    nRet = Bematech_FI_RecebimentoNaoFiscal(cTotalizadorCaixaEntrada, Replace(Format(nValor, "0.00"), ".", ","), "Rec.Conta")
    
    REtornoNumeroCupom = Bematech_FI_NumeroCupom(cNumeroCupomFiscal)
    
    'Bematech_FI_AbreComprovanteNaoFiscalVinculado "Rec.Conta", Replace(Format(nValor, "0.00"), ".", ","), cNumeroCupomFiscal
    Bematech_FI_AbreComprovanteNaoFiscalVinculado "Rec.Conta", "", ""
    
    
       Dim clRelatorio As New Collection
       Set clRelatorio = QuebraMensagemBematech(cTexto)
       For i = 1 To clRelatorio.Count
             
            Bematech_FI_UsaComprovanteNaoFiscalVinculado clRelatorio(i)
            
       Next
       Bematech_FI_FechaComprovanteNaoFiscalVinculado
    'End If

Else
    MsgBox "Comprovante não pode ser impresso pois o totalizador não foi localizado no caixa", vbExclamation
End If

ReciboFiscal = True
Exit Function
smdskj:
MsgBox Err.Description
End Function
Function MontarReciboPapelA4(cConteudoArquivo As String, nIdRecebimento As Double) As Boolean
On Error GoTo kdjskjdk

Dim cLinha As String
Dim vrDadosArquivos As Variant

vrDadosArquivos = Split(cConteudoArquivo, vbCrLf)


dDao.ExecutaSQL "delete from ParRelatorios"
For i = 0 To UBound(vrDadosArquivos) - 1

      cLinha = vrDadosArquivos(i)
      
      If Len(Trim(cLinha)) > 0 Then
         dDao.ExecutaSQL "insert into Parrelatorios(codigo,ParTextoG) values (" & nIdRecebimento & ",'" & cLinha & "')"
      End If
      
Next

LogarRelatorio crReciboA4

crReciboA4.SelectionFormula = "{ParRelatorios.codigo}=" & nIdRecebimento
crReciboA4.Action = 1

Exit Function
kdjskjdk:
MsgBox Err.Description
End Function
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
        Dim cNumeroVias As String
        Dim cTipoSaida As String
        cTipoSaida = LTrim(LTrim(InputBox("Digite o tipo formulário:" & vbCrLf & vbCrLf & "(1) Bobina / (2) Papel A4", "Tipo de Impressão", "1")))
        
        If cTipoSaida <> "1" And cTipoSaida <> "2" Then
            MsgBox "Informe uma opção válida", vbExclamation
        Else
            If cTipoSaida = "1" Then
               cNumeroVias = InputBox("Informe o quantidade de vias :" & vbCrLf & vbCrLf & "<ESC> Não Imprime", "IMPRESSÃO DO RECIBO DE PAGAMENTO", "1")
            End If
            If Not IsNumeric(cNumeroVias) <= 0 Then
               If CInt(cNumeroVias) <= 0 Then
                  MsgBox "Informe um numero de via", vbExclamation
                  Exit Sub
                End If
             End If
        
            AbrirConexaoUniversal
            ImprimeRecibo IIf(Not IsNull(!idRecebimento), !idRecebimento, !Codigo), IIf(Len(Trim(mskDescontoDuplicataPaga)) = 0, 0, mskDescontoDuplicataPaga), Val(cNumeroVias), cTipoSaida
            FechaConexaoUniversal
        End If
     End If


End With
Exit Sub
djhsdjsh:
MsgBox Err.Description
Resume Next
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
               If Not ExtornarRecebimento(!TITULO, !Digito, Form1.lojaAtual.Recordset!Codigo, CInt(cCodCaixa), !vencimento, !valorsemjuros, !idRecebimento, ctRecebidos.ConnectionString) Then
                  MsgBox "Não foi realizado o extorno recebimento do documento!!!", vbInformation
               Else
                  MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo
                  
                  'If Len(Trim(!TITULO)) > 0 Then
                  '    Set dbgFormasPagamentos.DataSource = RetornaFormaDePagamento(!TITULO, !digito, ctRecebidos.ConnectionString)
                  'Else
                  '   Set dbgFormasPagamentos.DataSource = RetornaFormaDePagamento("-", "-", ctRecebidos.ConnectionString)
                  'End If
                  
                  If ctRecebidos.Recordset.RecordCount = 0 Then
                     Set dbgCredPagos.DataSource = Nothing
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

If Not VerificaControleCX_Vinculado_ao_Recebimento(cIdRecebimento, cControleCX) Then
   MsgBox "Somente documento pago dentro do movimento de caixa atual" & vbCrLf & vbCrLf & "****** PODE SER EXCLUIDO ******", vbInformation, Me.Caption
   Exit Function
End If

If Not Excluir_DadosOrc_Vinculado_Ao_Recebimento(cIdRecebimento) Then Exit Function

If Not Atendimento_ExcluirVendaCartao(0, nLoja, cIdRecebimento) Then Exit Function

If Not Atendimento_ExcluirCheques(0, nLoja, cIdRecebimento) Then Exit Function

If Not Atendimento_ExcluirCrediario(0, nLoja, cIdRecebimento) Then Exit Function

If Not ExtornaDuplicata_DuplicataACancelar(nIdBaixaRec) Then Exit Function

If Not ExtornaDuplicata_CancelaDocumentoGerado_Amortizacao(nIdBaixaRec) Then Exit Function

Controle_ExtornarRecebimento = True

Exit Function
skdjskdjk:
 
End Function
Function ExtornaDuplicata_DuplicataACancelar(nIdRecebimento As Double) As Boolean
On Error GoTo fkjfkjdks


Dim rstTmp As ADODB.Recordset

Set rstTmp = cnConexaoUniversal.Execute("select baixarec.titulo, baixarec.digito,valorcomjuros,valorpago,Vencimento from baixarec where idRecebimento='" & nIdRecebimento & "'")

With rstTmp
     .MoveFirst
     While Not .EOF
               If Not ExtornaDuplicata_AtualizaSituacaoDuplicata(!TITULO, !Digito, nIdRecebimento, !valorpago, !vencimento) Then Exit Function
               .MoveNext
     Wend
End With
ExtornaDuplicata_DuplicataACancelar = True

Exit Function
fkjfkjdks:
MsgBox Err.Description

End Function
Function ExtornaDuplicata_AtualizaSituacaoDuplicata(cTitulo As String, cDigito As String, nIdBaixa As Double, nValorPago As Currency, dVencimento As Date) As Boolean
On Error GoTo sdkjsjkd

Dim cStringSQL As String
Dim nNumeroBaixas As Integer
Dim cNovaSituacaoDuplicata As String

cStringSQL = "delete from baixarec where idRecebimento='" & nIdBaixa & "'"

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "select count(*) NumeroBaixas from baixarec where titulo='" & cTitulo & "' and digito='" & cDigito & "' and valorpago >0"

nNumeroBaixas = cnConexaoUniversal.Execute(cStringSQL)!NumeroBaixas

If nNumeroBaixas > 0 Then 'Exclusao de amortização
   cNovaSituacaoDuplicata = "A"
Else
   cNovaSituacaoDuplicata = "N"
End If

cStringSQL = "update areceber set situacao='" & cNovaSituacaoDuplicata & "' , " & IIf(cNovaSituacaoDuplicata = "N", "valorrestante=valor", "valorrestante=valorrestante+" & Replace(CStr(nValorPago), ",", ".")) & ",dataresto='" & Format(dVencimento, "mm/dd/yy") & "' where titulo='" & cTitulo & "' and digito='" & cDigito & "' and loja in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, cnConexaoUniversal.ConnectionString) & ")"

cnConexaoUniversal.Execute cStringSQL

ExtornaDuplicata_AtualizaSituacaoDuplicata = True

Exit Function
sdkjsjkd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ExtornaDuplicata_AtualizaSituacaoDuplicata", vbInformation
End Function
Function ExtornaDuplicata_CancelaDocumentoGerado_Amortizacao(nIdRecebimento As Double) As Boolean
On Error GoTo dkjskdjsk
Dim cStringSQL As String

cStringSQL = "DELETE FROM ARECEBER WHERE CodigoOrc_BaixaMultipla=" & nIdRecebimento

cnConexaoUniversal.Execute cStringSQL

ExtornaDuplicata_CancelaDocumentoGerado_Amortizacao = True
Exit Function

dkjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ExtornaDuplicata_CancelaDocumentoGerado_Amortizacao", vbInformation

End Function
Function Excluir_DadosOrc_Vinculado_Ao_Recebimento(cIdRecebimento As String) As Boolean
On Error GoTo fskjdskj

Dim cStringSQL As String

cStringSQL = "delete from dadosorc where codigo=" & cIdRecebimento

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

cStringSQL = "SELECT controlecx FROM caixas WHERE codigo=" & nCodigoCaixa & " AND loja =" & RetornaCodigoLojaMatriz & " AND isnull(Status,'A')='A' and filial in (select codigofilial from filial where codigoloja=" & Form1.lojaAtual.Recordset!Codigo & ")" & " ORDER BY codigo"

ObtemControleCX = cnConexaoUniversal.Execute(cStringSQL)!controleCx

Exit Function
dkfjdkfj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ObtemControleCX", vbInformation

End Function
Function VerificaControleCX_Vinculado_ao_Recebimento(cIdBaixaRec As String, cControleCX As String) As Boolean
On Error GoTo kfjdskjsk

Dim cStringSQL As String
Dim RST_TMP As New ADODB.Recordset

cStringSQL = "select controlecx from dadosorc where codigo=" & cIdBaixaRec & " and recebido='R'"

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

Private Sub DataCombo1_GotFocus()
 mskApagar = ""
    mskDesconto = ""
    mskPago = ""
End Sub

Private Sub DataCombo1_KeyPress(KeyAscii As Integer)
On Error GoTo sdskj
If KeyAscii = 13 Then
  If Len(Trim(DataCombo1)) > 0 Then
     DataGrid1.SetFocus
  End If
End If
Exit Sub
sdskj:
MsgBox Err.Description
End Sub

Private Sub DataCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdkjfdkj

If KeyCode = vbKeyF1 Then
    cmdBiometria_Click
    Exit Sub
End If

If KeyCode >= 32 And KeyCode <> vbKeyUp And KeyCode <> vbKeyDown Then
    
    data1.RecordSource = "select codigo,nome from clientes where codigoclienteresp is null and  nome like '" & DataCombo1 & "%' and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & " order by nome"
    data1.Refresh
    DataCombo1.BoundColumn = "codigo"
   
End If

Exit Sub
sdkjfdkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub DataCombo1_LostFocus()
On Error GoTo skjdfkjs
If Len(Trim(DataCombo1)) > 0 Then

data1.RecordSource = "select * from clientes where codigo=" & IIf(IsNumeric(DataCombo1.BoundText), DataCombo1.BoundText, codigocli) & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
data1.Refresh

If data1.Recordset.RecordCount > 0 Then
   codigocli = data1.Recordset!Codigo
   DataCombo1.Text = data1.Recordset!nome
   
   MontaRecordset Val(codigocli), Form1.lojaAtual.Recordset!Codigo, , , IIf(dcFormaPagto = "<< TODAS >>", "", dcFormaPagto.BoundText)
   
    If ctareceber.Recordset.RecordCount = 0 Then
      MsgBox "Cliente não possui duplicatas em aberto", vbInformation, "Cliente sem Débito"
      SSTab1.Tab = 1
      dbgCredPagos.SetFocus
   Else
      SSTab1.Tab = 0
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
   DataCombo1.Text = data1.Recordset!nome
   MontaRecordset -100001, Form1.lojaAtual.Recordset!Codigo, , , IIf(dcFormaPagto = "<< TODAS >>", "", dcFormaPagto.BoundText)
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
Function MontaRecordset(nCodigoCliente As Double, nLoja As Integer, Optional cIndice As String, Optional cFiltrar As String, Optional cForma As String, Optional nNumeroNota As Double)
On Error GoTo SDJSKJK
   Dim nQtDevido  As Integer
   Dim nValorDevido  As Currency
   Dim nValorCancelado  As Currency
   Dim nQtCancelado  As Integer
   'DATA1.Recordset
   ctareceber.RecordSource = "select * from vw_contasAreceber " & _
                             "where codcliente='" & nCodigoCliente & "' and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & " and situacao <>'Q' and situacao <>'R'" & _
                             IIf(cFiltrar = "*", " and mostrar='*'", "") & _
                             IIf(opaVencer.Value, " and cast(replace(replace(atraso,' d ',''),' m ','') as int) <=0", IIf(opAtrasadas, " and cast(replace(replace(atraso,' d ',''),' m ','') as int) >0", "")) & _
                             IIf(Len(Trim(cForma)) > 0, " and codforma='" & cForma & "'", "") & _
                             IIf(nNumeroNota > 0, " and titulo='" & nNumeroNota & "'", "") & _
                             " order by dataresto,emissao"
   ctareceber.Refresh
   fBloqSpid.BloquearSPID fBloqSpid.SpidAtual(ctareceber.Recordset.ActiveConnection)
   With ctareceber.Recordset
        If .RecordCount > 0 Then
           .MoveFirst
           Dim nValorJuros As Currency
           While Not .EOF
                    If !Situacao Like "C*" Then
                        nValorCancelado = nValorCancelado + !Valorrestante
                        nQtCancelado = nQtCancelado + 1
                    Else
                        nValorDevido = nValorDevido + !Valorrestante
                        nQtDevido = nQtDevido + 1
                    End If
                    
                    If cFiltrar <> "*" Then
                       nValorJuros = nValorJuros + !valor_juros
                       !valor_juros_duplicata = !valor_juros
                       !valor_com_juros_duplicata = !Valorrestante + !valor_juros
                       !mostrar = ""
                       .Update
                    Else
                       nValorJuros = nValorJuros + !valor_juros_duplicata
                    End If
                    .MoveNext
           Wend
           .MoveFirst
        End If
   End With
   
   fBloqSpid.LiberarSpid
   
   txtNumeroDoc = ctareceber.Recordset.RecordCount
   mskValorDevido = nValorDevido
   mskValorComJuros = nValorDevido + nValorJuros
   mskTotalJuros = nValorJuros
    
   mskVlrCancelado = nValorCancelado
   mskQtCancelado = nQtCancelado
   mskQtDevido = nQtDevido
   
   ctRecebidos.RecordSource = Query_DocPagos(Form1.lojaAtual.Recordset!Codigo, nCodigoCliente, cIndice, , nNumeroNota)
   ctRecebidos.Refresh
   
Exit Function
SDJSKJK:
MsgBox Err.Description
Resume Next
 
End Function
Function Query_DocPagos(nLoja As Integer, nCodigoCliente As Double, cIndice As String, Optional nIdRecebimento As Double, Optional nCodigoVenda As Double) As String
On Error GoTo ksdkjskjk
Dim cStringSQL As String

cStringSQL = "SELECT     Areceber.CODIGO, Areceber.titulo, Areceber.digito, BaixaRec.datapagamento, BaixaRec.valorpago, Areceber.emissao, BaixaRec.vencimento, " & _
                   "baixarec.valorjuros , baixarec.valorcomjuros, baixarec.valorsemjuros,baixarec.valorjuros, baixarec.chaveunica idBaixaRec , baixarec.idRecebimento, " & _
                   "case when (select max(br.chaveunica) from baixarec br where br.codigo=baixarec.codigo)<>baixarec.chaveunica OR areceber.situacao<>'Q' then" & _
                   "'Haver/Amort.' " & _
                   "Else " & _
                   "'Quitação' " & _
                   "end  TipoBaixa " & _
                   "FROM  Areceber INNER JOIN " & _
                   "BaixaRec ON Areceber.CODIGO = BaixaRec.CODIGO where " & _
                   IIf(nIdRecebimento = 0, " (NOT (BaixaRec.datapagamento IS NULL)) " & _
                   IIf(nCodigoVenda > 0, " and areceber.titulo='" & nCodigoVenda & "'", "") & _
                   "and areceber.codcliente='" & nCodigoCliente & "' and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")" & " ORDER BY  " & IIf(Len(Trim(cIndice)) = 0, " BaixaRec.chaveunica DESC", cIndice), " baixarec.idRecebimento='" & nIdRecebimento & "'")

Query_DocPagos = cStringSQL


Exit Function
ksdkjskjk:
MsgBox Err.Description
End Function

Private Sub DataGrid1_HeadClick(ByVal ColIndex As Integer)
On Error GoTo skdjak
If ColIndex >= 0 Then
    Dim rstTmp As New ADODB.Recordset
    ctareceber.Recordset.Sort = DataGrid1.Columns(ColIndex).DataField & IIf(InStr(ctareceber.Recordset.Sort, "Asc") = 0, " Asc", " Desc")
    
End If

Exit Sub
skdjak:
MsgBox Err.Description
End Sub

Private Sub DataGrid1_KeyPress(KeyAscii As Integer)
On Error GoTo errodatapagamento
    
    If KeyAscii = 27 Then
       MontaRecordset -1, -1
       grafico.Visible = False
       grafico2.Visible = False
       codigocli.SetFocus
       codigocli = ""
       DataCombo1 = ""
       txtNotaFiscal = ""
       KeyAscii = 0
       SetarClienteCartao New Collection
    End If
    
     
    If KeyAscii = 32 Then
       If ctareceber.Recordset.AbsolutePosition > 0 Then
          'fBloqSpid.BloquearSPID fBloqSpid.SpidAtual(ctareceber.ConnectionString)
          fBloqSpid.BloquearSPID fBloqSpid.SpidAtual(ctareceber.Recordset.ActiveConnection)
          If Trim(ctareceber.Recordset!mostrar) = "*" Then
             ctareceber.Recordset!mostrar = ""
          Else
             ctareceber.Recordset!mostrar = "*"
          End If
          ctareceber.Recordset.Update
          
          fBloqSpid.LiberarSpid
       End If
    End If
    
    If KeyAscii = 13 Then
        KeyAscii = 0
        If ProcurarDuplicataSelecionadas() Then
            MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo, , "*"
            mskApagar = mskValorComJuros
            mskPago = mskValorComJuros
            mskDesconto = 0
            mskDesconto.SetFocus
        End If
    End If

Exit Sub
errodatapagamento:
MsgBox Err.Description
Resume Next
End Sub
Function ProcurarDuplicataSelecionadas() As Boolean
On Error GoTo dkjsdk
    Dim bRetorno As Boolean
    bRetorno = True
    With ctareceber.Recordset
             If .AbsolutePosition <= 0 Then
                 bRetorno = False
                 Exit Function
             End If
                 
              nCodigoDupl = !Codigo
             .MoveFirst
             .Find "mostrar='*'"
             If Not .EOF Then
                .Filter = "mostrar='*'"
             Else
                .MoveFirst
                bRetorno = False
                MsgBox "Para realizar um pagamento é necessário selecionar pelo menos um documento", vbInformation, Me.Caption
                
             End If
        End With
ProcurarDuplicataSelecionadas = bRetorno
Exit Function
dkjsdk:
MsgBox Err.Description
        
End Function
Function VerificaSeAlgumaDuplicataFoiSelecionada() As Boolean
On Error GoTo skdjsk
  
With ctareceber.Recordset
     If .AbsolutePosition > 0 Then Exit Function
     .MoveFirst
     .Find "mostrar='*'"
     If .EOF Then Exit Function
End With

VerificaSeAlgumaDuplicataFoiSelecionada = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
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
On Error GoTo skjskdj

    If IsDate(datapgrestante.Text) = False Then
        datapgrestante.SetFocus
        MsgBox "Data inválida.", vbInformation, "Automação DinnamuS"
        Exit Sub
    End If
    datapgrestante.Mask = ""
    
    
Exit Sub
skjskdj:
MsgBox Err.Description

End Sub

Private Sub DataGrid1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdjskdsk

If KeyCode = vbKeyF1 Then
    cmdBiometria_Click
    Exit Sub
End If

If KeyCode = 74 And Shift = 4 Then 'Alt + J
   With ctareceber.Recordset
        bCancela_EventoActiveForm = True
        If .AbsolutePosition > 0 And VerificarAutorizacao("EliminarJurosRecDocCli", CInt(CodUsuario)) Then
            Dim nValorAntigoJuros As Currency
            Dim cValorJuros As String
            nValorAntigoJuros = !valor_juros_duplicata
            cValorJuros = InputBox("Digite o valor do juros:", "ALTERAR JUROS", !valor_juros_duplicata)
            
            If IsNumeric(cValorJuros) Then
               fBloqSpid.BloquearSPID fBloqSpid.SpidAtual(ctareceber.Recordset.ActiveConnection)
               !valor_juros_duplicata = cValorJuros
               !valor_com_juros_duplicata = !Valorrestante + CCur(cValorJuros)
               mskTotalJuros = CCur(mskTotalJuros) - nValorAntigoJuros + CCur(cValorJuros)
               mskValorComJuros = CCur(mskValorComJuros) - nValorAntigoJuros + CCur(cValorJuros)
               .Update
               fBloqSpid.LiberarSpid
            Else
                MsgBox "Foi informado um valor inválido !!!!", vbInformation, Me.Caption
            End If
            
        End If
   End With
End If

If UCase(Chr(KeyCode)) = "C" And Shift = 4 Then 'Alt + C
    With ctareceber.Recordset
         If .AbsolutePosition > 0 Then
            If !Situacao Like "C*" Then Exit Sub
            
             If VerificaAcesso("CancelarDupl", , , "Cancelamento da Duplicata") = 1 Then
                If MsgBox("Confirma o cancelamento da duplicata?", vbQuestion + vbYesNo) = vbYes Then
                   If CancelarDuplicata(!Codigo) Then
                      MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo
                      MsgBox "Duplicata cancelada com sucesso", vbInformation
                   Else
                      MsgBox "Não foi possivel cancelar a Duplicata ", vbExclamation
                   End If
                End If
             End If
         End If
    End With
End If
If UCase(Chr(KeyCode)) = "D" And Shift = 4 Then 'Alt + C
    With ctareceber.Recordset
         If .AbsolutePosition > 0 Then
            If Not !Situacao Like "C*" Then Exit Sub
             If VerificaAcesso("DezfazCancDupl", , , "Desfazer  o Cancelamento da Duplicata") = 1 Then
                If MsgBox("Deseja desfazer o cancelamento da duplicata?", vbQuestion + vbYesNo) = vbYes Then
                   If DesfazerCancelarDuplicata(!Codigo) Then
                      MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo
                      MsgBox "Cancelamento de Duplicata desfeito com sucesso", vbInformation
                   Else
                      MsgBox "Não foi possivel desfazer o cancelamento da Duplicata ", vbExclamation
                   End If
                End If
             End If
         End If
    End With
End If


If KeyCode = 76 And Shift = 4 Then 'Alt + J
   With ctareceber.Recordset
        bCancela_EventoActiveForm = True
        If .AbsolutePosition > 0 And VerificarAutorizacao("EliminarJurosRecDocCli", CInt(CodUsuario)) Then
            .MoveFirst
            fBloqSpid.BloquearSPID fBloqSpid.SpidAtual(ctareceber.Recordset.ActiveConnection)
            While Not .EOF
                      !valor_juros_duplicata = cValorJuros2
                      !valor_com_juros_duplicata = !Valorrestante + CCur(cValorJuros2)
                      .Update
                      .MoveNext
            Wend
            fBloqSpid.LiberarSpid
            
            mskTotalJuros = 0
            mskValorComJuros = mskValorDevido
            .MoveFirst
        End If
   End With
End If

Exit Sub
sdjskdsk:
MsgBox Err.Description
Resume Next

End Sub
Private Sub dbgCredPagos_HeadClick(ByVal ColIndex As Integer)
On Error Resume Next

If ColIndex >= 0 Then

    ctRecebidos.Recordset.Sort = dbgCredPagos.Columns(ColIndex).DataField & IIf(InStr(ctRecebidos.Recordset.Sort, "Asc") = 0, " Asc", " Desc")

End If
'If Len(Trim(codcli)) > 0 Then

'ordena_consulta ColIndex, Val(codcli), Form1.lojaAtual.Recordset!codigo

'End If

End Sub

Private Sub dbgCredPagos_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
End If
End Sub

Private Sub dbgCredPagos_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF1 Then
    cmdBiometria_Click
    Exit Sub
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

Private Sub dcFormaPagto_Change()
On Error GoTo skdjsjk


If IsNumeric(codigocli) Then
    DataCombo1_LostFocus
End If

Exit Sub
skdjsjk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()

On Error GoTo asdjkasjk




If Not bCancela_EventoActiveForm Then
    
    
    tabela.Refresh
    SSTab1.Tab = 0
    SetarClienteCartao New Collection
    codigocli.SetFocus
Else
    bCancela_EventoActiveForm = False
End If
Exit Sub
asdjkasjk:
MsgBox Err.Description

End Sub

 
Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   KeyAscii = 0
   DataGrid1_KeyPress (27)
 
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

Private Sub MaskEdBox5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"

End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF1 Then
    cmdBiometria_Click
End If

End Sub

Private Sub Form_Load()
    nRet = VerificaAcesso(Me.name)
    If nRet = 0 Then
        MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
        Unload Me
        Exit Sub
    End If
    dDao.AbrirConexaoUniversal True
    
    UI_DCForma Form1.lojaAtual.Recordset!Codigo
    
    fBloqSpid.Iniciar
End Sub

Private Sub Form_Unload(Cancel As Integer)
   SetarClienteCartao New Collection
   bCancela_EventoActiveForm = False

dDao.FechaConexaoUniversal , True

fBloqSpid.Terminar
End Sub

Private Sub mskCodigoDuplicata_Change()
On Error GoTo sdkjskdjs


If ctRecebidos.Recordset.AbsolutePosition > 0 Then
    If IsNumeric(mskCodigoDuplicata) Then
        
        
       Set dbgFormasPagamentos.DataSource = RetornaFormaDePagamento(IIf(IsNull(ctRecebidos.Recordset!idRecebimento), 0, ctRecebidos.Recordset!idRecebimento), ctRecebidos.Recordset!Digito, ctRecebidos.ConnectionString)
        
    Else
       Set dbgFormasPagamentos.DataSource = Nothing
      
    End If
Else
    Set dbgFormasPagamentos.DataSource = Nothing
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
If UCase(cTitulo) Like "*U*" Then Exit Function
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

cStringSQL = "select distinct pagtoorc.forma,pagtoorc.grupoforma,pagtoorc.valor, dadosorc.desconto " & _
             "From dadosorc " & _
             "inner join pagtoorc on dadosorc.codigo=pagtoorc.codigo " & _
             "where dadosorc.codigo=" & cTitulo & " and recebido='R'"


Set RetornaFormaDePagamento = cnConexao.Execute(cStringSQL)
If RetornaFormaDePagamento.RecordCount > 0 Then
    
   mskDescontoDuplicataPaga = IIf(IsNull(RetornaFormaDePagamento!Desconto), 0, RetornaFormaDePagamento!Desconto)
   frameDesconto.Visible = IIf(CCur(mskDescontoDuplicataPaga) > 0, True, False)
End If

Exit Function
sdkjskdjs:
MsgBox Err.Description
Resume Next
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

Private Sub mskDesconto_LostFocus()
On Error GoTo SDKJSDKJ

If Not IsNumeric(mskDesconto) Then mskDesconto = 0

If Not IsNumeric(mskApagar) Then
    MsgBox "Não existe valor a receber!!!!", vbInformation, Me.Caption
    Exit Sub
End If


mskPago = CCur(mskApagar) - CCur(mskDesconto)

Exit Sub
SDKJSDKJ:
MsgBox Err.Description
End Sub

Private Sub mskPago_LostFocus()
On Error GoTo skjskd

If Not IsNumeric(mskPago) Then
   MsgBox "Informe uma valor válido !!!!", vbInformation, Me.Caption
   Exit Sub
Else
    If IsNumeric(mskApagar) Then
        If CCur(mskApagar) <= 0 Then
            MsgBox "Não existe valor a receber!!!!", vbInformation, Me.Caption
            Exit Sub
        End If
    Else
       MsgBox "Não existe valor a receber!!!!", vbInformation, Me.Caption
        Exit Sub
    End If

    Dim nValorSaldoRestante As Currency
    nValorSaldoRestante = (CCur(mskApagar) - CCur(mskDesconto)) - CCur(mskPago)
    If nValorSaldoRestante > 0 Then
       saldorestante.Text = nValorSaldoRestante
    Else
        saldorestante.Text = ""
        datapgrestante.Mask = ""
        datapgrestante = ""
    End If
    
End If
Exit Sub
skjskd:
MsgBox Err.Description
Resume Next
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

 
Private Sub mskDesconto_GotFocus()
mskDesconto.SelStart = 0
mskDesconto.SelLength = Len(mskDesconto)

End Sub

Private Sub mskDesconto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskPago_GotFocus()
mskPago.SelStart = 0
mskPago.SelLength = Len(mskPago)


End Sub

Private Sub mskPago_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub opAtrasadas_GotFocus()
On Error GoTo kjdskjdks

opAtrasadas.Value = True
MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo
DataGrid1.SetFocus

Exit Sub
kjdskjdks:
MsgBox Err.Description
End Sub

 
Private Sub opaVencer_GotFocus()
On Error GoTo kjdskjdks
 
opaVencer.Value = True
MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo
DataGrid1.SetFocus
 
Exit Sub
kjdskjdks:
MsgBox Err.Description
End Sub
 
Private Sub opTodas_GotFocus()
On Error GoTo kjdskjdks
 
opTodas.Value = True
MontaRecordset codigocli, Form1.lojaAtual.Recordset!Codigo
DataGrid1.SetFocus

Exit Sub
kjdskjdks:
MsgBox Err.Description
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
                 "Where codcliente = '" & nCodigoCliente & _
                 "' and Areceber.vencimento >='" & Format(dDataVencimentoIncial, "mm/dd/yy") & "' and Areceber.vencimento <='" & Format(dDataVencimentoFinal, "mm/dd/yy") & "'" & _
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
                 "Where codcliente = '" & nCodigoCliente & _
                 "' and baixarec.vencimento >='" & Format(dDataVencimentoIncial, "mm/dd/yy") & "' and baixarec.vencimento <='" & Format(dDataVencimentoFinal, "mm/dd/yy") & "'" & _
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


Function ordena_consulta(nIdCol As Integer, nCodigoCliente As Double, nLoja As Integer) As ADODB.Recordset
On Error GoTo kjsdksjkj

Dim cIndice As String
   ctRecebidos.RecordSource = "SELECT     Areceber.CODIGO, Areceber.titulo, Areceber.digito, BaixaRec.datapagamento, BaixaRec.valorpago, Areceber.emissao, BaixaRec.vencimento, " & _
                      "baixarec.valorjuros , baixarec.valorcomjuros, baixarec.valorsemjuros,baixarec.valorjuros, baixarec.chaveunica idBaixaRec " & _
                      "FROM  Areceber INNER JOIN " & _
                      "BaixaRec ON Areceber.CODIGO = BaixaRec.CODIGO " & _
                      "WHERE     (NOT (BaixaRec.datapagamento IS NULL)) and " & _
                      "areceber.codcliente='" & nCodigoCliente & "' and loja=" & nLoja & IIf(Len(Trim(cIndice)) = 0, " ORDER BY BaixaRec.datapagamento DESC", cIndice)
 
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

Function AlinhaNumero(cTexto As String, nTam As Integer)
        If Len(Trim(cTexto)) < nTam Then
             AlinhaNumero = Space(nTam - Len(Trim(cTexto))) & cTexto
        Else
             AlinhaNumero = cTexto
        End If
End Function

Function UI_DCForma(nLoja As Integer) As Boolean
On Error GoTo skjdskj


Set dcFormaPagto.RowSource = dDao.GerarResultSet("select codigo,descricao from tiposdepagamentos where loja=" & nLoja & " and destino='A Receber & Crediario' UNION SELECT 0 ,'<< TODAS >>'")

dcFormaPagto.BoundColumn = "Codigo"
dcFormaPagto.ListField = "Descricao"
dcFormaPagto = "<< TODAS >>"

UI_DCForma = True

Exit Function
skjdskj:
MsgBox Err.Description
End Function

Function PesquisarNotaFiscal(cNotaFiscal As String) As Collection
On Error GoTo kjkdjsk

Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDao.GerarResultSet("select codigo,codcliente from dadosorc where nota_numero='" & cNotaFiscal & "'")

With rstTmp
     If .RecordCount > 0 Then
        clRetorno.Add .Fields("Codigo").Value, "CodigoVenda"
        clRetorno.Add .Fields("CodCliente").Value, "Cliente"
     End If
End With

Set PesquisarNotaFiscal = clRetorno

Exit Function
kjkdjsk:
MsgBox Err.Description
End Function

Private Sub txtNotaFiscal_KeyPress(KeyAscii As Integer)
On Error GoTo sdjskj

If KeyAscii = 13 Then
    Dim nCodigo As Double
    
    If Len(Trim(txtNotaFiscal)) > 0 Then
       Dim clRetorno As New Collection
       Set clRetorno = PesquisarNotaFiscal(txtNotaFiscal)
       If clRetorno.Count > 0 Then
          codigocli = clRetorno("Cliente")
          data1.RecordSource = "select * from clientes where codigo='" & Val(codigocli) & "' and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!Codigo, Form1.lojaAtual.ConnectionString) & ")"
          data1.Refresh
          If data1.Recordset.RecordCount > 0 Then
             DataCombo1 = data1.Recordset!nome
             MontaRecordset clRetorno("Cliente"), Form1.lojaAtual.Recordset!Codigo, , , , clRetorno("CodigoVenda")
             If ctareceber.Recordset.RecordCount > 0 Then
                SSTab1.Tab = 0
                DataGrid1.SetFocus
             ElseIf ctRecebidos.Recordset.RecordCount > 0 Then
                SSTab1.Tab = 1
                dbgCredPagos.SetFocus
             End If
             
          End If
       Else
          MsgBox "Nota fiscal Não localizada", vbExclamation
       End If
    Else
        MsgBox "Informe o número da nota fiscal", vbExclamation
    End If
ElseIf KeyAscii = 27 Then
    DataGrid1_KeyPress 27
End If

Exit Sub
sdjskj:
MsgBox Err.Description

End Sub

Function CancelarDuplicata(nCodigo As Double) As Boolean
On Error GoTo sdjskj

CancelarDuplicata = dDao.ExecutaSQL("update areceber set situacao='C' + situacao where codigo=" & nCodigo)


Exit Function
sdjskj:
MsgBox Err.Description

End Function


Function DesfazerCancelarDuplicata(nCodigo As Double) As Boolean
On Error GoTo sdjskj

DesfazerCancelarDuplicata = dDao.ExecutaSQL("update areceber set situacao=replace(situacao,'C','') where codigo=" & nCodigo)


Exit Function
sdjskj:
MsgBox Err.Description

End Function

