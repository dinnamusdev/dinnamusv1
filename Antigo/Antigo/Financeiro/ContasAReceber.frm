VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form ctaReceber 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   8520
   ClientLeft      =   1410
   ClientTop       =   45
   ClientWidth     =   12045
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "ContasAReceber.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8520
   ScaleWidth      =   12045
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btX 
      BackColor       =   &H00E0E0E0&
      Caption         =   "X"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   220
      Left            =   11760
      Style           =   1  'Graphical
      TabIndex        =   80
      Top             =   0
      Width           =   255
   End
   Begin VB.Frame Frame8 
      BackColor       =   &H00D9EEF2&
      Height          =   2220
      Left            =   6690
      TabIndex        =   65
      Top             =   5175
      Width           =   5160
      Begin VB.TextBox Text1 
         BackColor       =   &H00404040&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0080FFFF&
         Height          =   345
         Left            =   3000
         TabIndex        =   72
         Top             =   480
         Width           =   1995
      End
      Begin MSMask.MaskEdBox saldorestante 
         DataField       =   "valorrestante"
         DataSource      =   "datPrimaryRS"
         Height          =   345
         Left            =   3015
         TabIndex        =   73
         Top             =   1365
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   609
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;(R$ #,##0.00)"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         DataField       =   "dataresto"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Left            =   3000
         TabIndex        =   74
         Top             =   1800
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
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
      Begin MSMask.MaskEdBox totalpago 
         Height          =   330
         Left            =   3000
         TabIndex        =   75
         Top             =   930
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   582
         _Version        =   393216
         BackColor       =   4210752
         ForeColor       =   12648447
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "R$ #,##0.00;(R$ #,##0.00)"
         PromptChar      =   "_"
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Valor Pago"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   330
         Left            =   120
         TabIndex        =   71
         Top             =   930
         Width           =   2775
      End
      Begin VB.Label Label41 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Detalhes do Pagamento"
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
         Height          =   225
         Left            =   30
         TabIndex        =   69
         Top             =   120
         Width           =   5100
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Data Pgto Restante"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   120
         TabIndex        =   68
         Top             =   1800
         Width           =   2775
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Saldo Restante"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   315
         Left            =   120
         TabIndex        =   67
         Top             =   1365
         Width           =   2775
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Situação da Duplicata"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   120
         TabIndex        =   66
         Top             =   495
         Width           =   2775
      End
      Begin VB.Label Label40 
         BackColor       =   &H00D9EEF2&
         Height          =   1830
         Left            =   30
         TabIndex        =   70
         Top             =   345
         Width           =   5100
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00DBEDF2&
      Height          =   975
      Left            =   240
      TabIndex        =   57
      Top             =   7395
      Width           =   11655
      Begin VB.CommandButton Command1 
         Caption         =   "&Pagamentos - F5"
         Height          =   765
         Left            =   8040
         Picture         =   "ContasAReceber.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   76
         Top             =   150
         Width           =   1860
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
         Left            =   360
         Picture         =   "ContasAReceber.frx":2EC4
         Style           =   1  'Graphical
         TabIndex        =   63
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   1920
         Picture         =   "ContasAReceber.frx":3A83
         Style           =   1  'Graphical
         TabIndex        =   62
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   3360
         Picture         =   "ContasAReceber.frx":44F7
         Style           =   1  'Graphical
         TabIndex        =   61
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   10320
         Picture         =   "ContasAReceber.frx":516D
         Style           =   1  'Graphical
         TabIndex        =   60
         Top             =   150
         Width           =   1095
      End
      Begin VB.CommandButton btResumido 
         Appearance      =   0  'Flat
         BackColor       =   &H00DCF9FA&
         Caption         =   "&Resumido"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   5640
         Style           =   1  'Graphical
         TabIndex        =   59
         Top             =   600
         Width           =   975
      End
      Begin VB.CommandButton btCliente 
         BackColor       =   &H00DCF9FA&
         Caption         =   "Por &Cliente"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   6615
         Style           =   1  'Graphical
         TabIndex        =   58
         Top             =   600
         Width           =   975
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   810
         Left            =   4920
         Picture         =   "ContasAReceber.frx":5D6F
         Top             =   150
         Width           =   2760
      End
      Begin VB.Label Label27 
         BackColor       =   &H00C0FFFF&
         Height          =   825
         Left            =   45
         TabIndex        =   64
         Top             =   120
         Width           =   11580
      End
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00D9EEF2&
      Height          =   2220
      Left            =   195
      TabIndex        =   28
      Top             =   5175
      Width           =   6495
      Begin TabDlg.SSTab SSTab1 
         Height          =   1695
         Left            =   120
         TabIndex        =   31
         Top             =   390
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   2990
         _Version        =   393216
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "Pagto Ate Hoje"
         TabPicture(0)   =   "ContasAReceber.frx":76FA
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Label13"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Label14"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Label15"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "diasatraso"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).Control(4)=   "valorpgtohoje"
         Tab(0).Control(4).Enabled=   0   'False
         Tab(0).Control(5)=   "jurosHoje"
         Tab(0).Control(5).Enabled=   0   'False
         Tab(0).Control(6)=   "Frame2"
         Tab(0).Control(6).Enabled=   0   'False
         Tab(0).ControlCount=   7
         TabCaption(1)   =   "Previsão"
         TabPicture(1)   =   "ContasAReceber.frx":7716
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label17"
         Tab(1).Control(1)=   "Label18"
         Tab(1).Control(2)=   "Label19"
         Tab(1).Control(3)=   "Label20"
         Tab(1).Control(4)=   "vlrprev"
         Tab(1).Control(5)=   "jurosprev"
         Tab(1).Control(6)=   "diasprev"
         Tab(1).Control(7)=   "DataPrevista"
         Tab(1).ControlCount=   8
         TabCaption(2)   =   "Tab.de Juros"
         TabPicture(2)   =   "ContasAReceber.frx":7732
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "lblLabels(8)"
         Tab(2).Control(1)=   "Label5"
         Tab(2).Control(2)=   "Label4"
         Tab(2).Control(3)=   "Label3"
         Tab(2).Control(4)=   "Label2"
         Tab(2).Control(5)=   "MaskEdBox1(4)"
         Tab(2).Control(6)=   "MaskEdBox1(5)"
         Tab(2).Control(7)=   "MaskEdBox1(3)"
         Tab(2).Control(8)=   "Frame1"
         Tab(2).Control(9)=   "Frame5"
         Tab(2).ControlCount=   10
         Begin VB.Frame Frame5 
            Height          =   1290
            Left            =   -72075
            TabIndex        =   51
            Top             =   360
            Width           =   45
         End
         Begin VB.Frame Frame1 
            Height          =   30
            Left            =   -72075
            TabIndex        =   50
            Top             =   1080
            Width           =   3225
         End
         Begin VB.Frame Frame2 
            Height          =   1275
            Left            =   2100
            TabIndex        =   42
            Top             =   360
            Width           =   45
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "juros"
            DataSource      =   "datPrimaryRS"
            Height          =   330
            Index           =   3
            Left            =   -73035
            TabIndex        =   32
            Top             =   720
            Width           =   945
            _ExtentX        =   1667
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "#,##0.00;(#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "incidencia"
            DataSource      =   "datPrimaryRS"
            Height          =   330
            Index           =   5
            Left            =   -69600
            TabIndex        =   33
            Top             =   1200
            Width           =   405
            _ExtentX        =   714
            _ExtentY        =   582
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MaskEdBox1 
            DataField       =   "tipojuros"
            DataSource      =   "datPrimaryRS"
            Height          =   330
            Index           =   4
            Left            =   -69600
            TabIndex        =   34
            Top             =   480
            Width           =   405
            _ExtentX        =   714
            _ExtentY        =   582
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox jurosHoje 
            Height          =   330
            Left            =   4845
            TabIndex        =   35
            Top             =   562
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   582
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox valorpgtohoje 
            Height          =   345
            Left            =   4845
            TabIndex        =   36
            Top             =   1170
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox diasatraso 
            Height          =   330
            Left            =   615
            TabIndex        =   37
            Top             =   1095
            Width           =   780
            _ExtentX        =   1376
            _ExtentY        =   582
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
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
         Begin MSMask.MaskEdBox DataPrevista 
            Height          =   345
            Left            =   -72960
            TabIndex        =   38
            Top             =   435
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   609
            _Version        =   393216
            MaxLength       =   8
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "dd/mm/yyyy"
            Mask            =   "99/99/99"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox diasprev 
            Height          =   345
            Left            =   -74265
            TabIndex        =   39
            Top             =   1088
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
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
         Begin MSMask.MaskEdBox jurosprev 
            Height          =   345
            Left            =   -72885
            TabIndex        =   40
            Top             =   1088
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox vlrprev 
            Height          =   345
            Left            =   -70440
            TabIndex        =   41
            Top             =   1095
            Width           =   1530
            _ExtentX        =   2699
            _ExtentY        =   609
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Format          =   "R$ #,##0.00;(R$ #,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<1> - Em Valor"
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
            Left            =   -71880
            TabIndex        =   56
            Top             =   465
            Width           =   2145
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<2>- Em Percentual"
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
            Left            =   -71880
            TabIndex        =   55
            Top             =   750
            Width           =   2145
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<2>- Ao Mês"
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
            Left            =   -71880
            TabIndex        =   54
            Top             =   1380
            Width           =   2100
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "<1> - Ao Dia"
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
            Left            =   -71880
            TabIndex        =   53
            Top             =   1155
            Width           =   2100
         End
         Begin VB.Label lblLabels 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Juros de Atraso:"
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
            Height          =   255
            Index           =   8
            Left            =   -74760
            TabIndex        =   52
            Top             =   765
            Width           =   1725
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            BackStyle       =   0  'Transparent
            Caption         =   "Valor Previsto"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   -71820
            TabIndex        =   49
            Top             =   1140
            Width           =   1335
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            BackStyle       =   0  'Transparent
            Caption         =   "Juros"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   -73605
            TabIndex        =   48
            Top             =   1140
            Width           =   510
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H00DDECEE&
            BackStyle       =   0  'Transparent
            Caption         =   "Dias"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00404040&
            Height          =   240
            Left            =   -74820
            TabIndex        =   47
            Top             =   1140
            Width           =   405
         End
         Begin VB.Label Label17 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Data Prevista"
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
            Left            =   -74880
            TabIndex        =   46
            Top             =   480
            Width           =   1785
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Dias de Atraso"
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
            Height          =   255
            Left            =   120
            TabIndex        =   45
            Top             =   600
            Width           =   1815
         End
         Begin VB.Label Label14 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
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
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   2280
            TabIndex        =   44
            Top             =   600
            Width           =   2385
         End
         Begin VB.Label Label13 
            Alignment       =   2  'Center
            BackColor       =   &H00DDECEE&
            BorderStyle     =   1  'Fixed Single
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
            Height          =   255
            Left            =   2280
            TabIndex        =   43
            Top             =   1215
            Width           =   2415
         End
      End
      Begin VB.Label Label32 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         Caption         =   "Em Caso de Atraso"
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
         Height          =   220
         Left            =   30
         TabIndex        =   30
         Top             =   120
         Width           =   6435
      End
      Begin VB.Label Label31 
         BackColor       =   &H00D9EEF2&
         Height          =   1830
         Left            =   30
         TabIndex        =   29
         Top             =   345
         Width           =   6420
      End
   End
   Begin VB.Frame fraDetalhesDoc 
      BackColor       =   &H00D9EEF2&
      Height          =   1875
      Left            =   195
      TabIndex        =   8
      Top             =   3300
      Width           =   11640
      Begin VB.TextBox txtFields 
         DataField       =   "codcliente"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   2
         Left            =   990
         TabIndex        =   21
         Top             =   975
         Width           =   870
      End
      Begin VB.TextBox txtFields 
         DataField       =   "codforma"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   4
         Left            =   7680
         TabIndex        =   20
         Top             =   968
         Width           =   555
      End
      Begin VB.TextBox txtFields 
         DataField       =   "titulo"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   0
         Left            =   3450
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   495
         Width           =   1365
      End
      Begin VB.TextBox txtFields 
         DataField       =   "digito"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   1
         Left            =   5640
         TabIndex        =   17
         Top             =   495
         Width           =   555
      End
      Begin VB.TextBox txtFields 
         BackColor       =   &H00FFFFFF&
         DataField       =   "CODIGO"
         DataSource      =   "datPrimaryRS"
         Height          =   285
         Index           =   3
         Left            =   990
         TabIndex        =   16
         Top             =   495
         Width           =   1065
      End
      Begin MSDataListLib.DataCombo dbcombo1 
         Bindings        =   "ContasAReceber.frx":774E
         Height          =   315
         Left            =   1890
         TabIndex        =   19
         Top             =   975
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   556
         _Version        =   393216
         BackColor       =   16777215
         ListField       =   "nome"
         BoundColumn     =   ""
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo dbcombo2 
         Bindings        =   "ContasAReceber.frx":7762
         DataField       =   "forma"
         DataSource      =   "datPrimaryRs"
         Height          =   315
         Left            =   8265
         TabIndex        =   22
         Top             =   975
         Width           =   3120
         _ExtentX        =   5503
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "Descricao"
         Text            =   ""
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "emissao"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   0
         Left            =   1080
         TabIndex        =   25
         Top             =   1425
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "vencimento"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   1
         Left            =   4920
         TabIndex        =   26
         Top             =   1425
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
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
      Begin MSMask.MaskEdBox MaskEdBox1 
         DataField       =   "valor"
         DataSource      =   "datPrimaryRS"
         Height          =   315
         Index           =   2
         Left            =   7680
         TabIndex        =   27
         Top             =   1425
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         _Version        =   393216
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
      Begin VB.Label lblLabels 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Index           =   2
         Left            =   120
         TabIndex        =   24
         Top             =   998
         Width           =   705
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Pagto:"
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
         Index           =   5
         Left            =   7095
         TabIndex        =   23
         Top             =   1005
         Width           =   570
      End
      Begin VB.Label Label21 
         Alignment       =   2  'Center
         BackColor       =   &H00404040&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Detalhes do Documento"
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
         Left            =   0
         TabIndex        =   15
         Top             =   120
         Width           =   11610
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Seq."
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
         Index           =   16
         Left            =   120
         TabIndex        =   14
         Top             =   540
         Width           =   405
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Valor:"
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
         Index           =   15
         Left            =   7095
         TabIndex        =   13
         Top             =   1485
         Width           =   510
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Vencimento:"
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
         Index           =   14
         Left            =   3795
         TabIndex        =   12
         Top             =   1490
         Width           =   1065
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Emissão:"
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
         Index           =   13
         Left            =   120
         TabIndex        =   11
         Top             =   1490
         Width           =   765
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Parcela:"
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
         Index           =   9
         Left            =   4860
         TabIndex        =   10
         Top             =   540
         Width           =   720
      End
      Begin VB.Label lblLabels 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         Caption         =   "Documento:"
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
         Index           =   4
         Left            =   2340
         TabIndex        =   9
         Top             =   540
         Width           =   1035
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Procurar Documento - < F6 >"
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
      Left            =   195
      TabIndex        =   0
      Top             =   380
      Width           =   11655
      Begin VB.TextBox Text2 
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
         Left            =   6810
         TabIndex        =   6
         Top             =   218
         Width           =   1860
      End
      Begin VB.TextBox Nome 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   960
         TabIndex        =   1
         Top             =   225
         Width           =   5310
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
         BackStyle       =   0  'Transparent
         Caption         =   "Doc"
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
         Left            =   6330
         TabIndex        =   7
         Top             =   255
         Width           =   360
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackColor       =   &H00DBEDF2&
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
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   105
         TabIndex        =   5
         Top             =   255
         Width           =   675
      End
   End
   Begin MSDataGridLib.DataGrid dbgrid1 
      Bindings        =   "ContasAReceber.frx":7776
      Height          =   2295
      Left            =   195
      TabIndex        =   4
      Top             =   1010
      Width           =   11640
      _ExtentX        =   20532
      _ExtentY        =   4048
      _Version        =   393216
      BackColor       =   14810879
      HeadLines       =   1
      RowHeight       =   17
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
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "CODIGO"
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
         DataField       =   "digito"
         Caption         =   "Parc"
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
      BeginProperty Column03 
         DataField       =   "nome"
         Caption         =   "Nome"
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
      BeginProperty Column05 
         DataField       =   "vencimento"
         Caption         =   "Vencimento Inicial"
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
         DataField       =   "valor"
         Caption         =   "Valor"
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
      BeginProperty Column07 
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   659,906
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   510,236
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   3915,213
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1124,787
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1725,165
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1035,213
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   989,858
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   330
      Left            =   480
      Top             =   720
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"ContasAReceber.frx":7791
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
   Begin Crystal.CrystalReport VisaoDp 
      Left            =   600
      Top             =   960
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "C:\saeg\visaodup.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.TextBox codclicons 
      Height          =   285
      Left            =   600
      TabIndex        =   3
      Top             =   720
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.TextBox emiteRecibo 
      Height          =   285
      Left            =   720
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   840
      Visible         =   0   'False
      Width           =   435
   End
   Begin MSAdodcLib.Adodc data1 
      Height          =   330
      Left            =   240
      Top             =   480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from clientes WHERE CODIGO =NULL order by nome"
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
   Begin MSAdodcLib.Adodc data2 
      Height          =   330
      Left            =   240
      Top             =   480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from [TiposDePagamentos]"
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
   Begin MSAdodcLib.Adodc visaoduplicatas 
      Height          =   330
      Left            =   240
      Top             =   480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from visaodupli "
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
   Begin MSAdodcLib.Adodc paramrel 
      Height          =   330
      Left            =   240
      Top             =   480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from paramrel"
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
   Begin MSAdodcLib.Adodc Adodc2 
      Height          =   330
      Left            =   240
      Top             =   480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from empresas"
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
      Left            =   240
      Top             =   480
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=MATRIZ"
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
   Begin VB.Shape Shape1 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   285
      Left            =   120
      Top             =   8370
      Width           =   11895
   End
   Begin VB.Label Label25 
      BackColor       =   &H00000000&
      Height          =   8655
      Left            =   0
      TabIndex        =   79
      Top             =   0
      Width           =   135
   End
   Begin VB.Label Label26 
      BackColor       =   &H00000000&
      Height          =   8655
      Left            =   11880
      TabIndex        =   78
      Top             =   0
      Width           =   135
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DinnamuS - Contas a Receber"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E3FEFF&
      Height          =   330
      Left            =   120
      TabIndex        =   77
      Top             =   0
      Width           =   4140
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H00000000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   360
      Left            =   120
      Top             =   0
      Width           =   11895
   End
End
Attribute VB_Name = "ctaReceber"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'Option Explicit
#If Win32 Then
  Private Declare Function Extenso Lib "Extens32.dll" Alias "extenso" (ByVal VALOR As String, ByVal retorno As String) As Integer
#Else
  Private Declare Function Extenso Lib "Extens16.dll" Alias "extenso" (ByVal VALOR As String, ByVal retorno As String) As Integer
#End If


Public NAOSAI As Integer
Public codigocliente As String

Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
                If KeyAscii = 13 Then
                   txtFields(4).SetFocus
                End If
End Sub

Private Sub chkFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Private Sub btCliente_Click()
On Error GoTo Erro
    
    RelatorioReceber2.Show 1

Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btResumido_Click()
On Error GoTo Erro

    Relatorioapagar.Show 1

Erro:
MsgBox Err.Description
Resume Next
End Sub

Private Sub btX_Click()
    cmdClose_Click
End Sub

Private Sub cmdAdd_Click()
            
    With datPrimaryRs.Recordset
        If .RecordCount = 0 Then
           cCodigo = Year(Date) & "1"
        Else
           .MoveLast
           cCodigo = !TITULO + 1
        End If
        .AddNew
        !digito = 1
        !emissao = Date
        !vencimento = Date
        !VALOR = 0
        !juros = 0
        !tipojuros = 1
        !incidencia = 1
        !situacao = "N"
        !LOJA = Form1.lojaAtual.Recordset!Codigo
        .Update
        txtFields(2).SetFocus
        tabela.Recordset.AddNew
        tabela.Recordset!Codigo = !Codigo
        tabela.Recordset.Update
         
    End With
            
End Sub

Private Sub cmdAdd_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub cmdClose_Click()
    If NAOSAI = "0" Then
       Unload Me
    Else
       NAOSAI = "0"
    End If
    
End Sub

Private Sub cmdClose_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo SDJKDSJHDS
          
    With datPrimaryRs.Recordset
         If .AbsolutePosition > 0 Then
            If !situacao = "Q" Or !situacao = "A" Then
                MsgBox "Titulo quitado ou amortizado apagado. Verifique Baixas", vbCritical, "A Receber"
                Exit Sub
            End If
            nRet = MsgBox("Confirma exclusão do titulo", vbYesNo, "Vendedores")
            If nRet = 6 Then
                .Delete
            End If
         End If
    End With
            
Exit Sub
SDJKDSJHDS:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdDelete_KeyUp(KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo errorsd
    
    With datPrimaryRs.Recordset
        If .AbsolutePosition > 0 Then
            nTotal = .RecordCount
            If Len(Trim(dbcombo1.Text)) > 0 Then
                datPrimaryRs.Recordset!Nome = Trim(dbcombo1.Text)
            Else
                MsgBox "É necessário escolher um cliente.", vbInformation, "DinnamuS"
                dbcombo1.SetFocus
                Exit Sub
            End If
            If Len(Trim(txtFields(0).Text)) <= 0 Then
                MsgBox "É necessário informar o número do documento desta conta.", vbInformation, "DinnamuS"
                txtFields(0).SetFocus
                Exit Sub
            End If
            nRegistroatual = .AbsolutePosition
            .Update
            .Requery
            datPrimaryRs.RecordSource = "select * from areceber where codigo=null"
            datPrimaryRs.Refresh
        End If
    End With
    
Exit Sub
errorsd:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdUpdate_KeyUp(KeyCode As Integer, Shift As Integer)
       If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub Command1_Click()
            If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
               ConsAreceber.Show 1
               cmdUpdate_Click
            End If
End Sub

Private Sub Command2_Click()
         If emiteRecibo <> "S" Then
            MsgBox "Informe o nome do cliente", vbCritical, "A Receber"
            Exit Sub
         End If
        If MsgBox("Confirma a Impressão do Recibo.", vbYesNo, "Contas a Receber") = vbYes Then
                 DadosRecibo.RecordSource = "select * from recibo order by val(numero)"
                 DadosRecibo.Refresh
                 With DadosRecibo.Recordset
                     If .RecordCount = 0 Then
                        cnumeroRecibo = 1
                     Else
                        .MoveLast
                        cnumeroRecibo = !numero + 1
                     End If
                     
                 End With
                 
            Dim nTotalNotas As Currency
            Dim cNomeExtenso As String
            Dim cNotas As String
            Dim nRet As Integer
            
            With Data3.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          .Delete
                          .MoveNext
                    Wend
                 End If
                 .AddNew
                 Data3.UpdateRecord
                 .MoveLast
                 .Edit
                 !data1 = Date
                 !data2 = Date
                 !recibo = cnumeroRecibo
                 nTotalNotas = 0
                 cNotas = "Nota(s) número "
                 With datPrimaryRs.Recordset
                      .MoveFirst
                      
                      While Not .EOF
                            If !emiteRecibo <> "N" Or IsNull(!emiteRecibo) = True Then
                               
                               cNotas = cNotas & " " & !TITULO & "-" & !digito & ", "
                               With NotasRecibo.Recordset
                                    .AddNew
                                    NotasRecibo.UpdateRecord
                                    .MoveLast
                                    .Edit
                                    !numero = cnumeroRecibo
                                    !nota = datPrimaryRs.Recordset!TITULO
                                    !digito = datPrimaryRs.Recordset!digito
                                    !VALOR = datPrimaryRs.Recordset!VALOR
                                    !vencimento = datPrimaryRs.Recordset!vencimento
                                    !juros = CalcJuros(datPrimaryRs.Recordset!VALOR, datPrimaryRs.Recordset!vencimento)
                                    !valorcomjuros = datPrimaryRs.Recordset!VALOR + CalcJuros(datPrimaryRs.Recordset!VALOR, datPrimaryRs.Recordset!vencimento)
                                    NotasRecibo.UpdateRecord
                                    nTotalNotas = nTotalNotas + IIf(IsNull(!valorcomjuros) = True, 0, !valorcomjuros)
                               End With
                            End If
                            .MoveNext
                            
                      Wend
                      .MoveFirst
                 End With
                 
                 
                 !cliente = datPrimaryRs.Recordset!CodCliente & " - " & datPrimaryRs.Recordset!Nome
                 !VALOR = nTotalNotas
                 
                 cNomeExtenso = Space(500)
                 
                 nRet = Extenso(CStr(nTotalNotas), cNomeExtenso)
                  
                 
                 !Extenso = UCase$(Trim(cNomeExtenso))
                 !notas = cNotas
                 Data3.UpdateRecord
                 
                 With DadosRecibo.Recordset
                     .AddNew
                     DadosRecibo.UpdateRecord
                     .MoveLast
                     .Edit
                     !numero = cnumeroRecibo
                     !Data = Date
                     !cliente = datPrimaryRs.Recordset!CodCliente & " - " & datPrimaryRs.Recordset!Nome
                     !VALOR = nTotalNotas
                     !Extenso = cNomeExtenso
                     DadosRecibo.UpdateRecord
                 End With
            End With
            'CrystalReport1.ReportFileName = "recibo.rpt"
            'CrystalReport1.SelectionFormula = "{paramrel.data1}=date(" & Year(Date) & "," & Month(Date) & "," & Day(Date) & ")"
            
            ' CrystalReport1.RetrieveDataFiles
            ' CrystalReport1.PrintReport
        End If
End Sub

Private Sub Command3_Click()
        With datPrimaryRs.Recordset
             If .RecordCount > 0 And .AbsolutePosition + 1 > 0 Then
             
             !emiteRecibo = IIf(!emiteRecibo = "N", "S", "N")
             .Update
             
             .MoveNext
             End If
        End With
End Sub

Private Sub Command4_Click()
                 DadosRecibo.RecordSource = "select * from recibo order by val(numero)"
                 DadosRecibo.Refresh
                 
            cRecibo = InputBox("Digite o numero do Recibo", "Baixa do Recibo")
            If Len(cRecibo) > 0 Then
               With DadosRecibo.Recordset
                    .FindFirst ("numero='" & cRecibo & "'")
                    If .NoMatch Then
                       MsgBox "Recibo não encontrado!!!", vbCritical, "A Receber"
                       Exit Sub
                    Else
                      recibocli = cRecibo
                      quitarRec.Show 1
                    End If
               End With
            Else
            
               MsgBox "Numero invalido", vbCritical, "A Receber"
               Exit Sub
               
            End If
End Sub

 
Private Sub Command6_Click()
On Error GoTo aksjkskjs
        With datPrimaryRs.Recordset
            If .RecordCount > 0 Then
               .MoveFirst
               visaoduplicatas.Refresh
               With visaoduplicatas.Recordset
                    If .RecordCount > 0 Then
                       .MoveFirst
                       While Not .EOF
                             .Delete
                             .MoveNext
                       Wend
                    End If
               End With
               While Not .EOF
                    With visaoduplicatas.Recordset
                         .AddNew
                         
                         
                         !TITULO = datPrimaryRs.Recordset!TITULO
                         !digito = datPrimaryRs.Recordset!digito
                         !cliente = datPrimaryRs.Recordset!Nome
                         !vencimento = datPrimaryRs.Recordset!vencimento
                         !valordup = datPrimaryRs.Recordset!VALOR
                         !valorrestante = datPrimaryRs.Recordset!valorrestante
                         !valorpago = totalpago
                         !situacao = datPrimaryRs.Recordset!situacao
                         visaoduplicatas.Recordset.Update
                          
                    End With
                    
                    .MoveNext
               Wend
                ret = VisaoDp.LogOnServer("pdssql.dll", "MATRIZ", "principal", "sa", "sa")
               VisaoDp.WindowState = crptMaximized
               VisaoDp.RetrieveDataFiles
               VisaoDp.Action = 1
            End If
        End With
        Exit Sub
aksjkskjs:
        MsgBox Err.Description
End Sub

Private Sub dataf_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Private Sub datai_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Private Sub Command7_Click()

End Sub

Private Sub DataPrevista_GotFocus()
            DataPrevista.SelStart = 0
            DataPrevista.SelLength = 8
End Sub

Private Sub DataPrevista_KeyPress(KeyAscii As Integer)
On Error GoTo errodataprev
        If KeyAscii = 13 Then
           diasprev = calcDias(DataPrevista)
           jurosprev = CalculoJuros(DataPrevista)
           vlrprev = CalculoParaPagamento(DataPrevista)
           DataPrevista.SelStart = 0
           DataPrevista.SelLength = 8
        End If
        Exit Sub
errodataprev:
MsgBox Err.Description
End Sub

Private Sub datPrimaryRs_Reposition()
 On Error GoTo erroactive
            
           datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
           If datPrimaryRs.Recordset.AbsolutePosition + 1 > 0 Then
              
            If IsNull(ARECEBER.datPrimaryRs.Recordset!valorrestante) Then
               totalapagar = 0
            Else
                    
               totalapagar = ARECEBER.datPrimaryRs.Recordset!valorrestante
            End If
            cSituacaoTitulo = ARECEBER.datPrimaryRs.Recordset!situacao
            If cSituacaoTitulo = "Q" Then
               Text1 = "Quitado"
               
            ElseIf cSituacaoTitulo = "A" Then
               Text1 = "AMORTIZADO"
               dataresto = ARECEBER.datPrimaryRs.Recordset!dataresto
               
            Else
               Text1 = "EM ABERTO"
              
            End If
            
            cliente = ARECEBER.dbcombo1
            TITULO = datPrimaryRs.Recordset!TITULO
            digito = datPrimaryRs.Recordset!digito
            tabela.RecordSource = "select * from baixarec where titulo='" & TITULO & "' and digito='" & digito & "'"
            tabela.Refresh
            totalpago = 0
            With tabela.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          If Not IsNull(!valorpago) Then
                             totalpago = totalpago + !valorpago
                          End If
                          .MoveNext
                    Wend
                    .MoveFirst
                 End If
                 
            End With
            
             

          
           valorpgtohoje = CalculoParaPagamento(Date)
           jurosHoje = CalculoJuros(Date)
           diasatraso = calcDias(Date)
            
            SSTab1.Tab = 0
           'saldorestante = datPrimaryRs.Recordset!Valor - CCur(totalpago)
           End If
           Exit Sub
erroactive:
            MsgBox Err.Description
End Sub
Function calcDias(dDataPgto) As Integer
On Error GoTo calcDias
               If IsNull(datPrimaryRs.Recordset!vencimento) Or IsNull(datPrimaryRs.Recordset!dataresto) Then
                  Exit Function
               End If
               nIncidencia = IIf(IsNull(datPrimaryRs.Recordset!incidencia), 0, datPrimaryRs.Recordset!incidencia)
               If IsNull(datPrimaryRs.Recordset!situacao) Then
                  dVencimento = datPrimaryRs.Recordset!vencimento
               Else
                  dVencimento = datPrimaryRs.Recordset!dataresto
               End If
              
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               ElseIf nIncidencia = 2 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               End If

            calcDias = nDiasAtraso
Exit Function
calcDias:
MsgBox Err.Description
End Function
Function CalculoParaPagamento(dDataPgto As Date) As Currency
On Error GoTo errocalculo
               If IsNull(datPrimaryRs.Recordset!vencimento) = True Or IsNull(datPrimaryRs.Recordset!valorrestante) = True Then
                  Exit Function
               End If
               nJuros = 0
               nIncidencia = 1
               nTipoJuros = 1
               nValorResto = 0
               nValorDoc = datPrimaryRs.Recordset!valorrestante
               dVencimento = MaskEdBox1(1)
               nValorJurosAtraso = 0
               
               nJuros = IIf(IsNull(datPrimaryRs.Recordset!juros), 0, datPrimaryRs.Recordset!juros)
               nTipoJuros = IIf(IsNull(datPrimaryRs.Recordset!tipojuros), 0, datPrimaryRs.Recordset!tipojuros)
               nIncidencia = IIf(IsNull(datPrimaryRs.Recordset!incidencia), 0, datPrimaryRs.Recordset!incidencia)
               
               If IsNull(datPrimaryRs.Recordset!situacao) Then
                  dVencimento = datPrimaryRs.Recordset!vencimento
               Else
                  dVencimento = datPrimaryRs.Recordset!dataresto
               End If
              
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               ElseIf nIndicendia = 2 Then
                  nDiasAtraso = DateDiff("m", dVencimento, dDataPgto)
               End If
               If nDiasAtraso > 0 Then
                
                  situacaotitulo = "Atraso de " & nDiasAtraso & IIf(nIncidencia = 1, " Dia(s)", " Mês(es)")
                  If nTipoJuros = 1 Then
                     nValorJurosAtraso = nJuros * nDiasAtraso
                  Else
                     nValorJurosAtraso = ((nValorDoc * nJuros) / 100) * nDiasAtraso
                     
                  End If
                  
                  valorcalcjuros = nValorDoc + nValorJurosAtraso
               Else
                  valorcalcjuros = nValorDoc
               End If
               CalculoParaPagamento = valorcalcjuros
               
Exit Function
errocalculo:
MsgBox Err.Description
Resume Next
End Function
Function CalculoJuros(dDataPgto As Date) As Currency
On Error GoTo errocalculo
               nJuros = 0
               nIncidencia = 1
               nTipoJuros = 1
               nValorResto = 0
               nValorDoc = datPrimaryRs.Recordset!valorrestante
               dVencimento = MaskEdBox1(1)
               nValorJurosAtraso = 0
                
               nJuros = IIf(IsNull(datPrimaryRs.Recordset!juros), 0, datPrimaryRs.Recordset!juros)
               nTipoJuros = IIf(IsNull(datPrimaryRs.Recordset!tipojuros), 0, datPrimaryRs.Recordset!tipojuros)
               nIncidencia = IIf(IsNull(datPrimaryRs.Recordset!incidencia), 0, datPrimaryRs.Recordset!incidencia)
               
                 If IsNull(datPrimaryRs.Recordset!situacao) Then
                  dVencimento = datPrimaryRs.Recordset!vencimento
               Else
                  dVencimento = datPrimaryRs.Recordset!dataresto
               End If
                   
               
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               ElseIf nIncidencia = 2 Then
                  nDiasAtraso = DateDiff("d", dVencimento, dDataPgto)
               End If
               
               If nDiasAtraso > 0 Then
                 
                  If nTipoJuros = 1 Then
                     nValorJurosAtraso = nJuros * nDiasAtraso
                  Else
                     nValorJurosAtraso = (((nValorDoc * nJuros) / 100) / 30) * nDiasAtraso
                  End If
               Else
                  nValorJurosAtraso = 0
               End If
               CalculoJuros = nValorJurosAtraso
               Exit Function
               
errocalculo:
               MsgBox Err.Description
End Function

Private Sub DataPrevista_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub dbcombo1_GotFocus()
If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then
  cmdAdd.SetFocus
End If
dbcombo1.BackColor = &HC0FFFF      ' Amarelo
 

End Sub

Private Sub DBCombo1_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
                txtFields(4).SetFocus
            End If
End Sub

Private Sub DBCombo1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode >= 32 Then
   If Len(Trim(dbcombo1)) > 0 Then
   
      If KeyCode >= 32 And (KeyCode <> vbKeyDown And KeyCode <> vbKeyUp) Then
         data1.RecordSource = "select * from clientes where nome like '" & dbcombo1 & "%'"
         data1.Refresh
      End If
   End If
End If
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub DBCombo1_LostFocus()
On Error GoTo rekrjk
            With data1.Recordset
            .MoveFirst
            .Find ("nome='" & dbcombo1 & "'")
            If .EOF Then
               MsgBox "Cliente não cadastrado", vbCritical, "Contas a Receber"
               dbcombo1.SetFocus
            Else
               txtFields(2) = !Codigo
            End If
            End With
            
            dbcombo1.BackColor = &HFFFFFF    ' branco
            Exit Sub
rekrjk:
            MsgBox Err.Description
End Sub

Private Sub DBCombo2_GotFocus()
If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then
  cmdAdd.SetFocus
End If
dbcombo2.BackColor = &HC0FFFF    ' Amarelo"
 
End Sub

Private Sub DBCombo2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then
               MaskEdBox1(0).SetFocus
            End If
End Sub

Private Sub DBCombo2_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub DBCombo2_LostFocus()
            On Error GoTo ejkerkjer
            With data2.Recordset
            If Len(Trim(dbcombo2)) > 0 Then
            .MoveFirst
            .Find ("descricao='" & dbcombo2 & "'")
            If .EOF Then
               MsgBox "Forma de pagamento não cadastrada", vbCritical, "Contas a Receber"
               dbcombo2.SetFocus
            Else
               txtFields(4) = !Codigo
            End If
            End If
            End With
            
dbcombo2.BackColor = &HFFFFFF    ' branco
            Exit Sub
ejkerkjer:
            MsgBox Err.Description
End Sub

Private Sub dbgrid1_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
           ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
            
End Sub

Private Sub DBGrid2_KeyPress(KeyAscii As Integer)
            If KeyAscii = 27 Then
               dbgrid2.Visible = False
               Nome.SetFocus
               KeyAscii = 0
               NAOSAI = "1"
            End If
            If KeyAscii = 13 Then
               Nome = data1.Recordset!Nome
               codigocliente = data1.Recordset!Codigo
               dbgrid2.Visible = False
               datai.SetFocus
            End If
End Sub

Private Sub Emissao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   datai.SetFocus
End If
End Sub


Private Sub datai_GotFocus()
            datai.Mask = "99/99/99"
            datai.SelLength = 8
End Sub
      
            

Private Sub datai_KeyPress(KeyAscii As Integer)
            
            If KeyAscii = 13 Then
                
               dataf.SetFocus
            End If
End Sub

Private Sub datai_LostFocus()
datai.Mask = ""
End Sub

Private Sub dataf_GotFocus()
dataf.Mask = "99/99/99"
dataf.SelLength = 8
End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
On Erro GoTo Errocriterio
If KeyAscii = 13 Then
   If emissao.Value = False And vencimento.Value = False Then
      MsgBox "Selecione <Emissão> ou <Vencimento>", vbInformation, "Titulos a Receber"
   ElseIf Trim(datai) = "__/__/__" Or Trim(dataf) = "__/__/__" Or Not IsDate(dataf) Or Not IsDate(datai) Then
          MsgBox "Voce precisa preencher os campos de data", vbCritical, "Contas a Receber"
   Else
       Option5.SetFocus
   End If
   
End If
Exit Sub
Errocriterio:
    MsgBox Err.Description
End Sub

Private Sub dataf_LostFocus()
dataf.Mask = ""
End Sub

Private Sub Emissao_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub



Private Sub Form_Activate()


nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

            cmdAdd.SetFocus
            codigocliente = "0"
            tabela.Refresh
           ' datPrimaryRs.Refresh
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Screen.MousePointer = vbDefault
End Sub

Private Sub MaskEdBox3_GotFocus()
MaskEdBox3.Mask = "99/99/99"
MaskEdBox3.SelLength = 8
End Sub

Private Sub MaskEdBox3_KeyPress(KeyAscii As Integer)
On Error GoTo erroinvalidadt

        If KeyAscii = 13 Then
           If IsDate(MaskEdBox3) = True Then
              datPrimaryRs.RecordSource = "select * from areceber where dataresto=datevalue('" & Date & "') and situacao = 'Q' order by nome "
              datPrimaryRs.Refresh
           Else
                MsgBox "Data invalida !!!!", vbCritical
           End If
           
        End If
        Exit Sub
erroinvalidadt:
        MsgBox Err.Description
End Sub

Private Sub Nome_GotFocus()
    Nome.BackColor = &HC0FFFF      ' Amarelo
End Sub

Private Sub Option1_Click()
On Error GoTo errootption1click
        If Len(Trim(Nome)) = 0 Then
           datPrimaryRs.RecordSource = "select * from areceber order by nome "
        Else
             datPrimaryRs.RecordSource = "select * from areceber where codcliente='" & codclicons & "' order by nome"
         End If
               datPrimaryRs.Refresh
        Exit Sub
errootption1click:
        MsgBox Err.Description
End Sub

Private Sub Option2_Click()
With datPrimaryRs.Recordset
               If .AbsolutePosition + 1 > 0 Then
                   
                  !tipojuros = 0
                  
                 
               End If
          End With
End Sub

Private Sub MaskEdBox1_GotFocus(Index As Integer)
If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then
  cmdAdd.SetFocus
  Exit Sub
End If

            If Index = 0 Then
               MaskEdBox1(0).Mask = "99/99/99"
               MaskEdBox1(0).SelStart = 0
               MaskEdBox1(0).SelLength = 8
            End If
             If Index = 1 Then
               MaskEdBox1(1).Mask = "99/99/99"
               MaskEdBox1(1).SelStart = 0
               MaskEdBox1(1).SelLength = 8
               
            End If
            If Index = 2 Then
               MaskEdBox1(2).SelStart = 0
               MaskEdBox1(2).SelLength = Len(MaskEdBox1(2))
            End If
            MaskEdBox1(Index).BackColor = &HC0FFFF     ' Amarelo
 
End Sub

Private Sub MaskEdBox1_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
            
            If Index >= 0 And Index <= 1 Then
               MaskEdBox1(Index + 1).SetFocus
            ElseIf Index >= 3 And Index <= 4 Then
               MaskEdBox1(Index + 1).SetFocus
            Else
                    cmdUpdate.SetFocus
            End If
            End If
End Sub

Private Sub MaskEdBox1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub MaskEdBox1_LostFocus(Index As Integer)
On Error GoTo skjsjhsdj
            If Index = 0 Then
               MaskEdBox1(0).Mask = ""
            End If
            
                           
             If Index = 1 Then
               MaskEdBox1(1).Mask = ""
               If Trim(MaskEdBox1(1)) = "__/__/__" Then
                  MsgBox "Preenchimento obrigatório", vbCritical, "Contas a Receber"
                  MaskEdBox1(1).SetFocus
               Else
                  If IsNull(datPrimaryRs.Recordset!dataresto) And IsDate(MaskEdBox1(1)) Or datPrimaryRs.Recordset!vencimento = datPrimaryRs.Recordset!dataresto Then
                     datPrimaryRs.Recordset!dataresto = MaskEdBox1(1)
                  End If
               End If
            End If
            If Index = 2 Then
                If IsNull(datPrimaryRs.Recordset!valorrestante) Or datPrimaryRs.Recordset!valorrestante = datPrimaryRs.Recordset!VALOR Then
                   datPrimaryRs.Recordset!valorrestante = MaskEdBox1(2)
                   datPrimaryRs.Recordset!situacao = "N"
                End If
            End If
                       MaskEdBox1(Index).BackColor = &H80000005
            Exit Sub
            
            
skjsjhsdj:
            MsgBox Err.Description
            
End Sub


Private Sub nome_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo erronomekeyup
             
    If KeyCode >= 32 Then
        With datPrimaryRs.Recordset
            datPrimaryRs.RecordSource = "select *, Detalhe = CASE WHEN situacao = 'Q' THEN 'Quitado' WHEN situacao = 'A' THEN 'Amortizado' WHEN situacao = 'N' THEN 'Pendente' END " & _
                                        "from areceber where nome LIKE '" & Nome & "%'"
            datPrimaryRs.Refresh
            Nome.SetFocus
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
                dbgrid1.SetFocus
                If KeyCode = vbKeyUp Then
                   SendKeys "{up}"
                Else
                   SendKeys "{down}"
                End If
            End If
        End With
    End If

If KeyCode = vbKeyF2 Then
    cmdAdd_Click
ElseIf KeyCode = vbKeyF3 Then
    cmdUpdate_Click
ElseIf KeyCode = vbKeyF4 Then
    cmdDelete_Click
ElseIf KeyCode = vbKeyEscape Then
    cmdClose_Click
ElseIf KeyCode = vbKeyF5 Then
    Command1_Click
End If
Exit Sub
erronomekeyup:
MsgBox Err.Description
End Sub

Private Sub Option3_Click()
On Error GoTo errooption4click
              
    If Len(Trim(Nome)) = 0 Then
        With datPrimaryRs.Recordset
            .Filter = "dataresto <=" & Date & "And !situacao <> 'Q' "
        End With
    Else
        With datPrimaryRs.Recordset
            .Filter = "dataresto <=" & Date & "And !situacao <> 'Q' And !codcliente ='" & codclicons
        End With
    End If
     
    datPrimaryRs.Refresh

Exit Sub
errooption4click:
MsgBox Err.Description
End Sub

Private Sub Option4_Click()
On Error GoTo errooption4click
              
               If Len(Trim(Nome)) = 0 Then
                  
                               'If !dataresto > Date And situacao <> "Q" Then
                   
                   
               Else
                
                               'If !dataresto > Date And !situacao <> "Q" And !codcliente = codclicons Then
                             
               End If
                
               datPrimaryRs.Refresh
Exit Sub
errooption4click:
MsgBox Err.Description
End Sub

Private Sub Option5_Click()
             
              FiltraPorPagamento ("N")
End Sub

Private Sub Option5_GotFocus()
            Option5_Click
End Sub

Private Sub Option6_Click()
FiltraPorPagamento ("P")
End Sub

Private Sub Option7_Click()
FiltraPorPagamento ("A")
End Sub

Private Sub Option8_Click()
FiltraPorPagamento ("T")
End Sub
Sub FiltraPorPagamento(cTipoSitupag As String)
On Error GoTo ERROFILTRO
If Not IsDate(datai) Then
      Select Case cTipoSitupag
             
             Case "A"
                 If Len(Trim(Nome)) = 0 Then
                    If Option4.Value = True Then
                       datPrimaryRs.RecordSource = "select * from areceber where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'A'   order by nome "
                    ElseIf Option3.Value = True Then
                       datPrimaryRs.RecordSource = "select * from areceber where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'A' order by nome "
                    ElseIf Option1.Value = True Then
                       datPrimaryRs.RecordSource = "select * from areceber where  situacao = 'A' order by nome "
                    End If
                 Else
                    If Option4.Value = True Then
                       datPrimaryRs.RecordSource = "select * from areceber where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    ElseIf Option3.Value = True Then
                       datPrimaryRs.RecordSource = "select * from areceber where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    ElseIf Option1.Value = True Then
                       datPrimaryRs.RecordSource = "select * from areceber where  situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                 End If
             Case "N"
                   If Len(Trim(Nome)) = 0 Then
                      If Option4.Value = True Then
                         datPrimaryRs.RecordSource = "select * from areceber where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                      ElseIf Option3.Value = True Then
                         datPrimaryRs.RecordSource = "select * from areceber where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryRs.RecordSource = "select * from areceber where  situacao = 'N' order by nome "
                      End If
                   Else
                      If Option4.Value = True Then
                         datPrimaryRs.RecordSource = "select * from areceber where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option3.Value = True Then
                         datPrimaryRs.RecordSource = "select * from areceber where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryRs.RecordSource = "select * from areceber where  situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                      End If
                   End If
             Case "P"
                   If Len(Trim(Nome)) = 0 Then
                      If Option4.Value = True Then
                         datPrimaryRs.RecordSource = "select * from areceber where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' order by nome "
                      ElseIf Option3.Value = True Then
                              datPrimaryRs.RecordSource = "select * from areceber where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryRs.RecordSource = "select * from areceber where   situacao = 'Q' order by nome "
                      End If
                 Else
                      If Option4.Value = True Then
                         datPrimaryRs.RecordSource = "select * from areceber where dataresto>'" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option3.Value = True Then
                              datPrimaryRs.RecordSource = "select * from areceber where dataresto<='" & Format(Date, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                      ElseIf Option1.Value = True Then
                             datPrimaryRs.RecordSource = "select * from areceber where   situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                      End If
                 End If
             Case "T"
                If Len(Trim(Nome)) = 0 Then
                
                  datPrimaryRs.RecordSource = "select * from areceber  order by nome "
               Else
                  datPrimaryRs.RecordSource = "select * from areceber where  codcliente='" & codclicons & "'" & " order by nome "
               End If
      End Select
      datPrimaryRs.Refresh
      
Else 'Usa as datas

             If emissao.Value = True Then
              Select Case cTipoSitupag
                Case "A"
                    If Len(Trim(Nome)) = 0 Then
                       datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' order by nome "
                    Else
                       datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "N"
                    If Len(Trim(Nome)) = 0 Then
                       datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                    Else
                       datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "P"
                     If Len(Trim(Nome)) = 0 Then
                        datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "'and situacao = 'Q' order by nome "
                     Else
                        datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                     End If
                Case "T"
                     If Len(Trim(Nome)) = 0 Then
                        datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' order by nome "
                     Else
                        datPrimaryRs.RecordSource = "select * from areceber where emissao>='" & Format(datai, "mm/dd/yy") & "' AND emissao<='" & Format(dataf, "mm/dd/yy") & "' and codcliente='" & codclicons & "'" & " order by nome "
                     End If
              End Select
             ElseIf vencimento.Value = True Then
                 Select Case cTipoSitupag
                Case "A"
                    If Len(Trim(Nome)) = 0 Then
                      datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' order by nome "
                    Else
                      datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'A' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "N"
                    If Len(Trim(Nome)) = 0 Then
                       datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' order by nome "
                    Else
                       datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'N' and codcliente='" & codclicons & "'" & " order by nome "
                    End If
                Case "P"
                     If Len(Trim(Nome)) = 0 Then
                        datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'Q' order by nome "
                     Else
                        datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "' and situacao = 'Q' and codcliente='" & codclicons & "'" & " order by nome "
                     End If
                Case "T"
                     If Len(Trim(Nome)) = 0 Then
                        datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <='" & Format(dataf, "mm/dd/yy") & "'order by nome "
                     Else
                        datPrimaryRs.RecordSource = "select * from areceber where dataresto>='" & Format(datai, "mm/dd/yy") & "' AND DATARESTO <=" & Format(dataf, "mm/dd/yy") & "'  and codcliente='" & codclicons & "'" & " order by nome "
                     End If
                End Select
             End If
    
      datPrimaryRs.Refresh
End If
Exit Sub
ERROFILTRO:
MsgBox Err.Description
End Sub

Private Sub Nome_LostFocus()
Nome.BackColor = &H80000005   ' Amarelo
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo sdjsajhsjh

If KeyCode = 13 Then
    With datPrimaryRs.Recordset
                     
            datPrimaryRs.RecordSource = "select *, Detalhe = CASE WHEN situacao = 'Q' THEN 'Quitado' WHEN situacao = 'A' THEN 'Amortizado' WHEN situacao = 'N' THEN 'Pendente' END " & _
                                        "from areceber where nome LIKE '" & Nome & "%'"
            datPrimaryRs.Refresh
            
            If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
               dbgrid1.SetFocus
               If KeyCode = vbKeyUp Then
                  SendKeys "{up}"
               Else
                  SendKeys "{down}"
               End If
            Else
                
             
            End If
               End With
            End If
            Exit Sub
sdjsajhsjh:
            MsgBox Err.Description
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo erroactive
If Index = 3 Then
        
          If datPrimaryRs.Recordset.RecordCount > 0 Then
          If Len(Trim(datPrimaryRs.Recordset!CodCliente)) > 0 Then
                
                 data1.RecordSource = "select * from clientes where CODIGO=" & datPrimaryRs.Recordset!CodCliente & " AND LOJA=" & Form1.lojaAtual.Recordset!Codigo
                 data1.Refresh
                 If data1.Recordset.RecordCount > 0 Then
                    CDBCOMBO1 = data1.Recordset!Nome
                 Else
                    CDBCOMBO1 = ""
                 End If
           End If
           Else
              CDBCOMBO1 = ""
           End If
              
              
             datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
           If datPrimaryRs.Recordset.AbsolutePosition > 0 Then
              
            If IsNull(datPrimaryRs.Recordset!valorrestante) Then
               totalapagar = 0
            Else
                    
               totalapagar = datPrimaryRs.Recordset!valorrestante
            End If
            cSituacaoTitulo = datPrimaryRs.Recordset!situacao
            If cSituacaoTitulo = "Q" Then
               Text1 = "Quitado"
               
            ElseIf cSituacaoTitulo = "A" Then
               Text1 = "AMORTIZADO"
               dataresto = datPrimaryRs.Recordset!dataresto
               
            Else
               Text1 = "EM ABERTO"
              
            End If
            
            cliente = dbcombo1
            TITULO = datPrimaryRs.Recordset!TITULO
            digito = datPrimaryRs.Recordset!digito
            tabela.RecordSource = "select * from baixarec where CODIGO=" & Val(txtFields(3))
            tabela.Refresh
            totalpago = 0
            With tabela.Recordset
                 If .RecordCount > 0 Then
                    .MoveFirst
                    While Not .EOF
                          If Not IsNull(!valorpago) Then
                             totalpago = totalpago + !valorpago
                          End If
                          .MoveNext
                    Wend
                    .MoveFirst
                 End If
                 
            End With
         
            valorpgtohoje = CalculoParaPagamento(Date)
            jurosHoje = CalculoJuros(Date)
            diasatraso = calcDias(Date)
            
            SSTab1.Tab = 0
            'saldorestante = datPrimaryRs.Recordset!Valor - CCur(totalpago)
            dbcombo1 = CDBCOMBO1
        Else
            dbcombo1 = CDBCOMBO1
        End If
           
End If


Exit Sub
erroactive:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
        If datPrimaryRs.Recordset.AbsolutePosition <= 0 Then
           
           cmdAdd.SetFocus
           
        End If
        txtFields(Index).BackColor = &HC0FFFF
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo rkjrjkr
            If KeyAscii = 13 Then
              
               If Index = 2 Then
                  If Len(Trim(txtFields(2))) > 0 Then
                     data1.RecordSource = "SELECT * FROM CLIENTES WHERE CODIGO=" & txtFields(2) & " AND LOJA = " & Form1.lojaAtual.Recordset!Codigo
                     data1.Refresh
                  With data1.Recordset
                        
                  '.MoveFirst
                  '.Find ("codigo='" & txtFields(2) & "'")
                  If .RecordCount = 0 Then
                     MsgBox "Cliente não cadastrado", vbCritical, "A Receber"
                     txtFields(2).SetFocus
                  Else
                      dbcombo1 = !Nome
                      txtFields(4).SetFocus
                  End If
                  End With
                  Else
                       dbcombo1.SetFocus
                  End If
               ElseIf Index = 4 Then
                  With data2.Recordset
                  .MoveFirst
                  .Find ("codigo='" & txtFields(4) & "'")
                  If .EOF Then
                     MsgBox "Forma de Pagamento não cadastrada", vbCritical, "A Receber"
                     txtFields(4).SetFocus
                  Else
                      dbcombo2 = !descricao
                      MaskEdBox1(0).SetFocus
                  End If
                  End With
               ElseIf Index = 4 Then
                      cmdUpdate.SetFocus
               End If
            End If
            Exit Sub
rkjrjkr:
            MsgBox Err.Description
End Sub

Private Sub txtFields_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
 If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            ElseIf KeyCode = vbKeyF6 Then
                    Nome.SetFocus
            End If
End Sub

Private Sub vencimento_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 Then
           datai.SetFocus
        End If
End Sub

Private Sub vencimento_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyF2 Then
               cmdAdd_Click
            ElseIf KeyCode = vbKeyF3 Then
                   cmdUpdate_Click
            ElseIf KeyCode = vbKeyF4 Then
                   cmdDelete_Click
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            ElseIf KeyCode = vbKeyF5 Then
                    Command1_Click
            End If
End Sub

Function CalcJuros(nValorDoc As Currency, dVencimento As Date) As Currency
     
     Data4.Recordset.MoveFirst
     
     nJuros = Data4.Recordset!juros
     nIncidencia = Data4.Recordset!incidencia
     nTipoJuros = Data4.Recordset!TIPO
               
               If nIncidencia = 1 Then
                  nDiasAtraso = DateDiff("d", dVencimento, Date)
               Else
                  nDiasAtraso = DateDiff("d", dVencimento, Date)
               End If
               
               If nDiasAtraso > 0 Then
                  If nTipoJuros = 1 Then
                     nValorJuros = nJuros * nDiasAtraso
                  Else
                     nValorJuros = (((nValorDoc * nJuros) / 100) / 30) * nDiasAtraso
                  End If
               Else
                  nValorJuros = 0
               End If
               CalcJuros = nValorJuros
End Function
 

Private Sub txtFields_LostFocus(Index As Integer)
 txtFields(Index).BackColor = &HFFFFFF
End Sub
