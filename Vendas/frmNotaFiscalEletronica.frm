VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmNotaFiscalEletronica 
   BorderStyle     =   0  'None
   Caption         =   "'"
   ClientHeight    =   8655
   ClientLeft      =   105
   ClientTop       =   0
   ClientWidth     =   11520
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8655
   ScaleWidth      =   11520
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdGerarXML 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Prévia NFE"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   9870
      Picture         =   "frmNotaFiscalEletronica.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   63
      Top             =   7650
      Width           =   1395
   End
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
      Height          =   330
      Left            =   10575
      TabIndex        =   61
      Top             =   -15
      Width           =   900
   End
   Begin VB.CommandButton cmdCCe 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&CC-e"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   8535
      Picture         =   "frmNotaFiscalEletronica.frx":03D9
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   7650
      Width           =   1230
   End
   Begin VB.CommandButton cmdCancelarNotaEnviada 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Cancelar"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   7185
      Picture         =   "frmNotaFiscalEletronica.frx":07B2
      Style           =   1  'Graphical
      TabIndex        =   49
      Top             =   7650
      Width           =   1230
   End
   Begin VB.CommandButton cmdImprimirDanfe 
      BackColor       =   &H00FFFFFF&
      Caption         =   "DANFE"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   5805
      Picture         =   "frmNotaFiscalEletronica.frx":0ED1
      Style           =   1  'Graphical
      TabIndex        =   48
      Top             =   7650
      Width           =   1230
   End
   Begin VB.TextBox txtProtocolo 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      DataField       =   "Protocolo"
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
      Left            =   8445
      Locked          =   -1  'True
      TabIndex        =   47
      Top             =   1020
      Width           =   3045
   End
   Begin VB.CommandButton cmdCancelarNota 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Defazer"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   3030
      Picture         =   "frmNotaFiscalEletronica.frx":11BB
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   7650
      Width           =   1230
   End
   Begin VB.CommandButton cmdGravar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Gravar"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   285
      Picture         =   "frmNotaFiscalEletronica.frx":190D
      Style           =   1  'Graphical
      TabIndex        =   40
      Top             =   7635
      Width           =   1230
   End
   Begin VB.CommandButton cmdGerarNFE 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   4425
      Picture         =   "frmNotaFiscalEletronica.frx":1E95
      Style           =   1  'Graphical
      TabIndex        =   39
      Top             =   7650
      Width           =   1230
   End
   Begin VB.CommandButton cmdCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Limpar"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   1650
      Picture         =   "frmNotaFiscalEletronica.frx":226E
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   7650
      Width           =   1230
   End
   Begin VB.TextBox txtChaveDeAcesso 
      Appearance      =   0  'Flat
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
      Height          =   315
      Left            =   1890
      Locked          =   -1  'True
      TabIndex        =   31
      Top             =   1020
      Width           =   5025
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6240
      Left            =   15
      TabIndex        =   6
      Top             =   1365
      Width           =   11490
      _ExtentX        =   20267
      _ExtentY        =   11007
      _Version        =   393216
      Tabs            =   6
      TabsPerRow      =   6
      TabHeight       =   520
      Enabled         =   0   'False
      TabCaption(0)   =   "Dados da NFE"
      TabPicture(0)   =   "frmNotaFiscalEletronica.frx":26B5
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblDEnegada"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "FRAME_IDE"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).ControlCount=   2
      TabCaption(1)   =   "Emit/Dest"
      TabPicture(1)   =   "frmNotaFiscalEletronica.frx":26D1
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FRAME_DEST"
      Tab(1).Control(1)=   "FRAME_EMIT"
      Tab(1).ControlCount=   2
      TabCaption(2)   =   "Produito"
      TabPicture(2)   =   "frmNotaFiscalEletronica.frx":26ED
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FRAME_PROD"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Totais"
      TabPicture(3)   =   "frmNotaFiscalEletronica.frx":2709
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "TAB_TOTAIS"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "Transporte"
      TabPicture(4)   =   "frmNotaFiscalEletronica.frx":2725
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "FRAME_TRANSPORTADORA"
      Tab(4).Control(1)=   "FRAME_TRANSP"
      Tab(4).ControlCount=   2
      TabCaption(5)   =   "Info Adic/Exp"
      TabPicture(5)   =   "frmNotaFiscalEletronica.frx":2741
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "FRAME_INFOADIC"
      Tab(5).Control(1)=   "FRAME_COM_EXT"
      Tab(5).ControlCount=   2
      Begin VB.Frame FRAME_COM_EXT 
         Caption         =   "Informações de Comércio Exterior"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2085
         Left            =   -74865
         TabIndex        =   214
         Top             =   3570
         Width           =   10995
         Begin VB.TextBox txtLocalEmbarque 
            Appearance      =   0  'Flat
            DataField       =   "xLocEmbarq"
            Height          =   315
            Left            =   2025
            MaxLength       =   60
            TabIndex        =   215
            Top             =   1230
            Width           =   5910
         End
         Begin MSDataListLib.DataCombo cbUFEmbarque 
            DataField       =   "UFembarq"
            Height          =   315
            Left            =   2040
            TabIndex        =   216
            Top             =   645
            Width           =   1185
            _ExtentX        =   2090
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BoundColumn     =   "NOME"
            Text            =   ""
         End
         Begin VB.Label Label1 
            Caption         =   "UF de Embarque"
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
            Left            =   300
            TabIndex        =   218
            Top             =   720
            Width           =   1530
         End
         Begin VB.Label Label19 
            Caption         =   "Local de Embarque"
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
            Left            =   285
            TabIndex        =   217
            Top             =   1275
            Width           =   1800
         End
      End
      Begin VB.Frame FRAME_INFOADIC 
         Caption         =   "Informações Adicionais Nota"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   -74835
         TabIndex        =   210
         Top             =   495
         Width           =   10980
         Begin VB.TextBox txtInfoAdic 
            DataField       =   "infCPL"
            Height          =   1890
            Left            =   105
            MaxLength       =   5000
            MultiLine       =   -1  'True
            ScrollBars      =   3  'Both
            TabIndex        =   213
            Top             =   240
            Width           =   10770
         End
         Begin VB.CommandButton cmdListaDeObs 
            Caption         =   "Observações"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   75
            TabIndex        =   212
            Top             =   2205
            Width           =   1770
         End
         Begin VB.CommandButton cmdDocFiscalRef 
            Caption         =   "Doc.Fiscal Refenciado"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   555
            Left            =   1905
            TabIndex        =   211
            Top             =   2205
            Width           =   1770
         End
      End
      Begin VB.Frame FRAME_TRANSP 
         Caption         =   "DADOS DO TRANSPORTE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   900
         Left            =   -74880
         TabIndex        =   204
         Top             =   525
         Width           =   10905
         Begin VB.CommandButton cmdCadTransp 
            Caption         =   "..."
            Height          =   300
            Left            =   10170
            TabIndex        =   205
            Top             =   345
            Width           =   615
         End
         Begin MSDataListLib.DataCombo cbModalidadeFrete 
            DataField       =   "ModalidadeFrete"
            Height          =   315
            Left            =   1875
            TabIndex        =   206
            Top             =   360
            Width           =   3390
            _ExtentX        =   5980
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin MSDataListLib.DataCombo cbTransp 
            DataField       =   "CodigoTransp"
            Height          =   315
            Left            =   6660
            TabIndex        =   207
            Top             =   345
            Width           =   3495
            _ExtentX        =   6165
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "nome"
            BoundColumn     =   "codigo"
            Text            =   ""
         End
         Begin VB.Label Label93 
            Caption         =   "Modalidade de Frete"
            Height          =   285
            Left            =   180
            TabIndex        =   209
            Top             =   390
            Width           =   2985
         End
         Begin VB.Label lblTrans 
            Caption         =   "Transportadora"
            Height          =   285
            Left            =   5340
            TabIndex        =   208
            Top             =   390
            Width           =   1080
         End
      End
      Begin VB.Frame FRAME_TRANSPORTADORA 
         Caption         =   "DADOS DOS VOLUMES"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4200
         Left            =   -74895
         TabIndex        =   186
         Top             =   1620
         Width           =   10935
         Begin VB.Frame FRAME_VOLUMES 
            Caption         =   "Dados do Volume"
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
            Left            =   195
            TabIndex        =   187
            Top             =   330
            Width           =   10155
            Begin VB.Frame Frame4 
               Height          =   45
               Left            =   6285
               TabIndex        =   196
               Top             =   2280
               Width           =   3825
            End
            Begin VB.CommandButton cmdExcluirVol 
               Caption         =   "Excluir Vol."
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
               Left            =   6240
               TabIndex        =   195
               Top             =   2685
               Width           =   1215
            End
            Begin VB.CommandButton cmdIncluirVol 
               Caption         =   "Incluir Vol."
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
               Left            =   8820
               TabIndex        =   194
               Top             =   2715
               Width           =   1215
            End
            Begin VB.TextBox txtPesoBruto 
               Height          =   285
               Left            =   9210
               TabIndex        =   193
               Top             =   1530
               Width           =   840
            End
            Begin VB.TextBox txtPesoLiq 
               Height          =   285
               Left            =   7290
               TabIndex        =   192
               Top             =   1530
               Width           =   900
            End
            Begin VB.TextBox txtNumeracao 
               Height          =   285
               Left            =   7290
               TabIndex        =   191
               Top             =   1185
               Width           =   2745
            End
            Begin VB.TextBox txtMarca 
               Height          =   285
               Left            =   7290
               TabIndex        =   190
               Top             =   840
               Width           =   2745
            End
            Begin VB.TextBox txtEspecie 
               Height          =   285
               Left            =   9150
               TabIndex        =   189
               Top             =   465
               Width           =   885
            End
            Begin VB.TextBox txtQtVol 
               Height          =   285
               Left            =   7290
               TabIndex        =   188
               Top             =   480
               Width           =   1095
            End
            Begin MSDataGridLib.DataGrid dbgVolumes 
               Height          =   2850
               Left            =   150
               TabIndex        =   197
               Top             =   330
               Width           =   6030
               _ExtentX        =   10636
               _ExtentY        =   5027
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
                  DataField       =   "Quantidade"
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
               BeginProperty Column01 
                  DataField       =   "Especie"
                  Caption         =   "Especie"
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
                  DataField       =   "PesoLiq"
                  Caption         =   "Peso Liq(KG)"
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
                  DataField       =   "PesoBruto"
                  Caption         =   "Peso Bruto(KG)"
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
                  BeginProperty Column02 
                  EndProperty
                  BeginProperty Column03 
                  EndProperty
               EndProperty
            End
            Begin VB.Label Label99 
               Caption         =   "Peso BT(KG)"
               Height          =   255
               Left            =   8235
               TabIndex        =   203
               Top             =   1560
               Width           =   1290
            End
            Begin VB.Label Label98 
               Caption         =   "Peso Liq(KG)"
               Height          =   255
               Left            =   6285
               TabIndex        =   202
               Top             =   1560
               Width           =   1290
            End
            Begin VB.Label Label97 
               Caption         =   "Numeração"
               Height          =   255
               Left            =   6285
               TabIndex        =   201
               Top             =   1230
               Width           =   1290
            End
            Begin VB.Label Label96 
               Caption         =   "Marca"
               Height          =   255
               Left            =   6285
               TabIndex        =   200
               Top             =   840
               Width           =   1290
            End
            Begin VB.Label Label95 
               Caption         =   "Especie"
               Height          =   255
               Left            =   8490
               TabIndex        =   199
               Top             =   480
               Width           =   1290
            End
            Begin VB.Label Label94 
               Caption         =   "Quantidade"
               Height          =   255
               Left            =   6285
               TabIndex        =   198
               Top             =   495
               Width           =   1290
            End
         End
      End
      Begin VB.Frame FRAME_PROD 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5790
         Left            =   -74955
         TabIndex        =   100
         Top             =   405
         Width           =   11310
         Begin VB.Frame FRAME_PROD_ITEM 
            Height          =   4155
            Left            =   75
            TabIndex        =   101
            Top             =   1590
            Width           =   11130
            Begin VB.CommandButton cmdCalcularICMSST 
               Caption         =   "$ ST"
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
               Left            =   9495
               TabIndex        =   222
               Top             =   2475
               Width           =   600
            End
            Begin VB.TextBox txtQTDCom 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "QtdComercial"
               Height          =   300
               Left            =   5400
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   108
               Top             =   630
               Width           =   1035
            End
            Begin VB.TextBox txtUNCom 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "UNComercial"
               Height          =   300
               Left            =   8280
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   107
               Top             =   270
               Width           =   750
            End
            Begin VB.TextBox txtNCM 
               Appearance      =   0  'Flat
               DataField       =   "ncm"
               Height          =   300
               Left            =   9690
               MaxLength       =   20
               TabIndex        =   106
               ToolTipText     =   " "
               Top             =   285
               Width           =   1290
            End
            Begin VB.TextBox txtNome 
               Appearance      =   0  'Flat
               DataField       =   "Nome"
               Height          =   315
               Left            =   2805
               MaxLength       =   100
               TabIndex        =   105
               Top             =   270
               Width           =   4980
            End
            Begin VB.TextBox txtCodigo 
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               DataField       =   "CodigoProduto"
               Height          =   300
               Left            =   945
               Locked          =   -1  'True
               MaxLength       =   10
               TabIndex        =   104
               Top             =   270
               Width           =   1050
            End
            Begin VB.CommandButton cmdOKITem 
               Caption         =   "Gravar Item"
               BeginProperty Font 
                  Name            =   "Small Fonts"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   9780
               Style           =   1  'Graphical
               TabIndex        =   103
               Top             =   3660
               Width           =   1260
            End
            Begin VB.CommandButton cmdRepetirCFOP 
               Caption         =   "Repetir CFOP"
               BeginProperty Font 
                  Name            =   "Small Fonts"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   9795
               Style           =   1  'Graphical
               TabIndex        =   102
               Top             =   3300
               Width           =   1230
            End
            Begin MSMask.MaskEdBox mskValorUnitCom 
               DataField       =   "ValorUnitComercial"
               Height          =   315
               Left            =   7140
               TabIndex        =   109
               Top             =   630
               Width           =   1050
               _ExtentX        =   1852
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo cbCFOP 
               DataField       =   "CFOP"
               Height          =   315
               Left            =   945
               TabIndex        =   110
               Top             =   615
               Width           =   4035
               _ExtentX        =   7117
               _ExtentY        =   556
               _Version        =   393216
               Text            =   ""
            End
            Begin MSMask.MaskEdBox txtValorBrutoCom 
               Height          =   315
               Left            =   9690
               TabIndex        =   111
               Top             =   630
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskFrete 
               DataField       =   "frete"
               Height          =   315
               Left            =   3315
               TabIndex        =   112
               Top             =   1005
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskDesconto 
               DataField       =   "desconto"
               Height          =   315
               Left            =   6345
               TabIndex        =   113
               Top             =   1005
               Width           =   975
               _ExtentX        =   1720
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               Enabled         =   0   'False
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskSeguro 
               DataField       =   "seguro"
               Height          =   315
               Left            =   4815
               TabIndex        =   114
               Top             =   1005
               Width           =   945
               _ExtentX        =   1667
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskOutrasDesp 
               DataField       =   "OutrasDesp"
               Height          =   315
               Left            =   8490
               TabIndex        =   115
               Top             =   1020
               Width           =   840
               _ExtentX        =   1482
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo cbSituacaoTributaria 
               DataField       =   "SituacaoTributaria"
               Height          =   315
               Left            =   930
               TabIndex        =   116
               Top             =   1335
               Width           =   2775
               _ExtentX        =   4895
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo cbOrigem 
               DataField       =   "OrigemDoProduto"
               Height          =   315
               Left            =   945
               TabIndex        =   117
               Top             =   990
               Width           =   1815
               _ExtentX        =   3201
               _ExtentY        =   556
               _Version        =   393216
               Enabled         =   0   'False
               Style           =   2
               BackColor       =   14737632
               Text            =   ""
            End
            Begin MSMask.MaskEdBox msk00_BasCalc 
               DataField       =   "BaseCalcICMS"
               Height          =   315
               Left            =   10020
               TabIndex        =   118
               Top             =   1035
               Width           =   960
               _ExtentX        =   1693
               _ExtentY        =   556
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk00_AliquotaICM 
               DataField       =   "AliqoutaICMS"
               Height          =   315
               Left            =   930
               TabIndex        =   119
               Top             =   1725
               Width           =   960
               _ExtentX        =   1693
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk00_ValorICM 
               DataField       =   "ValorICMS"
               Height          =   315
               Left            =   2745
               TabIndex        =   120
               Top             =   1710
               Width           =   990
               _ExtentX        =   1746
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo cbSituacaoTribIPI 
               DataField       =   "SituacaoIPI"
               Height          =   315
               Left            =   4140
               TabIndex        =   121
               Top             =   1350
               Width           =   3210
               _ExtentX        =   5662
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSMask.MaskEdBox mskAliquota_IPI 
               DataField       =   "AliquotaIPI"
               Height          =   285
               Left            =   4515
               TabIndex        =   122
               Top             =   1725
               Width           =   1065
               _ExtentX        =   1879
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskValorIPI 
               DataField       =   "ValorIPI"
               Height          =   285
               Left            =   6450
               TabIndex        =   123
               Top             =   1740
               Width           =   870
               _ExtentX        =   1535
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo cbRegimeTributario 
               DataField       =   "RegimeTributario"
               Height          =   315
               Left            =   10215
               TabIndex        =   124
               Top             =   3690
               Visible         =   0   'False
               Width           =   0
               _ExtentX        =   0
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo cbSituacaoTribPIS 
               DataField       =   "pis_cst"
               Height          =   315
               Left            =   7965
               TabIndex        =   125
               Top             =   1350
               Width           =   2970
               _ExtentX        =   5239
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSMask.MaskEdBox mskAliquota_PIS 
               DataField       =   "pis_aliquota"
               Height          =   315
               Left            =   7995
               TabIndex        =   126
               Top             =   1710
               Width           =   1110
               _ExtentX        =   1958
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskValorPIS 
               DataField       =   "ValorPis"
               Height          =   315
               Left            =   9660
               TabIndex        =   127
               Top             =   1725
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo cbSituacaoTribCOFINS 
               DataField       =   "cofins_cst"
               Height          =   315
               Left            =   945
               TabIndex        =   128
               Top             =   2145
               Width           =   2835
               _ExtentX        =   5001
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSMask.MaskEdBox mskAliquota_COFINS 
               DataField       =   "cofins_aliquota"
               Height          =   285
               Left            =   945
               TabIndex        =   129
               Top             =   2505
               Width           =   780
               _ExtentX        =   1376
               _ExtentY        =   503
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskValorCOFINS 
               DataField       =   "ValorCofins"
               Height          =   300
               Left            =   2760
               TabIndex        =   130
               Top             =   2490
               Width           =   1005
               _ExtentX        =   1773
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskBaseCalcICMSSubst 
               DataField       =   "BaseCalcICMS_ST"
               Height          =   315
               Left            =   8745
               TabIndex        =   223
               ToolTipText     =   "($ Base Calc ICMS + $ IPI ) + % MVA ICMS ST"
               Top             =   2475
               Width           =   780
               _ExtentX        =   1376
               _ExtentY        =   556
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskICMSSUBTPerc 
               DataField       =   "AliquotaICMS_st"
               Height          =   300
               Left            =   7245
               TabIndex        =   224
               Top             =   2490
               Width           =   705
               _ExtentX        =   1244
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskICMSSubst 
               DataField       =   "ValorICMS_ST"
               Height          =   315
               Left            =   10080
               TabIndex        =   225
               ToolTipText     =   "[ ($ BC ICMS ST ) * (% ICMS ST/100) ] - $ ICMS"
               Top             =   2505
               Width           =   870
               _ExtentX        =   1535
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskPerc_margem_valor_adic_st 
               DataField       =   "perc_margem_valor_adic_st"
               Height          =   300
               Left            =   4560
               TabIndex        =   226
               Top             =   2505
               Width           =   585
               _ExtentX        =   1032
               _ExtentY        =   529
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox mskModalidadetBaseCalc_ST 
               DataField       =   "ModalidadetBaseCalc_ST"
               Height          =   300
               Left            =   6000
               TabIndex        =   227
               ToolTipText     =   "Valores Possíveis (0 / 1 / 2 / 3 / 4 )"
               Top             =   2490
               Width           =   405
               _ExtentX        =   714
               _ExtentY        =   529
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo cbCbsCst 
               DataField       =   "ibs_cbs_cst"
               Height          =   315
               Left            =   1875
               TabIndex        =   234
               Top             =   2880
               Width           =   3045
               _ExtentX        =   5371
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSDataListLib.DataCombo cbCsbClass 
               DataField       =   "cClassTrib"
               Height          =   315
               Left            =   5985
               TabIndex        =   235
               Top             =   2910
               Width           =   5010
               _ExtentX        =   8837
               _ExtentY        =   556
               _Version        =   393216
               Style           =   2
               Text            =   ""
            End
            Begin MSMask.MaskEdBox msk_pIBSMun 
               DataField       =   "pIBSMun"
               Height          =   315
               Left            =   855
               TabIndex        =   237
               Top             =   3630
               Width           =   930
               _ExtentX        =   1640
               _ExtentY        =   556
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_vIBSMun 
               DataField       =   "vIBSMun"
               Height          =   285
               Left            =   2385
               TabIndex        =   239
               Top             =   3630
               Width           =   990
               _ExtentX        =   1746
               _ExtentY        =   503
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_pIBSUF 
               DataField       =   "pIBSUF"
               Height          =   300
               Left            =   4245
               TabIndex        =   243
               Top             =   3600
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   529
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_vIBSUF 
               DataField       =   "vIBSUF"
               Height          =   285
               Left            =   5655
               TabIndex        =   244
               Top             =   3600
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   503
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_pCBS 
               DataField       =   "pCBS"
               Height          =   270
               Left            =   7305
               TabIndex        =   246
               Top             =   3630
               Width           =   930
               _ExtentX        =   1640
               _ExtentY        =   476
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_vCSB 
               DataField       =   "vCSB"
               Height          =   270
               Left            =   8775
               TabIndex        =   247
               Top             =   3630
               Width           =   915
               _ExtentX        =   1614
               _ExtentY        =   476
               _Version        =   393216
               ClipMode        =   1
               Appearance      =   0
               BackColor       =   16777215
               Format          =   "#,##0.00;(#,##0.00)"
               PromptChar      =   "_"
            End
            Begin VB.Label Label92 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   6615
               TabIndex        =   251
               Top             =   3645
               Width           =   660
            End
            Begin VB.Label Label65 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   3435
               TabIndex        =   250
               Top             =   3615
               Width           =   765
            End
            Begin VB.Label Label28 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   150
               TabIndex        =   249
               Top             =   3630
               Width           =   660
            End
            Begin VB.Label Label64 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vlr"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   270
               Left            =   8265
               TabIndex        =   248
               Top             =   3630
               Width           =   480
            End
            Begin VB.Label Label35 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vlr"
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
               Left            =   5010
               TabIndex        =   245
               Top             =   3615
               Width           =   615
            End
            Begin VB.Label Label34 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "CBS"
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
               Left            =   6600
               TabIndex        =   242
               Top             =   3315
               Width           =   3105
            End
            Begin VB.Label Label33 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "IBS UF"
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
               Left            =   3420
               TabIndex        =   241
               Top             =   3300
               Width           =   3180
            End
            Begin VB.Label Label32 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vlr"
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
               Left            =   1830
               TabIndex        =   240
               Top             =   3645
               Width           =   510
            End
            Begin VB.Label Label31 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "IBS Municipal"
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
               Left            =   135
               TabIndex        =   238
               Top             =   3300
               Width           =   3255
            End
            Begin VB.Label Label30 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Class Trib"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   270
               Left            =   4920
               TabIndex        =   236
               Top             =   2910
               Width           =   1050
            End
            Begin VB.Label Label27 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "IBS/CBS"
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
               Left            =   90
               TabIndex        =   233
               Top             =   2895
               Width           =   1755
            End
            Begin VB.Label Label8 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "B.Calc"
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
               Left            =   7965
               TabIndex        =   232
               Top             =   2490
               Width           =   735
            End
            Begin VB.Label Label22 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   6435
               TabIndex        =   231
               Top             =   2490
               Width           =   765
            End
            Begin VB.Label Label59 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Substituição tributária"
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
               Left            =   3795
               TabIndex        =   230
               Top             =   2145
               Width           =   7185
            End
            Begin VB.Label Label23 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% MVA"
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
               Left            =   3810
               TabIndex        =   229
               Top             =   2505
               Width           =   735
            End
            Begin VB.Label Label25 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "MOD BC"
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
               Left            =   5175
               TabIndex        =   228
               Top             =   2505
               Width           =   810
            End
            Begin VB.Label Label26 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "PIS"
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
               Left            =   7350
               TabIndex        =   221
               Top             =   1350
               Width           =   3165
            End
            Begin VB.Label Label21 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "IPI"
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
               Left            =   3705
               TabIndex        =   220
               Top             =   1350
               Width           =   3270
            End
            Begin VB.Label Label20 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "ICMS"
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
               Left            =   75
               TabIndex        =   219
               Top             =   1335
               Width           =   3630
            End
            Begin VB.Label Label57 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   " Total Prod"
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
               Left            =   8220
               TabIndex        =   153
               Top             =   645
               Width           =   1440
            End
            Begin VB.Label Label56 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vl Unit"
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
               Left            =   6435
               TabIndex        =   152
               Top             =   645
               Width           =   705
            End
            Begin VB.Label Label55 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Qtd"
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
               Left            =   4995
               TabIndex        =   151
               Top             =   630
               Width           =   405
            End
            Begin VB.Label Label54 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Un"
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
               Left            =   7815
               TabIndex        =   150
               Top             =   270
               Width           =   450
            End
            Begin VB.Label Label53 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "CFOP"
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
               Left            =   105
               TabIndex        =   149
               Top             =   615
               Width           =   840
            End
            Begin VB.Label Label52 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "NCM"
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
               Left            =   9075
               TabIndex        =   148
               Top             =   285
               Width           =   615
            End
            Begin VB.Label Label51 
               BackColor       =   &H00D7EBF0&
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
               Left            =   2010
               TabIndex        =   147
               Top             =   270
               Width           =   795
            End
            Begin VB.Label Label50 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Codigo"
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
               Left            =   105
               TabIndex        =   146
               ToolTipText     =   " "
               Top             =   270
               Width           =   1185
            End
            Begin VB.Label Label86 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Frete"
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
               Left            =   2730
               TabIndex        =   145
               Top             =   1005
               Width           =   570
            End
            Begin VB.Label Label87 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Desc"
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
               Left            =   5775
               TabIndex        =   144
               Top             =   1005
               Width           =   570
            End
            Begin VB.Label Label88 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Outras Desp"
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
               Left            =   7335
               TabIndex        =   143
               Top             =   1020
               Width           =   1170
            End
            Begin VB.Label Label89 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Seguro"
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
               Left            =   4065
               TabIndex        =   142
               Top             =   1005
               Width           =   735
            End
            Begin VB.Label Label69 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Origem"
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
               Left            =   105
               TabIndex        =   141
               Top             =   990
               Width           =   870
            End
            Begin VB.Label Label66 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "B.Calc"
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
               Left            =   9360
               TabIndex        =   140
               Top             =   1035
               Width           =   660
            End
            Begin VB.Label Label67 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   90
               TabIndex        =   139
               Top             =   1710
               Width           =   885
            End
            Begin VB.Label Label68 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vlr"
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
               Left            =   1920
               TabIndex        =   138
               Top             =   1725
               Width           =   810
            End
            Begin VB.Label Label102 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vlr"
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
               Left            =   5610
               TabIndex        =   137
               Top             =   1740
               Width           =   810
            End
            Begin VB.Label Label101 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   3750
               TabIndex        =   136
               Top             =   1725
               Width           =   750
            End
            Begin VB.Label Label61 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vlr"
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
               Left            =   9135
               TabIndex        =   135
               Top             =   1725
               Width           =   510
            End
            Begin VB.Label Label62 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   7350
               TabIndex        =   134
               Top             =   1740
               Width           =   630
            End
            Begin VB.Label Label63 
               BackColor       =   &H00D7EBF0&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "COFINS"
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
               Left            =   90
               TabIndex        =   133
               Top             =   2145
               Width           =   840
            End
            Begin VB.Label Label70 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "% Aliq"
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
               Left            =   75
               TabIndex        =   132
               Top             =   2505
               Width           =   1425
            End
            Begin VB.Label Label29 
               BackColor       =   &H00FFFFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Vlr"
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
               Left            =   1755
               TabIndex        =   131
               Top             =   2505
               Width           =   960
            End
            Begin VB.Label Label60 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               BorderStyle     =   1  'Fixed Single
               Height          =   3915
               Left            =   15
               TabIndex        =   154
               Top             =   135
               Width           =   11040
            End
         End
         Begin MSDataGridLib.DataGrid dbgItens 
            Height          =   1260
            Left            =   105
            TabIndex        =   155
            Top             =   240
            Width           =   10920
            _ExtentX        =   19262
            _ExtentY        =   2223
            _Version        =   393216
            AllowUpdate     =   0   'False
            BackColor       =   14150640
            HeadLines       =   1
            RowHeight       =   19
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
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ColumnCount     =   17
            BeginProperty Column00 
               DataField       =   "Item"
               Caption         =   "Item"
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
               DataField       =   "CodigoProduto"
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
            BeginProperty Column02 
               DataField       =   "Nome"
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
            BeginProperty Column03 
               DataField       =   "NCM"
               Caption         =   "NCM"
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
               DataField       =   "UNTributaval"
               Caption         =   "Un.Trib"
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
               DataField       =   "QtdTributaval"
               Caption         =   "Qtd Tribut."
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
               DataField       =   "ValorUnitTributario"
               Caption         =   "Vlr.Un.Tribut."
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#.##0,0000"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   1
               EndProperty
            EndProperty
            BeginProperty Column07 
               DataField       =   "Total"
               Caption         =   "Total"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#.##0,00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   2
               EndProperty
            EndProperty
            BeginProperty Column08 
               DataField       =   "SituacaoTributaria"
               Caption         =   "CST"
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
            BeginProperty Column09 
               DataField       =   "BaseCalcICMS"
               Caption         =   "Base Calc."
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#.##0,00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   2
               EndProperty
            EndProperty
            BeginProperty Column10 
               DataField       =   "AliqoutaICMS"
               Caption         =   "%ICMS"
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
            BeginProperty Column11 
               DataField       =   "ValorICMS"
               Caption         =   "Valor ICMS"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#.##0,00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   1
               EndProperty
            EndProperty
            BeginProperty Column12 
               DataField       =   "BaseCalcICMS_ST"
               Caption         =   "Base Calc ST"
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
            BeginProperty Column13 
               DataField       =   "AliquotaICMS_ST"
               Caption         =   "%ICMS_ST"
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
            BeginProperty Column14 
               DataField       =   "ValorICMS_ST"
               Caption         =   "Valor ICMS_ST"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   "#.##0,00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   1
               EndProperty
            EndProperty
            BeginProperty Column15 
               DataField       =   "valorpis"
               Caption         =   "Valor PIS"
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
            BeginProperty Column16 
               DataField       =   "valorcofins"
               Caption         =   "Valor COFINS"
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
                  ColumnWidth     =   734,74
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   915,024
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   4350,047
               EndProperty
               BeginProperty Column03 
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   840,189
               EndProperty
               BeginProperty Column05 
                  ColumnWidth     =   1005,165
               EndProperty
               BeginProperty Column06 
               EndProperty
               BeginProperty Column07 
               EndProperty
               BeginProperty Column08 
                  ColumnWidth     =   689,953
               EndProperty
               BeginProperty Column09 
               EndProperty
               BeginProperty Column10 
               EndProperty
               BeginProperty Column11 
               EndProperty
               BeginProperty Column12 
               EndProperty
               BeginProperty Column13 
               EndProperty
               BeginProperty Column14 
               EndProperty
               BeginProperty Column15 
               EndProperty
               BeginProperty Column16 
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame FRAME_EMIT 
         Caption         =   "Dados Emitente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1380
         Left            =   -74850
         TabIndex        =   95
         Top             =   480
         Width           =   10860
         Begin VB.TextBox txtEmit_RazSocial 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "RazaoSocial"
            Height          =   300
            Left            =   2310
            Locked          =   -1  'True
            MaxLength       =   100
            TabIndex        =   97
            Top             =   720
            Width           =   8310
         End
         Begin VB.TextBox txtEmit_CNPJ 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "CNPJ"
            Height          =   300
            Left            =   180
            Locked          =   -1  'True
            MaxLength       =   20
            TabIndex        =   96
            ToolTipText     =   "Normal 0-889  / Avulsa Fisco 890-899 / SCAN 900-999"
            Top             =   720
            Width           =   2070
         End
         Begin VB.Label Label18 
            Caption         =   "Razão Social"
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
            Left            =   2310
            TabIndex        =   99
            Top             =   480
            Width           =   1935
         End
         Begin VB.Label Label17 
            Caption         =   "CNPJ"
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
            Left            =   180
            TabIndex        =   98
            Top             =   465
            Width           =   1050
         End
      End
      Begin VB.Frame FRAME_DEST 
         Caption         =   "Dados Destinatário"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3855
         Left            =   -74805
         TabIndex        =   65
         Top             =   1935
         Width           =   10830
         Begin VB.ComboBox cbDEST_TipoId 
            DataField       =   "TipoDocID"
            Height          =   315
            ItemData        =   "frmNotaFiscalEletronica.frx":275D
            Left            =   120
            List            =   "frmNotaFiscalEletronica.frx":276A
            TabIndex        =   76
            Top             =   645
            Width           =   1020
         End
         Begin VB.TextBox txtDEST_Nome 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "RazaoSocial"
            Height          =   300
            Left            =   3570
            MaxLength       =   100
            TabIndex        =   75
            Top             =   645
            Width           =   7080
         End
         Begin VB.TextBox txtDEST_IE 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "IE"
            Height          =   300
            Left            =   120
            MaxLength       =   20
            TabIndex        =   74
            Top             =   1305
            Width           =   1995
         End
         Begin VB.CheckBox chkDEST_IsentoICMS 
            Caption         =   "ISENTO DE ICMS"
            DataField       =   "ISentoICms"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   2265
            TabIndex        =   73
            Top             =   1305
            Width           =   1845
         End
         Begin VB.TextBox txtDEST_Suframa 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "ISuframa"
            Height          =   300
            Left            =   4170
            MaxLength       =   20
            TabIndex        =   72
            Top             =   1290
            Width           =   1995
         End
         Begin VB.TextBox txtDEST_Email 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Email"
            Height          =   300
            Left            =   6180
            MaxLength       =   100
            TabIndex        =   71
            Top             =   1290
            Width           =   4470
         End
         Begin VB.TextBox txtDEST_Endereco 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Logradouro"
            Height          =   300
            Left            =   1860
            MaxLength       =   100
            TabIndex        =   70
            Top             =   1965
            Width           =   7905
         End
         Begin VB.TextBox txtDEST_Num 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Numero"
            Height          =   300
            Left            =   9810
            MaxLength       =   10
            TabIndex        =   69
            Top             =   1965
            Width           =   855
         End
         Begin VB.TextBox txtDEST_Compl 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Complemento"
            Height          =   300
            Left            =   120
            MaxLength       =   100
            TabIndex        =   68
            Top             =   2655
            Width           =   8775
         End
         Begin VB.TextBox txtDEST_Bairro 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            DataField       =   "Bairro"
            Height          =   300
            Left            =   8985
            MaxLength       =   100
            TabIndex        =   67
            Top             =   2655
            Width           =   1665
         End
         Begin MSMask.MaskEdBox mskDEST_CPFCNPJ 
            DataField       =   "IDentificacao"
            Height          =   300
            Left            =   1125
            TabIndex        =   66
            Top             =   645
            Width           =   2385
            _ExtentX        =   4207
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo cbDEST_UF 
            DataField       =   "uf"
            Height          =   360
            Left            =   2115
            TabIndex        =   77
            Top             =   3330
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbDEST_Municipio 
            DataField       =   "Municipio"
            Height          =   360
            Left            =   2820
            TabIndex        =   78
            Top             =   3330
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            ListField       =   "municipio"
            BoundColumn     =   "Codigo"
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbDEST_Pais 
            DataField       =   "Pais"
            Height          =   360
            Left            =   120
            TabIndex        =   79
            Top             =   3330
            Width           =   1980
            _ExtentX        =   3493
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSMask.MaskEdBox mskDEST_CEP 
            DataField       =   "CEP"
            Height          =   300
            Left            =   120
            TabIndex        =   80
            Top             =   1965
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            PromptChar      =   "_"
         End
         Begin VB.Label Label36 
            Caption         =   "CPF/CNPJ/idEstrangeiro"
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
            Left            =   1215
            TabIndex        =   94
            Top             =   375
            Width           =   2235
         End
         Begin VB.Label Label37 
            Caption         =   "TIPO ID."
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
            Left            =   105
            TabIndex        =   93
            Top             =   390
            Width           =   1050
         End
         Begin VB.Label Label38 
            Caption         =   "RAZÃO SOCIAL/NOME"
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
            Left            =   3570
            TabIndex        =   92
            Top             =   375
            Width           =   2070
         End
         Begin VB.Label Label39 
            Caption         =   "Inscrição Estadual"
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
            Left            =   120
            TabIndex        =   91
            Top             =   1050
            Width           =   1605
         End
         Begin VB.Label Label40 
            Caption         =   "Inscrição SUFRAMA"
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
            Left            =   4185
            TabIndex        =   90
            Top             =   1035
            Width           =   1920
         End
         Begin VB.Label Label41 
            Caption         =   "Email"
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
            Left            =   6195
            TabIndex        =   89
            Top             =   1035
            Width           =   1920
         End
         Begin VB.Label Label42 
            Caption         =   "Endereço"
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
            Left            =   1905
            TabIndex        =   88
            Top             =   1695
            Width           =   2325
         End
         Begin VB.Label Label43 
            Caption         =   "Número"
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
            Left            =   9840
            TabIndex        =   87
            Top             =   1695
            Width           =   795
         End
         Begin VB.Label Label44 
            Caption         =   "Complemento"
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
            Left            =   150
            TabIndex        =   86
            Top             =   2385
            Width           =   2325
         End
         Begin VB.Label Label45 
            Caption         =   "Bairro"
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
            Left            =   9000
            TabIndex        =   85
            Top             =   2385
            Width           =   1620
         End
         Begin VB.Label Label46 
            Caption         =   "CEP"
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
            Left            =   165
            TabIndex        =   84
            Top             =   1710
            Width           =   1620
         End
         Begin VB.Label Label47 
            Caption         =   "Município"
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
            Left            =   2790
            TabIndex        =   83
            Top             =   3075
            Width           =   960
         End
         Begin VB.Label Label48 
            Caption         =   "UF"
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
            Left            =   2130
            TabIndex        =   82
            Top             =   3105
            Width           =   600
         End
         Begin VB.Label Label49 
            Caption         =   "Pais"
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
            Left            =   105
            TabIndex        =   81
            Top             =   3090
            Width           =   1050
         End
      End
      Begin VB.Frame FRAME_IDE 
         Caption         =   "NFE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   5085
         Left            =   75
         TabIndex        =   8
         Top             =   795
         Width           =   11130
         Begin VB.CommandButton cmdConsultarOrc 
            Caption         =   "..."
            Height          =   300
            Left            =   5400
            TabIndex        =   58
            Top             =   540
            Width           =   315
         End
         Begin VB.TextBox txtNumeroNotaSistema 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "NumeroNotaSistema"
            Height          =   300
            Left            =   4170
            Locked          =   -1  'True
            MaxLength       =   9
            TabIndex        =   56
            Top             =   540
            Width           =   1230
         End
         Begin VB.Frame FRAME_CANCELAMENTO 
            Caption         =   "EM CASO DE CANCELAMENTO"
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
            Height          =   1500
            Left            =   5160
            TabIndex        =   50
            Top             =   3495
            Width           =   5820
            Begin VB.TextBox txtMotivoCanc 
               Appearance      =   0  'Flat
               DataField       =   "xJust"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   660
               Left            =   195
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   55
               Top             =   735
               Width           =   5535
            End
            Begin VB.TextBox txtProtocoloCanc 
               Appearance      =   0  'Flat
               DataField       =   "ProtocoloDeCancelamento"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   300
               Left            =   1425
               TabIndex        =   52
               ToolTipText     =   "Normal 0-889  / Avulsa Fisco 890-899 / SCAN 900-999"
               Top             =   345
               Width           =   2085
            End
            Begin MSMask.MaskEdBox mskDataCancelamento 
               DataField       =   "DataCancelamento"
               Height          =   315
               Left            =   4500
               TabIndex        =   54
               Top             =   345
               Width           =   1245
               _ExtentX        =   2196
               _ExtentY        =   556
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
               Format          =   "dd/mm/yyyy"
               PromptChar      =   "_"
            End
            Begin VB.Label Label104 
               Caption         =   "Data Canc."
               Height          =   300
               Left            =   3540
               TabIndex        =   53
               Top             =   375
               Width           =   1170
            End
            Begin VB.Label Label103 
               Caption         =   "Protocolo Canc."
               Height          =   300
               Left            =   180
               TabIndex        =   51
               Top             =   390
               Width           =   1170
            End
         End
         Begin VB.TextBox txtVersaoayout 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "VersaoDoLayOut"
            Height          =   300
            Left            =   9000
            Locked          =   -1  'True
            TabIndex        =   45
            Top             =   2940
            Width           =   1260
         End
         Begin VB.PictureBox Picture1 
            Height          =   2145
            Left            =   9060
            Picture         =   "frmNotaFiscalEletronica.frx":277F
            ScaleHeight     =   2085
            ScaleWidth      =   1965
            TabIndex        =   30
            Top             =   150
            Width           =   2025
         End
         Begin MSDataListLib.DataCombo cbUF 
            DataField       =   "UFFatorGerador"
            Height          =   360
            Left            =   90
            TabIndex        =   28
            Top             =   4470
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.TextBox txtNaturezaOperacao 
            Appearance      =   0  'Flat
            DataField       =   "NaturezaOperacao"
            Height          =   315
            Left            =   90
            TabIndex        =   23
            Text            =   "VENDA DENTRO DO ESTADO"
            Top             =   3795
            Width           =   4920
         End
         Begin VB.TextBox txtNumero 
            Appearance      =   0  'Flat
            DataField       =   "NumeroNotaFiscal"
            Height          =   300
            Left            =   2820
            MaxLength       =   9
            TabIndex        =   19
            Top             =   540
            Width           =   1290
         End
         Begin VB.TextBox txtSerie 
            Appearance      =   0  'Flat
            DataField       =   "serie"
            Height          =   300
            Left            =   1530
            MaxLength       =   3
            TabIndex        =   18
            ToolTipText     =   "Normal 0-889  / Avulsa Fisco 890-899 / SCAN 900-999"
            Top             =   540
            Width           =   1260
         End
         Begin VB.TextBox txtModelo 
            Appearance      =   0  'Flat
            BackColor       =   &H00E0E0E0&
            DataField       =   "Modelo"
            Height          =   300
            Left            =   120
            Locked          =   -1  'True
            TabIndex        =   17
            Text            =   "55"
            Top             =   540
            Width           =   1350
         End
         Begin MSMask.MaskEdBox mskDataOperacao 
            DataField       =   "DataSaida"
            Height          =   315
            Left            =   4485
            TabIndex        =   16
            Top             =   1290
            Width           =   2265
            _ExtentX        =   3995
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Format          =   "dd/mm/yyyy hh:mm"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskEmissao 
            DataField       =   "Emissao"
            Height          =   300
            Left            =   5775
            TabIndex        =   25
            Top             =   540
            Width           =   2235
            _ExtentX        =   3942
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            Format          =   "dd/mm/yyyy hh:mm"
            PromptChar      =   "_"
         End
         Begin MSDataListLib.DataCombo cbMunicipio 
            DataField       =   "MunicipioFatorGerador"
            Height          =   360
            Left            =   765
            TabIndex        =   29
            Top             =   4470
            Width           =   4230
            _ExtentX        =   7461
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbTipoOperacao 
            DataField       =   "TipoOperacao"
            Height          =   360
            Left            =   90
            TabIndex        =   33
            Top             =   1260
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbFormaPagamento 
            DataField       =   "idPagamento"
            Height          =   360
            Left            =   90
            TabIndex        =   34
            Top             =   2085
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbTipoEmissao 
            DataField       =   "TipoEmissaoNFE"
            Height          =   360
            Left            =   4440
            TabIndex        =   35
            Top             =   2085
            Width           =   2730
            _ExtentX        =   4815
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbFinalidadeEmissao 
            DataField       =   "FinalidadeEmissao"
            Height          =   360
            Left            =   105
            TabIndex        =   36
            Top             =   2910
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbTipoImpressao 
            DataField       =   "TipoImpressoDanfe"
            Height          =   360
            Left            =   4455
            TabIndex        =   37
            Top             =   2910
            Width           =   2715
            _ExtentX        =   4789
            _ExtentY        =   635
            _Version        =   393216
            Appearance      =   0
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataListLib.DataCombo cbAmbiente 
            DataField       =   "TipoAmbiente"
            Height          =   360
            Left            =   9000
            TabIndex        =   43
            Top             =   2565
            Width           =   1980
            _ExtentX        =   3493
            _ExtentY        =   635
            _Version        =   393216
            Locked          =   -1  'True
            Appearance      =   0
            BackColor       =   14737632
            ListField       =   "Nome"
            BoundColumn     =   ""
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label58 
            Caption         =   "Nro Venda"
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
            Left            =   4185
            TabIndex        =   57
            Top             =   270
            Width           =   1305
         End
         Begin VB.Label Label71 
            Caption         =   "Ambiente/Versão NFe"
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
            Left            =   9000
            TabIndex        =   44
            Top             =   2310
            Width           =   2040
         End
         Begin VB.Label Label15 
            Caption         =   "Município"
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
            Left            =   750
            TabIndex        =   27
            Top             =   4200
            Width           =   960
         End
         Begin VB.Label Label14 
            Caption         =   "UF"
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
            Left            =   105
            TabIndex        =   26
            Top             =   4215
            Width           =   330
         End
         Begin VB.Label Label13 
            Caption         =   "Natureza de Operação"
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
            Left            =   105
            TabIndex        =   24
            Top             =   3495
            Width           =   4350
         End
         Begin VB.Label Label12 
            Caption         =   "Tipo Imp DANFE"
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
            Left            =   4455
            TabIndex        =   22
            Top             =   2625
            Width           =   2100
         End
         Begin VB.Label Label11 
            Caption         =   "Finalidade Emissão"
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
            Left            =   105
            TabIndex        =   21
            Top             =   2610
            Width           =   2100
         End
         Begin VB.Label Label10 
            Caption         =   "Tipo de Emissão"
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
            TabIndex        =   20
            Top             =   1785
            Width           =   2505
         End
         Begin VB.Label Label9 
            Caption         =   "Forma de Pagto"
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
            Left            =   105
            TabIndex        =   15
            Top             =   1815
            Width           =   1350
         End
         Begin VB.Label Label7 
            Caption         =   "Data/Hora Operação"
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
            Left            =   4515
            TabIndex        =   14
            Top             =   1020
            Width           =   2385
         End
         Begin VB.Label Label6 
            Caption         =   "Tipo Operação"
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
            Left            =   90
            TabIndex        =   13
            Top             =   945
            Width           =   1350
         End
         Begin VB.Label Label5 
            Caption         =   "Data Emissão"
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
            Left            =   5775
            TabIndex        =   12
            Top             =   300
            Width           =   1350
         End
         Begin VB.Label Label4 
            Caption         =   "Número"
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
            Left            =   2835
            TabIndex        =   11
            Top             =   285
            Width           =   825
         End
         Begin VB.Label Label3 
            Caption         =   "Série"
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
            Left            =   1515
            TabIndex        =   10
            Top             =   300
            Width           =   1185
         End
         Begin VB.Label Label2 
            Caption         =   "Modelo"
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
            Left            =   120
            TabIndex        =   9
            Top             =   315
            Width           =   825
         End
      End
      Begin TabDlg.SSTab TAB_TOTAIS 
         Height          =   5460
         Left            =   -74880
         TabIndex        =   156
         Top             =   420
         Width           =   10995
         _ExtentX        =   19394
         _ExtentY        =   9631
         _Version        =   393216
         Style           =   1
         Tabs            =   1
         TabsPerRow      =   1
         TabHeight       =   520
         TabCaption(0)   =   "ICMS"
         TabPicture(0)   =   "frmNotaFiscalEletronica.frx":FF61
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "FRAME_TOTAIS"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         Begin VB.Frame FRAME_TOTAIS 
            Enabled         =   0   'False
            Height          =   4470
            Left            =   180
            TabIndex        =   157
            Top             =   615
            Width           =   10575
            Begin MSMask.MaskEdBox msk_toticms_BCICMS 
               DataField       =   "vBC"
               Height          =   315
               Left            =   870
               TabIndex        =   158
               Top             =   675
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               ForeColor       =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_TotalICMS 
               DataField       =   "vICMS"
               Height          =   315
               Left            =   3135
               TabIndex        =   159
               Top             =   675
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_BCICMSST 
               DataField       =   "vBCST"
               Height          =   315
               Left            =   5460
               TabIndex        =   160
               Top             =   675
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_TOTICMSST 
               DataField       =   "vST"
               Height          =   315
               Left            =   8115
               TabIndex        =   161
               Top             =   675
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_TotalProdServ 
               DataField       =   "vProd"
               Height          =   315
               Left            =   870
               TabIndex        =   162
               Top             =   1620
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_Frete 
               DataField       =   "vFrete"
               Height          =   315
               Left            =   3135
               TabIndex        =   163
               Top             =   1620
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_Seguro 
               DataField       =   "vSeg"
               Height          =   315
               Left            =   5460
               TabIndex        =   164
               Top             =   1620
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_Desconto 
               DataField       =   "vDesc"
               Height          =   315
               Left            =   8115
               TabIndex        =   165
               Top             =   1620
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_II 
               DataField       =   "vII"
               Height          =   315
               Left            =   870
               TabIndex        =   166
               Top             =   2580
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_IPI 
               DataField       =   "vIPI"
               Height          =   315
               Left            =   3135
               TabIndex        =   167
               Top             =   2565
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_PIS 
               DataField       =   "vPIS"
               Height          =   315
               Left            =   5460
               TabIndex        =   168
               Top             =   2565
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_COFINS 
               DataField       =   "vCOFINS"
               Height          =   315
               Left            =   8145
               TabIndex        =   169
               Top             =   2580
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_OutrasDesp 
               DataField       =   "vOutro"
               Height          =   315
               Left            =   870
               TabIndex        =   170
               Top             =   3390
               Width           =   1440
               _ExtentX        =   2540
               _ExtentY        =   556
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Format          =   "R$#,##0.00;($#,##0.00)"
               PromptChar      =   "_"
            End
            Begin MSMask.MaskEdBox msk_toticms_TotalNFE 
               DataField       =   "vNF"
               Height          =   585
               Left            =   7935
               TabIndex        =   171
               Top             =   3495
               Width           =   1770
               _ExtentX        =   3122
               _ExtentY        =   1032
               _Version        =   393216
               Appearance      =   0
               BackColor       =   14737632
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
            Begin VB.Label Label72 
               Caption         =   "Base Calc ICMS"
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
               Left            =   855
               TabIndex        =   185
               Top             =   405
               Width           =   1425
            End
            Begin VB.Label Label73 
               Caption         =   "Total do ICMS"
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
               Left            =   3195
               TabIndex        =   184
               Top             =   405
               Width           =   1425
            End
            Begin VB.Label Label74 
               Caption         =   "Base Calc ICMS ST"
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
               Left            =   5340
               TabIndex        =   183
               Top             =   405
               Width           =   1920
            End
            Begin VB.Label Label75 
               Caption         =   "Total do ICMS ST"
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
               Left            =   8070
               TabIndex        =   182
               Top             =   405
               Width           =   1650
            End
            Begin VB.Label Label76 
               Caption         =   "Total de Prod/Serv"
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
               Left            =   765
               TabIndex        =   181
               Top             =   1350
               Width           =   1695
            End
            Begin VB.Label Label77 
               Caption         =   "Total do Frete"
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
               Left            =   3180
               TabIndex        =   180
               Top             =   1350
               Width           =   1425
            End
            Begin VB.Label Label78 
               Caption         =   "Total do Seguro"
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
               Left            =   5325
               TabIndex        =   179
               Top             =   1350
               Width           =   1920
            End
            Begin VB.Label Label79 
               Caption         =   "Total do Desconto"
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
               Left            =   8055
               TabIndex        =   178
               Top             =   1350
               Width           =   1650
            End
            Begin VB.Label Label80 
               Caption         =   "Total de II"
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
               Left            =   990
               TabIndex        =   177
               Top             =   2310
               Width           =   1695
            End
            Begin VB.Label Label81 
               Caption         =   "Total de IPI"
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
               Left            =   3270
               TabIndex        =   176
               Top             =   2295
               Width           =   1425
            End
            Begin VB.Label Label82 
               Caption         =   "Total do PIS"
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
               Left            =   5550
               TabIndex        =   175
               Top             =   2295
               Width           =   1425
            End
            Begin VB.Label Label83 
               Caption         =   "Total do COFINS"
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
               Left            =   8040
               TabIndex        =   174
               Top             =   2295
               Width           =   1650
            End
            Begin VB.Label Label84 
               Caption         =   "Total de Outras Desp"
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
               Left            =   660
               TabIndex        =   173
               Top             =   3135
               Width           =   2025
            End
            Begin VB.Label Label85 
               Caption         =   "Total da Nota Fiscal"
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
               Left            =   7935
               TabIndex        =   172
               Top             =   3225
               Width           =   1785
            End
         End
      End
      Begin VB.Label lblDEnegada 
         Alignment       =   2  'Center
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "NFe   D E N E G A D A  "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   435
         Left            =   135
         TabIndex        =   64
         Top             =   390
         Visible         =   0   'False
         Width           =   11040
      End
   End
   Begin VB.Frame Frame1 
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
      ForeColor       =   &H00000000&
      Height          =   660
      Left            =   0
      TabIndex        =   5
      Top             =   360
      Width           =   11490
      Begin VB.TextBox txtIndiceSequenciamento 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   4395
         TabIndex        =   59
         Top             =   225
         Width           =   615
      End
      Begin VB.OptionButton opUnificacao 
         Caption         =   "Unificação"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   1965
         TabIndex        =   2
         Top             =   255
         Width           =   1125
      End
      Begin VB.CommandButton cmdProcurarNota 
         Caption         =   "Listar NFE"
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
         Left            =   6180
         TabIndex        =   7
         Top             =   195
         Width           =   1410
      End
      Begin VB.OptionButton opSequencial 
         Caption         =   "Sequencial"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   810
         TabIndex        =   1
         Top             =   255
         Width           =   1260
      End
      Begin VB.OptionButton OpNota 
         Caption         =   "Nota"
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   105
         TabIndex        =   0
         Top             =   255
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.CommandButton cmdLocalizarNota 
         Caption         =   "&Procurar"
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
         Left            =   5070
         TabIndex        =   4
         Top             =   195
         Width           =   1035
      End
      Begin VB.TextBox txtCodigoNota 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   3090
         TabIndex        =   3
         Top             =   225
         Width           =   1215
      End
   End
   Begin VB.Label Label90 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "NOTA FISCAL ELETRÔNICA"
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
      Left            =   0
      TabIndex        =   62
      Top             =   0
      Width           =   10575
   End
   Begin VB.Label Label91 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PROTOCOLO"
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
      Left            =   6945
      TabIndex        =   46
      Top             =   1005
      Width           =   1290
   End
   Begin VB.Label Label24 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      Height          =   1065
      Left            =   15
      TabIndex        =   42
      Top             =   7590
      Width           =   11565
   End
   Begin VB.Label Label16 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CHAVE DE ACESSO"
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
      Left            =   0
      TabIndex        =   32
      Top             =   1020
      Width           =   1890
   End
End
Attribute VB_Name = "frmNotaFiscalEletronica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bPesquisaFeitoListagemNFE As Boolean
Public bDefazerRateio As Boolean
 Public bCarregandoItem As Boolean
Public nCodigoConsulta As Double
Private nIndiceSequenciamentoPadrao  As Double
Private bMeiaNota As Boolean
Private bRateioNota As Boolean
Private bMeiaNotaTeclasShiftAlt As Boolean
Private bMeiaNotaTeclasF1 As Boolean
Private bOutrasOP As Boolean
Public nPercQtMeiaNota As Currency
Public nPercPrecoMeiaNota As Currency
Public bTrxAberta As Boolean
Private rstNfe_IDE As New ADODB.Recordset
Private rstNfe_EMIT As New ADODB.Recordset
Private rstNfe_DEST As New ADODB.Recordset
Private rstNfe_Prod As New ADODB.Recordset
Private rstNfe_Totais As New ADODB.Recordset
Private rstNfe_Transp As New ADODB.Recordset
Private rstNfe_Vol As New ADODB.Recordset
Private rstNfe_Cancelamento As New ADODB.Recordset
Private bFormActive As Boolean
Public nCodigoNotaConsulta As Double
Public dDaoNFE As New DAO_DinnamuS.conexao


 

Private Sub cbDEST_Municipio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    cbDEST_TipoId.SetFocus
End If
End Sub

Private Sub cbDEST_Pais_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cbDEST_TipoId_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cbDEST_UF_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cbDEST_UF_LostFocus()
On Error GoTo sdjsk

If Len(Trim(cbDEST_UF)) > 0 Then
    Dim cBoundText As String
    cBoundText = cbDEST_Municipio.BoundText

    Set cbDEST_Municipio.RowSource = CarregarMunicipios(cbDEST_UF)
    cbDEST_Municipio.ListField = "municipio"
    cbDEST_Municipio.BoundColumn = "codigo"
    
    If Len(Trim(cBoundText)) > 0 Then
        cbDEST_Municipio.BoundText = cBoundText
    End If
    
End If

Exit Sub
sdjsk:
MsgBox Err.Description & " - cbDEST_UF_LostFocus"
End Sub

Private Sub cbModalidadeFrete_Change()
On Error GoTo sdkjsdk

If cbModalidadeFrete.BoundText = "9" Then
   FRAME_TRANSPORTADORA.Enabled = False
   FRAME_VOLUMES.Enabled = False
   lblTrans.Enabled = False
   cbTransp.Enabled = False
   cmdCadTransp.Enabled = False
   cbTransp.BoundText = 0
   If rstNfe_Transp.State > 0 Then
      rstNfe_Transp.Fields("CodigoTransp").Value = 0
   End If
Else
   FRAME_TRANSPORTADORA.Enabled = True
   FRAME_VOLUMES.Enabled = True
   lblTrans.Enabled = True
   cbTransp.Enabled = True
   cmdCadTransp.Enabled = True
   AtualizarCbTransp
End If

Exit Sub
sdkjsdk:
MsgBox Err.Description & " - cbModalidadeFrete_Change"

End Sub
Function AtualizarCbTransp()
On Error GoTo sdkjsdk

Set cbTransp.RowSource = getDaoNFE.GerarResultSet("select codigo,nome from fornecedores where transportadora=1 and loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " order by nome ")

Exit Function
sdkjsdk:
MsgBox Err.Description & " -AtualizarCbTransp"


End Function
Private Sub cbRegimeTributario_LostFocus()
On Error GoTo sdjsk

If IsNumeric(cbRegimeTributario.BoundText) Then
    CarragarCB_SituacaoTributariaItem cbRegimeTributario.BoundText, True
Else
    cbSituacaoTributaria.BoundText = ""
End If


Exit Sub
sdjsk:
MsgBox Err.Description & " - cbRegimeTributario_LostFocus"

End Sub

Private Sub cbSituacaoTribCOFINS_Change()
If cbSituacaoTribCOFINS.BoundText = "7" Or cbSituacaoTribCOFINS.BoundText = "8" Or cbSituacaoTribCOFINS.BoundText = "9" Then
   bloqLiberarCamposCofins False
Else
    bloqLiberarCamposCofins True
End If
End Sub

Private Sub cbSituacaoTribIPI_Change()
If cbSituacaoTribIPI.BoundText = "50" Then
   bloqLiberarCamposIPI True
Else
    bloqLiberarCamposIPI False
End If
End Sub

Private Sub cbSituacaoTribPIS_Change()
If cbSituacaoTribPIS.BoundText = "7" Or cbSituacaoTribPIS.BoundText = "8" Or cbSituacaoTribPIS.BoundText = "9" Then
   bloqLiberarCamposPIS False
Else
    bloqLiberarCamposPIS True
End If
End Sub

Private Sub cbSituacaoTributaria_Change()
On Error GoTo sdkjsk

If cbSituacaoTributaria.BoundText = "10" Or cbSituacaoTributaria.BoundText = "30" Or cbSituacaoTributaria.BoundText = "900" Then
   bloqLiberarCamposICMSSUbst True
Else
   bloqLiberarCamposICMSSUbst False
End If

If cbSituacaoTributaria.BoundText = "00" Or cbSituacaoTributaria.BoundText = "10" Or cbSituacaoTributaria.BoundText = "20" Or cbSituacaoTributaria.BoundText = "900" Then
    bloqLiberarCamposICMS True
Else
    bloqLiberarCamposICMS False
End If
'rstNfe_Prod.UpdateBatch adAffectAll

Exit Sub
sdkjsk:
MsgBox Err.Description & " - cbSituacaoTributaria_Change"

End Sub
Sub bloqLiberarCamposIPI(status As Boolean, Optional bManterValoresCampos As Boolean)

If bCarregandoItem Then Exit Sub

mskValorIPI.Enabled = status
mskAliquota_IPI.Enabled = status
mskValorIPI.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
mskAliquota_IPI.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
If Not mskAliquota_IPI.Enabled And Not bManterValoresCampos Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    If rstTmp.AbsolutePosition > 0 Then
       rstTmp.Fields("AliquotaIPI").Value = 0
       rstTmp.Fields("ValorIPI").Value = 0
        
       rstTmp.UpdateBatch adAffectAll
    End If
    'msk00_ValorICM = "0.00"
    'msk00_BasCalc = "0.00"
    'msk00_AliquotaICM = "0.00"
 End If

End Sub
Sub bloqLiberarCamposPIS(status As Boolean, Optional bManterValoresCampos As Boolean)

If bCarregandoItem Then Exit Sub

mskAliquota_PIS.Enabled = status
mskValorPIS.Enabled = status

mskValorPIS.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
mskAliquota_PIS.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)

If Not mskAliquota_PIS.Enabled And Not bManterValoresCampos Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    If rstTmp.AbsolutePosition > 0 Then
       rstTmp.Fields("pis_aliquota").Value = 0
       rstTmp.Fields("ValorPis").Value = 0
        
       rstTmp.UpdateBatch adAffectAll
    End If
    'msk00_ValorICM = "0.00"
    'msk00_BasCalc = "0.00"
    'msk00_AliquotaICM = "0.00"
 End If

End Sub

Sub bloqLiberarCamposCofins(status As Boolean, Optional bManterValoresCampos As Boolean)

If bCarregandoItem Then Exit Sub

mskAliquota_COFINS.Enabled = status
mskValorCOFINS.Enabled = status

mskAliquota_COFINS.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
mskValorCOFINS.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)

If Not mskValorCOFINS.Enabled And Not bManterValoresCampos Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    If rstTmp.AbsolutePosition > 0 Then
       rstTmp.Fields("ValorCofins").Value = 0
       rstTmp.Fields("cofins_aliquota").Value = 0
        
       rstTmp.UpdateBatch adAffectAll
    End If
    'msk00_ValorICM = "0.00"
    'msk00_BasCalc = "0.00"
    'msk00_AliquotaICM = "0.00"
 End If

End Sub


Sub bloqLiberarCamposICMS(status As Boolean, Optional bManterValoresCampos As Boolean)

If bCarregandoItem Then Exit Sub

msk00_BasCalc.Enabled = status
msk00_AliquotaICM.Enabled = status
msk00_ValorICM.Enabled = status
mskPerc_margem_valor_adic_st.Enabled = status
msk00_BasCalc.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
msk00_AliquotaICM.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
msk00_ValorICM.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
mskPerc_margem_valor_adic_st.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
If Not msk00_ValorICM.Enabled And Not bManterValoresCampos Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    If rstTmp.AbsolutePosition > 0 Then
       rstTmp.Fields("BaseCalcICMS").Value = 0
       rstTmp.Fields("AliqoutaICMS").Value = 0
       rstTmp.Fields("ValorICMS").Value = 0
       rstTmp.UpdateBatch adAffectAll
    End If
    'msk00_ValorICM = "0.00"
    'msk00_BasCalc = "0.00"
    'msk00_AliquotaICM = "0.00"
 End If
    

End Sub



Sub bloqLiberarCamposICMSSUbst(status As Boolean, Optional bManterValoresCampos As Boolean)

If bCarregandoItem Then Exit Sub

mskICMSSubst.Enabled = status
mskICMSSUBTPerc.Enabled = status
mskBaseCalcICMSSubst.Enabled = status
mskModalidadetBaseCalc_ST.Enabled = status

mskICMSSubst.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
mskICMSSUBTPerc.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
mskBaseCalcICMSSubst.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)
mskModalidadetBaseCalc_ST.BackColor = IIf(status, &HFFFFFF, &HE0E0E0)

cmdCalcularICMSST.Enabled = status
If Not mskICMSSubst.Enabled And Not bManterValoresCampos Then
 Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    If rstTmp.AbsolutePosition > 0 Then
       rstTmp.Fields("perc_margem_valor_adic_st").Value = 0
       rstTmp.Fields("BaseCalcICMS_ST").Value = 0
       rstTmp.Fields("AliquotaICMS_st").Value = 0
       rstTmp.Fields("ValorICMS_ST").Value = 0
       rstTmp.UpdateBatch adAffectCurrent
    End If
    'mskICMSSubst = "0.00"
    'mskICMSSUBTPerc = "0.00"
    'mskBaseCalcICMSSubst = "0.00"
End If

End Sub
Function InicializarUI_ModalidadeDeterBC(cNomeControle As String) As Boolean
On Error GoTo skdjskj

Dim cbTmp As DataCombo
'cb00_ModalidadeDeterBC
Set cbTmp = Me.Controls(cNomeControle)

CarregarDataCombo _
cbTmp, _
getDaoNFE.GerarResultSet("select * from NFE_ModalidadeDetermBCICMS"), _
"nome", _
"codigo", _
"", False

InicializarUI_ModalidadeDeterBC = True

Exit Function
skdjskj:
MsgBox Err.Description & " - InicializarUI_ModalidadeDeterBC"

End Function
Function OcultarExibirTABImposto(bVisivel As Boolean) As Boolean
On Error GoTo sdkjsk

For i = 0 To tabImposto.Tabs - 1
   tabImposto.TabVisible(i) = bVisivel
Next

OcultarExibirTABImposto = True

Exit Function
sdkjsk:
MsgBox Err.Description & " - OcultarExibirTABImposto"

End Function

Private Sub cbUF_LostFocus()
On Error GoTo skdjskj

If Len(Trim(cbUF)) > 0 Then
    If Not CarregarDadosMunicipio(CarregarMunicipios(cbUF)) Then
        MsgBox "Não foi possível carregar os municípios", vbExclamation
    End If
End If

Exit Sub
skdjskj:
MsgBox Err.Description & " - cbUF_LostFocus"
End Sub

Private Sub cmdAssinar_Click()
On Error GoTo skdjskj




Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub chkDEST_IsentoICMS_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub cmdCadTransp_Click()
bFormActive = True
Transportadoras.Show 1
AtualizarCbTransp
End Sub

Private Sub cmdCalcularICMSST_Click()
mskBaseCalcICMSSubst = ICMSST_CalcularBC
mskICMSSubst = ICMSST_CalcularICMSST
End Sub

Public Sub cmdCAncelar_Click()
On Error GoTo skdjskj

If bTrxAberta Then
  getDaoNFE.DefazerTransacao
End If

bTrxAberta = False

LimparCampos
 

BloqDesboq_Campos False



txtCodigoNota.SetFocus


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Private Sub LimparCampos()
On Error GoTo skdjskj


LimparCampos_UI Me, "FRAME_IDE"

LimparCampos_UI Me, "FRAME_EMIT"

LimparCampos_UI Me, "FRAME_VOLUMES"

LimparCampos_UI Me, "FRAME_INFOADIC"
bPesquisaFeitoListagemNFE = False
cbUFEmbarque.BoundText = ""
txtLocalEmbarque = ""
lblDEnegada.Visible = False
LimparCampos_UI Me, "FRAME_CANCELAMENTO"


txtChaveDeAcesso = ""
txtCodigoNota = ""
txtProtocolo = ""

Set dbgItens.DataSource = Nothing

SSTab1.Tab = 0

Exit Sub
skdjskj:
MsgBox Err.Description & " - LimparCampos"

End Sub

Private Sub cmdCancelarItem_Click()
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource
If rstTmp.AbsolutePosition > 0 Then
     
End If
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdCancelarNota_Click()
On Error GoTo sdkjsk

If rstNfe_IDE.AbsolutePosition > 0 Then
    Dim rstDadosNFe As New ADODB.Recordset
    Set rstDadosNFe = NFE_ConsultarDadosNFE(rstNfe_IDE.Fields("CodigoNFE").Value)
    With rstDadosNFe
        If .AbsolutePosition > 0 Then
            If Not IsNull(rstDadosNFe.Fields("signaturevalue").Value) Then
                 MsgBox "A nota fiscal DENEGADA não pode ser excluida", vbExclamation
                 Exit Sub
            End If
   
            If Len(Trim(TratarNulo(.Fields("Protocolo").Value, ""))) > 0 Then
                MsgBox "Esta nota fiscal já possui protocolo de recebimento pela Sefaz", vbExclamation
            Else
                If MsgBox("Confirma a exclusão da NFE ?", vbQuestion + vbYesNo) = vbYes Then
                    If NFE_ExcluirNFE(rstNfe_IDE.Fields("CodigoNFE").Value, rstNfe_IDE.Fields("NumeroNotaSistema").Value) Then
                        bTrxAberta = False
                        cmdCAncelar_Click
                        MsgBox "Nota fiscal cancelada com sucesso", vbInformation
                    Else
                        MsgBox "A nota fiscal não pode ser excluida", vbExclamation
                    End If
                End If
            End If
        End If
    End With
    
End If

Exit Sub
sdkjsk:
MsgBox Err.Description & " -  cmdCancelarNota_Click"
End Sub

Private Sub cmdCancelarNotaEnviada_Click()
On Error GoTo skdjskjd

If MsgBox("Confirma o cancelamento da nota fiscal eletrônica junto a SEFAZ ?", vbQuestion + vbYesNo) = vbYes Then
    Dim cMotivo As String
    Dim cLocal As String
    Dim cChaveDeAcesso As String
    Dim cNomeArquivo As String
    
    cMotivo = InputBox("Digite o motivo do Cancelamento(15-255)", "Motivo do Cancelamento")
    If Len(Trim(cMotivo)) < 15 Then
        MsgBox "O motivo do cancelamento precisa ter entre 15-255 caracteres", vbExclamation, "Cancelamento negado"
        Exit Sub
    End If
    cLocal = CurDir & "\iNFE\temp"
    
    If NFE_Cancelar(rstNfe_IDE.Fields("CodigoNFe").Value, cMotivo, cLocal, Replace(UCase(txtChaveDeAcesso), "NFE", ""), cbAmbiente.BoundText, txtVersaoayout) Then
'       getDaoNFE.GravarTransacao
       ProcessarEstoqueFilial rstNfe_IDE.Fields("CodigoNFe").Value, Form1.lojaAtual.Recordset.Fields("codigo").Value, 11
       MsgBox "Nota fiscal eletrônica CANCELADA COM SUCESSO", vbInformation
    Else
       MsgBox "Não foi possível cancelar Nota fiscal eletrônica", vbExclamation
    End If
    bTrxAberta = False
    cmdCAncelar_Click
    
End If



Exit Sub
skdjskjd:
MsgBox Err.Description & " - cmdCancelarNotaEnviada_Click"
Resume Next
End Sub

Private Sub cmdCCe_Click()
On Error GoTo DJSKDJS

frmNotaFiscalEletronica_CCe.cChaveAcesso = Replace(UCase(txtChaveDeAcesso), "NFE", "")
frmNotaFiscalEletronica_CCe.cnf = txtNumero
frmNotaFiscalEletronica_CCe.nCodigoNFeCCe = rstNfe_IDE.Fields("codigonfe").Value
frmNotaFiscalEletronica_CCe.cCliente = txtDEST_Nome
frmNotaFiscalEletronica_CCe.versao_layout = txtVersaoayout
Me.Hide
'getDaoNFE.DefazerTransacao
frmNotaFiscalEletronica_CCe.Show
'Me.Show 1

Exit Sub
DJSKDJS:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdConsultarOrc_Click()
On Error GoTo skdskjdk

Orcamento.bAnulaVerificacaoDeNotaConcorrente = True
Orcamento.nCodigoOrcamentoConsultar = CDbl(txtNumeroNotaSistema)
Orcamento.Show 1


Exit Sub
skdskjdk:
MsgBox Err.Description
End Sub

Private Sub cmdDocFiscalRef_Click()
    'frmNotaFiscalEletronica_DosFiscalRef
    If rstNfe_IDE.AbsolutePosition > 0 Then
        frmNotaFiscalEletronica_DosFiscalRef.CodigoNFE = rstNfe_IDE.Fields("codigonfe").Value
        frmNotaFiscalEletronica_DosFiscalRef.Show 1
    End If
End Sub

Private Sub cmdExcluirVol_Click()
On Error GoTo sdkjskdj

If rstNfe_Vol.AbsolutePosition > 0 Then
    If MsgBox("Confirma a exclusão do volume ?", vbQuestion + vbYesNo) = vbYes Then
       rstNfe_Vol.Delete
       rstNfe_Vol.MoveNext
       Set dbgVolumes.DataSource = rstNfe_Vol
    End If
End If

Exit Sub
sdkjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()

    Unload Me
End Sub

Private Sub cmdGerarNFE_Click()
On Error GoTo skdjskdj
If Len(Trim(txtChaveDeAcesso)) = 0 Then
    MsgBox "Nota fiscal ainda não possui uma chave de acesso. Grave a nfe antes de enviar", vbExclamation
    Exit Sub
End If

If Len(Trim(txtProtocolo)) > 0 Then
    MsgBox "Nota fiscal eletrônica ja possui um protocolo de recebimento da SEFAZ", vbExclamation
    Exit Sub
End If

If Not IsNull(rstNfe_IDE.Fields("signaturevalue").Value) Then
     MsgBox "A nota fiscal DENEGADA não pode ser enviada para sefaz", vbExclamation
     Exit Sub
End If

If MsgBox("Confirma a geração da Nota fiscal Eletronica ?", vbQuestion + vbYesNo) = vbYes Then
    Dim cLocal As String
    Dim cProtocolo As String
    cLocal = CurDir & "\iNFE\temp"
    Dim cNomeArquivo As String
    cNomeArquivo = nfeDinnamus.GerarArquivoXML_NotaFiscal(rstNfe_IDE.Fields("CODIGONFE").Value, cLocal, Replace(txtChaveDeAcesso, "NFe", ""))
   
    If Len(Trim(cNomeArquivo)) > 0 Then
      If NFE_Enviar(rstNfe_IDE.Fields("CODIGONFE").Value, cNomeArquivo, 1, cbAmbiente.BoundText, cProtocolo, Trim(txtVersaoayout)) Then
         txtProtocolo = cProtocolo
         
          NFE_GravarXML getDaoNFE, rstNfe_IDE.Fields("codigonfe").Value, CurDir & "\iNFE\XmlTransmitidos\" & Dir(cNomeArquivo)
          
         'If MsgBox("Nota fiscal enviada com sucesso. Deseja emitir o DANFE", vbQuestion + vbYesNo) = vbYes Then
         '     NFE_ImprimirDanfe cLocal & "\iNfe\XmlAssinado\" & cNomeArquivo
         'End If
      Else
          MsgBox "Não foi possível enviar a NFE", vbExclamation
      End If
    Else
      MsgBox "Não foi possível gerar a NFE", vbExclamation
    End If
End If


Exit Sub
skdjskdj:
MsgBox Err.Description & " - cmdGerarNFE_Click"
End Sub

Private Function validarClienteAvulso() As Boolean
On Error GoTo dsfjdkjf
Dim rstDadosCliente  As ADODB.Recordset

Set rstDadosCliente = getDaoNFE.GerarResultSet("select clientes.*  from dadosorc inner join clientes on clientes.codigo=dadosorc.codcliente where dadosorc.codigo=" & rstNfe_IDE.Fields("NumeroNotaSistema").Value)

If rstDadosCliente.RecordCount = 0 Then
  If Not "CPF CNPJ PASS" Like "*" & UCase(Trim(cbDEST_TipoId)) & "*" Then
     MsgBox "Tipo de documento inválido", "Dados do destinatário inválido"
     Exit Function
  End If
  
  If Len(Trim(mskDEST_CPFCNPJ)) = 0 Then
     MsgBox "Não foi informado uma identificação válida para o destinatário", vbInformation, "Dados do destinatário inválido"
     Exit Function
  End If
  
  If UCase(Trim(cbDEST_TipoId)) = "CPF" Then
     If Not CPF_Validar(DeixarSomenteNumero(mskDEST_CPFCNPJ)) Then
        MsgBox "CPF do destinatário inválido", vbInformation, "Dados do destinatário inválido"
        Exit Function
     End If
  ElseIf UCase(Trim(cbDEST_TipoId)) = "CNPJ" Then
     If Not CNPJ_Validar(DeixarSomenteNumero(mskDEST_CPFCNPJ)) Then
        MsgBox "CNPJ do destinatário inválido", vbInformation, "Dados do destinatário inválido"
        Exit Function
     End If
  End If
  
  If UCase(Trim(cbDEST_TipoId)) = "CNPJ" And chkDEST_IsentoICMS.Value = 0 Then
     If Len(Trim(txtDEST_IE)) = 0 Then
        MsgBox "Inscrição estadual do destinatário inválido", vbInformation, "Dados do destinatário inválido"
        Exit Function
     End If
  End If
  
  If Len(Trim(txtDEST_Nome)) = 0 Then
     MsgBox "Nome/Razão do destinatário inválido", vbInformation, "Dados do destinatário inválido"
      Exit Function
  End If
  
  If Len(Trim(txtDEST_Endereco)) = 0 Then
     MsgBox "Endereço do destinatário inválido", vbInformation, "Dados do destinatário inválido"
      Exit Function
  End If
  
   If Len(Trim(txtDEST_Num)) = 0 Then
     MsgBox "Número do Endereço do destinatário inválido", vbInformation, "Dados do destinatário inválido"
      Exit Function
   End If
   
   If Len(Trim(txtDEST_Bairro)) = 0 Then
      MsgBox "Bairro do destinatário inválido", vbInformation, "Dados do destinatário inválido"
      Exit Function
   End If
   
    If Len(Trim(cbDEST_Pais)) = 0 Then
      MsgBox "Pais do destinatário inválido", vbInformation, "Dados do destinatário inválido"
      Exit Function
   End If
   
   If Len(Trim(cbDEST_UF)) = 0 Then
      MsgBox "UF do destinatário inválido", vbInformation, "Dados do destinatário inválido"
      Exit Function
   End If
   
   If Len(Trim(cbDEST_Municipio)) = 0 Then
      MsgBox "UF do destinatário inválido", vbInformation, "Dados do destinatário inválido"
      Exit Function
   End If
  
   validarClienteAvulso = True

Else
    validarClienteAvulso = True
End If


Exit Function
dsfjdkjf:
MsgBox Err.Description

End Function

Private Sub cmdGerarXML_Click()
On Error GoTo kjskdjsk

If Len(Trim(txtChaveDeAcesso)) = 0 Then
    MsgBox "Nota fiscal ainda não possui uma chave de acesso. Grave a nfe antes de enviar", vbExclamation
    Exit Sub
End If

If Not IsNull(rstNfe_IDE.Fields("signaturevalue").Value) Then
     MsgBox "Não é possivel realizar a prévia de nota fiscal DENEGADA", vbExclamation
     Exit Sub
End If

Dim cret As String

cret = InputBox("(1)-Visualizar (2)-Gerar PDF :", "Gerar prévia NFE")
cret = Trim(cret)

If cret = "1" Or cret = "2" Then
'If MsgBox("Confirma a geração da prévia da Nota fiscal Eletronica ?", vbQuestion + vbYesNo) = vbYes Then
    Dim cLocal As String
    Dim cProtocolo As String
    cLocal = CurDir & "\iNFE\temp"
    Dim cNomeArquivo As String
    cNomeArquivo = nfeDinnamus.GerarArquivoXML_NotaFiscal(rstNfe_IDE.Fields("CODIGONFE").Value, cLocal, Replace(txtChaveDeAcesso, "NFe", ""))
   
    If Len(Trim(cNomeArquivo)) > 0 Then
      
        Dim cArquivo As String
        
        Dim nome As String
        nome = UCase(Replace(txtChaveDeAcesso, "NFe", "") & "-nfe.xml")
       
        cArquivo = CurDir & "\infe\temp\" & nome
         
        If UCase(Dir(cArquivo, vbArchive)) = nome Then
            NFE_AtualizarProtocolo ""
        End If
        
        If cret = "1" Then
             NFE_ImprimirDanfe cArquivo, ""
        Else
           Dim cCaminho As String

           cCaminho = BuscaDiretorioCPU(Me.hWnd, "INFORME O LOCAL PARA SALVAR O PDV")

           If Len(Trim(cCaminho)) = 0 Then Exit Sub
        
           
           NFe_PegarPDF cArquivo, "", cCaminho
                     
           
           cNomeArquivoPDF = cCaminho & "\" & DeixarSomenteNumero(Dir(cArquivo)) & ".pdf"
           
           If Len(Trim(Dir(cNomeArquivoPDF, vbArchive))) > 0 Then
              MsgBox "ARQUIVO PDF GERADO COM SUCESSO !!!!" & vbCrLf & vbCrLf & cNomeArquivoPDF, vbInformation
           End If
        End If
        
    End If
'Else
'    MsgBox "A Nota fiscal ainda não foi enviada", vbExclamation
End If
Exit Sub
kjskdjsk:
MsgBox Err.Description & " - cmdGravar_Click"

End Sub

Private Sub cmdGravar_Click()
On Error GoTo kjskdjsk

If MsgBox("Deseja gravar os dados da NFE ?", vbQuestion + vbYesNo) = vbYes Then

    If Not IsNull(rstNfe_IDE.Fields("signaturevalue").Value) Then
     MsgBox "A nota fiscal DENEGADA não pode ser gravada", vbExclamation
     Exit Sub
End If

    If Not validarClienteAvulso Then Exit Sub

    If Len(Trim(txtNumero)) = 0 Or Trim(txtNumero) = "0" Then
        Dim clDadosNFEPadrao As New Collection
        Dim ntipotrx As Integer
        
        AtualizarCampos_Acao
        
        ntipotrx = getDaoNFE.GetObjetoConexao.IsolationLevel
        getDaoNFE.GravarTransacao
        
        Set clDadosNFEPadrao = DadosPadrao_NFE(Form1.lojaAtual.Recordset!Codigo, rstNfe_IDE.Fields("codigonfe").Value)
        
        getDaoNFE.IniciarTransaction
        getDaoNFE.GetObjetoConexao.IsolationLevel = ntipotrx
        
        Set rstNfe_IDE = getDaoNFE.Gerar_ResultSet_Editaval("select * from Nfe_ide where codigonfe=" & rstNfe_IDE.Fields("codigonfe").Value, adOpenStatic, adLockBatchOptimistic)

        
        If clDadosNFEPadrao.Count = 0 Then Exit Sub
        rstNfe_IDE.Fields("NumeroNotaFiscal").Value = clDadosNFEPadrao("NumeroNotaFiscal")
        txtNumero = clDadosNFEPadrao("NumeroNotaFiscal")
    End If
    If AtualizarCampos_Acao() Then
    
    
    
        Dim nCodigoNota As Double
        Dim nCodigoNotaSalvar As Double
        If opSequencial.Value Then
            nCodigoNota = NFe_RetornarCodigo(txtCodigoNota, txtIndiceSequenciamento, Form1.lojaAtual.Recordset!Codigo)
        ElseIf opUnificacao.Value Then
            nCodigoNota = NFe_Unificacao_PegarNota(txtCodigoNota)
            rstNfe_IDE.Fields("tiponfe").Value = "U"
        Else
           nCodigoNota = txtCodigoNota
        End If
        
        If nCodigoNota <= 0 Then
            MsgBox "Não foi identificado o número da nota do sistema", vbExclamation
            Exit Sub
        End If
        
        nCodigoNotaSalvar = nCodigoNota
        
        rstNfe_IDE.Fields("NumeroNotaSistema").Value = nCodigoNota
        
        If Len(Trim(cbUFEmbarque)) > 0 Then
           If IIf(IsNull(rstNfe_IDE.Fields("infcpl").Value), "", rstNfe_IDE.Fields("infcpl").Value) Like "*{EXPORTACAO}*" Then
              Dim nPosInicioTag As Double
              Dim nPosTerminoTag As Double
              Dim cTextoAntesTag As String
              Dim cTextoDepoisTag As String
              
              nPosInicioTag = InStr(rstNfe_IDE.Fields("infcpl").Value, "{EXPORTACAO}")
              nPosTerminoTag = InStr(rstNfe_IDE.Fields("infcpl").Value, "{/EXPORTACAO}")
              
              cTextoAntesTag = Mid(rstNfe_IDE.Fields("infcpl").Value, 1, nPosInicioTag - 1)
              
              cTextoDepoisTag = Mid(rstNfe_IDE.Fields("infcpl").Value, nPosTerminoTag + Len("{/EXPORTAÇÃO}"))
              
              rstNfe_IDE.Fields("infcpl").Value = cTextoAntesTag & "" & cTextoDepoisTag
           End If
           rstNfe_IDE.Fields("infcpl").Value = IIf(IsNull(rstNfe_IDE.Fields("infcpl").Value), "", rstNfe_IDE.Fields("infcpl").Value) & "{EXPORTACAO} UF EMBARQ:(" & cbUFEmbarque & ") LOCAL EMBARQ:(" & txtLocalEmbarque & ") {/EXPORTACAO}"
           
        End If

        
        If NFe_GravarDados_Acao(rstNfe_IDE, rstNfe_EMIT, rstNfe_DEST, rstNfe_Prod, rstNfe_Transp) Then
             If Len(Trim(txtChaveDeAcesso)) = 0 Then
                Dim cChaveDeAcesso As String
                cChaveDeAcesso = NFe_GravarChaveDeAcesso(rstNfe_IDE.Fields("codigonfe").Value, nCodigoNotaSalvar)
                If Len(Trim(cChaveDeAcesso)) = 0 Then
                   MsgBox "Não foi possível gerar a chave de acesso. Procedimento Cancelado", vbExclamation
                   Exit Sub
                Else
                    txtChaveDeAcesso = cChaveDeAcesso
                End If
             End If
            
             SSTab1.Tab = 0
             MsgBox "Nota fiscal eletrônica gravada com sucesso", vbInformation
             AtualizarCampos_Acao
             bTrxAberta = False
             BloqDesboq_Campos False
             cmdGerarNFE.Enabled = True
        Else
            MsgBox "Não foi possível gravar a nota fiscal eletrônica", vbExclamation
        End If
    Else
        MsgBox "Não foi possível gravar a nota fiscal eletrônica", vbExclamation
    End If
    bMeiaNota = False
    bRateioNota = False
    bDefazerRateio = False
End If

Exit Sub
kjskdjsk:
MsgBox Err.Description & " - cmdGravar_Click"

End Sub
Function AtualizarCampos_Acao() As Boolean
On Error GoTo sdjskj
   
    If AtualizarCampos(Me, rstNfe_IDE, "FRAME_IDE") Then
       If AtualizarCampos(Me, rstNfe_EMIT, "FRAME_EMIT") Then
           If AtualizarCampos(Me, rstNfe_DEST, "FRAME_DEST") Then
              If AtualizarCampos(Me, rstNfe_Transp, "FRAME_TRANSP") Then
                 If AtualizarCampos(Me, rstNfe_Vol, "FRAME_VOLUMES") Then
                        If AtualizarCampos(Me, rstNfe_IDE, "FRAME_INFOADIC") Then
                             If AtualizarCampos(Me, rstNfe_IDE, "FRAME_COM_EXT") Then
                        AtualizarCampos_Acao = True
                            End If
                    End If
                  End If
               End If
           End If
       End If
    End If
    
Exit Function
sdjskj:
MsgBox Err.Description & " - AtualizarCampos_Acao"
End Function

Private Sub cmdImprimirDanfe_Click()
On Error GoTo skdjskj

If Len(Trim(txtChaveDeAcesso)) > 0 Then
    If Not IsNull(rstNfe_IDE.Fields("signaturevalue").Value) Then
     MsgBox "Não é possível visualizar danfe de nota fiscal DENEGADA", vbExclamation
     Exit Sub
    End If
    
    Dim cArquivo As String
    
    Dim nome As String
    nome = UCase(Replace(txtChaveDeAcesso, "NFe", "") & "-nfe.xml")
    If Len(Trim(txtProtocolo)) > 0 Then
        cArquivo = CurDir & "\infe\XmlTransmitidos\" & nome
    Else
         cArquivo = CurDir & "\infe\temp\" & nome
    End If
    If UCase(Dir(cArquivo, vbArchive)) = nome Then
    
        NFE_AtualizarProtocolo txtProtocolo
    
        NFE_ImprimirDanfe cArquivo, txtProtocolo
    
    End If
Else
    MsgBox "A Nota fiscal ainda não foi enviada", vbExclamation
End If


Exit Sub
skdjskj:
MsgBox Err.Description & " - cmdImprimirDanfe_Click"
End Sub

Private Sub cmdIncluirVol_Click()
On Error GoTo FKJDFKDJ

If Len(Trim(txtEspecie)) = 0 Then
   MsgBox "Informe a especie do volume", vbExclamation
   Exit Sub
End If


If Len(Trim(txtPesoLiq)) = 0 Then
   MsgBox "Informe o peso líquido", vbExclamation
   Exit Sub
End If


If Len(Trim(txtPesoBruto)) = 0 Then
   MsgBox "Informe o peso bruto", vbExclamation
   Exit Sub
End If

With rstNfe_Vol
     .AddNew
     !CodigoNFe_Vol = GerarNovoCodigoTabela(rstNfe_Vol.ActiveConnection, "NFe_Vol")
     !CodigoNFE = rstNfe_IDE.Fields("codigonfe").Value
     !Quantidade = txtQtVol
     !especie = txtEspecie
     !Marca = txtMarca
     !numeracao = txtNumeracao
     !pesoliq = txtPesoLiq
     !pesobruto = txtPesoBruto
     .UpdateBatch adAffectAllChapters
     
End With

txtQtVol = ""
txtEspecie = ""
txtMarca = ""
txtNumeracao = ""
txtPesoLiq = ""
txtPesoBruto = ""
Set dbgVolumes.DataSource = rstNfe_Vol




Exit Sub
FKJDFKDJ:
MsgBox Err.Description & " - cmdIncluirVol_Click"
Resume Next
End Sub

Private Sub cmdListaDeObs_Click()
'Set frmNFeObs.dDaoObs = dDaoNFE
frmNFeObs.Show 1
End Sub
Function NFe_RetornarCodigo(nSequencial As Double, nIndice As Double, nLoja As Integer) As Double
On Error GoTo kfjdskdsk
    
Dim rstTmp As New ADODB.Recordset
Set rstTmp = getDaoNFE.GerarResultSet("SELECT codigo FROM DADOSORC WHERE codigocotacao=" & nSequencial & " and codigoorcamento=" & nIndice & " AND (ISNULL(RECEBIDO,'') in ('S','O') OR ISNULL(RECEBIDO,'')='G') and loja=" & nLoja)
If rstTmp.RecordCount > 0 Then
   If rstTmp.RecordCount > 1 Then
      rstTmp.MoveLast
   End If
   NFe_RetornarCodigo = rstTmp.Fields("codigo").Value
End If

    
Exit Function
kfjdskdsk:
MsgBox Err.Description & " - NFe_RetornarCodigo"


End Function
Function processarRateio(CodigoVenda As Double, percqt As Currency, percpreco As Currency)
On Error GoTo kjsdaskjka

Dim cmd As New ADODB.Command
Dim rstTmpNotasRateio As ADODB.Recordset

Set rstTmpNotasRateio = getDaoNFE.GerarResultSet("select 1 from dadosorc where codigovenda=" & CodigoVenda)
If rstTmpNotasRateio.RecordCount = 0 Then
    CriarRateio CodigoVenda, percqt, percpreco
End If

Exit Function
kjsdaskjka:
MsgBox Err.Description

End Function

Private Sub CriarRateio(CodigoVenda As Double, percqt As Currency, percpreco As Currency)
On Error GoTo kjsdaskjka
Dim cmd As New ADODB.Command

    cmd.ActiveConnection = getDaoNFE.GetObjetoConexao
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "RateioItens"
    cmd.Parameters.Append cmd.CreateParameter("codigoVenda", adBigInt, adParamInput, , CodigoVenda)
    cmd.Parameters.Append cmd.CreateParameter("percqt", adCurrency, adParamInput, , percqt)
    cmd.Parameters.Append cmd.CreateParameter("percpreco", adCurrency, adParamInput, , percpreco)
    cmd.Execute

Exit Sub
kjsdaskjka:
MsgBox Err.Description

End Sub
Private Sub cmdLocalizarNota_Click()
    On Error GoTo skdjskj

If bTrxAberta Then
   getDaoNFE.DefazerTransacao
End If
Dim nCodigoCot As Long
Dim nCodigoOrc As Long
Dim nCodigoNota As Double
Dim bNfeUnificada As Boolean
Dim rstTmp As New ADODB.Recordset
nPercPrecoMeiaNota = 0
nPercQtMeiaNota = 0
If Len(Trim(txtCodigoNota)) = 0 Or Trim(txtCodigoNota) = "0" Then
    If OpNota.Value = True Then
       ConsultaOrc.opcao = "NFE"
       ConsultaOrc.Show 1
       nCodigoNota = nCodigoNotaConsulta
       txtCodigoNota = nCodigoNotaConsulta
       
       
    ElseIf opUnificacao.Value Then
            Set frmNovaUnificacaoPesquisar.dDaoPesquisa = getDaoNFE
            frmNovaUnificacaoPesquisar.vForm = "NFE"
            frmNovaUnificacaoPesquisar.cModoConsulta = "Extorno"
            frmNovaUnificacaoPesquisar.Show 1
            nCodigoNota = nCodigoNotaConsulta
            txtCodigoNota = nCodigoNotaConsulta
     
    End If
Else
    If IsNumeric(txtCodigoNota) Then
      If opSequencial.Value Then
         Set rstTmp = getDao.GerarResultSet("select codigo from dadosorc where recebido='S' and codigocotacao=" & txtCodigoNota & " and codigoorcamento=" & txtIndiceSequenciamento)
         If rstTmp.RecordCount > 0 Then
            nCodigoNota = rstTmp.Fields("codigo").Value
         Else
            MsgBox "Sequência não localizada", vbInformation
            txtCodigoNota.SetFocus
            Exit Sub
         End If
       Else
          nCodigoNota = txtCodigoNota
       End If
    End If
End If


If nCodigoNota > 0 Then
   If bMeiaNota Or bRateioNota Or bDefazerRateio Then
      Dim cContraSenha As String
      Dim cComplMSG As String
      
      If bDefazerRateio Then
         cComplMSG = "<#>"
      ElseIf bRateioNota Then
        cComplMSG = "(#)"
      Else
        cComplMSG = "(*)"
      End If
      
      cContraSenha = InputBox(cComplMSG & "Codigo de Acesso:")
      If cContraSenha = CStr(Year(date) - Day(date) - Month(date)) Then
         
         If bMeiaNota Then
            Set rstTmp = getDao.GerarResultSet("select codigocotacao , codigoorcamento from dadosorc where recebido='S' and codigo=" & nCodigoNota)
            If rstTmp.RecordCount > 0 Then
               nCodigoCot = rstTmp.Fields("codigocotacao").Value
               nCodigoOrc = rstTmp.Fields("codigoorcamento").Value
               Dim rstNFeMeiaNota As New ADODB.Recordset
               Set rstNFeMeiaNota = getDao.GerarResultSet("select numeronotasistema from nfe_ide where not protocolo is null and numeronotasistema in (select codigo from dadosorc where codigocotacao=" & nCodigoCot & " and codigoorcamento=" & nCodigoOrc & ")")
               If rstNFeMeiaNota.RecordCount > 0 Then
                  If MsgBox("Já existe uma nfe protocolada vinculada a sequência informada" & vbCrLf & vbCrLf & "Deseja consultar a nfe ?", vbExclamation + vbQuestion, "Não possível realzar esse operação") = vbYes Then
                      txtCodigoNota = rstNFeMeiaNota.Fields("numeronotasistema").Value
                  Else
                    Exit Sub
                  End If
               Else
                   getDao.GetObjetoConexao.Execute ("delete from dadosorc where  recebido='G' and codigocotacao=" & nCodigoCot & " and codigoorcamento=" & nCodigoOrc)
               End If
            End If
            frmAjuste.Show 1
         ElseIf bRateioNota Then
            Dim rstTmp2 As ADODB.Recordset
            Set rstTmp2 = getDao.GerarResultSet("select 1 from nfe_ide where isnull(chavedeacesso,'')<>'' and  numeronotasistema in (select codigo from dadosorc where codigocotacao=" & txtCodigoNota & " and codigoorcamento=" & txtIndiceSequenciamento & " and recebido='G')")
            
            If rstTmp2.RecordCount > 0 Then
               MsgBox "Já existe nfe gravada para esse rateio. Defaça a nfe antes rafazer essa procedimento", vbExclamation
               Exit Sub
            End If
            
            frmAjuste.Show 1
            processarRateio nCodigoNota, frmNotaFiscalEletronica.nPercQtMeiaNota, frmNotaFiscalEletronica.nPercPrecoMeiaNota
            bRateioNota = False
            bMeiaNota = False
            frmNotaFiscalEletronica.nPercQtMeiaNota = 0
            frmNotaFiscalEletronica.nPercPrecoMeiaNota = 0
            
            Set rstTmp = getDao.GerarResultSet("select CODIGO,codigocotacao , codigoorcamento from dadosorc where recebido='G' and loja=" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " and codigovenda=" & nCodigoNota)
            
            If rstTmp.RecordCount > 0 Then
               txtCodigoNota = rstTmp.Fields("codigo").Value
               OpNota.Value = True
               nCodigoNota = txtCodigoNota
               MsgBox "Documento gerado com sucesso (#)", vbInformation, "Processamento da NFE"
            Else
                Set rstTmp = getDao.GerarResultSet("select CODIGO,codigocotacao , codigoorcamento from dadosorc where recebido='G' and loja<>" & Form1.lojaAtual.Recordset.Fields("codigo").Value & " and codigovenda=" & nCodigoNota)
                If rstTmp.RecordCount > 0 Then
                    MsgBox "Gerado apenas o nota rateio (#)", vbInformation, "Processamento da NFE"
                    txtCodigoNota = ""
                     Exit Sub
                End If
            End If
         Else
            If MsgBox("Confirma exclusão do rateio ?", vbQuestion + vbYesNo, "Excluir Rateio") = vbYes Then
                
                If getDao.GerarResultSet("select 1 from nfe_ide n , dadosorc d where n.numeronotasistema=d.codigo and d.codigovenda in (select codigo from dadosorc where " & IIf(OpNota.Value, "codigo=" & nCodigoNota, "codigocotacao=" & txtCodigoNota & " and codigoorcamento=" & txtIndiceSequenciamento) & ") and isnull(n.protocolo,'')<>''").RecordCount > 0 Then
                    MsgBox "Não é possível defazer o rateio pq já existe(m) nfe(s) protocolada(s) vinculada(s) a(s) nfe geradas", vbExclamation
                Else
                    bDefazerRateio = False
                    getDao.ExecutaSQL ("delete dadosorc where codigovenda in (select codigo from dadosorc where " & IIf(OpNota.Value, "codigo=" & nCodigoNota, "codigocotacao=" & txtCodigoNota & " and codigoorcamento=" & txtIndiceSequenciamento) & ")")
                    MsgBox "Rateio excluido com sucesso", vbInformation
                End If
                Exit Sub
            End If
            
         End If
      End If
   End If
   
'   bMeiaNota = False
   bRateioNota = False
   bDefazerRateio = False
   
   Dim nCodigoNotaPrincipalUnificacao As Double
   Dim nIndice As Double
   If opSequencial.Value Then
   
      nCodigoNota = NFe_RetornarCodigo(txtCodigoNota, txtIndiceSequenciamento, Form1.lojaAtual.Recordset.Fields("codigo").Value)
      
      If nCodigoNota = 0 Then
         MsgBox "Sequencial não encontrado", vbExclamation
         txtCodigoNota.SetFocus
         Exit Sub
      End If
   ElseIf opUnificacao.Value Then
          nCodigoNotaPrincipalUnificacao = NFe_Unificacao_PegarNota(nCodigoNota)
          
          If nCodigoNotaPrincipalUnificacao = 0 Then
            MsgBox "Unificação não localizada", vbExclamation
          End If
   End If
   
         
   If OpNota.Value Or opSequencial.Value Then
      Dim nCodigoNotaPesquisaSeq As Double
      If opSequencial.Value Then
         nCodigoNotaPesquisaSeq = NFe_RetornarCodigo(txtCodigoNota, txtIndiceSequenciamento, Form1.lojaAtual.Recordset!Codigo)
      End If
      
      Dim nDocgerado As Double
      
      nDocgerado = NFe_VerificarSeNotaNaoEstaEmUmNFeUnificada(IIf(nCodigoNotaPesquisaSeq > 0, nCodigoNotaPesquisaSeq, txtCodigoNota))
      
      If nDocgerado > 0 Then
          MsgBox "A venda [" & IIf(nCodigoNotaPesquisaSeq > 0, txtCodigoNota & "-" & txtIndiceSequenciamento, txtCodigoNota) & "] faz parte de uma nota fiscal eletrônica gerada apartir da unificação [" & nDocgerado & "]", vbExclamation
          Exit Sub
      End If
   Else
        
       
       Dim rstTmpNotasUnificadas As New ADODB.Recordset
       
       Set rstTmpNotasUnificadas = NFe_VerificarListaNotasUnificacao(txtCodigoNota)
       
       With rstTmpNotasUnificadas
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                     
                     If getDaoNFE.GerarResultSet("select * from nfe_ide where numeronotasistema=" & .Fields("nota").Value & " and len(isnull(chavedeacesso,''))>0 and isnull(tiponfe,'')<>'U'").RecordCount > 0 Then
                        MsgBox "A nota [" & .Fields("nota").Value & "] que faz parte desta unificação possui uma nfe gerada", vbExclamation
                        Exit Sub
                     End If
               
               
                    .MoveNext
               Wend
            End If
       End With
   End If
   If IniciarNFE(nCodigoNota, IIf(OpNota.Value, "Nota", IIf(opSequencial.Value, "Sequencial", "Unificacao")), nIndice) Then
      If CarregarCombos_UI(True) Then
        If SetarDataSourceCampos(Me, rstNfe_IDE, "FRAME_IDE") Then
           If CarregarNota(nCodigoNota, nCodigoNotaPrincipalUnificacao) Then
               If getDaoNFE.IniciarTransaction Then
                 bTrxAberta = True
                 BloqDesboq_Campos True
                 SSTab1.Tab = 0
               End If
           Else
                LimparCampos
           End If
        End If
      Else
        MsgBox "Não foi possível carregar UI", vbExclamation
        Unload Me
      End If
    Else
        txtCodigoNota.SetFocus
    End If
End If

Exit Sub
skdjskj:
MsgBox Err.Description & " - cmdLocalizarNota_Click"
End Sub
Sub BloqDesboq_Campos(bStatus As Boolean)
On Error GoTo skdjskj

SSTab1.Enabled = bStatus
Frame1.Enabled = Not bStatus
cmdCAncelar.Enabled = bStatus
cmdGravar.Enabled = bStatus

cmdCancelarNota.Enabled = bStatus
If Len(Trim(txtChaveDeAcesso)) > 0 Then
   cmdGerarNFE.Enabled = True
   cmdCAncelar.Enabled = True
   cmdImprimirDanfe.Enabled = True
   'cmdPesquisarSituacaoNfe.Enabled = True
   'cmdAssinar.Enabled = True
Else
   'cmdGerarNFE.Enabled = False
   'cmdAssinar.Enabled = False
   'cmdPesquisarSituacaoNfe.Enabled = False
   cmdImprimirDanfe.Enabled = False
End If
cmdGerarXML.Enabled = bStatus

If Len(Trim(txtProtocolo)) > 0 Then
   'cmdGerarNFE.Enabled = False
   cmdGravar.Enabled = False
   If Len(Trim(txtProtocoloCanc)) > 0 Then
        cmdCancelarNotaEnviada.Enabled = False
        cmdCCe.Enabled = False
    Else
        cmdCancelarNotaEnviada.Enabled = True
        cmdCCe.Enabled = True
    End If
Else
    cmdCancelarNotaEnviada.Enabled = False
    cmdGerarNFE.Enabled = True
    cmdCCe.Enabled = False
   'cmdGravar.Enabled = True
End If
If Not bStatus And Len(txtChaveDeAcesso) = 0 Then
    cmdGerarNFE.Enabled = bStatus
End If

      

Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdLocalizarNota_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
    bMeiaNota = False
    If Shift = 5 Then  ' shift + alt
        bMeiaNota = True
    ElseIf Shift = 3 Then '  Ctrl+shift
        bRateioNota = True
    ElseIf Shift = 7 Then '  Ctrl+shift+alt
        bDefazerRateio = True
    End If
End Sub

Private Sub cmdOKITem_Click()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource
If rstTmp.AbsolutePosition > 0 Then
    'Dim cCFOP As String
   ' If MsgBox("Deseja usar o CFOP [ " & cbCFOP.BoundText & " ] para todos os itens da Nota?", vbQuestion + vbYesNo) = vbYes Then
   '    cCFOP = cbCFOP.BoundText
   ' End If
   
   
    Dim nCodigoNFEProduto As Double
    Dim nRegimetributario  As Integer
    Dim cCST As String
    'rstNfe_Prod.UpdateBatch adAffectCurrent
    'rstNfe_Prod.UpdateBatch adAffectAll
     rstNfe_Prod.Resync adAffectAllChapters
    nCodigoNFEProduto = rstTmp.Fields("CodigoNFEProduto").Value
    rstNfe_Prod.MoveFirst
    rstNfe_Prod.Find "CodigoNFEProduto=" & nCodigoNFEProduto
    If rstTmp.AbsolutePosition > 0 Then
      
        Dim CFOP_NaoIncidente As Boolean
        If getDaoNFE.GerarResultSet("SELECT top 1 1 FROM NFE_CFOP WHERE codigo='" & rstNfe_Prod.Fields("CFOP").Value & "' and naoincidente = 1").RecordCount > 0 Then
           CFOP_NaoIncidente = True
        End If

                    
       
       AtualizarCampos Me, rstNfe_Prod, "FRAME_PROD_ITEM"
       
       rstNfe_Prod.UpdateBatch adAffectAll
       
       'If Len(Trim(cCFOP)) > 0 Then
       '   rstNfe_Prod.MoveFirst
       '   If Len(Trim(cCFOP)) > 0 Then
           ' While Not rstNfe_Prod.EOF
                'rstNfe_Prod.Fields("CFOP").Value = cCFOP
                'rstNfe_Prod.UpdateBatch adAffectCurrent
                
                NFE_ICMS_Calcular rstNfe_Prod
                rstNfe_Prod.UpdateBatch adAffectCurrent
                
                 NFE_PIS_Calcular rstNfe_Prod, 0, CFOP_NaoIncidente
                 
                 NFE_COFINS_Calcular rstNfe_Prod, 0, CFOP_NaoIncidente
                
                NFE_IPI_Calcular rstNfe_Prod, CFOP_NaoIncidente
            
            rstNfe_Prod.MoveNext
           ' Wend
      '    End If
      ' End If
       
       Set dbgItens.DataSource = rstNfe_Prod
       rstNfe_Prod.MoveFirst
       rstNfe_Prod.Find "CodigoNFEProduto=" & nCodigoNFEProduto
       Set dbgItens.DataSource = rstNfe_Prod
       
       If Not AtualizarTotaisNota(True) Then Exit Sub
       
       getDaoNFE.GravarTransacao
       
       getDaoNFE.IniciarTransaction
       
       MsgBox "Dados atualizados com sucesso", vbExclamation
       
    End If
End If
Exit Sub
skdjskj:
MsgBox Err.Description & " - cmdOKITem_Click"
Resume Next
End Sub
Function AtualizarCST_NotaExterior() As Boolean
On Error GoTo skdjskj
Dim nRegimetributario  As Integer
Dim cCST As String

nRegimetributario = rstDadosProdutos.Fields("RegimeTributario").Value

If nRegimetributario = 1 Then
    cCST = "41"
Else
    cCST = "300"
End If

'rstNfe_Prod


'NFE_ICMS_Calcular

skdjskj:
MsgBox Err.Description

End Function
Private Sub cmdPesquisarSituacaoNfe_Click()
On Error GoTo skdjskj

Dim cRetorno As String

cRetorno = NFE_Consultar(Replace(UCase(txtChaveDeAcesso), "NFE", ""), cbAmbiente.BoundText)

If UCase(cRetorno) Like "*STATUS: 100*" Then
   If MsgBox("Voce deseja atualizar a situação dessa nota fiscal eletrônica" & vbCrLf & "com os dados abaixo:" & vbCrLf & vbCrLf & cRetorno, vbYesNo + vbQuestion) = vbYes Then
        bTrxAberta = False
        If NFE_AtualizarSituacaoNFe(rstNfe_IDE.Fields("codigonfe").Value, cRetorno) Then
           MsgBox "Status da NFE atualizado com sucesso", vbInformation
           cmdCAncelar_Click
        Else
           MsgBox "Não foi possível atualizar o Status da NFE", vbExclamation
        End If
   End If
End If


Exit Sub
skdjskj:
MsgBox Err.Description & " - cmdPesquisarSituacaoNfe_Click"
End Sub
Private Sub cmdProcurarNota_Click()
On Error GoTo skdjskdj
bPesquisaFeitoListagemNFE = False
txtCodigoNota = ""
Set frmListarNFE.dDaoConsulta = getDao
frmListarNFE.Show 1
If Len(Trim(txtCodigoNota)) > 0 Then
    OpNota.Value = True
    txtIndiceSequenciamento = ""
    
    Dim nNotaUnificada As Double
    
    nNotaUnificada = NFe_VerificarSeNotaNaoEstaEmUmNFeUnificada(txtCodigoNota)
       
    If nNotaUnificada > 0 Then
        opUnificacao.Value = True
        txtCodigoNota = nNotaUnificada
    End If
    
    cmdLocalizarNota_Click
    

    
End If

Exit Sub
skdjskdj:
MsgBox Err.Description & " - cmdProcurarNota_Click"
End Sub

Private Sub cmdRepetirCFOP_Click()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource
If rstTmp.AbsolutePosition > 0 Then
    Dim cCFOP As String
     If MsgBox("Deseja usar o CFOP [ " & cbCFOP.BoundText & " ] para todos os itens da Nota?", vbQuestion + vbYesNo) = vbYes Then
       cCFOP = cbCFOP.BoundText
    End If
    Dim nCodigoNFEProduto As Double
    Dim nRegimetributario  As Integer
    Dim cCST As String
    'rstNfe_Prod.UpdateBatch adAffectCurrent
    nCodigoNFEProduto = rstTmp.Fields("CodigoNFEProduto").Value
    rstNfe_Prod.MoveFirst
    rstNfe_Prod.Find "CodigoNFEProduto=" & rstTmp.Fields("CodigoNFEProduto").Value
    If Not rstTmp.EOF Then
       rstNfe_Prod.Resync adAffectAllChapters
       
       AtualizarCampos Me, rstNfe_Prod, "FRAME_PROD_ITEM"
       
       rstNfe_Prod.UpdateBatch adAffectAllChapters
       
       If Len(Trim(cCFOP)) > 0 Then
          rstNfe_Prod.MoveFirst
          If Len(Trim(cCFOP)) > 0 Then
            While Not rstNfe_Prod.EOF
                rstNfe_Prod.Fields("CFOP").Value = cCFOP
                rstNfe_Prod.UpdateBatch adAffectCurrent
                
                NFE_ICMS_Calcular rstNfe_Prod
                rstNfe_Prod.UpdateBatch adAffectCurrent
                
                rstNfe_Prod.MoveNext
            Wend
          End If
       End If
       
       Set dbgItens.DataSource = rstNfe_Prod
       rstNfe_Prod.MoveFirst
       rstNfe_Prod.Find "CodigoNFEProduto=" & nCodigoNFEProduto
       Set dbgItens.DataSource = rstNfe_Prod
       
       If Not AtualizarTotaisNota(True) Then Exit Sub
       
       MsgBox "Dados atualizados com sucesso", vbExclamation
       
    End If
End If
Exit Sub
skdjskj:
MsgBox Err.Description & " - cmdOKITem_Click"
Resume Next
End Sub

Private Sub Command1_Click()
mskBaseCalcICMSSubst.Text = ICMSST_CalcularBC
End Sub

Private Sub dbgItens_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo DFKJFDKJ

If ColIndex = 8 Then
    Dim datPrimaryRs As New ADODB.Recordset
    
    Set datPrimaryRs = dbgItens.DataSource
    
    With datPrimaryRs
        If .AbsolutePosition > 0 Then
            dcCSTProd.Top = 230 + dbgItens.Top + (230 * dbgItens.Row)
            dcCSTProd.Left = dbgItens.Left + dbgItens.Columns(8).Left
            dcCSTProd.Visible = True
            dcCSTProd.SetFocus
            
            SendKeys "%{down}"
        End If
    End With
End If
Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next

End Sub

Private Sub dbgItens_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo SDJKSJ

If Not CarregarDadosItemNota() Then
    MsgBox "Não foi possível carregar dos dados do item", vbExclamation
End If
Exit Sub
SDJKSJ:
MsgBox Err.Description
End Sub

Private Sub dcUFEmbarque_Click(Area As Integer)

End Sub
 
Private Sub dcCSTProd_Change()
dcCSTProd.Visible = False

If IsNumeric(dcCSTProd.BoundText) Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgItens.DataSource
    If rstTmp.AbsolutePosition > 0 Then
        rstTmp.Fields("situacaotributaria").Value = dcCSTProd.BoundText
          
        If dcCSTProd.BoundText = "00" Then
           Set rstTmp = icms_00_atualizar_grid(rstTmp)
        End If
        
        rstTmp.UpdateBatch adAffectAll
        
        Set dbgItens.DataSource = rstTmp
                        
    End If

End If

End Sub
Private Function icms_00_atualizar_grid(rstTmp As ADODB.Recordset) As ADODB.Recordset
On Error GoTo dkfdkjk
 
rstTmp.Fields("basecalcicms_st").Value = 0
rstTmp.Fields("valoricms_st").Value = 0
rstTmp.Fields("aliquotaicms_st").Value = 0

Set icms_00_atualizar_grid = rstTmp

Exit Function
dkfdkjk:
MsgBox Err.Description
End Function
Private Sub dcCSTProd_LostFocus()
dcCSTProd.Visible = False
End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    If Not InicializarUI() Then
        MsgBox "Não foi possível carrega a UI", vbExclamation
        Unload Me
    Else
       bFormActive = True
    End If
End If
End Sub

Private Sub Form_Load()
    AbrirCnx_NFE
    
    Set dDaoImposto = getDaoNFE
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If bTrxAberta Then
       getDaoNFE.DefazerTransacao
    End If
    getDaoNFE.FechaConexaoUniversal , True
    End
End Sub

Private Function CarregarNota(nCodigoVenda As Double, Optional nCodigoNotaPrincipal As Double) As Boolean
On Error GoTo kdfjdkjk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = DadosNotaSistema(nCodigoVenda)
With rstTmp
     If .RecordCount > 0 Then
        If Not CarregarDadosNFe_UI_IDE(rstTmp, nCodigoNotaPrincipal) Then
           getDaoNFE.DefazerTransacao
           MsgBox "Não foi possível carregar os dados", vbExclamation
           Exit Function
        Else
           getDaoNFE.GravarTransacao
        End If
     Else
        MsgBox "Venda não localizada", vbExclamation
     End If
End With


CarregarNota = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarregarNota"

End Function

Function CarragarCB_UF() As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo cbUF, CarregarUF(), "nome", "codigo", "", True

'CarregarDataCombo cbEmit_UF, CarregarUF(), "nome", "nome", "", True

CarregarDataCombo cbDEST_UF, CarregarUF(), "nome", "nome", "", True

CarragarCB_UF = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_UF"

End Function
Function CarragarCB_FormaPagamento(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbFormaPagamento, _
getDaoNFE.GerarResultSet("select * from NFE_FormaPagamento"), _
"nome", _
"codigo", _
NFE_FormaPagamentoPadrao(), bCarregarValorPadrao

CarragarCB_FormaPagamento = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_FormaPagamento"

End Function
Function CarragarCB_OrigemDoProduto(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbOrigem, _
getDaoNFE.GerarResultSet("select codigo,  nome nome from NFE_PROD_OrigemProduto"), _
"nome", _
"codigo", _
"", bCarregarValorPadrao

CarragarCB_OrigemDoProduto = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_OrigemDoProduto"

End Function


Function CarragarCB_CFOP(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbCFOP, _
getDaoNFE.GerarResultSet("select codigo, codigo+'-'+nome nome from NFE_CFOP"), _
"nome", _
"codigo", _
"", bCarregarValorPadrao

CarragarCB_CFOP = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_CFOP"

End Function

Function CarragarCB_FinalidadeEmissao(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbFinalidadeEmissao, _
getDaoNFE.GerarResultSet("select * from NFE_FinalidadeEmissao"), _
"nome", _
"codigo", _
NFE_FinalidadeEmissaoPadrao(), bCarregarValorPadrao

CarragarCB_FinalidadeEmissao = True
Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_FinalidadeEmissao"

End Function
Function CarragarCB_ModalidadeFrete(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbModalidadeFrete, _
getDaoNFE.GerarResultSet("select * from NFE_ModalidadeTransp"), _
"nome", _
"codigo", _
"9", bCarregarValorPadrao

CarragarCB_ModalidadeFrete = True
Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_ModalidadeFrete"

End Function

Function CarragarCB_RegimeTributarioItem(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbRegimeTributario, _
getDaoNFE.GerarResultSet("select * from NFE_PROD_RegimeTributacao"), _
"nome", _
"codigo", _
"", bCarregarValorPadrao

CarragarCB_RegimeTributarioItem = True
Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_RegimeTributarioItem"

End Function
Function CarragarCB_SituacaoTributariaItem(nCodigoRegime As Integer, bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbSituacaoTributaria, _
getDaoNFE.GerarResultSet("select codigo,codigo+' - '+nome nome from NFE_PROD_SituacaoTributaria where CodigoRegimeTributario=" & nCodigoRegime), _
 "nome", _
"codigo", _
"", bCarregarValorPadrao

'CarregarDataCombo _
dcCSTProd, _
getDaoNFE.GerarResultSet("select codigo,codigo+' - '+nome nome from NFE_PROD_SituacaoTributaria where CodigoRegimeTributario=" & nCodigoRegime), _
"nome", _
"codigo", _
"", bCarregarValorPadrao



CarragarCB_SituacaoTributariaItem = True
Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_SituacaoTributariaItem"

End Function

Function CarragarCB_TipoEmissao(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbTipoEmissao, _
getDaoNFE.GerarResultSet("select * from NFE_TipoEmissao"), _
"nome", _
"codigo", _
NFe_TipoEmissaoPadrao(), bCarregarValorPadrao

CarragarCB_TipoEmissao = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_TipoEmissao"

End Function
Function CarragarCB_TipoImpDanfe(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

 CarregarDataCombo _
cbTipoImpressao, _
getDaoNFE.GerarResultSet("select * from NFE_TipoImpDanfe"), _
"nome", _
"codigo", _
NFe_TipoImpDanfePadrao(), bCarregarValorPadrao

CarragarCB_TipoImpDanfe = True
Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_TipoImpDanfe"

End Function
Function CarragarCB_UFLocalEmbarq(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

  CarregarDataCombo _
cbUFEmbarque, _
getDaoNFE.GerarResultSet("(select codigo,nome from CEP_UF union Select '99','EX' ) order by codigo"), _
"nome", _
"nome", "", False

CarragarCB_UFLocalEmbarq = True
Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_UFLocalEmbarq"

End Function



Function CarragarCB_TipoOperacao(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

  CarregarDataCombo _
cbTipoOperacao, _
getDaoNFE.GerarResultSet("select * from NFE_TipoOperacao"), _
"nome", _
"codigo", _
NFe_TipoOperacaoPadrao(), bCarregarValorPadrao

CarragarCB_TipoOperacao = True
Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_TipoOperacao"

End Function
Function CarregarDadosNFe_UI_Emit(nCodigoNFE As Double) As Boolean
On Error GoTo kksjk
Dim rstDadosLoja As ADODB.Recordset
Set rstNfe_EMIT = getDaoNFE.Gerar_ResultSet_Editaval("SELECT * FROM NFE_EMIT WHERE CODIGONFE=" & nCodigoNFE, adOpenStatic, adLockBatchOptimistic)
With rstNfe_EMIT
    If .RecordCount = 0 Then
       .AddNew
       .Fields("codigonfe").Value = nCodigoNFE
       .Fields("codigoemit").Value = GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao.ConnectionString, "NFE_Emit")
       .Fields("CNPJ").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("cnpj").Value, "")
       .Fields("RazaoSocial").Value = Left(TratarNulo(Form1.lojaAtual.Recordset.Fields("nome").Value, ""), 60)
       .Fields("NomeFantasia").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("NomeFantasia").Value, "")
       .Fields("IE").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("IE").Value, "")
       .Fields("IEST").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("IEST").Value, "")
       .Fields("IM").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("IM").Value, "")
       .Fields("CNAE").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("CNAE").Value, "")
       .Fields("RegimeTributario").Value = Form1.lojaAtual.Recordset.Fields("RegimeTributario").Value
       .Fields("ENDERECO").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("ENDERECO").Value, "")
       .Fields("Numero").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("Numero").Value, "")
       .Fields("Complemento").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("Complemento").Value, "")
       .Fields("BAIRRO").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("BAIRRO").Value, "")
       .Fields("CEP").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("CEP").Value, "")
       .Fields("CodigoPais").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("CodigoPais").Value, "1058")
       .Fields("CodigoMunicipio").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("CodigoCidade").Value, 1501402)
       .Fields("UF").Value = TratarNulo(Form1.lojaAtual.Recordset.Fields("estado").Value, "PA")
       .Fields("Fone").Value = RetornarSomenteNumeros(TratarNulo(Form1.lojaAtual.Recordset.Fields("Fone").Value, ""))
       .UpdateBatch adAffectAllChapters
    End If
End With
CarregarDadosNFe_UI_Emit = True

Exit Function
kksjk:
MsgBox Err.Description & " - CarregarDadosNFe_UI_Emit"

End Function

Function CarregarDadosNFe_UI_Dest(nCodigoNFE As Double) As Boolean
On Error GoTo kksjk
Dim rstDadosLoja As ADODB.Recordset
Dim rstDadosCliente As ADODB.Recordset
Set rstDadosCliente = getDaoNFE.GerarResultSet("select clientes.*  from dadosorc inner join clientes on clientes.codigo=dadosorc.codcliente where dadosorc.codigo=" & rstNfe_IDE.Fields("NumeroNotaSistema").Value)
    Set rstNfe_DEST = getDaoNFE.Gerar_ResultSet_Editaval("SELECT * FROM NFE_Dest WHERE CODIGONFE=" & nCodigoNFE, adOpenStatic, adLockBatchOptimistic)
    With rstNfe_DEST
        If .RecordCount = 0 Then
           If rstDadosCliente.RecordCount > 0 Then
              If rstDadosCliente.AbsolutePosition < 0 Then Exit Function
              .AddNew
              .Fields("codigonfe").Value = nCodigoNFE
              .Fields("CodigoNFe_Dest").Value = GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao.ConnectionString, "NFE_Dest")
              .Fields("TipoDocID").Value = IIf(TratarNulo(rstDadosCliente.Fields("TIPOCLI"), "CPF") = "J", "CNPJ", IIf(TratarNulo(rstDadosCliente.Fields("TIPOCLI"), "CPF") = "F", "CPF", "PASS"))
              .Fields("RazaoSocial").Value = Left(TratarNulo(rstDadosCliente.Fields("nome").Value, "CONSUMIDOR"), 60)
              .Fields("IDentificacao").Value = TratarNulo(rstDadosCliente.Fields("CPF").Value, "")
              .Fields("IE").Value = Trim(TratarNulo(rstDadosCliente.Fields("RG").Value, ""))
              .Fields("email").Value = Trim(TratarNulo(rstDadosCliente.Fields("email").Value, ""))
              .Fields("ISuframa").Value = ""
              .Fields("ISentoICms").Value = False
              .Fields("logradouro").Value = TratarNulo(rstDadosCliente.Fields("ENDERECO").Value, "")
              .Fields("Numero").Value = TratarNulo(rstDadosCliente.Fields("Numero").Value, "")
              .Fields("BAIRRO").Value = TratarNulo(rstDadosCliente.Fields("BAIRRO").Value, "")
              .Fields("Complemento").Value = TratarNulo(rstDadosCliente.Fields("Complemento").Value, "")
              .Fields("CEP").Value = TratarNulo(rstDadosCliente.Fields("CEP").Value, "")
              .Fields("Pais").Value = TratarNulo(rstDadosCliente.Fields("codigopais").Value, "1058")
              .Fields("Municipio").Value = TratarNulo(rstDadosCliente.Fields("CodigoCidade").Value, 1501402)
              .Fields("UF").Value = TratarNulo(rstDadosCliente.Fields("uf").Value, "PA")
              .Fields("Fone").Value = RetornarSomenteNumeros(TratarNulo(rstDadosCliente.Fields("Fone1").Value, ""))
              '.Fields("Fone").Value = RetornarSomenteNumeros(TratarNulo(rstDadosCliente.Fields("Fone1").Value, ""))
           Else
            
              .AddNew
              .Fields("codigonfe").Value = nCodigoNFE
              .Fields("CodigoNFe_Dest").Value = GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao.ConnectionString, "NFE_Dest")
              .Fields("TipoDocID").Value = "CPF"
              .Fields("RazaoSocial").Value = ""
              .Fields("IDentificacao").Value = ""
              .Fields("IE").Value = ""
              .Fields("email").Value = ""
              .Fields("ISuframa").Value = ""
              .Fields("ISentoICms").Value = False
              .Fields("logradouro").Value = ""
              .Fields("Numero").Value = ""
              .Fields("BAIRRO").Value = ""
              .Fields("Complemento").Value = ""
              .Fields("CEP").Value = ""
              .Fields("Pais").Value = "1058"
              .Fields("Municipio").Value = 1501402
              .Fields("UF").Value = "PA"
              .Fields("Fone").Value = ""
           End If
           .UpdateBatch adAffectAllChapters
        End If
    End With
    CarregarDadosNFe_UI_Dest = True


Exit Function
kksjk:
MsgBox Err.Description & " - CarregarDadosNFe_UI_Dest"

End Function
Public Sub BloquearLiberarCamposGridICMS(status As Boolean)
On Error GoTo skdjskj
   
For i = 0 To dbgItens.Columns.Count - 1
    dbgItens.Columns(i).Locked = True
Next

If Not status Then
   dbgItens.AllowUpdate = True
Else
   dbgItens.AllowUpdate = False
End If

    dbgItens.Columns(8).Locked = False
    dbgItens.Columns(9).Locked = False
    dbgItens.Columns(10).Locked = False
    dbgItens.Columns(11).Locked = False
    dbgItens.Columns(12).Locked = False
    dbgItens.Columns(13).Locked = False
    dbgItens.Columns(14).Locked = False

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Public Sub BloquearLiberarCamposGridICMS_ICMS_10(status As Boolean)
On Error GoTo skdjskj
    
    BloquearLiberarCamposGridICMS status
   
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Public Sub BloquearLiberarCamposGridICMS_ICMS_00(status As Boolean)
On Error GoTo skdjskj
    
    BloquearLiberarCamposGridICMS status
    dbgItens.Columns(8).Locked = False
    dbgItens.Columns(9).Locked = False
    dbgItens.Columns(10).Locked = False
    dbgItens.Columns(11).Locked = False
    


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Function CarregarDadosNFe_UI_IDE(rstDadosNotaSistema As ADODB.Recordset, Optional nCodigoNotaPrincipal As Double) As Boolean
On Error GoTo kdfjdkjk
Dim rstDadosNotaFE As ADODB.Recordset
Dim clDadosNFEPadrao As New Collection

'CarregarAmbienteNFE

Set rstDadosNotaFE = DadosNotaNFE(rstDadosNotaSistema.Fields("codigo").Value)

With rstDadosNotaFE
    
    bOutrasOP = IIf(rstDadosNotaSistema.Fields("recebido").Value = "O", True, False)
    lblDEnegada.Visible = IIf(IsNull(rstNfe_IDE.Fields("SignatureValue").Value), False, True)
    If CarregarDadosNFe_UI_Emit(rstNfe_IDE.Fields("CodigoNFE").Value) Then
       If Not SetarDataSourceCampos(Me, rstNfe_EMIT, "FRAME_EMIT") Then Exit Function
       If Not SetarDataSourceCampos(Me, rstNfe_IDE, "FRAME_INFOADIC") Then Exit Function
       If Not SetarDataSourceCampos(Me, rstNfe_IDE, "FRAME_COM_EXT") Then Exit Function
    Else
       MsgBox "Não foi possível carregar os dados do emitente", vbExclamation
       Exit Function
    End If

    If CarregarDadosNFe_UI_Dest(rstNfe_IDE.Fields("CodigoNFE").Value) Then
       If Not SetarDataSourceCampos(Me, rstNfe_DEST, "FRAME_DEST") Then Exit Function
       
       If rstNfe_DEST.AbsolutePosition <= 0 Then
          MsgBox "Não foi possível carregar os dados do destinatário", vbExclamation
          Exit Function
       End If
       
       
    Else
       MsgBox "Não foi possível carregar os dados do destinatário", vbExclamation
       Exit Function
    End If
    Dim nValorDescontoNota  As Currency
    Dim TipoDocID As String
    nValorDescontoNota = Nfe_PegarDescontosDasVendas(rstNfe_IDE.Fields("codigonfe").Value, rstNfe_IDE.Fields("numeronotasistema").Value, IIf(nCodigoNotaPrincipal > 0, True, False))  'getDaoNFE.GerarResultSet("select isnull(desconto,0) Desconto from dadosorc where codigo in (select NumeroNotaSistema from Nfe_IDe where CodigoNFe=" & rstNfe_IDE.Fields("codigonfe").Value & ")").Fields("Desconto").Value
    
    TipoDocID = IIf(IsNull(rstNfe_DEST.Fields("TipoDocID").Value), "", rstNfe_DEST.Fields("TipoDocID").Value)
    
       'If cbDEST_TipoId = "CNPJ" And Len(Trim(txtDEST_IE)) = 0 Then
    Dim IsentoICMS As Boolean
    If (LTrim(RTrim(rstNfe_DEST.Fields("TipoDocId").Value)) = "CNPJ" And Len(Trim(LTrim(RTrim(rstNfe_DEST.Fields("IE").Value)))) = 0) Then
       IsentoICMS = True
    End If
    
    
    
    If CarregarDadosNFe_UI_Prod(rstNfe_IDE, rstNfe_Prod, rstNfe_IDE.Fields("CodigoNFE").Value, rstNfe_DEST.Fields("UF").Value, rstNfe_EMIT.Fields("UF").Value, nValorDescontoNota, nCodigoNotaPrincipal, TipoDocID, rstNfe_IDE.Fields("emissao").Value, IsentoICMS, bOutrasOP, rstNfe_DEST.Fields("PAIS").Value) Then
        Set dbgItens.DataSource = getDaoNFE.Gerar_ResultSet_Editaval("select * from nfe_prod where codigoNFE =" & rstNfe_IDE.Fields("CodigoNFE").Value, adOpenKeyset, adLockOptimistic)
        If rstNfe_Prod.RecordCount > 0 Then
            If rstNfe_Prod.Fields("CFOP").Value Like "6*" Then
               'txtNaturezaOperacao = "DEVOLUCAO DE MERCADORIA"
            End If
        End If
        
        

    Else
        MsgBox "Não foi possível carregar os dados dos produtos", vbExclamation
        Exit Function
    End If
    
   'Dim rstDadosOrc As New ADODB.Recordset
   
   'Set rstDadosOrc = getDaoNFE.GerarResultSet("select isnull(nota_cfop,'') nota_cfop from dadosorc  where dadosorc.codigo=" & rstNfe_IDE.Fields("NumeroNotaSistema").Value)
   'If rstDadosOrc.RecordCount > 0 Then
   '    Dim cfop As String
   '    cfop = IIf(rstDadosOrc.Fields("nota_cfop").Value = "", cfopVenda, rstDadosOrc.Fields("nota_cfop").Value)
   '
   '    If getDaoNFE.GerarResultSet("SELECT top 1 1 FROM NFE_CFOP WHERE nome LIKE 'DEVOLU%' and codigo='" & cfop & "'").RecordCount > 0 Then
   '        frmNotaFiscalEletronica.BloquearLiberarCamposGridICMS False
   '    Else
   '        frmNotaFiscalEletronica.BloquearLiberarCamposGridICMS True
   '    End If
   'End If

    
    If CarregarDadosNFe_UI_Cancelamento(rstNfe_IDE.Fields("CodigoNFE").Value) Then
       If Not SetarDataSourceCampos(Me, rstNfe_Cancelamento, "FRAME_CANCELAMENTO") Then Exit Function
    Else
        MsgBox "Não foi possível carregar os dados do cancelamento", vbExclamation
        Exit Function
    End If

    If NFE_ICMS_AcumularTotais(rstNfe_Totais, rstNfe_IDE.Fields("codigonfe").Value, rstNfe_IDE.Fields("numeronotasistema").Value) Then
         If Not SetarDataSourceCampos(Me, rstNfe_Totais, "FRAME_TOTAIS") Then Exit Function
    Else
        MsgBox "Não foi possível carregar os dados dos totais", vbExclamation
        Exit Function
    End If
    
    
    If CarregarDadosNFe_UI_Transp(rstNfe_IDE.Fields("codigonfe").Value, rstNfe_Transp, rstNfe_Vol) Then
       AtualizarCbTransp
       If Not SetarDataSourceCampos(Me, rstNfe_Transp, "FRAME_TRANSP") Then Exit Function
       If Not SetarDataSourceCampos(Me, rstNfe_Vol, "FRAME_VOLUMES") Then Exit Function

       If rstNfe_Transp.Fields("modalidadefrete").Value = "9" Then
          cbModalidadeFrete.BoundText = "9"
          cbTransp.BoundText = "0"
       End If
       Set dbgVolumes.DataSource = rstNfe_Vol
    Else
        MsgBox "Não foi possível carregar os dados da transportadora/volumes", vbExclamation
        Exit Function
    End If

    
    If Not AtualizarTotaisNota(True) Then Exit Function
       
    If Not PreenchimentoObrigatorioDIFAL() Then Exit Function
    
    If Not prepararFormaPagto(rstNfe_IDE.Fields("codigonfe").Value, rstNfe_IDE.Fields("numeronotasistema").Value, rstNfe_Totais.Fields("vNF").Value) Then Exit Function
    
    txtChaveDeAcesso = TratarNulo(rstNfe_IDE.Fields("chavedeacesso").Value, "")
    
    txtProtocolo = TratarNulo(rstNfe_IDE.Fields("protocolo").Value, "")
       
    If cbDEST_TipoId = "CNPJ" And Len(Trim(txtDEST_IE)) = 0 Then
       chkDEST_IsentoICMS.Value = 1
    Else
       chkDEST_IsentoICMS.Value = 0
    End If
    
    cbDEST_UF_LostFocus
    
    cbDEST_Municipio.BoundText = rstNfe_DEST.Fields("municipio").Value
    
    bloquearNotaOutrasOp
    
   
    
    'ImpostoNaNotaNFE rstDadosNotaSistema.Fields("codigo").Value
    
    
End With

CarregarDadosNFe_UI_IDE = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarregarDadosNFe_UI_IDE"
'Resume Next
End Function

Function bloquearNotaOutrasOp() As Boolean
cbSituacaoTributaria.Enabled = bOutrasOP
cbSituacaoTribCOFINS.Enabled = bOutrasOP
cbSituacaoTribPIS.Enabled = bOutrasOP
cbSituacaoTribIPI.Enabled = bOutrasOP



bloqLiberarCamposCofins bOutrasOP, True
bloqLiberarCamposICMS bOutrasOP, True
bloqLiberarCamposIPI bOutrasOP, True
bloqLiberarCamposPIS bOutrasOP, True
bloqLiberarCamposICMSSUbst bOutrasOP, True



End Function


Function prepararFormaPagto(CodigoNFE As Double, CodigoVenda As Double, Valortal As Currency) As Boolean
On Error GoTo skdskjdk


Dim SQL As String

SQL = "select count(*) totaldev  " & _
" FROM NFE_PROD P INNER JOIN NFE_CFOP C " & _
  "  ON C.CODIGO=P.CFOP where " & _
"  NOT C.nome like 'VENDA%' and p.codigonfe=" & CodigoNFE

Dim rstTmp As New ADODB.Recordset


Set rstTmp = getDaoNFE.GerarResultSet(SQL)
Dim bDevolucao As Boolean
If rstTmp.AbsolutePosition > 0 Then
    If rstTmp.Fields("totaldev").Value > 0 Then
        bDevolucao = True
    End If
End If


getDaoNFE.ExecutaSQL "delete from NFe_Pag where CodigoNFe = " & CodigoNFE

If bDevolucao Then
         SQL = " INSERT INTO NFe_Pag(CodigoNFePag, CodigoNFe, indPag, tPag, vPag)" & _
        "Values (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFe_Pag") & _
        ", " & CodigoNFE & ", null, '90',0)"
        
        getDaoNFE.ExecutaSQL SQL
        
        prepararFormaPagto = True
        
        Exit Function

End If

SQL = "select isnull(d.coo,'') coo, sum(p.valor) valortotalpagto from pagtoorc p, dadosorc d  where p.codigo=d.codigo and p.codigo=" & CodigoVenda & " group by d.coo"

Dim valorTotalPagamento As Currency
Dim rsttmpPagto As New ADODB.Recordset
Dim COO As String


Set rsttmpPagto = getDaoNFE.GerarResultSet(SQL)

If rsttmpPagto.RecordCount > 0 Then
    rstTmp.MoveFirst
    valorTotalPagamento = rsttmpPagto.Fields("valortotalpagto").Value
    COO = rsttmpPagto.Fields("coo").Value
End If

If Len(COO) > 0 Then
    CodigoVenda = CDbl(COO)
    valorTotalPagamento = 0
End If

If valorTotalPagamento = Valortal Then
    
    SQL = "select codforma,valor, destino from pagtoorc where codigo=" & CodigoVenda
    
    Set rstTmp = getDaoNFE.GerarResultSet(SQL)
    If rstTmp.RecordCount > 0 Then
       rstTmp.MoveFirst
       Dim destino As String
       Dim valor As Currency
       Dim indPag As String
       Dim tPag As String
       Dim vPag As Currency
    
       While Not rstTmp.EOF
            
             destino = IIf(IsNull(rstTmp.Fields("destino").Value), "", rstTmp.Fields("destino").Value)
             
             valor = IIf(IsNull(rstTmp.Fields("valor").Value), 0, rstTmp.Fields("valor").Value)
             
             
             If destino = "Caixa" Then
                tPag = "01"
                indPag = "0"
             ElseIf destino = "Cheques Recebidos" Then
                 tPag = "02"
                 indPag = "1"
             ElseIf destino = "Cartao de Credito" Then
                  
                    
                   tPag = "03"
                   indPag = "1"
             ElseIf destino = "A Receber & Crediario" Then
                    tPag = "05"
                    indPag = "1"
              
             End If
             
            
            SQL = " INSERT INTO NFe_Pag(CodigoNFePag, CodigoNFe, indPag, tPag, vPag)" & _
            "Values (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFe_Pag") & _
            ", " & CodigoNFE & ", '" & indPag & "', '" & tPag & "', " & TirarVirgulaColocaPonto_Numero(valor) & ")"
            
            getDaoNFE.ExecutaSQL SQL
            
            
            rstTmp.MoveNext
       Wend
    End If

Else
    
SQL = "select 1 from notasunificadas nu, dadosunificacao du where nu.docgerado=du.docgerado and nu.nota=" & CodigoVenda

Set rsttmpPagto = getDaoNFE().GerarResultSet(SQL)

If rsttmpPagto.RecordCount = 0 Then ' nao é unificacao
    SQL = "select " & _
"po.codforma," & _
"po.destino," & _
"po.valor," & _
"round(po.valor/total.totalpagamento,2)  as percentual " & _
"From " & _
"pagtoorc po, " & _
"(" & _
"    select po2.codigo, sum(po2.valor) totalpagamento " & _
"    from pagtoorc po2 " & _
"    group by po2.codigo " & _
") as total " & _
"where total.codigo=" & CodigoVenda & " and po.codigo = " & CodigoVenda

Set rsttmpPagto = getDaoNFE().GerarResultSet(SQL)

Else
    
    SQL = "select " & _
"po.codforma," & _
"po.destino," & _
"po.valor," & _
"round(po.valor/total.totalpagamento,2)  as percentual " & _
"From " & _
"dadosunificacao du, " & _
"notasunificadas nu, " & _
"pagtoorc po, " & _
"(" & _
"    select po2.codigo, sum(po2.valor) totalpagamento " & _
"    from pagtoorc po2 " & _
"    group by po2.codigo " & _
") as total " & _
"where du.docgerado=nu.docgerado and " & _
"du.notaprincipal=po.codigo and  " & _
"nu.nota=" & CodigoVenda & " and " & _
"Total.Codigo = du.notaprincipal"
     
     Set rsttmpPagto = getDaoNFE().GerarResultSet(SQL)
End If
     If rsttmpPagto.RecordCount > 0 Then
        rsttmpPagto.MoveFirst
        Dim valorParcial As Currency
        Dim valorDistribuido As Currency
        
        While Not rsttmpPagto.EOF
        
             destino = IIf(IsNull(rsttmpPagto.Fields("destino").Value), "", rsttmpPagto.Fields("destino").Value)
             
             'valor = IIf(IsNull(rsttmpPagto.Fields("valor").Value), 0, rsttmpPagto.Fields("valor").Value)
             
            If destino = "Caixa" Then
                tPag = "01"
                indPag = "0"
             ElseIf destino = "Cheques Recebidos" Then
                 tPag = "02"
                 indPag = "1"
             ElseIf destino = "Cartao de Credito" Then
                 If COO <> "" Then
                      MsgBox "Nao foi possível processar a nfe com esta configuração", vbExclamation, "NFe 4.0"
                      Exit Function
                   End If
                   tPag = "03"
                   indPag = "1"
             ElseIf destino = "A Receber & Crediario" Then
                    tPag = "05"
                    indPag = "1"
              
             End If
           
             valorParcial = Round2((Valortal * rsttmpPagto.Fields("percentual").Value), 2)
           
             valorDistribuido = valorDistribuido + valorParcial
            
             If rsttmpPagto.AbsolutePosition = rsttmpPagto.RecordCount Then
                If valorDistribuido > Valortal Then
                    valorParcial = valorParcial - (valorDistribuido - Valortal)
                ElseIf valorDistribuido < Valortal Then
                  valorParcial = valorParcial + (Valortal - valorDistribuido)
                End If
             End If
           
            SQL = " INSERT INTO NFe_Pag(CodigoNFePag, CodigoNFe, indPag, tPag, vPag)" & _
           "Values (" & GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao, "NFe_Pag") & _
           ", " & CodigoNFE & ", '" & indPag & "', '" & tPag & "'," & TirarVirgulaColocaPonto_Numero(valorParcial) & ")"
            
            getDaoNFE.ExecutaSQL SQL
            
            rsttmpPagto.MoveNext
        Wend
       
     
     Else
        MsgBox "Não foi possivel carregar as formas de pagamento da unificação", vbExclamation
        Exit Function
     End If
End If

prepararFormaPagto = True

Exit Function
skdskjdk:
MsgBox Err.Description


End Function

Function PreenchimentoObrigatorioDIFAL() As Boolean
On Error GoTo skjdskjd

Dim rstTmp As New ADODB.Recordset

Dim nCodigoNFE As Long

nCodigoNFE = rstNfe_IDE.Fields("CodigoNFE").Value

Set rstTmp = getDaoNFE.GerarResultSet("select isnull(sum(vICMSUFDest),0) vICMSUFDest ,isnull(sum(vICMSUFRemet),0) vICMSUFRemet, isnull(sum(vFCPUFDest),0) vFCPUFDest , sum(isnull(vCSB,0) + isnull(vIBSUF,0) + isnull(vIBSMun,0)) vIBSCBS from nfe_prod with(nolock) where CodigoNFe=" & nCodigoNFE)

If rstTmp.AbsolutePosition > 0 Then
    If rstTmp.Fields("vICMSUFDest").Value > 0 Or rstTmp.Fields("vICMSUFRemet").Value > 0 Or rstTmp.Fields("vFCPUFDest").Value > 0 Then
        Dim cTexto As String
         If InStr(IIf(IsNull(rstNfe_IDE.Fields("infCPL").Value), "", rstNfe_IDE.Fields("infCPL").Value), "Valores Totais do ICMS Interestadual :") <= 0 Then
            cTexto = "Valores Totais do ICMS Interestadual : DIFAL da UF destino R$ " & Format(rstTmp.Fields("vICMSUFDest").Value, "##,##0.00") & _
            " + FCP R$ " + Format(rstTmp.Fields("vFCPUFDest").Value, "##,##0.00") & " ; DIFAL da UF Origem R$ " + Format(rstTmp.Fields("vICMSUFRemet").Value, "##,##0.00")
            
            rstNfe_IDE.Fields("infCPL").Value = IIf(IsNull(rstNfe_IDE.Fields("infCPL").Value), "", rstNfe_IDE.Fields("infCPL").Value) & " " & cTexto
            
            
             
        End If
        
    End If
    
  
End If

PreenchimentoObrigatorioDIFAL = True



Exit Function
skjdskjd:
MsgBox Err.Description
End Function
Function ImpostoNaNotaNFE(CodigoNota As Double) As Boolean
On Error GoTo sdkjsk
    Set dDaoImposto = getDaoNFE
    Dim cInfo As String
    cInfo = txtInfoAdic
    
    Dim nPosInicioTexto As Integer
    Dim nPosFimTexto As Integer
    nPosInicioTexto = InStr(cInfo, "VAL APROX TRIBUTO R$")
    If nPosInicioTexto > 0 Then
        nPosFimTexto = InStr(cInfo, "FONTE:IBPT")
        cInfo = Trim(Trim(Mid(cInfo, 1, nPosInicioTexto - 1)) & " " & Imposto_CalcularImposto(CodigoNota) & " " & Trim(Mid(cInfo, nPosFimTexto + Len(Trim("FONTE:IBPT")))))
    Else
       cInfo = Imposto_CalcularImposto(CodigoNota)
    End If
    txtInfoAdic = cInfo
    
Exit Function
sdkjsk:
MsgBox Err.Description

End Function

Function InicializarUI() As Boolean
On Error GoTo skdjskjd
 
InicializarUI = True
SSTab1.Tab = 0

Exit Function
skdjskjd:
MsgBox Err.Description
End Function


Function CarregarAmbienteNFE() As Boolean
On Error GoTo skdjskjd
Dim CodigoLayout As Integer
Dim NFeAmbiente As Integer
CodigoLayout = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_versaolayout").Value), 0, Form1.lojaAtual.Recordset.Fields("nfe_versaolayout").Value)
NFeAmbiente = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_ambiente").Value), 0, Form1.lojaAtual.Recordset.Fields("nfe_ambiente").Value)
 
Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDaoNFE().GerarResultSet("select versaodolayout from nfe_schemas_xml where idlayout=" & CodigoLayout)

If rstTmp.RecordCount > 0 Then
    txtVersaoayout = rstTmp.Fields("versaodolayout").Value
End If



cbAmbiente.BoundText = NFeAmbiente

CarregarAmbienteNFE = True

Exit Function
skdjskjd:
MsgBox Err.Description
End Function
Function AtualizarTotaisNota(bPegarDoBanco As Boolean) As Boolean
On Error GoTo skdjskjd
    If bPegarDoBanco Then
        If NFE_ICMS_AcumularTotais(rstNfe_Totais, rstNfe_IDE.Fields("codigonfe").Value, rstNfe_IDE.Fields("numeronotasistema").Value) Then
             If Not SetarDataSourceCampos(Me, rstNfe_Totais, "FRAME_TOTAIS") Then Exit Function
        Else
            Exit Function
        End If
    Else
         
         With rstNfe_Prod
              Dim nIDPro As Double
              Dim nFrete As Currency, nOutrasDesp As Currency, nSeguro As Currency, nICMS_ST As Currency, nICMS_BaseCalc_St As Currency
              Dim nIPI As Currency
              
              nIDPro = .Fields("CodigoNFEProduto").Value
              .MoveFirst
              While Not .EOF
                    nIPI = nIPI + CCur(TratarNulo(.Fields("ValorIPI").Value, "0"))
                    nFrete = nFrete + CCur(TratarNulo(.Fields("Frete").Value, "0"))
                    nSeguro = nSeguro + CCur(TratarNulo(.Fields("seguro").Value, "0"))
                    nOutrasDesp = nOutrasDesp + CCur(TratarNulo(.Fields("OutrasDesp").Value, "0"))
                    nICMS_ST = nICMS_ST + CCur(TratarNulo(.Fields("ValorICMS_ST").Value, "0"))
                    nICMS_BaseCalc_St = nICMS_BaseCalc_St + CCur(TratarNulo(.Fields("BaseCalcICMS_ST").Value, "0"))
                    .MoveNext
              Wend
              
              msk_toticms_Frete = nFrete
              msk_toticms_OutrasDesp = nOutrasDesp
              msk_toticms_Seguro = nSeguro
              msk_toticms_IPI = nIPI
              msk_toticms_BCICMSST = nICMS_BaseCalc_St
              msk_toticms_TOTICMSST = nICMS_ST
              
              .MoveFirst
              .Find ("CodigoNFEProduto=" & nIDPro)
         End With
    End If
    
AtualizarTotaisNota = True
    
Exit Function
skdjskjd:
MsgBox Err.Description & " - AtualizarTotaisNota"
End Function
Function Carregar_FormarPagamentoCb() As Boolean
'On Error GoTo sdjkskjdk




Exit Function
MsgBox Err.Description

End Function


Function CarregarCombos_UI(bUsarValorPadrao As Boolean) As Boolean
On Error GoTo skdjskjd

If Not CarragarCB_TipoOperacao(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_FormaPagamento(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_TipoEmissao(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_TipoImpDanfe(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_FinalidadeEmissao(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_ModalidadeFrete(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_RegimeTributario(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_SituacaoTribIPI(False) Then Exit Function

If Not CarragarCB_cbAmbiente(True, Form1.lojaAtual.Recordset.Fields("codigo").Value) Then Exit Function

If Not CarragarCB_Pais(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_CFOP(bUsarValorPadrao) Then Exit Function
 
If Not CarragarCB_UFLocalEmbarq(False) Then Exit Function
'If Not CarregarDadosMunicipio(bUsarValorPadrao ) Then Exit Function

If Not CarragarCB_RegimeTributarioItem(bUsarValorPadrao) Then Exit Function

If Not CarragarCB_OrigemDoProduto(bUsarValorPadrao) Then Exit Function

Dim nRegimetributario As Integer
nRegimetributario = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("regimetributario").Value), 0, Form1.lojaAtual.Recordset.Fields("regimetributario").Value)

If Not CarragarCB_SituacaoTributariaItem(IIf(nRegimetributario = 3, 1, 2), False) Then Exit Function
  
If Not CarragarCB_UF() Then Exit Function

If Not UI_DataCombo_dcCBS_IBS_CST() Then Exit Function

If Not UI_DataCombo_dcCBS_IBS_CCLASSTRIB() Then Exit Function

If Not CarragarCB_SituacaoTribPIS(False) Then Exit Function

If Not CarragarCB_SituacaoTribCofins(False) Then Exit Function


CarregarCombos_UI = True

Exit Function
skdjskjd:
MsgBox Err.Description & " - CarregarCombos_UI"
End Function

Function CarregarDadosMunicipio(rstMunicipio As ADODB.Recordset) As Boolean
On Error GoTo skdjskjd

Set cbMunicipio.RowSource = rstMunicipio
cbMunicipio.ListField = "municipio"
cbMunicipio.BoundColumn = "codigo"

'CarregarDataCombo cbEmit_CodigoMunicipio, rstMunicipio, "municipio", "codigo", "", True

CarregarDataCombo cbDEST_Municipio, rstMunicipio, "municipio", "codigo", "", True

CarregarDadosMunicipio = True

Exit Function
skdjskjd:
MsgBox Err.Description & " - CarregarDadosMunicipio"

End Function

Private Sub MaskEdBox14_Change()

End Sub
Private Function SubtituicaTrib_ValidarBaseCalc() As Boolean

On Error GoTo sjkjdsk
Dim validado As Boolean
Dim nValorBC As Currency
If IsNumeric(mskBaseCalcICMSSubst) Then
   nValorBC = mskBaseCalcICMSSubst
   If nValorBC >= 0 Then
        validado = True
   End If
End If

SubtituicaTrib_ValidarBaseCalc = validado

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function

Private Function Cofins_CalcularCofins() As Currency

On Error GoTo sjkjdsk

Dim ValorCofins As Currency

If ICMS_ValidarBaseCalc() And Confins_ValidarPerc Then
   ValorCofins = Round2(CCur(msk00_BasCalc) * (CCur(mskAliquota_COFINS) / 100), 2)

End If

Cofins_CalcularCofins = ValorCofins

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function

Private Function PIS_CalcularPIS() As Currency

On Error GoTo sjkjdsk

Dim ValorPis As Currency

If ICMS_ValidarBaseCalc() And PIS_ValidarPerc Then
   ValorPis = Round2(CCur(msk00_BasCalc) * (CCur(mskAliquota_PIS) / 100), 2)

End If

PIS_CalcularPIS = ValorPis

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function

Private Function IPI_CalcularIPI() As Currency

On Error GoTo sjkjdsk

Dim ValorIPI As Currency

If ICMS_ValidarBaseCalc() And IPI_ValidarPerc Then
   ValorIPI = Round2(CCur(msk00_BasCalc) * (CCur(mskAliquota_IPI) / 100), 2)

End If

IPI_CalcularIPI = ValorIPI

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function

Private Function ICMS_CalcularICMS() As Currency

On Error GoTo sjkjdsk

Dim ValorICMS As Currency

If ICMS_ValidarBaseCalc() And ICMS_ValidarPerc Then
   ValorICMS = Round2(CCur(msk00_BasCalc) * (CCur(msk00_AliquotaICM) / 100), 2)

End If

ICMS_CalcularICMS = ValorICMS

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function


Private Function SubtituicaTrib_CalcularICMS() As Currency

On Error GoTo sjkjdsk

Dim ValorICMSST As Currency

If SubtituicaTrib_ValidarBaseCalc() And SubtituicaTrib_ValidarPerc Then
   ValorICMSST = Round2(CCur(mskBaseCalcICMSSubst) * (CCur(mskICMSSUBTPerc) / 100), 2)

End If

SubtituicaTrib_CalcularICMS = ValorICMSST

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function
Private Function Confins_ValidarPerc() As Boolean

On Error GoTo sjkjdsk
Dim validado As Boolean
Dim nValorPerc As Currency
If IsNumeric(mskAliquota_COFINS) Then
   nValorPerc = mskAliquota_COFINS
   If nValorPerc >= 0 And nValorPerc <= 100 Then
        validado = True
   End If
End If

Confins_ValidarPerc = validado

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function



Private Function PIS_ValidarPerc() As Boolean

On Error GoTo sjkjdsk
Dim validado As Boolean
Dim nValorPerc As Currency
If IsNumeric(mskAliquota_PIS) Then
   nValorPerc = mskAliquota_PIS
   If nValorPerc >= 0 And nValorPerc <= 100 Then
        validado = True
   End If
End If

PIS_ValidarPerc = validado

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function


Private Function IPI_ValidarPerc() As Boolean

On Error GoTo sjkjdsk
Dim validado As Boolean
Dim nValorPerc As Currency
If IsNumeric(mskAliquota_IPI) Then
   nValorPerc = mskAliquota_IPI
   If nValorPerc >= 0 And nValorPerc <= 100 Then
        validado = True
   End If
End If

IPI_ValidarPerc = validado

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function
Private Function ICMS_ValidarPerc() As Boolean

On Error GoTo sjkjdsk
Dim validado As Boolean
Dim nValorPerc As Currency
If IsNumeric(msk00_AliquotaICM) Then
   nValorPerc = msk00_AliquotaICM
   If nValorPerc >= 0 And nValorPerc <= 100 Then
        validado = True
   End If
End If

ICMS_ValidarPerc = validado

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function

Private Function SubtituicaTrib_ValidarPerc() As Boolean

On Error GoTo sjkjdsk
Dim validado As Boolean
Dim nValorPerc As Currency
If IsNumeric(mskICMSSUBTPerc) Then
   nValorPerc = mskICMSSUBTPerc
   If nValorPerc >= 0 And nValorPerc <= 100 Then
        validado = True
   End If
End If

SubtituicaTrib_ValidarPerc = validado

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function


Private Sub msk00_AliquotaICM_LostFocus()
On Error GoTo skjdksj

msk00_AliquotaICM.SelLength = Len(msk00_AliquotaICM)

If Not ICMS_ValidarPerc Then
   msk00_AliquotaICM = "0"
      msk00_AliquotaICM = "0"
   MsgBox "Percentual informado inválido", vbExclamation
   
   msk00_AliquotaICM.SetFocus

Else
    msk00_ValorICM = ICMS_CalcularICMS

End If
Exit Sub
skjdksj:
MsgBox Err.Description
End Sub

Private Sub msk00_BasCalc_GotFocus()
msk00_BasCalc.SelLength = Len(msk00_BasCalc)
End Sub

Private Sub msk00_BasCalc_LostFocus()
If Not ICMS_ValidarBaseCalc Then
       msk00_BasCalc = 0
       msk00_BasCalc.SetFocus
       msk00_BasCalc = "0"
       MsgBox "Valor informado inválido", vbExclamation
 Else
        msk00_ValorICM = ICMS_CalcularICMS
 
 End If
End Sub

Private Function ICMS_ValidarBaseCalc() As Boolean

On Error GoTo sjkjdsk
Dim validado As Boolean
Dim nValorBC As Currency
If IsNumeric(msk00_BasCalc) Then
   nValorBC = msk00_BasCalc
   If nValorBC >= 0 Then
        validado = True
   End If
End If

ICMS_ValidarBaseCalc = validado

Exit Function

sjkjdsk:
MsgBox Err.Description


End Function


Private Sub msk00_ValorICM_GotFocus()
msk00_ValorICM.SelLength = Len(msk00_ValorICM)
End Sub

Private Sub mskAliquota_COFINS_GotFocus()
mskAliquota_COFINS.SelLength = Len(mskAliquota_COFINS)
End Sub

Private Sub mskAliquota_COFINS_LostFocus()
On Error GoTo skjdksj



If Not Confins_ValidarPerc Then
   mskAliquota_COFINS = "0"
   mskValorCOFINS = "0"
     
   MsgBox "Percentual informado inválido", vbExclamation
   
   mskAliquota_COFINS.SetFocus

Else
    mskValorCOFINS = Cofins_CalcularCofins

End If
Exit Sub
skjdksj:
MsgBox Err.Description
End Sub

Private Sub mskAliquota_IPI_GotFocus()
msk00_AliquotaICM.SelLength = Len(msk00_AliquotaICM)
End Sub

Private Sub mskAliquota_IPI_LostFocus()
On Error GoTo skjdksj



If Not IPI_ValidarPerc Then
   mskAliquota_IPI = "0"
   mskValorIPI = "0"
   MsgBox "Percentual informado inválido", vbExclamation
   
   mskAliquota_IPI.SetFocus

Else
    mskValorIPI = IPI_CalcularIPI

End If
Exit Sub
skjdksj:
MsgBox Err.Description
End Sub

Private Sub mskAliquota_PIS_GotFocus()
mskAliquota_PIS.SelLength = Len(mskAliquota_PIS)
End Sub

Private Sub mskAliquota_PIS_LostFocus()
On Error GoTo skjdksj



If Not PIS_ValidarPerc Then
   mskAliquota_PIS = "0"
   mskValorPIS = "0"
   MsgBox "Percentual informado inválido", vbExclamation
   
   mskAliquota_PIS.SetFocus

Else
    mskValorPIS = PIS_CalcularPIS

End If
Exit Sub
skjdksj:
MsgBox Err.Description
End Sub

Private Function ICMSST_CalcularICMSST() As Currency
On Error GoTo skjdksj

Dim valorPercST As Currency
Dim valorBcST As Currency
Dim ValorICMS As Currency

Dim ValorICMSST As Currency

If IsNumeric(mskBaseCalcICMSSubst) Then
   valorBcST = CCur(mskBaseCalcICMSSubst)
End If

If IsNumeric(msk00_ValorICM) Then
    ValorICMS = CCur(msk00_ValorICM)
End If

If IsNumeric(mskICMSSUBTPerc) Then
   valorPercST = CCur(mskICMSSUBTPerc)
End If

If IsNumeric(mskPerc_margem_valor_adic_st) Then
    nPercMVA = CCur(mskPerc_margem_valor_adic_st)
End If

ValorICMSST = Round2(((valorBcST) * (valorPercST / 100)) - ValorICMS, 2)

ICMSST_CalcularICMSST = ValorICMSST

Exit Function
skjdksj:
MsgBox Err.Description
End Function

Private Function ICMSST_CalcularBC() As Currency
On Error GoTo skjdksj

Dim valorBcST As Currency
Dim nBCICMS As Currency
Dim ValorIPI As Currency
Dim nPercMVA As Currency
If IsNumeric(msk00_BasCalc) Then
   nBCICMS = CCur(msk00_BasCalc)
End If

If IsNumeric(mskValorIPI) Then
    ValorIPI = CCur(mskValorIPI)
End If

If IsNumeric(mskPerc_margem_valor_adic_st) Then
    nPercMVA = CCur(mskPerc_margem_valor_adic_st)
End If

valorBcST = Round2((nBCICMS + ValorIPI) * (1 + (nPercMVA / 100)), 2)

ICMSST_CalcularBC = valorBcST

'mskBaseCalcICMSSubst.Text = ICMSST_CalcularBC


Exit Function
skjdksj:
MsgBox Err.Description
End Function

Private Sub mskBaseCalcICMSSubst_GotFocus()
mskBaseCalcICMSSubst.SelLength = Len(mskBaseCalcICMSSubst)
End Sub

Private Sub mskBaseCalcICMSSubst_LostFocus()
If Not SubtituicaTrib_ValidarBaseCalc Then
       mskBaseCalcICMSSubst = 0
       mskBaseCalcICMSSubst.SetFocus
       mskICMSSubst = "0"
       MsgBox "Valor informado inválido", vbExclamation
 Else
        mskICMSSubst = SubtituicaTrib_CalcularICMS
        cmdCalcularICMSST_Click
 
 End If
End Sub

Private Sub mskFrete_GotFocus()
mskFrete.SelLength = Len(mskFrete)
End Sub

Private Sub mskICMSSubst_GotFocus()
mskICMSSubst.SelLength = Len(mskICMSSubst)
End Sub

Private Sub mskICMSSubst_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    mskICMSSubst = SubtituicaTrib_CalcularICMS

End If
End Sub

Private Sub mskICMSSUBTPerc_GotFocus()
mskICMSSUBTPerc.SelLength = Len(mskICMSSUBTPerc)
 
End Sub

Private Sub mskICMSSUBTPerc_LostFocus()
If Not SubtituicaTrib_ValidarPerc Then
   mskICMSSUBTPerc = "0"
      mskICMSSubst = "0"
   MsgBox "Percentual informado inválido", vbExclamation
   
   mskICMSSUBTPerc.SetFocus

Else
    mskICMSSubst = SubtituicaTrib_CalcularICMS
    cmdCalcularICMSST_Click

End If
End Sub

Private Sub mskModalidadetBaseCalc_ST_GotFocus()
mskModalidadetBaseCalc_ST.SelLength = Len(mskModalidadetBaseCalc_ST)
End Sub

Private Sub mskModalidadetBaseCalc_ST_LostFocus()
If IsNumeric(mskModalidadetBaseCalc_ST) Then
    If Not (mskModalidadetBaseCalc_ST = "0" Or _
        mskModalidadetBaseCalc_ST = "1" Or _
        mskModalidadetBaseCalc_ST = "2" Or _
        mskModalidadetBaseCalc_ST = "3" Or _
        mskModalidadetBaseCalc_ST = "4") Then
          mskModalidadetBaseCalc_ST = "0"
  
          MsgBox "Informação digitada inválida - valores possível (0/1/2/3/4)", vbInformation
                  
    End If
Else
  mskModalidadetBaseCalc_ST = "0"
  
  MsgBox "Informação digitada inválida - valores possível (0/1/2/3/4)", vbInformation
End If
End Sub

Private Sub mskPerc_margem_valor_adic_st_GotFocus()
mskPerc_margem_valor_adic_st.SelLength = Len(mskPerc_margem_valor_adic_st)
End Sub

Private Sub mskPerc_margem_valor_adic_st_LostFocus()
cmdCalcularICMSST_Click
End Sub

Private Sub mskSeguro_GotFocus()
mskSeguro.SelLength = Len(mskSeguro)
End Sub

Private Sub mskValorCOFINS_GotFocus()
mskValorCOFINS.SelLength = Len(mskValorCOFINS)
End Sub

Private Sub mskValorIPI_GotFocus()
mskValorIPI.SelLength = Len(mskValorIPI)
End Sub

Private Sub mskValorPIS_GotFocus()
mskValorPIS.SelLength = Len(mskValorPIS)
End Sub

Private Sub OpNota_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub opSequencial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Option1_Click()

End Sub

Private Sub Option1_KeyPress(KeyAscii As Integer)

End Sub

Private Sub opUnificacao_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Picture1_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
If Shift = 7 Then
    
End If
End Sub

Private Sub Picture1_MouseUp(Button As Integer, Shift As Integer, X As Single, y As Single)
MsgBox "up"
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo kjfkdjk
    
If SSTab1.Tab = 3 Then
    dbgItens_RowColChange 0, 0
End If

Exit Sub

kjfkdjk:
MsgBox Err.Description

End Sub



Private Sub txtCodigoNota_GotFocus()
On Error GoTo skjdsk

If opSequencial.Value Then

    Dim bGerarPorData As Boolean
    
    If IIf(IsNull(Form1.lojaAtual.Recordset!TipoResetSequencialVenda), 0, Form1.lojaAtual.Recordset!TipoResetSequencialVenda) = 1 Then
       bGerarPorData = True
    End If
    
    txtIndiceSequenciamento = Atendimento_VerificarIndiceSequenciamento(getDaoNFE, bGerarPorData, date)
    
    nIndiceSequenciamentoPadrao = txtIndiceSequenciamento
Else
   txtIndiceSequenciamento = ""
End If

Exit Sub
skjdsk:
MsgBox Err.Description
End Sub

Private Sub txtCodigoNota_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtDEST_Bairro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskDEST_CEP_GotFocus()
mskDEST_CEP.Mask = "99999999"
End Sub

Private Sub mskDEST_CEP_KeyPress(KeyAscii As Integer)
On Error GoTo KSJDKSJK

If KeyAscii = 13 Then
    If Len(Trim(mskDEST_CEP)) > 0 And mskDEST_CEP <> "__.___-___" Then
        Dim clRetorno As Collection
        Set clRetorno = CEP_Consultar(DeixarSomenteNumero(mskDEST_CEP))
        With clRetorno
             If .Count > 0 Then
                 If MsgBox("Atualizar o endereço com os dados do CEP?", vbQuestion + vbYesNo) = vbYes Then
                     txtDEST_Endereco = Trim(clRetorno("logradouro"))
                     txtDEST_Bairro = Trim(clRetorno("bairro"))
                     cbDEST_UF.BoundText = clRetorno("UF")
                     
                      ''Set cbDEST_Municipio.RowSource = CarregarMunicipio(cbDEST_UF, clRetorno("CODMUNICIPIO"))
                      cbDEST_UF_LostFocus
                     'TXTDEST_ = clRetorno("MUNICIPIO")
                     'cbDEST_Municipio = clRetorno("MUNICIPIO")
                     
                     
                     cbDEST_Municipio.BoundText = clRetorno("CODMUNICIPIO")
                 
                 End If
                 SendKeys "{tab}"
             Else
                MsgBox "O cep não foi localizado", vbExclamation
             End If
        End With
    End If
End If
 
Exit Sub
KSJDKSJK:
MsgBox Err.Description
End Sub

Private Sub mskDEST_CEP_LostFocus()
mskDEST_CEP.Mask = ""

If mskDEST_CEP = "__.___-___" Then
   mskDEST_CEP = ""
End If


End Sub

Private Sub txtDEST_Compl_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskDEST_CPFCNPJ_GotFocus()
If cbDEST_TipoId = "CPF" Then
  mskDEST_CPFCNPJ.Mask = "999.999.999-99"
ElseIf cbDEST_TipoId = "CNPJ" Then
    mskDEST_CPFCNPJ.Mask = "99.999.999/9999-99"
Else
    mskDEST_CPFCNPJ.Mask = ""
End If




End Sub

Private Sub mskDEST_CPFCNPJ_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub mskDEST_CPFCNPJ_LostFocus()
mskDEST_CPFCNPJ.Mask = ""
End Sub

Private Sub txtDEST_Email_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtDEST_Endereco_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtDEST_IE_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtDEST_Nome_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtDEST_Num_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtDEST_Suframa_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtEmit_NomeFantasia_Change()

End Sub

Private Sub txtNCM_Change()
txtNCM.SelLength = Len(txtNCM)
End Sub

Private Sub txtNome_Change()
txtNome.SelLength = Len(txtNome)
End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub txtNumero_LostFocus()
On Error GoTo skdjskjd
    If Not IsNumeric(txtNumero) Then
        MsgBox "Campo inválido . Esperado [999999999]", vbExclamation
        txtNumero = "0"
    Else
        If Trim(txtNumero) <> "0" Then
            If getDaoNFE.GerarResultSet("select 1 from nfe_ide ide inner join nfe_emit emit on emit.codigonfe=ide.codigonfe where emit.cnpj='" & Form1.lojaAtual.Recordset.Fields("cnpj").Value & "' and ide.NumeroNotaFiscal='" & txtNumero & "' and serie ='" & txtSerie & "' and ide.codigoNFe<>" & rstNfe_IDE.Fields("CodigoNFE").Value).RecordCount > 0 Then
                MsgBox "O numero informado ja esta sendo usado em outra nota", vbExclamation
                txtNumero = "0"
            End If
        End If
    End If



Exit Sub
skdjskjd:
MsgBox Err.Description

End Sub

Private Sub txtPesoBruto_LostFocus()
If Not IsNumeric(txtPesoBruto) And Len(Trim(txtPesoBruto)) > 0 Then
   MsgBox "Informe uma peso bruto válido"
   txtPesoBruto = "0"
End If
End Sub

Private Sub txtPesoLiq_LostFocus()
If Not IsNumeric(txtPesoLiq) And Len(Trim(txtPesoLiq)) > 0 Then
   MsgBox "Informe uma peso liquido válido"
   txtPesoLiq = "0"
End If
End Sub

Private Sub txtQtVol_LostFocus()
If Not IsNumeric(txtQtVol) Then
   txtQtVol = "1"
End If
End Sub

Private Sub txtSerie_LostFocus()
On Error GoTo skdjskjd

If Not IsNumeric(txtSerie) Or Not (Len(Trim(txtSerie)) >= 1 And Len(Trim(txtSerie)) <= 3) Then
    MsgBox "Campo inválido. Esperado [Serie normal 0-889 /  Avulsa Fisco 890-899  / SCAN 900-999]", vbExclamation
    txtSerie = "0"
End If

Exit Sub
skdjskjd:
MsgBox Err.Description
End Sub

Function IniciarNFE(nCodigoNota As Double, Optional cTipoCodigo As String, Optional nIndice As Double) As Boolean
On Error GoTo skdjskjd

If nPercPrecoMeiaNota > 0 Or nPercQtMeiaNota > 0 And bMeiaNota Then
   Dim cCodigoNovoOrcamento As String
   Dim nCodigoUnificacao As Double
   If opUnificacao.Value Then
       nCodigoNota = NFe_Unificacao_PegarNota(nCodigoNota)
   End If
   
   cCodigoNovoOrcamento = PreparaMeiaNota(Form1.lojaAtual.Recordset!Codigo, nCodigoNota, nPercQtMeiaNota, nPercPrecoMeiaNota)
   nPercPrecoMeiaNota = 0
   nPercQtMeiaNota = 0
   bMeiaNota = False
   bRateioNota = False
   bDefazerRateio = False
   OpNota.Value = True
   txtIndiceSequenciamento = ""
   If Len(Trim(cCodigoNovoOrcamento)) > 0 Then
      nCodigoNota = CDbl(cCodigoNovoOrcamento)
      txtCodigoNota = nCodigoNota
      bMeiaNota = True
   End If
End If


If cTipoCodigo = "Nota" Then
    If getDaoNFE.GerarResultSet("SELECT 1 FROM DADOSORC WHERE CODIGO=" & nCodigoNota & " AND (ISNULL(RECEBIDO,'') in ('S','O') OR ISNULL(RECEBIDO,'')='G')  ").RecordCount = 0 Then
       MsgBox "Codigo informado não localizado", vbExclamation
       Exit Function
    End If
ElseIf cTipoCodigo = "Unificacao" Then
        
        'Dim nCodigoUnificacao As double '
        
        nCodigoUnificacao = nCodigoNota
        
        nCodigoNota = NFe_Unificacao_PegarNota(nCodigoUnificacao)
        
        If nCodigoNota = 0 Then
            MsgBox "Codigo da Unificacao Não localizado", vbExclamation
            Exit Function
        End If
        
End If

If Not CarregarCombos_UI(True) Then Exit Function

If Not getDaoNFE.IniciarTransaction Then Exit Function
'getDaoNFE.GetObjetoConexao.IsolationLevel = adXactReadCommitted

Set rstNfe_IDE = getDaoNFE.Gerar_ResultSet_Editaval("select * from Nfe_ide where NumeroNotaSistema=" & nCodigoNota & (IIf(Not bPesquisaFeitoListagemNFE, " and signaturevalue is null ", "")), adOpenStatic, adLockBatchOptimistic)

If rstNfe_IDE.RecordCount = 0 Then
   Dim clDadosNFEPadrao As New Collection
   Dim rstDadosNotaSistema As New ADODB.Recordset
   Set rstDadosNotaSistema = DadosNotaSistema(nCodigoNota)
   
   rstNfe_IDE.AddNew
   rstNfe_IDE.Fields("codigonfe").Value = GerarNovoCodigoTabela(getDaoNFE.GetObjetoConexao.ConnectionString, "NFE_IDE")
   rstNfe_IDE.Fields("NumeroNotaSistema").Value = nCodigoNota
   rstNfe_IDE.Fields("TipoAmbiente").Value = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_ambiente").Value), 1, Form1.lojaAtual.Recordset.Fields("nfe_ambiente").Value)
   rstNfe_IDE.Fields("UFFatorGerador").Value = Left(IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_uf").Value), 1, Form1.lojaAtual.Recordset.Fields("nfe_uf").Value), 2)
   rstNfe_IDE.Fields("MunicipioFatorGerador").Value = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_municipio_fg").Value), 1, Form1.lojaAtual.Recordset.Fields("nfe_municipio_fg").Value)
   
   rstNfe_IDE.Fields("Emissao").Value = IIf(IsNull(rstDadosNotaSistema.Fields("data").Value), "", CDate(rstDadosNotaSistema.Fields("data").Value & " " & Format(Time, "hh:mm")))
   rstNfe_IDE.Fields("DataSaida").Value = date & " " & Format(Time, "hh:mm")
    
   rstNfe_IDE.Fields("HoraSaida").Value = Time
   rstNfe_IDE.Fields("TipoOperacao").Value = NFe_TipoOperacaoPadrao
   rstNfe_IDE.Fields("TipoImpressoDanfe").Value = NFe_TipoImpDanfePadrao
   rstNfe_IDE.Fields("TipoEmissaoNFE").Value = NFe_TipoEmissaoPadrao
   rstNfe_IDE.Fields("FinalidadeEmissao").Value = NFE_FinalidadeEmissaoPadrao
   rstNfe_IDE.Fields("idPagamento").Value = NFE_FormaPagamentoPadrao
   rstNfe_IDE.Fields("versaoProcessoEmissao").Value = "2.0"
   'Set clDadosNFEPadrao = DadosPadrao_NFE(Form1.lojaAtual.Recordset!Codigo)
   rstNfe_IDE.Fields("NaturezaOperacao").Value = NFe_NaturezaOperacao(nCodigoNota)  ' IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_natureza_op").Value), "VENDAS DENTRO DO ESTADO", Form1.lojaAtual.Recordset.Fields("nfe_natureza_op").Value)
   rstNfe_IDE.Fields("serie").Value = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_serie").Value), "1", Form1.lojaAtual.Recordset.Fields("nfe_serie").Value)
   rstNfe_IDE.Fields("MODELO").Value = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("nfe_modelo").Value), "55", Form1.lojaAtual.Recordset.Fields("nfe_modelo").Value)
   rstNfe_IDE.Fields("NumeroNotaFiscal").Value = "0"
   rstNfe_IDE.Fields("VersaoDoLayOut").Value = NFE_VersaoDoLayOut(Form1.lojaAtual.Recordset!Codigo)
   
   rstNfe_IDE.UpdateBatch adAffectAllChapters
   
End If

If Not CarregarDadosMunicipio(CarregarMunicipios(NFE_SiglaUF(rstNfe_IDE.Fields("UFFatorGerador").Value))) Then Exit Function

IniciarNFE = True

Exit Function
skdjskjd:
MsgBox Err.Description & " - IniciarNFE"
Resume Next
End Function
Function NFe_Unificacao_PegarNota(nCodigoUnificacao As Double) As Double
On Error GoTo dksdksjk
Dim nUnificacao_NotaPrincipal As Double

Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDaoNFE.GerarResultSet("select notaprincipal from dadosunificacao where docgerado=" & nCodigoUnificacao)

If rstTmp.RecordCount > 0 Then
   nUnificacao_NotaPrincipal = rstTmp.Fields("notaprincipal").Value
End If


NFe_Unificacao_PegarNota = nUnificacao_NotaPrincipal

Exit Function
dksdksjk:
MsgBox Err.Description & " - NFe_Unificacao_PegarNota"
End Function
Function CarragarCB_SituacaoTribIPI(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbSituacaoTribIPI, _
getDaoNFE.GerarResultSet("select codigo, '('+ codigo+') - ' + nome nome from NFE_PROD_SituacaoIPI"), _
"nome", _
"codigo", _
1, bCarregarValorPadrao

CarragarCB_SituacaoTribIPI = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_SituacaoTribIPI"

End Function
Function CarragarCB_SituacaoTribPIS(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbSituacaoTribPIS, _
getDaoNFE.GerarResultSet("select id codigo, '('+ cast(id as varchar) +') - ' + descricao nome from NFE_pis_cst"), _
"nome", _
"codigo", _
1, bCarregarValorPadrao

CarragarCB_SituacaoTribPIS = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_SituacaoTribPIS"

End Function

Function CarragarCB_SituacaoTribCofins(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbSituacaoTribCOFINS, _
getDaoNFE.GerarResultSet("select id codigo, '('+ cast(id as varchar)+') - ' + descricao nome from NFE_cofins_cst"), _
"nome", _
"codigo", _
1, bCarregarValorPadrao

CarragarCB_SituacaoTribCofins = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_SituacaoTribCofins"

End Function

Function CarragarCB_RegimeTributario(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

'CarregarDataCombo _
'cbEmit_RegimeTributario, _
'getDaoNFE.GerarResultSet("select * from NFE_RegimeTributario"), _
'"nome", _
'"codigo", _
'1, bCarregarValorPadrao

CarragarCB_RegimeTributario = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_RegimeTributario"

End Function
Function CarragarCB_cbAmbiente(bCarregarValorPadrao As Boolean, nCodigoLoja As Integer) As Boolean
On Error GoTo kdfjdkjk

CarregarDataCombo _
cbAmbiente, _
getDaoNFE.GerarResultSet("select * from NFE_TipoAmbiente"), _
"nome", _
"codigo", _
1, NFE_AmbientePadrao(nCodigoLoja)

CarragarCB_cbAmbiente = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_cbAmbiente"

End Function


Function CarragarCB_Pais(bCarregarValorPadrao As Boolean) As Boolean
On Error GoTo kdfjdkjk

'CarregarDataCombo cbEmit_Pais, getDaoNFE.GerarResultSet("select * from NFE_Pais"), "nome", "codigo", 1, bCarregarValorPadrao

CarregarDataCombo cbDEST_Pais, getDaoNFE.GerarResultSet("select * from NFE_Pais"), "nome", "codigo", 1, bCarregarValorPadrao

CarragarCB_Pais = True

Exit Function
kdfjdkjk:
MsgBox Err.Description & " - CarragarCB_Pais"

End Function





Function CarregarDadosItemNota() As Boolean
On Error GoTo SDJKSJ
bCarregandoItem = True
If Not CarregarItemNota_DadosItem() Then Exit Function
bCarregandoItem = False


'If Not CarregarItemNota_DadosTributo() Then Exit Function

CarregarDadosItemNota = True

Exit Function
SDJKSJ:
MsgBox Err.Description

End Function


Function CarregarItemNota_DadosItem() As Boolean
On Error GoTo SDJKSJ
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource

SetarDataSourceCampos Me, dbgItens.DataSource, "FRAME_PROD_ITEM"
rstTmp.UpdateBatch adAffectAll
If rstTmp.AbsolutePosition > 0 Then
    txtValorBrutoCom = rstTmp.Fields("QtdComercial").Value * rstTmp.Fields("ValorUnitComercial").Value
    txtValorBrutoTrib = rstTmp.Fields("QtdTributaval").Value * rstTmp.Fields("ValorUnitTributario").Value
    'CarragarCB_SituacaoTributariaItem CInt(cbRegimeTributario.BoundText), False
    'cbSituacaoTributaria.BoundText = rstTmp.Fields("situacaotributaria").Value

Else
    txtValorBrutoCom = 0
    txtValorBrutoTrib = 0
End If

'cbCbsCst_LostFocus

If IsNumeric(cbRegimeTributario.BoundText) Then
   'CarragarCB_SituacaoTributariaItem CInt(cbRegimeTributario.BoundText), False
Else
    'Set cbSituacaoTributaria.RowSource = Nothing
End If
   

CarregarItemNota_DadosItem = True

Exit Function
SDJKSJ:
MsgBox Err.Description & " - CarregarItemNota_DadosItem"

End Function

Function CarregarItemNota_DadosTributo() As Boolean
On Error GoTo SDJKSJ
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource

If rstTmp.AbsolutePosition > 0 Then
    If rstTmp.Fields("TipoImposto").Value = 1 Then
        opICMS.Value = True
        opISSQM.Value = False
    Else
        opICMS.Value = False
        opISSQM.Value = True
    End If

    
    
    If Not SetarDataSourceCampos(Me, rstTmp, "FRAME_PROD_TRIBUTO") Then Exit Function
    
    CarragarCB_SituacaoTributariaItem CInt(cbRegimeTributario.BoundText), False
       
    '//cbRegimeTributario.BoundText = rstTmp.Fields("regimetributario").v
    'Set rstTmp = dbgItens.DataSource
    'If rstTmp.AbsolutePosition > 0 Then
       ' Dim rstDadosImposto As New ADODB.Recordset
       ' Set rstDadosImposto = NFE_ICMS_Consultar(rstTmp.Fields("CodigoNFEProduto").Value, rstTmp.Fields("RegimeTributario").Value, rstTmp.Fields("SituacaoTributaria").Value)
        'If cbRegimeTributario.BoundText = "00" Then
        '    InicializarUI_ModalidadeDeterBC "cb00_ModalidadeDeterBC"
        'End If
        
       ' SetarDataSourceCampos Me, rstDadosImposto, "FRAME_TRIB_" & rstTmp.Fields("RegimeTributario").Value & "_" & rstTmp.Fields("SituacaoTributaria").Value
        
        'SetarDataSourceCampos Me, NFE_IPI_Consultar(rstTmp.Fields("CodigoNFEProduto").Value), "FRAME_IPI"
        
    'End If
End If

CarregarItemNota_DadosTributo = True

Exit Function
SDJKSJ:
MsgBox Err.Description & " - CarregarItemNota_DadosTributo"

End Function

Function CarregarDadosNFe_UI_Cancelamento(nCodigoNFE As Double) As Boolean
On Error GoTo kksjk

Set rstNfe_Cancelamento = getDaoNFE.Gerar_ResultSet_Editaval("SELECT * FROM NFE_Cancelamento WHERE isnull(ProtocoloDeCancelamento,'')<>'' and  CODIGONFE=" & nCodigoNFE, adOpenStatic, adLockBatchOptimistic)
    
CarregarDadosNFe_UI_Cancelamento = True

Exit Function
kksjk:
MsgBox Err.Description

End Function



Function PreparaMeiaNota(nLoja As Integer, nCodigoOrcamento As Double, nReducaoQt As Currency, nReducaoPreco As Currency, Optional nUnificacao As Double) As String
On Error GoTo kksjk

Dim cmd As New ADODB.Command

cmd.ActiveConnection = getDao.GetObjetoConexao
If nUnificacao = 0 Then
    cmd.CommandType = adCmdStoredProc
    cmd.CommandText = "AjustarOrc"
    cmd.Parameters.Append cmd.CreateParameter("loja", adInteger, adParamInput, , nLoja)
    cmd.Parameters.Append cmd.CreateParameter("codigoorc", adBigInt, adParamInput, , nCodigoOrcamento)
    cmd.Parameters.Append cmd.CreateParameter("percqt", adCurrency, adParamInput, , nReducaoQt)
    cmd.Parameters.Append cmd.CreateParameter("percpreco", adCurrency, adParamInput, , nReducaoPreco)
    cmd.Parameters.Append cmd.CreateParameter("@codigoNotaRateio", adCurrency, adParamInput, , 0)
    cmd.Parameters.Append cmd.CreateParameter("cCodigoOrc", adVarChar, adParamOutput, 20)
    cmd.Execute
Else
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = getDaoNFE.GerarResultSet("select nota from notasunificadas where docgerado=" & nUnificacao)
    With rstTmp
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
                cmd.CommandType = adCmdStoredProc
                cmd.CommandText = "AjustarOrc"
                cmd.Parameters.Append cmd.CreateParameter("loja", adInteger, adParamInput, , nLoja)
                cmd.Parameters.Append cmd.CreateParameter("codigoorc", adBigInt, adParamInput, , .Fields("nota").Value)
                cmd.Parameters.Append cmd.CreateParameter("percqt", adCurrency, adParamInput, , nReducaoQt)
                cmd.Parameters.Append cmd.CreateParameter("percpreco", adCurrency, adParamInput, , nReducaoPreco)
                cmd.Parameters.Append cmd.CreateParameter("cCodigoOrc", adVarChar, adParamOutput, 20)
                cmd.Execute
         
               .MoveNext
            Wend
         End If
    End With
End If

PreparaMeiaNota = cmd.Parameters("cCodigoOrc").Value

Exit Function
kksjk:
MsgBox Err.Description & " - PreparaMN"

End Function


Function NFe_NaturezaOperacao(NumeroNotaSistema As Double) As String
On Error GoTo kksjk
Dim NaturezaOP As String
Dim rstDadosOrc  As New ADODB.Recordset
Dim cfop As String
Dim UF As String
Set rstDadosOrc = getDaoNFE.GerarResultSet("select isnull(d.nota_cfop,'') nota_cfop , c.uf from dadosorc d , clientes c where cast(c.codigo as varchar)=d.codcliente and d.codigo=" & NumeroNotaSistema)
If rstDadosOrc.RecordCount > 0 Then
cfop = Trim(IIf(IsNull(rstDadosOrc.Fields("nota_cfop").Value), "5.102", rstDadosOrc.Fields("nota_cfop").Value))
UF = Trim(IIf(IsNull(rstDadosOrc.Fields("nota_cfop").Value), "", rstDadosOrc.Fields("uf").Value))

If cfop = "" Then
    If LTrim(RTrim(UF)) = "EX" Then
        NaturezaOP = "VENDAS PARA O EXTERIOR"
        
   ElseIf LCase(LTrim(RTrim(UF))) = LCase(LTrim(RTrim(Form1.lojaAtual.Recordset!estado))) Then
          NaturezaOP = "VENDAS DENTRO DO ESTADO"
   Else
        NaturezaOP = "VENDA PARA OUTRO ESTADO"
    End If
Else

If cfop Like "5.10*" Or cfop Like "5.11*" Or cfop Like "5.12*" Then
    NaturezaOP = "VENDAS DENTRO DO ESTADO"
ElseIf cfop Like "5.15*" Then
    NaturezaOP = "TRANSFERENCIA DENTRO DO ESTADO"
ElseIf cfop Like "5.20*" Or cfop Like "5.21*" Then
    NaturezaOP = "DEVOLUCAO DENTRO DO ESTADO"
    
ElseIf cfop Like "6.10*" Or cfop Like "6.11*" Or cfop Like "6.12*" Then
    NaturezaOP = "VENDAS PARA OUTRO ESTADO"
ElseIf cfop Like "6.15*" Then
    NaturezaOP = "TRANSFERENCIA PARA OUTRO ESTADO"
ElseIf cfop Like "6.20*" Or cfop Like "6.21*" Then
    NaturezaOP = "DEVOLUCAO PARA OUTRO ESTADO"
    
ElseIf cfop Like "7.10*" Or cfop Like "7.11*" Or cfop Like "7.12*" Then
    NaturezaOP = "VENDAS PARA O EXTERIOR"
ElseIf cfop Like "7.15*" Then
    NaturezaOP = "TRANSFERENCIA PARA O EXTERIOR"
ElseIf cfop Like "7.20*" Or cfop Like "7.21*" Then
    NaturezaOP = "DEVOLUCAO PARA O EXTERIOR"
Else
    NaturezaOP = "OUTRAS OPERACOES"
End If
End If
Else
    NaturezaOP = "VENDA DENTRO DO ESTADO"
End If

NFe_NaturezaOperacao = NaturezaOP

Exit Function
kksjk:
MsgBox Err.Description & " - NFe_NaturezaOperacao"

End Function


Function UI_DataCombo_dcCBS_IBS_CST() As Boolean
On Error GoTo kdjskdjsk
Dim rstCst As New ADODB.Recordset

Set rstCst = getDaoNFE().GerarResultSet(" select '0' cst,'<SELECIONE>' DESCRICAO UNION select cst,'[ ' +  cst +' ] ' + descricao descricao from cbs_ibs_cst order by cst ")

CarregarDataCombo _
cbCbsCst, _
rstCst, _
"descricao", _
"cst", _
"0", True



UI_DataCombo_dcCBS_IBS_CST = True

Exit Function
kdjskdjsk:
MsgBox Err.Description
End Function


Private Function UI_DataCombo_dcCBS_IBS_CCLASSTRIB() As Boolean
On Error GoTo kjdksjdk
 
 
 CarregarDataCombo _
cbCsbClass, _
getDaoNFE().GerarResultSet("select '0' cclasstrib,'<SELECIONE>' DESCRICAO union  select cclasstrib,'[ ' + cclasstrib  +' ] ' +  descricao from cbs_ibs_cst_cclasstrib  order by cclasstrib"), _
"descricao", _
 "cclasstrib", _
"0", True
 

UI_DataCombo_dcCBS_IBS_CCLASSTRIB = True
Exit Function
kjdksjdk:
MsgBox Err.Description
End Function


Private Sub cbCsbClass_LostFocus()
On Error GoTo sdskjdjk
If rstNfe_Prod.AbsolutePosition > 0 Then


    'rstNfe_Prod!cClassTrib = cbCsbClass.BoundText
    'rstNfe_Prod.UpdateBatch adAffectAll
    
End If
Exit Sub
sdskjdjk:
MsgBox Err.Description

End Sub
