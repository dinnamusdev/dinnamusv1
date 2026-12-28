VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "msadodc.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmvendedor 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Vendedor"
   ClientHeight    =   6885
   ClientLeft      =   4350
   ClientTop       =   2850
   ClientWidth     =   8190
   DrawMode        =   12  'Nop
   Icon            =   "frmvendedor2.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6885
   ScaleWidth      =   8190
   StartUpPosition =   2  'CenterScreen
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.Frame Frame3 
      Height          =   6735
      Left            =   6915
      TabIndex        =   5
      Top             =   75
      Width           =   1335
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   100
         Picture         =   "frmvendedor2.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   5175
         Width           =   1095
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "&Apagar - F4"
         Height          =   765
         Left            =   100
         Picture         =   "frmvendedor2.frx":28FC
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   3570
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Gravar - F3"
         Height          =   765
         Left            =   100
         Picture         =   "frmvendedor2.frx":3572
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   1965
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
         Left            =   120
         Picture         =   "frmvendedor2.frx":3FE6
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Height          =   6570
         Left            =   45
         TabIndex        =   6
         Top             =   120
         Width           =   1260
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "frmvendedor2.frx":4BA5
      Height          =   1485
      Left            =   75
      TabIndex        =   0
      Top             =   90
      Width           =   6765
      _ExtentX        =   11933
      _ExtentY        =   2619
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
         DataField       =   "codigo"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   615,118
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   5504,882
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc datPrimaryRs 
      Height          =   345
      Left            =   4020
      Top             =   1140
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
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
      RecordSource    =   "select * from vendedor WHERE CODIGO=NULL"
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
   Begin TabDlg.SSTab SSTab1 
      Height          =   5145
      Left            =   30
      TabIndex        =   7
      Top             =   1680
      Width           =   6870
      _ExtentX        =   12118
      _ExtentY        =   9075
      _Version        =   393216
      TabHeight       =   520
      TabCaption(0)   =   "Geral"
      TabPicture(0)   =   "frmvendedor2.frx":4BC0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Faixa de Comissão"
      TabPicture(1)   =   "frmvendedor2.frx":4BDC
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame4"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Comissão/Formas/Pagto"
      TabPicture(2)   =   "frmvendedor2.frx":4BF8
      Tab(2).ControlEnabled=   0   'False
      Tab(2).ControlCount=   0
      Begin VB.Frame Frame4 
         Caption         =   "Faixas de Comissionamento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4095
         Left            =   -74835
         TabIndex        =   29
         Top             =   570
         Width           =   6555
         Begin VB.CommandButton cmdApagarTodasFaixas 
            Caption         =   "Remover &Todas as Faixa"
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
            Left            =   2610
            TabIndex        =   43
            Top             =   3105
            Width           =   2580
         End
         Begin VB.CommandButton cmdExclurFaixa 
            Caption         =   "&Remover Faixa"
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
            Left            =   150
            TabIndex        =   42
            Top             =   3105
            Width           =   2445
         End
         Begin VB.CommandButton cmdImportarFaixas 
            Caption         =   "&Importar"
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
            Left            =   4350
            TabIndex        =   39
            Top             =   3585
            Width           =   855
         End
         Begin MSDataListLib.DataCombo dcVendedores 
            Height          =   315
            Left            =   2145
            TabIndex        =   38
            Top             =   3600
            Width           =   2220
            _ExtentX        =   3916
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin VB.CommandButton cmdIncluirFaixa 
            Caption         =   "&Incluir Faixa"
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
            Left            =   3465
            TabIndex        =   35
            Top             =   540
            Width           =   1860
         End
         Begin MSMask.MaskEdBox mskValorInicial 
            Height          =   330
            Left            =   180
            TabIndex        =   32
            Top             =   540
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "R$#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Frame Frame5 
            Height          =   30
            Left            =   0
            TabIndex        =   30
            Top             =   960
            Width           =   6435
         End
         Begin MSDataGridLib.DataGrid dbgFaixas 
            Height          =   1740
            Left            =   150
            TabIndex        =   37
            Top             =   1350
            Width           =   5040
            _ExtentX        =   8890
            _ExtentY        =   3069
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
            ColumnCount     =   4
            BeginProperty Column00 
               DataField       =   "Faixa"
               Caption         =   "Faixa"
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
               DataField       =   "ValorInicial"
               Caption         =   "Valor Inicial"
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
            BeginProperty Column02 
               DataField       =   "ValorFinal"
               Caption         =   "Valor Final"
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
            BeginProperty Column03 
               DataField       =   "Percentual"
               Caption         =   "Percentual"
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
                  ColumnWidth     =   494,929
               EndProperty
               BeginProperty Column01 
                  Alignment       =   1
                  ColumnWidth     =   1425,26
               EndProperty
               BeginProperty Column02 
                  Alignment       =   1
                  ColumnWidth     =   1440
               EndProperty
               BeginProperty Column03 
                  Alignment       =   1
                  ColumnWidth     =   929,764
               EndProperty
            EndProperty
         End
         Begin MSMask.MaskEdBox mskValorFinal 
            Height          =   330
            Left            =   1275
            TabIndex        =   33
            Top             =   540
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "R$#,##0.00;(R$#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskPercentual 
            Height          =   330
            Left            =   2370
            TabIndex        =   34
            Top             =   540
            Width           =   1080
            _ExtentX        =   1905
            _ExtentY        =   582
            _Version        =   393216
            Format          =   "##0.00;(##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label Label6 
            Caption         =   "[Enter] Alterar Valores"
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
            Left            =   165
            TabIndex        =   44
            Top             =   1080
            Width           =   2055
         End
         Begin VB.Label Label5 
            Caption         =   "Importar Faixas do Usuário"
            Height          =   285
            Left            =   135
            TabIndex        =   41
            Top             =   3660
            Width           =   2055
         End
         Begin VB.Label Label4 
            Caption         =   "Percentual"
            Height          =   240
            Left            =   2385
            TabIndex        =   40
            Top             =   300
            Width           =   915
         End
         Begin VB.Label Label3 
            Caption         =   "Valor Final"
            Height          =   240
            Left            =   1290
            TabIndex        =   36
            Top             =   300
            Width           =   915
         End
         Begin VB.Label Label2 
            Caption         =   "Valor Inicial"
            Height          =   240
            Left            =   195
            TabIndex        =   31
            Top             =   300
            Width           =   915
         End
      End
      Begin VB.Frame Frame1 
         ForeColor       =   &H00000000&
         Height          =   4635
         Left            =   45
         TabIndex        =   8
         Top             =   420
         Width           =   6720
         Begin VB.TextBox txtFields 
            DataField       =   "motivo"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Index           =   4
            Left            =   2040
            TabIndex        =   20
            Top             =   2040
            Width           =   4605
         End
         Begin VB.CheckBox chkFields 
            DataField       =   "bloqueia"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Index           =   3
            Left            =   2040
            TabIndex        =   19
            Top             =   1425
            Width           =   540
         End
         Begin VB.TextBox txtFields 
            DataField       =   "comissao"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Index           =   2
            Left            =   2040
            TabIndex        =   18
            Top             =   1095
            Width           =   1050
         End
         Begin VB.TextBox txtFields 
            DataField       =   "nome"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Index           =   1
            Left            =   2040
            TabIndex        =   17
            Top             =   675
            Width           =   4560
         End
         Begin VB.TextBox txtFields 
            DataField       =   "codigo"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Index           =   0
            Left            =   2040
            Locked          =   -1  'True
            TabIndex        =   16
            Top             =   240
            Width           =   1005
         End
         Begin VB.TextBox txtFields 
            DataField       =   "senha"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            IMEMode         =   3  'DISABLE
            Index           =   3
            Left            =   2040
            PasswordChar    =   "*"
            TabIndex        =   15
            Top             =   2385
            Width           =   1260
         End
         Begin VB.TextBox txtFields 
            Height          =   285
            IMEMode         =   3  'DISABLE
            Index           =   5
            Left            =   4200
            PasswordChar    =   "*"
            TabIndex        =   14
            Top             =   2370
            Width           =   1215
         End
         Begin VB.TextBox txtFields 
            Height          =   285
            IMEMode         =   3  'DISABLE
            Index           =   6
            Left            =   4185
            PasswordChar    =   "*"
            TabIndex        =   13
            Top             =   2370
            Width           =   1215
         End
         Begin VB.CheckBox chkFields 
            DataField       =   "SolicitarSenhaVendedor"
            DataSource      =   "datPrimaryRS"
            Height          =   285
            Index           =   0
            Left            =   2040
            TabIndex        =   12
            Top             =   1710
            Width           =   3375
         End
         Begin VB.Frame FraBio 
            Caption         =   "Biometria"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1530
            Left            =   1860
            TabIndex        =   10
            Top             =   2970
            Width           =   3855
            Begin VB.CommandButton cmdBiometria 
               BackColor       =   &H00C0C0C0&
               Caption         =   "&Capturar Digital"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1095
               Left            =   225
               MaskColor       =   &H00000000&
               Picture         =   "frmvendedor2.frx":4C14
               Style           =   1  'Graphical
               TabIndex        =   11
               Top             =   255
               Width           =   1935
            End
            Begin VB.Image Image1 
               Height          =   1080
               Left            =   2190
               Picture         =   "frmvendedor2.frx":6E1E
               Stretch         =   -1  'True
               Top             =   270
               Visible         =   0   'False
               Width           =   1485
            End
            Begin VB.Line Line1 
               BorderColor     =   &H000000FF&
               BorderWidth     =   5
               Visible         =   0   'False
               X1              =   3300
               X2              =   2625
               Y1              =   435
               Y2              =   1185
            End
            Begin VB.Shape Shape1 
               BorderColor     =   &H000000FF&
               BorderWidth     =   5
               Height          =   1035
               Left            =   2310
               Shape           =   3  'Circle
               Top             =   300
               Visible         =   0   'False
               Width           =   1320
            End
         End
         Begin VB.Frame Frame2 
            Height          =   60
            Left            =   0
            TabIndex        =   9
            Top             =   2775
            Width           =   6615
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Motivo do Bloqueio:"
            Height          =   195
            Index           =   4
            Left            =   120
            TabIndex        =   28
            Top             =   2055
            Width           =   1410
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Bloqueia vendedor?:"
            Height          =   195
            Index           =   3
            Left            =   120
            TabIndex        =   27
            Top             =   1440
            Width           =   1470
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "% Comissão:"
            Height          =   195
            Index           =   2
            Left            =   120
            TabIndex        =   26
            Top             =   1110
            Width           =   885
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Nome:"
            Height          =   195
            Index           =   1
            Left            =   120
            TabIndex        =   25
            Top             =   675
            Width           =   465
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Código:"
            Height          =   195
            Index           =   0
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Width           =   540
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Senha:"
            Height          =   195
            Index           =   5
            Left            =   120
            TabIndex        =   23
            Top             =   2415
            Width           =   510
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            Caption         =   "Confirme:"
            Height          =   195
            Index           =   6
            Left            =   3420
            TabIndex        =   22
            Top             =   2415
            Width           =   660
         End
         Begin VB.Label lblLabels 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ignorar Senha Atend. ?"
            Height          =   195
            Index           =   7
            Left            =   120
            TabIndex        =   21
            Top             =   1740
            Width           =   1650
         End
      End
   End
End
Attribute VB_Name = "frmvendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDao As New DAO_DinnamuS.conexao
Public nTipoBioMetriaDinnamuS As Integer
Private Sub chkFields_KeyPress(Index As Integer, KeyAscii As Integer)
            
                If KeyAscii = 13 Then
                   If Index = 3 Then
                      chkFields(0).SetFocus
                   Else
                     txtFields(4).SetFocus
                   End If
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
            End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo askdjask
            'cAtual = datPrimaryRs.RecordSource
            'datPrimaryRs.RecordSource = "select max(cast(codigo as int)) as nMaiorVendedor from vendedor WHERE LOJA=" & Form1.lojaAtual.Recordset!codigo
            'datPrimaryRs.Refresh
           '
            nCodigoMaior = GerarNovoCodigoTabela(datPrimaryRs.ConnectionString, "vendedor")
            'datPrimaryRs.RecordSource = cAtual
            'datPrimaryRs.Refresh
            
            With datPrimaryRs.Recordset
              
                 .AddNew
                 !Codigo = nCodigoMaior
                 !ChaveUnica = !Codigo
                 !loja = Form1.lojaAtual.Recordset!Codigo
                 
                 txtFields(0).SetFocus
                 .Update
            End With
            
            
            
Exit Sub
askdjask:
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
    ElseIf KeyCode = vbKeyEscape Then
           cmdClose_Click
    End If
End Sub

Private Sub cmdApagarTodasFaixas_Click()
On Error GoTo sdksjdk

With datPrimaryRs.Recordset
    If .AbsolutePosition > 0 Then
        If MsgBox("Confirma a exclusão de todas as faixas?", vbQuestion + vbYesNo) = vbYes Then
            If ExcluirTodasFaixa(!ChaveUnica) Then
               Inicializar_GridFaixasVendedor !ChaveUnica
               MsgBox "Faixas excluidas com sucesso", vbInformation
            Else
               MsgBox "Não foi possível excluir as faixas", vbExclamation
            End If
        End If
    End If
End With



Exit Sub
sdksjdk:
MsgBox Err.Description
End Sub

Private Sub cmdBiometria_Click()
On Error GoTo kdjskdj

With datPrimaryRs.Recordset
     If .AbsolutePosition > 0 Then
        Bio_CapturarDigital -!Codigo
        txtFields_Change 0
     End If
End With



Exit Sub
kdjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
       Unload Me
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
            End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo KKFJDKJ
            With datPrimaryRs.Recordset
                 If .RecordCount > 0 And .AbsolutePosition > 0 Then
                    nRet = MsgBox("Confirma exclusão do vendedor", vbYesNo, "Vendedores")
                    
                    If nRet = 6 Then
                        If VendasDoVendedor(datPrimaryRs.Recordset.Fields("codigo").Value) Then
                            MsgBox "Foram identificadas vendas para este vendedor.", vbExclamation, "EXCLUSÃO NÃO AUTORIZADA"
                        Else
                          .Delete
                          .MoveNext
                          txtFields(0) = ""
                        End If
                    End If
                 End If
            End With
            
            datPrimaryRs.Refresh
            
Exit Sub
KKFJDKJ:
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
            End If
End Sub

Private Sub cmdExclurFaixa_Click()
On Error GoTo ksjdsk

Dim rstTmp As New ADODB.Recordset


Set rstTmp = dbgFaixas.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If .AbsolutePosition <> .RecordCount Then
           MsgBox "A Exclusão precisa ser feita na ordem que foi incluida", vbExclamation
        Else
            If MsgBox("Confirma a exclusão da Faixa ?", vbQuestion + vbYesNo) = vbYes Then
                If ExcluirFaixa(!ID) Then
                    PreencherFrameFaixa datPrimaryRs.Recordset.Fields("chaveunica").Value
                    MsgBox "Faixa Excluida com sucesso", vbInformation
                Else
                    MsgBox "Não foi possível excluir a faixa", vbExclamation
                End If
            End If
        End If
     End If
End With


Exit Sub
ksjdsk:
MsgBox Err.Description
End Sub

Private Sub cmdImportarFaixas_Click()
On Error GoTo skdjskj

With datPrimaryRs.Recordset
    If .AbsolutePosition > 0 Then
        If IsNumeric(dcVendedores.BoundText) Then
            Dim rstTmp As New ADODB.Recordset
            
            Set rstTmp = dbgFaixas.DataSource
            With rstTmp
                 If .RecordCount = 0 Then
                    If CarregarFaixasDeOutroVendedor(dcVendedores.BoundText, datPrimaryRs.Recordset.Fields("chaveunica").Value) Then
                       Inicializar_GridFaixasVendedor datPrimaryRs.Recordset.Fields("chaveunica").Value
                       MsgBox "Faixas carregadas com sucesso", vbInformation
                    Else
                       MsgBox "Não foi possível carregar as faixas", vbExclamation
                    End If
                 Else
                    MsgBox "O recurso de importação esta liberado somente para vendedores que não possuem faixas definidas", vbExclamation
                 End If
            End With
        Else
            MsgBox "Selecione um vendedor para realizar esta operação", vbExclamation
        End If
    End If
End With

Exit Sub
skdjskj:
MsgBox Err.Description


End Sub

Private Sub cmdIncluirFaixa_Click()
On Error GoTo skdskjk

Dim rstTmp As New ADODB.Recordset
Dim bFaixaNaoExiste As Boolean
If Not IsNumeric(mskValorInicial) Then
    MsgBox "Informe um valor inicial válido", vbExclamation
    Exit Sub
End If

If Not IsNumeric(mskValorFinal) Then
    MsgBox "Informe um valor final válido", vbExclamation
    Exit Sub
End If

If Not IsNumeric(mskPercentual) Then
    MsgBox "Informe um percentual válido", vbExclamation
    Exit Sub
End If

If CDbl(mskValorFinal) <= CDbl(mskValorInicial) Then
   MsgBox "O Valor Final precisa ser maior que o Valor Inicial", vbExclamation
   Exit Sub
End If

Set rstTmp = dbgFaixas.DataSource

bFaixaNaoExiste = VerificarValidadeFaixa(rstTmp, mskValorInicial)

If Not bFaixaNaoExiste Then
    If Not IncluirFaixa(datPrimaryRs.Recordset!ChaveUnica, mskValorInicial, mskValorFinal, mskPercentual) Then
       MsgBox "Não foi possível incluir a Faixa", vbExclamation
    Else
        Inicializar_GridFaixasVendedor datPrimaryRs.Recordset!ChaveUnica
        mskValorInicial = ""
        mskPercentual = ""
        mskValorFinal = ""
        mskValorFinal.SetFocus
    End If
Else
    MsgBox "A Faixa de valores ja existe", vbInformation
End If

Exit Sub
skdskjk:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo DFKDFJK

    datPrimaryRs.Recordset.UpdateBatch adAffectAllChapters
    With datPrimaryRs.Recordset
        .MoveNext
        .MovePrevious
    End With
    
                     
    txtFields(5).Text = ""
    txtFields(6).Text = ""
Exit Sub
DFKDFJK:
MsgBox Err.Description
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
            End If
End Sub

Private Sub datPrimaryRs_Reposition()
             datPrimaryRs.Caption = "Registro " & datPrimaryRs.Recordset.AbsolutePosition + 1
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
            End If
End Sub

Private Sub Command1_Click()

End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
AtualizarFrameFaixa
End Sub

Private Sub dbgFaixas_KeyPress(KeyAscii As Integer)
On Error GoTo kjkajsak

If KeyAscii = 13 Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgFaixas.DataSource
    With rstTmp
        If dbgFaixas.Col > 0 Then
           
           Dim nid As Double
           Dim cValor As String
           Dim bRetorno As Boolean
           
           cValor = dbgFaixas.Columns(dbgFaixas.Col).Value
           cValor = InputBox("Digite o nome Valor", "Alterar o Campo " & dbgFaixas.Columns(dbgFaixas.Col).Caption, cValor)
           
           If IsNumeric(cValor) Then
              If CDbl(cValor) < 0 Then
                 MsgBox "Valores negativos não são aceitos", vbExclamation
                 Exit Sub
              End If
              If .AbsolutePosition > 0 Then
                  nid = !ID
                  
                  'If dbgFaixas.Columns(dbgFaixas.Col).DataField = "ValorInicial" Or dbgFaixas.Columns(dbgFaixas.Col).DataField = "ValorFinal" Then
                  '   If dbgFaixas.Columns(dbgFaixas.Col).DataField = "ValorInicial" Then
                  '
                  '      If .AbsolutePosition > 1 Then
                  '         Dim nValorFinalFaixaAnterior As Currency
                  '         .MovePrevious
                  '         nValorFinalFaixaAnterior = .Fields("ValorFinal").Value
                  '         .MoveNext
                  '         If CDbl(cValor) <= nValorFinalFaixaAnterior Then
                  '            MsgBox "O Valor Inicial Precisa ser maior que o valor final da faixa anterior", vbExclamation
                  '            Exit Sub
                  '         End If
                  '      End If
                  '      If CDbl(cValor) >= .Fields("ValorFinal").Value Then
                  '         MsgBox "O Valor Inicial não pode ser maior que o valor final", vbExclamation
                  '         Exit Sub
                  '      End If
                  '   ElseIf dbgFaixas.Columns(dbgFaixas.Col).DataField = "ValorFinal" Then
                  '
                  '         If CDbl(cValor) <= .Fields("ValorInicial").Value Then
                  '            MsgBox "O Valor Final Precisa ser maior que o valor inicial", vbExclamation
                  '            Exit Sub
                  '         End If
                  '   End If
                  'End If
                  
                  
                  bRetorno = AlterarValoresFaixa(!ID, dbgFaixas.Columns(dbgFaixas.Col).DataField, CDbl(cValor))
                  If bRetorno Then
                     Inicializar_GridFaixasVendedor datPrimaryRs.Recordset!ChaveUnica
                     Set rstTmp = dbgFaixas.DataSource
                     rstTmp.Find "id=" & nid
                  Else
                      MsgBox "Não foi possível alterar o valor", vbExclamation
                  End If
              End If
           Else
                MsgBox "Informe um valor válido", vbInformation
           End If
        End If
    End With
    
End If



Exit Sub
kjkajsak:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo DFKJFDKJ

nRet = VerificaAcesso(Me.name)

If nRet = 0 Then
    MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
    Unload Me
    Exit Sub
End If


datPrimaryRs.RecordSource = "SELECT * FROM VENDEDOR WHERE LOJA=" & Form1.lojaAtual.Recordset!Codigo
datPrimaryRs.Refresh

SSTab1.Tab = 0

Exit Sub
DFKJFDKJ:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()
dDao.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
  dDao.FechaConexaoUniversal , True
  Screen.MousePointer = vbDefault
End Sub

Function AtualizarFrameFaixa() As Boolean
On Error GoTo skdjksj

With datPrimaryRs.Recordset
     If .AbsolutePosition > 0 Then
        If datPrimaryRs.Recordset.Fields.Count > 1 Then
            PreencherFrameFaixa CDbl(!ChaveUnica)
        End If
     End If
End With
   
AtualizarFrameFaixa = True

Exit Function
skdjksj:
MsgBox Err.Description
End Function

Private Sub mskPercentual_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub mskValorFinal_GotFocus()
On Error GoTo skdjsk
    If Not IsNumeric(mskValorInicial) Then
        mskValorInicial.SetFocus
    End If
Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub mskValorFinal_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub mskValorInicial_GotFocus()
On Error GoTo skdjskjk

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgFaixas.DataSource

With rstTmp
     Dim nProximoValor As Currency
     nProximoValor = ProximoValorInicial(rstTmp)
     mskValorInicial = nProximoValor
     If nProximoValor = 0 Then
        mskValorInicial.Enabled = True
        mskValorInicial.SetFocus
     Else
        mskValorInicial.Enabled = False
        mskValorFinal.SetFocus
     End If
        
     
End With


Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub mskValorInicial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub mskValorInicial_LostFocus()
mskValorInicial.Enabled = True
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo dkjsk

If SSTab1.Tab = 1 Then
   AtualizarFrameFaixa
End If


Exit Sub
dkjsk:
MsgBox Err.Description
End Sub

Private Sub txtFields_Change(Index As Integer)
On Error GoTo sdjskdjk

If Index = 0 Then
    nTipoBioMetriaDinnamuS = IIf(IsNull(Form1.lojaAtual.Recordset!TipoIdentificacaoUsuario), 0, Form1.lojaAtual.Recordset!TipoIdentificacaoUsuario)
    If nTipoBioMetriaDinnamuS <> 0 Then
       Image1.Visible = True
       Line1.Visible = True
       Shape1.Visible = True
       If IsNumeric(txtCodigo) Then
          If get_DaoCadastro.GetObjetoConexao.State = 0 Then
             If Not Iniciar_DaoCadastro() Then
                MsgBox "Não pode iniciar a conexao", vbInformation
                Exit Sub
             End If
          End If
          If Bio_VerificarDigital(-CDbl(txtFields(0))) Then
           
             Line1.Visible = False
             Shape1.Visible = False
          End If
       End If
    Else
        FraBio.Enabled = False
        cmdBiometria.Enabled = False
'        lblStatusBio.Enabled = False
    End If
End If

Exit Sub

sdjskdjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub txtFields_GotFocus(Index As Integer)
On Error GoTo skdjsk
If Index = 3 Then
        If Len(Trim(txtFields(3))) > 0 Then
            lblLabels(6) = "Senha Atual"
            txtFields(5).Visible = True
            txtFields(5).SetFocus
            txtFields(6).Visible = False
        End If
End If

Exit Sub
skdjsk:
MsgBox Err.Description

            
End Sub

Private Sub txtFields_KeyPress(Index As Integer, KeyAscii As Integer)
            If KeyAscii = 13 Then
               If Index >= 0 And Index <= 1 Then
                  If Index = 0 Then
                    If Len(Trim(txtFields(0))) = 0 Then
                        MsgBox "Campo codigo não pode ser vazio"
                        Exit Sub
                    End If
                  End If
                  txtFields(Index + 1).SetFocus
               ElseIf Index = 2 Then
                     If CCur(IIf(Len(Trim(txtFields(2))) = 0, 0, txtFields(2))) > 100 Then
                        MsgBox "Valor de Comissão invalida!!!", vbInformation
                        txtFields(2) = 0
                        Exit Sub
                     End If
                      chkFields(3).SetFocus
               ElseIf Index = 4 Then
                      txtFields(3).SetFocus
               ElseIf Index = 3 Then
                      txtFields(6).Visible = True
                      txtFields(5).Visible = False
                      lblLabels(6) = "Confere"
                      txtFields(6) = ""
                      txtFields(6).SetFocus
               ElseIf Index = 6 Then
                      If Trim(UCase(txtFields(3))) <> Trim(UCase(txtFields(6))) Then
                         MsgBox "Senha não confere", vbExclamation, "Cadastro de usuários"
                         txtFields(6) = ""
                         txtFields(6).SetFocus
                      Else
                         cmdUpdate.SetFocus
                      End If
               ElseIf Index = 5 Then
                      If Trim(UCase(txtFields(3))) <> Trim(UCase(txtFields(5))) Then
                         MsgBox "Senha Atual não confere. Tente novamente", vbExclamation, "Cadastro de Usuários"
                         txtFields(5).SetFocus
                      Else
                          txtFields(5) = ""
                          txtFields(3).SetFocus
                          txtFields(3) = ""
                      End If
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
            ElseIf KeyCode = vbKeyEscape Then
                   cmdClose_Click
            End If
End Sub


Function PreencherFrameFaixa(nCodigoVendedorAtual As Double) As Boolean
On Error GoTo ksdjs

If Not Inicializar_DCVEndedor(nCodigoVendedorAtual) Then Exit Function

If Not Inicializar_GridFaixasVendedor(nCodigoVendedorAtual) Then Exit Function


PreencherFrameFaixa = True

Exit Function
ksdjs:
MsgBox Err.Description
End Function


Function Inicializar_DCVEndedor(nCodigoVendedorAtual As Double)
On Error GoTo ksdjs


Set dcVendedores.RowSource = dDao.GerarResultSet("select chaveunica,nome from vendedor where ChaveUnica<>" & nCodigoVendedorAtual)
dcVendedores.ListField = "nome"
dcVendedores.BoundColumn = "chaveunica"

Inicializar_DCVEndedor = True

Exit Function
ksdjs:
MsgBox Err.Description
End Function

Function Inicializar_GridFaixasVendedor(nCodigoVendedorAtual As Double)
On Error GoTo ksdjs


Set dbgFaixas.DataSource = dDao.GerarResultSet("select * from Vendedor_FaixaComissao where CodigoVendedor=" & nCodigoVendedorAtual)

Inicializar_GridFaixasVendedor = True

Exit Function
ksdjs:
MsgBox Err.Description
End Function

Function IncluirFaixa(CodigoVendedor As Double, nValorInicial As Currency, nValorFinal As Currency, nPercentual As Currency) As Boolean
On Error GoTo ksdjs

Dim nFaixa As Double
Dim cStringSQL As String

nFaixa = dDao.GerarResultSet("select isnull(max(faixa),0) Faixa from Vendedor_FaixaComissao where CodigoVendedor=" & CodigoVendedor).Fields("Faixa").Value

cStringSQL = "insert into Vendedor_FaixaComissao(CodigoVendedor,Faixa,ValorInicial,ValorFinal,Percentual) values " & _
"(" & CodigoVendedor & "," & nFaixa + 1 & "," & Replace(CStr(nValorInicial), ",", ".") & "," & Replace(CStr(nValorFinal), ",", ".") & "," & Replace(CStr(nPercentual), ",", ".") & ")"

If Not dDao.ExecutaSQL(cStringSQL) Then Exit Function

IncluirFaixa = True

Exit Function
ksdjs:
MsgBox Err.Description
End Function


Function VerificarValidadeFaixa(rstTmp As ADODB.Recordset, nValorInicial As Currency) As Boolean
On Error GoTo skdjskjk

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  .MoveLast
                  If nValorInicial <= IIf(IsNull(!valorfinal), 0, !valorfinal) Then
                     VerificarValidadeFaixa = True
                     Exit Function
                  End If
                  .MoveNext
        Wend
     End If
End With

Exit Function
skdjskjk:
MsgBox Err.Description
End Function


Function ExcluirFaixa(idFaixa As Double) As Boolean
On Error GoTo KFJDKJ

If dDao.ExecutaSQL("delete from Vendedor_FaixaComissao where id=" & idFaixa) Then
   ExcluirFaixa = True
End If

ExcluirFaixa = True

Exit Function
KFJDKJ:
MsgBox Err.Description

End Function

Function ExcluirTodasFaixa(nCodigoVendedor As Double) As Boolean
On Error GoTo KFJDKJ

If dDao.ExecutaSQL("delete from Vendedor_FaixaComissao where CodigoVendedor =" & nCodigoVendedor) Then
   ExcluirTodasFaixa = True
End If



Exit Function
KFJDKJ:
MsgBox Err.Description

End Function


Function CarregarFaixasDeOutroVendedor(nCodigoVendedorBase As Double, nCodigoVendedorAtual As Double) As Boolean
On Error GoTo skdsjkj

Dim cStringSQL As String

cStringSQL = "insert into Vendedor_FaixaComissao (CodigoVendedor,Faixa,ValorInicial,ValorFinal,Percentual) " & _
"select  " & nCodigoVendedorAtual & ",Faixa,ValorInicial,ValorFinal,Percentual from Vendedor_FaixaComissao where CodigoVendedor=" & nCodigoVendedorBase


CarregarFaixasDeOutroVendedor = dDao.ExecutaSQL(cStringSQL)

Exit Function

skdsjkj:
MsgBox Err.Description
End Function

Function AlterarValoresFaixa(IdLinha As Double, cCampo As String, nNovoValor As Currency) As Boolean
On Error GoTo skdsjkj

Dim cStringSQL As String

cStringSQL = "update Vendedor_FaixaComissao set " & cCampo & "=" & Replace(CStr(nNovoValor), ",", ".") & " where id=" & IdLinha

AlterarValoresFaixa = dDao.ExecutaSQL(cStringSQL)

Exit Function

skdsjkj:
MsgBox Err.Description
End Function

Function ProximoValorInicial(rstTmp As ADODB.Recordset) As Currency
On Error GoTo jdksjdk

Dim nProximoValor As Currency
With rstTmp
     If .RecordCount > 0 Then
        .MoveLast
        nProximoValor = .Fields("ValorFinal").Value + 0.01
     End If
End With
ProximoValorInicial = nProximoValor

Exit Function
jdksjdk:
MsgBox Err.Description
End Function
   
Function RecalcularAsFaixas(nCodigoVendedor As Double) As Boolean
On Error GoTo akjsdkasjk

Dim rstTmp As New ADODB.Recordset





Exit Function
akjsdkasjk:
MsgBox Err.Description
End Function



Function VendasDoVendedor(Codigo As Double) As Boolean
On Error GoTo akjsdkasjk
Dim ret As Boolean

If dDao.GerarResultSet("select 1 from dadosorc do inner join pagtoorc po on do.codigo=po.codigo where do.codvendedor='" & Codigo & "' and recebido='S'").RecordCount > 0 Then
    ret = True
End If



VendasDoVendedor = ret


Exit Function
akjsdkasjk:
MsgBox Err.Description



End Function
