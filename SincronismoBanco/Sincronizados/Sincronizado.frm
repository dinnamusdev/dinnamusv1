VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TabCtl32.ocx"
Object = "{44617615-09D8-11D3-9994-4854E82A6C15}#1.0#0"; "systray.ocx"
Begin VB.Form frmPrincipal 
   BackColor       =   &H00DBEDF2&
   Caption         =   "Replicador DinnamuS 1.0  - Editor"
   ClientHeight    =   8265
   ClientLeft      =   165
   ClientTop       =   -1545
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8265
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame6 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Opções"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8175
      Left            =   15
      TabIndex        =   12
      Top             =   60
      Width           =   2370
      Begin VB.CommandButton cmdManutencaoBase 
         BackColor       =   &H00DBEDF2&
         Caption         =   "Manutenção Base"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   180
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Manutenção preventiva do banco de dados"
         Top             =   6915
         Width           =   1995
      End
      Begin VB.CommandButton cmdOperadores 
         BackColor       =   &H00DBEDF2&
         Caption         =   "&Gerenciar Operadores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   195
         Style           =   1  'Graphical
         TabIndex        =   20
         ToolTipText     =   "Gerenciar o perfil dos operadores do Replicador"
         Top             =   5655
         Width           =   1995
      End
      Begin VB.CommandButton cmdIniciarAssinante 
         BackColor       =   &H00DBEDF2&
         Caption         =   "&Iniciar Assinante"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   195
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Iniciar um novo assinante - Local/Remoto"
         Top             =   555
         Width           =   1995
      End
      Begin VB.CommandButton cmdConfirmarRecebimento 
         BackColor       =   &H00DBEDF2&
         Caption         =   "&Receber Confirmação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   210
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Receber Confirmação do envio de pacote ao assinante"
         Top             =   4410
         Width           =   1995
      End
      Begin VB.CommandButton cmdEnviarPacote 
         BackColor       =   &H00DBEDF2&
         Caption         =   "&Enviar Pacote"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   210
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Enviar pacote de transação ao assinante selecionado"
         Top             =   3090
         Width           =   1995
      End
      Begin VB.CommandButton cmdReenviar 
         BackColor       =   &H00DBEDF2&
         Caption         =   "&Reenviar Pacote Inicial"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   195
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Reenviar os arquivos de inicialização do assinante"
         Top             =   1830
         Width           =   1995
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Log"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3360
      Left            =   2475
      TabIndex        =   5
      Top             =   4860
      Width           =   9345
      Begin MSComctlLib.ProgressBar pbBarraProgresso 
         Height          =   435
         Left            =   120
         TabIndex        =   22
         Top             =   2820
         Width           =   9045
         _ExtentX        =   15954
         _ExtentY        =   767
         _Version        =   393216
         Appearance      =   1
         Scrolling       =   1
      End
      Begin VB.TextBox rtLog 
         Height          =   2535
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   6
         Top             =   210
         Width           =   9150
      End
      Begin VB.Label lblStatus 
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
         Left            =   165
         TabIndex        =   23
         Top             =   2925
         Width           =   2160
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Status"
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
      Left            =   8880
      TabIndex        =   3
      Top             =   30
      Width           =   2940
      Begin VB.CommandButton cmdPause 
         BackColor       =   &H00FFFFFF&
         Height          =   450
         Left            =   1560
         Picture         =   "Sincronizado.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   690
         Width           =   510
      End
      Begin VB.CommandButton cmdStart 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   450
         Left            =   1560
         Picture         =   "Sincronizado.frx":0331
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   195
         Width           =   510
      End
      Begin VB.Label lblPause 
         Caption         =   "Pause"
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
         Height          =   255
         Left            =   2190
         TabIndex        =   19
         Top             =   795
         Width           =   600
      End
      Begin VB.Label lblstart 
         Caption         =   "Iniciar"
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
         Left            =   2190
         TabIndex        =   18
         Top             =   300
         Width           =   600
      End
      Begin VB.Image imgStatus 
         Height          =   1035
         Left            =   285
         Picture         =   "Sincronizado.frx":0617
         Top             =   195
         Width           =   885
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Editor"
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
      Left            =   2400
      TabIndex        =   0
      Top             =   60
      Width           =   3600
      Begin VB.TextBox txtEditor 
         Appearance      =   0  'Flat
         Height          =   300
         Left            =   795
         Locked          =   -1  'True
         TabIndex        =   2
         Top             =   300
         Width           =   2535
      End
      Begin VB.Label Label1 
         BackColor       =   &H00DBEDF2&
         Caption         =   "Nome"
         Height          =   255
         Left            =   210
         TabIndex        =   1
         Top             =   360
         Width           =   855
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3540
      Left            =   2475
      TabIndex        =   7
      Top             =   1290
      Width           =   9345
      _ExtentX        =   16484
      _ExtentY        =   6244
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Assinante"
      TabPicture(0)   =   "Sincronizado.frx":36DD
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Repositório"
      TabPicture(1)   =   "Sincronizado.frx":36F9
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1"
      Tab(1).ControlCount=   1
      Begin VB.Frame Frame3 
         Caption         =   "Assinantes Habilitados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2925
         Left            =   105
         TabIndex        =   10
         Top             =   420
         Width           =   9075
         Begin VB.Frame Frame7 
            Caption         =   "Pacotes Enviados"
            Height          =   1170
            Left            =   180
            TabIndex        =   24
            Top             =   1635
            Width           =   8685
            Begin VB.CommandButton cmdReenviaPacote 
               BackColor       =   &H00DBEDF2&
               Caption         =   "&Re-Enviar Pacote"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   585
               Left            =   6525
               Style           =   1  'Graphical
               TabIndex        =   26
               ToolTipText     =   "Enviar pacote de transação ao assinante selecionado"
               Top             =   405
               Width           =   1995
            End
            Begin MSDataGridLib.DataGrid dbgPacotesRecebidos 
               Height          =   780
               Left            =   135
               TabIndex        =   25
               Top             =   270
               Width           =   6360
               _ExtentX        =   11218
               _ExtentY        =   1376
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
               ColumnCount     =   3
               BeginProperty Column00 
                  DataField       =   "Enviado"
                  Caption         =   "Enviado"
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
                  DataField       =   "Transacao_Inicial"
                  Caption         =   "Transação Inicial"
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
                  DataField       =   "Transacao_Final"
                  Caption         =   "Transacao_Final"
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
                     ColumnWidth     =   2310,236
                  EndProperty
                  BeginProperty Column01 
                     ColumnWidth     =   1755,213
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   1665,071
                  EndProperty
               EndProperty
            End
         End
         Begin MSDataGridLib.DataGrid dbgAssinantes 
            Height          =   1215
            Left            =   195
            TabIndex        =   11
            Top             =   345
            Width           =   8790
            _ExtentX        =   15505
            _ExtentY        =   2143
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
               DataField       =   "Nome"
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
            BeginProperty Column01 
               DataField       =   "Tipo"
               Caption         =   "Tipo"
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
               DataField       =   "UltimaTransacaoEnviada"
               Caption         =   "Ultima Trans. Env."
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
               DataField       =   "UltimaTransacaoConfirmada"
               Caption         =   "Ultima Trans. Conf."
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
                  ColumnWidth     =   3344,882
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1769,953
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1425,26
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1560,189
               EndProperty
            EndProperty
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Repositório de Transações"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2730
         Left            =   -74910
         TabIndex        =   8
         Top             =   495
         Width           =   9105
         Begin MSDataGridLib.DataGrid dbgRepositorio 
            Height          =   2190
            Left            =   90
            TabIndex        =   9
            Top             =   285
            Width           =   8790
            _ExtentX        =   15505
            _ExtentY        =   3863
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
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "IdentificadorDeProcesso"
               Caption         =   "Id"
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
               DataField       =   "comandoSQL"
               Caption         =   "ComandoSQL"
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
               DataField       =   "DataHora"
               Caption         =   "Data/Hora"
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
                  ColumnWidth     =   4770,142
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1920,189
               EndProperty
            EndProperty
         End
      End
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   7770
      Top             =   3555
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   8310
      Top             =   3660
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   48
      ImageHeight     =   47
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Sincronizado.frx":3715
            Key             =   "Iniciado_bmp"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Sincronizado.frx":51D7
            Key             =   "Parado_bmp"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Sincronizado.frx":6C99
            Key             =   "Iniciado_ico"
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Sincronizado.frx":7573
            Key             =   "Iniciado_em_ativ_ico"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Sincronizado.frx":7E4D
            Key             =   "Iniciado_em_ativ2_ico"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Sincronizado.frx":990F
            Key             =   "Parado_ico"
         EndProperty
      EndProperty
   End
   Begin SysTrayCtl.cSysTray systray1 
      Left            =   8385
      Top             =   3750
      _ExtentX        =   900
      _ExtentY        =   900
      InTray          =   0   'False
      TrayIcon        =   "Sincronizado.frx":A1E9
      TrayTip         =   ""
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   250
      Left            =   9150
      Top             =   3660
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public nContadorImageIco As Integer
Private bStatusReplicador As Boolean
Public cTempoUltimaVerificacao As String
Private tmpRSt As ADODB.Recordset

 


Private Sub cmdConfirmarRecebimento_Click()
On Error GoTo DJKFJDKJ

If ValidarAcessoUsuario(uUsuarioAtivo.CodigoUsuario, "REC_CONF", "Receber confirmação") Then

    Dim cNomeArquivo As String
    Dim cLocalApp As String
    cLocalApp = CurDir
    cNomeArquivo = BuscaArquivo(Me, "*.DTZ", CurDir, "Selecione o arquivo de transações", "*.DTZ")
    ChDir cLocalApp
    ChDrive cLocalApp
    If Len(Trim(cNomeArquivo)) > 0 Then
       MensagemAoUsuario "Iniciando o processo de confirmação do arquivo de transação " & cNomeArquivo
       If Assinante_ConfirmarPacoteTransacao(cNomeArquivo, uUsuarioAtivo.Nome) Then
          MensagemAoUsuario "Arquivo de transação " & UCase(Dir(cNomeArquivo)) & " confirmado com sucesso !!!"
          MsgBox "Arquivo de transação " & UCase(Dir(cNomeArquivo)) & " confirmado com sucesso !!!", vbInformation
       Else
          MsgBox "Não possível confirmar o arquivo de transação" & Dir(cNomeArquivo) & String(2, vbCrLf) & "Verificar log ", vbExclamation
       End If
    End If

End If

Exit Sub
DJKFJDKJ:
MsgBox Err.Description
End Sub

Private Sub cmdEnviarPacote_Click()
On Error GoTo kjdkjsk
If ValidarAcessoUsuario(uUsuarioAtivo.CodigoUsuario, "ENVIAR_PCT", "Enviar Pacote de transação") Then
   Envia_ReEnviar_Pacote
End If


Exit Sub
kjdkjsk:
MsgBox Err.Description

End Sub

Function Envia_ReEnviar_Pacote(Optional nTransacaoInicial As Long, Optional nTransacaoFinal As Long) As Boolean
On Error GoTo dfdkllk

Dim rstTmp As ADODB.Recordset
Set rstTmp = dbgAssinantes.DataSource

With rstTmp
      If .AbsolutePosition > 0 Then
         If UCase(!tipo) = "OFFLINE" Then
             Dim cLocal As String
             cLocal = BuscaDiretorioCPU(Me.hwnd, "Local de gravação do arquivo")
             If Len(Trim(cLocal)) > 0 Then
                If Assinante_PrepararPacote(CInt(Editores()!Id), CInt(!Id), CStr(!Nome), CStr(!ChaveAssinante), cLocal, nTransacaoInicial, nTransacaoFinal) Then
                   Set dbgAssinantes.DataSource = Assinantes()
                   MsgBox "Arquivo de transações gerado com sucesso", vbInformation
                Else
                   MsgBox "Não foi possível gerar o arquivo de Transferencia. Verificar o Log", vbInformation
                End If
                 
             Else
                 MsgBox "Não foi especificado um local!!!", vbInformation
             End If
         Else
             MsgBox "Assinantes ONLINE, não estão habilitados para este tipo de operação", vbInformation
         End If
      End If
End With

Envia_ReEnviar_Pacote = True
 
Exit Function
dfdkllk:
MsgBox Err.Description

End Function
Private Sub cmdIniciarAssinante_Click()
On Error GoTo kdjjskjk

If ValidarAcessoUsuario(uUsuarioAtivo.CodigoUsuario, "INICIAR_ASSINANTE", "Iniciar Assinante Local/Remoto") Then
   frmIniciarAssinante.Show 1
   Set dbgAssinantes.DataSource = Assinantes()
End If

Exit Sub

kdjjskjk:
MsgBox Err.Description
End Sub
Public Function ValidarAcessoUsuario(nCodigoUsuario As Integer, cIDModulo As String, cDescricaoModulo As String) As Boolean
On Error GoTo fjskdjks

If Operador_VerificarAcesso(nCodigoUsuario, cIDModulo, cDescricaoModulo) Then
   ValidarAcessoUsuario = True
Else
   MsgBox "Acesso negado", vbExclamation
End If

Exit Function

fjskdjks:
MsgBox Err.Description
End Function
Private Sub cmdStatus_Click()
On Error GoTo skjdskjk

If cmdStatus.Caption = "&Executando" Then
   cmdStatus.Caption = "&Parado"
   MensagemAoUsuario "Serviço de replicagem DinnamuS PARADO", "ALERTA"
   Timer1.Enabled = False
Else
   cmdStatus.Caption = "&Executando"
   Timer1.Enabled = True
   MensagemAoUsuario "Serviço de replicagem DinnamuS INICIADO", "ALERTA"
End If
Bloquear_Componente Timer1.Enabled


Exit Sub
skjdskjk:
MensagemAoUsuario Err.Description, "Erro"
End Sub
Sub Bloquear_Componente(bStatus As Boolean)
On Error GoTo dfjdkj

cmdEnviarPacote.Enabled = bStatus
'cmdReceberPacote.Enabled = bStatus
cmdConfirmarRecebimento.Enabled = bStatus


Exit Sub
dfjdkj:
MsgBox Err.Description
End Sub


Private Sub Command2_Click()

End Sub

Private Sub cmdManutencaoBase_Click()
On Error GoTo SAKDJKASJDK
If ValidarAcessoUsuario(uUsuarioAtivo.CodigoUsuario, "MANUTENCAO_BASE", "Manutenção da Base") Then
    If MsgBox("Confirma a realização da manutenção da base de produção ?", vbQuestion + vbYesNo) = vbYes Then
        If Editor_ManutencaoBase() Then
           MsgBox "Manutenção da base realizada com sucesso !!!", vbInformation
        Else
           MsgBox "Não foi possível realizar a Manutenção da base. Verificar Log !!!", vbExclamation
        End If
    End If

End If
Exit Sub
SAKDJKASJDK:
MsgBox Err.Description
End Sub

Private Sub cmdOperadores_Click()
On Error GoTo dskjdsj

If ValidarAcessoUsuario(uUsuarioAtivo.CodigoUsuario, "GER_OP", "GERENCIAR OPERADORES") Then
   frmOperadores.Show 1
End If

Exit Sub
dskjdsj:
MsgBox Err.Description
End Sub

Private Sub cmdPause_Click()
On Error GoTo sdkjskj

   imgStatus.Picture = ImageList1.ListImages("Parado_bmp").Picture
   Set systray1.TrayIcon = ImageList1.ListImages("Parado_ico").Picture
   cmdStart.Enabled = True
   lblstart.Enabled = True
       
   cmdPause.Enabled = Pause
   lblPause.Enabled = Pause
   bStatusReplicador = False
   'SysTray1.TrayIcon = "ReplicadorParado.bmp"
   MensagemAoUsuario "Serviço de replicagem DinnamuS PARADO", "ALERTA"
   Timer1.Enabled = False




Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub cmdReenviaPacote_Click()
On Error GoTo dkfjdkfjk


Dim rstTmpPacotes As ADODB.Recordset

Set rstTmpPacotes = dbgPacotesRecebidos.DataSource
With rstTmpPacotes
     If .RecordCount > 0 And .AbsolutePosition > 0 Then
        If ValidarAcessoUsuario(uUsuarioAtivo.CodigoUsuario, "ENVIAR_PCT", "Enviar Pacote de transação") Then
            Envia_ReEnviar_Pacote !Transacao_Inicial, !Transacao_Final
        End If
     End If
End With



Exit Sub
dkfjdkfjk:
MsgBox Err.Description

End Sub

Private Sub cmdReenviar_Click()
On Error GoTo djskjk
If ValidarAcessoUsuario(uUsuarioAtivo.CodigoUsuario, "RENVIAR_PCT_INICIAL", "Reenviar pacote inicial") Then
    Dim rstAssinante_Temp As ADODB.Recordset
    Set rstAssinante_Temp = dbgAssinantes.DataSource
    With rstAssinante_Temp
        If .AbsolutePosition > 0 Then
            If UCase(!tipo) = "OFFLINE" Then
                Dim cLocal As String
                Dim nCodigoAssinanteSelecionado As Integer
                cLocal = BuscaDiretorioCPU(Me.hwnd, "Informe o local para gravação do Pacote de Inicialização")
                If Len(Trim(cLocal)) > 0 Then
                   nCodigoAssinanteSelecionado = !Id
                   If Assinante_PreparaBaseInicialAssinanteOffline(cLocal, nCodigoAssinanteSelecionado, sServidorSQL_BaseProducao, !Nome) Then
                      MsgBox "Pacote de inicial gerado com sucesso ", vbInformation
                   Else
                      MsgBox "Não foi possível gerar o pacote inicial. Verificar Log", vbExclamation
                   End If
                Else
                   MsgBox "Não foi informado um local válido", vbExclamation
                End If
            Else
                MsgBox "Assinante ONLINE não podem realizar esta ação", vbInformation
            End If
        Else
            MsgBox "Selecione o Assinante", vbInformation
        End If
    End With
End If
Exit Sub
djskjk:
MsgBox Err.Description
End Sub

Private Sub cmdStart_Click()
On Error GoTo sdkjskj

   imgStatus.Picture = ImageList1.ListImages("Iniciado_bmp").Picture  ' LoadPicture("start.bmp")
   cmdStart.Enabled = False
   lblstart.Enabled = False
   
   cmdPause.Enabled = True
   lblPause.Enabled = True
   bStatusReplicador = True
   Set systray1.TrayIcon = ImageList1.ListImages("Iniciado_ico").Picture
   
   
   MensagemAoUsuario "Serviço de replicagem DinnamuS INICIADO", "ALERTA"
   Timer1.Enabled = True




Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()

End Sub

 

Private Sub dbgAssinantes_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo dkfjdkfjk

Dim rstTmp_Assinante As ADODB.Recordset

Set rstTmp_Assinante = dbgAssinantes.DataSource

With rstTmp_Assinante
    If .AbsolutePosition > 0 And .RecordCount > 0 Then
       If Not Inicializar_Grid_PacotesEnviados(rstTmp_Assinante!Id) Then Exit Sub
    Else
       Set dbgPacotesRecebidos.DataSource = Nothing
    End If
    dbgPacotesRecebidos.Refresh
End With




Exit Sub
dkfjdkfjk:
MsgBox Err.Description
End Sub
Function Inicializar_Grid_PacotesEnviados(nCodigoAssinante As Integer) As Boolean
On Error GoTo kdjskjd

Set dbgPacotesRecebidos.DataSource = Assinantes_PacotesEnviados(nCodigoAssinante)

Inicializar_Grid_PacotesEnviados = True

Exit Function
kdjskjd:
MsgBox Err.Description

End Function

Private Sub Form_Activate()
dbgAssinantes.SetFocus

End Sub

Private Sub Form_Load()
On Error GoTo jdksjk
ChDir App.Path
ChDrive App.Path

'While Not Editor_InicializarArquivoConfiguracao()
'    If Not Editor_CriarArquivoConfiguracao("Sincronismo_Editor") Then
'       If MsgBox("Não foi possível gravar o arquivo de config. do editor. Deseja tentar novamente ?", vbExclamation + vbYesNo) = vbNo Then
'          End
'       End If
'    End If
'Wend



If Not Inicializar_UI() Then
   MsgBox "Não foi possível inicializar a UI. Visualize o log", vbInformation
   BloquearForm False
Else
   BloquearForm True
   cmdStart_Click
   Timer1.Enabled = True
   cTempoUltimaVerificacao = Time
End If



Exit Sub
jdksjk:
MsgBox Err.Description

End Sub




Function Inicializar_UI() As Boolean
On Error GoTo djskjdk



If Not Inicializar_Editor() Then Exit Function

If Not Inicializar_Assinantes() Then Exit Function

If Not Inicializar_Repositorio() Then Exit Function

'MensagemAoUsuario "Serviço de replicagem DinnamuS INICIADO", "ALERTA"

Inicializar_UI = True

Exit Function
djskjdk:
MensagemAoUsuario Err.Description, "Erro"
End Function


Function Inicializar_Editor() As Boolean
On Error GoTo kdjskdj

Set tmpRSt = Editores()

With tmpRSt
      If .RecordCount > 0 Then
         txtEditor = !Nome
      Else
         MensagemAoUsuario "Não foi identificado o editor", "Alerta"
         Exit Function
      End If
End With

Inicializar_Editor = True

Exit Function
kdjskdj:
MensagemAoUsuario Err.Description, "Erro"

End Function


Function Inicializar_Assinantes() As Boolean
On Error GoTo kdjskdj

If Not Assinantes() Is Nothing Then

   If Not Assinante_MontarConexoesAssinantes() Then Exit Function
   
   Dim rstTmp_Assinantes As ADODB.Recordset
   
   Set rstTmp_Assinantes = Assinantes()
   
   Set dbgAssinantes.DataSource = rstTmp_Assinantes
   If rstTmp_Assinantes.RecordCount > 0 Then
      If Not Inicializar_Grid_PacotesEnviados(rstTmp_Assinantes!Id) Then Exit Function
   End If

End If



Inicializar_Assinantes = True

Exit Function
kdjskdj:
MensagemAoUsuario Err.Description, "Erro"

End Function

Function Inicializar_Repositorio(Optional bAtualizaSystray As Boolean) As Boolean
On Error GoTo skjdskja

Set dbgRepositorio.DataSource = Repositorio()
If bAtualizaSystray Then
   If Repositorio_VerificarUltimaTransacao_Lida() Then
      nContadorImageIco = 1
      Timer2.Enabled = True
    End If
End If

Inicializar_Repositorio = True
Exit Function
skjdskja:
MensagemAoUsuario Err.Description, "Erro"
End Function





Private Sub Form_Resize()
Me.Refresh
        If Me.WindowState = 1 Then
           
           Atualiza_IcoSystray (IIf(bStatusReplicador, "Iniciado_ico", "Parado_ico"))
           
           frmPrincipal.Hide
        Else
            'SendKeys "{enter}" + "{enter}"
            Me.SetFocus
        End If
        
End Sub
Sub Atualiza_IcoSystray(cEstado As String)
On Error GoTo sdjdslkdl
            
systray1.InTray = True
Set systray1.TrayIcon = ImageList1.ListImages(cEstado).Picture



Exit Sub
sdjdslkdl:
MsgBox Err.Description
End Sub


Private Sub systray1_MouseDown(Button As Integer, Id As Long)
On Error GoTo dkfjdkj
        'systray1.InTray = False
        frmPrincipal.WindowState = 0
        
        Load frmPrincipal
        frmPrincipal.Visible = True
        
Exit Sub
dkfjdkj:
MsgBox Err.Description
Resume Next

End Sub

Private Sub SysTray1_MouseMove(Id As Long)
            systray1.TrayTip = "Replicador DinnamuS 1.0 - Status : " & IIf(bStatusReplicador, "INICIADO", "PARADO")
            
End Sub

Private Sub Timer1_Timer()
On Error GoTo SKJDSKJ
            
Inicializar_Repositorio True
    
    If DateDiff("s", cTempoUltimaVerificacao, Time) > nIntervaloEntreVerificacaoDosAssinantes_seg Then
       If Not Assinantes_VerificarConexoesAssinantes() Then
          MensagemAoUsuario "Não foi possível verificar a conexão. "
       Else
           Set dbgAssinantes.DataSource = Assinantes()
       End If
       cTempoUltimaVerificacao = Time
    End If
    If Assinantes_VerificarSincronismo(Editores()!Id) Then
       Set dbgAssinantes.DataSource = Assinantes()
    End If
    
Exit Sub
SKJDSKJ:
MsgBox Err.Description
End Sub

Sub BloquearForm(bStatus As Boolean)

cmdConfirmarRecebimento.Enabled = bStatus
cmdEnviarPacote.Enabled = bStatus
cmdIniciarAssinante.Enabled = bStatus
cmdReenviar.Enabled = bStatus
cmdStart.Enabled = bStatus
cmdPause.Enabled = bStatus

End Sub

Private Sub Timer2_Timer()
On Error GoTo sakjdaskjd
      DoEvents
      If nContadorImageIco = 1 Then
         Atualiza_IcoSystray ("Iniciado_em_ativ_ico")
      ElseIf nContadorImageIco = 2 Then
             Atualiza_IcoSystray ("Iniciado_em_ativ2_ico")
      ElseIf nContadorImageIco = 3 Then
             Atualiza_IcoSystray ("Iniciado_ico")
             nContadorImageIco = 1
             Timer2.Enabled = False
      End If
      nContadorImageIco = nContadorImageIco + 1
      
Exit Sub
sakjdaskjd:
MsgBox Err.Description
      
End Sub
