VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmReceber 
   BackColor       =   &H00808080&
   BorderStyle     =   0  'None
   ClientHeight    =   8370
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10425
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8370
   ScaleWidth      =   10425
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "RECEBIMENTO DE TRANSFERÊNCIAS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8190
      Left            =   60
      TabIndex        =   0
      Top             =   90
      Width           =   10305
      Begin TabDlg.SSTab SSTab1 
         Height          =   6720
         Left            =   60
         TabIndex        =   4
         Top             =   1350
         Width           =   10125
         _ExtentX        =   17859
         _ExtentY        =   11853
         _Version        =   393216
         Style           =   1
         Tabs            =   2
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
         TabCaption(0)   =   "Entradas"
         TabPicture(0)   =   "frmReceber.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "dbgArquivosRecebidos"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "TimerEnvio"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "timerBrilhar"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).ControlCount=   3
         TabCaption(1)   =   "Recebidas"
         TabPicture(1)   =   "frmReceber.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).ControlCount=   0
         Begin VB.Timer timerBrilhar 
            Interval        =   500
            Left            =   390
            Top             =   1830
         End
         Begin VB.Timer TimerEnvio 
            Enabled         =   0   'False
            Interval        =   1
            Left            =   90
            Top             =   855
         End
         Begin MSDataGridLib.DataGrid dbgArquivosRecebidos 
            Height          =   6180
            Left            =   75
            TabIndex        =   5
            Top             =   360
            Width           =   9960
            _ExtentX        =   17568
            _ExtentY        =   10901
            _Version        =   393216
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
            ColumnCount     =   5
            BeginProperty Column00 
               DataField       =   "NomeModulo"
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
            BeginProperty Column01 
               DataField       =   "idregistro"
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
               DataField       =   "DataHoraChegada"
               Caption         =   "Data/Hora Rec."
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
               DataField       =   "DataHoraEnvio"
               Caption         =   "Data/Hora Enviado"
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
               DataField       =   "NomeLojaOrigem"
               Caption         =   "Loja Origem"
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
                  ColumnWidth     =   1230,236
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1470,047
               EndProperty
               BeginProperty Column03 
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   3614,74
               EndProperty
            EndProperty
         End
      End
      Begin VB.CommandButton cmdAtualizar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Atualizar"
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
         Left            =   1185
         Picture         =   "frmReceber.frx":0038
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   360
         Width           =   1200
      End
      Begin VB.CommandButton cmdFechar 
         BackColor       =   &H00FFFFFF&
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
         Height          =   840
         Left            =   8520
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   360
         Width           =   1200
      End
      Begin VB.Label lblMsgRecebida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "TRANSFERÊNCIA RECEBIDA!!!"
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
         Height          =   630
         Left            =   2520
         TabIndex        =   6
         Top             =   450
         Visible         =   0   'False
         Width           =   5850
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1020
         Left            =   75
         Picture         =   "frmReceber.frx":027C
         Top             =   270
         Width           =   1020
      End
      Begin VB.Label Label5 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1005
         Left            =   1110
         TabIndex        =   2
         Top             =   270
         Width           =   9120
      End
   End
End
Attribute VB_Name = "frmReceber"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAtualizar_Click()
AtualizarGridArqRecebidos
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub Form_Activate()


timerBrilhar.Enabled = bTransferenciaRecebida
lblMsgRecebida.Visible = bTransferenciaRecebida

AtualizarGridArqRecebidos

End Sub

Private Sub timerBrilhar_Timer()
On Error GoTo skdjsk


lblMsgRecebida.Visible = Not lblMsgRecebida.Visible


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub TimerEnvio_Timer()

Receptor_VerificarMensagens frmPrincipal.nCodigoLoja

AtualizarGridArqRecebidos

End Sub

Function AtualizarGridArqRecebidos() As Boolean
On Error GoTo sdkjskdj
'Dim rstTmp As New ADODB.Recordset
Dim nRegistrosAtual As Integer
'bTransferenciaRecebida = False
Set dbgArquivosRecebidos.DataSource = rstArquivosRecebidos
If rstArquivosRecebidos.State <> 1 Then
    nRegistrosAtual = 0
Else
    'Set rstArquivosRecebidos = dbgArquivosRecebidos.DataSource
    
    nRegistrosAtual = rstArquivosRecebidos.RecordCount
End If


Set rstArquivosRecebidos = Receptor_ListarArquivosRecebidos(frmPrincipal.nCodigoLoja)

Set dbgArquivosRecebidos.DataSource = rstArquivosRecebidos

If rstArquivosRecebidos.RecordCount > nRegistrosAtual Then
   frmPrincipal.WindowState = 0
   frmReceber.Show , frmPrincipal
   bTransferenciaRecebida = True
   timerBrilhar.Enabled = True
End If


AtualizarGridArqRecebidos = True

Exit Function
sdkjskdj:
MsgBox Err.Description
Resume Next
End Function
