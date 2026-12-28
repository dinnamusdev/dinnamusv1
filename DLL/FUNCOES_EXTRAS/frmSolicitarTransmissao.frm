VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmSolicitarTransmissao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Solicitar Transmissão"
   ClientHeight    =   4305
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9975
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
   ScaleWidth      =   9975
   StartUpPosition =   3  'Windows Default
   Begin TabDlg.SSTab SSTab1 
      Height          =   4170
      Left            =   75
      TabIndex        =   0
      Top             =   45
      Width           =   9870
      _ExtentX        =   17410
      _ExtentY        =   7355
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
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
      TabCaption(0)   =   "SOLICITAÇÕES"
      TabPicture(0)   =   "frmSolicitarTransmissao.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         Caption         =   "Dados da Solicitações"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3675
         Left            =   105
         TabIndex        =   1
         Top             =   330
         Width           =   9660
         Begin VB.CommandButton cmdSolicitar 
            Caption         =   "&Solicitar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   75
            TabIndex        =   4
            Top             =   3000
            Width           =   2460
         End
         Begin VB.Frame Frame2 
            Caption         =   "Solicitações Realizadas"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3300
            Left            =   2565
            TabIndex        =   2
            Top             =   255
            Width           =   6990
            Begin MSDataGridLib.DataGrid dbgSolicitacoesRealizadas 
               Height          =   2805
               Left            =   105
               TabIndex        =   3
               Top             =   285
               Width           =   6720
               _ExtentX        =   11853
               _ExtentY        =   4948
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
               ColumnCount     =   6
               BeginProperty Column00 
                  DataField       =   "DataHoraSolicitacao"
                  Caption         =   "Dt. Solic."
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
                  DataField       =   "LojasDestino"
                  Caption         =   "Lojas Destino"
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
                  DataField       =   "Status"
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
                  DataField       =   "DataHoraEnvio"
                  Caption         =   "Dt.Envio"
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
                  DataField       =   "OBS"
                  Caption         =   "OBS"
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
                  DataField       =   "OperadorSolicitou"
                  Caption         =   "Op.Solicitou"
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
                  BeginProperty Column04 
                     ColumnWidth     =   3270,047
                  EndProperty
                  BeginProperty Column05 
                  EndProperty
               EndProperty
            End
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   2565
            Left            =   75
            Picture         =   "frmSolicitarTransmissao.frx":001C
            Stretch         =   -1  'True
            Top             =   345
            Width           =   2460
         End
      End
   End
End
Attribute VB_Name = "frmSolicitarTransmissao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdDesmarcarTodasAsLojas_Click()
For i = 0 To lsLojas.ListCount - 1
    lsLojas.Selected(i) = False
Next
End Sub

Private Sub cmdSolicitar_Click()
On Error GoTo akjsdkasjk
 
  If SolicitarTransmissao(Solicitacao_CodigoLoja, Solicitacao_Usuario) Then
    IniciarUI
  End If
 

Exit Sub
akjsdkasjk:
MsgBox Err.Description
End Sub

Private Sub cmdTodasAsLojas_Click()
For i = 0 To lsLojas.ListCount - 1
    lsLojas.Selected(i) = True
Next
End Sub

Private Sub Command1_Click()

End Sub

Private Sub Form_Activate()
If Not IniciarUI Then
    MsgBox "Não foi possível iniciar o módulo", vbInformation
    Unload Me
End If
End Sub
 

Private Sub Form_Load()
On Error GoTo sdkskdjk




Exit Sub
sdkskdjk:
MsgBox Err.Description
End Sub

Function IniciarUI() As Boolean
On Error GoTo skdjsk


Set dbgSolicitacoesRealizadas.DataSource = SolicitacoesRealizadas(Solicitacao_CodigoLoja)


IniciarUI = True
Exit Function
skdjsk:
MsgBox Err.Description

End Function

