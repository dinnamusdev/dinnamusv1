VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form CotCanceladas 
   BackColor       =   &H00D1E0E2&
   Caption         =   "Documentos Cancelados(Cotação/Orçamentos)"
   ClientHeight    =   5130
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11445
   Icon            =   "CotCanceladas.frx":0000
   LinkTopic       =   "Form4"
   ScaleHeight     =   5130
   ScaleWidth      =   11445
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00D1E0E2&
      Caption         =   "Exibir Somente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   45
      TabIndex        =   1
      Top             =   75
      Width           =   7980
      Begin VB.CommandButton cmdConsultar 
         Caption         =   "&Consultar"
         Height          =   330
         Left            =   6945
         TabIndex        =   8
         Top             =   210
         Width           =   990
      End
      Begin MSMask.MaskEdBox dataInicial 
         Height          =   345
         Left            =   4410
         TabIndex        =   5
         Top             =   210
         Width           =   1080
         _ExtentX        =   1905
         _ExtentY        =   609
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Orçamentos"
         Height          =   195
         Left            =   1470
         TabIndex        =   3
         Top             =   285
         Width           =   1290
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00D1E0E2&
         Caption         =   "Cotações"
         Height          =   195
         Left            =   210
         TabIndex        =   2
         Top             =   285
         Value           =   -1  'True
         Width           =   1605
      End
      Begin MSMask.MaskEdBox DataFinal 
         Height          =   345
         Left            =   5805
         TabIndex        =   6
         Top             =   210
         Width           =   1080
         _ExtentX        =   1905
         _ExtentY        =   609
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "A"
         Height          =   225
         Left            =   5580
         TabIndex        =   7
         Top             =   270
         Width           =   180
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "No Intervalo de"
         Height          =   225
         Left            =   3165
         TabIndex        =   4
         Top             =   270
         Width           =   1365
      End
   End
   Begin MSDataGridLib.DataGrid dbgDocCancelados 
      Height          =   4290
      Left            =   75
      TabIndex        =   0
      Top             =   750
      Width           =   11295
      _ExtentX        =   19923
      _ExtentY        =   7567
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
         DataField       =   "CodigoCotacao"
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
         DataField       =   "vendedor"
         Caption         =   "Vendedor"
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
         DataField       =   "usuario"
         Caption         =   "Usuário Autorizador"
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
         DataField       =   "motivo"
         Caption         =   "Motivo"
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
      BeginProperty Column05 
         DataField       =   "Hora"
         Caption         =   "Hora"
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
            ColumnWidth     =   1080
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   2160
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2085,166
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2835,213
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1335,118
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1230,236
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "CotCanceladas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDaoDinnamus As New DAO_DinnamuS.conexao

Private Sub btConsultar_Click()

End Sub

Private Sub cmdConsultar_Click()
On Error GoTo skjkj


If Not IsDate(dataInicial) And Not IsDate(DataFinal) Then
   MsgBox "Informe um intervalo de datas válidas !!", vbInformation
Else
    Set dbgDocCancelados.DataSource = dDaoDinnamus.GerarResultSet("select * from cancelamento where data >='" & Format(dataInicial, "mm/dd/yy") & "' and Data <='" & Format(DataFinal, "mm/dd/yy") & "'" & IIf(Option1.Value = True, " and VALOR IS NULL", "AND NOT VALOR IS NULL"))
   
End If



Exit Sub
skjkj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo sdjsajhsjh
   
    
    
   
Exit Sub
sdjsajhsjh:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Load()

dDaoDinnamus.AbrirConexaoUniversal True

End Sub

Private Sub Form_Unload(Cancel As Integer)

dDaoDinnamus.FechaConexaoUniversal , True

End Sub
