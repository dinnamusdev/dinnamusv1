VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmPDV_Notif_Det 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form2"
   ClientHeight    =   9615
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12360
   LinkTopic       =   "Form2"
   ScaleHeight     =   9615
   ScaleWidth      =   12360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Height          =   7695
      Left            =   15
      TabIndex        =   6
      Top             =   1035
      Width           =   12360
      Begin VB.CommandButton cmdReparo 
         Caption         =   "&REPARAR"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1065
         Left            =   255
         Picture         =   "frmGerenciaPDV_Notif_Det.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   4875
         Width           =   1350
      End
      Begin MSDataGridLib.DataGrid dbgNotificacaoDET 
         Height          =   1980
         Left            =   120
         TabIndex        =   7
         Top             =   1305
         Width           =   6780
         _ExtentX        =   11959
         _ExtentY        =   3493
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   24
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
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "CODIGOPRODUTO"
            Caption         =   "COD.PROD"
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
            DataField       =   "nomeproduto"
            Caption         =   "NOME"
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
               ColumnWidth     =   1349,858
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4380,095
            EndProperty
         EndProperty
      End
      Begin MSDataGridLib.DataGrid dbgPendenciasProdutos 
         Height          =   3645
         Left            =   2760
         TabIndex        =   8
         Top             =   3945
         Width           =   5355
         _ExtentX        =   9446
         _ExtentY        =   6429
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   19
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
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "INFO"
            Caption         =   "PENDENCIA"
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
            DataField       =   "OK"
            Caption         =   "RESOLVIDO ?"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "SIM"
               FalseValue      =   "não"
               NullValue       =   "não"
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   3135,118
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnWidth     =   1395,213
            EndProperty
         EndProperty
      End
      Begin VB.Line Line1 
         X1              =   540
         X2              =   540
         Y1              =   2385
         Y2              =   5370
      End
      Begin VB.Line Line2 
         X1              =   555
         X2              =   2775
         Y1              =   5370
         Y2              =   5370
      End
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&FECHAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   10980
      Picture         =   "frmGerenciaPDV_Notif_Det.frx":1082
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8835
      Width           =   1080
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   870
      Left            =   0
      TabIndex        =   9
      Top             =   8745
      Width           =   12360
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "NOTIFICAÇÃO NRO."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   510
      Left            =   120
      TabIndex        =   4
      Top             =   270
      Width           =   3840
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "PDV"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   435
      Left            =   5655
      TabIndex        =   3
      Top             =   270
      Width           =   1020
   End
   Begin VB.Label lblNotificacao 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4020
      TabIndex        =   2
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label lblPDV 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6495
      TabIndex        =   1
      Top             =   240
      Width           =   1575
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1050
      Left            =   -30
      TabIndex        =   5
      Top             =   -15
      Width           =   12420
   End
End
Attribute VB_Name = "frmPDV_Notif_Det"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CodigoNotificacao As Long
Public CodigoPDV As Integer
Private bFormActive As Boolean

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdReparo_Click()
On Error GoTo skfkjdsk
Dim rstTmpPend As New ADODB.Recordset
Dim rstTmpPendDet As New ADODB.Recordset

Set rstTmpPendDet = dbgPendenciasProdutos.DataSource
If rstTmpPendDet.AbsolutePosition > 0 Then
   Set CadastroProdutos.rstPendencias = rstTmpPendDet
   CadastroProdutos.Show 1
End If




Exit Sub
skfkjdsk:
MsgBox Err.Description
End Sub

Private Sub dbgNotificacaoDET_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNotificacaoDET.DataSource
If rstTmp.AbsolutePosition > 0 Then
   Set dbgPendenciasProdutos.DataSource = GerenciaPDV_ListarNotificacoesDetalhes_Info(rstTmp.Fields("codigoproduto").Value, CDbl(CodigoNotificacao))
Else
    Set dbgPendenciasProdutos.DataSource = Nothing
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    
    If Not InicarUI() Then Unload Me
       
       
    bFormActive = True
    
End If
End Sub

Function InicarUI() As Boolean
On Error GoTo skjsk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = GerenciaPDV_ListarNotificacoesDetalhes(CDbl(CodigoNotificacao))

Set dbgNotificacaoDET.DataSource = rstTmp
If rstTmp.AbsolutePosition > 0 Then
   lblNotificacao = CodigoNotificacao
   lblPDV = CodigoPDV
   
   dbgNotificacaoDET_RowColChange 0, 0
   dbgNotificacaoDET.SetFocus
End If

InicarUI = True

Exit Function
skjsk:
MsgBox Err.Description
End Function

Private Sub Form_Load()
bFormActive = False
End Sub

