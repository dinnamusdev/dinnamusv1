VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmPDVGerenciar 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Gerenciamento dos PDV"
   ClientHeight    =   9615
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12360
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9615
   ScaleWidth      =   12360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdResumo 
      Caption         =   "Resumo de Caixa"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   105
      Picture         =   "frmGerenciarPDV.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   8910
      Width           =   1665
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
      Height          =   675
      Left            =   11025
      Picture         =   "frmGerenciarPDV.frx":04CB
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   8895
      Width           =   1245
   End
   Begin VB.CheckBox chkListaAuto 
      BackColor       =   &H00000000&
      Caption         =   "Lista Automatica"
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
      Height          =   210
      Left            =   10590
      TabIndex        =   8
      Top             =   525
      Width           =   1740
   End
   Begin VB.CommandButton cmdAtualizar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   10590
      Picture         =   "frmGerenciarPDV.frx":154D
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   30
      Width           =   1725
   End
   Begin VB.CommandButton cmdEnviar2 
      Caption         =   "&Solicitar Mov."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Index           =   1
      Left            =   7320
      Picture         =   "frmGerenciarPDV.frx":25CF
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   30
      Width           =   1665
   End
   Begin VB.CommandButton cmdEnviar12 
      Caption         =   "&Enviar Cad."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Index           =   0
      Left            =   9000
      Picture         =   "frmGerenciarPDV.frx":3651
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   30
      Width           =   1575
   End
   Begin VB.Frame Frame1 
      Caption         =   "PDVs DISPONÍVEL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8040
      Left            =   0
      TabIndex        =   0
      Top             =   765
      Width           =   12375
      Begin VB.Timer Timer1 
         Interval        =   5000
         Left            =   11190
         Top             =   5940
      End
      Begin MSDataGridLib.DataGrid dbgPDV 
         Height          =   7635
         Left            =   120
         TabIndex        =   1
         Top             =   330
         Width           =   12090
         _ExtentX        =   21325
         _ExtentY        =   13467
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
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
            DataField       =   "StatusPDV"
            Caption         =   "Conexão"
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
            DataField       =   "ativo"
            Caption         =   "Status"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   5
               Format          =   ""
               HaveTrueFalseNull=   1
               TrueValue       =   "* OK *"
               FalseValue      =   "Inativo"
               NullValue       =   "Inativo"
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   7
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "CodigoPDV"
            Caption         =   "PDV"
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
            DataField       =   "host"
            Caption         =   "Host"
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
            DataField       =   "nomeoperador"
            Caption         =   "Operador"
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
            DataField       =   "nomecaixa"
            Caption         =   "Caixa"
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
            DataField       =   "status"
            Caption         =   "Status Caixa"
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
            DataField       =   "UltimoSincCadastro"
            Caption         =   "Ult.Sinc.Cad."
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
         BeginProperty Column08 
            DataField       =   "DiasDoUltimoSincCad"
            Caption         =   "Dias"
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
            DataField       =   "UltimoEnvioMovimento"
            Caption         =   "Ult.Recep.Mov"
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
         BeginProperty Column10 
            DataField       =   "DiasDoUlimoSincMov"
            Caption         =   "Dias"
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
               Alignment       =   2
               ColumnWidth     =   975,118
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnWidth     =   1110,047
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   555,024
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   1454,74
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1860,095
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1679,811
            EndProperty
            BeginProperty Column06 
               Alignment       =   2
               ColumnWidth     =   1305,071
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   1454,74
            EndProperty
            BeginProperty Column08 
               Alignment       =   2
               ColumnWidth     =   524,976
            EndProperty
            BeginProperty Column09 
               ColumnWidth     =   1470,047
            EndProperty
            BeginProperty Column10 
               Alignment       =   2
               ColumnWidth     =   524,976
            EndProperty
         EndProperty
      End
   End
   Begin VB.Label Label6 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   780
      Left            =   0
      TabIndex        =   6
      Top             =   8835
      Width           =   12375
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "GERENCIAR PDVs"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   510
      Left            =   150
      TabIndex        =   3
      Top             =   135
      Width           =   5865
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
      ForeColor       =   &H00FFFFFF&
      Height          =   825
      Left            =   0
      TabIndex        =   2
      Top             =   -15
      Width           =   12375
   End
End
Attribute VB_Name = "frmPDVGerenciar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Private DaoGerPDV As New DAO_DinnamuS.conexao
Private bFormActive As Boolean

Private Sub cmdAtualizar_Click()
InicarUI_Dbg
End Sub

 

Private Sub cmdResumo_Click()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgPDV.DataSource

If rstTmp.AbsolutePosition > 0 Then
   Dim Ativo As Boolean
   
   Ativo = IIf(IsNull(rstTmp.Fields("ativo")), False, rstTmp.Fields("ativo"))
   If Not Ativo Then
      MsgBox "O PDV não está mais ativo. Consulta não realizada", vbExclamation, "Resumo de Caixa"
      Exit Sub
   End If

   Dim CodigoCaixa As Integer
   CodigoCaixa = IIf(IsNull(rstTmp.Fields("caixapdv").Value), 0, rstTmp.Fields("caixapdv").Value)
   Dim rstCaixa As New ADODB.Recordset
   
   Set rstCaixa = DaoGerPDV.GerarResultSet("select c.controlecx,a.data from caixas c inner join abrircaixa a on c.controlecx=a.controlecx where c.codigo=" & CodigoCaixa)
   'Dim ControleCx As String
   If rstCaixa.RecordCount > 0 Then
      ConsultaGeralCaixa.PesquisarControleCX = rstCaixa.Fields("controlecx").Value
      ConsultaGeralCaixa.PesquisarData = rstCaixa.Fields("data").Value
      ConsultaGeralCaixa.Show 1
   End If
   

End If



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Function InicarUI_Dbg() As Boolean
On Error GoTo sdkjsjk

Dim Linha As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgPDV.DataSource
If rstTmp.State = 1 Then
    If rstTmp.AbsolutePosition > 0 Then
       Linha = rstTmp.AbsolutePosition
    End If
End If

Set rstTmp = GerenciaPDV_ListarPDV()
If rstTmp.AbsolutePosition > 0 And Linha > 0 And Linha <= rstTmp.RecordCount Then

   rstTmp.AbsolutePosition = Linha
   'dbgPDV.Col = Coluna
End If

Set dbgPDV.DataSource = rstTmp
InicarUI_Dbg = True


Exit Function
sdkjsjk:
MsgBox Err.Description

End Function

Private Function InicarUI() As Boolean
On Error GoTo sdkjsjk

If Not InicarUI_Dbg Then Exit Function
'If Not InicarUI_Notificacao Then Exit Function
InicarUI = True


Exit Function
sdkjsjk:
MsgBox Err.Description

End Function

Private Sub cmdOcultar_Click()
Me.WindowState = 1
End Sub


Private Sub Form_Activate()
If Not bFormActive Then
    If Not InicarUI() Then
        MsgBox "Não foi possíve iniciar a UI", vbExclamation, "GERENCIAR PDV"
        Unload Me
    Else
        bFormActive = True
    End If
    
End If

End Sub

Private Sub Form_Load()
    DaoGerPDV.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    DaoGerPDV.FechaConexaoUniversal , True
    
End Sub


Private Sub Timer1_Timer()
If chkListaAuto.Value Then
    InicarUI_Dbg
   ' InicarUI_Notificacao
End If
End Sub
