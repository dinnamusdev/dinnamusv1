VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmPDV_Notif 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "NOTIFICAÇÕES DOS PDVs"
   ClientHeight    =   8220
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9735
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   ScaleHeight     =   8220
   ScaleWidth      =   9735
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8115
      Left            =   75
      TabIndex        =   0
      Top             =   -105
      Width           =   9525
      Begin VB.CommandButton cmdConcluir 
         Caption         =   "&Concluir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   6915
         Picture         =   "frmPDV_Notif.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   570
         Width           =   1155
      End
      Begin VB.Frame Frame3 
         Caption         =   "STATUS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   285
         TabIndex        =   13
         Top             =   630
         Width           =   3780
         Begin VB.OptionButton opNaoConcluidas 
            Caption         =   "NÃO CONCLUIDAS"
            Height          =   195
            Left            =   195
            TabIndex        =   15
            Top             =   255
            Value           =   -1  'True
            Width           =   1800
         End
         Begin VB.OptionButton opConcluidas 
            Caption         =   "CONCLUIDAS"
            Height          =   195
            Left            =   2085
            TabIndex        =   14
            Top             =   255
            Width           =   1530
         End
      End
      Begin VB.CommandButton Command1 
         Appearance      =   0  'Flat
         BackColor       =   &H000000FF&
         Caption         =   "X"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8985
         MaskColor       =   &H00FFFFFF&
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   150
         Width           =   495
      End
      Begin VB.CommandButton cmdMinimizar 
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8460
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   150
         Width           =   495
      End
      Begin VB.Frame Frame1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4245
         Left            =   555
         TabIndex        =   3
         Top             =   3495
         Width           =   8490
         Begin VB.CommandButton cmdReparo 
            Caption         =   "&REPARAR PRODUTO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1605
            Left            =   7095
            Picture         =   "frmPDV_Notif.frx":1082
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   435
            Width           =   1185
         End
         Begin MSDataGridLib.DataGrid dbgNotificacaoDET 
            Height          =   1590
            Left            =   255
            TabIndex        =   5
            Top             =   450
            Width           =   6825
            _ExtentX        =   12039
            _ExtentY        =   2805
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
                  ColumnWidth     =   4889,764
               EndProperty
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgPendenciasProdutos 
            Height          =   1575
            Left            =   255
            TabIndex        =   6
            Top             =   2490
            Width           =   8025
            _ExtentX        =   14155
            _ExtentY        =   2778
            _Version        =   393216
            AllowUpdate     =   0   'False
            HeadLines       =   1
            RowHeight       =   29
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
               Size            =   13.5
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
                  FalseValue      =   ">>não<<"
                  NullValue       =   ">>não<<"
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   7
               EndProperty
            EndProperty
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  ColumnWidth     =   5774,74
               EndProperty
               BeginProperty Column01 
                  Alignment       =   2
                  ColumnWidth     =   1395,213
               EndProperty
            EndProperty
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "PENDÊNCIAS DO PRODUTO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   465
            Left            =   240
            TabIndex        =   8
            Top             =   2040
            Width           =   8070
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "DADOS DA NOTIFICAÇÃO"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   480
            Left            =   -45
            TabIndex        =   7
            Top             =   -60
            Width           =   8550
         End
      End
      Begin VB.CommandButton cmdCancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   8100
         Picture         =   "frmPDV_Notif.frx":2104
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   585
         Width           =   1155
      End
      Begin MSDataGridLib.DataGrid dbgNotificacoes 
         Height          =   1935
         Left            =   255
         TabIndex        =   2
         Top             =   1365
         Width           =   9015
         _ExtentX        =   15901
         _ExtentY        =   3413
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   24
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
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "ID"
            Caption         =   "NUM."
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
            DataField       =   "CODIGOPDV"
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
         BeginProperty Column02 
            DataField       =   "DATA"
            Caption         =   "HORARIO"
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
            DataField       =   "VISUAZALIDA"
            Caption         =   "CONCLUIDA"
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
               ColumnWidth     =   2310,236
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   1425,26
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   2355,024
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   2099,906
            EndProperty
         EndProperty
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   4590
         Left            =   255
         TabIndex        =   10
         Top             =   3315
         Width           =   9045
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "NOTIFICAÇÕES RECEBIDAS"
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
         Height          =   480
         Left            =   -90
         TabIndex        =   9
         Top             =   90
         Width           =   9660
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   5000
      Left            =   5160
      Top             =   195
   End
End
Attribute VB_Name = "frmPDV_Notif"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bFormActive As Boolean
Private Function InicarUI_Notificacao() As Boolean
On Error GoTo sdkjsjk
Dim TotRegistos As Integer
Dim Linha As Integer
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgNotificacoes.DataSource
If rstTmp.State = 1 Then
    If rstTmp.AbsolutePosition > 0 Then
       Linha = rstTmp.AbsolutePosition
       TotRegistos = rstTmp.RecordCount
    End If
End If



Set rstTmp = GerenciaPDV_ListarNotificacoes(IIf(opNaoConcluidas.Value, "NAO LIDAS", ""))


If rstTmp.AbsolutePosition > 0 And Linha > 0 And Linha <= rstTmp.RecordCount Then
   rstTmp.AbsolutePosition = Linha
End If

If rstTmp.RecordCount = 0 Then

    Set dbgPendenciasProdutos.DataSource = Nothing
    dbgPendenciasProdutos.Refresh
    
    Set dbgNotificacaoDET.DataSource = Nothing
    dbgNotificacaoDET.Refresh

End If

Set dbgNotificacoes.DataSource = rstTmp

If rstTmp.RecordCount > TotRegistos Then
   'CadastroProdutos.WindowState = 1
   Me.WindowState = 0
   dbgNotificacaoDET.SetFocus
End If

InicarUI_Notificacao = True

Exit Function
sdkjsjk:
MsgBox Err.Description

End Function

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdCancelar_Click()
On Error GoTo sdkjskdj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNotificacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
    If MsgBox("Confirma o cancelamento da notificação ?", vbQuestion + vbYesNo, "Cancelar Notificação") = vbYes Then
        GerenciarPDV_ExcluirNotificacao rstTmp.Fields("id").Value
        InicarUI_Notificacao
    End If
End If

Exit Sub
sdkjskdj:
MsgBox Err.Description
End Sub

Private Sub cmdConcluir_Click()
On Error GoTo sdkjskdj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNotificacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
    If MsgBox("Confirma a conclusão da notificação ?", vbQuestion + vbYesNo, "Concluir Notificação") = vbYes Then
        GerenciarPDV_AtualizarNotificacao rstTmp.Fields("id").Value
        InicarUI_Notificacao
    End If
End If

Exit Sub
sdkjskdj:
MsgBox Err.Description

End Sub

Private Sub cmdMinimizar_Click()
  Me.WindowState = 1
  CadastroProdutos.WindowState = 0
End Sub

Private Sub cmdReparo_Click()
On Error GoTo skfkjdsk
Dim rstTmpPend As New ADODB.Recordset
Dim rstTmpPendDet As New ADODB.Recordset

Set rstTmpPendDet = dbgPendenciasProdutos.DataSource
If rstTmpPendDet.AbsolutePosition > 0 Then
   Me.WindowState = 1
   Set CadastroProdutos.rstPendencias = rstTmpPendDet
   CadastroProdutos.Timer1.Enabled = True
   CadastroProdutos.WindowState = 0
End If

Exit Sub
skfkjdsk:
MsgBox Err.Description
End Sub

Private Sub cmdVisualizar_Click(Index As Integer)
On Error GoTo FJSKDJSK

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgNotificacoes.DataSource

If rstTmp.AbsolutePosition > 0 Then
    Dim IDNotificacao As Long
    IDNotificacao = rstTmp.Fields("id").Value
    frmPDV_Notif_Det.CodigoNotificacao = IDNotificacao
    frmPDV_Notif_Det.CodigoPDV = rstTmp.Fields("codigopdv").Value
    frmPDV_Notif_Det.Show 1
    ''GerenciarPDV_AtualizarNotificacao idNotificacao
    InicarUI_Notificacao
End If


Exit Sub
FJSKDJSK:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()
Unload Me
 CadastroProdutos.WindowState = 0
End Sub

Private Sub Command2_Click()

End Sub

Private Sub dbgNotificacaoDET_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo DJSKDJS
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgNotificacaoDET.DataSource
If rstTmp.State = 1 Then
    If rstTmp.AbsolutePosition > 0 Then
        Set dbgPendenciasProdutos.DataSource = GerenciaPDV_ListarNotificacoesDetalhes_Info(rstTmp.Fields("codigoproduto").Value, rstTmp.Fields("idnotificacao").Value)
    Else
        Set dbgPendenciasProdutos.DataSource = Nothing
    End If
    Exit Sub
End If
Exit Sub
DJSKDJS:
MsgBox Err.Description
End Sub

Private Sub dbgNotificacoes_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNotificacoes.DataSource
If rstTmp.AbsolutePosition > 0 Then
  IniciarDBGProdutosNotificacao rstTmp.Fields("id").Value
Else
    Set dbgNotificacaoDET.DataSource = Nothing
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Private Function IniciarDBGProdutosNotificacao(IDNotificacao As Long) As Boolean
On Error GoTo skjskjd
Dim Linha As Integer
Dim rstTmpProdutoNotificados As New ADODB.Recordset
Set rstTmpProdutoNotificados = dbgNotificacaoDET.DataSource
If rstTmpProdutoNotificados.State = 1 Then
    If rstTmpProdutoNotificados.RecordCount > 0 Then
       Linha = rstTmpProdutoNotificados.AbsolutePosition
    End If
End If

Set rstTmpProdutoNotificados = GerenciaPDV_ListarNotificacoesDetalhes(CDbl(IDNotificacao))

If Linha <= rstTmpProdutoNotificados.RecordCount And Linha > 0 Then
   rstTmpProdutoNotificados.AbsolutePosition = Linha
End If

Set dbgNotificacaoDET.DataSource = rstTmpProdutoNotificados



Exit Function
skjskjd:
MsgBox Err.Description
End Function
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
 bFormActive = False
End Sub


Private Function InicarUI() As Boolean
On Error GoTo sdkjsjk
Dim rstTmp As New ADODB.Recordset
'If Not InicarUI_Dbg Then Exit Function
If Not InicarUI_Notificacao Then Exit Function

dbgNotificacoes_RowColChange 0, 0

dbgNotificacaoDET_RowColChange 0, 0

Set rstTmp = dbgNotificacoes.DataSource
If rstTmp.RecordCount = 0 Then
   InicarUI = True
   cmdMinimizar_Click
   Exit Function
End If

InicarUI = True



Exit Function
sdkjsjk:
MsgBox Err.Description

End Function



Private Sub opConcluidas_Click()
InicarUI_Notificacao
End Sub

Private Sub opNaoConcluidas_Click()
InicarUI_Notificacao
End Sub

Private Sub Timer1_Timer()
InicarUI_Notificacao
End Sub


