VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form ManutencaoLotes_IncluirEditar 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Manutençao de Lotes"
   ClientHeight    =   5460
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6750
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5460
   ScaleWidth      =   6750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      ForeColor       =   &H80000008&
      Height          =   4125
      Left            =   60
      TabIndex        =   13
      Top             =   120
      Width           =   6540
      Begin VB.Frame Frame2 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Unidade de Tempo"
         Height          =   1245
         Left            =   3105
         TabIndex        =   8
         Top             =   2670
         Width           =   1785
         Begin VB.OptionButton opAno 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Ano"
            Height          =   195
            Left            =   195
            TabIndex        =   6
            Top             =   915
            Width           =   1080
         End
         Begin VB.OptionButton opMes 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Mês"
            Height          =   195
            Left            =   195
            TabIndex        =   5
            Top             =   600
            Width           =   1080
         End
         Begin VB.OptionButton opDia 
            BackColor       =   &H00E0E0E0&
            Caption         =   "Dia"
            Height          =   195
            Left            =   195
            TabIndex        =   4
            Top             =   315
            Value           =   -1  'True
            Width           =   1080
         End
      End
      Begin VB.TextBox txtQtUnidade 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2190
         TabIndex        =   3
         Top             =   2730
         Width           =   795
      End
      Begin MSMask.MaskEdBox mskDataValidade 
         Height          =   345
         Left            =   4995
         TabIndex        =   7
         Top             =   2730
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   609
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   8
         Format          =   "dd/m/yyyy"
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataCombo dcFabricante 
         Height          =   315
         Left            =   2145
         TabIndex        =   1
         Top             =   1380
         Width           =   4140
         _ExtentX        =   7303
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         Style           =   2
         Text            =   ""
      End
      Begin VB.TextBox txtLote 
         Appearance      =   0  'Flat
         Height          =   345
         Left            =   2130
         TabIndex        =   0
         Top             =   735
         Width           =   4140
      End
      Begin MSMask.MaskEdBox mskDataFabricacao 
         Height          =   345
         Left            =   2160
         TabIndex        =   2
         Top             =   2040
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   609
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   8
         Mask            =   "99/99/99"
         PromptChar      =   "_"
      End
      Begin VB.Label lblOperacao 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "INCLUSÃO DO LOTE"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   420
         Left            =   90
         TabIndex        =   18
         Top             =   210
         Width           =   6315
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " DATA DA FABRICAÇÃO"
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   105
         TabIndex        =   17
         Top             =   2040
         Width           =   1980
      End
      Begin VB.Label Label3 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " DATA DA VALIDADE"
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   120
         TabIndex        =   16
         Top             =   2730
         Width           =   1980
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " FABRICANTE"
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   90
         TabIndex        =   15
         Top             =   1365
         Width           =   1980
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   " LOTE"
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   90
         TabIndex        =   14
         Top             =   735
         Width           =   1980
      End
   End
   Begin VB.Frame Frame9 
      BackColor       =   &H00E0E0E0&
      Height          =   1050
      Left            =   75
      TabIndex        =   11
      Top             =   4305
      Width           =   6510
      Begin VB.CommandButton cmdGravar 
         Caption         =   "&Gravar"
         Height          =   765
         Left            =   1440
         Picture         =   "ManutencaoLotes_IncluirEditar.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdFechar 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   3975
         Picture         =   "ManutencaoLotes_IncluirEditar.frx":1193
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   180
         Width           =   1095
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   885
         Left            =   30
         TabIndex        =   12
         Top             =   135
         Width           =   6435
      End
   End
End
Attribute VB_Name = "ManutencaoLotes_IncluirEditar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private ltdLoteDinnamus As New LoteDinnamuS
Public cIdLote As String

Private Sub cmdApagar_Click()

End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo asjdjasjh
Dim bRetorno As Boolean

If Not Valida_Dados_Obrigatorio_Lotes() Then Exit Sub

With ltdLoteDinnamus
     .LoteVO.DataFabricacao = mskDataFabricacao
     .LoteVO.DataValidade = mskDataValidade
     .LoteVO.fabricante = dcFabricante.BoundText
     .LoteVO.idLote = txtLote
     .LoteVO.QtUnidadeTempo = IIf(Not IsNumeric(txtQtUnidade), 0, txtQtUnidade)
     .LoteVO.UnidadeTempo = IIf(opDia.Value, "d", IIf(opMes.Value, "m", IIf(opAno, "yy", "")))
     If Len(Trim(cIdLote)) > 0 Then
        bRetorno = .Alterar_Lote(.LoteVO, cIdLote)
     Else
        bRetorno = .Incluir_Lote(.LoteVO)
     End If
     If Not bRetorno Then
        MsgBox "Não foi possível realizar a operação solicitada !! ", vbExclamation, Me.Caption
     Else
        LimpaControles
        MsgBox "Operação solicitada realizada com sucesso !!", vbInformation, Me.Caption
        If Len(Trim(cIdLote)) > 0 Then Unload Me
        txtLote.SetFocus
     End If
End With

Exit Sub
asjdjasjh:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
  
End Sub

Private Sub Form_Load()
   Inicializa_DC_Fabricante
   If Len(Trim(cIdLote)) > 0 Then
      CarregaDados_VO
   End If
End Sub
Sub CarregaDados_VO()
On Error GoTo skdjsjkj
 
With ltdLoteDinnamus
    Set .LoteVO = .Consultar_Lote(cIdLote)
    txtLote = cIdLote
    dcFabricante.BoundText = .LoteVO.fabricante
    mskDataFabricacao = .LoteVO.DataFabricacao
    mskDataValidade = .LoteVO.DataValidade
    If .LoteVO.UnidadeTempo = "d" Then
        opDia.Value = True
    ElseIf .LoteVO.UnidadeTempo = "m" Then
           opMes.Value = True
    ElseIf .LoteVO.UnidadeTempo = "yy" Then
            opAno.Value = True
    End If
    txtQtUnidade = .LoteVO.QtUnidadeTempo
End With

Exit Sub
skdjsjkj:
MsgBox Err.Description
End Sub
Function Inicializa_DC_Fabricante() As Boolean
On Error GoTo skdjksj


dcFabricante.ListField = "nome"
dcFabricante.BoundColumn = "codigo"
Set dcFabricante.RowSource = ManutencaoLotes.Dao_ConexaoDinnamuS.GerarResultSet("select codigo,nome from fabricante where loja=" & RetornaCodigoLojaMatriz)

Inicializa_DC_Fabricante = True

Exit Function
skdjksj:
MsgBox Err.Description
End Function

Function Valida_Dados_Obrigatorio_Lotes() As Boolean
On Error GoTo skdjskj

If Len(Trim(txtLote)) = 0 Then
   MsgBox "Informe a identificação do Lote", vbInformation, Me.Caption
   Exit Function
End If
If Not IsNumeric(dcFabricante.BoundText) Then
   MsgBox "Informe o fabricante do Lote", vbInformation, Me.Caption
   Exit Function
End If
If Not IsDate(mskDataFabricacao) Then
   MsgBox "Data de validade inválida !!!", vbInformation, Me.Caption
   Exit Function
End If
If Not IsDate(mskDataValidade) Then
   MsgBox "Data de validade inválida !!!", vbInformation, Me.Caption
   Exit Function
End If

Valida_Dados_Obrigatorio_Lotes = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

 
Sub LimpaControles()
On Error GoTo skjdsk
txtLote = ""
txtQtUnidade = ""
dcFabricante = ""
mskDataFabricacao.Mask = ""
mskDataFabricacao = ""
mskDataFabricacao.Mask = "99/99/99"
mskDataValidade.Mask = ""
mskDataValidade = ""
mskDataValidade.Mask = "99/99/99"
opDia.Value = True

Exit Sub
skjdsk:
MsgBox Err.Description
End Sub

 

Private Sub mskDataFabricacao_LostFocus()
If Not IsDate(mskDataFabricacao) Then
   MsgBox "Informe uma data válida !!!", vbInformation, Me.Caption
   mskDataFabricacao = "01/01/01"
End If
End Sub

Private Sub mskDataValidade_GotFocus()
On Error GoTo skdjskj
If IsNumeric(txtQtUnidade) Then
   mskDataValidade = DateAdd(IIf(opDia.Value, "d", IIf(opMes.Value, "m", IIf(opAno.Value, "yyyy", "d"))), txtQtUnidade, mskDataFabricacao)
   mskDataValidade.SelStart = 0
   mskDataValidade.SelLength = Len(mskDataValidade)
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
 
Private Sub opAno_GotFocus()
mskDataValidade_GotFocus
End Sub

Private Sub opDia_GotFocus()
mskDataValidade_GotFocus
End Sub

Private Sub opMes_GotFocus()
mskDataValidade_GotFocus
End Sub
