VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frm_c_Grid 
   BackColor       =   &H00BDD0D0&
   BorderStyle     =   0  'None
   ClientHeight    =   7605
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10665
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7605
   ScaleWidth      =   10665
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmFiltrar 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Caption         =   "Filtrar"
      ForeColor       =   &H00FFFFFF&
      Height          =   4095
      Left            =   1575
      TabIndex        =   7
      Top             =   1035
      Visible         =   0   'False
      Width           =   3360
      Begin VB.CommandButton cmdFiltrar 
         Caption         =   "&Filtrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   285
         TabIndex        =   14
         Top             =   3390
         Width           =   2730
      End
      Begin VB.ListBox dlOpcoesFiltro 
         Appearance      =   0  'Flat
         BackColor       =   &H80000018&
         Height          =   2955
         ItemData        =   "frm_c_Grid.frx":0000
         Left            =   270
         List            =   "frm_c_Grid.frx":001F
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   375
         Visible         =   0   'False
         Width           =   2715
      End
      Begin VB.Label lblFiltrar 
         AutoSize        =   -1  'True
         Height          =   3735
         Left            =   75
         TabIndex        =   10
         Top             =   225
         Width           =   3165
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Filtrar"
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
         Height          =   285
         Left            =   90
         TabIndex        =   9
         Top             =   30
         Width           =   2505
      End
   End
   Begin VB.Frame frmBusca 
      BackColor       =   &H00BDD0D0&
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
      Height          =   1095
      Left            =   270
      TabIndex        =   5
      Top             =   5415
      Width           =   6165
      Begin MSMask.MaskEdBox txtBusca 
         Height          =   375
         Left            =   210
         TabIndex        =   2
         Top             =   615
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.ComboBox cbCampo 
         Height          =   315
         ItemData        =   "frm_c_Grid.frx":003E
         Left            =   210
         List            =   "frm_c_Grid.frx":0048
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   270
         Width           =   5325
      End
      Begin MSMask.MaskEdBox txtBusca2 
         Height          =   375
         Left            =   3030
         TabIndex        =   3
         Top             =   615
         Visible         =   0   'False
         Width           =   2490
         _ExtentX        =   4392
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.Label lblMensageEntre 
         BackStyle       =   0  'Transparent
         Caption         =   "A"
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
         Left            =   2790
         TabIndex        =   6
         Top             =   705
         Visible         =   0   'False
         Width           =   180
      End
      Begin VB.Image imgConsultar 
         Height          =   480
         Left            =   5580
         Picture         =   "frm_c_Grid.frx":0052
         Top             =   390
         Width           =   480
      End
   End
   Begin VB.Frame frameBotoes 
      BackColor       =   &H0080FFFF&
      BorderStyle     =   0  'None
      Height          =   690
      Left            =   -60
      TabIndex        =   4
      Top             =   6900
      Width           =   10755
      Begin VB.CommandButton cmdSelecionar 
         Caption         =   "&Selecionar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   315
         TabIndex        =   17
         Top             =   195
         Width           =   1575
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
         Height          =   390
         Left            =   2520
         TabIndex        =   16
         Top             =   195
         Width           =   1575
      End
      Begin VB.CommandButton cmdRemoverFiltro 
         Caption         =   "&Limpar Filtro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   4755
         TabIndex        =   15
         Top             =   180
         Width           =   1575
      End
   End
   Begin VB.Frame frmGrid 
      Height          =   4830
      Left            =   270
      TabIndex        =   13
      Top             =   600
      Width           =   10065
      Begin MSDataGridLib.DataGrid dbgResultado 
         Height          =   4530
         Left            =   60
         TabIndex        =   0
         Top             =   195
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   7990
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         HeadLines       =   1
         RowHeight       =   17
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   1
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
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
            MarqueeStyle    =   2
            BeginProperty Column00 
            EndProperty
         EndProperty
      End
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   45
      Picture         =   "frm_c_Grid.frx":1D4C
      Top             =   0
      Width           =   480
   End
   Begin VB.Label lblCaption 
      BackColor       =   &H0080FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "   CONSULTAR CLIENTE POR - NOME"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   600
      TabIndex        =   11
      Top             =   105
      Width           =   8790
   End
   Begin VB.Label Label3 
      BackColor       =   &H00000000&
      ForeColor       =   &H00800000&
      Height          =   450
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   10650
   End
End
Attribute VB_Name = "frm_c_Grid"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bJaPreparouUI As Boolean


Private Sub cbCampo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{TAB}"
End Sub

Private Sub cbCampo_LostFocus()
On Error GoTo ksdjskj

Dim cbusca As New c_Grid_Busca
Set cbusca = clBusca_Grid(cbCampo.ListIndex + 1)

If cbusca.Mascara <> txtBusca.Mask Then
   txtBusca.Mask = ""
   txtBusca = ""
   txtBusca2.Mask = ""
   txtBusca2 = ""
End If
If Len(Trim(cbusca.Mascara)) > 0 Then
   txtBusca.Mask = cbusca.Mascara
Else
   txtBusca.Mask = ""
   txtBusca2.Mask = ""
End If
If cbCampo.ItemData(cbCampo.ListIndex) > 0 Then
   txtBusca2.Visible = True
   lblMensageEntre.Visible = True
   If Len(Trim(cbusca.Mascara)) > 0 Then
      txtBusca2.Mask = cbusca.Mascara
   End If
Else
   txtBusca2.Visible = False
   lblMensageEntre.Visible = False
End If



Exit Sub
ksdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Form_KeyPress (27)
End Sub

Private Sub cmdFiltrar_Click()
On Error GoTo sfkjdfk


Dim clListaSelecionada As New Collection
For i = 0 To dlOpcoesFiltro.ListCount - 1
    If dlOpcoesFiltro.Selected(i) Then
       clListaSelecionada.Add dlOpcoesFiltro.List(i)
    End If
Next

If clListaSelecionada.Count > 0 Then
   If Not FiltrarResultSet(dbgResultado.Columns(dbgResultado.Col).DataField, clListaSelecionada) Then
      MsgBox "Não foi possível realizar o filtro selecionado", vbExclamation
   Else
      dbgResultado.SetFocus
   End If
Else
    MsgBox "Não foi selecionado nenhum item na lista", vbExclamation
End If


Exit Sub
sfkjdfk:
MsgBox Err.Description
End Sub


Private Sub cmdFiltrar_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub cmdFiltrar_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
    AjustaLayout_ListValoresDistintos (0)
End If
End Sub

Private Sub cmdFiltrar_LostFocus()
Me.KeyPreview = True
End Sub

Private Sub cmdRemoverFiltro_Click()
On Error GoTo skdjsk


rstTmp.Filter = adFilterNone

Set dbgResultado.DataSource = rstTmp

DefinirLayout_Grid

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub cmdSelecionar_Click()
On Error GoTo sdkjskj
Dim rstGrid As ADODB.Recordset

Set rstGrid = dbgResultado.DataSource

If rstGrid.AbsolutePosition > 0 Then
   For i = 0 To rstGrid.Fields.Count - 1
       clRegistroSelecionado.Add rstGrid.Fields(i).Value, rstGrid.Fields(i).Name
   Next
   Form_KeyPress (27)
End If


Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

 

Private Sub dbgResultado_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo DKJSKDJS
If ColIndex >= 0 Then
   Dim cNomeColuna As String
   cNomeColuna = dbgResultado.Columns(ColIndex).DataField
   If Not AjustaLayout_ListValoresDistintos(ColIndex) Then Exit Sub
    
   If Not VerificarSeExisteColecaoDeValoresDistintos(cNomeColuna) Then
     If Not InicializarValoresDistintos(cNomeColuna) Then
        MsgBox "Não foi possível inicializar os valores distintos", vbExclamation
        Exit Sub
     End If
   End If
   If Not ExibirValoresDistintosNoList(cNomeColuna) Then
       MsgBox "Não foi possível exibir os valores distintos", vbExclamation
      Exit Sub
   End If
End If

Exit Sub
DKJSKDJS:
MsgBox Err.Description
End Sub
Function ExibirValoresDistintosNoList(cNomeColuna As String) As Boolean
On Error GoTo dkfjdkj
Dim clListaValores As Collection

Set clListaValores = clListaValoresDistintosFiltro(cNomeColuna)
dlOpcoesFiltro.Clear
For i = 1 To clListaValores.Count
    dlOpcoesFiltro.AddItem clListaValores(i)
Next
Set clListaValores = Nothing


ExibirValoresDistintosNoList = True

Exit Function
dkfjdkj:
MsgBox Err.Description

End Function
Function VerificarSeExisteColecaoDeValoresDistintos(cNomeColuna As String) As Boolean
On Error GoTo dkfsjfkdj

clListaValoresDistintosFiltro.Item (cNomeColuna)

VerificarSeExisteColecaoDeValoresDistintos = True

Exit Function
dkfsjfkdj:

End Function
Function AjustaLayout_ListValoresDistintos(nColIndex As Integer) As Boolean
On Error GoTo skdjsk

If dlOpcoesFiltro.Visible = True Then
    dlOpcoesFiltro.Visible = False
    frmFiltrar.Visible = False
    dbgResultado.SetFocus
    Exit Function
End If

dlOpcoesFiltro.Width = dbgResultado.Columns(nColIndex).Width
dlOpcoesFiltro.Visible = True
'dbgResultado.RowTop(dbgResultado.Row)
frmFiltrar.Top = dbgResultado.Top + dbgResultado.RowHeight
frmFiltrar.Left = dbgResultado.Columns(nColIndex).Left + dbgResultado.Left
frmFiltrar.Width = dbgResultado.Columns(nColIndex).Width + 500
frmFiltrar.Visible = True
lblFiltrar.Width = dbgResultado.Columns(nColIndex).Width + 300
cmdFiltrar.Width = dbgResultado.Columns(nColIndex).Width
dlOpcoesFiltro.SetFocus
AjustaLayout_ListValoresDistintos = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function
Private Sub dbgResultado_GotFocus()
On Error GoTo skdjsk


Me.KeyPreview = False


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub dbgResultado_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   cmdSelecionar_Click
Else
    Form_KeyPress (KeyAscii)
End If
End Sub

Private Sub dbgResultado_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo skdjsk

If KeyCode = vbKeyBack Then
   txtBusca.SetFocus
   SendKeys "{end}" + "{backspace}"
ElseIf KeyCode = vbKeyDown And Shift = 4 Then
        dbgResultado_ButtonClick (dbgResultado.Col)
End If

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub dbgResultado_LostFocus()
On Error GoTo skdjsk


Me.KeyPreview = True


Exit Sub
skdjsk:
MsgBox Err.Description

End Sub

Private Sub dbgResultado_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
dlOpcoesFiltro.Visible = False
frmFiltrar.Visible = False
End Sub

Private Sub dlOpcoesFiltro_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub dlOpcoesFiltro_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
   AjustaLayout_ListValoresDistintos (0)
ElseIf KeyAscii = 13 Then
        cmdFiltrar_Click
End If

End Sub

Private Sub dlOpcoesFiltro_LostFocus()
Me.KeyPreview = True
End Sub

Public Sub PreparaUI()
On Error GoTo askdsakjk

If cbCampo.ListCount > 0 Then
   cbCampo.Enabled = True
   cbCampo = cbCampo.List(nIndiceBuscaPadrao)

    'txtBusca.SetFocus  ,ns.z
    If Len(Trim(cTextoBuscaPadrao)) > 0 Then
       Dim bBusca As c_Grid_Busca
       Set bBusca = clBusca_Grid(nIndiceBuscaPadrao + 1)
       txtBusca = cTextoBuscaPadrao
       txtBusca.Mask = bBusca.Mascara
       If cbCampo.ItemData(nIndiceBuscaPadrao) > 0 Then
          txtBusca2.Visible = True
          txtBusca2.Mask = bBusca.Mascara
          txtBusca2 = cTextoBuscaPadrao
       Else
          txtBusca2.Visible = False
          txtBusca2 = ""
       End If
       imgConsultar_DblClick
       SendKeys "{end}"
    End If
Else
   dbgResultado.SetFocus
End If
Exit Sub
askdsakjk:
MsgBox Err.Description
Resume Next
End Sub




Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo skdjsk


If KeyAscii = 27 Then
   'frm_c_Grid.WindowState = 1
   Unload Me
ElseIf KeyAscii = 13 Then
       
End If


Exit Sub
skdjsk:
MsgBox Err.Description

End Sub


Private Sub Form_Resize()
On Error GoTo sdjskj

    
   If Not bJaPreparouUI Then
       PreparaUI
       bJaPreparouUI = True
    End If
    
    AtualizaLayOut
    
    PreencherComboBusca
    
    If cbCampo.ListCount > 0 Then
       cbCampo.Enabled = True
       cbCampo = cbCampo.List(nIndiceBuscaPadrao)
    End If
    
Exit Sub
sdjskj:
MsgBox Err.Description
End Sub
Sub AtualizaLayOut()
On Error GoTo sjdksj


frmGrid.Width = frm_c_Grid.Width - 500
dbgResultado.Width = frm_c_Grid.Width - 700
frameBotoes.Width = frm_c_Grid.Width + 100
frameBotoes.Top = frm_c_Grid.Height - 700

frmBusca.Top = frameBotoes.Top - frmBusca.Height
If frmBusca.Visible Then
   frmGrid.Height = frmBusca.Top - 600
Else
   frmGrid.Height = frameBotoes.Top - 600
End If
dbgResultado.Height = frmGrid.Height - 300
frm_c_Grid.Width = nAltura_Form_Grid
frm_c_Grid.Height = nLargura_Form_Grid

PreencherComboBusca


Exit Sub
sjdksj:
MsgBox Err.Description
End Sub
Private Sub imgConsultar_DblClick()
On Error GoTo kfjdkfj

If cbCampo.ListIndex >= 0 And Len(Trim(txtBusca)) > 0 Then
   Dim bBusca As New c_Grid_Busca
   Set bBusca = clBusca_Grid(cbCampo.ListIndex + 1)
   If VerificarInformacoesBusca(bBusca, txtBusca, txtBusca2) Then
        If Pesquisar(cbCampo.ListIndex, IIf(bBusca.Mascara = "99/99/99", Format(txtBusca, "mm/dd/yy"), txtBusca), IIf(bBusca.Mascara = "99/99/99", Format(txtBusca2, "mm/dd/yy"), txtBusca2)) Then
           Set dbgResultado.DataSource = rstTmp
           dbgResultado.Refresh
           DefinirLayout_Grid
           ResetarListaValoresDistintos
           If bNaoExibirMSG_Inicial_Grid Then
              If rstTmp.RecordCount = 0 Then
                 MsgBox "A informação digitada não foi localizada", vbExclamation
              End If
              bNaoExibirMSG_Inicial_Grid = False
           End If
           txtBusca.SetFocus
        End If
        
   End If
End If


Exit Sub
kfjdkfj:
MsgBox Err.Description
 Resume Next
End Sub

Function VerificarInformacoesBusca(bBusca As c_Grid_Busca, cTextoBusca As String, cTextoBusca2 As String) As Boolean
On Error GoTo kfjkfjdk

If bBusca.Mascara = "99/99/99" Then
   If Not IsDate(cTextoBusca) Then
      MsgBox "Data inválida", vbExclamation
      Exit Function
   End If
End If
If UCase(bBusca.OperadorBusca) = "BETWEEN" Then
    If bBusca.Mascara = "99/99/99" Then
       If Not IsDate(cTextoBusca2) Then
          MsgBox "Data inválida", vbExclamation
          Exit Function
       End If
    End If
End If
VerificarInformacoesBusca = True
Exit Function
kfjkfjdk:
MsgBox Err.Description
End Function


Private Sub txtBusca_GotFocus()
txtBusca.SelStart = 0
txtBusca.SelLength = Len(txtBusca)

End Sub

Private Sub txtBusca_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then
   If Not txtBusca2.Visible Then
      imgConsultar_DblClick
   Else
      txtBusca2.SetFocus
   End If
End If

End Sub

Private Sub txtBusca_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = vbKeyUp Then
   dbgResultado.SetFocus
   SendKeys "{RIGHT}" + "{LEFT}"
ElseIf KeyCode = vbKeyDown Then
       cmdSelecionar.SetFocus
End If
End Sub

Private Sub txtBusca2_GotFocus()
txtBusca2.SelStart = 0
txtBusca2.SelLength = Len(txtBusca2)

End Sub

Private Sub txtBusca2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   imgConsultar_DblClick
End If
End Sub


Private Sub txtBusca2_KeyUp(KeyCode As Integer, Shift As Integer)
        txtBusca_KeyUp KeyCode, Shift
End Sub
