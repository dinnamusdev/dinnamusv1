VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmFiltrar 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Filtrar"
   ClientHeight    =   4080
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   10545
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4080
   ScaleWidth      =   10545
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   6915
      Picture         =   "frmFiltrar.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3120
      Width           =   1755
   End
   Begin VB.Frame Frame1 
      Height          =   60
      Left            =   -15
      TabIndex        =   7
      Top             =   2940
      Width           =   10590
   End
   Begin VB.CommandButton cmdAddCriterio 
      Caption         =   "ADICIONAR CRITÉRIO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   120
      Picture         =   "frmFiltrar.frx":054E
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3120
      Width           =   1755
   End
   Begin VB.CommandButton cmdRemoverCriterio 
      Caption         =   "REMOVER CRITÉRIO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   1875
      Picture         =   "frmFiltrar.frx":09CF
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3120
      Width           =   1755
   End
   Begin VB.CommandButton cmdLimparCampo 
      Caption         =   "LIMPAR CAMPO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   3630
      Picture         =   "frmFiltrar.frx":0E00
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3120
      Width           =   1755
   End
   Begin VB.ComboBox cbOperador 
      Height          =   315
      ItemData        =   "frmFiltrar.frx":1231
      Left            =   765
      List            =   "frmFiltrar.frx":123B
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   1800
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton cmdFechar 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   8685
      Picture         =   "frmFiltrar.frx":1246
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3120
      Width           =   1755
   End
   Begin MSDataGridLib.DataGrid dbgFiltros 
      Height          =   2760
      Left            =   45
      TabIndex        =   0
      Top             =   75
      Width           =   10440
      _ExtentX        =   18415
      _ExtentY        =   4868
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      HeadLines       =   1
      RowHeight       =   19
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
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
      BeginProperty Column01 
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
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   4140
      Left            =   -30
      TabIndex        =   1
      Top             =   -30
      Width           =   10635
   End
End
Attribute VB_Name = "frmFiltrar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public OK As Boolean
Public nIDTemplate As Integer
Public rstFiltros As ADODB.Recordset
Private bForm As Boolean

 

Private Sub cbOperador_Click()
On Error GoTo dkjsdk

dbgFiltros.Columns(dbgFiltros.Col).Value = cbOperador
dbgFiltros.Refresh
cbOperador.Visible = False
dbgFiltros.SetFocus

Exit Sub
dkjsdk:
MsgBox Err.Description
End Sub

Private Sub cbOperador_LostFocus()
cbOperador.Visible = False
End Sub

Private Sub cmdAddCriterio_Click()
On Error GoTo skdjskj

NovoRegistro

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
On Error GoTo skdjk

Unload Me

Exit Sub
skdjk:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()



End Sub
Function AbrirComboOperador(Colunas As Integer) As Boolean
On Error GoTo kdjskj

If dbgFiltros.Columns(Colunas).Caption = "" Then
   SendKeys "%{down}"
   cbOperador.Visible = True
   cbOperador.Top = 310 + dbgFiltros.Top + (310 * dbgFiltros.Row)
   cbOperador.Left = dbgFiltros.Left + dbgFiltros.Columns(Colunas).Left
   cbOperador.Width = 520
   cbOperador.SetFocus
End If

Exit Function
kdjskj:
MsgBox Err.Description

End Function

Private Sub Command2_Click()

End Sub

Private Sub cmdLimparCampo_Click()
On Error GoTo skdjskj


Dim rst As New ADODB.Recordset

Set rst = dbgFiltros.DataSource
Dim nReg As Integer
nReg = rst.AbsolutePosition
If nReg > 0 Then
    If dbgFiltros.Col >= 0 Then
       dbgFiltros.Columns(dbgFiltros.Col).Value = ""
       dbgFiltros.Columns(dbgFiltros.Col - 1).Value = ""
       dbgFiltros.Refresh
    End If
End If


Exit Sub
skdjskj:
MsgBox Err.Description


End Sub

Private Sub cmdOK_Click()
Set frmBI.rstFiltros_Definidos = rstFiltros

bModificouTemplate = True

OK = True

Unload Me

End Sub

Private Sub cmdRemoverCriterio_Click()
On Error GoTo skdjskj


Dim rst As New ADODB.Recordset

Set rst = dbgFiltros.DataSource
Dim nReg As Integer
nReg = rst.AbsolutePosition
If nReg > 0 Then
    rst.Delete
    dbgFiltros.Refresh
    If nReg = 1 Then
       BI_IniciarFiltrosVazio rst, New ADODB.Recordset
    End If

End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub dbgFiltros_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo sdkjsjkj
If ColIndex < 0 Then Exit Sub
   
If dbgFiltros.Columns(ColIndex).Caption = "" Then
  AbrirComboOperador ColIndex
  frmBI.bModificouTemplate = True
Else
    frmFiltrarListarTabela.cNomeCampo = dbgFiltros.Columns(ColIndex).DataField
    frmBI.bModificouTemplate = True
    Dim cIndice As String
    cIndice = dbgFiltros.Columns(ColIndex).DataField & "0"
    frmFiltrarListarTabela.nIDTemplate = nIDTemplate
    frmFiltrarListarTabela.cNomeCampoQuery = clNomeCamposQuery(cIndice)
    frmFiltrarListarTabela.Show 1
    Dim cTextoSelecionado As String
       
    
    cTextoSelecionado = Left(frmFiltrarListarTabela.Selecionado, 200)
    
    If Len(Trim(cTextoSelecionado)) > 0 Then
       Dim rst As New ADODB.Recordset
       Set rst = dbgFiltros.DataSource
       Dim cColuna As String
       cColuna = dbgFiltros.Columns(ColIndex).DataField
       Dim nLinha As Integer
       nLinha = rst.AbsolutePosition
       rst.MoveFirst
       rst.Find cColuna & "='" & cTextoSelecionado & "'"
       
       If Not rst.EOF Then
          MsgBox "A INFORMAÇÃO NÃO PODE SER DUPLICADA", vbExclamation
          Exit Sub
       End If
       rst.AbsolutePosition = nLinha
       'If Len(Trim(dbgFiltros.Columns(ColIndex - 1).Value)) = 0 Then
        dbgFiltros.Columns(ColIndex - 1).Value = "="
       'End If
       dbgFiltros.Columns(ColIndex).Value = cTextoSelecionado
       dbgFiltros.Refresh
    End If
End If


Exit Sub
sdkjsjkj:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_Activate()

If Not bForm Then
   If Not IniciarUI Then Unload Me
   bForm = True
End If

End Sub

Function IniciarUI() As Boolean
On Error GoTo dskjdkjs

'If Not IniciarUI_RstFiltro() Then Exit Function


Set dbgFiltros.DataSource = rstFiltros

If rstFiltros.RecordCount = 0 Then
  rstFiltros.AddNew
End If



BI_AjustarUI_Grid dbgFiltros

IniciarUI = True

Exit Function
dskjdkjs:
MsgBox Err.Description

End Function


Function NovoRegistro() As Boolean
On Error GoTo sdskjk
Dim rst As New ADODB.Recordset
If Not dbgFiltros.DataSource Is Nothing Then
    Set rst = dbgFiltros.DataSource
    If rst.RecordCount > 0 Then
       rst.MoveLast
    End If
    If rst.AbsolutePosition > 0 Then
        Dim bModificou As Boolean
        For i = 0 To rstFiltros.Fields.Count - 1
            If Not rstFiltros.Fields(i).Name Like "*_Op*" Then
                If Len(Trim(rstFiltros.Fields(i).Value)) > 0 Then
                   bModificou = True
                   Exit For
                End If
            End If
        Next
        
        If Not bModificou Then
            MsgBox "NÃO FORAM FEITAS NENHUMA MODIFICAÇÃO NO REGISTRO ANTERIOR", vbExclamation
            Exit Function
        End If
        
        BI_IniciarFiltrosVazio rst, New ADODB.Recordset
        
        
    End If

End If



NovoRegistro = True
Exit Function
sdskjk:
MsgBox Err.Description

End Function



Private Sub Form_Unload(Cancel As Integer)
bForm = False
OK = False
End Sub



