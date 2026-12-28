VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmFuncionarios_Listagem 
   BackColor       =   &H00DDECEE&
   Caption         =   "Funcionarios"
   ClientHeight    =   6090
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6870
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   ScaleHeight     =   6090
   ScaleWidth      =   6870
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DDECEE&
      Caption         =   "Listagem"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5805
      Left            =   90
      TabIndex        =   10
      Top             =   105
      Width           =   6705
      Begin VB.Frame Frame4 
         BackColor       =   &H00DDECEE&
         Caption         =   "Loja"
         Height          =   615
         Left            =   135
         TabIndex        =   13
         Top             =   210
         Width           =   6480
         Begin MSDataListLib.DataCombo dcLojas 
            Height          =   315
            Left            =   90
            TabIndex        =   0
            Top             =   210
            Width           =   6225
            _ExtentX        =   10980
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00DDECEE&
         Height          =   750
         Left            =   75
         TabIndex        =   12
         Top             =   4935
         Width           =   6510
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
            Left            =   5520
            TabIndex        =   9
            Top             =   225
            Width           =   915
         End
         Begin VB.CommandButton cmdExcluir 
            Caption         =   "E&xcluir"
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
            Left            =   1965
            TabIndex        =   8
            Top             =   240
            Width           =   915
         End
         Begin VB.CommandButton cmdEditar 
            Caption         =   "&Editar"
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
            Left            =   1050
            TabIndex        =   7
            Top             =   240
            Width           =   915
         End
         Begin VB.CommandButton cmdNovo 
            Caption         =   "&Novo"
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
            Left            =   120
            TabIndex        =   6
            Top             =   240
            Width           =   915
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00DDECEE&
         Caption         =   "Pesquisar"
         Height          =   615
         Left            =   135
         TabIndex        =   11
         Top             =   855
         Width           =   6480
         Begin VB.ComboBox cbOperator 
            Appearance      =   0  'Flat
            Height          =   315
            ItemData        =   "Funcionarios_Listar.frx":0000
            Left            =   1455
            List            =   "Funcionarios_Listar.frx":000A
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   210
            Width           =   780
         End
         Begin VB.CommandButton cmdPesquisar 
            Caption         =   "Pesquisar"
            Height          =   300
            Left            =   5490
            TabIndex        =   4
            Top             =   195
            Width           =   930
         End
         Begin VB.TextBox txtPesquisar 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   2235
            TabIndex        =   3
            Top             =   210
            Width           =   3255
         End
         Begin VB.ComboBox cbOpcaoBusca 
            Appearance      =   0  'Flat
            Height          =   315
            ItemData        =   "Funcionarios_Listar.frx":0017
            Left            =   105
            List            =   "Funcionarios_Listar.frx":002A
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   210
            Width           =   1365
         End
      End
      Begin MSDataGridLib.DataGrid dbgFuncionarios 
         Height          =   3195
         Left            =   75
         TabIndex        =   5
         Top             =   1620
         Width           =   6540
         _ExtentX        =   11536
         _ExtentY        =   5636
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
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "Codigo"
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
         BeginProperty Column02 
            DataField       =   "CTPS"
            Caption         =   "CTPS"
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
            DataField       =   "RG"
            Caption         =   "RG"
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
               ColumnWidth     =   659,906
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3195,213
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   1035,213
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   975,118
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmFuncionarios_Listagem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bIgnorarForm_Active As Boolean
Private dDaoFunc As New DAO_DinnamuS.conexao

Private Sub cmdEditar_Click()
ManipularDados "Update"
End Sub

Private Sub cmdExcluir_Click()
On Error GoTo skdjskjk


    Dim rstTmp As ADODB.Recordset
    
    Set rstTmp = dbgFuncionarios.DataSource
    
    With rstTmp
         If .AbsolutePosition > 0 Then
            If MsgBox("Confirma a exclusão do funcionário?", vbYesNo + vbQuestion) = vbYes Then
                If dDaoFunc.ExecutaSQL("delete from funcionario where codigo=" & !Codigo) Then
                   cmdPesquisar_Click
                   MsgBox "Registro Excluido com sucesso", vbInformation
                Else
                   MsgBox "Não foi possível excluir o funcionário", vbInformation
                End If
            End If
         End If
    End With


Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Function ManipularDados(cFuncao As String) As Boolean
On Error GoTo skjks

Dim rstTmp As ADODB.Recordset
Set rstTmp = dbgFuncionarios.DataSource

If Not rstTmp Is Nothing Then
    If cFuncao = "Insert" Then
       rstTmp.AddNew
    End If
    If rstTmp.AbsolutePosition > 0 Then
       Set frmFuncionarios.fldDadosFuncionario = rstTmp.Fields
       Set frmFuncionarios.dDao = dDaoFunc
       frmFuncionarios.bIgnorarFormActive = False
       frmFuncionarios.cOperacao = cFuncao
       If cFuncao = "Insert" Then
          frmFuncionarios.txtLoja = dcLojas.BoundText
       End If
       frmFuncionarios.NomeLoja = dcLojas
       frmFuncionarios.Show 1
    End If
    If cFuncao = "Insert" Then
       If Len(Trim(txtPesquisar)) > 0 Then
          cmdPesquisar_Click
       Else
          Inicializar_dbgFuncionarios "where 1<>1"
       End If
       
    End If
End If
        
ManipularDados = True

Exit Function
skjks:
MsgBox Err.Description

End Function

Private Sub cmdNovo_Click()
If IsNumeric(dcLojas.BoundText) Then
    ManipularDados "Insert"
Else
    MsgBox "Selecione a loja", vbInformation
End If

End Sub

Private Sub cmdPesquisar_Click()
On Error GoTo kdjskjdak

If Len(Trim(txtPesquisar)) > 0 And Len(Trim(cbOpcaoBusca)) > 0 Then
   Inicializar_dbgFuncionarios ("where " & cbOpcaoBusca & " " & cbOperator & " '" & txtPesquisar & IIf(cbOperator = "Like", "%", "") & "'")
End If

Exit Sub
kdjskjdak:
MsgBox Err.Description

End Sub


Private Sub Form_Activate()
On Error GoTo skdjskjk
If Not bIgnorarForm_Active Then

    If Not dDaoFunc.AbrirConexaoUniversal(True) Then
        MsgBox "Não foi possível abrir a conexão com o banco", vbInformation
        Unload Me
    End If
    
    If Not InicializarUI() Then
       MsgBox "Não foi possível inicializar a UI", vbInformation
       Unload Me
    End If
    
    dcLojas.BoundText = 1
    
    Inicializar_dbgFuncionarios " where 1<>1"
    
    bIgnorarForm_Active = True
    
End If

Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Unload(Cancel As Integer)
        dDaoFunc.FechaConexaoUniversal , True
End Sub

Function InicializarUI() As Boolean
On Error GoTo skdjsk

cbOpcaoBusca.ListIndex = 0
cbOperator.ListIndex = 0

If Not Inicializar_dcLojas Then Exit Function

InicializarUI = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Function Inicializar_dbgFuncionarios(cStringSQL As String) As Boolean
On Error GoTo ksdjskj

Set dbgFuncionarios.DataSource = dDaoFunc.Gerar_ResultSet_Editaval("select * from funcionario " & cStringSQL & " and loja=" & dcLojas.BoundText, adOpenStatic, adLockPessimistic)

Inicializar_cbBusca = True

Exit Function
ksdjskj:
MsgBox Err.Description
End Function

Function Inicializar_dcLojas() As Boolean
On Error GoTo ksdjskj

Set dcLojas.RowSource = dDaoFunc.GerarResultSet("select codigo,nome from lojas ")
dcLojas.ListField = "Nome"
dcLojas.BoundColumn = "Codigo"
Inicializar_dcLojas = True

Exit Function
ksdjskj:
MsgBox Err.Description
End Function

