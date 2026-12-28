VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form apagar_ControlePermissao 
   BackColor       =   &H00DBEDF2&
   Caption         =   "Centro de Custo - Controle de Acesso"
   ClientHeight    =   6570
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7170
   LinkTopic       =   "Form2"
   ScaleHeight     =   6570
   ScaleWidth      =   7170
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Lista de C. de Custo Disponíveis"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6525
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7185
      Begin VB.Frame Frame3 
         BackColor       =   &H00C0FFFF&
         Height          =   1035
         Left            =   180
         TabIndex        =   7
         Top             =   5415
         Width           =   6870
         Begin VB.CommandButton cmdClose 
            Caption         =   "&Fechar"
            Height          =   765
            Left            =   5685
            Picture         =   "apagar_ControlePermissao.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   180
            Width           =   1095
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00DBEDF2&
         Caption         =   "Permissão de Acesso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3120
         Left            =   210
         TabIndex        =   2
         Top             =   2265
         Width           =   6825
         Begin VB.CommandButton cmdDelete 
            BackColor       =   &H00C0FFFF&
            Caption         =   "&Remover Permissão do Usuario"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   480
            Left            =   195
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   2535
            Width           =   3045
         End
         Begin VB.CommandButton cmdAdicionarUsuario 
            BackColor       =   &H00C0FFFF&
            Caption         =   "+"
            Height          =   285
            Left            =   6120
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   240
            Width           =   555
         End
         Begin MSDataListLib.DataCombo dcUsuario 
            Height          =   315
            Left            =   1515
            TabIndex        =   5
            Top             =   225
            Width           =   4605
            _ExtentX        =   8123
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin MSDataGridLib.DataGrid dbgPermissaoCentroCusto 
            Height          =   1920
            Left            =   195
            TabIndex        =   3
            Top             =   585
            Width           =   6420
            _ExtentX        =   11324
            _ExtentY        =   3387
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
            ColumnCount     =   1
            BeginProperty Column00 
               DataField       =   "Usuario"
               Caption         =   "Usuario"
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
                  ColumnWidth     =   5609,764
               EndProperty
            EndProperty
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Lista de Usuarios"
            Height          =   255
            Left            =   210
            TabIndex        =   4
            Top             =   285
            Width           =   1785
         End
      End
      Begin MSDataGridLib.DataGrid dbgCentroCusto 
         Height          =   1710
         Left            =   195
         TabIndex        =   1
         Top             =   390
         Width           =   6840
         _ExtentX        =   12065
         _ExtentY        =   3016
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
         ColumnCount     =   2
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4619,906
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "apagar_ControlePermissao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdicionarUsuario_Click()
On Error GoTo skjdskjk
If IsNumeric(dcUsuario.BoundText) Then
    Dim rstTmp As ADODB.Recordset
    Set rstTmp = dbgCentroCusto.DataSource
    With rstTmp
         If .AbsolutePosition > 0 Then
            Dim rstDadosUsuario As New ADODB.Recordset
            Dim bPodeIncluir As Boolean
            Dim nUsuarioEscolhido As Integer
            nUsuarioEscolhido = CInt(dcUsuario.BoundText)
            bPodeIncluir = True
            Set rstDadosUsuario = dbgPermissaoCentroCusto.DataSource
            With rstDadosUsuario
                 If .RecordCount > 0 Then
                    .MoveFirst
                    .Find ("CodigoUsuario=" & nUsuarioEscolhido)
                    If Not .EOF Then
                        bPodeIncluir = False
                    End If
                 End If
            End With
            If bPodeIncluir Then
               If CentroCusto_AcessoUsuarios_Incluir(!codigo, CInt(dcUsuario.BoundText)) Then
                  Inicilizar_dbgPermissao
                  MsgBox "Usuario incluido no centro de custo scom sucesso !!", vbInformation
               Else
                  MsgBox "Não foi possível incluir o usuario no centro de custo", vbExclamation
               End If
            Else
                MsgBox "O usuário ja pertence ao centro de Custo", vbInformation
            End If
         End If
    End With
Else
    MsgBox "Selecione um usuário", vbExclamation
End If

Exit Sub
skjdskjk:
MsgBox Err.Description
End Sub

Private Sub cmdClose_Click()
    Unload Me
    
    
End Sub


Function Inicializar_UI() As Boolean
On Error GoTo skdjskj

Set dbgCentroCusto.DataSource = CentroCusto_Consultar(Form1.lojaAtual.Recordset!codigo)

Set dcUsuario.RowSource = CentroCusto_Usuarios(Form1.lojaAtual.Recordset!codigo)
dcUsuario.ListField = "Nome"
dcUsuario.BoundColumn = "Codigo"

Inicializar_UI = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub cmdDelete_Click()
On Error GoTo skdjskjd

Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgPermissaoCentroCusto.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
         If MsgBox("Deseja retirar o acesso do usuario ao centro de custo", vbQuestion + vbYesNo) = vbYes Then
            If CentroCusto_AcessoUsuarios_Excluir(!CodigoCentroDeCusto, !CodigoUsuario) Then
                Inicilizar_dbgPermissao
                MsgBox "Permissão de acesso ao centro de custo retirada com sucesso", vbInformation
            Else
                MsgBox "Não foi possível retirar a Permissão de acesso", vbExclamation
            End If
         End If
     End If
End With


Exit Sub
skdjskjd:
MsgBox Err.Description
End Sub

Private Sub dbgCentroCusto_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skdjsk

Inicilizar_dbgPermissao

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Function Inicilizar_dbgPermissao() As Boolean
On Error GoTo dfkjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCentroCusto.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
         Set dbgPermissaoCentroCusto.DataSource = CentroCusto_AcessoUsuarios(!codigo)
     End If
End With


Exit Function
dfkjdk:
MsgBox Err.Description
End Function

Private Sub Form_Activate()

If VerificaAcesso(Me.Name) = 0 Then
    MsgBox "Acesso negado", vbExclamation
    Unload Me
End If

Inicilizar_dbgPermissao
End Sub

Private Sub Form_Load()
On Error GoTo kjskdj


If Not CentroCusto_IniciarDao() Then
   MsgBox "Não foi possível iniciar conexão com o banco de dados", vbInformation
End If
If Not Inicializar_UI() Then
    MsgBox "Não foi possível inicializar a UI", vbExclamation
End If

Exit Sub
kjskdj:
MsgBox Err.Description
End Sub
