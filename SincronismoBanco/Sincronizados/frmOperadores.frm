VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmOperadores 
   BackColor       =   &H00DBEDF2&
   Caption         =   "Gerenciamento de Operadores"
   ClientHeight    =   7305
   ClientLeft      =   5370
   ClientTop       =   4935
   ClientWidth     =   6975
   LinkTopic       =   "Form1"
   ScaleHeight     =   7305
   ScaleWidth      =   6975
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Operadores Cadastrados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7110
      Left            =   90
      TabIndex        =   0
      Top             =   135
      Width           =   6825
      Begin TabDlg.SSTab SSTab1 
         Height          =   6630
         Left            =   135
         TabIndex        =   1
         Top             =   300
         Width           =   6495
         _ExtentX        =   11456
         _ExtentY        =   11695
         _Version        =   393216
         Style           =   1
         Tabs            =   1
         TabsPerRow      =   1
         TabHeight       =   520
         TabCaption(0)   =   "Dados Gerais"
         TabPicture(0)   =   "frmOperadores.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "dbgOperadores"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Frame4"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Frame3"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).ControlCount=   3
         Begin VB.Frame Frame3 
            BackColor       =   &H00DBEDF2&
            Caption         =   "Ações"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1320
            Left            =   135
            TabIndex        =   5
            Top             =   2040
            Width           =   6225
            Begin VB.CommandButton cmdAdd 
               Caption         =   "&Novo - F2"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   765
               Left            =   480
               Picture         =   "frmOperadores.frx":001C
               Style           =   1  'Graphical
               TabIndex        =   9
               Top             =   330
               Width           =   1095
            End
            Begin VB.CommandButton cmdUpdate 
               Caption         =   "&Editar - F3"
               Height          =   765
               Left            =   1935
               Picture         =   "frmOperadores.frx":0BDB
               Style           =   1  'Graphical
               TabIndex        =   8
               Top             =   330
               Width           =   1095
            End
            Begin VB.CommandButton cmdDelete 
               Caption         =   "&Apagar - F4"
               Height          =   765
               Left            =   3390
               Picture         =   "frmOperadores.frx":164F
               Style           =   1  'Graphical
               TabIndex        =   7
               Top             =   330
               Width           =   1095
            End
            Begin VB.CommandButton cmdClose 
               Caption         =   "&Fechar - Esc"
               Height          =   765
               Left            =   4845
               Picture         =   "frmOperadores.frx":22C5
               Style           =   1  'Graphical
               TabIndex        =   6
               Top             =   330
               Width           =   1095
            End
            Begin VB.Label Label1 
               BackColor       =   &H00C0FFFF&
               BorderStyle     =   1  'Fixed Single
               Height          =   975
               Left            =   135
               TabIndex        =   10
               Top             =   225
               Width           =   5925
            End
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00DBEDF2&
            Caption         =   "Permissões"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3105
            Left            =   135
            TabIndex        =   3
            Top             =   3360
            Width           =   6225
            Begin VB.CommandButton cmdSelecionar 
               BackColor       =   &H00C0FFFF&
               Caption         =   "Permitir &Tudo"
               Height          =   315
               Left            =   4590
               Style           =   1  'Graphical
               TabIndex        =   13
               Top             =   2220
               Visible         =   0   'False
               Width           =   1515
            End
            Begin VB.CommandButton cmdCancelar 
               BackColor       =   &H00C0FFFF&
               Caption         =   "&Cancelar"
               Height          =   765
               Left            =   1890
               Picture         =   "frmOperadores.frx":2EC7
               Style           =   1  'Graphical
               TabIndex        =   12
               Top             =   2250
               Visible         =   0   'False
               Width           =   1755
            End
            Begin VB.CommandButton cmdEditarPermissoes 
               BackColor       =   &H00C0FFFF&
               Caption         =   "Editar &Permissões"
               Height          =   765
               Left            =   120
               Picture         =   "frmOperadores.frx":3309
               Style           =   1  'Graphical
               TabIndex        =   11
               Top             =   2250
               Width           =   1755
            End
            Begin MSComctlLib.TreeView tw_Permissoes 
               Height          =   2025
               Left            =   105
               TabIndex        =   4
               Top             =   180
               Width           =   6015
               _ExtentX        =   10610
               _ExtentY        =   3572
               _Version        =   393217
               Style           =   7
               ImageList       =   "ImageList1"
               Appearance      =   1
            End
         End
         Begin MSDataGridLib.DataGrid dbgOperadores 
            Height          =   1530
            Left            =   135
            TabIndex        =   2
            Top             =   465
            Width           =   6225
            _ExtentX        =   10980
            _ExtentY        =   2699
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
               DataField       =   "Login"
               Caption         =   "Login"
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
               DataField       =   "NomeUsuario"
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
                  ColumnWidth     =   1094,74
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   4064,882
               EndProperty
            EndProperty
         End
      End
      Begin MSComctlLib.ImageList ImageList1 
         Left            =   930
         Top             =   945
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         ImageWidth      =   32
         ImageHeight     =   32
         MaskColor       =   12632256
         _Version        =   393216
         BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
            NumListImages   =   2
            BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmOperadores.frx":3D7D
               Key             =   ""
            EndProperty
            BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
               Picture         =   "frmOperadores.frx":550F
               Key             =   ""
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmOperadores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdAdd_Click()
            
            Set frmManterOperadores.uUsuario = Nothing
            frmManterOperadores.nModo = 1
            frmManterOperadores.Show 1
End Sub

Private Sub cmdCancelar_Click()
On Error GoTo kjfdkfjdk


Inicializar_UI_TW_Permissoes VerificarCodigoUsuarioSelecionado
BloquearControles False
cmdEditarPermissoes.Caption = "Editar &Permissões"


Exit Sub
kjfdkfjdk:
MsgBox Err.Description

End Sub

Private Sub cmdClose_Click()
Unload Me
End Sub
Sub AtualizarGrid()
    On Error GoTo skdjskj
    
    Set dbgOperadores.DataSource = Operadores_Listar()
    
    
    Exit Sub
skdjskj:
    MsgBox Err.Description
End Sub

Private Sub cmdEditarPermissoes_Click()
On Error GoTo sdjskjdk
Dim rstTmp As ADODB.Recordset

Set rstTmp = dbgOperadores.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        If cmdEditarPermissoes.Caption = "Editar &Permissões" Then
           cmdEditarPermissoes.Caption = "Gravar &Permissões"
           BloquearControles True
        Else
           If MsgBox("Confirma a alteração do perfil de acesso do Operador?", vbInformation + vbYesNo) = vbYes Then
             If Operador_ModificarPermissoes(!CodigoUsuario, tw_Permissoes.Nodes) Then
                cmdEditarPermissoes.Caption = "Editar &Permissões"
                BloquearControles False
                MsgBox "Permissões do usuario alteradas com sucesso", vbInformation
             Else
                MsgBox "Não foi possível alterar as permissões do usuario", vbExclamation
             End If
          End If
     End If
     End If
End With


Exit Sub
sdjskjdk:
MsgBox Err.Description
End Sub
Sub BloquearControles(bStatus As Boolean)
On Error GoTo akjdkasjd

cmdCancelar.Visible = bStatus
cmdSelecionar.Visible = bStatus
cmdAdd.Enabled = Not bStatus
cmdUpdate.Enabled = Not bStatus
cmdDelete.Enabled = Not bStatus
dbgOperadores.Enabled = Not bStatus

Exit Sub
akjdkasjd:
MsgBox Err.Description

End Sub
Private Sub cmdSelecionar_Click()
On Error GoTo dsdkjks
If cmdSelecionar.Caption = "Permitir &Tudo" Then
   Permitir_Bloquear_Tudo_TW False
   cmdSelecionar.Caption = "Bloquear &Tudo"
Else
   Permitir_Bloquear_Tudo_TW True
   cmdSelecionar.Caption = "Permitir &Tudo"
End If


Exit Sub
dsdkjks:
MsgBox Err.Description
End Sub
Sub Permitir_Bloquear_Tudo_TW(bStatus As Boolean)
On Error GoTo skdjskjk


For i = 1 To tw_Permissoes.Nodes.Count
    tw_Permissoes.Nodes(i).Image = IIf(bStatus, 1, 2)
Next



Exit Sub
skdjskjk:
MsgBox Err.Description
End Sub
Private Sub cmdUpdate_Click()
On Error GoTo asdkasjdaksj

Dim rstTmp As ADODB.Recordset


Set rstTmp = dbgOperadores.DataSource
frmManterOperadores.nModo = 2
Set frmManterOperadores.uUsuario = New Usuario
With frmManterOperadores.uUsuario
     .CodigoUsuario = IIf(IsNull(rstTmp!CodigoUsuario), "", rstTmp!CodigoUsuario)
     .Nome = IIf(IsNull(rstTmp!NomeUsuario), "", rstTmp!NomeUsuario)
     .Senha = IIf(IsNull(rstTmp!Senha), "", rstTmp!Senha)
     .Sigla = IIf(IsNull(rstTmp!Login), "", rstTmp!Login)
End With


frmManterOperadores.Show 1

        



Exit Sub
asdkasjdaksj:
MsgBox Err.Description
End Sub
Function Inicializar_UI_TW_Permissoes(nCodigoUsuario As Integer) As Boolean
On Error GoTo dkfjdkj

Dim rstModulos As ADODB.Recordset
Dim bInicializar As Boolean
Set rstModulos = Operador_Permissoes_Listar(nCodigoUsuario)
If Not rstModulos Is Nothing Then
    With rstModulos
         If .RecordCount > 0 Then
            .MoveFirst
            bInicializar = IIf(tw_Permissoes.Nodes.Count = 0, True, False)
               
            While Not .EOF
                     If bInicializar Then
                        tw_Permissoes.Nodes.Add , , CStr(!CodigoModulo) & "Mod", !NomeModulo, IIf(!Permitir, 2, 1)
                    Else
                       tw_Permissoes.Nodes(CStr(!CodigoModulo) & "Mod").Image = IIf(!Permitir, 2, 1)
                    End If
                      .MoveNext
            Wend
         End If
    End With
Else
   MsgBox Operador_MensagemAoUsuario, vbExclamation
   
End If


Inicializar_UI_TW_Permissoes = True

Exit Function
dkfjdkj:
MsgBox Err.Description

End Function

Private Sub dbgOperadores_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo skjdskjk


Inicializar_UI_TW_Permissoes VerificarCodigoUsuarioSelecionado




Exit Sub
skjdskjk:
MsgBox Err.Description
End Sub
Function VerificarCodigoUsuarioSelecionado() As Integer
On Error GoTo fdfkfjdkfj


Dim rstTmp As ADODB.Recordset
    
Set rstTmp = dbgOperadores.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        VerificarCodigoUsuarioSelecionado = !CodigoUsuario
     End If
End With




Exit Function
fdfkfjdkfj:
MsgBox Err.Description
End Function
Private Sub Form_Activate()
            Inicializa_UI
End Sub

Private Sub Form_Load()
    If Not Inicializa_UI Then
       MsgBox "UI não foi iniciada", vbInformation
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
Unload frmManterOperadores
End Sub

Function Inicializa_UI() As Boolean
On Error GoTo dkfjdkj

AtualizarGrid


Inicializa_UI = True

Exit Function
dkfjdkj:
MsgBox Err.Description


End Function

Private Sub tw_Permissoes_DblClick()
On Error GoTo SKJDFDKJFK

If cmdEditarPermissoes.Caption = "Gravar &Permissões" Then
  If Not tw_Permissoes.SelectedItem Is Nothing Then
     If tw_Permissoes.SelectedItem.Image = 1 Then
        tw_Permissoes.SelectedItem.Image = 2
     Else
        tw_Permissoes.SelectedItem.Image = 1
     End If
  End If
End If



Exit Sub
SKJDFDKJFK:
MsgBox Err.Description

End Sub
