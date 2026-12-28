VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmCentroCusto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Centro de Custo"
   ClientHeight    =   4155
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6720
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   6720
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   795
      Left            =   90
      TabIndex        =   2
      Top             =   3165
      Width           =   6495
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
         Height          =   465
         Left            =   5370
         TabIndex        =   6
         Top             =   195
         Width           =   1005
      End
      Begin VB.CommandButton cmdExcluir 
         Caption         =   "&Exclur"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   2265
         TabIndex        =   5
         Top             =   195
         Width           =   1005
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
         Height          =   465
         Left            =   1215
         TabIndex        =   4
         Top             =   195
         Width           =   1005
      End
      Begin VB.CommandButton cmdIncluir 
         Caption         =   "&Incluir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   165
         TabIndex        =   3
         Top             =   195
         Width           =   1005
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Centro de Custo Contábil"
      Height          =   3075
      Left            =   90
      TabIndex        =   0
      Top             =   105
      Width           =   6480
      Begin MSDataGridLib.DataGrid dbgCentroCusto 
         Height          =   2550
         Left            =   150
         TabIndex        =   1
         Top             =   315
         Width           =   6075
         _ExtentX        =   10716
         _ExtentY        =   4498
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
               ColumnWidth     =   1170,142
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4229,858
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmCentroCusto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cCentroCusto As New CentroCusto
Private dDao As New DAO_DinnamuS.conexao

Private Sub cmdEditar_Click()
On Error GoTo DKFJDKF
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgCentroCusto.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        With cCentroCusto
             .Codigo = rstTmp!Codigo
             .Nome = rstTmp!Nome
        End With
        
        AcionarForm
        
        If cCentroCusto.Codigo <> -1 Then
           If UpdateCentroCusto(cCentroCusto) Then
               InicializarUI_Grid
               MsgBox "Centro de custo atualizado com sucesso", vbInformation
           Else
               MsgBox "Não foi possível atualizar o centro de custo", vbExclamation
           End If
        End If

        
     End If
End With
Exit Sub
DKFJDKF:
MsgBox Err.Description
End Sub

Private Sub cmdExcluir_Click()
On Error GoTo SKDJSK
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgCentroCusto.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        If MsgBox("Confirma a exclusão do centro de custo?", vbQuestion + vbYesNo, "Exclusão do C.Custo") = vbYes Then
           If ExcluirCentroCusto(!Codigo) Then
              InicializarUI_Grid
              MsgBox "Centro de Custo excluido com sucesso !!!", vbInformation
           Else
              MsgBox "Não foi possível excluir o centro de custo", vbExclamation
           End If
        End If
     End If
End With

Exit Sub
SKDJSK:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub
Function AcionarForm()
On Error GoTo jdkfjdk

Set frmCentroCusto_Form.cCentroCusto = cCentroCusto
frmCentroCusto_Form.Show 1

Exit Function
jdkfjdk:
MsgBox Err.Description
End Function
Private Sub cmdIncluir_Click()
On Error GoTo skdskjd

cCentroCusto.Codigo = 0

AcionarForm

If cCentroCusto.Codigo <> -1 Then
   If IncluirCentroCusto(cCentroCusto) Then
       InicializarUI_Grid
       MsgBox "Centro de custo incluido com sucesso", vbInformation
   Else
       MsgBox "Não foi possível incluir o centro de custo", vbExclamation
   End If
End If



Exit Sub
skdskjd:
MsgBox Err.Description
End Sub
Function ExcluirCentroCusto(nCodigoCentroCusto As Integer) As Boolean
On Error GoTo skdjs

ExcluirCentroCusto = dDao.ExecutaSQL("delete from Financeiro_CentroDeCusto where codigo=" & nCodigoCentroCusto)

Exit Function
skdjs:
MsgBox Err.Description
End Function
Function IncluirCentroCusto(cCentro As CentroCusto) As Boolean
On Error GoTo skjskjd


 IncluirCentroCusto = dDao.ExecutaSQL("insert into Financeiro_CentroDeCusto(Nome) values ('" & cCentroCusto.Nome & "')")
    
 


Exit Function
skjskjd:
MsgBox Err.Description
End Function
Function UpdateCentroCusto(cCentro As CentroCusto) As Boolean
On Error GoTo skjskjd


 UpdateCentroCusto = dDao.ExecutaSQL("update Financeiro_CentroDeCusto set Nome='" & cCentroCusto.Nome & "' where codigo=" & cCentroCusto.Codigo)
    
 


Exit Function
skjskjd:
MsgBox Err.Description
End Function

Private Sub Form_Load()
On Error GoTo kjdskdjs

If Not dDao.AbrirConexaoUniversal(True) Then
   MsgBox "Não foi possível estabelecer comunicação com servidor", vbInformation
End If

If InicializarUI() Then Exit Sub


Exit Sub
kjdskdjs:
MsgBox Err.Description
End Sub
Private Function InicializarUI() As Boolean
On Error GoTo sdsjdk

If Not InicializarUI_Grid() Then Exit Function


InicializarUI = True

Exit Function
sdsjdk:
MsgBox Err.Description
End Function
Private Function InicializarUI_Grid() As Boolean
On Error GoTo sdsjdk


Set dbgCentroCusto.DataSource = dDao.GerarResultSet("select * from Financeiro_CentroDeCusto")



InicializarUI_Grid = True

Exit Function
sdsjdk:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
dDao.FechaConexaoUniversal , True
End Sub
