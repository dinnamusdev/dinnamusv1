VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmIdentificador 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Identificadores de Campo"
   ClientHeight    =   4920
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7035
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4920
   ScaleWidth      =   7035
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   795
      Left            =   120
      TabIndex        =   1
      Top             =   3960
      Width           =   6720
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
         TabIndex        =   5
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
         TabIndex        =   4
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
         TabIndex        =   3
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
         TabIndex        =   2
         Top             =   195
         Width           =   1005
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificadores"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3855
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   6735
      Begin MSDataGridLib.DataGrid dbgIdentificador 
         Height          =   3255
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   6495
         _ExtentX        =   11456
         _ExtentY        =   5741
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
            DataField       =   "descricao"
            Caption         =   "Descrição"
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
               ColumnWidth     =   1140,095
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4559,811
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmIdentificador"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private dDao As New DAO_DinnamuS.conexao
Private iIdentificador As New Identificador

Private Sub cmdEditar_Click()
On Error GoTo dksjdksjk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgIdentificador.DataSource

If rstTmp.AbsolutePosition > 0 Then
   Dim nCodigoIdentificador As Long
   
   iIdentificador.Codigo = rstTmp.Fields("Codigo").Value
   iIdentificador.descricao = rstTmp.Fields("Descricao").Value
   Set frmIdentificador_Form.iIdentificador = iIdentificador
   frmIdentificador_Form.Show 1
   
   Set iIdentificador = frmIdentificador_Form.iIdentificador
   
   If iIdentificador.Codigo > 0 Then
      
      If FINANCEIRO_UpdateIdentificador(iIdentificador) Then
         Inicializar_UI
         MsgBox "Identificador alterado com sucesso ", vbInformation
      Else
         MsgBox "Não foi possível incluir o identificador", vbExclamation
      End If
   End If
    
End If


Exit Sub
dksjdksjk:
MsgBox Err.Description
End Sub

Private Sub cmdExcluir_Click()
On Error GoTo jdhasjdhasjk


Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgIdentificador.DataSource
With rstTmp
    If .AbsolutePosition > 0 Then
        If MsgBox("Você confirma a exclusão do registro ?", vbQuestion + vbYesNo) = vbYes Then
            If Financeiro_ExistemIdentificador(!Codigo) Then
                MsgBox "Foram identificados padrões contábeis vinculado ao item. Exclusão não Autorizada", vbExclamation
            Else
                
                If FINANCEIRO_ExcluirIdentificador(!Codigo) Then
                    Inicializar_UI
                    MsgBox "Identificador Excluido com sucesso", vbInformation
                Else
                    MsgBox "Não foi possível excluir o identificador", vbExclamation
                End If
            End If
        End If
    End If
    
End With


Exit Sub
jdhasjdhasjk:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdIncluir_Click()
On Error GoTo fjdkjfk


Set iIdentificador = New Identificador
Set frmIdentificador_Form.iIdentificador = iIdentificador
frmIdentificador_Form.Show 1

Set iIdentificador = frmIdentificador_Form.iIdentificador
If iIdentificador.Codigo >= 0 Then
    If FINANCEIRO_IncluirIdentificador(iIdentificador) Then
       Inicializar_UI
       MsgBox "Identificador incluido com sucesso", vbInformation
    Else
       MsgBox "Não foi possível incluir o identificador", vbExclamation
    End If
End If


Exit Sub
fjdkjfk:
MsgBox Err.Description
End Sub
Public Function FINANCEIRO_UpdateIdentificador(iIdentificadorInclusao As Identificador) As Boolean
On Error GoTo kjdkjds

FINANCEIRO_UpdateIdentificador = dDao.ExecutaSQL("update Financeiro_Identificador set Descricao='" & iIdentificadorInclusao.descricao & "' where Codigo = " & iIdentificadorInclusao.Codigo)


Exit Function
kjdkjds:
MsgBox Err.Description
End Function

Public Function FINANCEIRO_IncluirIdentificador(iIdentificadorInclusao As Identificador) As Boolean
On Error GoTo kjdkjds

FINANCEIRO_IncluirIdentificador = dDao.ExecutaSQL("insert into Financeiro_Identificador(Descricao) values ('" & iIdentificadorInclusao.descricao & "')")


Exit Function
kjdkjds:
MsgBox Err.Description
End Function
Public Function FINANCEIRO_ExcluirIdentificador(nCodigoIdentificador As Long) As Boolean
On Error GoTo kjdkjds

FINANCEIRO_ExcluirIdentificador = dDao.ExecutaSQL("delete from financeiro_identificador where codigo=" & nCodigoIdentificador)


Exit Function
kjdkjds:
MsgBox Err.Description
End Function
Public Function Financeiro_ExistemIdentificador(nCodigoIdentificador As Long) As Boolean
On Error GoTo fdkfdjk

Dim cString As String
cString = "select count(*) TotalRegistros " & _
    "from financeiro_identificador fi " & _
       " inner join financeiro_PadraoContabil_Itens fpci " & _
       "     on fpci.IdentificadorCampo=fi.Codigo " & _
       " where fi.Codigo=" & nCodigoIdentificador

If dDao.GerarResultSet(cString)!TotalRegistros > 0 Then
   Financeiro_ExistemIdentificador = True
End If



Exit Function
fdkfdjk:
MsgBox Err.Description
End Function

Private Sub Form_Load()
On Error GoTo kfjdkjf

dDao.AbrirConexaoUniversal True

If Not Inicializar_UI() Then Exit Sub


Exit Sub
kfjdkjf:
MsgBox Err.Description
End Sub
Function Inicializar_UI() As Boolean
On Error GoTo jdkfjdk

Set dbgIdentificador.DataSource = dDao.GerarResultSet("select * from Financeiro_Identificador")


Inicializar_UI = True

Exit Function
jdkfjdk:
MsgBox Err.Description

End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo skdjsk

dDao.FechaConexaoUniversal , True


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
