VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmListaItensGenericos 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Itens Genéricos"
   ClientHeight    =   4140
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7530
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4140
   ScaleWidth      =   7530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - Esc"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   5325
      TabIndex        =   6
      Top             =   3420
      Width           =   2040
   End
   Begin VB.CommandButton cmdSelecionar 
      Caption         =   "&Selecionar Item"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   75
      TabIndex        =   2
      Top             =   3390
      Width           =   2040
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Itens Cadastrados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3225
      Left            =   60
      TabIndex        =   0
      Top             =   75
      Width           =   7305
      Begin VB.CommandButton cmdApagar 
         Caption         =   "&Apagar"
         CausesValidation=   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   6390
         TabIndex        =   5
         Top             =   1170
         Width           =   810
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
         Height          =   420
         Left            =   6390
         TabIndex        =   4
         Top             =   285
         Width           =   810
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
         Height          =   420
         Left            =   6390
         TabIndex        =   3
         Top             =   720
         Width           =   810
      End
      Begin MSDataGridLib.DataGrid dbgItens 
         Height          =   2670
         Left            =   150
         TabIndex        =   1
         Top             =   300
         Width           =   6195
         _ExtentX        =   10927
         _ExtentY        =   4710
         _Version        =   393216
         AllowUpdate     =   0   'False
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
               ColumnWidth     =   884,976
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   4680
            EndProperty
         EndProperty
      End
   End
End
Attribute VB_Name = "frmListaItensGenericos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cTipoBusca As String
Public cBusca As String
Public dDao As DAO_DinnamuS.conexao

Private Sub cmdApagar_Click()
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        If MsgBox("Confirma a exclusão do item?", vbQuestion + vbYesNo) = vbYes Then
           If Excluir_Item(!codigo) Then
              PreencheGrid
              MsgBox "Item excluído com sucesso", vbInformation
           End If
        End If
     End If
End With


Exit Sub
skdjskj:
MsgBox Err.ede


End Sub

Private Sub cmdEditar_Click()
On Error GoTo skdjskj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        Dim clDados As New Collection
        Set clDados = InicializarForm("Editar", !Nome)
        If clDados.Count > 0 Then
            If Atualizar_Item(!codigo, clDados(1)) Then
               PreencheGrid
               MsgBox "Item Atualizado com sucesso!", vbInformation
            End If
        End If
     End If
End With


Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Private Sub cmdIncluir_Click()
On Error GoTo skdjskj
Dim clDados As New Collection

Set clDados = InicializarForm("Incluir")
With clDados
     If .Count > 0 Then
        If Incluir_Item(clDados(1), Form1.lojaAtual.Recordset!codigo) Then
           PreencheGrid
           MsgBox "Item incluido com sucesso", vbInformation
        End If
     End If
End With


Exit Sub
skdjskj:
MsgBox Err.Description

End Sub

Function PreencheGrid() As Boolean
On Error GoTo skdskjdk
Dim cCriterio As String

cCriterio = ""
If Len(Trim(cBusca)) > 0 Then
   If cTipoBusca = "codigo" Then
      cCriterio = " and " & cTipoBusca & "='" & cBusca & "'"
  Else
      cCriterio = " and " & cTipoBusca & " like '" & cBusca & "%'"
  End If
End If
Set dbgItens.DataSource = dDao.GerarResultSet("select * from item_generico where loja=" & Form1.lojaAtual.Recordset!codigo & cCriterio)

PreencheGrid = True

Exit Function
skdskjdk:
MsgBox Err.Description
End Function

Private Sub cmdSelecionar_Click()
On Error GoTo skjskjd
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgItens.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        PedidoRegistrar.nCodigoItemGenericoSelecionado = CInt(!codigo)
        PedidoRegistrar.cDescricaoItemGenericoSelecionado = CStr(!Nome)
     End If
End With

Me.Hide


Exit Sub
skjskjd:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()
Me.Hide
End Sub

Private Sub dbgItens_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   KeyAscii = 0
   cmdSelecionar_Click
Else
    Form_KeyPress KeyAscii
End If
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskj

If Not PreencheGrid Then
    MsgBox "UI não inicializada"
    Unload Me
Else
    dbgItens.SetFocus
    If Len(Trim(cBusca)) = 0 Then
       cmdSelecionar.Visible = False
    Else
        cmdSelecionar.Visible = True
    End If
End If

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Function InicializarForm(cTitulo As String, Optional cValor As String) As Collection
On Error GoTo skdjsk

Dim feCrud As New Metodos_Aux.CapturaValores

If Not feCrud.Iniciar("Item Generico - " + cTitulo, Me.Top + 100, Me.Left + 100) Then Exit Function

feCrud.AddCampo "Descrição", "", "", cValor, eSemValidacao

Set InicializarForm = feCrud.Exibir()

Exit Function
skdjsk:
MsgBox Err.Description

End Function


Function Excluir_Item(nCodigo As Long) As Boolean
On Error GoTo kdjskdjsk

If dDao.GerarResultSet("Select 1 from itensped_generico i_gen inner join dadosped dp on dp.codigo=i_gen.codigo  where dp.recebido='S' and i_gen.codprod=" & nCodigo).RecordCount > 0 Then
   MsgBox "Existem item(s) generico(s) vinculado(s) a pedido(s)", vbInformation
   Exit Function
Else
    If Not dDao.ExecutaSQL("delete from item_generico where codigo=" & nCodigo & "and loja=" & Form1.lojaAtual.Recordset!codigo) Then Exit Function
End If


Excluir_Item = True



Exit Function
kdjskdjsk:
MsgBox Err.Description

End Function

Function Incluir_Item(cNomeItem As String, nCodigoLoja As Integer) As Boolean
On Error GoTo kdjskdjsk

If Not dDao.ExecutaSQL("insert into item_generico (nome,loja) values ('" & cNomeItem & "'," & nCodigoLoja & ")") Then Exit Function

Incluir_Item = True

Exit Function
kdjskdjsk:
MsgBox Err.Description

End Function




Function Atualizar_Item(nCodigoItem As Long, cNomeItem As String) As Boolean
On Error GoTo kdjskdjsk

If Not dDao.ExecutaSQL("update item_generico set nome='" & cNomeItem & "' where codigo=" & nCodigoItem) Then Exit Function

Atualizar_Item = True

Exit Function
kdjskdjsk:
MsgBox Err.Description

End Function



Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo dksdksj
If KeyAscii = 27 Then
   Unload Me
End If



Exit Sub
dksdksj:
MsgBox Err.Description
End Sub
