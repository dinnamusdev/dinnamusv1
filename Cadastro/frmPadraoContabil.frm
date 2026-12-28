VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmPadraoContabil 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Padrão Contábil"
   ClientHeight    =   5235
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6915
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5235
   ScaleWidth      =   6915
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Height          =   795
      Left            =   180
      TabIndex        =   0
      Top             =   4200
      Width           =   6600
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
         TabIndex        =   4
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
         TabIndex        =   3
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
         TabIndex        =   2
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
         TabIndex        =   1
         Top             =   195
         Width           =   1005
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3960
      Left            =   165
      TabIndex        =   5
      Top             =   135
      Width           =   6615
      _ExtentX        =   11668
      _ExtentY        =   6985
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Padrão"
      TabPicture(0)   =   "frmPadraoContabil.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Detalhamento"
      TabPicture(1)   =   "frmPadraoContabil.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "dbgPadraoContabilDetalhes"
      Tab(1).ControlCount=   1
      Begin MSDataGridLib.DataGrid dbgPadraoContabilDetalhes 
         Height          =   2985
         Left            =   -74820
         TabIndex        =   8
         Top             =   570
         Width           =   6240
         _ExtentX        =   11007
         _ExtentY        =   5265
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
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "Conta"
            Caption         =   "Conta"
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
            DataField       =   "NomeConta"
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
            DataField       =   "Tipo"
            Caption         =   "Tipo"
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
               ColumnWidth     =   1065,26
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   3825,071
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   734,74
            EndProperty
         EndProperty
      End
      Begin VB.Frame Frame1 
         Caption         =   "Dados Padrão Contabil"
         Height          =   3270
         Left            =   75
         TabIndex        =   6
         Top             =   495
         Width           =   6480
         Begin MSDataGridLib.DataGrid dbgCentroCusto 
            Height          =   2745
            Left            =   150
            TabIndex        =   7
            Top             =   315
            Width           =   6075
            _ExtentX        =   10716
            _ExtentY        =   4842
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
End
Attribute VB_Name = "frmPadraoContabil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Const cNomeTabela = "Financeiro_PadraoContabil"
Private Const cNomeForm = "Padrão Contabil"
Public pPadraoContabilItens As New PadraoContabil_Itens
Public pPadraoContabil As New PadraoContabil
Private dDao As New DAO_DinnamuS.conexao
Private Sub cmdEditar_Click_2()
On Error GoTo DKFJDKF
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgPadraoContabilDetalhes.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        With pPadraoContabilItens
             .id = rstTmp.Fields("id").Value * -1
             .CodigoPadraoContabil = rstTmp.Fields("CodigoPadraoContabil").Value
             .Conta = rstTmp.Fields("CodigoConta").Value
             .IdentificadorCampo = rstTmp.Fields("IdentificadorCampo").Value
             .Tipo = rstTmp.Fields("Tipo").Value
        End With
        
        AcionarForm 1
        
        If pPadraoContabilItens.id > 0 Then
           If Financeiro_UpdatePadraoContabilItens(pPadraoContabilItens) Then
               AtualizarGridDetalhes
               MsgBox "Item contabil atualizado com sucesso", vbInformation
           Else
               MsgBox "Não foi possível atualizar o item contábil", vbExclamation
           End If
        End If

        
     End If
End With
Exit Sub
DKFJDKF:
MsgBox Err.Description
End Sub


Private Sub cmdEditar_Click_1()
On Error GoTo DKFJDKF
Dim rstTmp As New ADODB.Recordset

Set rstTmp = ObterDataSourceGrid()

With rstTmp
     If .AbsolutePosition > 0 Then
        With pPadraoContabil
             .Codigo = rstTmp!Codigo
             .Nome = rstTmp!Nome
        End With
        
        AcionarForm 0
        
        If pPadraoContabil.Codigo <> -1 Then
           If Financeiro_UpdateCentroCusto(pPadraoContabil, cNomeTabela) Then
               InicializarUI_Grid
               MsgBox cNomeForm & " atualizado com sucesso", vbInformation
           Else
               MsgBox "Não foi possível atualizar o " & cNomeForm, vbExclamation
           End If
        End If

        
     End If
End With
Exit Sub
DKFJDKF:
MsgBox Err.Description
End Sub

Private Sub cmdExcluir_Click_1()
On Error GoTo skdjsk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = ObterDataSourceGrid()

With rstTmp
     If .AbsolutePosition > 0 Then
        Dim rstTmpItens As New ADODB.Recordset
        AtualizarGridDetalhes
        Set rstTmpItens = dbgPadraoContabilDetalhes.DataSource
        If rstTmpItens.RecordCount > 0 Then
           MsgBox "Não é possível excluir o Registro. Existem registros de detalhamento contábil vinculados ao item", vbExclamation
           Exit Sub
        End If
        If MsgBox("Confirma a exclusão do " & cNomeForm & " ?", vbQuestion + vbYesNo, "Exclusão do " & cNomeForm) = vbYes Then
            
           If Financeiro_ExcluirCentroCusto(!Codigo, cNomeTabela) Then
              InicializarUI_Grid
              MsgBox cNomeForm & " excluido com sucesso !!!", vbInformation
           Else
              MsgBox "Não foi possível excluir o " & cNomeForm, vbExclamation
           End If
        End If
     End If
End With

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Private Sub cmdExcluir_Click_2()
On Error GoTo skdjsk
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgPadraoContabilDetalhes.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
                
        If MsgBox("Confirma a exclusão do item selecionado ?", vbQuestion + vbYesNo, "Exclusão do Item Contábil") = vbYes Then
            
           If Financeiro_ExcluirCentroCusto_Detalhes(!id) Then
              AtualizarGridDetalhes
              MsgBox "Item excluido com sucesso !!!", vbInformation
           Else
              MsgBox "Não foi possível excluir o Item" & cNomeForm, vbExclamation
           End If
        End If
     End If
End With

Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Function AcionarForm(nItem As Integer)
On Error GoTo jdkfjdk
If nItem = 0 Then
    Set frmPadraoContabil_Form.pPadraoContabil = pPadraoContabil
    frmPadraoContabil_Form.Show 1
ElseIf nItem = 1 Then
    Set frmPadraoContabil_FormDetalhes.pPadraoContabilItens = pPadraoContabilItens
    Set frmPadraoContabil_FormDetalhes.dDao = dDao
    frmPadraoContabil_FormDetalhes.nCodigoLoja = Form1.lojaAtual.Recordset!Codigo
    frmPadraoContabil_FormDetalhes.Show 1
End If
Exit Function
jdkfjdk:
MsgBox Err.Description
End Function

Private Sub cmdEditar_Click()
On Error GoTo dkfjdkj

If SSTab1.Tab = 0 Then
   cmdEditar_Click_1
ElseIf SSTab1.Tab = 1 Then
        cmdEditar_Click_2
End If



Exit Sub
dkfjdkj:
MsgBox Err.Description
End Sub

Private Sub cmdExcluir_Click()
On Error GoTo skdjkj

If SSTab1.Tab = 0 Then
   cmdExcluir_Click_1
ElseIf SSTab1.Tab = 1 Then
        cmdExcluir_Click_2
End If

Exit Sub
skdjkj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdIncluir_Click()
On Error GoTo skdskjd
If SSTab1.Tab = 0 Then
    IncluirAcao (1)
    
Else
    IncluirAcao (2)
    
End If


Exit Sub
skdskjd:
MsgBox Err.Description
End Sub
Function IncluirAcao(nItem As Integer) As Boolean
On Error GoTo skdjskj
If nItem = 1 Then
   IncluirAcao = IncluirAcaoGeral()
ElseIf nItem = 2 Then
    IncluirAcao = IncluirAcaoItens()
End If



IncluirAcao = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Function IncluirAcaoItens() As Boolean
On Error GoTo skdjskj

Set frmPadraoContabil_FormDetalhes.dDao = dDao

Set frmPadraoContabil_FormDetalhes.pPadraoContabilItens = New PadraoContabil_Itens

frmPadraoContabil_FormDetalhes.nCodigoLoja = Form1.lojaAtual.Recordset!Codigo

frmPadraoContabil_FormDetalhes.Show 1

Set pPadraoContabilItens = frmPadraoContabil_FormDetalhes.pPadraoContabilItens

With pPadraoContabilItens
    If .CodigoPadraoContabil > 0 Then
       .CodigoPadraoContabil = ObterDataSourceGrid()!Codigo
       If Financeiro_IncluirPadraoContabilItens(pPadraoContabilItens) Then
          AtualizarGridDetalhes
          MsgBox "Item Contábil incluido com sucesso ", vbInformation
          IncluirAcaoItens = True
       Else
          MsgBox "Não foi possível incluir o Item Contábil ", vbInformation
          IncluirAcaoItens = False
       End If
    Else
       IncluirAcaoItens = True
    End If
End With

Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function IncluirAcaoGeral() As Boolean
On Error GoTo skdjskj


pPadraoContabil.Codigo = 0

AcionarForm 0

If pPadraoContabil.Codigo <> -1 Then
   If Financeiro_IncluirCentroCusto(pPadraoContabil, cNomeTabela) Then
      InicializarUI_Grid
      MsgBox cNomeForm & " incluido com sucesso", vbInformation
      IncluirAcaoGeral = True
    Else
       MsgBox "Não foi possível incluir o " & cNomeForm, vbExclamation
       IncluirAcaoGeral = False
    End If
Else
    IncluirAcaoGeral = False
End If




Exit Function
skdjskj:
MsgBox Err.Description

End Function


Private Sub Form_Load()
On Error GoTo kjdskdjs

If Not dDao.AbrirConexaoUniversal(True) Then
   MsgBox "Não foi possível estabelecer comunicação com servidor", vbInformation
End If

Financeiro_DefinirDao dDao

If InicializarUI() Then Exit Sub

SSTab1.TabIndex = 0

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
Private Function InicializarUI_Grid_Detalhes(nCodigoPadraoContabil As Integer) As Boolean
On Error GoTo sdsjdk


Set dbgPadraoContabilDetalhes.DataSource = dDao.GerarResultSet( _
"select pdrci.CodigoPadraoContabil, pdrci.id, pc.Conta,pc.descricao NomeConta,pdrci.Tipo, pdrci.Conta CodigoConta, pdrci.IdentificadorCampo from " & _
"    Financeiro_PadraoContabil pdrc " & _
"        inner join Financeiro_PadraoContabil_Itens pdrci " & _
"            on pdrc.Codigo=pdrci.CodigoPadraoContabil " & _
"        inner join PlanoDeContas pc " & _
"            on pc.Codigo=pdrci.Conta " & _
"     where pdrc.Codigo=" & nCodigoPadraoContabil)

InicializarUI_Grid_Detalhes = True

Exit Function
sdsjdk:
MsgBox Err.Description
End Function


Private Function InicializarUI_Grid() As Boolean
On Error GoTo sdsjdk


Set dbgCentroCusto.DataSource = dDao.GerarResultSet("select * from Financeiro_PadraoContabil")



InicializarUI_Grid = True

Exit Function
sdsjdk:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
dDao.FechaConexaoUniversal , True
End Sub

Function AtualizarGridDetalhes() As Boolean
On Error GoTo dkjskjd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = ObterDataSourceGrid()

With rstTmp
     If .AbsolutePosition > 0 Then
        InicializarUI_Grid_Detalhes !Codigo
     End If
End With



AtualizarGridDetalhes = True

Exit Function
dkjskjd:
MsgBox Err.Description
End Function



Function ObterDataSourceGrid() As ADODB.Recordset
On Error GoTo DKFJDK


Set ObterDataSourceGrid = dbgCentroCusto.DataSource

Exit Function
DKFJDK:
MsgBox Err.Description
End Function
Private Sub SSTab1_Click(PreviousTab As Integer)
AtualizarGridDetalhes
End Sub

Private Sub SSTab1_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 17 And Shift = 2 Then
   AtualizarGridDetalhes
End If
End Sub




