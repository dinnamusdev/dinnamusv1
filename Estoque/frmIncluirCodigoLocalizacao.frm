VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmIncluirCodigoLocalizacao 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Gerenciamento de Codigos Adicionais de Localização "
   ClientHeight    =   4065
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6870
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4065
   ScaleWidth      =   6870
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   2760
      Left            =   75
      TabIndex        =   3
      Top             =   90
      Width           =   6720
      _ExtentX        =   11853
      _ExtentY        =   4868
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      BackColor       =   14413298
      TabCaption(0)   =   "Individual"
      TabPicture(0)   =   "frmIncluirCodigoLocalizacao.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame1"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Serie"
      TabPicture(1)   =   "frmIncluirCodigoLocalizacao.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Label3"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "txtBuscaExtras"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      Begin VB.TextBox txtBuscaExtras 
         Height          =   1950
         Left            =   210
         MultiLine       =   -1  'True
         TabIndex        =   11
         Top             =   675
         Width           =   6360
      End
      Begin VB.Frame Frame1 
         Height          =   1395
         Left            =   -74655
         TabIndex        =   4
         Top             =   675
         Width           =   6030
         Begin VB.TextBox txtCodigoBusca 
            Appearance      =   0  'Flat
            Height          =   330
            Left            =   2370
            TabIndex        =   8
            Top             =   780
            Width           =   3615
         End
         Begin VB.CommandButton cmdClose 
            Caption         =   "&Fechar - Esc"
            Height          =   765
            Left            =   9045
            Picture         =   "frmIncluirCodigoLocalizacao.frx":0038
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   1290
            Width           =   1095
         End
         Begin VB.CommandButton cmdAddDescricao 
            Caption         =   "+"
            Height          =   300
            Left            =   5430
            TabIndex        =   5
            ToolTipText     =   "Incluir Descrição de Código"
            Top             =   315
            Width           =   510
         End
         Begin MSDataListLib.DataCombo dcDescricaoBusca 
            Height          =   315
            Left            =   2370
            TabIndex        =   6
            Top             =   330
            Width           =   3075
            _ExtentX        =   5424
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            Text            =   ""
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Descrição do Código"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   75
            TabIndex        =   10
            ToolTipText     =   "Opcional"
            Top             =   300
            Width           =   2250
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Código de Localização(*)"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   60
            TabIndex        =   9
            ToolTipText     =   "Obrigatório"
            Top             =   795
            Width           =   2265
         End
      End
      Begin VB.Label Label3 
         Caption         =   "Digite um item por linha"
         Height          =   315
         Left            =   225
         TabIndex        =   12
         Top             =   435
         Width           =   2250
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   4050
      Picture         =   "frmIncluirCodigoLocalizacao.frx":0C3A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3030
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "Gra&var - F3"
      Height          =   765
      Left            =   1170
      Picture         =   "frmIncluirCodigoLocalizacao.frx":183C
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3030
      Width           =   1095
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   960
      Left            =   105
      TabIndex        =   2
      Top             =   2940
      Width           =   6675
   End
End
Attribute VB_Name = "frmIncluirCodigoLocalizacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nID_CodigoBuscaExtra_form As Long
Public nID_DesricaoCodigoBuscaExtra_form As Integer
Public cCodigoBusca_form As String
Public nIG_Chaveunica_form As Long
Public ddaoDinnamus As DAO_DinnamuS.conexao
'0 - inclusao
'1 - alteracao

Private Sub cmdAddDescricao_Click()
On Error GoTo skdjskj

Dim cDescricao As String

cDescricao = InputBox("Digite a Descrição Desejada:", "Inclusão de Descrição do Código")

If Len(Trim(cDescricao)) > 0 Then
    If Incluir_DescricaoBuscaExtra(cDescricao) Then
       MsgBox "Descrição incluida com sucesso!!!", vbInformation
       UI_Form
    Else
       MsgBox "Não foi possível incluir a Descrição !!" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
    End If
Else
    MsgBox "Não foi informado um descrição válida.", vbInformation
End If


Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub incluirEmSerie()
On Error GoTo dkfjdk

  If Len(Trim(txtBuscaExtras)) > 0 Then
        If MsgBox("Confirma a inclusao da série ", vbQuestion + vbYesNo) = vbYes Then
          Dim listaIncluir As New Collection
          Dim Lista As Variant
          Lista = Split(txtBuscaExtras, vbCrLf)
          Dim bPodeIncluir As Boolean
          For i = 0 To UBound(Lista)
             If Len(Trim(Lista(i))) > 0 Then
                 If Colecao_LocalizarItem(listaIncluir, CStr(Lista(i))) Then
                   MsgBox "Código digitado [" & Lista(i) & "]  na linha [" & i + 1 & "] está repetido", vbInformation
                    Exit Sub
                 Else
                    listaIncluir.Add CStr(Lista(i))
                 End If
             End If
          Next
           For i = 0 To UBound(Lista)
                If Len(Trim(Lista(i))) > 0 Then

                    If VerificarExistenciaDoCodigo_SQL(CStr(Lista(i)), nID_CodigoBuscaExtra_form) Then
                        MsgBox "Código digitado [" & Lista(i) & "]  na linha [" & i + 1 & "] já foi cadastrado anteriormente", vbInformation
                        Exit Sub
                    End If
                End If
          Next
          
          If ProcessarSerieDeCodigo(listaIncluir) Then
             MsgBox "Lista de código incluidas com sucesso", vbInformation
             txtBuscaExtras = ""
          Else
             MsgBox "Não foi possível incluir a lista", vbExclamation
          End If
          
       End If
    End If


Exit Sub
dkfjdk:
MsgBox Err.Description


End Sub

Function ProcessarSerieDeCodigo(Lista As Collection) As Boolean
On Error GoTo ksjdksj


ddaoDinnamus.IniciarTransaction

bRetorno = ProcessarSerieDeCodigo_Acao(Lista)

If bRetorno Then
   ddaoDinnamus.GravarTransacao
Else
   ddaoDinnamus.DefazerTransacao
End If



ProcessarSerieDeCodigo = True
 
Exit Function
ksjdksj:
MsgBox Err.Description

End Function

Function ProcessarSerieDeCodigo_Acao(Lista As Collection) As Boolean
 On Error GoTo ksjdksjk
 Dim bRetorno As Boolean
    For i = 1 To Lista.Count
        If Len(Trim(Lista(i))) > 0 Then
           bRetorno = IncluirCodigoBusca_SQL(nIG_Chaveunica_form, 0, Lista(i))
            If Not bRetorno Then Exit Function
    
        End If
    Next
          
ProcessarSerieDeCodigo_Acao = True
Exit Function
ksjdksjk:
MsgBox Err.Description
End Function



Private Sub cmdUpdate_Click_tab1()
On Error GoTo skdjskj
Dim bRetorno As Boolean
Dim nCodDescBusca As Integer
nCodDescBusca = IIf(Not IsNumeric(dcDescricaoBusca.BoundText), 0, dcDescricaoBusca.BoundText)
If Len(Trim(txtCodigoBusca)) > 0 Then
      If Len(Trim(txtCodigoBusca)) > 0 Then
        If VerificarExistenciaDoCodigo_SQL(txtCodigoBusca, nID_CodigoBuscaExtra_form) Then
            MsgBox "Código digitado já foi utilizado", vbInformation
            Exit Sub
        End If
      End If
   
      If nID_CodigoBuscaExtra_form = 0 Then
         bRetorno = IncluirCodigoBusca(nIG_Chaveunica_form, nCodDescBusca, txtCodigoBusca)
      Else
         bRetorno = AtualizarCodigoBusca(nID_CodigoBuscaExtra_form, nCodDescBusca, txtCodigoBusca)
      End If
      If bRetorno Then
         txtCodigoBusca = ""
         dcDescricaoBusca.BoundText = 0
         MsgBox "Operação realizada com com sucesso !!", vbInformation
      Else
         MsgBox "Não foi possível realizar a operação solicitada" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
      End If
   
Else
    MsgBox "Informe um código válido", vbInformation
End If



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdUpdate_Click()
If SSTab1.Tab = 0 Then
    cmdUpdate_Click_tab1
Else
incluirEmSerie
End If
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Load()
On Error GoTo aksdjaksdjas

If Not UI_Form() Then
   MsgBox "Não foi possível iniciar a UI.", vbInformation
   Unload Me
End If

If nID_CodigoBuscaExtra_form > 0 Then
   dcDescricaoBusca.BoundText = nID_DesricaoCodigoBuscaExtra_form
   txtCodigoBusca = cCodigoBusca_form
Else
   dcDescricaoBusca.BoundText = 0
   txtCodigoBusca = ""
End If
SSTab1.Tab = 0

Exit Sub
aksdjaksdjas:
MsgBox Err.Description
End Sub

Function UI_Form() As Boolean
On Error GoTo skdjskjd

Set dcDescricaoBusca.RowSource = ddaoDinnamus.GerarResultSet("select 0 CodigoDescBuscaExtra ,'' descricao union select CodigoDescBuscaExtra,descricao from itensgradeproduto_busca_extra_descricao")
dcDescricaoBusca.BoundColumn = "CodigoDescBuscaExtra"
dcDescricaoBusca.ListField = "descricao"


UI_Form = True


Exit Function
skdjskjd:
MsgBox Err.Description
End Function

Function Incluir_DescricaoBuscaExtra(cNomeDescricao As String) As Boolean
On Error GoTo skjskdj
Dim bRetorno As Boolean
ddaoDinnamus.IniciarTransaction

bRetorno = Incluir_DescricaoBuscaExtra_SQL(cNomeDescricao)

If bRetorno Then
   ddaoDinnamus.GravarTransacao
Else
   ddaoDinnamus.DefazerTransacao
End If

Incluir_DescricaoBuscaExtra = bRetorno

Exit Function
skjskdj:
MsgBox Err.Description
End Function

Function Incluir_DescricaoBuscaExtra_SQL(cNomeDescricao As String) As Boolean
On Error GoTo skjskdj


Incluir_DescricaoBuscaExtra_SQL = ddaoDinnamus.ExecutaSQL("insert into itensgradeproduto_busca_extra_descricao(descricao) values ('" & cNomeDescricao & "')")


Exit Function
skjskdj:
MsgBox Err.Description
End Function

Function IncluirCodigoBusca(nIG_Chaveunica As Long, nCodigoDescricaoBusca As Integer, cCodigoBusca As String) As Boolean
On Error GoTo kjdsjhj
Dim bRetorno As Boolean

ddaoDinnamus.IniciarTransaction

bRetorno = IncluirCodigoBusca_SQL(nIG_Chaveunica, nCodigoDescricaoBusca, cCodigoBusca)

If bRetorno Then
   ddaoDinnamus.GravarTransacao
Else
   ddaoDinnamus.DefazerTransacao
End If

IncluirCodigoBusca = bRetorno
Exit Function
kjdsjhj:
MsgBox Err.Description
End Function

Function IncluirCodigoBusca_SQL(nIG_Chaveunica As Long, nCodigoDescricaoBusca As Integer, cCodigoBusca As String) As Boolean
On Error GoTo kjdsjhj


IncluirCodigoBusca_SQL = ddaoDinnamus.ExecutaSQL("insert into itensgradeproduto_busca_extra(codigo_grade,codigo,CodigoDescBuscAExtra) values (" & nIG_Chaveunica & ",'" & cCodigoBusca & "'," & nCodigoDescricaoBusca & ")")

Exit Function
kjdsjhj:
MsgBox Err.Description
End Function


Function AtualizarCodigoBusca(nIG_BuscaExtra_Atualizar As Long, nCodigoDescricaoBusca As Integer, cCodigoBusca As String) As Boolean
On Error GoTo kjdsjhj
Dim bRetorno As Boolean

ddaoDinnamus.IniciarTransaction

bRetorno = AtualizarCodigoBusca_SQL(nIG_BuscaExtra_Atualizar, nCodigoDescricaoBusca, cCodigoBusca)

If bRetorno Then
   ddaoDinnamus.GravarTransacao
Else
   ddaoDinnamus.DefazerTransacao
End If

AtualizarCodigoBusca = bRetorno
Exit Function
kjdsjhj:
MsgBox Err.Description
End Function

Function AtualizarCodigoBusca_SQL(nIG_BuscaExtra_Atualizar As Long, nCodigoDescricaoBusca As Integer, cCodigoBusca As String) As Boolean
On Error GoTo kjdsjhj


AtualizarCodigoBusca_SQL = ddaoDinnamus.ExecutaSQL("update itensgradeproduto_busca_extra set codigo='" & cCodigoBusca & "',CodigoDescBuscaExtra=" & nCodigoDescricaoBusca & " where id=" & nIG_BuscaExtra_Atualizar)



Exit Function
kjdsjhj:
MsgBox Err.Description
End Function


Function VerificarExistenciaDoCodigo_SQL(cCodigo As String, nID_ItensGradeproduto_DescBuscaExtra As Long) As Boolean
On Error GoTo kdjfdkj

If ddaoDinnamus.GerarResultSet("select 1 from itensgradeproduto_busca_extra where codigo='" & cCodigo & "'" & IIf(nID_ItensGradeproduto_DescBuscaExtra > 0, " and id <>" & nID_ItensGradeproduto_DescBuscaExtra, "")).RecordCount > 0 Then
   VerificarExistenciaDoCodigo_SQL = True
End If


Exit Function
kdjfdkj:
MsgBox Err.Description
End Function
