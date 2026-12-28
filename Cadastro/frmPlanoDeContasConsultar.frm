VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmPlanoDeContasConsultar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Plano de Contas"
   ClientHeight    =   4935
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6540
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4935
   ScaleWidth      =   6540
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Height          =   540
      Left            =   120
      TabIndex        =   1
      Top             =   4335
      Width           =   6315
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
         Height          =   315
         Left            =   120
         TabIndex        =   3
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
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
         Height          =   315
         Left            =   5085
         TabIndex        =   2
         Top             =   180
         Width           =   1095
      End
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   4140
      Left            =   105
      TabIndex        =   0
      Top             =   135
      Width           =   6270
      _ExtentX        =   11060
      _ExtentY        =   7303
      _Version        =   393217
      Style           =   7
      ImageList       =   "ImageList1"
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmPlanoDeContasConsultar.frx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmPlanoDeContasConsultar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public clContaSelecionada As New Collection
Public dDao As New DAO_DinnamuS.conexao
Public nCodigoLoja As Integer

Private Sub cmdSelecionar_Click()
On Error GoTo dskdjk
Debug.Print TreeView1.SelectedItem.Key
Dim vDadosConta As Variant

vDadosConta = Split(TreeView1.SelectedItem.Key, ";")

If vDadosConta(1) = "A" Then
    Set clContaSelecionada = New Collection
    
    clContaSelecionada.Add vDadosConta(3), "Codigo"
    clContaSelecionada.Add vDadosConta(2), "Conta"
    clContaSelecionada.Add TreeView1.SelectedItem.Text, "Descricao"
    Me.Hide
    
Else
    MsgBox "Somente contas analíticas podem ser utilizadas", vbExclamation
End If




Exit Sub
dskdjk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo SKJDKJK

Set clContaSelecionada = New Collection

Exit Sub
SKJDKJK:
MsgBox Err.Description
End Sub

Private Sub Form_Load()
On Error GoTo skdjskj
If Not InicializarUI(nCodigoLoja) Then
    MsgBox "Não foi possível inicializar UI", vbInformation
    
End If
Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Function InicializarUI(nCodigoLojaAtual As Integer) As Boolean
On Error GoTo fjdkjfk


If Not InicializarUITreeView(nCodigoLojaAtual) Then Exit Function

InicializarUI = True

Exit Function
fjdkjfk:
MsgBox Err.Description

End Function


Function InicializarUITreeView(nCodigoLojaAtual As Integer) As Boolean
On Error GoTo fjdkjfk
Dim nIndicePai  As Integer, cConta As String
Dim rstPlano As New ADODB.Recordset

Set rstPlano = dDao.GerarResultSet("select codigo,conta,descricao,origem from PlanoDeContas where loja=" & nCodigoLojaAtual & " ORDER BY dbo.FormataClassificacaoConta(conta)")

With rstPlano
        If .RecordCount > 0 Then
           .MoveFirst
           
           While Not .EOF
                nIndicePai = 0
                For i = 1 To TreeView1.Nodes.Count
                    cConta = Trim(Mid(TreeView1.Nodes(i).Text, 1, InStr(TreeView1.Nodes(i).Text, "-") - 1))
                    If NivelSuperior(!Conta) = cConta Then
                       nIndicePai = i
                       Exit For
                    End If
                Next
                cConta = "Conta;" & IIf(IsNull(!origem), " ", !origem) & ";" & IIf(IsNull(!Conta), "", !Conta) & ";" & CStr(!Codigo)
                If nIndicePai > 0 Then
                    
                   Set nodX = TreeView1.Nodes.Add(nIndicePai, tvwChild, cConta, Trim(!Conta) & " - " & !descricao, 1)
                Else
                   
                   Set nodX = TreeView1.Nodes.Add(, , cConta, Trim(!Conta) & " - " & !descricao, 1)
                End If
                .MoveNext
           Wend
        End If
End With



InicializarUITreeView = True

Exit Function
fjdkjfk:
MsgBox Err.Description

End Function

Private Sub TreeView1_DblClick()
cmdSelecionar_Click
End Sub

Private Sub TreeView1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then cmdSelecionar_Click

End Sub
