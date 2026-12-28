VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   6180
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9300
   LinkTopic       =   "Form1"
   ScaleHeight     =   6180
   ScaleWidth      =   9300
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.TreeView Arvore 
      Height          =   3015
      Left            =   75
      TabIndex        =   0
      Top             =   180
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   5318
      _Version        =   393217
      Style           =   7
      ImageList       =   "ImageList1"
      Appearance      =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   210
      Top             =   4515
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   24
      ImageHeight     =   24
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmBI_InterfaceSelecao.frx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActive As Boolean

Private Sub Arvore_DblClick()

On Error GoTo sdkskj

Dim nodSelecionado As Node
Dim nodPai As Node
Dim NoAtual As Node
Dim filho As Node
If Arvore.Nodes.Count > 0 Then
   Set nodSelecionado = Arvore.SelectedItem
   If nodSelecionado.Parent Is Nothing Then Exit Sub
   Set nodPai = nodSelecionado.Parent
   Set NoAtual = nodSelecionado.FirstSibling
   Set filho = nodSelecionado.Child
   If filho Is Nothing Then
        While (Not NoAtual Is Nothing)
             
             If NoAtual.Key <> nodSelecionado.Key Then
                
                Set NoAtual.Parent = nodSelecionado
               
                Set NoAtual = nodSelecionado.FirstSibling
             Else
                  Set NoAtual = nodSelecionado.Next
             End If
         Wend
    Else
        While (Not filho Is Nothing)
        
            Set filho.Parent = nodSelecionado.Parent
            Set filho = nodSelecionado.Child
        Wend
    End If
    

End If

Exit Sub
sdkskj:
MsgBox Err.Description
End Sub


Private Sub Form_Activate()
If Not bFormActive Then
    If Not IniciarUI() Then Unload Me
End If

End Sub

Function IniciarUI() As Boolean
On Error GoTo dksjjkdj

Dim cOpcoes As New Collection
Dim nodX As Node

Set nodX = Arvore.Nodes.Add(, , "0A", "CAMPOS", 1)
nodX.Sorted = True
cOpcoes.Add "01-Cliente"
cOpcoes.Add "02-Produto"
cOpcoes.Add "03-Vendedor"
cOpcoes.Add "04-Grupo"
cOpcoes.Add "05-SubGrupo"
cOpcoes.Add "06-Cidade"
For i = 1 To cOpcoes.Count
   Set nodX = Arvore.Nodes.Add("0A", tvwChild, i & "a", cOpcoes(i), 1)
   nodX.Sorted = True
Next

'Set nodX = Arvore.Nodes.Add(, tvwAutomatic, "A1", "TESTE", 1)


IniciarUI = True

Exit Function
dksjjkdj:
MsgBox Err.Description
Resume Next
End Function
