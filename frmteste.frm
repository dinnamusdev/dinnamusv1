VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form Form2 
   Caption         =   "Form2"
   ClientHeight    =   4485
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7095
   LinkTopic       =   "Form2"
   ScaleHeight     =   4485
   ScaleWidth      =   7095
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1365
      Top             =   3675
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   24
      ImageHeight     =   24
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmteste.frx":0000
            Key             =   "SIM"
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmteste.frx":0712
            Key             =   "NAO"
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmteste.frx":0E24
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmteste.frx":1536
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   675
      Left            =   2910
      TabIndex        =   1
      Top             =   3660
      Width           =   1845
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   3015
      Left            =   225
      TabIndex        =   0
      Top             =   270
      Width           =   6525
      _ExtentX        =   11509
      _ExtentY        =   5318
      _Version        =   393217
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      SingleSel       =   -1  'True
      ImageList       =   "ImageList1"
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "Form2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim cString As String
    
cString = "BloqueiaProdutoZeradoTransferencia-OPCAO 1 {OP11-OPCAO 1.1[0] ; OP12-OPCAO 1.2 {OP121-OPCAO 1.2.1[1] ; OP122-OPCAO 1.2.2[0]} ; OP13-OPCAO 1.3} ; OP2-OPCAO 2 {OP21-OPCAO 2.1[0] ; OPCAO22-OPCAO 2.2[0] } ; OP3-OPCAO 3 {OP31-OPCAO 3.1[1] ; OP32-OPCAO 3.2[1]}"
    
GerarNos cString, TreeView1

End Sub

Private Sub TreeView1_KeyPress(KeyAscii As Integer)
If KeyAscii = 32 Then
    Dim NoAtual As Node
    If TreeView1.Nodes.Count > 0 Then
       Set NoAtual = TreeView1.SelectedItem
       
       If Not IsEmpty(NoAtual.Image) Then
            If NoAtual.Image = 1 Then
               NoAtual.Image = 2
            Else
               NoAtual.Image = 1
            End If
       End If
       
       
    End If
    
End If
End Sub
