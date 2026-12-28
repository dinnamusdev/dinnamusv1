VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmListaDirServidorSQL 
   Caption         =   "Procurar Pasta"
   ClientHeight    =   6735
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6840
   LinkTopic       =   "Form1"
   ScaleHeight     =   6735
   ScaleWidth      =   6840
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer Timer1 
      Interval        =   250
      Left            =   2655
      Top             =   6015
   End
   Begin VB.Frame Frame1 
      Height          =   45
      Left            =   -30
      TabIndex        =   4
      Top             =   630
      Width           =   6885
   End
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
      Height          =   510
      Left            =   4245
      TabIndex        =   3
      Top             =   5925
      Width           =   1770
   End
   Begin VB.CommandButton cmdEscolher 
      Caption         =   "&Escolher"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   690
      TabIndex        =   1
      Top             =   5970
      Width           =   1770
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1305
      Top             =   4215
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
            Picture         =   "frmListaDirServidorSQL.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmListaDirServidorSQL.frx":0452
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.TreeView TVDiretorios 
      Height          =   5010
      Left            =   90
      TabIndex        =   0
      Top             =   765
      Width           =   6720
      _ExtentX        =   11853
      _ExtentY        =   8837
      _Version        =   393217
      Style           =   7
      ImageList       =   "ImageList1"
      Appearance      =   1
   End
   Begin VB.Label lblMSG 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   195
      Left            =   3975
      TabIndex        =   6
      Top             =   15
      Width           =   2745
   End
   Begin VB.Label Label1 
      Caption         =   "Pasta Selecionada"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   60
      TabIndex        =   5
      Top             =   15
      Width           =   1680
   End
   Begin VB.Label lblPastaAtualHost 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   315
      Left            =   45
      TabIndex        =   2
      Top             =   240
      Width           =   6765
   End
End
Attribute VB_Name = "frmListaDirServidorSQL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private cCaminhoCompleto As String
Public sServidorSQListarForm As New ServidorSQL
Private Const cUnidadeRemotaPadrao As String = "C:\"

Private Sub cmdEscolher_Click()
On Error GoTo sdkjsk

If Len(Trim(lblPastaAtualHost)) > 0 Then
   cPastaServidor = lblPastaAtualHost
   Unload Me
End If


Exit Sub
sdkjsk:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub Form_Load()
On Error GoTo sdhsjsdas

With sServidorSQListarForm
    Me.Caption = "Procurar Pasta no Servidor SQL : [ " & .Host & " ]"
End With

If TVDiretorios.Nodes.Count = 0 Then
   TVDiretorios.Nodes.Add , , , cUnidadeRemotaPadrao, 1
   lblPastaAtualHost = " " & TVDiretorios.Nodes.Item(1).FullPath
End If

Exit Sub
sdhsjsdas:
MsgBox Err.Description
End Sub

Function Atualizar_TV_Diretorio(nIndice As Integer, sServidorSQL_Listar As ServidorSQL) As Boolean
On Error GoTo sdkjskj
If Len(Trim(TVDiretorios.Nodes(nIndice).Key)) = 0 Then
    Dim clDiretorios As New Collection
    Dim cPastaAtual As String
    Dim nodX As Node
    Dim cEstruturaPastaAnterior As String
    
    
    cPastaAtual = Replace(TVDiretorios.Nodes(nIndice).FullPath, "\\", "\")
    
    If TVDiretorios.Nodes.Count > 0 Then
       While 1 = 2
           cEstruturaPastaAnterior = TVDiretorios.Nodes(nIndice).Previous.Text
       Wend
    End If
    
    DoEvents
    
    Set clDiretorios = ObterListaDiretoriosServidorSQL(cPastaAtual, sServidorSQL_Listar)
    
    If Not clDiretorios Is Nothing Then
        If clDiretorios.Count > 0 Then
           For i = 1 To clDiretorios.Count
              TVDiretorios.Nodes.Add nIndice, tvwChild, , clDiretorios(i), 1
           Next
        End If
    End If
    
    TVDiretorios.Nodes(nIndice).Key = TVDiretorios.Nodes(nIndice).Text
    TVDiretorios.Nodes(nIndice).Image = 2
    TVDiretorios.Nodes(nIndice).Expanded = True

End If
Atualizar_TV_Diretorio = True

Exit Function
sdkjskj:
MsgBox Err.Description
Resume Next
End Function


Private Sub TVDiretorios_Collapse(ByVal Node As MSComctlLib.Node)
        Node.Image = 1
End Sub

Private Sub TVDiretorios_DblClick()
On Error GoTo sdkjsk
'Timer1.Interval = 0
'Timer1.Enabled = True
'Timer1.Interval = 250
lblMSG = "Obtendo o conteúdo...Aguarde"
Atualizar_TV_Diretorio TVDiretorios.SelectedItem.Index, sServidorSQListarForm
lblMSG = ""
lblPastaAtualHost = Replace(TVDiretorios.SelectedItem.FullPath, "\\", "\")
'Timer1.Enabled = False


Exit Sub
sdkjsk:
MsgBox Err.Description
End Sub


 
Private Sub TVDiretorios_Expand(ByVal Node As MSComctlLib.Node)
        Node.Image = 2
End Sub
