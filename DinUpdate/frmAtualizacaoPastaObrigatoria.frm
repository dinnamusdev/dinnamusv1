VERSION 5.00
Begin VB.Form frmAtualizacaoPastaObrigatoria 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pasta da Atualização Obrigatoria"
   ClientHeight    =   3495
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6465
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3495
   ScaleWidth      =   6465
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Height          =   540
      Left            =   4500
      TabIndex        =   3
      Top             =   2745
      Width           =   1455
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "&Gravar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   930
      TabIndex        =   2
      Top             =   2730
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Caption         =   "DADOS DA PASTA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2595
      Left            =   90
      TabIndex        =   0
      Top             =   60
      Width           =   6270
      Begin VB.TextBox txtPasta 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   150
         TabIndex        =   6
         Top             =   1725
         Width           =   5925
      End
      Begin VB.ComboBox cbRaiz 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         ItemData        =   "frmAtualizacaoPastaObrigatoria.frx":0000
         Left            =   195
         List            =   "frmAtualizacaoPastaObrigatoria.frx":000A
         TabIndex        =   5
         Top             =   825
         Width           =   5925
      End
      Begin VB.Label Label3 
         Caption         =   "Pasta"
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
         Left            =   150
         TabIndex        =   7
         Top             =   1500
         Width           =   1530
      End
      Begin VB.Label Label2 
         Caption         =   "Raiz"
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
         Left            =   165
         TabIndex        =   4
         Top             =   540
         Width           =   1530
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H00FFC0C0&
      BorderStyle     =   1  'Fixed Single
      Height          =   705
      Left            =   90
      TabIndex        =   1
      Top             =   2670
      Width           =   6270
   End
End
Attribute VB_Name = "frmAtualizacaoPastaObrigatoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActive As Boolean
Private rstTmp As New ADODB.Recordset
Public ID As Long
Public ID_DU As Long
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo skjskj

If Len(Trim(txtPasta)) > 0 And Len(Trim(cbRaiz)) > 0 Then
   If MsgBox("CONFIRMA A GRAVAÇÃO DA PASTA?", vbQuestion + vbYesNo) = vbYes Then
      rstTmp.Fields("RAIZ").Value = cbRaiz
      rstTmp.Fields("PASTA").Value = txtPasta
      rstTmp.UpdateBatch adAffectAllChapters
      Unload Me
   End If
End If

Exit Sub
skjskj:
MsgBox Err.Description
End Sub

Function IniciarUI() As Boolean
On Error GoTo skdjsk

Set rstTmp = New ADODB.Recordset

rstTmp.Open "select * from dinnamus_cfg_update_pastas where id=" & ID, Conexao, adOpenStatic, adLockOptimistic

If ID = 0 Then
    rstTmp.AddNew
    rstTmp.Fields("ID_DU").Value = ID_DU
Else
    txtPasta = rstTmp.Fields("pasta").Value
    cbRaiz = rstTmp.Fields("raiz").Value
End If


IniciarUI = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Private Sub Form_Activate()
If Not bFormActive Then
    If Not IniciarUI Then
        Unload dme
    End If
End If
End Sub

