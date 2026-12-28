VERSION 5.00
Begin VB.Form frmPadraoContabil_Form 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Padrao Contábil"
   ClientHeight    =   2940
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5595
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2940
   ScaleWidth      =   5595
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      Caption         =   "Dados Padrão Contábil"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2025
      Left            =   75
      TabIndex        =   3
      Top             =   60
      Width           =   5460
      Begin VB.TextBox txtNome 
         Height          =   345
         Left            =   1320
         TabIndex        =   5
         Top             =   1050
         Width           =   3915
      End
      Begin VB.TextBox txtCodigo 
         Height          =   345
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   4
         Top             =   375
         Width           =   1290
      End
      Begin VB.Label Label2 
         Caption         =   "Nome"
         Height          =   285
         Left            =   270
         TabIndex        =   7
         Top             =   1095
         Width           =   945
      End
      Begin VB.Label Label1 
         Caption         =   "Código"
         Height          =   285
         Left            =   270
         TabIndex        =   6
         Top             =   420
         Width           =   945
      End
   End
   Begin VB.Frame Frame2 
      Height          =   795
      Left            =   75
      TabIndex        =   2
      Top             =   2085
      Width           =   5445
      Begin VB.CommandButton cmdAcao 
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
         Height          =   465
         Left            =   165
         TabIndex        =   0
         Top             =   195
         Width           =   1005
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
         Height          =   465
         Left            =   4365
         TabIndex        =   1
         Top             =   165
         Width           =   1005
      End
   End
End
Attribute VB_Name = "frmPadraoContabil_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public pPadraoContabil As New PadraoContabil

Private Sub cmdAcao_Click()
On Error GoTo dkfjdfkj

If Len(Trim(txtNome)) > 0 Then
   pPadraoContabil.Nome = txtNome
   Me.Hide
Else
   MsgBox "Informe o nome do centro de custo", vbInformation
End If


Exit Sub
dkfjdfkj:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
On Error GoTo skdjsk

pPadraoContabil.Codigo = -1

Unload Me


Exit Sub
skdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo fdkfdjsk

        If pPadraoContabil.Codigo = 0 Then
           txtCodigo = ""
           txtNome = ""
        Else
           txtCodigo = pPadraoContabil.Codigo
           txtNome = pPadraoContabil.Nome
        End If
        
        txtNome.SetFocus
        
Exit Sub
fdkfdjsk:
MsgBox Err.Description
        
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo dfkjdkj

            pPadraoContabil.Codigo = -1
            
Exit Sub
dfkjdkj:
MsgBox Err.Description

End Sub
