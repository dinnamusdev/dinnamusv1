VERSION 5.00
Begin VB.Form apagar_centrodecusto_form 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Centro de Custo"
   ClientHeight    =   3585
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7215
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3585
   ScaleWidth      =   7215
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Lista de C. de Custo Disponíveis"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   30
      TabIndex        =   4
      Top             =   0
      Width           =   7170
      Begin VB.TextBox txtNomeCusto 
         Height          =   330
         Left            =   1305
         MaxLength       =   100
         TabIndex        =   0
         Top             =   1410
         Width           =   5685
      End
      Begin VB.TextBox txtCodigo 
         Height          =   330
         Left            =   1320
         TabIndex        =   6
         Top             =   510
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
         Height          =   255
         Left            =   300
         TabIndex        =   7
         Top             =   1455
         Width           =   1065
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
         Height          =   255
         Left            =   315
         TabIndex        =   5
         Top             =   555
         Width           =   1065
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Height          =   1035
      Left            =   30
      TabIndex        =   3
      Top             =   2475
      Width           =   7170
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar"
         Height          =   765
         Left            =   5685
         Picture         =   "apagar_centrodecusto_form.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdUpdate 
         Caption         =   "&Editar"
         Height          =   765
         Left            =   240
         Picture         =   "apagar_centrodecusto_form.frx":0C02
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   180
         Width           =   1095
      End
   End
End
Attribute VB_Name = "apagar_centrodecusto_form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public cCentroDeCusto As New CentroDeCusto

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdUpdate_Click()
On Error GoTo skjskjd


If Len(Trim(txtNomeCusto)) > 0 Then
    If cCentroDeCusto.Codigo = 0 Then
       cCentroDeCusto.Codigo = 1
    End If
    cCentroDeCusto.Nome = txtNomeCusto
    Me.Hide
Else
    MsgBox "Informe o nome do centro de custo", vbInformation
End If




Exit Sub
skjskjd:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo dksjdksj

If cCentroDeCusto.Codigo > 0 Then
   txtCodigo = cCentroDeCusto.Codigo
Else
    txtCodigo = ""
End If

txtNomeCusto = cCentroDeCusto.Nome
txtNomeCusto.SetFocus

Exit Sub
dksjdksj:
MsgBox Err.Description
End Sub

 
Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  SendKeys "{tab}"
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
cCentroDeCusto.Codigo = -1
End Sub
