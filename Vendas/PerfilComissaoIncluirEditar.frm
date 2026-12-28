VERSION 5.00
Begin VB.Form PerfilComissaoIncluirEditar 
   BackColor       =   &H00DBEDF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Perfil de Comissão"
   ClientHeight    =   2460
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6960
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   2460
   ScaleWidth      =   6960
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00DBEDF2&
      Caption         =   "Perfil"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2175
      Left            =   90
      TabIndex        =   3
      Top             =   165
      Width           =   6765
      Begin VB.Frame Frame2 
         BackColor       =   &H00DBEDF2&
         BorderStyle     =   0  'None
         Caption         =   "Ações"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1860
         TabIndex        =   5
         Top             =   1335
         Width           =   3060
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
            Height          =   375
            Left            =   1830
            TabIndex        =   2
            Top             =   75
            Width           =   1200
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
            Height          =   375
            Left            =   165
            TabIndex        =   1
            Top             =   90
            Width           =   1200
         End
      End
      Begin VB.TextBox txtNomePerfil 
         Height          =   330
         Left            =   1665
         TabIndex        =   0
         Top             =   465
         Width           =   4605
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00DBEDF2&
         BorderStyle     =   1  'Fixed Single
         Height          =   675
         Left            =   1770
         TabIndex        =   6
         Top             =   1290
         Width           =   3255
      End
      Begin VB.Label Label1 
         BackColor       =   &H00DBEDF2&
         Caption         =   "Nome do Perfil"
         Height          =   270
         Left            =   270
         TabIndex        =   4
         Top             =   495
         Width           =   1065
      End
   End
End
Attribute VB_Name = "PerfilComissaoIncluirEditar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
 On Error GoTo dkjskdjk
 
 Dim cmvComissaoVendedor As New br_Comissao.ComissaoVendedor
  
 With cmvComissaoVendedor.vo_ComissaoUI
      .loja = Form1.lojaAtual.Recordset!Codigo
      .NomePerfilComissao = txtNomePerfil
 End With
 
 If cmvComissaoVendedor.PerfilComissao(cmvComissaoVendedor.vo_ComissaoUI) Then
    MsgBox "Perfil incluido com sucesso !!!!", vbInformation
    txtNomePerfil = ""
 Else
    MsgBox "Não foi possível incluir o Perfil" & cMensagemProcedimentoNaoConcluido, vbInformation, Me.Caption
 End If
 
 Exit Sub
dkjskdjk:
 MsgBox Err.Description
End Sub

Private Sub Form_Load()
UI_LimparCamposDigitaveis Me
End Sub

Function UI_LimparCamposDigitaveis(frmFormOwner As Form) As Boolean
On Error GoTo skdjskj
 
For Each frmControl In frmFormOwner.Controls
   If TypeOf frmControl Is TextBox Then
      frmControl.Text = ""
   ElseIf TypeOf frmControl Is MaskEdBox Then
           frmControl.Mask = ""
   End If
Next frmControl

UI_LimparCamposDigitaveis = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
