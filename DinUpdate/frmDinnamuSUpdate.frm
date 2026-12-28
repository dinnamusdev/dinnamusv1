VERSION 5.00
Begin VB.Form frmDinnamuSUpdate 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DinnamuS Update"
   ClientHeight    =   1755
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6615
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   6615
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Configurações Basicas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1755
      Left            =   3330
      Picture         =   "frmDinnamuSUpdate.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   3300
   End
   Begin VB.CommandButton cmdGerenciarAtualzacoes 
      Caption         =   "Gerenciar Atualizações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1755
      Left            =   0
      Picture         =   "frmDinnamuSUpdate.frx":0469
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   3300
   End
End
Attribute VB_Name = "frmDinnamuSUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdGerenciarAtualzacoes_Click()
frmAtualizacao.Show 1
End Sub

Private Sub Command1_Click()
frmConfiguracoesBasicas.Show 1
End Sub
