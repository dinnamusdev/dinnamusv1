VERSION 5.00
Begin VB.Form frmIncluirLoteBuscaExtra 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Inclusao em Lote"
   ClientHeight    =   3255
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   4560
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3255
   ScaleWidth      =   4560
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdIncluir 
      Caption         =   "Incluir"
      Height          =   420
      Left            =   1710
      TabIndex        =   1
      Top             =   2745
      Width           =   1305
   End
   Begin VB.TextBox txtBuscaExtras 
      Height          =   2175
      Left            =   90
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   465
      Width           =   4290
   End
   Begin VB.Label Label1 
      Caption         =   "Digite um item por linha"
      Height          =   315
      Left            =   165
      TabIndex        =   2
      Top             =   165
      Width           =   2250
   End
End
Attribute VB_Name = "frmIncluirLoteBuscaExtra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public ok As Boolean

Private Sub cmdIncluir_Click()
    If Len(Trim(txtBuscaExtras)) > 0 Then
        If MsgBox("Confirma a inclusao da serie ", vbQuestion + vbYesNo) = vbYes Then
            ok = True
            Unload Me
        End If
    End If
End Sub

