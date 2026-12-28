VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmResultadoProcessar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Resultado do Processamento XML"
   ClientHeight    =   5505
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12885
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5505
   ScaleWidth      =   12885
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin RichTextLib.RichTextBox txtResultado 
      Height          =   4755
      Left            =   45
      TabIndex        =   1
      Top             =   30
      Width           =   12720
      _ExtentX        =   22437
      _ExtentY        =   8387
      _Version        =   393217
      Enabled         =   -1  'True
      ScrollBars      =   3
      TextRTF         =   $"frmResultadoProcessar.frx":0000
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
      Height          =   540
      Left            =   11400
      TabIndex        =   0
      Top             =   4860
      Width           =   1380
   End
End
Attribute VB_Name = "frmResultadoProcessar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub txtResultado_Change()
txtResultado.SetFocus

DoEvents
SendKeys "^{end}"
End Sub
