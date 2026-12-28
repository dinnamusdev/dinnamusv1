VERSION 5.00
Begin VB.Form frmBalanca 
   Caption         =   "Balança Filizola"
   ClientHeight    =   3735
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3735
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox TextTotal 
      Height          =   405
      Left            =   1200
      TabIndex        =   10
      Top             =   3240
      Width           =   1575
   End
   Begin VB.TextBox TextPreco 
      Height          =   405
      Left            =   1200
      TabIndex        =   9
      Top             =   2640
      Width           =   1575
   End
   Begin VB.TextBox TextPeso 
      Height          =   405
      Left            =   1200
      TabIndex        =   8
      Top             =   2040
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   2640
      TabIndex        =   4
      Top             =   1200
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      Caption         =   "Modelo da Impressora"
      Height          =   735
      Left            =   2520
      TabIndex        =   1
      Top             =   120
      Width           =   1935
      Begin VB.OptionButton OptionModel 
         Caption         =   "CS"
         Height          =   375
         Index           =   1
         Left            =   960
         TabIndex        =   3
         Top             =   240
         Width           =   615
      End
      Begin VB.OptionButton OptionModel 
         Caption         =   "BP"
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Value           =   -1  'True
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Porta serial"
      Height          =   1695
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   2175
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM8"
         Height          =   255
         Index           =   7
         Left            =   1200
         TabIndex        =   18
         Top             =   1320
         Width           =   855
      End
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM7"
         Height          =   255
         Index           =   6
         Left            =   1200
         TabIndex        =   17
         Top             =   960
         Width           =   855
      End
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM6"
         Height          =   255
         Index           =   5
         Left            =   1200
         TabIndex        =   16
         Top             =   600
         Width           =   855
      End
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM5"
         Height          =   255
         Index           =   4
         Left            =   1200
         TabIndex        =   15
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM4"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   14
         Top             =   1320
         Width           =   855
      End
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM3"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   13
         Top             =   960
         Width           =   855
      End
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM2"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   600
         Width           =   855
      End
      Begin VB.OptionButton OptionPort 
         Caption         =   "COM1"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.Label Label3 
      Caption         =   "Total"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   3360
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Preço/Kilo"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   2760
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Peso "
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   2160
      Width           =   495
   End
End
Attribute VB_Name = "frmBalanca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim port As String
Dim model As Integer
Dim peso As String
Dim preco As String
Dim total As String

preco = Space(20)
peso = Space(20)
total = Space(20)


For Each b In OptionPort
    If b.Value Then
        port = b.Caption
        Exit For
    End If
                
Next

If OptionModel(0).Value Then
    model = 1
Else
    model = 2
End If

ret = Bematech_FI_InfoBalanca(port, model, peso, preco, total)

If ret <> 1 Then
Select Case ret
Case 0
    MsgBox "Erro de Comunicação"
Case -1
   MsgBox "Erro de execução"
Case -2
    MsgBox "Erro de parâmetros"
Case -3
    MsgBox "Peso instável"
Case -4
    MsgBox "Peso excedido"
Case -5
    If model = 1 Then
        MsgBox "Peso Negativo"
    Else
        MsgBox "Alívio de Prato"
    End If
End Select




Else
    TextPeso.Text = peso
    TextPreco.Text = preco
    TextTotal.Text = total
End If






End Sub

