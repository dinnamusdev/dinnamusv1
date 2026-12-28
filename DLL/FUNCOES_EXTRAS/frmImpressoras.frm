VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmImpressoras 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Impressoras"
   ClientHeight    =   4830
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4635
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   4830
   ScaleWidth      =   4635
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BorderStyle     =   0  'None
      Height          =   2835
      Left            =   15
      TabIndex        =   5
      Top             =   1230
      Visible         =   0   'False
      Width           =   4605
      Begin VB.Label Label3 
         BackColor       =   &H00D7EBF0&
         BackStyle       =   0  'Transparent
         Caption         =   " IMPRIMINDO...AGUARDE!!!!"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   300
         Left            =   600
         TabIndex        =   6
         Top             =   1125
         Width           =   3345
      End
   End
   Begin VB.CommandButton cmdSelecionar 
      Caption         =   "&Selecionar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   510
      TabIndex        =   3
      Top             =   4200
      Width           =   1425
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
      Height          =   495
      Left            =   2700
      TabIndex        =   2
      Top             =   4200
      Width           =   1425
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   3990
      Top             =   2505
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmImpressoras.frx":0000
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ListView lvImpressoras 
      Height          =   2895
      Left            =   -15
      TabIndex        =   0
      Top             =   1200
      Width           =   4665
      _ExtentX        =   8229
      _ExtentY        =   5106
      View            =   3
      LabelWrap       =   0   'False
      HideSelection   =   -1  'True
      _Version        =   393217
      Icons           =   "ImageList1"
      SmallIcons      =   "ImageList1"
      ColHdrIcons     =   "ImageList1"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   1
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Nome"
         Object.Width           =   13124
         ImageIndex      =   1
      EndProperty
   End
   Begin VB.Label Label1 
      BackColor       =   &H00D7EBF0&
      BackStyle       =   0  'Transparent
      Caption         =   "  IMPRESSORAS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0FFFF&
      Height          =   300
      Left            =   255
      TabIndex        =   1
      Top             =   435
      Width           =   2775
   End
   Begin VB.Image Image1 
      Height          =   1350
      Left            =   525
      Picture         =   "frmImpressoras.frx":0112
      Top             =   -135
      Width           =   4125
   End
   Begin VB.Label Label2 
      BackColor       =   &H00000000&
      Caption         =   "Label2"
      Height          =   1305
      Left            =   -45
      TabIndex        =   4
      Top             =   -90
      Width           =   3615
   End
End
Attribute VB_Name = "frmImpressoras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdFechar_Click()
Set pImpressoraSelecionada = Nothing
Unload Me
End Sub


Function MontaListaImpressoras() As Boolean

On Error GoTo jdhsjh
Dim newItem As ListView
Dim pPrinter As Printer
Dim nIndiceImpressoraAtual As Integer

For Each pPrinter In Printers

    lvImpressoras.ListItems.Add , , pPrinter.DeviceName, 1
    
    If Printer.DeviceName = pPrinter.DeviceName Then
       nIndiceImpressoraAtual = lvImpressoras.ListItems.Count
    End If

Next

lvImpressoras.ListItems(nIndiceImpressoraAtual).Selected = True

MontaListaImpressoras = True
Exit Function
jdhsjh:
MsgBox Err.Description

End Function
Function SelecionarImpressora(cNomeDevice As String) As Printer
On Error GoTo kdfjdkj

Dim pPrinter As Printer

For Each pPrinter In Printers
    If pPrinter.DeviceName = cNomeDevice Then
       Set pImpressoraSelecionada = pPrinter
    End If
Next

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Private Sub cmdSelecionar_Click()
On Error GoTo skjdksj
DoEvents
Me.Enabled = False
Frame1.Visible = True
cmdFechar.Enabled = False
cmdSelecionar.Enabled = False
DoEvents

SelecionarImpressora (lvImpressoras.SelectedItem)
Unload Me
Exit Sub
skjdksj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then cmdFechar_Click
End Sub

Private Sub Form_Load()

MontaListaImpressoras

End Sub


Private Sub lvImpressoras_DblClick()
cmdSelecionar_Click
End Sub


Private Sub lvImpressoras_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then cmdSelecionar_Click
End Sub
