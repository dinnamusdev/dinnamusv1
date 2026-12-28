VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmNotaFiscalCidada 
   BorderStyle     =   0  'None
   ClientHeight    =   3900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6195
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   3900
   ScaleWidth      =   6195
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H0080C0FF&
      Caption         =   "CONSUMIDOR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1815
      Left            =   60
      TabIndex        =   5
      Top             =   1200
      Width           =   6135
      Begin VB.CommandButton cmdOK 
         Caption         =   "&OK"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   4935
         TabIndex        =   4
         Top             =   1260
         Width           =   1065
      End
      Begin VB.TextBox txtNome 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   930
         MaxLength       =   30
         TabIndex        =   3
         Top             =   1260
         Width           =   3990
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H0080C0FF&
         Caption         =   "Documento"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   750
         Left            =   120
         TabIndex        =   6
         Top             =   285
         Width           =   4200
         Begin MSMask.MaskEdBox mskDoc 
            Height          =   465
            Left            =   1845
            TabIndex        =   2
            Top             =   195
            Width           =   2145
            _ExtentX        =   3784
            _ExtentY        =   820
            _Version        =   393216
            BackColor       =   16777215
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            PromptChar      =   "_"
         End
         Begin VB.OptionButton opCNPJ 
            BackColor       =   &H0080C0FF&
            Caption         =   "CNPJ"
            Height          =   195
            Left            =   1005
            TabIndex        =   1
            Top             =   345
            Width           =   1170
         End
         Begin VB.OptionButton opCPF 
            BackColor       =   &H0080C0FF&
            Caption         =   "CPF"
            Height          =   195
            Left            =   195
            TabIndex        =   0
            Top             =   360
            Value           =   -1  'True
            Width           =   1080
         End
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "NOME"
         Height          =   315
         Left            =   150
         TabIndex        =   7
         Top             =   1275
         Width           =   765
      End
   End
   Begin VB.Image Image1 
      Height          =   3945
      Left            =   -15
      Picture         =   "frmNotaFiscalCidada.frx":0000
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   6180
   End
End
Attribute VB_Name = "frmNotaFiscalCidada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public NFC_TipoCli As String
Public NFC_NomeCliente As String
Public NFC_DOC As String
Private Sub Command1_Click()

End Sub

Private Sub cmdOK_Click()
On Error GoTo skdjskjk
Dim cDoc As String
cDoc = TratarDocumento(mskDoc)

If opCPF.Value Then
   If Not CPF_Validar(cDoc) Then
      MsgBox "CPF inválido. Corrija e tente novamente", vbExclamation
      'mskDoc.Mask = ""
      'cDoc = ""
      mskDoc_GotFocus
      Exit Sub
   End If
Else
   If Not CNPJ_Validar(cDoc) Then
      MsgBox "CNPJ inválido. Corrija e tente novamente", vbExclamation
      'mskDoc.Mask = ""
      'cDoc = ""
      mskDoc_GotFocus
      Exit Sub
   End If

End If

NotaFiscalCidadao_DOC = TratarDocumento(mskDoc)
NotaFiscalCidadao_Nome = txtNome
Unload Me

Exit Sub
skdjskjk:
MsgBox Err.Description

End Sub

Private Sub Form_Activate()
On Error GoTo skdjskj

If Len(Trim(NFC_NomeCliente)) > 0 Then
    txtNome = NFC_NomeCliente
    
    If NFC_TipoCli = "F" Then
       opCPF.Value = True
    Else
       opCNPJ.Value = True
    End If
    mskDoc.Mask = ""
    mskDoc = Format(NFC_DOC, IIf(NFC_TipoCli = "F", "@@@.@@@.@@@-@@", "@@.@@@.@@@/@@@@-@@"))
    
    cmdOK.SetFocus
Else
   mskDoc.Mask = ""
   mskDoc = ""
   txtNome = ""
   opCPF.SetFocus
End If



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
ElseIf KeyAscii = 27 Then
    Unload Me
End If


End Sub

Private Sub mskDoc_GotFocus()
On Error GoTo jdskjdk
mskDoc.Mask = ""


If opCPF.Value Then
   mskDoc.Mask = "999.999.999-99"
Else
   mskDoc.Mask = "99.999.999/9999-99"
End If
mskDoc.BackColor = &HC0FFFF
mskDoc.SelStart = 0
mskDoc.SelLength = Len(mskDoc)
Exit Sub
jdskjdk:
MsgBox Err.Description
End Sub

Private Sub mskDoc_KeyPress(KeyAscii As Integer)
On Error GoTo sdkjsjkk
If KeyAscii = 13 Then
    Dim cDoc As String
    mskDoc.BackColor = &HFFFFFF
    
    cDoc = TratarDocumento(mskDoc)
    
    If opCPF.Value Then
       If Not CPF_Validar(cDoc) Then
          MsgBox "CPF inválido. Corrija e tente novamente", vbExclamation
          mskDoc_GotFocus
          Exit Sub
       End If
    Else
       If Not CNPJ_Validar(cDoc) Then
          MsgBox "CNPJ inválido. Corrija e tente novamente", vbExclamation
          mskDoc_GotFocus
          Exit Sub
       End If
    
    End If
    
    If Len(Trim(NFC_DOC)) = 0 Or TratarDocumento(mskDoc) <> TratarDocumento(NFC_DOC) Then
        Dim rstDados As New ADODB.Recordset
        Set rstDados = NotaFiscalCidada_PesquisarContribuinte(cDoc)
        If rstDados.RecordCount > 0 Then
            txtNome = rstDados.Fields("nome").Value
        Else
            txtNome = ""
        End If
    End If
    
End If
Exit Sub
sdkjsjkk:
MsgBox Err.Description

End Sub

Private Sub txtNome_GotFocus()
txtNome.BackColor = &HC0FFFF
End Sub

Private Sub txtNome_LostFocus()
txtNome.BackColor = &HFFFFFF
End Sub


Function TratarDocumento(cDoc) As String
TratarDocumento = Replace(Replace(Replace(cDoc, ".", ""), "-", ""), "/", "")
End Function


