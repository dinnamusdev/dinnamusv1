VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmCapturaValores 
   BackColor       =   &H00BDD0D0&
   BorderStyle     =   0  'None
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4530
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   3600
   ScaleWidth      =   4530
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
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
      Height          =   315
      Left            =   225
      TabIndex        =   7
      Top             =   3090
      Width           =   1200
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
      Height          =   315
      Left            =   1530
      TabIndex        =   6
      Top             =   3090
      Width           =   1200
   End
   Begin VB.Frame Frame1 
      Caption         =   "Digite abaixo:"
      Height          =   2265
      Left            =   105
      TabIndex        =   2
      Top             =   675
      Width           =   4320
      Begin MSMask.MaskEdBox mskCampo 
         Height          =   405
         Index           =   0
         Left            =   390
         TabIndex        =   3
         Top             =   840
         Visible         =   0   'False
         Width           =   2115
         _ExtentX        =   3731
         _ExtentY        =   714
         _Version        =   393216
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
      Begin VB.Label lblTexto 
         AutoSize        =   -1  'True
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Index           =   0
         Left            =   150
         TabIndex        =   4
         Top             =   855
         Visible         =   0   'False
         Width           =   150
      End
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   45
      Picture         =   "frmCapturaValores.frx":0000
      Top             =   0
      Width           =   480
   End
   Begin VB.Label lblRodape 
      BackColor       =   &H0080FFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   105
      TabIndex        =   1
      Top             =   2925
      Width           =   4320
   End
   Begin VB.Label lblTitulo 
      BackColor       =   &H00000000&
      Caption         =   "TESTE DE MENSAGEM"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   600
      Left            =   675
      TabIndex        =   0
      Top             =   0
      Width           =   4230
   End
   Begin VB.Label Label1 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   4335
   End
End
Attribute VB_Name = "frmCapturaValores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public bJaExecutou_FormActive As Boolean
 
 

Private Sub cmdFechar_Click()
On Error GoTo sdkjsk

Set cl_CamposCapturados = New Collection

Unload Me

Exit Sub
sdkjsk:
MsgBox Err.Description
End Sub

Private Function ValidarValoresCampo(nIndex As Integer) As Boolean
On Error GoTo skdjskj


If cl_TiposCampos(nIndex + 1) = "DATA" Then
   If Not IsDate(mskCampo(nIndex)) Then
      MsgBox "Data informada inválida", vbInformation
      LimparCampo nIndex, "01/01/01"
      mskCampo(nIndex).SetFocus
      Exit Function
   End If
ElseIf cl_TiposCampos(nIndex + 1) = "VALOR" Then
       If Not IsNumeric(mskCampo(nIndex)) Then
          MsgBox "Valor informado inválido", vbInformation
          LimparCampo nIndex, 0
          Exit Function
       End If
End If

ValidarValoresCampo = True


Exit Function
skdjskj:
MsgBox Err.Description
End Function
Private Function PreparaValoresParaRetorno() As Boolean
On Error GoTo skdjskj



Set cl_CamposCapturados = New Collection

For i = 0 To mskCampo.Count - 1
    If Not ValidarValoresCampo(CInt(i)) Then Exit Function
    cl_CamposCapturados.Add mskCampo(i).Text
Next

PreparaValoresParaRetorno = True


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub cmdSelecionar_Click()
On Error GoTo sdjskdjk

If PreparaValoresParaRetorno() Then
   Unload Me
End If



Exit Sub
sdjskdjk:
MsgBox Err.Description

End Sub

Private Sub cmdSelecionar_MouseEnter()
            MsgBox "teste"
End Sub

Private Sub Form_Activate()
On Error GoTo SDJSKJDK

  Dim i As Integer
  Dim nContaCampos As Integer
  Dim nContaLabel As Integer
  Dim nTop As Integer
  Dim vrDadosFormato As Variant
  
  mskCampo(0).Text = "0"
  nContaCampos = 0
  nContaLabel = 0
  nTop = 750
  
  For i = 1 To cl_CamposCapturar.Count
    If cl_CamposCapturar(i) Like "%*%" Then
        
        If nContaCampos > 0 Then
            Load mskCampo(nContaCampos)
        End If
        
        With mskCampo(nContaCampos)
          .Visible = True
          .Top = nTop
          vrDadosFormato = Split(cl_CamposCapturar(i), "%")
          If Len(Trim(vrDadosFormato(1))) > 0 Then
             .Format = vrDadosFormato(1)
          Else
             .Format = ""
          End If
          If Len(Trim(vrDadosFormato(2))) > 0 Then
             .Mask = vrDadosFormato(2)
          Else
              .Mask = ""
          End If
                    
          .TabIndex = i
          .Text = vrDadosFormato(3)
          If i > 1 And lblTexto(lblTexto.Count - 1).Top = nTop Then
             .Left = lblTexto(lblTexto.Count - 1).Left + lblTexto(lblTexto.Count - 1).Width + 100
          End If
          
          cl_TiposCampos.Add vrDadosFormato(4)
          
        End With
        If mskCampo(mskCampo.Count - 1).Left + mskCampo(mskCampo.Count - 1).Width > frmCapturaValores.Width Then
           AjustarLayout_Form (mskCampo(mskCampo.Count - 1).Left + mskCampo(mskCampo.Count - 1).Width)
        End If
        nContaCampos = nContaCampos + 1
    ElseIf cl_CamposCapturar(i) = vbCrLf Then
            nTop = nTop + mskCampo(0).Height + 100
        
    Else
        If nContaLabel > 0 Then
           Load lblTexto(nContaLabel)
        End If
        With lblTexto(nContaLabel)
          .Caption = cl_CamposCapturar(i)
          .Visible = True
          .Top = nTop
          If i > 1 And mskCampo(mskCampo.Count - 1).Top = nTop Then
             .Left = mskCampo(mskCampo.Count - 1).Left + mskCampo(mskCampo.Count - 1).Width + 100
          End If
        End With
        nContaLabel = nContaLabel + 1
    End If
    cmdSelecionar.TabIndex = i + 1
    cmdFechar.TabIndex = i + 2
    
    
  Next i
  mskCampo(0).SetFocus

Exit Sub
SDJSKJDK:
MsgBox Err.Description
Resume Next
End Sub

Sub AjustarLayout_Form(nWidth As Long)
On Error GoTo skdjsk

frmCapturaValores.Width = nWidth + 400



Exit Sub
skdjsk:
MsgBox Err.Description
End Sub
Private Sub tmpMask_Change()
        MsgBox "teste"
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo sdjsk

If KeyAscii = 27 Then
   cmdFechar_Click
ElseIf KeyAscii = 13 Then
        SendKeys "{tab}"
End If
Exit Sub
sdjsk:
MsgBox Err.Description
End Sub

Private Sub Form_Resize()
On Error GoTo sdjskj

    lblTitulo.Width = Me.Width
    lblRodape.Width = Me.Width - 200
    Frame1.Width = Me.Width - 200
    Label1.Width = Me.Width
    
Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Private Sub isButton1_Click()

End Sub

Private Sub mskCampo_GotFocus(Index As Integer)
On Error GoTo sdjskj


mskCampo(Index).SelStart = 0
mskCampo(Index).SelLength = Len(mskCampo(Index))

Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Private Sub mskCampo_LostFocus(Index As Integer)
On Error GoTo sdjskj

If Not ValidarValoresCampo(Index) Then
    mskCampo(Index).SetFocus
End If

Exit Sub
sdjskj:
MsgBox Err.Description
End Sub

Sub LimparCampo(nIndice As Integer, cValor As String)
On Error GoTo skdjskj

Dim cMascara As String
cMascara = mskCampo(nIndice).Mask
mskCampo(nIndice).Mask = ""
mskCampo(nIndice) = cValor
mskCampo(nIndice).Mask = cMascara

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
