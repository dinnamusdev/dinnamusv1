VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form InventarioInclusao 
   BackColor       =   &H00DDEEF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Novo Inventario"
   ClientHeight    =   2625
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6750
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2625
   ScaleWidth      =   6750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   4140
      TabIndex        =   4
      Top             =   1920
      Width           =   1740
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   900
      TabIndex        =   3
      Top             =   1920
      Width           =   1740
   End
   Begin VB.TextBox txtRespInvent 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   45
      TabIndex        =   1
      Top             =   1320
      Width           =   4020
   End
   Begin MSDataListLib.DataCombo dcFilial 
      Height          =   315
      Left            =   30
      TabIndex        =   0
      Top             =   495
      Width           =   6285
      _ExtentX        =   11086
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSMask.MaskEdBox dtInicioInv 
      Height          =   330
      Left            =   4140
      TabIndex        =   2
      Top             =   1305
      Width           =   2145
      _ExtentX        =   3784
      _ExtentY        =   582
      _Version        =   393216
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label Label10 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   735
      Left            =   0
      TabIndex        =   8
      Top             =   1830
      Width           =   6705
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Inicio do Inventário"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   4170
      TabIndex        =   7
      Top             =   1050
      Width           =   1560
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Resp. Inventario"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   45
      TabIndex        =   6
      Top             =   1050
      Width           =   1335
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Filial"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   75
      TabIndex        =   5
      Top             =   180
      Width           =   360
   End
End
Attribute VB_Name = "InventarioInclusao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
Unload Me
End Sub


Private Sub cmdOK_Click()

If ValidaDadosForm Then
    Dim nCodigoInventario As Long
    Dim clInventarioIncluir As New clInventario
    With clInventarioIncluir
        .Filial = IIf(IsNumeric(dcFilial.BoundText), dcFilial.BoundText, 0)
        .DataInicio = dtInicioInv
        .Responsavel = txtRespInvent
        .loja = Form1.lojaAtual.Recordset!codigo
         
        nCodigoInventario = Inventario_IncluirDadosInvent_Acao(clInventarioIncluir)
        
        If nCodigoInventario > 0 Then
           .codigo = nCodigoInventario
           .NomeFilial = dcFilial
           Set Inventario.clInventarioEmDigitacao = clInventarioIncluir
           MsgBox "Inventario incluido com sucesso !!!", vbInformation, Me.Caption
           Unload Me
        Else
           MsgBox "Não foi possível incluir o inventário!!!" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, Me.Caption
        End If
    End With
End If
End Sub
Function ValidaDadosForm() As Boolean
On Error GoTo skdjsk

If Not IsNumeric(dcFilial.BoundText) And dcFilial <> "<< Local Padrão >>" Then
   MsgBox "Informe uma filial valida !!!", vbInformation, Me.Caption
   Exit Function
End If
If Len(Trim(txtRespInvent)) = 0 Then
   MsgBox "Informe o nome do Responsável !!!", vbInformation, Me.Caption
   Exit Function
End If

If Not IsDate(dtInicioInv) Then
   MsgBox "Informe uma data Valida!!!!", vbInformation, Me.Caption
   Exit Function
End If

ValidaDadosForm = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
Private Sub Form_Activate()
On Error GoTo sdjskdjsk
           
Define_DataCombo_Filial Me, Form1.lojaAtual.Recordset!codigo
           
            
Exit Sub
sdjskdjsk:
MsgBox Err.Description
            
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"


End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 27 Then Unload Me
End Sub



