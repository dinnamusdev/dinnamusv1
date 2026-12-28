VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmValorPadraoEditarTextfield 
   BorderStyle     =   0  'None
   ClientHeight    =   3030
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10740
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3030
   ScaleWidth      =   10740
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   2295
      Left            =   15
      TabIndex        =   4
      Top             =   0
      Width           =   10695
      Begin MSMask.MaskEdBox mskCampo 
         Height          =   420
         Left            =   300
         TabIndex        =   0
         Top             =   1455
         Width           =   7380
         _ExtentX        =   13018
         _ExtentY        =   741
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.CheckBox chkAtivo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "USAR CAMPO ?"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   345
         Left            =   7800
         TabIndex        =   1
         Top             =   1455
         Width           =   2715
      End
      Begin VB.Label lblDescricao 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   270
         TabIndex        =   6
         Top             =   645
         Width           =   10230
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "EDIÇÃO DE VALOR PADRÃO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   450
         Left            =   15
         TabIndex        =   5
         Top             =   105
         Width           =   10695
      End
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
      Height          =   435
      Left            =   4005
      TabIndex        =   2
      Top             =   2430
      Width           =   1170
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
      Height          =   420
      Left            =   5310
      TabIndex        =   3
      Top             =   2445
      Width           =   1170
   End
   Begin VB.Label Label1 
      BackColor       =   &H00000000&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   660
      Left            =   0
      TabIndex        =   7
      Top             =   2310
      Width           =   10725
   End
End
Attribute VB_Name = "frmValorPadraoEditarTextfield"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nomeValorPadrao As String
Public usuario As Long
Public rstDadosValorPadrao As ADODB.Recordset
Private tamanhoMaximo As Integer
Private bIniciarUI As Boolean

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo KJDSKDJ
If Not validarCampo() Then Exit Sub

If MsgBox("Confirma a alteração do valor padrão do campo?", vbQuestion + vbYesNo) = vbYes Then

   Dim NovoValor As String
   
   NovoValor = mskCampo.Text
    
   If alterar_valor_padrao_usuario(nomeValorPadrao, rstDadosValorPadrao.Fields("id_cad_prod_val_pdr_det").Value, NovoValor, IIf(chkAtivo.Value = 1, True, False), usuario) Then
      MsgBox "Valor padrão alterado com sucesso", vbInformation
      Unload Me
   Else
     MsgBox "Não foi possível alterar o valor padrão desse campo", vbExclamation
   End If
End If

Exit Sub
KJDSKDJ:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
bIniciarUI = IniciarUI
If Not bIniciarUI Then Unload Me
End Sub

Function IniciarUI() As Boolean
On Error GoTo dskdjksj
bIniciarUI = False
lblDescricao = "editando campo : " & UCase(rstDadosValorPadrao.Fields("descricao").Value)

chkAtivo.Value = IIf(rstDadosValorPadrao.Fields("ativo").Value, 1, 0)

If Not IsNull(rstDadosValorPadrao.Fields("ui_componente_mascara").Value) Then
    mskCampo.Mask = rstDadosValorPadrao.Fields("ui_componente_mascara").Value
End If

mskCampo = IIf(IsNull(rstDadosValorPadrao.Fields("valor").Value), "", rstDadosValorPadrao.Fields("valor").Value)

tamanhoMaximo = IIf(IsNull(rstDadosValorPadrao.Fields("ui_componente_tam").Value), 100, rstDadosValorPadrao.Fields("ui_componente_tam").Value)

mskCampo.SetFocus

 IniciarUI = True


Exit Function

dskdjksj:
MsgBox Err.Description

End Function



Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"

If KeyAscii = 27 Then cmdFechar_Click

End Sub

Private Sub mskCampo_Change()
On Error GoTo skdjskjdk

If bIniciarUI Then
If Len(Trim(mskCampo)) > tamanhoMaximo Then
   mskCampo = Mid(mskCampo, 1, tamanhoMaximo)
   MsgBox "O tamanho máximo do campo (" & tamanhoMaximo & ") foi atingindo", vbExclamation
End If
End If
Exit Sub
skdjskjdk:
MsgBox Err.Description
End Sub

Private Function validarCampo() As Boolean
On Error GoTo sdksj

If (rstDadosValorPadrao.Fields("campo_tipo").Value = "numero" And Not IsNumeric(mskCampo)) Or _
(rstDadosValorPadrao.Fields("campo_tipo").Value = "data" And Not IsDate(mskCampo)) Then
   MsgBox "O valor informado no campo não confere com o tipo de informação esperada (" & rstDadosValorPadrao.Fields("campo_tipo").Value & ")", vbExclamation
   Exit Function
End If
    

validarCampo = True

Exit Function
sdksj:
MsgBox Err.Description
End Function
