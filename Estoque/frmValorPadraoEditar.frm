VERSION 5.00
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmValorPadraoEditarDbcombo 
   BackColor       =   &H00C0FFFF&
   BorderStyle     =   0  'None
   Caption         =   "Edição do valor padrão"
   ClientHeight    =   2940
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10695
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   12
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   HasDC           =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2940
   ScaleWidth      =   10695
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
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
      Left            =   5295
      TabIndex        =   3
      Top             =   2385
      Width           =   1170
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
      Left            =   3990
      TabIndex        =   2
      Top             =   2370
      Width           =   1170
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2295
      Left            =   0
      TabIndex        =   4
      Top             =   -60
      Width           =   10695
      Begin VB.CheckBox chkAtivo 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         Caption         =   "USAR CAMPO?"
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
         Left            =   7365
         TabIndex        =   1
         Top             =   1455
         Width           =   3120
      End
      Begin MSDataListLib.DataCombo dcOpcoesCampo 
         Height          =   480
         Left            =   300
         TabIndex        =   0
         Top             =   1440
         Width           =   6900
         _ExtentX        =   12171
         _ExtentY        =   847
         _Version        =   393216
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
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
         TabIndex        =   7
         Top             =   105
         Width           =   10695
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
      Left            =   -15
      TabIndex        =   5
      Top             =   2250
      Width           =   10725
   End
End
Attribute VB_Name = "frmValorPadraoEditarDbcombo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nomeValorPadrao As String
Public usuario As Long
Public rstDadosValorPadrao As ADODB.Recordset

Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo KJDSKDJ

If MsgBox("Confirma a alteração do valor padrão do campo?", vbQuestion + vbYesNo) = vbYes Then
   Dim NovoValor As String
   
   If rstDadosValorPadrao.Fields("campo_tipo").Value = "numero" And Not IsNumeric(dcOpcoesCampo.BoundText) Then
      NovoValor = 0
   Else
     NovoValor = dcOpcoesCampo.BoundText
   End If
    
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

Private Sub dcOpcoesCampo_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then Unload Me
End Sub

Private Sub Form_Activate()
If Not IniciarUI Then Unload Me
End Sub

Function IniciarUI() As Boolean
On Error GoTo dskdjksj

lblDescricao = "editando campo: " & UCase(rstDadosValorPadrao.Fields("descricao").Value)
chkAtivo.Value = IIf(rstDadosValorPadrao.Fields("ativo").Value, 1, 0)
Dim rstDadosCombo As ADODB.Recordset
Set rstDadosCombo = obter_resultset_ui_combo(rstDadosValorPadrao.Fields("campo").Value, nomeValorPadrao, usuario)
If rstDadosCombo Is Nothing Then Exit Function

CarregarDataCombo _
dcOpcoesCampo, _
rstDadosCombo, _
rstDadosValorPadrao.Fields("ui_componente_combo_query_field_name").Value, _
rstDadosValorPadrao.Fields("ui_componente_combo_query_field_value").Value, _
rstDadosValorPadrao.Fields("valor").Value, True
IniciarUI = True
Exit Function

dskdjksj:
MsgBox Err.Description

End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"

If KeyAscii = 27 Then cmdFechar_Click

End Sub
