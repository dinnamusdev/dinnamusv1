VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmBI_Campos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Dimensões"
   ClientHeight    =   3015
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   2415
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3015
   ScaleWidth      =   2415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   1215
      TabIndex        =   3
      Top             =   2325
      Width           =   960
   End
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "Confirmar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   105
      TabIndex        =   2
      Top             =   2325
      Width           =   960
   End
   Begin MSComCtl2.UpDown UpDown1 
      Height          =   1035
      Left            =   2115
      TabIndex        =   1
      Top             =   420
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   1826
      _Version        =   393216
      Enabled         =   -1  'True
   End
   Begin VB.ListBox lstCamposDisponiveis 
      Height          =   2085
      ItemData        =   "frmBI_Campos.frx":0000
      Left            =   30
      List            =   "frmBI_Campos.frx":000D
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   45
      Width           =   2040
   End
End
Attribute VB_Name = "frmBI_Campos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CamposGroupBy_Atual  As String
Public OK As Boolean
Public cCamposMarcados As String
Public rstTemplate As ADODB.Recordset
Public rstQueryPrincipal As ADODB.Recordset
Public cCamposExcluidos As String

Function InicializarLista_UI() As Boolean
On Error GoTo jskdjsk
Dim vrCamposMarcados As Variant
Dim cNomeCampoMarcado As String
Dim nPos As Integer
lstCamposDisponiveis.Clear

vrCamposMarcados = Split(cCamposMarcados, ",")

For i = 0 To UBound(vrCamposMarcados)

     cNomeCampoMarcado = RTrim(LTrim(vrCamposMarcados(i)))
     
     nPos = InStr(cNomeCampoMarcado, " ")
     
     If nPos > 0 Then
        cNomeCampoMarcado = Mid(cNomeCampoMarcado, nPos + 1, Len(cNomeCampoMarcado) - nPos)
     End If
     
     lstCamposDisponiveis.AddItem cNomeCampoMarcado
     
     lstCamposDisponiveis.Selected(lstCamposDisponiveis.ListCount - 1) = True
     
Next

For i = 0 To rstQueryPrincipal.Fields.Count - 1
    If Not UCase(cCamposMarcados & cCamposExcluidos) Like "*" & UCase(rstQueryPrincipal.Fields(i).Name & "*") Then
        
       lstCamposDisponiveis.AddItem rstQueryPrincipal.Fields(i).Name
    End If
Next

InicializarLista_UI = True

Exit Function
jskdjsk:
MsgBox Err.Description
End Function

Private Sub cmdCancelar_Click()
Unload Me
End Sub

Private Sub cmdConfirmar_Click()
On Error GoTo skdjskj

frmBI.txtCampo = ""
Dim cNomeCampo As String
Dim cNomesCamposCompletos As String
Dim cNomesCamposUI As String
Dim nTotalCamposSelecionados As Integer
For i = 0 To lstCamposDisponiveis.ListCount - 1
    If lstCamposDisponiveis.Selected(i) Then
       nTotalCamposSelecionados = nTotalCamposSelecionados + 1
       cNomeCampo = lstCamposDisponiveis.List(i)
       cNomesCamposUI = cNomesCamposUI & IIf(Len(Trim(cNomesCamposUI)) > 0, ",", "") & cNomeCampo
       cNomesCamposCompletos = cNomesCamposCompletos & IIf(Len(Trim(cNomesCamposCompletos)) > 0, ",", "") & BI_PegarNomeCompletoCampo(rstTemplate.Fields("QueryPrincipal").Value, cNomeCampo)
    End If
Next

If nTotalCamposSelecionados > 4 Then
    MsgBox "FOI SELECIONADO UM NÚMERO SUPERIOR AO PERMITIDO (4)", vbInformation, "NÚMERO MÁXIMO DE DIMENSÕES EXCEDIDO"
    Exit Sub
Else
    If Len(Trim(cNomesCamposUI)) > 0 Then
        frmBI.txtCampo = cNomesCamposUI
        'rstTemplate.Fields("CamposGroupBy").Value = cNomesCamposCompletos
        'rstTemplate.UpdateBatch adAffectCurrent
        CamposGroupBy_Atual = cNomesCamposCompletos
        OK = True
        Unload Me
    Else
        MsgBox "Não foi selecionado nenhum dimensões", vbExclamation
    End If
End If




Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo sdkjsjk

OK = False

If Not InicializarLista_UI() Then Unload Me


Exit Sub
sdkjsjk:
MsgBox Err.Description
End Sub

 

Private Sub UpDown1_DownClick()
On Error GoTo dkjsdkj


      If lstCamposDisponiveis.ListCount - 1 = lstCamposDisponiveis.ListIndex Then Exit Sub
      'save items text and items indexvalue
      sText = lstCamposDisponiveis.List(lstCamposDisponiveis.ListIndex)
      iIndex = lstCamposDisponiveis.ListIndex
      'remove item
      lstCamposDisponiveis.RemoveItem lstCamposDisponiveis.ListIndex
      'place item back on new position
      lstCamposDisponiveis.AddItem sText, iIndex + 1
      'if you keep that item selected
      'you can keep moving it by pressing cmdDown
      lstCamposDisponiveis.Selected(iIndex + 1) = True
   'End If
Exit Sub
dkjsdkj:
MsgBox Err.Description
End Sub

Private Sub UpDown1_UpClick()
On Error GoTo dkjsdkj
   Dim sText As String
   Dim iIndex As Integer
   'check: only proceed if there is a selected item
   
'   If lstCamposDisponiveis.SelCount = 1 Then
      'index 0 is top item which can't be moved <strong class="highlight">up</strong>!
      If lstCamposDisponiveis.ListIndex = 0 Then Exit Sub
      'save items text and items indexvalue
      sText = lstCamposDisponiveis.List(lstCamposDisponiveis.ListIndex)
      iIndex = lstCamposDisponiveis.ListIndex
      'remove item
      lstCamposDisponiveis.RemoveItem lstCamposDisponiveis.ListIndex
      'place item back on new position
      lstCamposDisponiveis.AddItem sText, iIndex - 1
      'if you keep that item selected
      'you can keep moving it by pressing cmdUp
      lstCamposDisponiveis.Selected(iIndex - 1) = True
 '  End If
Exit Sub
dkjsdkj:
MsgBox Err.Description
End Sub


