VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmNotaFiscalEletronica_DosFiscalRef_CF 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Documento Referenciado - Cupom Fiscal"
   ClientHeight    =   3240
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8520
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3240
   ScaleWidth      =   8520
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCAncelar 
      Caption         =   "&CANCELAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   4710
      Picture         =   "frmNotaFiscalEletronica_DosFiscalRef_CF.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2370
      Width           =   1470
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   2250
      Picture         =   "frmNotaFiscalEletronica_DosFiscalRef_CF.frx":0516
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   2370
      Width           =   1470
   End
   Begin VB.Frame framePrincipal 
      Height          =   1875
      Left            =   30
      TabIndex        =   5
      Top             =   375
      Width           =   8445
      Begin MSDataListLib.DataCombo cbModelo 
         DataField       =   "mod_ECF"
         Height          =   315
         Left            =   1050
         TabIndex        =   1
         Top             =   855
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         Text            =   ""
      End
      Begin MSMask.MaskEdBox mskECF 
         DataField       =   "nECF_ECF"
         Height          =   360
         Left            =   3930
         TabIndex        =   2
         Top             =   870
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   635
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox mskCOO 
         DataField       =   "nCOO_ECF"
         Height          =   360
         Left            =   6105
         TabIndex        =   3
         Top             =   900
         Width           =   885
         _ExtentX        =   1561
         _ExtentY        =   635
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin VB.Label Label4 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MODELO DOCUMENTO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1050
         TabIndex        =   8
         Top             =   615
         Width           =   2235
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "NUMERO COO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   5685
         TabIndex        =   7
         Top             =   585
         Width           =   1860
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "NRO ORDEM ECF"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3390
         TabIndex        =   6
         Top             =   600
         Width           =   2205
      End
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DIGITE ABAIXO OS DADOS DO CUPOM FISCAL"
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
      Left            =   45
      TabIndex        =   10
      Top             =   45
      Width           =   8460
   End
   Begin VB.Label Label9 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   915
      Left            =   45
      TabIndex        =   9
      Top             =   2280
      Width           =   8430
   End
End
Attribute VB_Name = "frmNotaFiscalEletronica_DosFiscalRef_CF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public CodigoNFE As Double
Private rstDoc As New ADODB.Recordset
Public CodigoNFEDOCRef As Double
Private bFormaActive As Boolean

Private Sub Command1_Click()

End Sub

Private Sub cmdCAncelar_Click()
On Error GoTo skdjskd

'If MsgBox("Confirma a gravação dos dados ?", vbQuestion + vbYesNo) = vbYes Then
 rstDoc.CancelBatch adAffectCurrent
 Unload Me
'End If



Exit Sub
skdjskd:
MsgBox Err.Description

End Sub

Private Sub cmdOK_Click()
On Error GoTo skdjskd

If Not ValidarCampos Then
   Exit Sub
End If

If AtualizarCampos(Me, rstDoc, "FramePrincipal") Then
    If MsgBox("Confirma a gravação dos dados ?", vbQuestion + vbYesNo) = vbYes Then
       If CodigoNFEDOCRef = 0 Then
           rstDoc.Fields("CodigoNFEDOCRef").Value = getDaoNFE().GerarNovoCodigoTabela(getDaoNFE().GetObjetoConexao, "NFE_DOC_FISCAL_REF")
           rstDoc.Fields("codigonfe").Value = CodigoNFE
       End If
       rstDoc.UpdateBatch adAffectCurrent
       Unload Me
    End If
Else
    MsgBox "Não foi possível gravar os dados", vbExclamation
End If

Exit Sub
skdjskd:
MsgBox Err.Description
End Sub
'Private Function TratarCampos() As Boolean

Private Function ValidarCampos() As Boolean
On Error GoTo skdjskj

If Len(Trim(mskCOO)) <> 6 Then
    MsgBox "O CODIGO COO INVÁLIDO (6 CARACTERES) ", vbExclamation
    Exit Function
End If

If Len(Trim(mskECF)) <> 3 Then
    MsgBox "O NÚMERO DO ECF INVÁLIDO (3 CARACTERES)", vbExclamation
    Exit Function
End If

ValidarCampos = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub Command2_Click()

End Sub

Private Sub Form_Activate()
If Not bFormaActive Then
   If IniciarUI Then
      bFormaActive = False
   Else
     Unload Me
   End If
End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub

Private Sub mskChaveDeAcesso_GotFocus()
mskChaveDeAcesso.Mask = "9999.9999.9999.9999.9999.9999.9999.9999.9999.9999.9999"
End Sub

Private Sub mskChaveDeAcesso_LostFocus()
mskChaveDeAcesso.Mask = ""
End Sub

Private Sub mskCNPJ_GotFocus()
mskCNPJ.Mask = "99.999.999/9999-99"
End Sub

Private Sub mskCNPJ_LostFocus()
mskCNPJ.Mask = ""
End Sub

Private Sub mskEmissao_GotFocus()
mskEmissao.Mask = "99/99"
End Sub

Function IniciarUI() As Boolean
On Error GoTo skdskjd

 
Set cbModelo.RowSource = getDaoNFE().GerarResultSet("SELECT '2A' MODELO UNION SELECT '2B' UNION  SELECT '2C'")
cbModelo.ListField = "MODELO"
cbModelo.BoundColumn = "MODELO"
 
Set rstDoc = NFE_Doc_Ref_ListaDoc(CodigoNFEDOCRef)

If CodigoNFEDOCRef = 0 Then
    rstDoc.AddNew
End If

If Not Iniciar_Campos Then Exit Function

cbModelo.SetFocus


IniciarUI = True
Exit Function
skdskjd:
MsgBox Err.Description
Resume Next
End Function
Function Iniciar_Campos() As Boolean
On Error GoTo dkjskdj

Iniciar_Campos = SetarDataSourceCampos(Me, rstDoc, "framePrincipal")

Exit Function
dkjskdj:
MsgBox Err.Description
End Function

Private Sub mskEmissao_LostFocus()
mskEmissao.Mask = ""
End Sub

Private Sub txtDOCFiscal_LostFocus()
cmdOK.SetFocus
End Sub

Private Sub txtSerie_LostFocus()
If Len(Trim(txtSerie)) = 0 Then
    txtSerie = "0"
End If
End Sub

Private Sub mskCOO_GotFocus()
mskCOO.Mask = "999999"

End Sub

Private Sub mskCOO_LostFocus()
mskCOO.Mask = ""
cmdOK.SetFocus
End Sub

Private Sub mskECF_GotFocus()
mskECF.Mask = "999"
End Sub

Private Sub mskECF_LostFocus()
mskECF.Mask = ""

End Sub
