VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Begin VB.Form frmNotaFiscalEletronica_DosFiscalRef_NFProduto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Documento Referenciado - NF Produtor"
   ClientHeight    =   4305
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8520
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4305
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
      Left            =   4695
      Picture         =   "frmNotaFiscalEletronica_DosFiscalRef_NFProduto.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   3405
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
      Left            =   2235
      Picture         =   "frmNotaFiscalEletronica_DosFiscalRef_NFProduto.frx":0516
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3405
      Width           =   1470
   End
   Begin VB.Frame framePrincipal 
      Height          =   2865
      Left            =   30
      TabIndex        =   10
      Top             =   375
      Width           =   8445
      Begin VB.TextBox txtDOCFiscal 
         Alignment       =   2  'Center
         DataField       =   "nNF_NFP"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   5520
         MaxLength       =   9
         TabIndex        =   8
         Top             =   2280
         Width           =   1875
      End
      Begin VB.TextBox txtSerie 
         Alignment       =   2  'Center
         DataField       =   "serie_NFP"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3270
         MaxLength       =   3
         TabIndex        =   7
         Top             =   2265
         Width           =   1875
      End
      Begin VB.TextBox txtModNFP 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         DataField       =   "mod_NFP"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   930
         TabIndex        =   6
         Text            =   "04"
         Top             =   2280
         Width           =   1965
      End
      Begin MSDataListLib.DataCombo cbUF 
         DataField       =   "cUF_NFP"
         Height          =   360
         Left            =   915
         TabIndex        =   4
         Top             =   1425
         Width           =   2235
         _ExtentX        =   3942
         _ExtentY        =   635
         _Version        =   393216
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSMask.MaskEdBox mskEmissao 
         DataField       =   "AAMM_NFP"
         Height          =   360
         Left            =   3210
         TabIndex        =   5
         Top             =   1425
         Width           =   1215
         _ExtentX        =   2143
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
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskCNPJ 
         DataField       =   "CNPJ_NFP"
         Height          =   360
         Left            =   900
         TabIndex        =   1
         Top             =   525
         Width           =   2235
         _ExtentX        =   3942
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
      Begin MSMask.MaskEdBox mskCPF 
         DataField       =   "CPF_NFP"
         Height          =   360
         Left            =   3165
         TabIndex        =   2
         Top             =   540
         Width           =   2235
         _ExtentX        =   3942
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
      Begin MSMask.MaskEdBox mskIE 
         DataField       =   "IE_NFP"
         Height          =   360
         Left            =   5445
         TabIndex        =   3
         Top             =   540
         Width           =   2235
         _ExtentX        =   3942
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
         PromptChar      =   "_"
      End
      Begin VB.Label Label11 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "IE (Somente Numeros)"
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
         Left            =   5445
         TabIndex        =   21
         Top             =   285
         Width           =   2235
      End
      Begin VB.Label Label1 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CPF"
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
         Left            =   3165
         TabIndex        =   20
         Top             =   285
         Width           =   2250
      End
      Begin VB.Label Label8 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Num. Doc. Fiscal"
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
         Left            =   5520
         TabIndex        =   17
         Top             =   2025
         Width           =   1875
      End
      Begin VB.Label Label7 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Série Docto Fiscal"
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
         Left            =   3270
         TabIndex        =   16
         Top             =   2010
         Width           =   1890
      End
      Begin VB.Label Label6 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Modelo Doc. Fiscal"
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
         Left            =   930
         TabIndex        =   15
         Top             =   2025
         Width           =   1980
      End
      Begin VB.Label Label5 
         Caption         =   "Formato ( AA/MM )"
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
         Left            =   4485
         TabIndex        =   14
         Top             =   1440
         Width           =   1860
      End
      Begin VB.Label Label4 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "CNPJ"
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
         Left            =   900
         TabIndex        =   13
         Top             =   285
         Width           =   2250
      End
      Begin VB.Label Label3 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Emissão "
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
         Left            =   3225
         TabIndex        =   12
         Top             =   1155
         Width           =   1200
      End
      Begin VB.Label Label2 
         BorderStyle     =   1  'Fixed Single
         Caption         =   "UF"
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
         Left            =   930
         TabIndex        =   11
         Top             =   1185
         Width           =   2205
      End
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DIGITE ABAIXO OS DADOS DA NF Produtor"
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
      TabIndex        =   19
      Top             =   45
      Width           =   8460
   End
   Begin VB.Label Label9 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   915
      Left            =   30
      TabIndex        =   18
      Top             =   3315
      Width           =   8430
   End
End
Attribute VB_Name = "frmNotaFiscalEletronica_DosFiscalRef_NFProduto"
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

Dim bValidouID As Boolean
If Len(Trim(Replace(Replace(Replace(mskCNPJ, ".", ""), "-", ""), "/", ""))) > 0 Then
    If Not CNPJ_Validar(Replace(Replace(Replace(mskCNPJ, ".", ""), "-", ""), "/", "")) Then
       MsgBox "CNPJ inválido", vbExclamation
       'ValidouID = True
       Exit Function
    Else
        bValidouID = True
    End If
End If

If Trim(txtModNFP) <> "01" And Trim(txtModNFP) <> "04" Then
    MsgBox "Modelo inválido (01 NFe / 04 - NFe Produtor)"
    Exit Function
End If

'If Not bValidouID Or Len(Trim(Replace(Replace(mskCPF, ".", ""), "-", ""))) > 0 Then
If Len(Trim(Replace(Replace(mskCPF, ".", ""), "-", ""))) > 0 Then
    If Not CPF_Validar(Replace(Replace(mskCPF, ".", ""), "-", "")) Then
       MsgBox "CPF inválido", vbExclamation
       'bValidouID = True
       Exit Function
    Else
       bValidouID = True
    End If
End If

If Not bValidouID Then
  MsgBox "É Obrigatório a identificação do emitente(CPF e/ou CNPJ)", vbExclamation
  Exit Function
End If

If Len(Trim(txtDOCFiscal)) = 0 Then
    MsgBox "Número do Documento fiscal obrigatório", vbExclamation
    Exit Function
End If
'End If


Dim vrDados As Variant
vrDados = Split(mskEmissao, "/")

Dim cData As String

cData = "01/" & vrDados(1) & "/" & vrDados(0)

If UBound(vrDados) > 0 Then
   If CInt(vrDados(1)) < 0 Or CInt(vrDados(1)) > 12 Then
      MsgBox "Mês da Emissão inválido", vbExclamation
      Exit Function
   End If
   
   If CInt(vrDados(0)) > CInt(Format(date, "YY")) Then
      MsgBox "Ano da emissão superior a data atual", vbExclamation
      Exit Function
   End If
Else
   MsgBox "Emissão inválida", vbExclamation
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

Private Sub MaskEdBox2_Change()

End Sub

Private Sub mskCNPJ_GotFocus()
mskCNPJ.Mask = "99.999.999/9999-99"
End Sub

Private Sub mskCNPJ_LostFocus()
mskCNPJ.Mask = ""
End Sub

Private Sub mskCPF_GotFocus()
mskCPF.Mask = "999.999.999-99"
End Sub

Private Sub mskCPF_LostFocus()
mskCPF.Mask = ""
End Sub

Private Sub mskEmissao_GotFocus()
mskEmissao.Mask = "99/99"
End Sub

Function IniciarUI() As Boolean
On Error GoTo skdskjd

Set cbUF.RowSource = getDaoNFE.GerarResultSet("select codigo,nome from cep_uf order by nome")
cbUF.ListField = "nome"
cbUF.BoundColumn = "codigo"

Set rstDoc = NFE_Doc_Ref_ListaDoc(CodigoNFEDOCRef)

If CodigoNFEDOCRef = 0 Then
    rstDoc.AddNew
End If

If Not Iniciar_Campos Then Exit Function

mskCNPJ.SetFocus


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

Private Sub mskIE_LostFocus()
'   If Trim(mskIE) <> "ISENTO" Then
      mskIE = DeixarSomenteNumero(mskIE)
'   End If
'End If
End Sub

Private Sub txtDOCFiscal_LostFocus()
cmdOK.SetFocus
End Sub

Private Sub txtSerie_LostFocus()
If Len(Trim(txtSerie)) = 0 Then
    txtSerie = "0"
End If
End Sub
