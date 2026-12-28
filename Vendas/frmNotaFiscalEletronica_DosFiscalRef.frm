VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Begin VB.Form frmNotaFiscalEletronica_DosFiscalRef 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "NFe- Documento Fiscal Referenciado"
   ClientHeight    =   9375
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9840
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9375
   ScaleWidth      =   9840
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAddCTe 
      Caption         =   "CTe"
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
      Left            =   4020
      TabIndex        =   13
      Top             =   2700
      Width           =   1590
   End
   Begin VB.CommandButton Command1 
      Caption         =   "NF 1/1a"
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
      Left            =   7815
      TabIndex        =   12
      Top             =   2700
      Width           =   1890
   End
   Begin VB.PictureBox Picture1 
      Height          =   2160
      Left            =   90
      Picture         =   "frmNotaFiscalEletronica_DosFiscalRef.frx":0000
      ScaleHeight     =   2100
      ScaleWidth      =   1980
      TabIndex        =   9
      Top             =   75
      Width           =   2040
   End
   Begin VB.CommandButton cmdAdCF 
      Caption         =   "Cupom Fiscal"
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
      Left            =   1950
      TabIndex        =   3
      Top             =   2700
      Width           =   1905
   End
   Begin VB.CommandButton cmdAddNFP 
      Caption         =   "NF Produtor"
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
      Left            =   5760
      TabIndex        =   2
      Top             =   2700
      Width           =   1890
   End
   Begin VB.CommandButton cmdAddNFE 
      Caption         =   "NFe ou CFe"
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
      Left            =   150
      TabIndex        =   1
      Top             =   2700
      Width           =   1650
   End
   Begin VB.Frame Frame1 
      Caption         =   "DOC FISCAIS REF"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5865
      Left            =   60
      TabIndex        =   0
      Top             =   3420
      Width           =   9780
      Begin VB.CommandButton cmdEditar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Editar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   2880
         Picture         =   "frmNotaFiscalEletronica_DosFiscalRef.frx":D7E2
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   4710
         Width           =   1455
      End
      Begin VB.CommandButton cmdCancelar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Remover"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   5505
         Picture         =   "frmNotaFiscalEletronica_DosFiscalRef.frx":DD6A
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   4695
         Width           =   1455
      End
      Begin MSDataGridLib.DataGrid dbgDocRef 
         Height          =   4140
         Left            =   210
         TabIndex        =   4
         Top             =   345
         Width           =   9390
         _ExtentX        =   16563
         _ExtentY        =   7303
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   19
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   "Tipo"
            Caption         =   "Tipo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "identificacao"
            Caption         =   "Identificação"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               ColumnWidth     =   3135,118
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   5564,977
            EndProperty
         EndProperty
      End
      Begin VB.Label Label24 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1200
         Left            =   195
         TabIndex        =   8
         Top             =   4530
         Width           =   9420
      End
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2145
      Left            =   2160
      MultiLine       =   -1  'True
      TabIndex        =   5
      Text            =   "frmNotaFiscalEletronica_DosFiscalRef.frx":E1B1
      Top             =   75
      Width           =   7605
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "DESEJA INFORMAR QUAL DOS ITEM(S) ABAIXO:"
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
      Height          =   240
      Left            =   90
      TabIndex        =   11
      Top             =   2400
      Width           =   9645
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1005
      Left            =   60
      TabIndex        =   10
      Top             =   2370
      Width           =   9705
   End
End
Attribute VB_Name = "frmNotaFiscalEletronica_DosFiscalRef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public idDocRef As Double
Public CodigoNFE As Double
Public bFormActive As Boolean

Private Sub cmdAdCF_Click()
frmNotaFiscalEletronica_DosFiscalRef_CF.CodigoNFEDOCRef = idDocRef
frmNotaFiscalEletronica_DosFiscalRef_CF.CodigoNFE = CodigoNFE
frmNotaFiscalEletronica_DosFiscalRef_CF.Show 1
idDocRef = 0
IniciaUI
End Sub

Private Sub cmdAddCTe_Click()
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.TIPO = "CTe"
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.CodigoNFE = CodigoNFE
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.CodigoNFEDOCRef = idDocRef
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.Show 1
idDocRef = 0
IniciaUI
End Sub

Private Sub cmdAddNFE_Click()
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.TIPO = "NFe"
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.CodigoNFE = CodigoNFE
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.CodigoNFEDOCRef = idDocRef
frmNotaFiscalEletronica_DosFiscalRef_NFeCTeCFe.Show 1
idDocRef = 0
IniciaUI
End Sub

Private Sub cmdAddNFP_Click()
    frmNotaFiscalEletronica_DosFiscalRef_NFProduto.CodigoNFEDOCRef = idDocRef
    frmNotaFiscalEletronica_DosFiscalRef_NFProduto.CodigoNFE = CodigoNFE
    frmNotaFiscalEletronica_DosFiscalRef_NFProduto.Show 1
    idDocRef = 0
    IniciaUI
End Sub

Private Sub cmdCAncelar_Click()
On Error GoTo sdjksjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgDocRef.DataSource

If rstTmp.AbsolutePosition > 0 Then
   If MsgBox("Confirma a Exclusão do documento referenciado", vbQuestion + vbYesNo) = vbYes Then
        
        Dim idDocRefExcluir  As Double
        
        idDocRefExcluir = rstTmp.Fields("CodigoNFEDOCRef").Value
        
        If NFE_Doc_Ref_Excluir(idDocRefExcluir) Then
            IniciaUI
            MsgBox "Operação realizada com sucesso", vbInformation
        Else
            MsgBox "Não foi possível realizar a operação", vbExclamation
        End If
        
   End If
    
End If


Exit Sub
sdjksjdk:
MsgBox Err.Description
End Sub

Private Sub cmdEditar_Click()
On Error GoTo sdjksjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgDocRef.DataSource

If rstTmp.AbsolutePosition > 0 Then
    Dim TIPO As String
    idDocRef = rstTmp.Fields("CodigoNFEDOCRef").Value
    TIPO = rstTmp.Fields("TIPO").Value
    If TIPO = "NOTA FISCAL PRODUTOR" Then
       cmdAddNFP_Click
    ElseIf TIPO = "NOTA FISCAL 1/1a" Then
        Command1_Click
    ElseIf TIPO = "CUPOM FISCAL" Then
        cmdAdCF_Click
    ElseIf TIPO = "NFe" Then
        cmdAddNFE_Click
    ElseIf TIPO = "CTe" Then
        cmdAddCTe_Click
    End If
    
End If


Exit Sub
sdjksjdk:
MsgBox Err.Description
End Sub

Private Sub Command1_Click()
    frmNotaFiscalEletronica_DosFiscalRef_NF1A.CodigoNFEDOCRef = idDocRef
    frmNotaFiscalEletronica_DosFiscalRef_NF1A.CodigoNFE = CodigoNFE
    frmNotaFiscalEletronica_DosFiscalRef_NF1A.Show 1
    idDocRef = 0
    IniciaUI
End Sub

Private Sub Form_Activate()
If Not bFormActive Then
    If Not IniciaUI Then
       Unload Me
    Else
       bFormActive = True
    End If
End If
End Sub

Private Sub Form_Load()
'set  getDaoNFE =
'dDaoDocRef.AbrirConexaoUniversal True
End Sub

Private Sub Form_Unload(Cancel As Integer)
'dDaoDocRef.FechaConexaoUniversal True, True
bFormActive = False
End Sub

Public Function IniciaUI() As Boolean
On Error GoTo dkjfdkj

Set dbgDocRef.DataSource = NFE_Doc_Ref_Listar(CodigoNFE)

IniciaUI = True

Exit Function
dkjfdkj:
MsgBox Err.Description
End Function


 
