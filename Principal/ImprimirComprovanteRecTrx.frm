VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form ImprimirComprovanteRecTrx 
   Caption         =   "Imprimir Comporovante de Recebimento de Transferencia"
   ClientHeight    =   1425
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6285
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   1425
   ScaleWidth      =   6285
   StartUpPosition =   3  'Windows Default
   Begin MSMask.MaskEdBox mskDataInicial 
      Height          =   330
      Left            =   1095
      TabIndex        =   2
      Top             =   735
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   582
      _Version        =   393216
      PromptChar      =   "_"
   End
   Begin Crystal.CrystalReport ctrx 
      Left            =   5715
      Top             =   -75
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "ComprovanteRecTransf.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      WindowState     =   2
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin VB.CommandButton cmdImprimirComprovante 
      Caption         =   "&Imprimir"
      Height          =   330
      Left            =   5130
      TabIndex        =   4
      Top             =   705
      Width           =   1080
   End
   Begin VB.TextBox txtCodigoTransf 
      Height          =   345
      Left            =   1095
      TabIndex        =   1
      Top             =   240
      Width           =   1455
   End
   Begin MSMask.MaskEdBox mskDataFinal 
      Height          =   330
      Left            =   3630
      TabIndex        =   3
      Top             =   705
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   582
      _Version        =   393216
      PromptChar      =   "_"
   End
   Begin VB.Label Label3 
      Caption         =   "Data Final"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   2685
      TabIndex        =   6
      Top             =   765
      Width           =   1125
   End
   Begin VB.Label Label2 
      Caption         =   "Data Inicial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   15
      TabIndex        =   5
      Top             =   780
      Width           =   1125
   End
   Begin VB.Label Label1 
      Caption         =   "Codigo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   30
      TabIndex        =   0
      Top             =   315
      Width           =   1125
   End
End
Attribute VB_Name = "ImprimirComprovanteRecTrx"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public pImpressoras As New FUNCOES_EXTRAS.Impressoras
Dim pImpressoraSelecionada As Printer

Private Sub cmdImprimirComprovante_Click()

    
    
    
    
    ctrx.ParameterFields(0) = "CodigoTransferencia;" & txtCodigoTransf & ";true"
    
    ctrx.ParameterFields(1) = "DataInicial;Date(" & Format(IIf(IsNumeric(txtCodigoTransf), Date, mskDataInicial), "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    ctrx.ParameterFields(2) = "DataFinal;Date(" & Format(IIf(IsNumeric(txtCodigoTransf), Date, mskDataFinal), "yyyy,mm,dd") & ")Time(00,00,00,000);True"
    
    

    LogarRelatorio ctrx
    ctrx.Action = 1
    'ImprimirArquivoTXT
    
End Sub

Function ImprimirArquivoTXT()
On Error GoTo dkjskdj

Set pImpressoraSelecionada = pImpressoras.ImpressorasDisponiveis.Item(1)

Dim cConteudoDoArquivo As String
Open ctrx.PrintFileName For Input As #1
     ArvImpresso2 = Input(LOF(1), #1)
Close #1

'Remove os caracteres especiais inseridos pelo crystal
nPosicaoFimDoc = InStr(ArvImpresso2, "@@**dinnamus**@@")

If nPosicaoFimDoc > 0 Then
   ArvImpresso2 = Mid(ArvImpresso2, 1, nPosicaoFimDoc - 1)
End If

Printer.Print ArvImpresso2

For i = 1 To 5
    Printer.Print "" & vbCrLf
Next

Printer.EndDoc

Exit Function

dkjskdj:
MsgBox Err.Description

End Function

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
   
End Sub

Private Sub mskDataFinal_GotFocus()
        mskDataFinal.Mask = "99/99/99"
End Sub

Private Sub mskDataFinal_LostFocus()
mskDataFinal.Mask = ""

If IsDate(mskDataFinal) Then txtCodigoTransf = 0

End Sub
Private Sub mskDataInicial_GotFocus()
mskDataInicial.Mask = "99/99/99"
End Sub

Private Sub mskDataInicial_LostFocus()
mskDataInicial.Mask = ""
If IsDate(mskDataInicial) Then txtCodigoTransf = 0

End Sub

Private Sub txtCodigoTransf_LostFocus()
If IsNumeric(txtCodigoTransf) Then
   mskDataInicial = ""
   mskDataFinal = ""
   cmdImprimirComprovante.SetFocus
End If
End Sub
