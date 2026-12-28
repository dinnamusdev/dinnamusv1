VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form dlLeMF 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Leitura da Memória Fiscal"
   ClientHeight    =   2610
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   4800
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   4800
   ShowInTaskbar   =   0   'False
   Begin MSMask.MaskEdBox TBINIC 
      Height          =   315
      Left            =   1020
      TabIndex        =   0
      Top             =   2145
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "DD/MM/YYYY"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.ListBox lbOpcao 
      Height          =   1620
      ItemData        =   "dlLeMF.frx":0000
      Left            =   60
      List            =   "dlLeMF.frx":001C
      TabIndex        =   4
      Top             =   90
      Width           =   3240
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   3360
      TabIndex        =   3
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3360
      TabIndex        =   2
      Top             =   120
      Width           =   1215
   End
   Begin MSMask.MaskEdBox TBFIM 
      Height          =   315
      Left            =   3345
      TabIndex        =   1
      Top             =   2130
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   8
      Format          =   "DD/MM/YYYY"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      Caption         =   "Informe as data Inicias e final que deseja consultar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   630
      Left            =   75
      TabIndex        =   7
      Top             =   570
      Width           =   3195
   End
   Begin VB.Label lbFim 
      Caption         =   "Data Final"
      Height          =   255
      Left            =   2400
      TabIndex        =   6
      Top             =   2160
      Width           =   855
   End
   Begin VB.Label lbInic 
      Caption         =   "Data Inicial"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   2160
      Width           =   855
   End
End
Attribute VB_Name = "dlLeMF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Dim cPorta As String

Private Sub CancelButton_Click()
Hide
End Sub

Private Sub Form_Activate()
On Error GoTo DJKFDJK
If UCase(Form1.lojaAtual.Recordset!impressorafiscal) = "BEMATECH" Then
  lbOpcao.Visible = False
  
    
End If
Exit Sub
DJKFDJK:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{TAB}"
End If

End Sub

Private Sub Form_Load()
lbOpcao.ListIndex = 0
TBINIC = Date
TBFIM = Date

End Sub

Private Sub lbOpcao_Click()
Select Case lbOpcao.ListIndex
    Case 0, 2, 4, 6
        lbInic.Caption = "Data inicial"
        lbFim.Caption = "Data final"
        TBINIC.Mask = ""
        TBFIM.Mask = ""
        
        TBINIC = Format(Now, "ddmmyy")
        TBFIM.Text = Format(Now, "ddmmyy")
        
        TBINIC.Mask = "99/99/99"
        TBFIM.Mask = "99/99/99"
        
    Case 1, 3, 5, 7
        lbInic.Caption = "COO inicial"
        lbFim.Caption = "COO final"
        TBINIC.Mask = ""
        TBFIM.Mask = ""
        
        TBINIC = ""
        TBFIM = ""
        
End Select

End Sub

Private Sub OKButton_Click()

On Error GoTo dkjdfjk
If UCase(Form1.lojaAtual.Recordset!impressorafiscal = "DARUMA") Then
Dim resp As String, D As Integer

Hide
resp = String(MAXRESP, 0)


cPorta = Form1.lojaAtual.Recordset!Porta
If AbreComm(cPorta) = False Then
   MostraErro ("Abertura da Serial Retornou ")
End If


D = Asc("0") + lbOpcao.ListIndex
If DAR_LeMF(D, Format(TBINIC, "ddmmyy"), Format(TBFIM, "ddmmyy"), Asc("1")) = -1 Then
    MostraErro ("LeMF retornou ")
End If
If DAR_Status > 0 Then
    If DAR_Resposta(resp, MAXRESP) = -1 Then
        MostraErro ("DAR_Resposta retornou ")
    End If
End If

    Result = DAR_FechaSerial()
        aberto = False
        If Result = -1 Then
           msg$ = "FechaSerial retornou " + Str$(Result)
           MsgBox msg
        End If

ElseIf Form1.lojaAtual.Recordset!impressorafiscal = "Bematech MP20 FII" Then
        

    RetornoBematech = Bematech_FI_AbrePortaSerial()
    If VerificaRetornoImpressora("", "", "Abertura de Porta", True) = -5 Then
        Exit Sub
    End If
        
    ret = Bematech_FI_LeituraMemoriaFiscalData(TBINIC, TBFIM)
    
    RetornoBematech = Bematech_FI_FechaPortaSerial()
    If VerificaRetornoImpressora("", "", "Fechamento de Porta", True) < 1 Then
        Exit Sub
    End If

    
ElseIf Form1.lojaAtual.Recordset!impressorafiscal = "Bematech MP20 FI" Then
       Dim iRetorno  As Integer
       Dim sBuffer As String
       
       iRetorno = IniPortaStr(Trim(Form1.lojaAtual.Recordset!Porta))
       If iRetorno = 0 Then
          MsgBox "Erro na tentativa de abrir porta" & Trim(Form1.lojaAtual.Recordset!Porta), vbInformation, "Bematech"
       End If
       
       
       
       sBuffer = Chr(27) + "|08|" & Format(TBINIC, "ddmmyy") & "|" & Format(TBFIM, "ddmmyy") & "|I|" + Chr(27)
       
       iRetorno = FormataTX(sBuffer)
       nRet = B_MensagemErro(iRetorno, sBuffer)


       iRetorno = FechaPorta()
   If iRetorno = 0 Then
      MsgBox "Erro na tentativa de fechar porta " & Form1.lojaAtual.Recordset!Porta, vbInformation, "Bematech"
   End If
    
End If


Exit Sub
dkjdfjk:
MsgBox Err.Description
Resume Next



End Sub

Private Sub TBFIM_GotFocus()
TBFIM.SelStart = 0
TBFIM.SelLength = Len(TBFIM)

End Sub

Private Sub TBFIM_LostFocus()
If Not IsDate(TBFIM) Then
    MsgBox "Digite um data válida", vbInformation, "Data Final Inválida"
    TBFIM.SetFocus
End If

End Sub

Private Sub TBINIC_GotFocus()
TBINIC.SelStart = 0
TBINIC.SelLength = Len(TBINIC)

End Sub

Private Sub TBINIC_LostFocus()
If Not IsDate(TBINIC) Then
    MsgBox "Digite um data válida", vbInformation, "Data Inicial Inválida"
    TBINIC.SetFocus
End If
End Sub
