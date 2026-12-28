VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmLeituraMemoriaFiscal 
   Caption         =   "Leitura da Memória Fiscal"
   ClientHeight    =   3360
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4260
   LinkTopic       =   "Form1"
   ScaleHeight     =   3360
   ScaleWidth      =   4260
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   720
      TabIndex        =   11
      Top             =   2640
      Width           =   975
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2400
      TabIndex        =   10
      Top             =   2640
      Width           =   975
   End
   Begin VB.Frame Frame2 
      Caption         =   "Destino:"
      Height          =   615
      Left            =   720
      TabIndex        =   7
      Top             =   1800
      Width           =   2655
      Begin VB.OptionButton rbPortaSerial 
         Caption         =   "Porta Serial"
         Height          =   255
         Left            =   1320
         TabIndex        =   9
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton rbImpressora 
         Caption         =   "Impressora"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin MSMask.MaskEdBox edtDadoFinal 
      Height          =   375
      Left            =   1800
      TabIndex        =   6
      Top             =   1320
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   661
      _Version        =   393216
      MaxLength       =   8
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox edtDadoInicial 
      Height          =   375
      Left            =   1800
      TabIndex        =   5
      Top             =   840
      Width           =   855
      _ExtentX        =   1508
      _ExtentY        =   661
      _Version        =   393216
      MaxLength       =   8
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Frame Frame1 
      Caption         =   "Leitura por:"
      Height          =   615
      Left            =   720
      TabIndex        =   2
      Top             =   120
      Width           =   2655
      Begin VB.OptionButton rbReducao 
         Caption         =   "Redução"
         Height          =   195
         Left            =   1440
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton rbData 
         Caption         =   "Data"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.Label Label2 
      Caption         =   "Dado Final:"
      Height          =   255
      Left            =   720
      TabIndex        =   1
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Dado Inicial:"
      Height          =   255
      Left            =   720
      TabIndex        =   0
      Top             =   960
      Width           =   975
   End
End
Attribute VB_Name = "frmLeituraMemoriaFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImpLeituraX_Click()
    
End Sub

Private Sub btnImprimir_Click()
    Dim iRetorno As Integer
    Dim iTipoLeitura As Integer
    Dim iDestino As Integer
    
    iTipoLeitura = 1 'Leitura por Data
    iDestino = 0 'Destino impressora
    
    If (rbReducao.Value) Then
        iTipoLeitura = 0
    End If
    
    If (rbPortaSerial.Value) Then
        iDestino = 1
    End If
       
    iRetorno = Elgin.LeituraMemoriaFiscal(iTipoLeitura, edtDadoInicial.Text, edtDadoFinal.Text, "s", iDestino)
    TrataRetorno iRetorno
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub rbData_Click()
    edtDadoInicial.Mask = "99/99/99"
    edtDadoFinal.Mask = "99/99/99"
End Sub


Private Sub rbReducao_Click()
    edtDadoInicial.Mask = "999999"
    edtDadoFinal.Mask = "999999"
End Sub
