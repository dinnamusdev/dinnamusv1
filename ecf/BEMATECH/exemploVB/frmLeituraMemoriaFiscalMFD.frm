VERSION 5.00
Begin VB.Form frmLeituraMemoriaFiscalMFD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Leitura da Memória Fiscal pela Serial por Redução"
   ClientHeight    =   2835
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4950
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2835
   ScaleWidth      =   4950
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Tipo de Leitura"
      Height          =   1215
      Left            =   120
      TabIndex        =   5
      Top             =   1440
      Width           =   2895
      Begin VB.OptionButton Option1 
         Caption         =   "Completa"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Simplificada"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   3600
      TabIndex        =   9
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   3600
      TabIndex        =   8
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   2895
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   0
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   2
         Top             =   240
         Width           =   1140
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Index           =   1
         Left            =   1560
         MaxLength       =   4
         TabIndex        =   4
         Top             =   720
         Width           =   1140
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Redução Final:"
         Height          =   195
         Left            =   255
         TabIndex        =   3
         Top             =   780
         Width           =   1080
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Redução Inicial:"
         Height          =   195
         Left            =   255
         TabIndex        =   1
         Top             =   270
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmLeituraMemoriaFiscalMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim Tipo As String
    
    Screen.MousePointer = vbHourglass
    If Option1(0).Value = True Then
        Tipo = "S"  'leitura simplificada
    Else
        Tipo = "C"  'leitura completa
    End If
    
    If Me.Tag = "DATA" Then 'Leitura Memoria Fiscal por data
        Retorno = Bematech_FI_LeituraMemoriaFiscalDataMFD(Text1(0), Text1(1), Tipo)
        Call VerificaRetornoImpressora("", "", "Leitura da Memória Fiscal")
    
    ElseIf Me.Tag = "DATA SERIAL" Then 'Leitura Memoria Fiscal por data pela serial
        Retorno = Bematech_FI_LeituraMemoriaFiscalSerialDataMFD(Text1(0), Text1(1), Tipo)
        If VerificaRetornoImpressora("", "", "Leitura da Memória Fiscal") Then
            Call ExibeArquivoRetorno
        End If
    
    ElseIf Me.Tag = "REDUCAO" Then 'Leitura Memoria Fiscal por reducao
        Retorno = Bematech_FI_LeituraMemoriaFiscalReducaoMFD(Text1(0), Text1(1), Tipo)
        Call VerificaRetornoImpressora("", "", "Leitura da Memória Fiscal")
    
    Else 'Leitura Memoria Fiscal por reducao pela serial
        Retorno = Bematech_FI_LeituraMemoriaFiscalSerialReducaoMFD(Text1(0), Text1(1), Tipo)
        If VerificaRetornoImpressora("", "", "Leitura da Memória Fiscal") Then
            Call ExibeArquivoRetorno
        End If
    
    End If
        
    Screen.MousePointer = vbNormal
    
    If Retorno = 1 Then
        Unload Me
    End If
        
End Sub

Private Sub Form_Activate()
    If Me.Tag = "DATA" Or Me.Tag = "DATA SERIAL" Then
        Text1(0).Text = Format(Date, "dd/mm/yyyy")
        Text1(1).Text = Text1(0).Text
    Else
        Text1(0).Text = "0001"
        Text1(1).Text = "0005"
    End If

End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmLeituraMemoriaFiscalMFD)
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    Call DestacaTexto(Text1(Index))
End Sub
