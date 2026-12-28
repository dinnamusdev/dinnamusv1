VERSION 5.00
Begin VB.Form frmDownloadMFD 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Download MFD"
   ClientHeight    =   4230
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7335
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4230
   ScaleWidth      =   7335
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Formatação dos dados"
      Height          =   1815
      Left            =   120
      TabIndex        =   14
      Top             =   2280
      Width           =   5775
      Begin VB.CheckBox chkRTF 
         Caption         =   "Gerar dados da MFD em arquivo RTF"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   840
         Width           =   3015
      End
      Begin VB.CheckBox chkTXT 
         Caption         =   "Gerar dados da MFD em arquivo TXT"
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   360
         Width           =   3255
      End
      Begin VB.CheckBox chkMDB 
         Caption         =   "Gerar dados da MFD em MDB"
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   1320
         Width           =   3015
      End
   End
   Begin VB.CommandButton cmdCancelar 
      Cancel          =   -1  'True
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6000
      TabIndex        =   13
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Height          =   375
      Left            =   6000
      TabIndex        =   12
      Top             =   120
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo de download"
      Height          =   1935
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5775
      Begin VB.TextBox Text1 
         Height          =   315
         Index           =   1
         Left            =   2640
         MaxLength       =   6
         TabIndex        =   4
         Text            =   "1"
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Index           =   0
         Left            =   1200
         MaxLength       =   6
         TabIndex        =   2
         Text            =   "1"
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Index           =   2
         Left            =   4680
         MaxLength       =   6
         TabIndex        =   6
         Text            =   "1"
         Top             =   480
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Enabled         =   0   'False
         Height          =   315
         Index           =   1
         Left            =   2640
         MaxLength       =   10
         TabIndex        =   10
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox Text2 
         Enabled         =   0   'False
         Height          =   315
         Index           =   0
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   8
         Top             =   960
         Width           =   1095
      End
      Begin VB.OptionButton optDownload 
         Caption         =   "Por &Data"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   7
         Top             =   960
         Width           =   975
      End
      Begin VB.OptionButton optDownload 
         Caption         =   "&Total"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   11
         Top             =   1440
         Width           =   975
      End
      Begin VB.OptionButton optDownload 
         Caption         =   "&Por COO"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   480
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "a"
         Height          =   195
         Left            =   2400
         TabIndex        =   3
         Top             =   480
         Width           =   90
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "a"
         Height          =   195
         Left            =   2400
         TabIndex        =   9
         Top             =   960
         Width           =   90
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "&Usuário:"
         Height          =   195
         Left            =   3960
         TabIndex        =   5
         Top             =   480
         Width           =   585
      End
   End
End
Attribute VB_Name = "frmDownloadMFD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCancelar_Click()
    Unload Me
    
End Sub

Private Sub cmdOK_Click()
    
    Dim ParametroInicial As String
    Dim ParametroFinal As String
    Dim TipoDownload As String
    
    Screen.MousePointer = vbHourglass
    
    If optDownload(0).Value Then
        ParametroInicial = Text1(0).Text
        ParametroFinal = Text1(1).Text
        TipoDownload = "2"
        Retorno = Bematech_FI_DownloadMFD(App.Path + "\Download.MFD", "2", Text1(0), Text1(1), Text1(2))
    
    ElseIf optDownload(1).Value Then
        ParametroInicial = Text2(0).Text
        ParametroFinal = Text2(1).Text
        TipoDownload = "1"
        Retorno = Bematech_FI_DownloadMFD(App.Path + "\Download.MFD", "1", Text2(0), Text2(1), "")
    
    Else
        Retorno = Bematech_FI_DownloadMFD(App.Path + "\Download.MFD", "0", "", "", "")
        TipoDownload = "0"
    End If
    
    If Retorno = 1 Then
        If chkTXT.Value = 1 Then
            Retorno = Bematech_FI_FormatoDadosMFD(App.Path + "\Download.MFD", _
                            App.Path + "\Download.TXT", "0", TipoDownload, _
                            ParametroInicial, ParametroFinal, Text1(2).Text)
            
            Call VerificaRetornoImpressora("", "", "Geração dos Dados em Arquivo TXT")
                            
        End If
        
        If chkRTF.Value = 1 Then
            Retorno = Bematech_FI_FormatoDadosMFD(App.Path + "\Download.MFD", _
                            App.Path + "\Download.RTF", "1", TipoDownload, _
                            ParametroInicial, ParametroFinal, Text1(2).Text)
            Call VerificaRetornoImpressora("", "", "Geração dos Dados em Arquivo RTF")
        End If
        
        If chkMDB.Value = 1 Then
            Retorno = Bematech_FI_FormatoDadosMFD(App.Path + "\Download.MFD", _
                            App.Path + "\Download.MDB", "2", TipoDownload, _
                            ParametroInicial, ParametroFinal, Text1(2).Text)
            
            Call VerificaRetornoImpressora("", "", "Geração dos Dados em Arquivo MDB")
                            
        End If
    Else
        Call VerificaRetornoImpressora("", "", "Download MFD")
    End If
    
    Screen.MousePointer = vbNormal
    
End Sub

Private Sub Form_Activate()
    Text1(0).SetFocus
    Call optDownload_Click(0)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
  'Esse código permite a mudança de quadro de
  'texto através do Enter
  If KeyAscii = 13 Then
    'Se o tipo do controle ativo for TextBox
    If TypeOf Screen.ActiveControl Is TextBox Then
      'Simula o pressionamento da tecla TAB
      SendKeys "{tab}"
      'A linha a seguir evita ouvir um bip
      KeyAscii = 0
    End If
  End If
End Sub

Private Sub Form_Load()
    Call CentralizaJanela(frmDownloadMFD)
End Sub

Private Sub optDownload_Click(Index As Integer)
    Dim Text1Color As SystemColorConstants
    Dim Text2Color As SystemColorConstants
    Dim Text1Enable As Boolean
    Dim Text2Enable As Boolean
    
    Select Case Index
    Case 0  'download por COO
        Text2Enable = False
        Text2Color = vbButtonFace
        
        Text1Enable = True
        Text1Color = vbWindowBackground

    Case 1  'download por data
        Text1Enable = False
        Text1Color = vbButtonFace
        
        Text2Enable = True
        Text2Color = vbWindowBackground
      
    Case 2  'download total
        Text2Enable = False
        Text2Color = vbButtonFace
        
        Text1Enable = False
        Text1Color = vbButtonFace
    
    End Select
    
        Text2(0).Enabled = Text2Enable
        Text2(1).Enabled = Text2Enable
        Text2(0).BackColor = Text2Color
        Text2(1).BackColor = Text2Color
        
        Text1(0).Enabled = Text1Enable
        Text1(1).Enabled = Text1Enable
        Text1(2).Enabled = Text1Enable
        Text1(0).BackColor = Text1Color
        Text1(1).BackColor = Text1Color
        Text1(2).BackColor = Text1Color
        
        If Index = 0 Then
            Text1(0).SetFocus
        ElseIf Index = 1 Then
            Text2(0).SetFocus
        End If
    
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    Call DestacaTexto(Text1(Index))
End Sub

Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> vbKeyBack Then
        KeyAscii = 0
    End If
End Sub

Private Sub Text2_GotFocus(Index As Integer)
    Call DestacaTexto(Text2(Index))
End Sub

Private Sub Text2_KeyPress(Index As Integer, KeyAscii As Integer)
    
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> vbKeyBack Then
        KeyAscii = 0
        Exit Sub
    End If
    
    If optDownload(1).Value And KeyAscii <> vbKeyBack Then
        If Len(Text2(Index)) = 2 Or Len(Text2(Index)) = 5 Then
            Text2(Index) = Text2(Index) + "/"
            Text2(Index).SelStart = Len(Text2(Index))
        End If
    End If
End Sub

