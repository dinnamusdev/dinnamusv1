VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form frmTerminalConsulta 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   ClientHeight    =   10155
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14295
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   10155
   ScaleWidth      =   14295
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.Frame FramePasseOProduto 
      BackColor       =   &H00E0E0E0&
      Height          =   5430
      Left            =   0
      TabIndex        =   2
      Top             =   -45
      Width           =   10830
      Begin VB.Label lblMensagemEmEspera 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "<< PASSE O PRODUTO >>"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   36
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1155
         Left            =   240
         TabIndex        =   3
         Top             =   3825
         Width           =   10125
      End
      Begin VB.Image ImageSlide 
         Height          =   5130
         Left            =   45
         Stretch         =   -1  'True
         Top             =   165
         Width           =   10680
      End
   End
   Begin VB.TextBox txtProduto 
      Alignment       =   2  'Center
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   27.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   2415
      Left            =   225
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Text            =   "frmTerminalConsulta.frx":0000
      Top             =   2835
      Width           =   10545
   End
   Begin VB.Timer Timer2 
      Interval        =   1000
      Left            =   3720
      Top             =   1395
   End
   Begin VB.Timer Timer1 
      Interval        =   5000
      Left            =   4245
      Top             =   1155
   End
   Begin VB.Frame FrameTitulo 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1635
      Left            =   -30
      TabIndex        =   0
      Top             =   -60
      Width           =   10830
      Begin VB.Image ImagemLogo 
         Height          =   1080
         Left            =   105
         Top             =   285
         Width           =   5235
      End
      Begin VB.Label lblTitulo 
         BackStyle       =   0  'Transparent
         Caption         =   "TERMINAL DE CONSULTA"
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   21.75
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   1230
         Left            =   5535
         TabIndex        =   1
         Top             =   210
         Width           =   5820
      End
   End
   Begin MSMask.MaskEdBox txtPreco 
      Height          =   1965
      Left            =   465
      TabIndex        =   9
      Top             =   6720
      Width           =   7920
      _ExtentX        =   13970
      _ExtentY        =   3466
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   8454143
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   72
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "R$ #,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox txtPreco2 
      Height          =   1875
      Left            =   8760
      TabIndex        =   10
      Top             =   6705
      Width           =   3660
      _ExtentX        =   6456
      _ExtentY        =   3307
      _Version        =   393216
      BorderStyle     =   0
      BackColor       =   8454143
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial Black"
         Size            =   48
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "#,##0.00;($#,##0.00)"
      PromptChar      =   "_"
   End
   Begin VB.Label txtEstoque 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   20.25
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   9600
      TabIndex        =   11
      Top             =   8940
      Width           =   2490
   End
   Begin VB.Shape frameEstoque 
      BackColor       =   &H00FF0000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   825
      Left            =   9240
      Shape           =   4  'Rounded Rectangle
      Top             =   8805
      Width           =   3135
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H0080FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   2445
      Left            =   285
      Shape           =   4  'Rounded Rectangle
      Top             =   6450
      Width           =   8175
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H0080FFFF&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00000000&
      Height          =   2070
      Left            =   8715
      Shape           =   4  'Rounded Rectangle
      Top             =   6615
      Width           =   3930
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PREÇO"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   18
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   165
      TabIndex        =   7
      Top             =   5700
      Width           =   2265
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PRODUTO"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   18
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   195
      TabIndex        =   5
      Top             =   1800
      Width           =   2265
   End
   Begin VB.Label lblProduto 
      BorderStyle     =   1  'Fixed Single
      Height          =   3150
      Left            =   75
      TabIndex        =   4
      Top             =   2280
      Width           =   10995
   End
   Begin VB.Label lblPreco 
      BorderStyle     =   1  'Fixed Single
      Height          =   3825
      Left            =   60
      TabIndex        =   6
      Top             =   6075
      Width           =   14115
   End
End
Attribute VB_Name = "frmTerminalConsulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private nIndice As Integer
Private clImagem As New Collection
Private Sub Fechar_Click()
'If KeyAscii = 27 Then
   ConsultarEstoque.cmdTerminal.Enabled = True
   Unload Me
'End If
End Sub

Private Sub Form_Load()
IniciarUI
End Sub

Private Sub Form_Resize()
PosicionaFrame
End Sub

Function IniciarUI() As Boolean
On Error GoTo jksjdk

If Dir(CurDir & "\logoterminal.jpg") <> "" Then
    ImagemLogo.Picture = LoadPicture(CurDir & "\logoterminal.jpg")
End If

MontarListaImagemsSlides
 
IniciarUI = True


Exit Function
jksjdk:
MsgBox Err.Description
End Function


Function PosicionaFrame()
On Error GoTo skjdksj
  
  
Dim nAltura As Double
Dim nLargura As Double
nLargura = frmTerminalConsulta.Width
nAltura = frmTerminalConsulta.Height
lblTitulo.Width = nLargura - 20
FrameTitulo.Width = nLargura - 20
FramePasseOProduto.Width = nLargura - 20
FramePasseOProduto.Height = nAltura - 20
ImageSlide.Width = FramePasseOProduto.Width - 150
ImageSlide.Height = nAltura - 150
lblMensagemEmEspera.Width = FramePasseOProduto.Width - 150

'ImagemLogo.Width = nLargura - 20
'ImagemLogo.Height = nAltura - 100


lblProduto.Width = nLargura - 250
txtProduto.Width = lblProduto.Width - 250

'lblPreco.Width = nLargura - 250
'txtPreco.Width = lblPreco.Width - 250

Exit Function
skjdksj:
MsgBox Err.Description
End Function


Private Sub FrameProduto_DragDrop(Source As Control, X As Single, y As Single)

End Sub

Private Sub Timer1_Timer()
txtProduto = "<< PASSE O PRODUTO >>"
lblMensagemEmEspera = txtProduto
FramePasseOProduto.Visible = True
Timer1.Enabled = False
txtPreco = ""
End Sub

Private Sub Timer2_Timer()
On Error GoTo sjdskj
If txtProduto = "<< PASSE O PRODUTO >>" Then
    If lblMensagemEmEspera.ForeColor = &H80000008 Then
        lblMensagemEmEspera.ForeColor = &HFF&
        
    Else
        lblMensagemEmEspera.ForeColor = &H80000008
    End If
    If Second(Time) Mod 5 = 0 Then
        If clImagem.Count > 0 Then
           If nIndice + 1 < clImagem.Count Then
               ImageSlide.Picture = LoadPicture(CurDir & "\terminal\" & clImagem(nIndice + 1))
               nIndice = nIndice + 1
           Else
           nIndice = 1
           End If
        End If
    End If
    
End If

Exit Sub
sjdskj:
MsgBox Err.Description
End Sub

Private Sub txtProduto_Change()
If txtProduto = "<< PASSE O PRODUTO >>" Then
    FramePasseOProduto.Visible = True
Else
    If txtProduto = "NÃO LOCALIZADO" Then
       lblMensagemEmEspera = "PRODUTO NÃO LOCALIZADO !!!!"
       lblMensagemEmEspera.ForeColor = &HFF&
       
    Else
        FramePasseOProduto.Visible = False
        
    End If
    Timer1.Enabled = True
    
End If
End Sub


Private Function MontarListaImagemsSlides() As Boolean
On Error GoTo skdjskj

If Dir(CurDir & "\terminal", vbDirectory) <> "" Then
   Dim cArquivo  As String
   cArquivo = Dir(CurDir & "\terminal\*.jpg")
   While cArquivo <> ""
        
        clImagem.Add cArquivo
        
        cArquivo = Dir
    
   Wend
End If


Exit Function
skdjskj:
MsgBox Err.Description
End Function

