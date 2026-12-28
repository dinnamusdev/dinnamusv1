VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form Form1 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Busca Preço - DinnamuS"
   ClientHeight    =   6630
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12210
   LinkTopic       =   "Form1"
   ScaleHeight     =   6630
   ScaleWidth      =   12210
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab2 
      Height          =   5100
      Left            =   60
      TabIndex        =   12
      Top             =   990
      Width           =   12060
      _ExtentX        =   21273
      _ExtentY        =   8996
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Informações do Terminal"
      TabPicture(0)   =   "Form1.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label22"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label23"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "txtLog"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "List1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      TabCaption(1)   =   "Configurações"
      TabPicture(1)   =   "Form1.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "SSTab1"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.ListBox List1 
         Height          =   3765
         ItemData        =   "Form1.frx":0038
         Left            =   120
         List            =   "Form1.frx":003A
         TabIndex        =   56
         Top             =   855
         Width           =   3945
      End
      Begin VB.TextBox txtLog 
         Height          =   3780
         Left            =   4065
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   55
         Top             =   855
         Width           =   7860
      End
      Begin TabDlg.SSTab SSTab1 
         Height          =   4365
         Left            =   -72660
         TabIndex        =   13
         Top             =   465
         Width           =   8175
         _ExtentX        =   14420
         _ExtentY        =   7699
         _Version        =   393216
         Tabs            =   2
         TabsPerRow      =   2
         TabHeight       =   520
         TabCaption(0)   =   "Servidor"
         TabPicture(0)   =   "Form1.frx":003C
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "A"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).Control(1)=   "Frame3"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "Frame2"
         Tab(0).Control(2).Enabled=   0   'False
         Tab(0).Control(3)=   "Command1"
         Tab(0).Control(3).Enabled=   0   'False
         Tab(0).ControlCount=   4
         TabCaption(1)   =   "Mensagens"
         TabPicture(1)   =   "Form1.frx":0058
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Label1"
         Tab(1).Control(1)=   "Label3"
         Tab(1).Control(2)=   "Command5"
         Tab(1).Control(3)=   "Text1"
         Tab(1).Control(4)=   "Command4"
         Tab(1).Control(5)=   "T1A"
         Tab(1).Control(6)=   "T2A"
         Tab(1).ControlCount=   7
         Begin VB.CommandButton Command1 
            Caption         =   "Mostrar IP do Terminal"
            Height          =   495
            Left            =   480
            TabIndex        =   51
            Top             =   570
            Width           =   1470
         End
         Begin VB.Frame Frame2 
            Caption         =   "Configurações"
            Height          =   1905
            Left            =   300
            TabIndex        =   34
            Top             =   315
            Width           =   7710
            Begin VB.CommandButton Command6 
               Caption         =   "Recebe Configuração"
               Height          =   495
               Left            =   195
               TabIndex        =   43
               Top             =   1305
               Width           =   1455
            End
            Begin VB.TextBox T7B 
               Height          =   285
               Left            =   6315
               TabIndex        =   42
               Text            =   "VB"
               Top             =   1290
               Width           =   1335
            End
            Begin VB.TextBox T6B 
               Height          =   285
               Left            =   4815
               TabIndex        =   41
               Text            =   "Exemplo"
               Top             =   1290
               Width           =   1455
            End
            Begin VB.TextBox T5B 
               Height          =   285
               Left            =   3315
               TabIndex        =   40
               Text            =   "TC 501/TC 502"
               Top             =   1290
               Width           =   1455
            End
            Begin VB.TextBox T4B 
               Height          =   285
               Left            =   1830
               TabIndex        =   39
               Text            =   "Gertec"
               Top             =   1290
               Width           =   1455
            End
            Begin VB.TextBox T3B 
               Height          =   285
               Left            =   4800
               TabIndex        =   38
               Text            =   "255.255.255.0"
               Top             =   690
               Width           =   1455
            End
            Begin VB.TextBox T2B 
               Height          =   285
               Left            =   3315
               TabIndex        =   37
               Text            =   "192.168.0.145"
               Top             =   690
               Width           =   1455
            End
            Begin VB.TextBox T1B 
               Height          =   285
               Left            =   1830
               TabIndex        =   36
               Text            =   "192.168.0.12"
               Top             =   690
               Width           =   1455
            End
            Begin VB.CommandButton Command3 
               Caption         =   "Alterar Configuração"
               Height          =   495
               Left            =   195
               TabIndex        =   35
               Top             =   765
               Width           =   1455
            End
            Begin VB.Label Label9 
               Caption         =   "Texto4"
               Height          =   255
               Left            =   6315
               TabIndex        =   50
               Top             =   1050
               Width           =   1215
            End
            Begin VB.Label Label8 
               Caption         =   "Texto3"
               Height          =   255
               Left            =   4815
               TabIndex        =   49
               Top             =   1050
               Width           =   1215
            End
            Begin VB.Label Label7 
               Caption         =   "Texto2"
               Height          =   255
               Left            =   3315
               TabIndex        =   48
               Top             =   1050
               Width           =   1215
            End
            Begin VB.Label Label6 
               Caption         =   "Texto1"
               Height          =   255
               Left            =   1830
               TabIndex        =   47
               Top             =   1050
               Width           =   1215
            End
            Begin VB.Label Label5 
               Caption         =   "Mascara Rede"
               Height          =   255
               Left            =   4800
               TabIndex        =   46
               Top             =   450
               Width           =   1215
            End
            Begin VB.Label Label4 
               Caption         =   "IP Terminal"
               Height          =   255
               Left            =   3315
               TabIndex        =   45
               Top             =   450
               Width           =   1215
            End
            Begin VB.Label Label2 
               Caption         =   "IP Servidor"
               Height          =   255
               Left            =   1830
               TabIndex        =   44
               Top             =   450
               Width           =   1215
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "Parametros Adicionais"
            Height          =   1815
            Left            =   300
            TabIndex        =   19
            Top             =   2385
            Width           =   7770
            Begin VB.TextBox Text7 
               Height          =   285
               Left            =   1875
               TabIndex        =   27
               Text            =   "192.168.0.1"
               Top             =   570
               Width           =   1695
            End
            Begin VB.TextBox Text6 
               Height          =   285
               Left            =   3630
               TabIndex        =   26
               Text            =   "192.168.0.1"
               Top             =   570
               Width           =   1695
            End
            Begin VB.TextBox Text5 
               Height          =   285
               Left            =   5355
               TabIndex        =   25
               Text            =   "gertec"
               Top             =   570
               Width           =   1695
            End
            Begin VB.TextBox Text4 
               Height          =   285
               Left            =   1860
               TabIndex        =   24
               Text            =   "192.168.0.1"
               Top             =   1260
               Width           =   1695
            End
            Begin VB.TextBox Text3 
               Height          =   285
               Left            =   3600
               TabIndex        =   23
               Text            =   "user"
               Top             =   1260
               Width           =   1755
            End
            Begin VB.TextBox Text2 
               Height          =   285
               Left            =   5385
               TabIndex        =   22
               Text            =   "gertec"
               Top             =   1260
               Width           =   1695
            End
            Begin VB.CommandButton Command8 
               Caption         =   "Recebe Parametros"
               Height          =   495
               Left            =   120
               TabIndex        =   21
               Top             =   1065
               Width           =   1575
            End
            Begin VB.CommandButton Command7 
               Caption         =   "Atualiza Parametros"
               Height          =   495
               Left            =   120
               TabIndex        =   20
               Top             =   375
               Width           =   1575
            End
            Begin VB.Label Label15 
               Caption         =   "Gateway"
               Height          =   255
               Left            =   1875
               TabIndex        =   33
               Top             =   330
               Width           =   1215
            End
            Begin VB.Label Label14 
               Caption         =   "Servidor de nomes"
               Height          =   255
               Left            =   3630
               TabIndex        =   32
               Top             =   330
               Width           =   1455
            End
            Begin VB.Label Label13 
               Caption         =   "Nome do terminal"
               Height          =   255
               Left            =   5355
               TabIndex        =   31
               Top             =   330
               Width           =   1695
            End
            Begin VB.Label Label12 
               Caption         =   "Servidor de atualização"
               Height          =   255
               Left            =   1860
               TabIndex        =   30
               Top             =   1020
               Width           =   2535
            End
            Begin VB.Label Label11 
               Caption         =   "Usuário"
               Height          =   255
               Left            =   3600
               TabIndex        =   29
               Top             =   1020
               Width           =   1215
            End
            Begin VB.Label Label10 
               Caption         =   "Senha"
               Height          =   255
               Left            =   5355
               TabIndex        =   28
               Top             =   990
               Width           =   1215
            End
         End
         Begin VB.TextBox T2A 
            Height          =   285
            Left            =   -72915
            TabIndex        =   18
            Text            =   "Mensagem2"
            Top             =   1440
            Width           =   5895
         End
         Begin VB.TextBox T1A 
            Height          =   285
            Left            =   -72900
            TabIndex        =   17
            Text            =   "Mensagem1"
            Top             =   765
            Width           =   5850
         End
         Begin VB.CommandButton Command4 
            Caption         =   "Enviar Mensagem "
            Height          =   1185
            Left            =   -74430
            TabIndex        =   16
            Top             =   600
            Width           =   1335
         End
         Begin VB.TextBox Text1 
            Height          =   285
            Left            =   -72930
            TabIndex        =   15
            Text            =   "C:\"
            Top             =   2340
            Width           =   5895
         End
         Begin VB.CommandButton Command5 
            Caption         =   "Enviar Imagem"
            Height          =   495
            Left            =   -74430
            TabIndex        =   14
            Top             =   2175
            Width           =   1335
         End
         Begin VB.Label A 
            Caption         =   "O programa deve estar sendo executado para o terminal se conectar.      "
            Height          =   585
            Left            =   1935
            TabIndex        =   54
            Top             =   780
            Width           =   5850
         End
         Begin VB.Label Label3 
            Caption         =   "Mensagem2"
            Height          =   255
            Left            =   -72915
            TabIndex        =   53
            Top             =   1200
            Width           =   1215
         End
         Begin VB.Label Label1 
            Caption         =   "Mensagem1"
            Height          =   255
            Left            =   -72900
            TabIndex        =   52
            Top             =   525
            Width           =   1215
         End
      End
      Begin VB.Label Label23 
         Caption         =   "Log"
         Height          =   240
         Left            =   4065
         TabIndex        =   58
         Top             =   615
         Width           =   1545
      End
      Begin VB.Label Label22 
         Caption         =   "Terminal Localizado"
         Height          =   240
         Left            =   165
         TabIndex        =   57
         Top             =   600
         Width           =   1545
      End
   End
   Begin VB.CommandButton Command2 
      Caption         =   "&Fechar Servidor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   10305
      TabIndex        =   10
      Top             =   6135
      Width           =   1815
   End
   Begin VB.ListBox ListReceive 
      Columns         =   2
      Height          =   825
      IntegralHeight  =   0   'False
      ItemData        =   "Form1.frx":0074
      Left            =   585
      List            =   "Form1.frx":0076
      TabIndex        =   7
      Top             =   7470
      Width           =   6375
   End
   Begin VB.Frame Frame1 
      Caption         =   "Produtos "
      Height          =   1290
      Left            =   7560
      TabIndex        =   0
      Top             =   7905
      Width           =   6375
      Begin VB.TextBox txtCodbar 
         Height          =   285
         Left            =   120
         TabIndex        =   3
         Text            =   "#7896326925577"
         Top             =   600
         Width           =   1815
      End
      Begin VB.TextBox txtProd 
         Height          =   285
         Left            =   2160
         TabIndex        =   2
         Text            =   "Batata frita"
         Top             =   600
         Width           =   2535
      End
      Begin VB.TextBox txtPreco 
         Height          =   285
         Left            =   4920
         TabIndex        =   1
         Text            =   "2,50"
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Código de barras"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   1200
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         Caption         =   "Produto"
         Height          =   195
         Left            =   2160
         TabIndex        =   5
         Top             =   360
         Width           =   555
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Preço"
         Height          =   195
         Left            =   4920
         TabIndex        =   4
         Top             =   360
         Width           =   420
      End
   End
   Begin VB.Timer Timer4 
      Enabled         =   0   'False
      Interval        =   3000
      Left            =   1740
      Top             =   2190
   End
   Begin VB.Timer Timer3 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   4680
      Top             =   7290
   End
   Begin VB.Timer Timer2 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   5040
      Top             =   6690
   End
   Begin VB.Timer Timer1 
      Interval        =   3000
      Left            =   4320
      Top             =   6690
   End
   Begin VB.Image Image2 
      Height          =   1080
      Left            =   9780
      Picture         =   "Form1.frx":0078
      Top             =   90
      Width           =   2370
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "BUSCA - PREÇO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   570
      Left            =   5295
      TabIndex        =   11
      Top             =   225
      Width           =   4650
   End
   Begin VB.Image Image1 
      Height          =   930
      Left            =   75
      Picture         =   "Form1.frx":1165
      Top             =   0
      Width           =   4350
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      Caption         =   "Log"
      Height          =   195
      Left            =   135
      TabIndex        =   9
      Tag             =   "Li"
      Top             =   4605
      Width           =   270
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      Caption         =   "Lista de código de barras consultados"
      Height          =   195
      Index           =   1
      Left            =   7320
      TabIndex        =   8
      Top             =   7320
      Width           =   2685
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim clRetorno As New Collection
Dim tabconec As TTABSOCK
Dim Numconec As Integer
Dim SelectedTermSock As Integer

Private Sub Command1_Click()
Dim tabcon As TTABSOCK
Dim ptr(0 To 20) As Byte
Dim oip As String
Dim ci As Integer
Dim num As Integer


    
    'variavel tabcon recebe os valores da função GetTabConectados
    tabcon = GetTabConectados(0)
    
  
    X = tabcon.TabIP
    'MsgBox tabcon.TabSock
    
    'converte endereço de rede para formato ASC, e armazena na variável ptr
    TCinet_ntoa tabcon.TabIP(0), ptr(0)
    
    'exibe o endereço de rede armazenado na variável oip
    oip = ""
    For ci = 0 To 20
        oip = oip & Chr(ptr(ci))
    Next
    MsgBox (oip)
    
    
    
End Sub

Private Sub Command2_Click()
vFinalize
End
End Sub

Private Sub Command3_Click()

Dim tabcon As TTABSOCK
Dim conf As TCCONFIG
Dim host(0 To 100) As Byte
Dim endereco(0 To 100) As Byte
Dim msknet(0 To 100) As Byte
Dim texto1(0 To 100) As Byte
Dim texto2(0 To 100) As Byte
Dim texto3(0 To 100) As Byte
Dim texto4(0 To 100) As Byte
Dim str As String
Dim str2 As String
Dim ci As Long
        
 If SelectedTermSock = 0 Then
  MsgBox "Escolha primeiramente um terminal", vbInformation, "SC505/Busca-Preço"
Else
        
    'variavel tabcon recebe os valores da função GetTabConectados
    tabcon = GetTabConectados(0)
    
    
    'IP do Servidor
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = T1B.Text
    For ci = 0 To Len(str) - 1
    conf.host(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.host(Len(str)) = 0
        
    'IP do Terminal
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = T2B.Text
    For ci = 0 To Len(str) - 1
    conf.endereco(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.endereco(Len(str)) = 0
    
    'mascara de rede
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = T3B.Text
    For ci = 0 To Len(str) - 1
    conf.msknet(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.msknet(Len(str)) = 0
        
    'Texto1
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = T4B.Text
    For ci = 0 To Len(str) - 1
    conf.texto1(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.texto1(Len(str)) = 0
        
    'Texto2
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = T5B.Text
    For ci = 0 To Len(str) - 1
    conf.texto2(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.texto2(Len(str)) = 0
    
    'Texto3
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = T6B.Text
    For ci = 0 To Len(str) - 1
    conf.texto3(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.texto3(Len(str)) = 0
    
    'Texto4
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = T7B.Text
    For ci = 0 To Len(str) - 1
    conf.texto4(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.texto4(Len(str)) = 0
    
    'Sock e tempo de exibição
    'conf.ID = tabcon.TabSock(0)
    conf.ID = SelectedTermSock
    conf.tempoexib = 5
        
    'envia configuração ao terminal através do arquivo conf
    bMandaConfig conf

End If
    
End Sub

Private Sub Command4_Click()
Dim tabcon As TTABSOCK
Dim texto1(0 To 100) As Byte
Dim texto2(0 To 100) As Byte
Dim str1 As String
Dim str2 As String
Dim ci As Long

If SelectedTermSock = 0 Then
  MsgBox "Escolha primeiramente um terminal", vbInformation, "SC505/Busca-Preço"
Else

        
    'variavel tabcon recebe os valores da função GetTabConectados
    tabcon = GetTabConectados(0)
    
    'converte a expresão abaixo para Byte e salva na variavel texto1
    str1 = T1A.Text
    For ci = 0 To Len(str1) - 1
    texto1(ci) = CByte(Asc(Mid(str1, ci + 1, 1)))
    Next
    texto1(Len(str1)) = 0
        
    'converte a expresão abaixo para Byte e salva na variavel texto1
    str2 = T2A.Text
    For ci = 0 To Len(str2) - 1
    texto2(ci) = CByte(Asc(Mid(str2, ci + 1, 1)))
    Next
    texto2(Len(str2)) = 0
        
    'envia mensagem ao display com 5 segundos de duração
    bSendDisplayMsg SelectedTermSock, texto1(0), texto2(0), 5, 0
 
 End If
 

End Sub

Private Sub Command5_Click()

Dim tabcon As TTABSOCK
Dim texto1(0 To 100) As Byte
Dim str1 As String
Dim ci As Long

If SelectedTermSock = 0 Then
  MsgBox "Escolha primeiramente um terminal", vbInformation, "SC505/Busca-Preço"
Else
        
    'variavel tabcon recebe os valores da função GetTabConectados
    tabcon = GetTabConectados(0)
    
    'Verifica a existencia de um arquivo
    'If FileExist("c:\tng.jpg") = False Then
    '    MsgBox "Arquivo não encontrado"
    '    End
    'Else
    '    MsgBox "Arquivo encontrado"
    'End If
        
    'converte a expresão abaixo para Byte e salva na variavel texto1
    str1 = Text1.Text
    
    For ci = 0 To Len(str1) - 1
        texto1(ci) = CByte(Asc(Mid(str1, ci + 1, 1)))
    Next
    
    texto1(Len(str1)) = 0
        
    'envia imagem ao display
    bSendImageFromFile SelectedTermSock, texto1(0), 128, 64, 1, 4, 5, 1
    
End If
            
    
End Sub

Private Sub Command6_Click()
If SelectedTermSock = 0 Then
  MsgBox "Escolha primeiramente um terminal", vbInformation, "SC505/Busca-Preço"
Else
  Timer2.Enabled = True
End If

End Sub

Private Sub Command7_Click()

Dim tabcon As TTABSOCK
Dim conf As TCUPDCONFIG
Dim str As String
Dim str2 As String
Dim ci As Long

If SelectedTermSock = 0 Then
  MsgBox "Escolha primeiramente um terminal", vbInformation, "SC505/Busca-Preço"
Else
  
  '  T1B.Text = ""
   ' T2B.Text = ""
    'T3B.Text = ""
  '  T4B.Text = ""
   ' T5B.Text = ""
    'T6B.Text = ""
   ' T7B.Text = ""

        
    'variavel tabcon recebe os valores da função GetTabConectados
    tabcon = GetTabConectados(0)
    
   ' conf.ID = tabcon.TabSock(0)
   
    conf.ID = SelectedTermSock
    
    'Gateway
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = Text7.Text
    For ci = 0 To Len(str) - 1
    conf.gateway(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.gateway(Len(str)) = 0
        
    'Servidor de Nomes
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = Text6.Text
    For ci = 0 To Len(str) - 1
    conf.nameserver(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.nameserver(Len(str)) = 0
    
    'Nome do Terminal
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = Text5.Text
    For ci = 0 To Len(str) - 1
    conf.tcname(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.tcname(Len(str)) = 0
        
    'Servidor de atualização
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = Text4.Text
    For ci = 0 To Len(str) - 1
    conf.updserv(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.updserv(Len(str)) = 0
        
    'Usuário
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = Text3.Text
    For ci = 0 To Len(str) - 1
    conf.upduser(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.upduser(Len(str)) = 0
    
    'Senha
    'converte a expressão abaixo para Byte e salva na variavel texto1
    str = Text2.Text
    For ci = 0 To Len(str) - 1
    conf.updpass(ci) = CByte(Asc(Mid(str, ci + 1, 1)))
    Next
    conf.updpass(Len(str)) = 0
    
    'envia configuração ao terminal através do arquivo conf
    bMandaUpdConfig conf
End If


End Sub

Private Sub Command8_Click()
If SelectedTermSock = 0 Then
  MsgBox "Escolha primeiramente um terminal", vbInformation, "SC505/Busca-Preço"
Else

 Timer3.Enabled = True
 
End If
 

End Sub

Private Sub Form_Load()
On Error GoTo dshdjshj
    Dim ci As Integer
    'inicializa conexão do Terminal e com o Servidor
    Dim nLoja  As Integer
    EscreveNoLog "Inicializando app"
    vInitialize
    EscreveNoLog "App inicializada com sucesso"
    EscreveNoLog "Ativando o servidor Gertec"
    TermGertecServer
    EscreveNoLog "Servidor Gertec Ativado com sucesso"
    SelectedTermSock = 0
    
    Timer4.Enabled = True
    nLoja = Trim(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "LojaAtiva"))
    
    Set clListaCampos = MontaListaCampos(nLoja)
    
Exit Sub
dshdjshj:
MsgBox Err.Description
End Sub

Private Sub Form_Unload(Cancel As Integer)
vFinalize
End
End Sub



Private Sub List1_Click()
Dim ci As Integer
Dim indice As Integer
Dim texto As String
Dim strAux As String
Dim vetor As Variant
Dim i As Integer

Dim d As String

'pega o índice do item clicado
indice = List1.ListIndex
'pega o conteudo do item clicado
texto = List1.Text

vetor = Split(texto, "|")

SelectedTermSock = vetor(0)

  

End Sub

Private Sub SSTab2_Click(PreviousTab As Integer)
If SSTab2.Tab = 1 Then

End If
End Sub

Private Sub Timer1_Timer()
On Error GoTo kdjskj
Dim ret As Long
Dim ID As Long
Dim Porta As Long
Dim buf(0 To 255) As Byte
Dim Nbr As Long
Dim texto1(0 To 100) As Byte
Dim texto2(0 To 100) As Byte
Dim texto3(0 To 100) As Byte
Dim str As String
Dim str1 As String
Dim str2 As String
Dim ci As Long

    Timer2.Enabled = False
    Timer3.Enabled = False
    
    'o timer foi configurado para a cada 1 segundo verificar se algum dado foi lido pela serial.

    'a variavel ret recebe os valores da serial.
    ret = bReceiveBarcode(ID, Porta, buf(0), Nbr)
    
    'verifica se algum valor foi recebido pela serial
    'se (ret <> 0) significa valor recebido)
    If (ret <> 0) Then
        
        'variável str recebe os dados recebidos da serial.
        
        str = ""
        For ci = 0 To 13
            str = str + Chr(buf(ci))
        Next
        
        EscreveNoLog "Recebido : " & str
        
        'exibe código de barras lido pela serial com # na frente.
       ' MsgBox ("Código de Barras: " & str & "    Verifique mensagem no display que foi passado o Código de Barras,após clicar em OK.")
        ListReceive.AddItem str
        
        
        'compara valor recebido pela serial com algum valor cadastrado.
        'se código de barras é igual ao marcado abaixo, exibe a mensagem definida
        EscreveNoLog "Pesquisando..." & str
        Set clRetorno = BuscaPreco_PesquisaProduto(Replace(str, "#", ""))
        
        If clRetorno.Count > 0 Then
           EscreveNoLog "Produto Localizado  --> Codigo: " & clRetorno("Codigo") & " - Nome : " & clRetorno("Nome") & " - Preço : " & Format(clRetorno("Preco"), "###,##0.00")
        'If (str = txtCodbar) Then
          'converte a expresão abaixo para Byte e salva na variavel texto1
          
          str1 = Left(clRetorno("Nome"), 20)
          For ci = 0 To Len(str1) - 1
                texto1(ci) = CByte(Asc(Mid(str1, ci + 1, 1)))
            Next
            texto1(Len(str1)) = 0
            
          'converte a expresão abaixo para Byte e salva na variavel texto2
          str2 = "R$ " & Format(clRetorno("Preco"), "###,##0.00")
          For ci = 0 To Len(str2) - 1
                texto2(ci) = CByte(Asc(Mid(str2, ci + 1, 1)))
            Next
            texto2(Len(str2)) = 0
            
          'converte a expresão abaixo para Byte e salva na variavel texto2
          str2 = "C:\preco.bmp"
          For ci = 0 To Len(str2) - 1
                texto3(ci) = CByte(Asc(Mid(str2, ci + 1, 1)))
          Next
          texto3(Len(str2)) = 0
          EscreveNoLog "Enviando retorno..."
          bSendProdPrice ID, texto1(0), texto2(0)   ', texto3(0), 5
          EscreveNoLog "Retorno Enviado"

        Else
           bSendProdNotFound ID
           EscreveNoLog "Produto " & str & " Localizado"
        End If
        

    End If
Exit Sub
kdjskj:
EscreveNoLog Err.Description

End Sub
Sub EscreveNoLog(cString As String)
On Error GoTo kdjskjd

txtLog = Date & " " & Time & " - " & cString & vbCrLf & txtLog
'txtLog.SetFocus
SendKeys "^{end}"


Exit Sub
kdjskjd:
MsgBox Err.Description
End Sub
Private Sub Timer2_Timer()
Dim tabcon As TTABSOCK
Dim conf As TCCONFIG
Dim host(0 To 100) As Byte
Dim endereco(0 To 100) As Byte
Dim msknet(0 To 100) As Byte
Dim texto1(0 To 100) As Byte
Dim texto2(0 To 100) As Byte
Dim texto3(0 To 100) As Byte
Dim texto4(0 To 100) As Byte
Dim str1 As Byte
Dim str2 As String
Dim ci As Long
        
'Timer recebe configurações do terminal
    T1B.Text = ""
    T2B.Text = ""
    T3B.Text = ""
    T4B.Text = ""
    T5B.Text = ""
    T6B.Text = ""
    T7B.Text = ""
    
    'variavel tabcon recebe os valores da função GetTabConectados
    tabcon = GetTabConectados(0)
    
   ' bPedeConfig tabcon.TabSock(0)
    
    'recebe valores de configuração do terminal selecionado
    bPedeConfig SelectedTermSock
    
    conf = bReceiveConfig
        
    'IP do Servidor
    str2 = ""
    For ci = 0 To 21
        If (conf.host(ci) >= 32) Then str2 = str2 + Chr(conf.host(ci))
    Next
    T1B.Text = str2
        
    'IP do Terminal
    str2 = ""
    For ci = 0 To 21
        If (conf.endereco(ci) >= 32) Then str2 = str2 + Chr(conf.endereco(ci))
    Next
    T2B.Text = str2
    
    'mascara de rede
    str2 = ""
    For ci = 0 To 21
        If (conf.msknet(ci) >= 32) Then str2 = str2 + Chr(conf.msknet(ci))
    Next
    T3B.Text = str2
        
    'Texto1
    str2 = ""
    For ci = 0 To 21
        If (conf.texto1(ci) >= 32) Then str2 = str2 + Chr(conf.texto1(ci))
    Next
    T4B.Text = str2
        
    'Texto2
    str2 = ""
    For ci = 0 To 21
        If (conf.texto2(ci) >= 32) Then str2 = str2 + Chr(conf.texto2(ci))
    Next
    T5B.Text = str2
    
    'Texto3
    str2 = ""
    For ci = 0 To 21
        If (conf.texto3(ci) >= 32) Then str2 = str2 + Chr(conf.texto3(ci))
    Next
    T6B.Text = str2
    
    'Texto4
    str2 = ""
    For ci = 0 To 21
        If (conf.texto4(ci) >= 32) Then str2 = str2 + Chr(conf.texto4(ci))
    Next
    T7B.Text = str2
    
    'Sock e tempo de exibição
    str2 = ""
    str2 = Chr(conf.tempoexib)
    Text1.Text = str2
    

End Sub

Private Sub Timer3_Timer()
Dim tabcon As TTABSOCK
Dim conf As TCUPDCONFIG
Dim str As String
Dim str2 As String
Dim ci As Long
'Timer recebe configurações do terminal
        
    Text2.Text = ""
    Text3.Text = ""
    Text4.Text = ""
    Text5.Text = ""
    Text6.Text = ""
    Text7.Text = ""
        
    'variavel tabcon recebe os valores da função GetTabConectados
    tabcon = GetTabConectados(0)
    
    'bPedeUpdConfig tabcon.TabSock(0)
    
    
    bPedeUpdConfig SelectedTermSock
      
    
    conf = bReceiveUpdConfig
        
    'IP do Servidor
    str2 = ""
    For ci = 0 To 21
        If (conf.gateway(ci) >= 32) Then str2 = str2 + Chr(conf.gateway(ci))
    Next
    Text7.Text = str2
        
    'IP do Terminal
    str2 = ""
    For ci = 0 To 21
        If (conf.nameserver(ci) >= 32) Then str2 = str2 + Chr(conf.nameserver(ci))
    Next
    Text6.Text = str2
    
    'mascara de rede
    str2 = ""
    For ci = 0 To 21
        If (conf.tcname(ci) >= 32) Then str2 = str2 + Chr(conf.tcname(ci))
    Next
    Text5.Text = str2
        
    'Texto1
    str2 = ""
    For ci = 0 To 21
        If (conf.updserv(ci) >= 32) Then str2 = str2 + Chr(conf.updserv(ci))
    Next
    Text4.Text = str2
        
    'Texto2
    str2 = ""
    For ci = 0 To 21
        If (conf.upduser(ci) >= 32) Then str2 = str2 + Chr(conf.upduser(ci))
    Next
    Text3.Text = str2
    
    'Texto3
    str2 = ""
    For ci = 0 To 21
        If (conf.updpass(ci) >= 32) Then str2 = str2 + Chr(conf.updpass(ci))
    Next
    Text2.Text = str2

End Sub

Private Sub Timer4_Timer()
Dim ci As Integer
Dim cj As Integer
Dim ptr(0 To 20) As Byte
Dim oip As String
Dim rip As String
Dim tipo As String
Dim rtipo As Long


List1.Clear

tabconec = GetTabConectados(0)
Numconec = tabconec.NumSockConec
   
ci = 0
cj = 0

For ci = 0 To 1020
   If tabconec.TabSock(ci) <> 0 Then
      'converte endereço de rede para formato ASC, e armazena na variável ptr
       TCinet_ntoa tabconec.TabIP(ci), ptr(0)
      'exibe o endereço de rede armazenado na variável oip
      oip = ""
       For cj = 0 To 20
          oip = oip & Chr(ptr(cj))
       Next
       
       rtipo = CInt(tabconec.TabSock(ci))
       
       If iTypeTerm(rtipo) = 0 Then
          tipo = "TC501"
       End If
       If iTypeTerm(rtipo) = 1 Then
          tipo = "Busca-Preço/TC502"
       End If
       If iTypeTerm(rtipo) = 2 Then
          tipo = "TC505"
       End If
       'MsgBox iTypeTerm(rtipo)
       rip = oip
       rip = tabconec.TabSock(ci) & " || " & tipo & " || " & oip
       List1.AddItem rip, ci
      
   End If
 '  ci = ci + 1
Next
    
 
End Sub

