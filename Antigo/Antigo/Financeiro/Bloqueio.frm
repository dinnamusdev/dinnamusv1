VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form Bloqueio 
   BackColor       =   &H00DDECEE&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Bloqueio de Clientes Devedores"
   ClientHeight    =   2820
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6420
   Icon            =   "Bloqueio.frx":0000
   LinkTopic       =   "Form4"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   2820
   ScaleWidth      =   6420
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "&Visualizar"
      Height          =   765
      Left            =   2520
      Picture         =   "Bloqueio.frx":1CFA
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   1868
      Width           =   1095
   End
   Begin VB.TextBox dias 
      Height          =   300
      Left            =   3120
      TabIndex        =   4
      Text            =   "15"
      Top             =   495
      Width           =   765
   End
   Begin VB.Frame Frame1 
      Caption         =   "Opções de Bloqueio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1590
      Left            =   105
      TabIndex        =   1
      Top             =   75
      Width           =   2430
      Begin VB.OptionButton Option2 
         Caption         =   "Por &Período em Atraso"
         Height          =   255
         Left            =   180
         TabIndex        =   3
         Top             =   1035
         Width           =   1935
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Por &Dias de Atraso"
         Height          =   255
         Left            =   180
         TabIndex        =   2
         Top             =   450
         Value           =   -1  'True
         Width           =   1935
      End
   End
   Begin Crystal.CrystalReport cobranca 
      Left            =   1800
      Top             =   1200
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "cartacobranca1.rpt"
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
      WindowShowPrintSetupBtn=   -1  'True
   End
   Begin MSAdodcLib.Adodc clientes 
      Height          =   435
      Left            =   780
      Top             =   5145
      Visible         =   0   'False
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   767
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select codigo,nome from clientes where codigo=null ORDER BY NOME"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc areceber 
      Height          =   435
      Left            =   2475
      Top             =   5160
      Visible         =   0   'False
      Width           =   1470
      _ExtentX        =   2593
      _ExtentY        =   767
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sa;Persist Security Info=True;User ID=sa;Initial Catalog=principal;Data Source=matriz"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "select * from areceber where codigo=null"
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.TextBox codigo 
      Height          =   300
      Left            =   1440
      TabIndex        =   0
      Top             =   1320
      Visible         =   0   'False
      Width           =   735
   End
   Begin MSComDlg.CommonDialog impressora 
      Left            =   1965
      Top             =   1185
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox datai 
      Height          =   300
      Left            =   3120
      TabIndex        =   8
      Top             =   1080
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox dataf 
      Height          =   300
      Left            =   4860
      TabIndex        =   10
      Top             =   1065
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   8
      Format          =   "dd/mm/yyyy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.Label Label5 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   900
      Left            =   120
      TabIndex        =   13
      Top             =   1800
      Width           =   6180
   End
   Begin VB.Label label 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Até"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   4380
      TabIndex        =   9
      Top             =   1110
      Width           =   255
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "De"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   2745
      TabIndex        =   7
      Top             =   1125
      Width           =   195
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "( Nº de Dias em Atraso )"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   4125
      TabIndex        =   6
      Top             =   525
      Width           =   2070
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Dias"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   2745
      TabIndex        =   5
      Top             =   540
      Width           =   315
   End
   Begin VB.Label Label1 
      BackColor       =   &H00D9EEF2&
      BorderStyle     =   1  'Fixed Single
      Height          =   1485
      Left            =   2640
      TabIndex        =   11
      Top             =   180
      Width           =   3660
   End
End
Attribute VB_Name = "Bloqueio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_Click()
cliente = ""
End Sub

Private Sub cliente_KeyPress(KeyAscii As Integer)
On Error GoTo kjfkdjsfkd
            If KeyAscii = 13 Then
                
                If cliente Like "*#*" Then
                   clientes.RecordSource = "select CODIGO,NOME from clientes where codigo=" & Val(cliente) & " and loja=" & Form1.lojaAtual.Recordset!codigo
                Else
                   clientes.RecordSource = "select CODIGO,NOME from clientes where nome='" & cliente & "' and loja=" & Form1.lojaAtual.Recordset!codigo
                End If
                clientes.Refresh
               
                If clientes.Recordset.RecordCount > 0 Then
                   clientes.Recordset.MoveFirst
                   cliente = clientes.Recordset!nome
                   codigo = clientes.Recordset!codigo
                End If
             
               command1.SetFocus
               
            End If
            If Not cliente Like "*#*" Then
            If KeyAscii >= 32 Then
               clientes.RecordSource = "select CODIGO,NOME from clientes where NOME LIKE '" & cliente & "%' and loja=" & Form1.lojaAtual.Recordset!codigo & " ORDER BY NOME"
               clientes.Refresh
            End If
            End If
            Exit Sub
kjfkdjsfkd:
            MsgBox Err.Description
End Sub

Private Sub Command1_Click()
On Error GoTo sdsjdk
If Option1.Value = True Then
   ClientesBloqueio.tipo = "dias"
Else
   ClientesBloqueio.tipo = ""
End If
ClientesBloqueio.Show 1
Exit Sub
sdsjdk:
MsgBox Err.Description

End Sub

Private Sub Text2_Change()

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

   
End If


End Sub

Private Sub dataf_GotFocus()
dataf.SelStart = 0
dataf.SelLength = Len(dataf)

End Sub

Private Sub dataf_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If Not IsDate(dataf) Then
     MsgBox "Data invalida", vbInformation, "Data Final"
   Else
     command1.SetFocus
   End If
End If
End Sub

Private Sub datai_GotFocus()
datai.SelStart = 0
datai.SelLength = Len(datai)
End Sub

Private Sub datai_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
   If IsDate(datai) Then
      dataf.SetFocus
   Else
      MsgBox "Data invalida", vbInformation, "Data Inicial"
   End If
End If
End Sub

Private Sub dias_GotFocus()
dias.SelStart = 0
dias.SelLength = Len(dias)
End Sub

Private Sub dias_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  command1.SetFocus
End If
End Sub

Private Sub Form_Activate()
nRet = VerificaAcesso(Me.Name)
            If nRet = 0 Then
                MsgBox "Solicitação de Acesso Negado", vbCritical, "Acesso Negado"
                Unload Me
                Exit Sub
            End If

clientes.Refresh
End Sub

Private Sub Option1_Click()
If Option1.Value = True Then
    label.Enabled = False
    Label4.Enabled = False
    datai.Enabled = False
    dataf.Enabled = False
    
    Label2.Enabled = True
    dias.Enabled = True
    dias.SetFocus
End If
End Sub

Private Sub Option2_Click()
            If Option2.Value = True Then
               Label2.Enabled = False
               dias.Enabled = False
               
               label.Enabled = True
               Label4.Enabled = True
               datai.Enabled = True
               dataf.Enabled = True
               datai.SetFocus
            End If
End Sub
