VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Begin VB.Form frmCaucao 
   BackColor       =   &H00DDEEF2&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Dados Complementares da Operação de Caução"
   ClientHeight    =   4695
   ClientLeft      =   9135
   ClientTop       =   5505
   ClientWidth     =   4365
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   4695
   ScaleWidth      =   4365
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command1 
      Caption         =   "&Fechar - Esc"
      Height          =   765
      Left            =   2820
      Picture         =   "Caucao.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3840
      Width           =   1095
   End
   Begin VB.CommandButton cmdUpdate 
      Caption         =   "&Gravar - F3"
      Height          =   765
      Left            =   150
      Picture         =   "Caucao.frx":0C02
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3840
      Width           =   1095
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3705
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   4245
      _ExtentX        =   7488
      _ExtentY        =   6535
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      WordWrap        =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Recompra"
      TabPicture(0)   =   "Caucao.frx":1676
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Resgate"
      TabPicture(1)   =   "Caucao.frx":1692
      Tab(1).ControlEnabled=   0   'False
      Tab(1).ControlCount=   0
      TabCaption(2)   =   "Renovação"
      TabPicture(2)   =   "Caucao.frx":16AE
      Tab(2).ControlEnabled=   0   'False
      Tab(2).ControlCount=   0
      Begin VB.Frame Frame1 
         Caption         =   "Dados da Operação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2880
         Left            =   165
         TabIndex        =   4
         Top             =   525
         Width           =   3960
         Begin VB.CommandButton cmdClose 
            Caption         =   "&Fechar - Esc"
            Height          =   765
            Left            =   1125
            Picture         =   "Caucao.frx":16CA
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   4440
            Width           =   1095
         End
         Begin MSMask.MaskEdBox mskValorRecompra 
            Height          =   345
            Left            =   2250
            TabIndex        =   0
            Top             =   600
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   609
            _Version        =   393216
            Appearance      =   0
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskEncargosRecompra 
            Height          =   345
            Left            =   2250
            TabIndex        =   1
            Top             =   1410
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   609
            _Version        =   393216
            Appearance      =   0
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskValorLiquidoRecompra 
            Height          =   345
            Left            =   2250
            TabIndex        =   2
            Top             =   2310
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   609
            _Version        =   393216
            Appearance      =   0
            Format          =   "R$#,##0.00;($#,##0.00)"
            PromptChar      =   "_"
         End
         Begin VB.Label Label4 
            Caption         =   "( = )"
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
            Left            =   2790
            TabIndex        =   13
            Top             =   1890
            Width           =   390
         End
         Begin VB.Label Label5 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " Valor do Liquido"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   105
            TabIndex        =   8
            Top             =   2310
            Width           =   2115
         End
         Begin VB.Label Label3 
            Caption         =   "( - )"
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
            Left            =   2820
            TabIndex        =   7
            Top             =   1065
            Width           =   330
         End
         Begin VB.Label Label2 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " Encargos Operacionais"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   105
            TabIndex        =   6
            Top             =   1410
            Width           =   2115
         End
         Begin VB.Label Label1 
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Caption         =   " Valor da Operação"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   105
            TabIndex        =   5
            Top             =   600
            Width           =   2115
         End
      End
   End
   Begin VB.Label Label6 
      BackColor       =   &H00C0FFFF&
      Height          =   885
      Left            =   -30
      TabIndex        =   12
      Top             =   3810
      Width           =   8820
   End
End
Attribute VB_Name = "frmCaucao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nValorRecompra As Currency

Private Sub cmdUpdate_Click()
If SSTab1.Tab = 0 Then
   Orcamento.nValorRecompra = mskValorLiquidoRecompra
   Orcamento.nOperacaoCaucao = 1
   Unload Me
End If
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub FlatBttn1_Click()
        
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
End Sub

Function Inicializa_UI() As Boolean
On Error GoTo KDJSK
               
If Not Inicializa_UI_Recompra(0) Then Exit Function
             
 
        
Inicializa_UI = True

Exit Function
KDJSK:
MsgBox Err.Description
End Function


Function Inicializa_UI_Recompra(nValorEncargos As Currency) As Boolean
On Error GoTo kjkdjksj

mskValorRecompra = Abs(nValorRecompra)

mskEncargosRecompra = Abs(nValorRecompra) * Round2(IIf(nValorEncargos = 0, Caucao_EncargosOperacionais(Form1.lojaAtual.Recordset!Codigo), nValorEncargos) / 100, 2)
mskValorLiquidoRecompra = CCur(mskValorRecompra) - CCur(mskEncargosRecompra)

Inicializa_UI_Recompra = True

Exit Function
kjkdjksj:
MsgBox Err.Description
End Function

Private Sub mskValor_Change()

End Sub

Private Sub Form_Load()

If Not Inicializa_UI() Then
   MsgBox "Não foi possível iniciar a UI .", vbYesNo + vbInformation, Me.Caption
   Exit Sub
End If
End Sub
