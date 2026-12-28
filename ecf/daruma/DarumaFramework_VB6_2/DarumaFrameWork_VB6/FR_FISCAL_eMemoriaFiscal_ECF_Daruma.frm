VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FR_FISCAL_eMemoriaFiscal_ECF_Daruma 
   Caption         =   "Método eMemoriaFiscal_ECF_Daruma"
   ClientHeight    =   5130
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5955
   LinkTopic       =   "Form1"
   ScaleHeight     =   5130
   ScaleWidth      =   5955
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Caption         =   "Completa ou Simplificada"
      Height          =   855
      Left            =   120
      TabIndex        =   19
      Top             =   960
      Width           =   5655
      Begin VB.OptionButton Opt_Simplificada 
         Caption         =   "Simplificada"
         Height          =   255
         Left            =   3000
         TabIndex        =   21
         Top             =   360
         Width           =   2535
      End
      Begin VB.OptionButton Opt_Completa 
         Caption         =   "Completa"
         Height          =   255
         Left            =   1080
         TabIndex        =   20
         Top             =   360
         Value           =   -1  'True
         Width           =   1695
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   4440
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton BT_Fechar 
      Caption         =   "Fechar"
      Height          =   495
      Left            =   4560
      TabIndex        =   18
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton BT_Enviar 
      Caption         =   "Enviar"
      Height          =   495
      Left            =   3000
      TabIndex        =   17
      Top             =   4440
      Width           =   1215
   End
   Begin VB.Frame Frame3 
      Caption         =   "Destino"
      Height          =   1095
      Left            =   120
      TabIndex        =   13
      Top             =   3120
      Width           =   5655
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   255
         Left            =   5040
         TabIndex        =   16
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox TB_Caminho 
         Height          =   285
         Left            =   240
         TabIndex        =   14
         Top             =   600
         Width           =   4695
      End
      Begin VB.Label Label4 
         Caption         =   "Destino do Arquivo:"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   360
         Width           =   2655
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Intervalo"
      Height          =   1095
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   5655
      Begin MSComCtl2.DTPicker DT_Final 
         Height          =   255
         Left            =   3720
         TabIndex        =   12
         Top             =   600
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   450
         _Version        =   393216
         Format          =   130088961
         CurrentDate     =   40896
      End
      Begin MSComCtl2.DTPicker DT_Inicial 
         Height          =   255
         Left            =   1680
         TabIndex        =   11
         Top             =   600
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   450
         _Version        =   393216
         Format          =   130088961
         CurrentDate     =   40896
      End
      Begin VB.TextBox TB_Final 
         Height          =   285
         Left            =   3720
         MaxLength       =   6
         TabIndex        =   7
         Top             =   600
         Width           =   1695
      End
      Begin VB.TextBox TB_Inicial 
         Height          =   285
         Left            =   1680
         MaxLength       =   6
         TabIndex        =   6
         Top             =   600
         Width           =   1695
      End
      Begin VB.ComboBox CBO_Intervalo 
         Height          =   315
         ItemData        =   "FR_FISCAL_eMemoriaFiscal_ECF_Daruma.frx":0000
         Left            =   240
         List            =   "FR_FISCAL_eMemoriaFiscal_ECF_Daruma.frx":000D
         TabIndex        =   5
         Text            =   "DATAM"
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label3 
         Caption         =   "Final:"
         Height          =   255
         Left            =   3720
         TabIndex        =   10
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label2 
         Caption         =   "Inicial:"
         Height          =   255
         Left            =   1680
         TabIndex        =   9
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Por:"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Relatório"
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5655
      Begin VB.CheckBox Chk_Imp 
         Caption         =   "Impressa"
         Height          =   255
         Left            =   4440
         TabIndex        =   3
         Top             =   360
         Width           =   975
      End
      Begin VB.CheckBox Chk_Ato 
         Caption         =   "Ato Cotepe"
         Height          =   255
         Left            =   2280
         TabIndex        =   2
         Top             =   360
         Width           =   1095
      End
      Begin VB.CheckBox Chk_Arq 
         Caption         =   "Arquivo"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Value           =   1  'Checked
         Width           =   855
      End
   End
End
Attribute VB_Name = "FR_FISCAL_eMemoriaFiscal_ECF_Daruma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub BT_Enviar_Click()
Dim Str_Tipo As String
Dim Str_Intervalo As String
Dim Str_Inicial As String
Dim Str_Final As String
Dim Str_Caminho As String
Dim Str_Replace As String
Dim Str_Replace2 As String
Dim Cont As Integer
Dim Int_Comp As Integer

        If Opt_Completa.Value = True Then
            Int_Comp = 1
        Else
            Int_Comp = 0
        End If
        
        Cont = 0
        Str_Caminho = TB_Caminho.Text
        If (TB_CaminhoRelatorio <> "") Then

            iRetorno = regAlterarValor_Daruma("START\LocalArquivosRelatorios", TB_CaminhoRelatorio)
        End If
        
        
        If (Chk_Arq.Value = 1) Then
            Str_Tipo = Str_Tipo + "ARQ+"
            Cont = Cont + 1
        End If
        
        If (Chk_Ato.Value = 1) Then
            Str_Tipo = Str_Tipo + "ATO+"
            Cont = Cont + 1
        End If

        If (Chk_Imp.Value = 1) Then
            Str_Tipo = Str_Tipo + "IMP+"
            Cont = Cont + 1
        End If
      
        If (Cont < 2) Then
            Str_Tipo = Left(Str_Tipo, Len(Str_Tipo) - 1)
        End If
            
            
        Str_Relatorio = CBO_Intervalo.Text
            
        If Str_Relatorio = "CRZ" Then
            Str_Inicial = TB_Inicial.Text
            Str_Final = TB_Final.Text
            iRetorno = eMemoriaFiscal_ECF_Daruma(Str_Inicial, Str_Final, Int_Comp, Str_Tipo)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        Else
            Str_Inicial = DT_Inicial.Value
            Str_Replace = Replace(Str_Inicial, "/", "")
            Str_Final = DT_Final.Value
            Str_Replace1 = Replace(Str_Final, "/", "")
            iRetorno = eMemoriaFiscal_ECF_Daruma(Str_Replace, Str_Replace1, Int_Comp, Str_Tipo)
            DarumaFramework_Mostrar_Retorno_ECF (iRetorno)
        End If
   

End Sub

Private Sub BT_Fechar_Click()
Unload Me
End Sub

Private Sub CBO_Intervalo_Click()
If CBO_Intervalo.Text = "CRZ" Or CBO_Intervalo.Text = "COO" Then
    DT_Inicial.Visible = False
    DT_Inicial.Enabled = False
    DT_Final.Visible = False
    DT_Final.Enabled = False
    TB_Inicial.Enabled = True
    TB_Inicial.Visible = True
    TB_Final.Enabled = True
    TB_Final.Visible = True
Else
    DT_Inicial.Visible = True
    DT_Inicial.Enabled = True
    DT_Final.Visible = True
    DT_Final.Enabled = True
    TB_Inicial.Enabled = False
    TB_Inicial.Visible = False
    TB_Final.Enabled = False
    TB_Final.Visible = False
End If
End Sub

