VERSION 5.00
Begin VB.Form frmStatusImpressora 
   Caption         =   "Status da impressora"
   ClientHeight    =   7530
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5430
   LinkTopic       =   "Form1"
   ScaleHeight     =   7530
   ScaleWidth      =   5430
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   3000
      TabIndex        =   18
      Top             =   6840
      Width           =   1455
   End
   Begin VB.CommandButton btnCapturarStatus 
      Caption         =   "Capturar Status"
      Height          =   375
      Left            =   840
      TabIndex        =   17
      Top             =   6840
      Width           =   1455
   End
   Begin VB.Frame Frame1 
      Caption         =   "Indicadores"
      Height          =   6495
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   4935
      Begin VB.CheckBox cbCNPJ_IE_NaoProgramados 
         BackColor       =   &H80000004&
         Caption         =   "CNPJ/IE não programados"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   16
         Top             =   5520
         Width           =   2655
      End
      Begin VB.CheckBox cbComandoNaoExectado 
         BackColor       =   &H80000004&
         Caption         =   "Comando não executado"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   15
         Top             =   5880
         Width           =   2295
      End
      Begin VB.CheckBox cbTipoParametroInvalido 
         BackColor       =   &H80000004&
         Caption         =   "Tipo do parâmetro do CMD inválido"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   14
         Top             =   3360
         Width           =   2895
      End
      Begin VB.CheckBox cbMemoriaLotada 
         BackColor       =   &H80000004&
         Caption         =   "Memória fiscal lotada"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   13
         Top             =   3720
         Width           =   1935
      End
      Begin VB.CheckBox cbErroCMOS 
         BackColor       =   &H80000004&
         Caption         =   "Erro na RAM CMOS não volátil"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   12
         Top             =   4080
         Width           =   2535
      End
      Begin VB.CheckBox cbAliquotaNaoProgramada 
         BackColor       =   &H80000004&
         Caption         =   "Alíquota não programada"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   11
         Top             =   4440
         Width           =   2295
      End
      Begin VB.CheckBox cbAliquotasEsgotadas 
         BackColor       =   &H80000004&
         Caption         =   "Capacidade de alíquotas esgotada"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   10
         Top             =   4800
         Width           =   2895
      End
      Begin VB.CheckBox cbCancelamentoNaoPermitido 
         BackColor       =   &H80000004&
         Caption         =   "Cancelamento não permitido"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   9
         Top             =   5160
         Width           =   2535
      End
      Begin VB.CheckBox cbCupomFiscalAberto 
         BackColor       =   &H80000004&
         Caption         =   "Cupom fiscal aberto"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   8
         Top             =   2640
         Width           =   1695
      End
      Begin VB.CheckBox cbNumParametrosInvalido 
         BackColor       =   &H80000004&
         Caption         =   "Número de parâmetros do CMD inválido"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   7
         Top             =   3000
         Width           =   3135
      End
      Begin VB.CheckBox cbCmdInexistente 
         BackColor       =   &H80000004&
         Caption         =   "Comando inexistente"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   6
         Top             =   2280
         Width           =   2415
      End
      Begin VB.CheckBox cbCmdSemEsc 
         BackColor       =   &H80000004&
         Caption         =   "Primeiro dado do CMD não foi ESC (1Bh)"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   5
         Top             =   1920
         Width           =   3255
      End
      Begin VB.CheckBox cbImpressoraEmErro 
         BackColor       =   &H80000004&
         Caption         =   "Impressora em erro"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   4
         Top             =   1560
         Width           =   1815
      End
      Begin VB.CheckBox cbErroRelogio 
         BackColor       =   &H80000004&
         Caption         =   "Erro no relógio"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   3
         Top             =   1200
         Width           =   1695
      End
      Begin VB.CheckBox cbPoucoPapel 
         BackColor       =   &H80000004&
         Caption         =   "Pouco papel"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   2
         Top             =   840
         Width           =   1695
      End
      Begin VB.CheckBox cbFimPapel 
         BackColor       =   &H80000004&
         Caption         =   "Fim do papel"
         Enabled         =   0   'False
         Height          =   255
         Left            =   360
         TabIndex        =   1
         Top             =   480
         Width           =   1815
      End
   End
End
Attribute VB_Name = "frmStatusImpressora"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCapturarStatus_Click()
    Dim iRetorno As Integer
    Dim iACK As Integer
    Dim iST1 As Integer
    Dim iST2 As Integer
        
    iRetorno = Elgin.VerificaStatusImpressora(iACK, iST1, iST2)
    
    If (iRetorno = 1) Then
        'Decodificando o iST1
        If iST1 >= 128 Then                  'bit 7
            iST1 = iST1 - 128
            cbFimPapel.Value = 1
        End If
        If iST1 >= 64 Then                  'bit 6
            iST1 = iST1 - 64
            cbPoucoPapel.Value = 1
        End If
        If iST1 >= 32 Then                  'bit 5
            iST1 = iST1 - 32
            cbErroRelogio.Value = 1
         End If
         If iST1 >= 16 Then                  'bit 4
            iST1 = iST1 - 16
            cbImpressoraEmErro.Value = 1
         End If
         If iST1 >= 8 Then                  'bit 3
             iST1 = iST1 - 8
             cbCmdSemEsc.Value = 1
         End If
         If iST1 >= 4 Then                  'bit 2
            iST1 = iST1 - 4
            cbCmdInexistente.Value = 1
         End If
         If iST1 >= 2 Then                  'bit 1
            iST1 = iST1 - 2
            cbCupomFiscalAberto.Value = 1
         End If
         If iST1 >= 1 Then                  'bit 0
            iST1 = iST1 - 1
            cbNumParametroInvalido.Value = 1
         End If
         
         'Decodificando o iST2
         
         If iST2 >= 128 Then                  'bit 7
            iST2 = iST2 - 128
            cbTipoParametrosInvalido.Value = 1
         End If
         If iST2 >= 64 Then                  'bit 6
            iST2 = iST2 - 64
            cbMemoriaLotada.Value = 1
         End If
         If iST2 >= 32 Then                  'bit 5
            iST2 = iST2 - 32
            cbErroRAM.Value = 1
         End If
         If iST2 >= 16 Then                  'bit 4
            iST2 = iST2 - 16
            cbAliquotaNaoProgramada.Value = 1
         End If
         If iST2 >= 8 Then                  'bit 3
            iST2 = iST2 - 8
            cbAliquotasEsgotadas.Value = 1
         End If
         If iST2 >= 4 Then                  'bit 2
            iST2 = iST2 - 4
            cbCancelamentoNaoPermitido.Value = 1
         End If
         If iST2 >= 2 Then                  'bit 1
            iST2 = iST2 - 2
            cbCNPJ_IE_NaoProgramados.Value = 1
         End If
         If iST2 >= 1 Then                  'bit 0
            iST2 = iST2 - 1
            cbCmdNaoExecutado.Value = 1
         End If
    End If
    
    TrataRetorno (iRetorno)
    
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub
