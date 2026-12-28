VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form DetalheForma 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Forma de Pagamento"
   ClientHeight    =   3420
   ClientLeft      =   1260
   ClientTop       =   6555
   ClientWidth     =   7140
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form3"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   3420
   ScaleWidth      =   7140
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton Command2 
      BackColor       =   &H00C0C0C0&
      Caption         =   "C&ancela"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2295
      Width           =   1530
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Confirma"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1530
      Width           =   1530
   End
   Begin MSMask.MaskEdBox primeirovencimento 
      Height          =   345
      Left            =   3225
      TabIndex        =   1
      Top             =   2340
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   609
      _Version        =   393216
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "dd/mm/yy"
      Mask            =   "99/99/99"
      PromptChar      =   "_"
   End
   Begin VB.TextBox parcelas 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3225
      MaxLength       =   2
      TabIndex        =   0
      Top             =   1567
      Width           =   660
   End
   Begin VB.Image imdDinheiro 
      Height          =   990
      Left            =   15
      Picture         =   "DetalheForma.frx":0000
      Stretch         =   -1  'True
      Top             =   -15
      Visible         =   0   'False
      Width           =   7185
   End
   Begin VB.Image imgCartao 
      Height          =   990
      Left            =   0
      Picture         =   "DetalheForma.frx":51CA
      Stretch         =   -1  'True
      Top             =   -30
      Visible         =   0   'False
      Width           =   7185
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00004080&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   -120
      TabIndex        =   7
      Top             =   3210
      Width           =   7275
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00004080&
      Caption         =   "INFORMAÇÕES ADICIONAIS DA FORMA DE PAGAMENTO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   0
      TabIndex        =   6
      Top             =   960
      Width           =   7155
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Data do 1º Vencimento:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   330
      TabIndex        =   5
      Top             =   2370
      Width           =   2685
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "Numero de Parcelas:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   330
      TabIndex        =   4
      Top             =   1605
      Width           =   2400
   End
   Begin VB.Image imgCheque 
      Height          =   990
      Left            =   0
      Picture         =   "DetalheForma.frx":C8FC
      Stretch         =   -1  'True
      Top             =   0
      Visible         =   0   'False
      Width           =   7185
   End
End
Attribute VB_Name = "DetalheForma"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public nDiasIntervalo As Integer
Public vFormulario As String
Public vTipoPagamento As String
Public bVencimentoCliente As Boolean

Private Sub Command1_Click()
On Error GoTo dfkjdfk
        
        If IsNumeric(parcelas) And IsDate(primeirovencimento) Then
            If vFormulario = "FormasPG" Then
                FormasPG.nParcelasAReceber = parcelas
                FormasPG.dPrimeiroVencimento = primeirovencimento
            ElseIf vFormulario = "OS" Then
            
                AtendimentoServicos.nParcelasAReceber = parcelas
                AtendimentoServicos.dPrimeiroVencimento = primeirovencimento
            ElseIf vFormulario = "CheckOut" Then
            
                FormaPagtoCheckout.nParcelasAReceber = parcelas
                FormaPagtoCheckout.dPrimeiroVencimento = primeirovencimento
                                
            Else
                Orcamento.nParcelasAReceber = parcelas
                Orcamento.dPrimeiroVencimento = primeirovencimento
            End If
            Unload Me
        Else
            MsgBox "Dados informados não são validos", vbExclamation
        End If
        
Exit Sub
dfkjdfk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
        
        DetalheForma.Visible = False

End Sub

Private Sub Form_Activate()
On Error GoTo dfkjdfk

        
        
        
        primeirovencimento.Mask = ""
        If Not bVencimentoCliente Then
           primeirovencimento = Date + nDiasIntervalo
        End If
        primeirovencimento.Mask = "99/99/99"
        parcelas = "1"
        parcelas.SetFocus
        
        If vTipoPagamento = "A Receber & Crediario" Or vTipoPagamento = "Caixa" Then
            imdDinheiro.Visible = True
        ElseIf vTipoPagamento = "Cartao de Credito" Then
            imgCartao.Visible = True
        ElseIf vTipoPagamento = "Cheques Recebidos" Then
            imgCheque.Visible = True
        End If
        
        If vFormulario = "FormasPG" Then
            Me.Top = FormasPG.Top + FormasPG.Label4.Top + 350
            Me.Left = FormasPG.Left + FormasPG.dbgrid3.Left + 40
            Me.Height = (FormasPG.Top + FormasPG.Label4.Top + FormasPG.dbgrid2.Top + FormasPG.dbgrid2.Height - 320) - Me.Top
            Label3 = "INFORMAÇÕES ADICIONAIS DA FORMA DE PGAMENTO - " & UCase(FormasPG.data11.Recordset!descricao)
        ElseIf vFormulario = "OS" Then
            Me.Top = AtendimentoServicos.Top + AtendimentoServicos.Label4.Top + 350
            Me.Left = AtendimentoServicos.Left + AtendimentoServicos.dbgrid3.Left + 40
             
            Label3 = "INFORMAÇÕES ADICIONAIS DA FORMA DE PGAMENTO - " & UCase(AtendimentoServicos.data11.Recordset!descricao)
            
        ElseIf vFormulario = "CheckOut" Then
            Me.Top = FormaPagtoCheckout.Top + 350
            Me.Left = FormaPagtoCheckout.Left + 400
             
            Label3 = "INFORMAÇÕES ADICIONAIS DA FORMA DE PAGAMENTO"
            If bVencimentoCliente Then
                primeirovencimento.Enabled = False
            Else
                primeirovencimento.Enabled = True
            End If
            
            
        Else
            Me.Top = Orcamento.Top + Orcamento.dbgrid1.Top + Orcamento.dbgrid1.Height + 100
            Me.Left = Orcamento.Left + Orcamento.dbgrid1.Left
            'Me.Height = (Orcamento.Top + Orcamento.Text1.Top + Orcamento.Text1.Height - 250) - Me.Top
            Label3 = "INFORMAÇÕES ADICIONAIS DA FORMA DE PAGAMENTO - " & UCase(Orcamento.data11.Recordset!descricao)
        End If

Exit Sub
dfkjdfk:
MsgBox Err.Description
Resume Next
End Sub

 
Private Sub Form_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 13 Then
        SendKeys "{tab}"
    End If
    If KeyAscii = 27 Then
       Unload Me
    End If

End Sub

Private Sub Form_Resize()
   ' Label4.Top = Me.Height - Label4.Height
End Sub

Private Sub parcelas_GotFocus()

    parcelas.SelStart = 0
    parcelas.SelLength = Len(parcelas)

End Sub

Private Sub parcelas_LostFocus()
    
    If Len(Trim(parcelas)) = 0 Then
       If Not IsNumeric(parcelas) Then
          MsgBox "Informe o numero de parcelas", vbExclamation
       End If
    End If

End Sub


Private Sub primeirovencimento_GotFocus()
    
    primeirovencimento.SelStart = 0
    primeirovencimento.SelLength = Len(primeirovencimento)

End Sub

Private Sub primeirovencimento_LostFocus()
    
    If Not IsDate(primeirovencimento) Then
       MsgBox "Informe uma data valida", vbExclamation
    End If

End Sub
