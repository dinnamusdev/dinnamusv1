VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "msdatlst.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmEntregaVenda 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Entrega de Venda"
   ClientHeight    =   6495
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10050
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   10050
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Consultar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2670
      Left            =   60
      TabIndex        =   20
      Top             =   75
      Width           =   9915
      Begin VB.TextBox txtIndiceSequenciamento 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   3900
         TabIndex        =   4
         Top             =   1860
         Width           =   1425
      End
      Begin VB.TextBox txtSequencial 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   1680
         TabIndex        =   3
         Top             =   1860
         Width           =   2070
      End
      Begin VB.TextBox txtSituacaoVenda 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   420
         Left            =   4860
         Locked          =   -1  'True
         TabIndex        =   21
         Top             =   225
         Width           =   4920
      End
      Begin VB.TextBox txtCodigoVenda 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   1620
         TabIndex        =   1
         Top             =   705
         Width           =   3270
      End
      Begin MSComCtl2.DTPicker dtpData 
         Height          =   420
         Left            =   1620
         TabIndex        =   0
         Top             =   240
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   741
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   90046465
         CurrentDate     =   39354
      End
      Begin MSDataListLib.DataCombo dcConsultarVenda 
         Height          =   420
         Left            =   195
         TabIndex        =   2
         Top             =   1215
         Width           =   9645
         _ExtentX        =   17013
         _ExtentY        =   741
         _Version        =   393216
         Style           =   2
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier"
            Size            =   15
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   150
         Picture         =   "frmEntregaVenda.frx":0000
         Top             =   240
         Width           =   480
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3795
         TabIndex        =   28
         Top             =   1935
         Width           =   75
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Código"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   420
         Left            =   210
         TabIndex        =   27
         Top             =   705
         Width           =   1380
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Sequêncial:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   420
         Left            =   180
         TabIndex        =   26
         Top             =   1860
         Width           =   1470
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   780
         TabIndex        =   25
         Top             =   330
         Width           =   615
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Situação do Venda:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5430
         TabIndex        =   24
         Top             =   1950
         Width           =   4440
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Situação:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3720
         TabIndex        =   23
         Top             =   285
         Width           =   1095
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   195
         TabIndex        =   22
         Top             =   750
         Width           =   60
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00D7EBF0&
      Height          =   1035
      Left            =   75
      TabIndex        =   18
      Top             =   5370
      Width           =   9825
      Begin VB.CommandButton cmdImprimir 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Imprimir"
         Height          =   765
         Left            =   4275
         Picture         =   "frmEntregaVenda.frx":1CFA
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   165
         Width           =   1095
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "&Limpar"
         Height          =   765
         Left            =   210
         Picture         =   "frmEntregaVenda.frx":1FE5
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdClose 
         Caption         =   "&Fechar - Esc"
         Height          =   765
         Left            =   8610
         Picture         =   "frmEntregaVenda.frx":2427
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   180
         Width           =   1095
      End
      Begin Crystal.CrystalReport RelOrcamento 
         Left            =   0
         Top             =   0
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowCloseBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Height          =   855
         Left            =   30
         TabIndex        =   19
         Top             =   120
         Width           =   9750
      End
   End
   Begin VB.CommandButton command1 
      Caption         =   "&Fechar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Index           =   0
      Left            =   6210
      TabIndex        =   17
      Top             =   5385
      Width           =   2235
   End
   Begin VB.Frame fraEntrega 
      BackColor       =   &H00D7EBF0&
      Caption         =   "Uso Exclusivo Setor Entrega"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2520
      Left            =   75
      TabIndex        =   12
      Top             =   2775
      Width           =   9885
      Begin VB.CommandButton cmdEndereco 
         Caption         =   "&Endereço"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   6480
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   1455
         Width           =   1545
      End
      Begin VB.CommandButton cmdConferir 
         Caption         =   "&Conferir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   3975
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   675
         Width           =   1590
      End
      Begin VB.CommandButton cmdEntregarMercadoria 
         Caption         =   "&Entregar"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   765
         Left            =   8190
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   1440
         Width           =   1545
      End
      Begin MSMask.MaskEdBox mskDataHoraEntrega 
         DataSource      =   "datPrimaryRS"
         Height          =   330
         Left            =   3945
         TabIndex        =   9
         Top             =   1680
         Width           =   2325
         _ExtentX        =   4101
         _ExtentY        =   582
         _Version        =   393216
         Appearance      =   0
         BackColor       =   12648447
         Enabled         =   0   'False
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy  hh:mm:ss"
         PromptChar      =   "_"
      End
      Begin MSDataListLib.DataList dlRespEntrega 
         Height          =   300
         Left            =   240
         TabIndex        =   8
         Top             =   1695
         Width           =   3690
         _ExtentX        =   6509
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   12648447
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcConferente 
         Height          =   420
         Left            =   210
         TabIndex        =   5
         Top             =   690
         Width           =   3750
         _ExtentX        =   6615
         _ExtentY        =   741
         _Version        =   393216
         Appearance      =   0
         ListField       =   ""
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSDataListLib.DataCombo dcEntregador 
         Height          =   420
         Left            =   5580
         TabIndex        =   6
         Top             =   705
         Width           =   4110
         _ExtentX        =   7250
         _ExtentY        =   741
         _Version        =   393216
         Appearance      =   0
         ListField       =   ""
         Text            =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data/Hora Entrega"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   3945
         TabIndex        =   16
         Top             =   1410
         Width           =   2100
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Conferente"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   210
         TabIndex        =   15
         Top             =   390
         Width           =   1275
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Entregador(Delivery)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   5580
         TabIndex        =   14
         Top             =   375
         Width           =   2370
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Responsável Setor"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   285
         Left            =   255
         TabIndex        =   13
         Top             =   1365
         Width           =   2175
      End
   End
End
Attribute VB_Name = "frmEntregaVenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
 
Private nIndiceSequenciamentoPadrao As Double

Private Sub cmdClose_Click()
Unload Me
End Sub

Private Sub cmdConferir_Click()

If Len(Trim(txtCodigoVenda)) > 0 Then
    frmConferirItens.bEntregue = IIf(cmdEntregarMercadoria.Caption = "** ENTREGUE **", True, False)

    frmConferirItens.Seq = txtSequencial & "-" & txtIndiceSequenciamento
    frmConferirItens.CodigoVenda = txtCodigoVenda
    frmConferirItens.Show 1
End If
End Sub

Private Sub cmdEndereco_Click()
If IsNumeric(txtCodigoVenda) Then
naofaz = "S"
frmLocalEntrega.nCodigoVenda = CDbl(txtCodigoVenda)
Set frmLocalEntrega.dDao = dDaoDinnamusGeral
Set frmLocalEntrega.rstDadosEntrega = dDaoDinnamusGeral.Gerar_ResultSet_Editaval("select * from dadosorc where codigo=" & txtCodigoVenda, adOpenStatic, adLockOptimistic)
frmLocalEntrega.Show 1
End If
End Sub

Private Sub cmdEntregarMercadoria_Click()
On Error GoTo asdjks

If cmdEntregarMercadoria.Caption = "** ENTREGUE **" Then
   MsgBox "A Venda já foi entregue", vbInformation
   Exit Sub
End If

If txtSituacaoVenda <> "EFETIVADA" Then
   MsgBox "Documento pendente não pode ser entregue", vbInformation
   Exit Sub
End If

If Not IsNumeric(dcConferente.BoundText) Then
   MsgBox "Informe um conferente para realizar esta operação", vbInformation
   Exit Sub
End If

dlRespEntrega.BoundText = CodUsuario


If Len(Trim(dlRespEntrega)) = 0 Then
   MsgBox "Não existe um resp. pela entrega definido", vbInformation
   Exit Sub
End If
If Len(Trim(txtCodigoVenda)) = 0 Then
    MsgBox "Informe o codigo da venda", vbInformation
    Exit Sub
End If
If MsgBox("Confirma a Entrega da venda " & txtCodigoVenda & " ?", vbInformation + vbYesNo) = vbYes Then
   Dim bEntregarPosConferir As Boolean
   
   bEntregarPosConferir = IIf(IsNull(Form1.lojaAtual.Recordset.Fields("entregar_pos_conferir").Value), False, Form1.lojaAtual.Recordset.Fields("entregar_pos_conferir").Value)
   
   If bEntregarPosConferir Then
        Dim Tmp As New ADODB.Recordset
        Set Tmp = dDaoDinnamusGeral.GerarResultSet("select 1 from itensorc where Codigo=" & txtCodigoVenda & " HAVING isnull(sum(quantidade),0) <> isnull(sum(qtconf),0)")
        If Tmp.RecordCount > 0 Then
            MsgBox "ENTREGA NÃO AUTORIZADA. REALIZE A CONFERENCIA ANTES", vbExclamation
            Exit Sub
        End If
   End If
   
   
   If ProcessarEntrega(txtCodigoVenda, dlRespEntrega.BoundText, dcConferente.BoundText, IIf(Not IsNumeric(dcEntregador.BoundText), 0, dcEntregador.BoundText)) Then
      MsgBox "Procedimento de entrega realizado com sucesso !!!", vbInformation
      Dim rstTmp As New ADODB.Recordset
      Set rstTmp = dDaoDinnamusGeral.GerarResultSet("select entrega_nome,entrega_endereco from dadosorc where codigo=" & txtCodigoVenda)
      cmdEntregarMercadoria.Caption = "ENTREGUE"
      
      If rstTmp.RecordCount > 0 Then
         If IIf(IsNull(rstTmp.Fields("entrega_nome").Value), "", rstTmp.Fields("entrega_nome").Value) <> "" Or IIf(IsNull(rstTmp.Fields("entrega_endereco").Value), False, rstTmp.Fields("entrega_endereco").Value) <> "" Then
            Dim ret As String
            ret = InputBox("Imprimir comprovante de entrega", "Digite a quantidade de vias", "1")
            
            If IsNumeric(ret) Then
                ImprimirComprovante CInt(ret)
            End If
         End If
      End If
      LimparForm
      txtIndiceSequenciamento = nIndiceSequenciamentoPadrao
      txtSequencial.SetFocus
   Else
      MsgBox "Não foi possivel realizar o procedimento solicitado!!!", vbInformation
   End If
End If
    

 


Exit Sub
asdjks:

MsgBox Err.Description
Resume Next
End Sub
Private Sub cmdImprimir_Click()
On Error GoTo skjdksjdk
If Not cmdEntregarMercadoria.Caption = "** ENTREGUE **" Then
    MsgBox "Somente vendas entregues podem ser impressas", vbExclamation
    Exit Sub
End If

ret = InputBox("Imprimir comprovante de entrega", "Digite a quantidade de vias", "1")

If IsNumeric(ret) Then
    ImprimirComprovante CInt(ret)
End If

Exit Sub
skjdksjdk:
MsgBox Err.Description
End Sub

Private Sub ImprimirComprovante(copias As Integer)

On Error GoTo eorjkrj
If Not IsNumeric(txtCodigoVenda) Then Exit Sub



Dim pImpressoraSelecionada As Printer
Dim nPosicaoFimDoc As Double
Dim cDadosCompl As String
Dim cDadosCompl2 As String
Dim ArvImpresso2 As String
Dim vOperador As String
Dim cNomeImpressoraNFiscal As String

    bIgnoraFormActive = True
    Set pImpressoraSelecionada = pImpressoras.ImpressorasDisponiveis.Item(1)
    
    If Not pImpressoraSelecionada Is Nothing Then
         
           
         Set Printer = pImpressoraSelecionada
         
         RelOrcamento.Destination = crptToFile
         RelOrcamento.PrintFileName = "nota.txt"
         RelOrcamento.PrintFileType = crptText
         RelOrcamento.ProgressDialog = False
         RelOrcamento.ReportFileName = "entrega.rpt"
        
         RelOrcamento.ParameterFields(0) = "CodigoOrcamento;" & txtCodigoVenda & ";true"
           
         LogarRelatorio RelOrcamento
        
         RelOrcamento.Action = 1
         Dim j As Integer
            
         For i = 1 To copias
            Dim cConteudoDoArquivo As String
            Open RelOrcamento.PrintFileName For Input As #1
                 ArvImpresso2 = Input(LOF(1), #1)
            Close #1
            
            'Remove os caracteres especiais inseridos pelo crystal
            nPosicaoFimDoc = InStr(ArvImpresso2, "@@**dinnamus**@@")
            
            If nPosicaoFimDoc > 0 Then
               ArvImpresso2 = Mid(ArvImpresso2, 1, nPosicaoFimDoc - 1)
            End If
            
            Printer.Print ArvImpresso2
            For j = 1 To 5
                Printer.Print "" & vbCrLf
            Next
            'Printer.Print cDadosCompl2
            Printer.EndDoc
            
         'troconota.AcionaGuilhotinaLPT1 cNomeImpressoraNFiscal
         Next
         Imprimindo = True
         
         
    End If


Exit Sub
eorjkrj:
If Err.Number <> 32755 Then 'Impressao cancela pelo operador
    If Err.Number <> 484 Then
       MsgBox Err.Description & " - " & Err.Number
    Else
       MsgBox "O Sistema não pode detectar uma impressora. Esta nota de venda não sera impressa", vbInformation, "Impressora não detectada"
    End If
    Resume Next
    
End If

End Sub

Private Sub Command2_Click()
        LimparForm
        txtSequencial.SetFocus
End Sub

Private Sub dcConsultarVenda_GotFocus()
InicializaUI_dcConsultarVenda (dtpData)
End Sub

Private Sub dcConsultarVenda_LostFocus()

If IsNumeric(dcConsultarVenda.BoundText) Then
   txtCodigoVenda = dcConsultarVenda.BoundText
   VerificaSituacaoVenda (txtCodigoVenda)
Else
'   txtCodigoVenda = ""
End If

End Sub

Private Sub dtpData_Change()
        InicializaUI_dcConsultarVenda (dtpData)
End Sub

Private Sub dtpData_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 13 Then SendKeys "{tab}"
End Sub

Private Sub Form_Activate()
On Error GoTo kdjskdjk

If VerificaAcesso("RespSetorEntrega") = 0 Then
   Unload Me
   Exit Sub
End If
dtpData.Value = date

If Not IIf(IsNull(Form1.lojaAtual.Recordset!LocalizarVendaPeloCodigo), False, Form1.lojaAtual.Recordset!LocalizarVendaPeloCodigo) Then
   txtCodigoVenda.Locked = True
Else
   txtCodigoVenda.Locked = False
End If


DefinirIndiceSequenciamento

txtSequencial.SetFocus

Exit Sub
kdjskdjk:
MsgBox Err.Description
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then SendKeys "{tab}"
If KeyAscii = 27 Then
   If MsgBox("Confirma o fechamento do mod. de entrega de vendas?", vbInformation + vbYesNo) = vbYes Then Unload Me
   
End If


End Sub

Private Sub Form_Load()
On Error GoTo sjdsjhdj

Set dDaoDinnamusGeral = New DAO_DinnamuS.conexao

dDaoDinnamusGeral.AbrirConexaoUniversal True

If Not Inicializa_UI Then
   MsgBox "UI não pode ser inicializada" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation
   Unload Me
End If

Exit Sub
sjdsjhdj:
MsgBox Err.Description
End Sub

Function Inicializa_UI() As Boolean
On Error GoTo djshdj

If Not InicializaUI_dcConferentes() Then Exit Function

If Not InicializaUI_dcEntregador() Then Exit Function

If Not InicializaUI_dlRespEntrega(CInt(CodUsuario)) Then Exit Function

If Not InicializaUI_dcConsultarVenda(date) Then Exit Function

Inicializa_UI = True

Exit Function

djshdj:
MsgBox Err.Description

End Function
Function InicializaUI_dcConsultarVenda(dData As Date, Optional nCodigoVenda As Double) As Boolean
On Error GoTo kdfjdkj

Set dcConsultarVenda.RowSource = MontaListaVenda(dData, nCodigoVenda)
dcConsultarVenda.BoundColumn = "codigo"
dcConsultarVenda.ListField = "DadosVenda"

InicializaUI_dcConsultarVenda = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Function InicializaUI_dcConferentes() As Boolean
On Error GoTo kdfjdkj

Set dcConferente.RowSource = ListarConferentes()
dcConferente.BoundColumn = "codigo"
dcConferente.ListField = "nome"

InicializaUI_dcConferentes = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function
Function InicializaUI_dcEntregador() As Boolean
On Error GoTo kdfjdkj

Set dcEntregador.RowSource = ListarEntregador()
dcEntregador.BoundColumn = "codigo"
dcEntregador.ListField = "nome"

InicializaUI_dcEntregador = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Function InicializaUI_dlRespEntrega(nCodigoUsuarioRespEntrega As Integer) As Boolean
On Error GoTo kdfjdkj


Set dlRespEntrega.RowSource = ListarRespEntrega(nCodigoUsuarioRespEntrega)

dlRespEntrega.BoundColumn = "codigo"
dlRespEntrega.ListField = "Nome"

InicializaUI_dlRespEntrega = True

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
dDaoDinnamusGeral.FechaConexaoUniversal , True
End Sub

Function MontaListaVenda(dData As Date, Optional nCodigoVenda As Double) As ADODB.Recordset
On Error GoTo skdjskj

Dim rstDados As ADODB.Recordset

Dim cStringSQL As String

cStringSQL = "select replicate(' ', 15 - len(cast(do.codigo as varchar))) + " & _
             "cast(do.codigo as varchar) + " & _
             "' ' + left(do.vendedor,15) + replicate(' ' , 16-len(left(do.vendedor,15))) +" & _
             "replicate(' ', 8 - len(cast(cast( " + _
             "  do.valor " & _
             " as money) as varchar))) + " & _
             "cast(do.valor as varchar) " & _
             "DadosVenda, do.codigo, do.recebido,isnull(do.SetorEntrega_resp,0) SetorEntrega_resp  from dadosorc do where not isnull(recebido,'') in ('R','O','N') and isnull(recebido,'')<>'' and isnull(recebido,'')<>'G' and " & IIf(nCodigoVenda > 0, " codigo=" & nCodigoVenda, "data='" & Format(dData, "mm/dd/yy") & "'")
             

Set MontaListaVenda = dDaoDinnamusGeral.GerarResultSet(cStringSQL)

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Sub txtCodigoVenda_GotFocus()
If txtCodigoVenda.Locked Then txtSequencial.SetFocus
End Sub

Private Sub txtCodigoVenda_Lostfocus()
On Error GoTo kdskjdk

If IsNumeric(txtCodigoVenda) Then
   InicializaUI_dcConsultarVenda dtpData, txtCodigoVenda
   dcConsultarVenda.BoundText = txtCodigoVenda
   If Len(Trim(dcConsultarVenda)) = 0 Then
      MsgBox "Venda não localizada !!!!", vbInformation
      txtSituacaoVenda = ""
      txtCodigoVenda = ""
      txtCodigoVenda.SetFocus
   Else
      VerificaSituacaoVenda (txtCodigoVenda)
   End If
End If



Exit Sub
kdskjdk:
MsgBox Err.Description
End Sub


Function VerificaSituacaoVenda(nCodigo As Double) As String
On Error GoTo skdjskj
Dim rstTmp As ADODB.Recordset
InicializaUI_dcConsultarVenda dtpData, nCodigo
Set rstTmp = dcConsultarVenda.RowSource
With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("Codigo=" & nCodigo)
        If !recebido = "S" Then
           txtSituacaoVenda = "EFETIVADA"
           txtSituacaoVenda.BackColor = &HC0FFFF
           txtSituacaoVenda.ForeColor = &H0&
           ConsultarDetalhesDaVenda (nCodigo)
           If !SetorEntrega_Resp > 0 Then
              cmdEntregarMercadoria.Caption = "** ENTREGUE **"
              BloDesbloq True
           Else
              cmdEntregarMercadoria.Caption = "&Entregar"
              BloDesbloq False
           End If
           dcConferente.SetFocus
           
           
        Else
           txtSituacaoVenda = "*** PENDENTE ***"
           txtSituacaoVenda.BackColor = &HFF&
           txtSituacaoVenda.ForeColor = &HFFFF&
           cmdEntregarMercadoria.Caption = "&Entregar"
           dcConferente.BoundText = ""
           dcEntregador.BoundText = ""
           mskDataHoraEntrega = ""
           BloDesbloq True
        End If
        Dim clRetornoSequencial As Collection
      
        Set clRetornoSequencial = Atendimento_VerificarSequencial(dDaoDinnamusGeral, nCodigo)
            
        If clRetornoSequencial.Count > 0 Then
           txtSequencial = clRetornoSequencial("Sequencial")
           txtIndiceSequenciamento = clRetornoSequencial("IndicedDeSequenciamento")
        End If
        
     End If
End With



Exit Function
skdjskj:
MsgBox Err.Description
 
End Function
Function ConsultarDetalhesDaVenda(nCodigoVenda As Double) As Boolean
On Error GoTo sdjhsjhj

Dim cStringSQL As String
cStringSQL = "select isnull(SetorEntrega_Resp,0) SetorEntrega_Resp ,isnull(SetorEntrega_Entregador,0) SetorEntrega_Entregador,isnull(SetorEntrega_Conf,0)SetorEntrega_Conf ,isnull(SetorEntrega_DataHoraEntrega,'') SetorEntrega_DataHoraEntrega from dadosorc where codigo=" & nCodigoVenda

Set datPrimaryRs = dDaoDinnamusGeral.GerarResultSet(cStringSQL)
With datPrimaryRs
     dcConferente.BoundText = !setorEntrega_conf
     dcEntregador.BoundText = !setorEntrega_Entregador
     dlRespEntrega.BoundText = !SetorEntrega_Resp
     If !SetorEntrega_DataHoraEntrega <> CDate("01/01/1900") Then
         mskDataHoraEntrega = !SetorEntrega_DataHoraEntrega
     Else
        mskDataHoraEntrega = date & " " & Time
     End If
     
     
End With
ConsultarDetalhesDaVenda = True
Exit Function
sdjhsjhj:
MsgBox Err.Description
End Function


Function BloDesbloq(bFlag As Boolean)
dcConferente.Locked = bFlag
dcEntregador.Locked = bFlag
End Function

Function LimparForm()
On Error GoTo skdjskjdk

dcEntregador.BoundText = 0
dcConferente.BoundText = 0
dlRespEntrega.BoundText = 0
txtCodigoVenda = ""
dcConsultarVenda.BoundText = ""
mskDataHoraEntrega = ""
txtSituacaoVenda = ""
txtSequencial = ""



Exit Function
skdjskjdk:
MsgBox Err.Description

End Function

Function Limpa()

End Function

Sub DefinirIndiceSequenciamento()
On Error GoTo dksjdkj

Dim bGerarPorData As Boolean

If IIf(IsNull(Form1.lojaAtual.Recordset!TipoResetSequencialVenda), 0, Form1.lojaAtual.Recordset!TipoResetSequencialVenda) = 1 Then
   bGerarPorData = True
End If

txtIndiceSequenciamento = Atendimento_VerificarIndiceSequenciamento(dDaoDinnamusGeral, bGerarPorData, dtpData.Value)
nIndiceSequenciamentoPadrao = txtIndiceSequenciamento
Exit Sub
dksjdkj:
MsgBox Err.Description
End Sub

Private Sub txtIndiceSequenciamento_LostFocus()
On Error GoTo dkfjdkjf

If IsNumeric(txtIndiceSequenciamento) Then
    If CDbl(txtIndiceSequenciamento) <> nIndiceSequenciamentoPadrao Then
       If Not VerificarUsuarioPodeConsultaMovAnterior() Then
          txtIndiceSequenciamento = nIndiceSequenciamentoPadrao
          
          txtIndiceSequenciamento.SetFocus
       Else
           txtSequencial_KeyPress 13
       End If
    End If
Else
    txtIndiceSequenciamento = nIndiceSequenciamentoPadrao
End If


Exit Sub
dkfjdkjf:
MsgBox Err.Description
End Sub

Private Sub txtSequencial_GotFocus()
Me.KeyPreview = False
End Sub

Private Sub txtSequencial_KeyPress(KeyAscii As Integer)
On Error GoTo skdjsk

If KeyAscii = 13 Then
   If Not IsNumeric(txtSequencial) Then
      MsgBox "O Valor informado é inconsistente !!!", vbExclamation
      Exit Sub
   End If
   
   If Not IsNumeric(txtIndiceSequenciamento) Then
      MsgBox "O Valor informado é inconsistente !!!", vbExclamation
      txtIndiceSequenciamento = nIndiceSequenciamentoPadrao
      Exit Sub
   End If
   Dim nCodigoCotacao As Double
   nCodigoCotacao = Atendimento_ConsultarCotacao_PeloSequencial(dDaoDinnamusGeral, txtSequencial, txtIndiceSequenciamento, Form1.lojaAtual.Recordset!Codigo)
   If nCodigoCotacao > 0 Then
       txtCodigoVenda = nCodigoCotacao
       txtCodigoVenda_Lostfocus
   Else
      MsgBox "A Sequência informada não foi localizada", vbInformation
      Command2_Click
   End If
End If

Exit Sub
skdjsk:
MsgBox Err.Description

End Sub


Private Sub txtSequencial_LostFocus()
Me.KeyPreview = True
End Sub
