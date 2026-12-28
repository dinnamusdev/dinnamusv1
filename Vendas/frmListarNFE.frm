VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "msdatgrd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmListarNFE 
   BackColor       =   &H00D7EBF0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Listagem de Notas Fiscais Eletrônicas"
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9930
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6150
   ScaleWidth      =   9930
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BackColor       =   &H00C0FFFF&
      Height          =   75
      Left            =   105
      TabIndex        =   23
      Top             =   960
      Width           =   9750
   End
   Begin VB.CommandButton cmdLImparFiltoPeriodo 
      Caption         =   "Limpar Filtra Periodo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5805
      TabIndex        =   22
      Top             =   1140
      Width           =   1950
   End
   Begin VB.CommandButton cmdFiltrarPeriodo 
      Caption         =   "Filtra Periodo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4425
      TabIndex        =   21
      Top             =   1140
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker dtInicio 
      Height          =   330
      Left            =   1110
      TabIndex        =   18
      Top             =   1140
      Width           =   1350
      _ExtentX        =   2381
      _ExtentY        =   582
      _Version        =   393216
      Format          =   93126657
      CurrentDate     =   43724
   End
   Begin VB.CommandButton cmdSalvarXML 
      BackColor       =   &H00FFFFFF&
      Caption         =   "XML"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   3525
      Picture         =   "frmListarNFE.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   4875
      Width           =   1620
   End
   Begin VB.CommandButton cmdListar 
      Caption         =   "Listagem"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8730
      OLEDropMode     =   1  'Manual
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   540
      Width           =   990
   End
   Begin VB.CommandButton cmdLimparFiltro 
      Caption         =   "Limpar Filtro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7200
      TabIndex        =   14
      Top             =   540
      Width           =   1515
   End
   Begin VB.CommandButton cmdDesmarcar 
      Caption         =   "Desmarcar Todas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5400
      TabIndex        =   12
      Top             =   540
      Width           =   1785
   End
   Begin VB.CommandButton cmdMarcar 
      Caption         =   "Marcar Todas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3870
      TabIndex        =   10
      Top             =   540
      Width           =   1530
   End
   Begin MSMask.MaskEdBox mskBuscar 
      Height          =   315
      Left            =   3075
      TabIndex        =   9
      Top             =   180
      Width           =   6660
      _ExtentX        =   11748
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin VB.ComboBox cbCampos 
      Height          =   315
      ItemData        =   "frmListarNFE.frx":039F
      Left            =   1155
      List            =   "frmListarNFE.frx":03B2
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   180
      Width           =   1935
   End
   Begin VB.CommandButton cmdSalvarPDF 
      BackColor       =   &H00FFFFFF&
      Caption         =   "PDF"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   1800
      Picture         =   "frmListarNFE.frx":03F8
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4875
      Width           =   1620
   End
   Begin VB.CommandButton cmdRel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Relatório"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   6900
      Picture         =   "frmListarNFE.frx":097C
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4875
      Width           =   1620
   End
   Begin VB.CommandButton cmdEnviarEmail 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Email"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   5205
      Picture         =   "frmListarNFE.frx":107E
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4875
      Width           =   1620
   End
   Begin VB.CommandButton cmdFechar 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1125
      Left            =   8610
      Picture         =   "frmListarNFE.frx":1780
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4860
      Width           =   1140
   End
   Begin VB.CommandButton cmdPesquisar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Pesquisar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1110
      Left            =   105
      Picture         =   "frmListarNFE.frx":1E82
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4875
      Width           =   1620
   End
   Begin MSDataGridLib.DataGrid dbgNFEs 
      Height          =   3180
      Left            =   60
      TabIndex        =   0
      Top             =   1620
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   5609
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   12
      BeginProperty Column00 
         DataField       =   "marcar"
         Caption         =   "<Marcar>"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "<SIM>"
            FalseValue      =   ""
            NullValue       =   ""
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "NumeroNotaFiscal"
         Caption         =   "Nro.Nota"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "Serie"
         Caption         =   "Serie"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "Modelo"
         Caption         =   "Modelo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "NumeroNotaSistema"
         Caption         =   "Nota Sistema"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "emissao"
         Caption         =   "Emissão"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "destinatario"
         Caption         =   "Destinatário"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "ChaveDeAcesso"
         Caption         =   "Chave De Acesso"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "Protocolo"
         Caption         =   "Protocolo"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   "Cancelamento"
         Caption         =   "Cancelado"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   "datarec"
         Caption         =   "Dt. Autorização"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/mm/yyyy hh:mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   "notadenegada"
         Caption         =   "Denegada"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   3
         BeginProperty Column00 
            Alignment       =   2
            Locked          =   -1  'True
            ColumnWidth     =   810,142
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1110,047
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   494,929
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1154,835
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1140,095
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   3209,953
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   3404,977
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   1454,74
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column10 
         EndProperty
         BeginProperty Column11 
         EndProperty
      EndProperty
   End
   Begin Crystal.CrystalReport Visao 
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "relnfe.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin MSComCtl2.DTPicker dtFinal 
      Height          =   330
      Left            =   3060
      TabIndex        =   20
      Top             =   1140
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   582
      _Version        =   393216
      Format          =   93126657
      CurrentDate     =   43724
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "até"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   2625
      TabIndex        =   19
      Top             =   1185
      Width           =   510
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   120
      TabIndex        =   17
      Top             =   1185
      Width           =   900
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "[ ESPAÇO ] - Marca/Desmarca NFE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   135
      TabIndex        =   13
      Top             =   585
      Width           =   4530
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Localizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   210
      TabIndex        =   7
      Top             =   180
      Width           =   945
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1275
      Left            =   45
      TabIndex        =   3
      Top             =   4800
      Width           =   9795
   End
   Begin VB.Label Label4 
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
      Height          =   1545
      Left            =   75
      TabIndex        =   11
      Top             =   60
      Width           =   9780
   End
   Begin VB.Menu nfemenu 
      Caption         =   "NFE"
      Visible         =   0   'False
      Begin VB.Menu importaxml 
         Caption         =   "Importar Xml da NFE Selecionada"
      End
      Begin VB.Menu importartodos 
         Caption         =   "Importar Todos os Xml para o Banco"
      End
   End
End
Attribute VB_Name = "frmListarNFE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private bFormActive As Boolean
Public dDaoConsulta As New DAO_DinnamuS.conexao

Private Sub cbCampos_DropDown()
mskBuscar.Mask = ""
mskBuscar = ""
End Sub

Private Sub cbCampos_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
mskBuscar.SetFocus
End If
End Sub

Private Sub cmdDesmarcar_Click()
On Error GoTo SKJDSKJDA

Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgNFEs.DataSource
If Len(Trim(rstTmp.Filter)) > 0 Then
   If rstTmp.RecordCount > 0 Then
      If rstTmp.RecordCount > 0 Then
         rstTmp.MoveFirst
         While Not rstTmp.EOF
            rstTmp.Find "marcar='True'"
            
            If Not rstTmp.EOF Then
               rstTmp.Fields("marcar").Value = False
               rstTmp.UpdateBatch adAffectCurrent
               rstTmp.MoveNext
            End If
         Wend
         Set dbgNFEs.DataSource = rstTmp
      End If
   End If
End If

Exit Sub
SKJDSKJDA:
MsgBox Err.Description
End Sub

Private Sub cmdEnviarEmail_Click()
On Error GoTo skdjskjdk

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNFEs.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        Dim cNomeArquivo As String
        Dim cNomeArquivoPDF As String
        Dim cEmail As String
        Dim clArquivos As New Collection
        If Not IsNull(.Fields("protocolo").Value) Then
        
           cNomeArquivoPDF = GerarPDF()
        
           cNomeArquivo = NFe_PegarXML(.Fields("codigonfe").Value)
           
           cEmail = NFe_PegarEmail(.Fields("codigonfe").Value)
           
           clArquivos.Add cNomeArquivo
           clArquivos.Add cNomeArquivoPDF
           'BuscaArquivo_2
                                          
           If Email_Enviar(cEmail, "NOTA FISCAL ELETRONICA (" & .Fields("CHAVEDEACESSO").Value & ")", Form1.lojaAtual.Recordset.Fields("nome").Value, clArquivos) Then
              MsgBox "Email enviado com sucesso", vbInformation
           Else
              MsgBox "Não foi possível enviar o email", vbExclamation
           End If
                                          
           If Dir(cNomeArquivoPDF) <> "" Then
              Kill cNomeArquivoPDF
           End If
           
           'If Not UCase(cNomeArquivo) Like "*INFE*" Then
           '   If Dir(cNomeArquivo) <> "" Then
           '       Kill cNomeArquivo
           '   End If
           'End If
        Else
            MsgBox "A NFE não esta protocolada", vbExclamation
        End If
     End If
End With


Exit Sub
skdjskjdk:
MsgBox Err.Description
Resume Next
End Sub
Function NFe_PegarEmail(nCodigoNFE_IDe As Double) As String
On Error GoTo skjdksj
Dim cRetorno As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDaoNFE.GerarResultSet("select dbo.deixarsomentenumeros(isnull(identificacao,'')) identificacao ,isnull(email,'') email from nfe_dest where codigonfe=" & nCodigoNFE_IDe)

If rstTmp.Fields("email").Value = "" Then
   Dim cIdentificacao As String
   
   cIdentificacao = rstTmp.Fields("identificacao").Value
   
   Set rstTmp = getDaoNFE.GerarResultSet("select isnull(email,'') email from clientes where dbo.deixarsomentenumeros(cpf)='" & cIdentificacao & "' and isnull(email,'')<>''")
   
   cRetorno = rstTmp.Fields("email").Value
   
Else
   cRetorno = rstTmp.Fields("email").Value
    
End If


NFe_PegarEmail = cRetorno

Exit Function
skjdksj:

End Function

Function NFe_PegarXML(nCodigoNFE_IDe As Double) As String
On Error GoTo sdjsjkdjsk
Dim cNomeArquivo As String
Dim cChaveDeAcesso As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDaoNFE.GerarResultSet("select ide.chavedeacesso, ide.protocolo ,xml.* from NFE_XmlTransmitidos xml right outer join nfe_ide ide on ide.codigonfe=xml.CodigoNFe_IDe where ide.codigonfe=" & nCodigoNFE_IDe)
cChaveDeAcesso = DeixarSomenteNumero(rstTmp.Fields("chavedeacesso").Value)

With rstTmp
    If .RecordCount > 0 And IIf(IsNull(rstTmp.Fields("id").Value), 0, rstTmp.Fields("id").Value) > 0 Then

       cNomeArquivo = Replace(CurDir & "\" & cChaveDeAcesso & "-nfe.xml", "\\", "\")
 
       If BlobToFile(rstTmp!XML, cNomeArquivo) Then
          NFe_PegarXML = cNomeArquivo
       End If
    Else
       If IsNull(rstTmp.Fields("protocolo").Value) Then
           NFe_PegarXML = Replace(CurDir & "\iNfe\temp\" & cChaveDeAcesso & "-nfe.xml", "\\", "\")
       Else
         NFe_PegarXML = Replace(CurDir & "\iNfe\XmlTransmitidos\" & cChaveDeAcesso & "-nfe.xml", "\\", "\")
       End If
    End If
End With

Exit Function
sdjsjkdjsk:
MsgBox Err.Description


End Function
Private Sub cmdFechar_Click()
Unload Me
End Sub

Private Sub cmdFiltrarPeriodo_Click()
On Error GoTo skdjskjd
If Not IsDate(dtInicio.Value) Then
   MsgBox "Informe uma data inicial válida", vbExclamation
   Exit Sub
End If


If Not IsDate(dtFinal.Value) Then
   MsgBox "Informe uma data final válida", vbExclamation
   Exit Sub
End If

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNFEs.DataSource


'If rstTmp.RecordCount > 0 Then

   rstTmp.Filter = adFilterNone
   rstTmp.Filter = "protocolo<>null and  datarec>='" & Format(dtInicio.Value, "YYYY-MM-DD") & " 00:00:00' and datarec <='" & Format(dtFinal.Value, "YYYY-MM-DD") & " 23:59:59'"
   Set dbgNFEs.DataSource = rstTmp
'End If





Exit Sub
skdjskjd:
MsgBox Err.Description
End Sub

Private Sub cmdLImparFiltoPeriodo_Click()
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNFEs.DataSource

rstTmp.Filter = adFilterNone

Set dbgNFEs.DataSource = rstTmp

End Sub

Private Sub cmdLimparFiltro_Click()
On Error GoTo sskjdsk

If cbCampos = "DESTINATÁRIO" Then
  ' If Len(Trim(mskBuscar)) = 0 Then
      Dim rstTmp As New ADODB.Recordset
      Set rstTmp = dbgNFEs.DataSource
      If Len(Trim(rstTmp.Filter)) > 0 Then
         rstTmp.Filter = ""
      End If
      Set dbgNFEs.DataSource = rstTmp
      mskBuscar = ""
  ' End If
Else
    MsgBox "O LIMPEZA DO FILTRO ESTÁ DISPONÍVEL APENAS PARA BUSCA PELO DESTINATÁRIO", vbExclamation
End If


Exit Sub
sskjdsk:
MsgBox Err.Description
End Sub

Private Sub cmdListar_Click()
On Error GoTo skjdsjk
    
    Dim rstTmp As New ADODB.Recordset
    Dim cLista As String
    Set rstTmp = dbgNFEs.DataSource
    
    If rstTmp.RecordCount > 0 Then
        rstTmp.MoveFirst
        While Not rstTmp.EOF
             rstTmp.Find "marcar=true"
             If Not rstTmp.EOF Then
                cLista = cLista & IIf(Len(Trim(cLista)) > 0, ",", "") & rstTmp.Fields("numeronotafiscal").Value
                rstTmp.MoveNext
             End If
             
        Wend
        If Len(Trim(cLista)) = 0 Then
            MsgBox "NÃO FOI SELECIONADA NENHUMA NFE", vbExclamation, "LISTAGEM NFE"
        Else
            LogarRelatorio Visao
            Visao.ParameterFields(0) = "DataInicial;Date(" & Format(date, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
            Visao.ParameterFields(1) = "DataFinal;Date(" & Format(date, "yyyy,mm,dd") & ")Time(00,00,00,000);True"
            Visao.ParameterFields(2) = "LISTA;" & cLista & ";True"
            Visao.Action = 1
        End If
    End If
    
    
    
Exit Sub
skjdsjk:
MsgBox Err.Description
End Sub

Private Sub cmdMarcar_Click()
On Error GoTo sdkjsdkjk
    
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgNFEs.DataSource
    If Len(Trim(rstTmp.Filter)) > 0 Then
       If rstTmp.RecordCount > 0 Then
          If rstTmp.RecordCount > 0 Then
             rstTmp.MoveFirst
             While Not rstTmp.EOF
                rstTmp.Fields("marcar").Value = True
                rstTmp.UpdateBatch adAffectCurrent
                rstTmp.MoveNext
             Wend
             Set dbgNFEs.DataSource = rstTmp
          End If
       End If
    Else
        dDaoConsulta.ExecutaSQL "update nfe_ide set X509Certificate='<SIM>'"
        AtualizarGridNFE
    End If

Exit Sub
sdkjsdkjk:
MsgBox Err.Description

End Sub

Private Sub cmdPesquisar_Click()
On Error GoTo sdkjsdkjk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNFEs.DataSource

If rstTmp.AbsolutePosition > 0 Then
   If Not IsNull(rstTmp.Fields("NumeroNotaSistema").Value) Then
      frmNotaFiscalEletronica.bPesquisaFeitoListagemNFE = IIf(rstTmp.Fields("notadenegada").Value = "SIM", True, False)
      frmNotaFiscalEletronica.txtCodigoNota = rstTmp.Fields("NumeroNotaSistema").Value
   End If
   Unload Me
End If

Exit Sub
sdkjsdkjk:
MsgBox Err.Description
Resume Next
End Sub

Private Sub cmdRel_Click()
On Error GoTo skjdsjk
    frmListarNFE_Rel.Show 1
    
Exit Sub
skjdsjk:
MsgBox Err.Description
End Sub


Private Sub cmdSalvarPDF_Click()

On Error GoTo skdjskjdk


Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNFEs.DataSource

With rstTmp
     rstTmp.Filter = "marcar=true"

     If .AbsolutePosition > 0 Then
        
        Dim cNomeArquivo As String
        Dim cNomeArquivoPDF As String
        Dim cEmail As String
        Dim clArquivos As New Collection
        If Not IsNull(.Fields("protocolo").Value) Then
            
           Dim cCaminho As String
           Dim cProtocolo As String
           Dim cCancelado As String

           cCaminho = BuscaDiretorioCPU(Me.hWnd, "INFORME O LOCAL PARA SALVAR O PDF")

           If Len(Trim(cCaminho)) = 0 Then Exit Sub
           
           .MoveFirst
           While Not .EOF
                cNomeArquivo = NFe_PegarXML(.Fields("codigonfe").Value)
                cProtocolo = IIf(IsNull(.Fields("protocolo").Value), "", .Fields("protocolo").Value)
                cCancelado = UCase(IIf(IsNull(.Fields("cancelamento").Value), "NAO", .Fields("cancelamento").Value))
                If cProtocolo <> "" And cCancelado = "NAO" Or cCancelado = "" Then
                    cEmail = NFe_PegarEmail(.Fields("codigonfe").Value)
                    
                    NFe_PegarPDF cNomeArquivo, cProtocolo, cCaminho
                    
                    cNomeArquivoPDF = cCaminho & "\" & DeixarSomenteNumero(Dir(cNomeArquivo)) & ".pdf"
                    
                    clArquivos.Add cNomeArquivoPDF
                 End If
                
                .MoveNext
           Wend
           If clArquivos.Count > 0 Then
           Dim cNomeArquivoZIP As String
           cNomeArquivoZIP = cCaminho & "\" & "pdf" & Format(Now, "mmddyyyyHHMMSS") & ".zip"
           cNomeArquivoZIP = Replace(cNomeArquivoZIP, "\\", "\")
            
           ZipArquivo clArquivos, cNomeArquivoZIP, False
           
            For i = 1 To clArquivos.Count
               ' If Not LCase(clArquivos(i)) Like "*infe*" Then
                   Kill clArquivos(i)
               ' End If
             Next
           
           If Dir(cNomeArquivoZIP, vbArchive) <> "" Then
             '// FileCopy cNomeArquivo, Replace(cCaminho & "\" & cnomeArquivoSimples, "\\", "\")
              cmdDesmarcar_Click
              MsgBox "Arquivo copiado com sucesso" & vbCrLf & vbCrLf & cNomeArquivoZIP, vbInformation, "Procedimento OK"
              
           Else
               MsgBox "Não foi possível compactar os arquivos", vbExclamation, "Procedimento não realizado"
          
           End If
         End If
           
         
           
        Else
            MsgBox "A NFE não esta protocolada", vbExclamation
        End If
     End If
End With


Exit Sub
skdjskjdk:
MsgBox Err.Description
Resume Next
End Sub

Private Function GerarPDF() As String

On Error GoTo skdjskjdk
Dim cPDF As String

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNFEs.DataSource

With rstTmp
     If .AbsolutePosition > 0 Then
        Dim cNomeArquivo As String
        Dim cNomeArquivoPDF As String
        Dim cEmail As String
        Dim clArquivos As New Collection
        Dim cNomeArquivoXML As String
        Dim cArquivo As String
        If Not IsNull(.Fields("protocolo").Value) Then
            
           Dim cCaminho As String

           cCaminho = CurDir
           
           cNomeArquivoPDF = .Fields("chavedeacesso").Value & ".pdf"
           
           
           cNomeArquivoXML = NFe_PegarXML(.Fields("codigonfe").Value)
           
          ' MsgBox "XML : " & cNomeArquivoXML
           
           ' = cCaminho & "\" & DeixarSomenteNumero(Dir(cNomeArquivo)) & ".pdf"
           
           If Len(Trim(cCaminho)) = 0 Then Exit Function
           
           NFe_PegarPDF cNomeArquivoXML, IIf(IsNull(.Fields("protocolo").Value), "", .Fields("protocolo").Value), cCaminho
           
           cArquivo = cCaminho & "\" & Replace(UCase(.Fields("chavedeacesso").Value), "NFE", "") & ".pdf"
           
           'InputBox "", "", cArquivo
           
           If Len(Trim(Dir(cArquivo, vbArchive))) > 0 Then
              cPDF = cArquivo
           End If
           
        End If
        
     End If
     
End With

GerarPDF = cPDF

Exit Function
skdjskjdk:
MsgBox Err.Description

End Function


Private Sub Command1_Click()

End Sub

Private Sub Command2_Click()
  
End Sub

Private Sub cmdSalvarXML_Click()

On Error GoTo skdjskjdk


Dim rstTmp As New ADODB.Recordset
Set rstTmp = dbgNFEs.DataSource

With rstTmp

    ' rstTmp.Filter = adFilterNone
     rstTmp.Filter = "marcar=true"
     
     If .RecordCount > 0 Then
        
        If .RecordCount > 900 Then
            MsgBox "O limite de 900 arquivos xml foi excedido" & vbCrLf & vbCrLf & "Foram selecionados " & .RecordCount, vbInformation
            Exit Sub
        End If
        Dim cCaminho As String
        cCaminho = BuscaDiretorioCPU(Me.hWnd, "INFORME O LOCAL PARA SALVAR O XML")
        If Len(Trim(cCaminho)) = 0 Then Exit Sub
    
        Dim cNomeArquivo As String
        Dim cNomeArquivoPDF As String
        Dim cEmail As String
        Dim clArquivos As New Collection
        Dim cnomeArquivoSimples As String
        
        
        .MoveFirst
        Dim cNomeNovoArquivo As String
        While Not .EOF
        
           cNomeArquivo = NFe_PegarXML(.Fields("codigonfe").Value)
        
           If UCase(IIf(IsNull(.Fields("cancelamento").Value), "NAO", .Fields("cancelamento").Value)) = "SIM" Then
              cNomeNovoArquivo = Replace(cNomeArquivo, ".xml", ".xml.cancelada")
              If Dir(cNomeNovoArquivo, vbArchive) <> "" Then
                 Kill cNomeNovoArquivo
              End If
              Name cNomeArquivo As cNomeNovoArquivo
              cNomeArquivo = cNomeNovoArquivo
           End If
           
           
            If Dir(cNomeArquivo, vbArchive) <> "" Then
               clArquivos.Add cNomeArquivo
            End If
            .MoveNext
         Wend
         If clArquivos.Count > 0 Then
           Dim cNomeArquivoZIP As String
           cNomeArquivoZIP = cCaminho & "\" & "Xml" & Format(Now, "mmddyyyyHHMMSS") & ".zip"
           cNomeArquivoZIP = Replace(cNomeArquivoZIP, "\\", "\")
            
           ZipArquivo clArquivos, cNomeArquivoZIP, False
           
            For i = 1 To clArquivos.Count
                If Not LCase(clArquivos(i)) Like "*infe*" Then
                   Kill clArquivos(i)
                End If
             Next
           
           If Dir(cNomeArquivoZIP, vbArchive) <> "" Then
             '// FileCopy cNomeArquivo, Replace(cCaminho & "\" & cnomeArquivoSimples, "\\", "\")
              cmdDesmarcar_Click
              MsgBox "Arquivo copiado com sucesso" & vbCrLf & vbCrLf & cNomeArquivoZIP, vbInformation, "Procedimento OK"
              
           Else
               MsgBox "Não foi possível compactar os arquivos", vbExclamation, "Procedimento não realizado"
          
           End If
         End If
    
     Else
    
        MsgBox "Nenhuma NFE foi selecionada", vbInformation
     End If
      rstTmp.Filter = ""
    Set dbgNFEs.DataSource = rstTmp
End With


Exit Sub
skdjskjdk:
MsgBox Err.Description
Resume Next

End Sub

Private Sub dbgNFEs_KeyPress(KeyAscii As Integer)
On Error GoTo skdjksjdk

If KeyAscii = vbKeySpace Then
   Dim rstTmp As New ADODB.Recordset
   
   Set rstTmp = dbgNFEs.DataSource
   If rstTmp.AbsolutePosition > 0 Then
       Dim cConteudo As Boolean
       
       cConteudo = Trim(IIf(IsNull(rstTmp.Fields("marcar").Value), False, rstTmp.Fields("marcar").Value))
       
       If cConteudo = False Then
          cConteudo = True
       Else
          cConteudo = False
       End If
       rstTmp.Fields("marcar").Value = cConteudo
       rstTmp.UpdateBatch adAffectAllChapters
       Set dbgNFEs.DataSource = rstTmp
       
   End If
End If



Exit Sub
skdjksjdk:
MsgBox Err.Description
End Sub

Private Sub dbgNFEs_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
On Error GoTo sdkjskj
If Button = 2 And Shift = 3 Then
    'nfemenu.Visible = True
    Me.PopupMenu nfemenu
    'nfemenu.Visible = False
End If


Exit Sub
sdkjskj:
MsgBox Err.Description
End Sub

Private Sub Form_Activate()
On Error GoTo sdkjskj

If Not bFormActive Then
    AtualizarGridNFE
    cmdDesmarcar_Click
    bFormActive = True
End If

Exit Sub

sdkjskj:
MsgBox Err.Description

End Sub
Function AtualizarGridNFE()

If Not IsNull(Form1.lojaAtual.Recordset.Fields("cnpj").Value) Then

Set dbgNFEs.DataSource = dDaoConsulta.Gerar_ResultSet_Editaval("SELECT (case when nfe_ide.signaturevalue is null then '' ELSE 'SIM' END) notadenegada, NFE_IDE.datarec, NFE_IDE.marcar , nfe_dest.razaosocial destinatario, nfe_ide.codigonfe,  Nfe_IDE.NumeroNotaSistema, Nfe_IDE.NumeroNotaFiscal, Nfe_IDE.Modelo, Nfe_IDE.Serie, Nfe_IDE.ChaveDeAcesso, Nfe_IDE.Protocolo, " & _
                      "Nfe_IDE.Emissao, CASE WHEN NFE_Cancelamento.ProtocoloDeCancelamento IS NULL THEN '' ELSE 'SIM' END AS cancelamento " & _
"FROM         Nfe_IDE inner join nfe_dest on nfe_ide.codigonfe=nfe_dest.codigonfe   inner join nfe_emit on nfe_emit.codigonfe=nfe_ide.codigonfe LEFT OUTER JOIN " & _
                      "NFE_Cancelamento ON Nfe_IDE.CodigoNFE = NFE_Cancelamento.CodigoNFe  where   nfe_emit.cnpj='" & Form1.lojaAtual.Recordset.Fields("cnpj").Value & "' and isnull(nfe_ide.numeronotafiscal,0) <> 0 order by nfe_ide.numeronotafiscal desc", adOpenStatic, adLockOptimistic)
Else
    MsgBox "CNPJ do emitente não informado", vbExclamation
    Unload Me
End If


End Function
Function ImportarXML(bSemMSG As Boolean) As Boolean

On Error GoTo sdskjdk
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgNFEs.DataSource
With rstTmp
     If .AbsolutePosition > 0 Then
        Dim cArquivo As String
        cArquivo = CurDir & "\infe\XmlTransmitidos\" & DeixarSomenteNumero(.Fields("chavedeacesso").Value) & "-nfe.xml"
        If Dir(cArquivo) <> "" Then
           
           If NFE_GravarXML(getDaoNFE, .Fields("codigonfe").Value, cArquivo) Then
               If bSemMSG Then
                  MsgBox "O arquivo foi importado com sucesso", vbInformation
               End If
           End If
           
           
        Else
           If bSemMSG Then
              MsgBox "O arquivo não foi localizado", vbExclamation
           End If
        End If
     End If
End With

ImportarXML = True
Exit Function
sdskjdk:
MsgBox Err.Description
End Function

Private Sub Form_Unload(Cancel As Integer)
bFormActive = False
End Sub

Private Sub importaxml_Click()
ImportarXML True
End Sub

Private Sub MaskEdBox1_Change()

End Sub

Private Sub MaskEdBox1_KeyPress(KeyAscii As Integer)

End Sub

Private Sub mskBuscar_GotFocus()

 
If cbCampos = "CHAVE DE ACESSO" Then
   If mskBuscar.Mask <> "9999-9999-9999-9999-9999-9999-9999-9999-9999-9999-9999" Then
        mskBuscar.Mask = ""
        mskBuscar = ""
        mskBuscar.Mask = "9999-9999-9999-9999-9999-9999-9999-9999-9999-9999-9999"
   End If
Else
    mskBuscar.Mask = ""
End If
End Sub

Private Sub mskBuscar_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
BuscarNE
End If
End Sub


Function BuscarNE() As Boolean
On Error GoTo skdjsk
Dim cTipoBusca As String
cTipoBusca = cbCampos

If Len(Trim(cTipoBusca)) > 0 And Len(Trim(mskBuscar)) > 0 Then
    Dim rstTmp As New ADODB.Recordset
    Set rstTmp = dbgNFEs.DataSource
    
    If Len(Trim(rstTmp.Filter)) > 0 Then
        rstTmp.Filter = ""
    End If
    
    If rstTmp.RecordCount > 0 Then
    
        rstTmp.MoveFirst
        If cTipoBusca = "NRO.NOTA" Then
           If Not IsNumeric(mskBuscar) Then
             MsgBox "O CAMPO ACEITA SOMENTE NÚMERO", vbExclamation, "NRO. NOTA"
             Exit Function
           End If
           rstTmp.Find "numeronotafiscal=" & mskBuscar
           If rstTmp.EOF Then
              MsgBox "INFORMAÇÃO NÃO LOCALIZADA", vbExclamation, "NRO. NOTA"
           Else
             dbgNFEs.SetFocus
           End If
        ElseIf cTipoBusca = "NOTA SISTEMA" Then
            If Not IsNumeric(mskBuscar) Then
             MsgBox "O CAMPO ACEITA SOMENTE NÚMERO", vbExclamation, "NOTA SISTEMA"
             Exit Function
           End If
            rstTmp.Find "numeronotaSISTEMA=" & mskBuscar
           If rstTmp.EOF Then
              MsgBox "INFORMAÇÃO NÃO LOCALIZADA", vbExclamation, "NOTA SISTEMA"
           Else
             dbgNFEs.SetFocus
           End If
           
        ElseIf cTipoBusca = "DESTINATÁRIO" Then
            rstTmp.Filter = "destinatario LIKE '" & mskBuscar & "*'"
            If rstTmp.RecordCount = 0 Then
               rstTmp.Filter = ""
               MsgBox "INFORMAÇÃO NÃO LOCALIZADA", vbExclamation, "DESTINATÁRIO"
            Else
                dbgNFEs.SetFocus
            End If
        ElseIf cTipoBusca = "PROTOCOLO" Then
            If Not IsNumeric(mskBuscar) Then
               MsgBox "O CAMPO ACEITA SOMENTE NÚMERO", vbExclamation, "PROTOCOLO"
               Exit Function
            End If
            rstTmp.Find "PROTOCOLO='" & mskBuscar & "'"
            If rstTmp.EOF Then
               MsgBox "INFORMAÇÃO NÃO LOCALIZADA", vbExclamation
            Else
              dbgNFEs.SetFocus
            End If
        ElseIf cTipoBusca = "CHAVE DE ACESSO" Then
              If Not IsNumeric(DeixarSomenteNumero(mskBuscar)) Then
                MsgBox "O CAMPO ACEITA SOMENTE NÚMERO", vbExclamation, "CHAVE DE ACESSO"
                Exit Function
              End If
              rstTmp.Find "CHAVEDEACESSO='NFe" & DeixarSomenteNumero(mskBuscar) & "'"
              If rstTmp.EOF Then
                 MsgBox "INFORMAÇÃO NÃO LOCALIZADA", vbExclamation, "CHAVE DE ACESSO"
              Else
                dbgNFEs.SetFocus
              End If
        End If
        Set dbgNFEs.DataSource = rstTmp
    End If
End If



BuscarNE = True

Exit Function
skdjsk:
MsgBox Err.Description



End Function
