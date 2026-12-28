VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form frmConfig 
   BackColor       =   &H00808080&
   BorderStyle     =   0  'None
   Caption         =   "Configurar INTEGRADOR"
   ClientHeight    =   9330
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9510
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9330
   ScaleWidth      =   9510
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "CONFIGURAR INTEGRADOR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   9060
      Left            =   90
      TabIndex        =   0
      Top             =   105
      Width           =   9315
      Begin VB.CommandButton cmdFechar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Fechar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   6825
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   450
         Width           =   1770
      End
      Begin VB.CommandButton cmdGravar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Gravar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   1395
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   465
         Width           =   1770
      End
      Begin VB.Frame frameSMTP 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Servidor de Envio(SMTP)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2880
         Left            =   150
         TabIndex        =   19
         Top             =   1530
         Width           =   4350
         Begin VB.CommandButton cmdServidoresSMTP 
            Caption         =   "..."
            Height          =   300
            Left            =   1095
            TabIndex        =   40
            Top             =   345
            Width           =   330
         End
         Begin VB.TextBox txtServidorSMTP 
            DataField       =   "SMTP_Servidor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   165
            TabIndex        =   18
            Top             =   660
            Width           =   3090
         End
         Begin VB.Frame frameConectadoSMTP 
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   525
            Left            =   2475
            TabIndex        =   22
            Top             =   1800
            Width           =   1770
            Begin VB.CheckBox chkSMTPConectado 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Conectado"
               DataField       =   "Smtp_OK"
               Height          =   240
               Left            =   105
               TabIndex        =   24
               Top             =   180
               Width           =   1515
            End
         End
         Begin VB.TextBox txtPortaSMTP 
            DataField       =   "Smtp_Porta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   3255
            TabIndex        =   20
            Top             =   630
            Width           =   870
         End
         Begin VB.TextBox txtUsuarioSMTP 
            DataField       =   "Smtp_Usuario"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   165
            TabIndex        =   21
            Top             =   1305
            Width           =   4095
         End
         Begin VB.TextBox txtSenhaSMTP 
            DataField       =   "Smtp_Senha"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            IMEMode         =   3  'DISABLE
            Left            =   165
            PasswordChar    =   "#"
            TabIndex        =   23
            Top             =   1980
            Width           =   1980
         End
         Begin VB.CheckBox chkSSLSMTP 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Smtp_SSL"
            DataField       =   "Smtp_SSL"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   165
            TabIndex        =   25
            Top             =   2490
            Width           =   1785
         End
         Begin VB.CheckBox chkAutenticarSMTP 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Autenticar?"
            DataField       =   "Smtp_Autenticar"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2040
            TabIndex        =   27
            Top             =   2490
            Width           =   1485
         End
         Begin VB.Label Label1 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Servidor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   165
            TabIndex        =   32
            Top             =   360
            Width           =   930
         End
         Begin VB.Label Label2 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Porta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   3255
            TabIndex        =   30
            Top             =   345
            Width           =   885
         End
         Begin VB.Label Label3 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Usuário"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   165
            TabIndex        =   28
            Top             =   1020
            Width           =   930
         End
         Begin VB.Label Label4 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Senha"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   165
            TabIndex        =   26
            Top             =   1695
            Width           =   930
         End
      End
      Begin VB.Frame framePOP 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Servidor de Recebimento(POP)"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2880
         Left            =   4800
         TabIndex        =   11
         Top             =   1515
         Width           =   4350
         Begin VB.CommandButton cmdServidorPOP 
            Caption         =   "..."
            Height          =   300
            Left            =   1110
            TabIndex        =   39
            Top             =   345
            Width           =   330
         End
         Begin VB.CheckBox chkPOPSSL 
            BackColor       =   &H00C0C0C0&
            Caption         =   "Pop_SSL"
            DataField       =   "Pop_SSL"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   135
            TabIndex        =   37
            Top             =   2475
            Width           =   1785
         End
         Begin VB.TextBox txtSenhaPOP 
            DataField       =   "Pop_Senha"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            IMEMode         =   3  'DISABLE
            Left            =   150
            PasswordChar    =   "#"
            TabIndex        =   35
            Top             =   2025
            Width           =   1980
         End
         Begin VB.TextBox txtUsuarioPOP 
            DataField       =   "Pop_Usuario"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   150
            TabIndex        =   33
            Top             =   1305
            Width           =   3990
         End
         Begin VB.TextBox txtPortaPop 
            DataField       =   "Pop_Porta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   3255
            TabIndex        =   31
            Top             =   630
            Width           =   870
         End
         Begin VB.TextBox txtServidorPop 
            DataField       =   "Pop_Servidor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   150
            TabIndex        =   29
            Top             =   645
            Width           =   3090
         End
         Begin VB.Frame frameConectadoPOP 
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   555
            Left            =   2175
            TabIndex        =   12
            Top             =   2220
            Width           =   2010
            Begin VB.CheckBox chkPOPConectado 
               BackColor       =   &H00C0C0C0&
               Caption         =   "Conectado"
               DataField       =   "pop_OK"
               Height          =   240
               Left            =   75
               TabIndex        =   13
               Top             =   195
               Width           =   1785
            End
         End
         Begin VB.Label Label5 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Senha"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Left            =   150
            TabIndex        =   17
            Top             =   1740
            Width           =   930
         End
         Begin VB.Label Label6 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Usuário"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   150
            TabIndex        =   16
            Top             =   1020
            Width           =   930
         End
         Begin VB.Label Label7 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Porta"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3255
            TabIndex        =   15
            Top             =   360
            Width           =   870
         End
         Begin VB.Label Label8 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Servidor"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   150
            TabIndex        =   14
            Top             =   360
            Width           =   975
         End
      End
      Begin VB.Frame frameEmail 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Email das Lojas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4110
         Left            =   150
         TabIndex        =   1
         Top             =   4740
         Width           =   9000
         Begin VB.TextBox txtEmailPrincipal 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   4485
            TabIndex        =   5
            Top             =   600
            Width           =   4155
         End
         Begin VB.TextBox txtEmailSecundario 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   330
            Left            =   90
            TabIndex        =   4
            Top             =   1275
            Width           =   4395
         End
         Begin VB.CommandButton cmdAdicionarEMail 
            Caption         =   "Incluir"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   4470
            TabIndex        =   3
            Top             =   1260
            Width           =   1320
         End
         Begin VB.CommandButton cmdRemover 
            Caption         =   "Remover"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Left            =   5775
            TabIndex        =   2
            Top             =   1245
            Width           =   1335
         End
         Begin MSDataListLib.DataCombo dcLojas 
            Height          =   360
            Left            =   75
            TabIndex        =   6
            Top             =   585
            Width           =   4425
            _ExtentX        =   7805
            _ExtentY        =   635
            _Version        =   393216
            Style           =   2
            Text            =   ""
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSDataGridLib.DataGrid dbgEmails 
            Height          =   2190
            Left            =   90
            TabIndex        =   7
            Top             =   1650
            Width           =   8535
            _ExtentX        =   15055
            _ExtentY        =   3863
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
            Caption         =   "EMAIL CADASTRADOS"
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "Nome"
               Caption         =   "Loja"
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
            BeginProperty Column01 
               DataField       =   "emailprincipal"
               Caption         =   "Email Principal"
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
               DataField       =   "emailsecundario"
               Caption         =   "Email Secundario"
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
               BeginProperty Column00 
                  ColumnWidth     =   2835,213
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   2745,071
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   2340,284
               EndProperty
            EndProperty
         End
         Begin VB.Label Label9 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Loja"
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
            Left            =   75
            TabIndex        =   10
            Top             =   315
            Width           =   435
         End
         Begin VB.Label Label10 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Email Principal"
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
            Left            =   4485
            TabIndex        =   9
            Top             =   270
            Width           =   1380
         End
         Begin VB.Label Label11 
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "Email Secundario"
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
            Left            =   90
            TabIndex        =   8
            Top             =   960
            Width           =   2145
         End
      End
      Begin VB.Label Label12 
         BackColor       =   &H00C0FFFF&
         BorderStyle     =   1  'Fixed Single
         Height          =   1065
         Left            =   1200
         TabIndex        =   38
         Top             =   240
         Width           =   7935
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1020
         Left            =   105
         Picture         =   "frmConfig.frx":0000
         Top             =   225
         Width           =   1020
      End
   End
End
Attribute VB_Name = "frmConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bFormActive As Boolean
Public nCodigoLoja As Integer
Private Sub chkSMTPConectado_Click()
If chkSMTPConectado.Value = 1 Then
    chkSMTPConectado.Caption = "Conectado"
Else
    chkSMTPConectado.Caption = "Não Conectado"
End If
End Sub

Private Sub cmdAdicionarEMail_Click()
On Error GoTo aksjdask

If Not IsNumeric(dcLojas.BoundText) Then
   MsgBox "Informe a loja", vbExclamation
   Exit Sub
End If

If Not ValidEMail(txtEmailPrincipal) Then
    MsgBox "É obrigatório informa um email principal VÁLIDO", vbExclamation
    Exit Sub
End If

If Len(Trim(txtEmailSecundario)) > 0 Then
    If Not ValidEMail(txtEmailSecundario) Then
        MsgBox "Email secundário inválido", vbExclamation
        Exit Sub
    End If
End If

If MsgBox("Confirma a inclusão do email(s)  ?", vbQuestion + vbYesNo) = vbYes Then
   
   'rstCFG_Email.AddNew
   
   If getDao.GerarResultSet("select 1 from Transmissor_Enviar_Arquivo_CFG_EmailLojas where lojaatual=" & nCodigoLoja & " and loja=" & dcLojas.BoundText).RecordCount > 0 Then
      MsgBox "O Email já foi cadastrado para essa loja", vbExclamation
      Exit Sub
   End If
   
   If getDao.ExecutaSQL("insert into Transmissor_Enviar_Arquivo_CFG_EmailLojas(lojaatual,loja,emailprincipal,emailsecundario) values (" & nCodigoLoja & "," & dcLojas.BoundText & ",'" & txtEmailPrincipal & "','" & txtEmailSecundario & "')") Then
      Iniciar_UI_Email
      dcLojas.BoundText = ""
      txtEmailPrincipal = ""
      txtEmailSecundario = ""
       dcLojas.SetFocus
   Else
      MsgBox "Não foi possível incluir o email", vbExclamation
   End If
   
   'rstCFG_Email.Fields("loja").Value = dcLojas.BoundText
   'rstCFG_Email.Fields("emailprincipal").Value = txtEmailPrincipal
   'rstCFG_Email.Fields("emailsecundario").Value = txtEmailSecundario
   'rstCFG_Email.UpdateBatch adAffectAllChapters
   
End If

Exit Sub
aksjdask:
MsgBox Err.Description
End Sub

Private Sub cmdFechar_Click()
rstCFG.CancelBatch adAffectAllChapters
Unload Me
End Sub

Private Sub cmdGravar_Click()
On Error GoTo sjsksdjsk

If MsgBox("Confirma a Gravação do Dados ?", vbQuestion + vbYesNo) = vbYes Then
   If Not ValidarDados() Then Exit Sub
   
   If MsgBox("Deseja testar a Conexão com os servidores SMTP e POP?", vbQuestion + vbYesNo) = vbYes Then
      If Len(Trim(txtServidorSMTP)) > 0 Then
         frmProgresso.Caption = "Conectando Servidor"
         frmProgresso.txtMsg.Text = frmProgresso.txtMsg.Text & "Testando Servidor SMTP" & vbCrLf
         frmProgresso.Show , frmConfig
         DoEvents
         If SMTP_TestarServidor(txtServidorSMTP, txtPortaSMTP, txtUsuarioSMTP, txtSenhaSMTP, chkSSLSMTP.Value, chkAutenticarSMTP, False) = True Then
            frmProgresso.txtMsg.Text = frmProgresso.txtMsg.Text & " >>SMTP - CONECTADO" & vbCrLf
            chkSMTPConectado.Value = 1
         Else
            frmProgresso.txtMsg.Text = frmProgresso.txtMsg.Text & " >>SMTP - NÃO CONECTADO" & vbCrLf
            chkSMTPConectado.Value = 0
         End If
         
         
         frmProgresso.txtMsg.Text = frmProgresso.txtMsg.Text & "Testando Servidor POP" & vbCrLf
         DoEvents
         If TestarServidorPOP(txtServidorPop, txtPortaPop, txtUsuarioPOP, txtSenhaPOP, chkPOPSSL.Value) = True Then
            frmProgresso.txtMsg.Text = frmProgresso.txtMsg.Text & " >> POP - CONECTADO" & vbCrLf
            chkPOPConectado.Value = 1
         Else
            frmProgresso.txtMsg.Text = frmProgresso.txtMsg.Text & " >> POP - NÃO CONECTADO" & vbCrLf
            chkPOPConectado.Value = 0
         End If
         
         
      End If
   End If
   'Unload frmProgresso
   
   AtualizarCampos Me, rstCFG, ""
   
   rstCFG.UpdateBatch adAffectAllChapters
   
   
Else
   rstCFG.CancelBatch adAffectAllChapters
End If


Exit Sub
sjsksdjsk:
MsgBox Err.Description
End Sub
Function ValidarDados() As Boolean
On Error GoTo kajksj

If Len(Trim(txtServidorSMTP)) = 0 Then
    MsgBox "Servidor SMTP não informado", vbExclamation
    Exit Function
End If

If Len(Trim(txtPortaSMTP)) = 0 Then
    MsgBox "Porta SMTP não informada", vbExclamation
    Exit Function
End If

If Len(Trim(txtUsuarioSMTP)) = 0 Then
    MsgBox "Usuario SMTP não informado", vbExclamation
    Exit Function
    
End If

If Len(Trim(txtSenhaSMTP)) = 0 Then
    MsgBox "Senha SMTP não informada", vbExclamation
    Exit Function
End If

If Len(Trim(txtServidorPop)) = 0 Then
    MsgBox "Servidor POP não informado", vbExclamation
    Exit Function
End If

If Len(Trim(txtPortaPop)) = 0 Then
    MsgBox "Porta POP não informada", vbExclamation
    Exit Function
End If

If Len(Trim(txtUsuarioPOP)) = 0 Then
    MsgBox "Usuario POP não informado", vbExclamation
    Exit Function
End If

If Len(Trim(txtSenhaPOP)) = 0 Then
    MsgBox "Senha POP não informada", vbExclamation
    Exit Function
End If




ValidarDados = True

Exit Function
kajksj:
MsgBox Err.Description
End Function

Private Sub cmdRemover_Click()
On Error GoTo skdjskj

Dim rstTmp As New ADODB.Recordset

Set rstTmp = dbgEmails.DataSource

With rstTmp
    If .AbsolutePosition > 0 Then
       If MsgBox("Confirma a exclusão do email ?", vbQuestion + vbYesNo) = vbYes Then
          If Not getDao.ExecutaSQL("delete from Transmissor_Enviar_Arquivo_CFG_EmailLojas where Loja=" & .Fields("loja").Value) Then
            MsgBox "Não foi possível excluir o email", vbExclamation
          Else
            Iniciar_UI_Email
          End If
       End If
    End If
End With



Exit Sub
skdjskj:
MsgBox Err.Description
End Sub

Private Sub cmdServidoresSMTP_Click()
frmServidoresSMTP.Show , Me
End Sub

Private Sub cmdServidorPOP_Click()
frmServidoresPOP.Show , Me
End Sub

Private Sub Form_Activate()
On Error GoTo skdjskj

If rstCFG.RecordCount = 0 Then
    rstCFG.AddNew
    rstCFG.Fields("loja").Value = nCodigoLoja
End If


If bFormActive Then Exit Sub
  
If Not Iniciar_UI_Cfg() Then Unload Me

If Not Iniciar_UI_Email() Then Unload Me


Set dcLojas.RowSource = getDao.GerarResultSet("select codigo,nome from lojas where codigo<>" & nCodigoLoja)

dcLojas.ListField = "nome"

dcLojas.BoundColumn = "codigo"

chkSMTPConectado_Click

bFormActive = True

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub
Function Iniciar_UI_Cfg() As Boolean
On Error GoTo skdjskj

Set rstCFG = getDao.Gerar_ResultSet_Editaval("select * from Transmissor_Enviar_Arquivo_CFG where loja=" & nCodigoLoja, adOpenStatic, adLockBatchOptimistic)

If rstCFG.RecordCount = 0 Then
    rstCFG.AddNew
    rstCFG.Fields("loja").Value = nCodigoLoja
End If

Set rstCFG_Email = getDao.Gerar_ResultSet_Editaval("select eace.*,l.nome from Transmissor_Enviar_Arquivo_CFG_EmailLojas eace inner join lojas l on l.codigo=eace.loja where eace.lojaatual=" & nCodigoLoja, adOpenStatic, adLockBatchOptimistic)
Set dbgEmails.DataSource = rstCFG_Email

SetarDataSourceCampos Me, rstCFG, "frameSMTP"

SetarDataSourceCampos Me, rstCFG, "framePOP"

SetarDataSourceCampos Me, rstCFG, "frameConectadoPOP"

SetarDataSourceCampos Me, rstCFG, "frameConectadoSMTP"

Iniciar_UI_Cfg = True

Exit Function
skdjskj:
MsgBox Err.Description


End Function
Function Iniciar_UI_Email() As Boolean
On Error GoTo skdjskj

Set rstCFG_Email = getDao.GerarResultSet("select eace.*,l.nome from Transmissor_Enviar_Arquivo_CFG_EmailLojas eace inner join lojas l on l.codigo=eace.loja where eace.lojaatual=" & nCodigoLoja)

Set dbgEmails.DataSource = rstCFG_Email

Iniciar_UI_Email = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Private Sub Form_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys "{tab}"
End If
End Sub




Private Sub Form_Unload(Cancel As Integer)
bFormActive = False
frmPrincipal.Enabled = True
End Sub


Private Sub txtServidorSMTP_LostFocus()
On Error GoTo sdkjskdj

'Dim nIDServidorSMTP As Long

'If IsNumeric(txtServidorSMTP.BoundText) Then
'    nIDServidorSMTP = CInt(txtServidorSMTP.BoundText)
'    Dim rstTmp As New ADODB.Recordset
'    Set rstTmp = txtServidorSMTP.DataSource
'    If rstTmp.RecordCount > 0 Then
'        rstTmp.Find "id=" & nIDServidorSMTP
'        If Not rstTmp.EOF Then
'
'        End If
'    End If
'
'End If


Exit Sub
sdkjskdj:
MsgBox Err.Description
End Sub
