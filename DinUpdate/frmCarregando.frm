VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmCarregando 
   BackColor       =   &H00FFC0C0&
   BorderStyle     =   0  'None
   Caption         =   "DINNAMUS UPDATE 1.0"
   ClientHeight    =   1425
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6465
   Icon            =   "frmCarregando.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1425
   ScaleWidth      =   6465
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar Barra 
      Height          =   465
      Left            =   105
      TabIndex        =   3
      Top             =   855
      Width           =   6300
      _ExtentX        =   11113
      _ExtentY        =   820
      _Version        =   393216
      Appearance      =   1
      Scrolling       =   1
   End
   Begin VB.CommandButton cmdFechar 
      BackColor       =   &H00000000&
      Height          =   375
      Left            =   6045
      MaskColor       =   &H00000000&
      Picture         =   "frmCarregando.frx":1082
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      UseMaskColor    =   -1  'True
      Width           =   420
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00800000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "DINNAMUS UPDATE"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   15
      TabIndex        =   1
      Top             =   15
      Width           =   6450
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00FF0000&
      BackStyle       =   0  'Transparent
      Caption         =   "EXECUTANDO DINNAMUS UPDATE AGUARDE!!!!!"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   105
      TabIndex        =   0
      Top             =   480
      Width           =   6255
   End
End
Attribute VB_Name = "frmCarregando"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private bTeclasCFG As Boolean
Private bFormActive As Boolean

Private Sub Form_Activate()
If Not bFormActive Then
    bFormActive = True
    
    Dim LinhaDeComando As Variant
    LinhaDeComando = Split(Command, "|")
    
    If Len(Trim(Command)) = 0 Then
       If Trim(Dir(CurDir & "\" & "ATUALIZACAO.INI", vbArchive)) <> "" Then
          CFG_ModoTrabalho = "ATUALIZAR"
       Else
          CFG_ModoTrabalho = "SINCRONIZAR"
       End If
        
    Else
        CFG_ModoTrabalho = LinhaDeComando(0)
    End If
    
    If Iniciar Then
        If CFG_ModoTrabalho = "SINCRONIZAR" Then
            If Sincronizar() Then
               If bSincronizouArquivos Then
                  MsgBox "INSTALAÇÃO SINCRONIZADA COM SUCESSO", vbInformation
               Else
                  MsgBox "A INSTALAÇÃO JÁ ESTÁ ATUALIZADA", vbInformation
               End If
               'Unload Me
            Else
                MsgBox "NÃO FOI POSSÍVEL REALIZAR O SINCRONISMO DA INSTALAÇÃO", vbInformation
                'Unload Me
            End If
        ElseIf CFG_ModoTrabalho = "SINCRONIZAR_CONFIG" Then
                frmSincronizarConfigurar.Show 1
        Else
            If CFG_ModoTrabalho = "DINNAMUS" Then
                frmDinnamuSUpdate.Show 1
                'Unload Me
            ElseIf CFG_ModoTrabalho = "ATUALIZAR" Then
               frmUpdateConfirmar.Show 1
               Label1.Caption = "ATUALIZANDO O SISTEMA .... AGUARDE"
               If frmUpdateConfirmar.OK Then
                  'MsgBox "Atualizando...."
                  If Atualizar() Then
                     MsgBox "ATUALIZAÇÃO REALIZADA COM SUCESSO", vbInformation
                     'Unload Me
                  Else
                     MsgBox "NÃO FOI POSSÍVEL REALIZAR A ATUALIZAÇÃO", vbInformation
                     'Unload Me
                  End If
               Else
                 'Unload Me
               End If
            ElseIf CFG_ModoTrabalho = "INSTALAR" Then
                  Label1.Caption = "INSTALANDO O DINNAMUS UPDATE.... AGUARDE"
            Else
                MsgBox "APLICATIVO INICIALIZADO COM PARAMETROS INCORRETOS", vbExclamation
            End If
        End If
    End If
    Unload Me
End If
'End

End Sub


