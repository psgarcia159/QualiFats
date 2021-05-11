VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form FrmEnviarEmail 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Envio de documentos por email"
   ClientHeight    =   6180
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7410
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6180
   ScaleMode       =   0  'User
   ScaleWidth      =   7012.528
   Begin VB.Frame FraTeste 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5715
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   7275
      Begin VB.TextBox TxtCopia 
         Height          =   315
         Left            =   1200
         TabIndex        =   15
         Top             =   960
         Width           =   6015
      End
      Begin VB.TextBox TxtAssunto 
         Height          =   315
         Left            =   1200
         TabIndex        =   14
         Top             =   1320
         Width           =   6015
      End
      Begin VB.ListBox LstAnexos 
         Height          =   1230
         ItemData        =   "FrmEnviarEmail.frx":0000
         Left            =   1200
         List            =   "FrmEnviarEmail.frx":0002
         TabIndex        =   8
         Top             =   2880
         Width           =   6015
      End
      Begin VB.CommandButton CmdAnexar 
         Caption         =   "Anexar..."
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
         Left            =   120
         TabIndex        =   7
         Top             =   2880
         Width           =   975
      End
      Begin VB.ListBox LstLog 
         Height          =   1230
         ItemData        =   "FrmEnviarEmail.frx":0004
         Left            =   1200
         List            =   "FrmEnviarEmail.frx":0006
         TabIndex        =   6
         Top             =   4320
         Width           =   6015
      End
      Begin VB.TextBox TxtMensagem 
         Height          =   855
         Left            =   1200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   1920
         Width           =   6015
      End
      Begin VB.TextBox TxtDestinatario 
         Height          =   315
         Left            =   1200
         TabIndex        =   4
         Top             =   600
         Width           =   6015
      End
      Begin VB.TextBox TxtRemetente 
         Enabled         =   0   'False
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Top             =   240
         Width           =   6015
      End
      Begin VB.Label LblCopia 
         Alignment       =   1  'Right Justify
         Caption         =   "Cópia:"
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
         Left            =   360
         TabIndex        =   16
         Top             =   960
         Width           =   615
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Log:"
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
         Left            =   600
         TabIndex        =   13
         Top             =   4320
         Width           =   420
      End
      Begin VB.Label TxtMensgem 
         Alignment       =   1  'Right Justify
         Caption         =   "Mensagem:"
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
         Left            =   120
         TabIndex        =   12
         Top             =   1920
         Width           =   960
      End
      Begin VB.Label LblAssunto 
         Alignment       =   1  'Right Justify
         Caption         =   "Assunto:"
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
         Left            =   240
         TabIndex        =   11
         Top             =   1320
         Width           =   840
      End
      Begin VB.Label LblRemetente 
         Alignment       =   1  'Right Justify
         Caption         =   "De:"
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
         Left            =   600
         TabIndex        =   10
         Top             =   300
         Width           =   420
      End
      Begin VB.Label LblDestinatario 
         Alignment       =   1  'Right Justify
         Caption         =   "Para:"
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
         Left            =   480
         TabIndex        =   9
         Top             =   600
         Width           =   540
      End
   End
   Begin VB.CommandButton CmdEnviar 
      Caption         =   "&Enviar"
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
      Left            =   1380
      TabIndex        =   1
      Top             =   5760
      Width           =   1215
   End
   Begin VB.CommandButton CmdSair 
      Caption         =   "&Sair"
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
      Left            =   4500
      TabIndex        =   0
      Top             =   5760
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog DlgAbrir 
      Left            =   60
      Top             =   4560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmEnviarEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents XFO_EMAIL As clsSendMail
Attribute XFO_EMAIL.VB_VarHelpID = -1
Private XFT_ANEXOS As String
Private XFT_SERVIDOR As String
Private XFT_PORTA As String
Private XFT_MENSGAEM As String
Private XFT_ASSUNTO As String
Private XFT_REMETENTE As String
Private XFT_DESTINATARIO As String
Private XLB_SUCESSO As Boolean
Dim XLT_SENHAAUTENTICA As String
Dim XLT_EMAILAUTENTICA As String
Dim XLT_AUTENTICA As String

  

Private Function Decrip_Senha(ByVal Senha As String) As String
    
    Dim sen As String
    Dim a As Integer

    sen = ""
    For a = 1 To Len(Senha)
        sen = sen + UCase$(Chr$(Asc(Mid$(Senha, a, 1)) - 1))
    Next
    Decrip_Senha = sen

End Function
Property Let Servidor(Servidor As String)
 
 XFT_SERVIDOR = Servidor

End Property

Property Let Porta(Porta As String)
 
 XFT_PORTA = Porta

End Property

Property Let Remetente(Remetente As String)
 
 XFT_REMETENTE = Remetente

End Property

Property Let Assunto(Assunto As String)
 
 XFT_ASSUNTO = Assunto

End Property

Property Let Mensagem(Mensagem As String)
  
  XFT_MENSGAEM = Mensagem
  
End Property

'Anexos separados por ";"
Property Let Anexos(Anexos As String)
  
  XFT_ANEXOS = Anexos
  
End Property

Property Let Destinatario(Destinatario As String)
  
  XFT_DESTINATARIO = Destinatario
  
End Property


Private Sub CmdDestinatario_Click()

  Dim XLT_TEMP As String
  
  XLT_TEMP = XInserir
  'FrmContatos.Show vbModal
  If XInserir <> "" Then
    If TxtDestinatario.Text <> "" Then
      TxtDestinatario.Text = TxtDestinatario.Text & ";" & XInserir
    Else
      TxtDestinatario.Text = XInserir
    End If
  End If
  XInserir = XLT_TEMP

End Sub

Private Sub CmdEnviar_Click()
  
  Dim i As Integer
    
  If XFT_SERVIDOR = "" Then
    MsgBox "O Servidor SMTP precisa ser definido!", vbCritical, "ATENÇÃO"
    Exit Sub
  End If
  
  If TxtRemetente = "" Then
    MsgBox "O Remetente precisa ser definido!", vbCritical, "ATENÇÃO"
    Exit Sub
  End If
  
  If TxtDestinatario.Text = "" Then
    MsgBox "O Destinatário precisa ser definido!", vbCritical, "ATENÇÃO"
    Exit Sub
  End If
  
  Me.MousePointer = vbHourglass
  
  Err.Clear
  LstLog.Clear
  On Error GoTo TrataErro
  
  ' Servidor e porta
  With XFO_EMAIL
    .SMTPHost = XFT_SERVIDOR
    .SMTPPort = XFT_PORTA
    .From = TxtRemetente.Text
    .FromDisplayName = XGT_USUARIO
    .Recipient = TxtDestinatario.Text
    If Not IsEmpty(TxtCopia.Text) And Not IsNull(TxtCopia.Text) Then
        .CcRecipient = TxtCopia.Text
    End If
    
    .Subject = TxtAssunto.Text
    .Message = TxtMensagem.Text
    
    If XLT_AUTENTICA = "S" Then
        .UseAuthentication = True
        .Username = XLT_EMAILAUTENTICA
        .Password = LCase(XLT_SENHAAUTENTICA)
    End If
    
    XFT_ANEXOS = ""
    If LstAnexos.ListCount > 0 Then
      For i = 0 To LstAnexos.ListCount - 1
        If XFT_ANEXOS = "" Then
          XFT_ANEXOS = LstAnexos.List(i)
        Else
          XFT_ANEXOS = XFT_ANEXOS & ";" & LstAnexos.List(i)
        End If

      Next
    .Attachment = XFT_ANEXOS
    End If
    
    .Send
  End With
  
  Me.MousePointer = vbDefault
  
  If XLB_SUCESSO Then
    Unload Me
  End If
  
  Exit Sub
  
  
TrataErro:
    
    ' Exibe msg de erro se houve algum
    If Err.Number <> 0 Then
      MsgBox "Erro: " & Err.Number & vbCrLf & vbCrLf & Err.Description, vbCritical, "ERRO"
    End If
    
    Me.MousePointer = vbDefault

End Sub


Private Sub CmdAnexar_Click()
  
    On Error GoTo TrataErro
    
  Dim XLT_ARQUIVOS() As String
  Dim i  As Integer
  
  DlgAbrir.FileName = ""
  DlgAbrir.DialogTitle = "Selecione os arquivos para anexar."
  DlgAbrir.Flags = &H4 Or &H800 Or &H40000 Or &H200 Or &H80000 'Seleção mútipla
  DlgAbrir.Action = 1

  XLT_ARQUIVOS = Split(DlgAbrir.FileName, vbNullChar)
  
  If UBound(XLT_ARQUIVOS) = 0 Then
       LstAnexos.AddItem XLT_ARQUIVOS(0)
   ElseIf UBound(XLT_ARQUIVOS) > 0 Then
       If Right$(XLT_ARQUIVOS(0), 1) <> "\" Then
         XLT_ARQUIVOS(0) = XLT_ARQUIVOS(0) & "\"
       End If
       For i = 1 To UBound(XLT_ARQUIVOS)
           LstAnexos.AddItem XLT_ARQUIVOS(0) & XLT_ARQUIVOS(i)
       Next
   Else
       Exit Sub
   End If
  
  Exit Sub
  
  
TrataErro:
    
    ' Exibe msg de erro se houve algum
    If Err.Number <> 0 Then
      MsgBox "Erro: " & Err.Number & vbCrLf & vbCrLf & Err.Description, vbCritical, "ERRO"
    End If
    
    Me.MousePointer = vbDefault
  
End Sub

Private Sub CmdSair_Click()
  
  Unload Me
  
End Sub

Private Sub Form_Load()

  Dim XLO_PADRAO As New ADODB.Recordset
  Dim i As Integer
  Dim VLT_ANEXOS() As String
  
  
  XLB_SUCESSO = False

  
  SubQOpenRecordset XLO_PADRAO, "SELECT empr_tx_ServidorSmtp,empr_tx_PortaSmtp, empr_tx_autentica, empr_tx_EmailAutenticacao, empr_tx_SenhaAutenticacao FROM Empresas WHERE empr_cd_Empresa = " & CStr(PCodEmpresa), Estatico
 
  XLT_EMAILAUTENTICA = FunNulo(XLO_PADRAO!empr_tx_EmailAutenticacao)
  XLT_SENHAAUTENTICA = Decrip_Senha(Trim$(FunNulo(XLO_PADRAO!empr_tx_SenhaAutenticacao)))
  XLT_AUTENTICA = FunNulo(XLO_PADRAO!empr_tx_Autentica)
 
  'Se não foi definido o servidor busca em padrões
  If XFT_SERVIDOR = "" Then
    XFT_SERVIDOR = XLO_PADRAO!empr_tx_servidorsmtp
  End If
  
  'Se não foi definido a porta busca em padrões
  If XFT_PORTA = "" Then
    If XLO_PADRAO!empr_tx_portasmtp = "" Then
      XFT_PORTA = "25"
    Else
      XFT_PORTA = XLO_PADRAO!empr_tx_portasmtp
    End If
  End If
 
  
  TxtDestinatario.Text = XFT_DESTINATARIO
  TxtRemetente.Text = XFT_REMETENTE
  TxtMensagem.Text = XFT_MENSGAEM
  TxtAssunto.Text = XFT_ASSUNTO
  
  VLT_ANEXOS = Split(XFT_ANEXOS, ";")
  'Adciona os anexos na lista
  If UBound(VLT_ANEXOS) = 0 Then
    LstAnexos.AddItem VLT_ANEXOS(0)
  ElseIf UBound(VLT_ANEXOS) > 0 Then
    For i = 0 To UBound(VLT_ANEXOS)
      LstAnexos.AddItem VLT_ANEXOS(i)
    Next
  End If
  
 XLO_PADRAO.Close
 Set XLO_PADRAO = Nothing
  
  
  
  
 Set XFO_EMAIL = New clsSendMail
   


End Sub

Private Sub Form_Unload(Cancel As Integer)
  
  ' destroi objeto
  Set XFO_EMAIL = Nothing
  
  'Zera as variáveis
  Set FrmEnviarEmail = Nothing
  
End Sub

Private Sub LstAnexos_KeyDown(KeyCode As Integer, Shift As Integer)

  If LstAnexos.ListCount > 0 And LstAnexos.ListIndex <> -1 Then
    If KeyCode = 46 Then
      LstAnexos.RemoveItem LstAnexos.ListIndex
    End If
  End If

End Sub

'Evento disparado por clsSendMail
Private Sub XFO_EMAIL_Status(Status As String)

    ' vbSendMail 'Status Event'
    LstLog.AddItem Status
    LstLog.ListIndex = LstLog.ListCount - 1
    LstLog.ListIndex = -1

End Sub

'Evento disparado por clsSendMail
Private Sub XFO_EMAIL_SendSuccesful()

    ' vbSendMail 'SendSuccesful Event'
    MsgBox "Email enviado com sucesso!"
    XLB_SUCESSO = True

End Sub

Private Sub XFO_EMAIL_SendFailed(Explanation As String)

    ' vbSendMail 'SendFailed Event
    If Explanation = "The file you tried to attach does not exist" + vbCrLf Then
      MsgBox "Nem todos os anexos se encontram no local indicado!", vbCritical, "ATENÇÃO"
    Else
      MsgBox ("O envio do email falhou." & vbCrLf & Explanation)
    End If
    Me.MousePointer = vbDefault
    
End Sub

