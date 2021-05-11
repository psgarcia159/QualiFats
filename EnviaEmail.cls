VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EnviaEmail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents XFO_EMAIL As clsSendMail
Attribute XFO_EMAIL.VB_VarHelpID = -1

Private VLT_ANEXOS() As String
Private XLT_SERVIDOR As String
Private XLT_PORTA As String
Private XLT_MENSAGEM As String
Private XLT_ASSUNTO As String
Private XLT_REMETENTE As String
Private XLT_DESTINATARIO As String
Private XLB_SUCESSO As Boolean


Private XLT_USUARIO As String
Private XLT_SENHA As String
Private XLB_EXIGEAUTENTICACAO As Boolean

Private XLT_ERRO As String




Property Let Servidor(Servidor As String)
    XLT_SERVIDOR = Servidor
End Property

Property Let Porta(Porta As String)
    XLT_PORTA = Porta
End Property

Property Let Remetente(Remetente As String)
    XLT_REMETENTE = Remetente
End Property

Property Let Assunto(Assunto As String)
    XLT_ASSUNTO = Assunto
End Property

Property Let Mensagem(Mensagem As String)
    XLT_MENSAGEM = Mensagem
End Property

'Anexos separados por ";"
Property Let Anexos(Anexos() As String)
    VLT_ANEXOS = Anexos
End Property

Property Let Destinatario(Destinatario As String)
    XLT_DESTINATARIO = Destinatario
End Property


Property Let Usuario(Usuario As String)
 XLT_USUARIO = Usuario
End Property

Property Let Senha(Senha As String)
 XLT_SENHA = Senha
End Property


Property Let ExigeAutenticacao(ExigeAutenticacao As Boolean)
 XLB_EXIGEAUTENTICACAO = ExigeAutenticacao
End Property


Public Function EnviaEmail() As Boolean
    Dim i As Integer
    Dim LowerVal As Integer
    Dim UpperVal As Integer
    Set XFO_EMAIL = New clsSendMail
    
    XLB_SUCESSO = False
  
    If XLT_SERVIDOR = "" Then
        MsgBox "O Servidor SMTP precisa ser definido!", vbCritical, "ATENÇÃO"
        EnviaEmail = XLB_SUCESSO
        Exit Function
    End If
  
    If XLT_REMETENTE = "" Then
        MsgBox "O Remetente precisa ser definido!", vbCritical, "ATENÇÃO"
        EnviaEmail = XLB_SUCESSO
        Exit Function
    End If
  
    If XLT_DESTINATARIO = "" Then
        MsgBox "O Destinatário precisa ser definido!", vbCritical, "ATENÇÃO"
        EnviaEmail = XLB_SUCESSO
        Exit Function
    End If
  
    ' Servidor e porta
    With XFO_EMAIL
        .SMTPHost = XLT_SERVIDOR
        .SMTPPort = XLT_PORTA
        .From = XLT_DESTINATARIO
        .Recipient = XLT_DESTINATARIO
        .Subject = XLT_ASSUNTO
        .Message = XLT_MENSAGEM
        
          If (XLB_EXIGEAUTENTICACAO) Then
                .UseAuthentication = XLB_EXIGEAUTENTICACAO
                .UserName = XLT_USUARIO
                .Password = XLT_SENHA
                
            End If
    
        .Send
    End With
     
    EnviaEmail = XLB_SUCESSO
End Function

Public Sub Dispose()
  ' destroi objeto
  Set XFO_EMAIL = Nothing

End Sub

'Evento disparado por clsSendMail
Private Sub XFO_EMAIL_Status(Status As String)
   ' vbSendMail 'Status Event'
End Sub

'Evento disparado por clsSendMail
Private Sub XFO_EMAIL_SendSuccesful()
    ' vbSendMail 'SendSuccesful Event'
    XLB_SUCESSO = True
End Sub

Private Sub XFO_EMAIL_SendFailed(Explanation As String)
' vbSendMail 'SendFailed Event
    If Explanation = "The file you tried to attach does not exist" + vbCrLf Then
        XLT_ERRO = "Nem todos os anexos se encontram no local indicado!"
    Else
        XLT_ERRO = "O envio do email falhou." & vbCrLf & Explanation
    End If
End Sub

