VERSION 5.00
Begin VB.Form FrmMargensForms 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Alterar Margens do Formulário"
   ClientHeight    =   3510
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3990
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3510
   ScaleWidth      =   3990
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   " Margens: "
      Height          =   2115
      Left            =   120
      TabIndex        =   9
      Top             =   600
      Width           =   3735
      Begin VB.TextBox txtInferior 
         Height          =   315
         Left            =   1440
         TabIndex        =   1
         Text            =   "0"
         Top             =   780
         Width           =   1515
      End
      Begin VB.TextBox txtEsquerda 
         Height          =   315
         Left            =   1440
         TabIndex        =   2
         Text            =   "0"
         Top             =   1140
         Width           =   1515
      End
      Begin VB.TextBox txtDireita 
         Height          =   315
         Left            =   1440
         TabIndex        =   3
         Text            =   "0"
         Top             =   1500
         Width           =   1515
      End
      Begin VB.TextBox txtSuperior 
         Height          =   315
         Left            =   1440
         TabIndex        =   0
         Text            =   "0"
         Top             =   420
         Width           =   1515
      End
      Begin VB.Label Label2 
         Caption         =   "cm"
         Height          =   255
         Index           =   3
         Left            =   3000
         TabIndex        =   17
         Top             =   1560
         Width           =   315
      End
      Begin VB.Label Label2 
         Caption         =   "cm"
         Height          =   255
         Index           =   2
         Left            =   3000
         TabIndex        =   16
         Top             =   1200
         Width           =   315
      End
      Begin VB.Label Label2 
         Caption         =   "cm"
         Height          =   255
         Index           =   1
         Left            =   3000
         TabIndex        =   15
         Top             =   840
         Width           =   315
      End
      Begin VB.Label Label2 
         Caption         =   "cm"
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   14
         Top             =   480
         Width           =   315
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         Caption         =   "Direita:"
         Height          =   255
         Left            =   180
         TabIndex        =   13
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         Caption         =   "Esquerda:"
         Height          =   255
         Left            =   180
         TabIndex        =   12
         Top             =   1200
         Width           =   1215
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Inferior:"
         Height          =   255
         Left            =   180
         TabIndex        =   11
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Superior:"
         Height          =   255
         Left            =   180
         TabIndex        =   10
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.CommandButton cmdGravar 
      Caption         =   "Gravar"
      Height          =   375
      Left            =   1320
      TabIndex        =   4
      Top             =   3000
      Width           =   1215
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "Sair"
      Height          =   375
      Left            =   2640
      TabIndex        =   5
      Top             =   3000
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Height          =   50
      Left            =   120
      TabIndex        =   8
      Top             =   2820
      Width           =   3915
   End
   Begin VB.Label lblNome 
      Caption         =   "Nome do Formulário"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1440
      TabIndex        =   7
      Top             =   180
      Width           =   2355
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Formulário:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   180
      TabIndex        =   6
      Top             =   180
      Width           =   1155
   End
End
Attribute VB_Name = "FrmMargensForms"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private XFT_NomeFormulario As String
Private XFO_RSMARGEM As ADODB.Recordset

Property Get NomeForm() As String
  NomeForm = XFT_NomeFormulario
End Property

Property Let NomeForm(Value As String)
  XFT_NomeFormulario = Value
End Property

Private Sub cmdGravar_Click()
  Dim XLO_FORM As ADODB.Recordset

  On Error GoTo erro
  
  SubQOpenRecordset XLO_FORM, _
    "SELECT * FROM FormulariosMargens " & _
    "WHERE foma_tx_formulario = '" & NomeForm & "'", _
    Estatico
  If XLO_FORM.EOF Then
    Conexao.Execute _
      "INSERT INTO FormulariosMargens(foma_tx_formulario, foma_nr_superior, foma_nr_inferior, foma_nr_esquerda, foma_nr_direita) " & _
      "VALUES ('" & NomeForm & "'," & _
      FunTrataFloat(txtSuperior.Text) & "," & _
      FunTrataFloat(txtInferior.Text) & "," & _
      FunTrataFloat(txtEsquerda.Text) & "," & _
      FunTrataFloat(txtDireita.Text) & ") "
  Else
    Conexao.Execute _
      "UPDATE FormulariosMargens SET " & _
      "  foma_nr_superior = " & FunTrataFloat(txtSuperior.Text) & "," & _
      "  foma_nr_inferior = " & FunTrataFloat(txtInferior.Text) & "," & _
      "  foma_nr_esquerda = " & FunTrataFloat(txtEsquerda.Text) & "," & _
      "  foma_nr_direita = " & FunTrataFloat(txtDireita.Text) & " " & _
      "WHERE foma_tx_formulario = '" & NomeForm & "'"
  End If
  XLO_FORM.Close
  
  Unload Me
  Exit Sub

erro:
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "ERRO"
End Sub

Private Sub cmdSair_Click()
  Unload Me
End Sub

Private Sub Form_Load()
  On Error GoTo erro
  lblNome.Caption = NomeForm
  SubQOpenRecordset XFO_RSMARGEM, _
    "SELECT * FROM FormulariosMargens " & _
    "WHERE foma_tx_formulario = '" & NomeForm & "'", _
    Estatico
  CarregaCampos
  Exit Sub
erro:
  MsgBox Err.Number & " - " & Err.Description, vbCritical, "ERRO"
End Sub

Private Sub CarregaCampos()
  If Not XFO_RSMARGEM.EOF Then
    txtSuperior.Text = Format(FunNuloVal(XFO_RSMARGEM("foma_nr_superior").Value), "Standard")
    txtInferior.Text = Format(FunNuloVal(XFO_RSMARGEM("foma_nr_inferior").Value), "Standard")
    txtEsquerda.Text = Format(FunNuloVal(XFO_RSMARGEM("foma_nr_esquerda").Value), "Standard")
    txtDireita.Text = Format(FunNuloVal(XFO_RSMARGEM("foma_nr_direita").Value), "Standard")
  End If
End Sub

Private Sub txtDireita_LostFocus()
  txtDireita.Text = Format(txtDireita.Text, "Standard")
End Sub

Private Sub txtEsquerda_LostFocus()
  txtEsquerda.Text = Format(txtEsquerda.Text, "Standard")
End Sub

Private Sub txtInferior_LostFocus()
  txtInferior.Text = Format(txtInferior.Text, "Standard")
End Sub

Private Sub txtSuperior_LostFocus()
  txtSuperior.Text = Format(txtSuperior.Text, "Standard")
End Sub
