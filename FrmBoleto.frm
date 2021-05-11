VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmBoleto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Edição de Boleto Bancário"
   ClientHeight    =   4275
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6435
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
   ScaleHeight     =   4275
   ScaleWidth      =   6435
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdConfirmar 
      Caption         =   "Confirmar"
      Height          =   375
      Left            =   3780
      TabIndex        =   6
      Top             =   3780
      Width           =   1215
   End
   Begin VB.CommandButton cmdRetornar 
      Caption         =   "Retornar"
      Height          =   375
      Left            =   5100
      TabIndex        =   7
      Top             =   3780
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   75
      Left            =   60
      TabIndex        =   14
      Top             =   3540
      Width           =   6555
   End
   Begin VB.TextBox txtSacado 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1920
      TabIndex        =   5
      Top             =   3060
      Width           =   4395
   End
   Begin VB.TextBox txtValor 
      Enabled         =   0   'False
      Height          =   315
      Left            =   4440
      TabIndex        =   4
      Top             =   2640
      Width           =   1875
   End
   Begin MSComCtl2.DTPicker dtpVenc 
      Height          =   315
      Left            =   1920
      TabIndex        =   3
      Top             =   2640
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   45350913
      CurrentDate     =   37875
   End
   Begin VB.TextBox txtLocalPag 
      Height          =   315
      Left            =   1920
      TabIndex        =   2
      Top             =   2220
      Width           =   4395
   End
   Begin VB.TextBox txtBoleto 
      Enabled         =   0   'False
      Height          =   315
      Left            =   1980
      TabIndex        =   0
      Top             =   60
      Width           =   1575
   End
   Begin VB.TextBox txtInstrucao 
      Height          =   1275
      Left            =   120
      MaxLength       =   200
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   780
      Width           =   6195
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      Caption         =   "Sacado:"
      Height          =   195
      Left            =   180
      TabIndex        =   13
      Top             =   3180
      Width           =   1635
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Valor:"
      Height          =   195
      Left            =   3660
      TabIndex        =   12
      Top             =   2760
      Width           =   675
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Data de Vencimento:"
      Height          =   195
      Left            =   180
      TabIndex        =   11
      Top             =   2760
      Width           =   1635
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Local do Pagamento:"
      Height          =   195
      Left            =   180
      TabIndex        =   10
      Top             =   2340
      Width           =   1635
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Número do Boleto:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   9
      Top             =   180
      Width           =   1695
   End
   Begin VB.Label lblIntrucoes 
      Caption         =   "Instruções do Boleto:"
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   540
      Width           =   1875
   End
End
Attribute VB_Name = "FrmBoleto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdConfirmar_Click()
  Boleto.Instrucoes = txtInstrucao.Text
  Boleto.LocalPag = txtLocalPag.Text
  
  XGB_RESPOSTA = True
  Unload Me
End Sub

Private Sub cmdRetornar_Click()
  XGB_RESPOSTA = False
  Unload Me
End Sub

Private Sub Form_Load()
  txtBoleto.Text = Boleto.Bloqueto
  txtInstrucao.Text = Boleto.Instrucoes
  txtLocalPag.Text = Boleto.LocalPag
  dtpVenc.Value = Boleto.DtVencimento
  txtValor.Text = Format(Boleto.Valor, "Standard")
  txtSacado.Text = Boleto.Sacado
End Sub
