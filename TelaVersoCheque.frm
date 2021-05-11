VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form TelaVersoCheque 
   Caption         =   "Impressão do Verso do Cheque"
   ClientHeight    =   2310
   ClientLeft      =   2160
   ClientTop       =   2970
   ClientWidth     =   6945
   Icon            =   "TelaVersoCheque.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2310
   ScaleWidth      =   6945
   Begin VB.Frame FraNumCheque 
      Caption         =   "Nº do Cheque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   1005
      TabIndex        =   0
      Top             =   195
      Width           =   4935
      Begin VB.TextBox TxtInicio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1440
         TabIndex        =   1
         Top             =   330
         Width           =   825
      End
      Begin VB.TextBox TxtFim 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   3120
         TabIndex        =   2
         Top             =   330
         Width           =   825
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Até:"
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
         Left            =   2715
         TabIndex        =   8
         Top             =   345
         Width           =   375
      End
      Begin VB.Label Label4 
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
         Left            =   1005
         TabIndex        =   7
         Top             =   345
         Width           =   390
      End
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   375
      Left            =   4830
      TabIndex        =   4
      Top             =   1815
      Width           =   975
      _Version        =   65536
      _ExtentX        =   1720
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   "&Imprimir"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdCancelar 
      Height          =   375
      Left            =   5895
      TabIndex        =   5
      Top             =   1815
      Width           =   975
      _Version        =   65536
      _ExtentX        =   1720
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   "&Cancelar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSAdodcLib.Adodc DatConta 
      Height          =   330
      Left            =   1650
      Top             =   1170
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatConta"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSDataListLib.DataCombo CboCCorrente 
      Bindings        =   "TelaVersoCheque.frx":0442
      Height          =   330
      Left            =   870
      TabIndex        =   3
      Top             =   1230
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "desccombo"
      BoundColumn     =   "coco_cd_codigo"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label LblStatus 
      Alignment       =   1  'Right Justify
      Caption         =   "Banco:"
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
      Left            =   150
      TabIndex        =   6
      Top             =   1275
      Width           =   660
   End
End
Attribute VB_Name = "TelaVersoCheque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
    On Error GoTo TrataErro:
    Dim TamanhoPapel As Single
    Dim RecebeCampo As String
    Dim LargPapel As Single, AltPapel As Single
    Dim ResVersoCheques As Object
    
    Printer.ScaleMode = 7  'vbCentimeters
    
    TamanhoPapel = Printer.PaperSize
    
    Printer.Orientation = 1  'Portrait
    LargPapel = 17.6 / 567 'Convertendo Twips para Cms
    AltPapel = 7.6 / 567 'Convertendo Twips para Cms
    
    If MsgBox("Confirma emissão dos versos dos cheques?", vbQuestion + vbYesNo, "ATENÇÃO") = vbNo Then Exit Sub
    
    If FunObrigatorioTXT(TxtInicio, "O número do cheque é obrigatório!") Then
        TxtInicio.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioTXT(TxtFim, "O número do cheque é obrigatório!") Then
        TxtFim.SetFocus
        Exit Sub
    End If
    
    If FunObrigatorioCBO(CboCCorrente, "O Banco é obrigatório!") Then
        CboCCorrente.SetFocus
        Exit Sub
    End If
         
    SubQOpenRecordset ResVersoCheques, "SELECT * FROM ConsFINVersoCheques WHERE coco_cd_codigo = " & CboCCorrente.BoundText & " AND vech_tx_numcheque >='" & TxtInicio.Text & "' AND vech_tx_numcheque <= '" & TxtFim.Text & "'", "Estatico"
    
    'Printer.CurrentY = 0
    If Not (ResVersoCheques.EOF And ResVersoCheques.BOF) Then
        ResVersoCheques.MoveFirst
        While Not (ResVersoCheques.EOF)
            Printer.CurrentY = 0
            Printer.CurrentY = Printer.CurrentY + 0.5
            RecebeCampo = FunNulo(ResVersoCheques!vech_tx_descricaoverso)
            subQuebraTexto RecebeCampo, 4, 13.5, 8, "ARIAL", False, False
            Printer.EndDoc
            ResVersoCheques.MoveNext
     '       Printer.CurrentY = Printer.CurrentY + 7.1
        Wend
    End If
    ResVersoCheques.Close
      
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Exit Sub
End Sub
    
    

Private Sub Form_Activate()
     Set Formulario = TelaVersoCheque
End Sub

Private Sub Form_Load()
    
    Set Formulario = TelaVersoCheque
    
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENCCcombo where empr_cd_empresa=" & PCodEmpresa & " ORDER BY coco_tx_Descricao", Estatico
    
End Sub

Private Sub TxtFim_KeyPress(KeyAscii As Integer)
     If (Not FunDigito(KeyAscii)) And KeyAscii <> 8 And KeyAscii <> 44 Then
        KeyAscii = 0
    End If
End Sub

Private Sub TxtInicio_KeyPress(KeyAscii As Integer)
    If (Not FunDigito(KeyAscii)) And KeyAscii <> 8 And KeyAscii <> 44 Then
        KeyAscii = 0
    End If
End Sub
