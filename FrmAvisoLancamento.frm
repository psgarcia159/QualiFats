VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmTransfCusto 
   Caption         =   "Transferência de Custo"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   1365
   ClientWidth     =   9435
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5385
   ScaleWidth      =   9435
   Begin Threed.SSPanel SSPanel1 
      Height          =   4785
      Left            =   75
      TabIndex        =   13
      Top             =   75
      Width           =   9300
      _Version        =   65536
      _ExtentX        =   16404
      _ExtentY        =   8440
      _StockProps     =   15
      BackColor       =   12632256
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.Frame FraGeral 
         Height          =   4560
         Left            =   150
         TabIndex        =   14
         Top             =   60
         Width           =   9000
         Begin Threed.SSFrame FraBcOrigem 
            Height          =   1380
            Left            =   165
            TabIndex        =   15
            Top             =   967
            Width           =   8670
            _Version        =   65536
            _ExtentX        =   15293
            _ExtentY        =   2434
            _StockProps     =   14
            Caption         =   "Origem"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin MSMask.MaskEdBox MskConta 
               Height          =   330
               Left            =   1680
               TabIndex        =   4
               Top             =   855
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   7
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo CboPlanoContas 
               Bindings        =   "FrmAvisoLancamento.frx":0000
               Height          =   330
               Left            =   2610
               TabIndex        =   5
               Top             =   855
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   582
               _Version        =   393216
               MatchEntry      =   -1  'True
               Style           =   2
               ListField       =   "desccombo"
               BoundColumn     =   "plco_cd_codreduzido"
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
            Begin MSMask.MaskEdBox MskPcr 
               Height          =   330
               Left            =   1680
               TabIndex        =   2
               Top             =   375
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   20
               PromptChar      =   " "
            End
            Begin MSDataListLib.DataCombo CboPcr 
               Bindings        =   "FrmAvisoLancamento.frx":0017
               Height          =   330
               Left            =   2610
               TabIndex        =   3
               Top             =   375
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   582
               _Version        =   393216
               MatchEntry      =   -1  'True
               Style           =   2
               ListField       =   "desccombo"
               BoundColumn     =   "cere_cd_estruturado"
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
            Begin VB.Label Label9 
               Alignment       =   1  'Right Justify
               Caption         =   "Centro Custo:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   75
               TabIndex        =   17
               Top             =   420
               Width           =   1560
            End
            Begin VB.Label Label8 
               Alignment       =   1  'Right Justify
               Caption         =   "Conta Contábil:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   150
               TabIndex        =   16
               Top             =   900
               Width           =   1485
            End
         End
         Begin MSAdodcLib.Adodc DatHistorico 
            Height          =   330
            Left            =   2880
            Top             =   4035
            Visible         =   0   'False
            Width           =   2340
            _ExtentX        =   4128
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
            Caption         =   "DatHistorico"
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
         Begin MSDataListLib.DataCombo CboHistorico 
            Bindings        =   "FrmAvisoLancamento.frx":002C
            Height          =   315
            Left            =   1845
            TabIndex        =   10
            Top             =   4035
            Width           =   6585
            _ExtentX        =   11615
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            ListField       =   "hist_tx_descricao"
            BoundColumn     =   "hist_cd_historico"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparHistorico 
            Height          =   330
            Left            =   8460
            TabIndex        =   18
            Top             =   4020
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmAvisoLancamento.frx":0047
            Picture         =   "FrmAvisoLancamento.frx":0499
         End
         Begin Threed.SSFrame FraBcDestino 
            Height          =   1395
            Left            =   165
            TabIndex        =   19
            Top             =   2475
            Width           =   8685
            _Version        =   65536
            _ExtentX        =   15319
            _ExtentY        =   2461
            _StockProps     =   14
            Caption         =   "Destino"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin MSMask.MaskEdBox MskConta3 
               Height          =   330
               Left            =   1680
               TabIndex        =   8
               Top             =   870
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               PromptInclude   =   0   'False
               MaxLength       =   7
               PromptChar      =   "_"
            End
            Begin MSDataListLib.DataCombo CboPlanoContas3 
               Bindings        =   "FrmAvisoLancamento.frx":05AB
               Height          =   330
               Left            =   2610
               TabIndex        =   9
               Top             =   870
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   582
               _Version        =   393216
               MatchEntry      =   -1  'True
               Style           =   2
               ListField       =   "desccombo"
               BoundColumn     =   "plco_cd_codreduzido"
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
            Begin MSMask.MaskEdBox MskPcr3 
               Height          =   330
               Left            =   1680
               TabIndex        =   6
               Top             =   390
               Width           =   855
               _ExtentX        =   1508
               _ExtentY        =   582
               _Version        =   393216
               MaxLength       =   20
               PromptChar      =   " "
            End
            Begin MSDataListLib.DataCombo CboPcr3 
               Bindings        =   "FrmAvisoLancamento.frx":05C2
               Height          =   330
               Left            =   2610
               TabIndex        =   7
               Top             =   390
               Width           =   5955
               _ExtentX        =   10504
               _ExtentY        =   582
               _Version        =   393216
               MatchEntry      =   -1  'True
               Style           =   2
               ListField       =   "desccombo"
               BoundColumn     =   "cere_cd_estruturado"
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
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               Caption         =   "Conta Contábil:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   150
               TabIndex        =   21
               Top             =   915
               Width           =   1485
            End
            Begin VB.Label Label10 
               Alignment       =   1  'Right Justify
               Caption         =   "Centro Custo:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   75
               TabIndex        =   20
               Top             =   435
               Width           =   1560
            End
         End
         Begin Threed.SSFrame SSFrame1 
            Height          =   675
            Left            =   165
            TabIndex        =   22
            Top             =   165
            Width           =   8655
            _Version        =   65536
            _ExtentX        =   15266
            _ExtentY        =   1191
            _StockProps     =   14
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ShadowStyle     =   1
            Begin VB.TextBox TxtVlTransf 
               Height          =   315
               Left            =   5550
               MaxLength       =   50
               TabIndex        =   1
               Top             =   225
               Width           =   1485
            End
            Begin MSComCtl2.DTPicker DtpDtTransf 
               Height          =   315
               Left            =   2670
               TabIndex        =   0
               Top             =   225
               Width           =   1275
               _ExtentX        =   2249
               _ExtentY        =   556
               _Version        =   393216
               DateIsNull      =   -1  'True
               Format          =   24510465
               CurrentDate     =   37460
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               Caption         =   "Data Transferência:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   825
               TabIndex        =   24
               Top             =   255
               Width           =   1770
            End
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               Caption         =   "Valor:"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Left            =   4830
               TabIndex        =   23
               Top             =   255
               Width           =   675
            End
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            Caption         =   "Histórico:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   900
            TabIndex        =   25
            Top             =   4065
            Width           =   885
         End
      End
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2775
      TabIndex        =   11
      Top             =   4965
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Gravar"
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
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   5625
      TabIndex        =   12
      Top             =   4965
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2413
      _ExtentY        =   593
      _StockProps     =   78
      Caption         =   "&Sair"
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
      Height          =   345
      Left            =   7095
      Top             =   4725
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
      _ExtentY        =   609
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
   Begin MSAdodcLib.Adodc DatPCR 
      Height          =   330
      Left            =   7095
      Top             =   5070
      Visible         =   0   'False
      Width           =   2265
      _ExtentX        =   3995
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
      Caption         =   "DatPCR"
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
End
Attribute VB_Name = "FrmTransfCusto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XContaOrigem As String 'Armazena o nº da conta origem
Dim XPcrOrigem As String 'Armazena o código do Pcr do banco origem
Dim XContaDestino As String 'Armazena o nº da conta destino
Dim XPcrDestino As String 'Armazena o código do Pcr do banco destino
Dim XPcrCompl As String 'Armazena o código do Pcr do complemento

'Variáveis utilizadas na gravação do formulário
Dim Sql As String
Dim XTipoDoc As Integer
Dim XControle As Integer
Function funChecarCampos() As Boolean
    funChecarCampos = True
    
    If FunObrigatorioTXT(TxtVlTransf, "O valor da transferência é obrigatório!") Then
        TxtVlTransf.SetFocus
        Exit Function
    End If
    If FunObrigatorioMSK(MskPcr, "O Centro de Custo (Origem) é obrigatório!") Then
        MskPcr.SetFocus
        Exit Function
    End If
    If FunObrigatorioMSK(Mskconta, "A Conta Contábil (Origem) é obrigatória!") Then
        Mskconta.SetFocus
        Exit Function
    End If
    If FunObrigatorioMSK(MskPcr3, "O Centro de Custo (Destino) é obrigatório!") Then
        MskPcr3.SetFocus
        Exit Function
    End If
    If FunObrigatorioMSK(MskConta3, "A Conta Contábil (Destino) é obrigatória!") Then
        MskConta3.SetFocus
        Exit Function
    End If
        
    funChecarCampos = False
End Function

Private Sub CboHistorico_GotFocus()
    CboHistorico.Text = "Transferência de Custos"
End Sub


Private Sub CboPcr_Change()
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr.BoundText = MskPcr.Text
            CboPcr.SetFocus
            Exit Sub
        End If
        MskPcr.Text = CboPcr.BoundText
        XPcrOrigem = DatPcr.Recordset.Fields("cere_cd_pcr")
    End If
End Sub

Private Sub CboPcr3_Change()
    If CboPcr3.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr3.SelectedItem
        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPcr3.BoundText = MskPcr3.Text
            CboPcr3.SetFocus
            Exit Sub
        End If
        MskPcr3.Text = CboPcr3.BoundText
        XPcrDestino = DatPcr.Recordset.Fields("cere_cd_pcr")
    End If
End Sub

Private Sub CboPlanoContas_Change()
    If CboPlanoContas.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas.BoundText = Mskconta.Text  '? Não deveria permitir gravar uma conta que não é analítica
            CboPlanoContas.SetFocus
            Exit Sub
        End If
        Mskconta.Text = CboPlanoContas.BoundText
    End If
End Sub

Private Sub CboPlanoContas3_Change()
    If CboPlanoContas3.Text <> "" Then
        DatConta.Recordset.Bookmark = CboPlanoContas3.SelectedItem
        If DatConta.Recordset.Fields("plco_tx_tipo") <> "A" Then
            MsgBox "Este item do Plano de Contas não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
            CboPlanoContas3.BoundText = MskConta3.Text
            CboPlanoContas3.SetFocus
            Exit Sub
        End If
        MskConta3.Text = CboPlanoContas3.BoundText
    End If

End Sub


Private Sub CmdDesistir_Click()
    Unload Me
End Sub

Private Sub CmdGravar_Click()
    
    On Error GoTo TrataErro
       
    If funChecarCampos Then Exit Sub
    
    Dim xNumFat As Long
    Dim XNumDoc As String
    Dim XMovimentacao As String
    Dim Cont As Integer
    Dim ResFormulario As Object
    Dim ResDoc As Object
    Dim XConta As String
    Dim XPcr As String
    Dim Xdoc As String
    
    If (CboPcr.BoundText = CboPcr3.BoundText) And (CboPlanoContas.BoundText = CboPlanoContas3.BoundText) Then
        MsgBox "Não é possível transferir para o mesmos Centro Custo e a mesma Conta Contábil!", vbCritical, "ATENÇÃO"
        Exit Sub
    End If

    'Obter o código do tipo de documento p/ transf.
    SubQOpenRecordset ResDoc, "SELECT tido_cd_tipodoc FROM TipoDocumentos WHERE tido_tx_sigla='TRCC'", "Estatico"
    XTipoDoc = ResDoc!tido_cd_tipodoc
    ResDoc.Close
    
    XControle = FunPegaGuardaUltimo("C") 'Gera um nº de controle que será o mesmo para todos os registros desta gravação
    Cont = 0
    XMovimentacao = "E"
    
    While (Cont <= 1)
        'Insere o crédito e o débito na tabela de notas fiscais/duplicatas/distribuicao
    
        'Abre o banco de Dados
        SubQOpenRecordset ResFormulario, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResFormulario.AddNew
                    
        'Gera novo Nº de documento e de fatura
        xNumFat = FunPegaGuardaUltimo("F")
        XNumDoc = Format(FunPegaGuardaUltimo("D"), "A000000000")
                    
        ResFormulario!nofi_tx_serie = "U"
        ResFormulario!nofi_tx_status = "R"
        ResFormulario!tido_cd_tipodoc = XTipoDoc
        ResFormulario!nofi_dt_entrada = Format$(DtpDtTransf.Value, "DD/MM/YY")
        ResFormulario!nofi_dt_emissao = Format$(DtpDtTransf.Value, "DD/MM/YY")
        ResFormulario!nofi_tx_historico = FunNulo(CboHistorico.Text)
        ResFormulario!nofi_vl_valor = FunNuloVal(TxtVlTransf.Text)
        ResFormulario!nofi_tx_tipomov = XMovimentacao
        ResFormulario!nofi_nr_fatura = xNumFat
        ResFormulario!nofi_nr_documento = XNumDoc
        ResFormulario!nofi_tx_distribuir = "N"
        ResFormulario!nofi_tx_tipofatura = "1"
        ResFormulario!nofi_tx_controle = XControle
        ResFormulario!empr_cd_empresa = PCodEmpresa
        
        ResFormulario.Update
    
        Chave = ResFormulario!nofi_cd_notafiscal
            
        ResFormulario.Close
                    
        ''XTipoPag = CboTipoPag.ItemData(CboTipoPag.ListIndex)
              
        'If Cont = 0 Then
        If Cont = 1 Then
           XMovimentacao = "D"
           DatConta.Recordset.Bookmark = CboPlanoContas.SelectedItem
           XConta = DatConta.Recordset.Fields("plco_cd_conta")
           DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
           XPcr = DatPcr.Recordset.Fields("cere_cd_pcr")
        Else
           XMovimentacao = "C"
           DatConta.Recordset.Bookmark = CboPlanoContas3.SelectedItem
           XConta = DatConta.Recordset.Fields("plco_cd_conta")
           DatPcr.Recordset.Bookmark = CboPcr3.SelectedItem
           XPcr = DatPcr.Recordset.Fields("cere_cd_pcr")
        End If
                    
        'Distribuição
        Sql = "INSERT INTO Distribuicao (nofi_cd_notafiscal,plco_cd_conta,cere_cd_pcr,dist_vl_valor)" & _
                          " VALUES (" & Chave & ",'" & XConta & "','" & XPcr & "'," & FunNuloVal(FunTrataFloat(TxtVlTransf.Text)) & ")"
        Conexao.Execute Sql
      
        'Duplicatas
        Sql = "INSERT INTO Duplicatas (dupl_nr_duplicata,dupl_tx_debcred,dupl_tx_status,dupl_dt_vencimento,dupl_vl_valor," & _
              "dupl_dt_pagrec,dupl_nr_fatura)" & _
              " VALUES ('U','" & XMovimentacao & "','R'," & FunNuloData(DtpDtTransf.Value, NomeSgbd) & "," & FunNuloVal(FunTrataFloat(TxtVlTransf.Text)) & "," & FunNuloData(DtpDtTransf.Value, NomeSgbd) & "," & _
              "" & xNumFat & ")"
        Conexao.Execute Sql
        
        Cont = Cont + 1
        XMovimentacao = "S"
    Wend
    
    Unload Me
    
Exit Sub
ResumoDoErro:
    Unload Me
    Exit Sub

TrataErro:
    funTrataErros (ComMensagem)
    Resume ResumoDoErro
End Sub


Private Sub CmdLimparHistorico_Click()
    CboHistorico.BoundText = 0
    CboHistorico.Text = ""
End Sub

Private Sub Form_Activate()
    Set Formulario = FrmTransfCusto
    If XFormulario = "FrmTransfCusto" Then
        DtpDtTransf.SetFocus
    End If
End Sub

Private Sub Form_Load()
    
    subManutencaoJanelasAtivas "I", "FrmTransfCusto"
    
    subConectarControleDadosNV DatHistorico, "SELECT * FROM Historicos ORDER BY hist_tx_descricao", Estatico
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    'subConectarControleDados DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY plco_cd_estruturado", Estatico
    subConectarControleDadosNV DatConta, "SELECT * FROM ConsGENPCcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and plco_tx_Tipo = 'A' ORDER BY plco_tx_desccontabil", Estatico
    
    If XFormulario = "TelaNotasFiscais" Or XFormulario = "TelaFatura" Or XFormulario = "TelaDuplicatas" Then
        subPreencheCampos
    ElseIf XFormulario = "FrmTransfCusto" Then
        DtpDtTransf.Value = Format$(Now, "DD/MM/YY")
        TxtVlTransf.Text = ""
        CboHistorico.Text = ""
        MskPcr.Mask = ""
        MskPcr.Text = ""
        MskPcr.Mask = pPCRmascara
        MskPcr3.Mask = ""
        MskPcr3.Text = ""
        MskPcr3.Mask = pPCRmascara
    End If
End Sub
Sub subPreencheCampos()
    Dim Sql As String
    Dim ResTransf As Object
    Dim Status As String
    Dim xcompl As Boolean
    Dim x As Integer

    SubQOpenRecordset ResTransf, "SELECT * FROM ConsFINTransfBancaria WHERE nofi_tx_controle ='" & XControleTransf & "'", "Estatico"
    ResTransf.MoveFirst
    Do While Not ResTransf.EOF
        If ResTransf!nofi_tx_tipomov = "S" Then
            'Dados de NotasFiscais
            CboHistorico.Text = FunNulo(ResTransf!nofi_tx_historico)

            'Dados de Duplicatas
            DtpDtTransf.Value = Format(ResTransf!dupl_dt_vencimento, "dd/mm/yy")

            TxtVlTransf.Text = Format$(ResTransf!dupl_vl_valor, "standard")
                        
            'Dados de Distribuicao
            MskPcr.Text = ResTransf!cere_cd_estruturado
            CboPcr.BoundText = ResTransf!cere_cd_estruturado
            Mskconta.Text = ResTransf!plco_cd_codreduzido
            CboPlanoContas.BoundText = ResTransf!plco_cd_codreduzido
            'MskConta2_LostFocus
        Else
            'Dados de Distribuicao
            MskPcr3.Text = ResTransf!cere_cd_estruturado
            CboPcr3.BoundText = ResTransf!cere_cd_estruturado
            MskConta3.Text = ResTransf!plco_cd_codreduzido
            CboPlanoContas3.BoundText = ResTransf!plco_cd_codreduzido
        End If
        ResTransf.MoveNext
    Loop
    ResTransf.Close
    FraGeral.Enabled = False
    CmdGravar.Enabled = False
End Sub



Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "FrmTransfCusto"
End Sub


Private Sub MskConta_GotFocus()
    Call subSelecionaMSK(Mskconta)
End Sub


Private Sub MskConta_LostFocus()
    If Mskconta.Text <> "" Then
        CboPlanoContas.BoundText = Mskconta.Text
        If CboPlanoContas.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            Mskconta.SetFocus
        End If
    End If
End Sub


Private Sub MskConta3_GotFocus()
    Call subSelecionaMSK(MskConta3)
End Sub


Private Sub MskConta3_LostFocus()
    If MskConta3.Text <> "" Then
        CboPlanoContas3.BoundText = MskConta3.Text
        If CboPlanoContas3.Text = "" Then
            MsgBox "Não existe item do Plano de Contas com este código reduzido.", vbCritical + vbOKOnly, "ATENÇÃO"
            MskConta3.SetFocus
        End If
    End If
End Sub


Private Sub MskPcr_GotFocus()
    Call subSelecionaMSK(MskPcr)
End Sub


Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        MskPcr.Mask = pPCRmascara
        MskPcr.PromptInclude = True
        CboPcr.BoundText = MskPcr.Text
        If CboPcr.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True

End Sub




Private Sub MskPcr3_GotFocus()
    Call subSelecionaMSK(MskPcr3)
End Sub

Private Sub MskPcr3_LostFocus()
    MskPcr3.PromptInclude = False
    If MskPcr3.Text <> "" Then
        MskPcr3.Mask = pPCRmascara
        MskPcr3.PromptInclude = True
        CboPcr3.BoundText = MskPcr3.Text
        If CboPcr3.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr3.Visible = True Then MskPcr3.SetFocus
        End If
    End If
    MskPcr3.PromptInclude = True

End Sub



Private Sub TxtVlTransf_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
        KeyAscii = 13
     End If
End Sub


Private Sub TxtVlTransf_LostFocus()
    Dim x As String
    TxtVlTransf.Text = Format$(TxtVlTransf.Text, "standard")
End Sub


