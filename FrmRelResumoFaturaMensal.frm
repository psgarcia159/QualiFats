VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelResumoFaturaMensal 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório Resumo Faturamento Mensal"
   ClientHeight    =   2295
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   7005
   Icon            =   "FrmRelResumoFaturaMensal.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   7005
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraPrincipal 
      Height          =   1815
      Left            =   60
      TabIndex        =   2
      Top             =   -60
      Width           =   6855
      Begin Threed.SSFrame FraIndexador 
         Height          =   555
         Left            =   1740
         TabIndex        =   3
         Top             =   120
         Width           =   3390
         _Version        =   65536
         _ExtentX        =   5980
         _ExtentY        =   979
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin MSDataListLib.DataCombo CboIndexador 
            Bindings        =   "FrmRelResumoFaturaMensal.frx":2AFA
            Height          =   315
            Left            =   1260
            TabIndex        =   12
            Top             =   180
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "moed_tx_descricao"
            BoundColumn     =   "moed_cd_codmoeda"
            Text            =   "CboIndexador"
         End
         Begin Threed.SSCommand CmdLimparIndexador 
            Height          =   315
            Left            =   2760
            TabIndex        =   13
            Top             =   180
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelResumoFaturaMensal.frx":2B15
            Picture         =   "FrmRelResumoFaturaMensal.frx":2F67
         End
         Begin MSAdodcLib.Adodc DatIndexador 
            Height          =   330
            Left            =   1380
            Top             =   180
            Visible         =   0   'False
            Width           =   1530
            _ExtentX        =   2699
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
            Caption         =   "DatIndexador"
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            Caption         =   "Indexador :"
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
            Left            =   120
            TabIndex        =   14
            Top             =   240
            Width           =   1050
         End
      End
      Begin VB.Frame Frame1 
         Height          =   1035
         Left            =   120
         TabIndex        =   4
         Top             =   660
         Width           =   6615
         Begin MSDataListLib.DataCombo CboCliente 
            Bindings        =   "FrmRelResumoFaturaMensal.frx":3079
            Height          =   315
            Left            =   1380
            TabIndex        =   5
            Top             =   180
            Width           =   4650
            _ExtentX        =   8202
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "focl_tx_fantasia"
            BoundColumn     =   "focl_cd_forncli"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimparCliente 
            Height          =   315
            Left            =   6120
            TabIndex        =   6
            Top             =   180
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelResumoFaturaMensal.frx":3092
            Picture         =   "FrmRelResumoFaturaMensal.frx":30AE
         End
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmRelResumoFaturaMensal.frx":31C0
            Height          =   330
            Left            =   2280
            TabIndex        =   7
            Top             =   555
            Width           =   3765
            _ExtentX        =   6641
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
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
         Begin Threed.SSCommand cmdLimpaPcr 
            Height          =   315
            Left            =   6120
            TabIndex        =   8
            Top             =   555
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            Enabled         =   0   'False
            MouseIcon       =   "FrmRelResumoFaturaMensal.frx":31D5
            Picture         =   "FrmRelResumoFaturaMensal.frx":31F1
         End
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   1380
            TabIndex        =   9
            Top             =   540
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            Enabled         =   0   'False
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSAdodcLib.Adodc DatPcr 
            Height          =   330
            Left            =   2520
            Top             =   540
            Visible         =   0   'False
            Width           =   2355
            _ExtentX        =   4154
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
            Caption         =   "DatPcr"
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
         Begin MSAdodcLib.Adodc DatCliente 
            Height          =   330
            Left            =   2520
            Top             =   180
            Visible         =   0   'False
            Width           =   2355
            _ExtentX        =   4154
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
            Caption         =   "DatCliente"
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
         Begin VB.Label LblNomeFantasia 
            Alignment       =   1  'Right Justify
            Caption         =   "Cliente:"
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
            Left            =   120
            TabIndex        =   11
            Top             =   240
            Width           =   1200
         End
         Begin VB.Label LblPcr 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro Custo:"
            Enabled         =   0   'False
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
            Left            =   120
            TabIndex        =   10
            Top             =   660
            Width           =   1200
         End
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   5820
      TabIndex        =   1
      Top             =   1860
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   4680
      TabIndex        =   0
      Top             =   1860
      Width           =   1035
   End
End
Attribute VB_Name = "FrmRelResumoFaturaMensal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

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
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    
  Dim XLT_FILTROFORNCLI As String         'Filtro do Fonrcliente que será apresentado no Relatório
  Dim XLT_FILTROPERIODO As String         'Filtro da Dt Emissão que será apresentado no Relatório
  Dim XLT_FILTROCENTROCUSTO As String     'Filtro do C.Custo que será apresentado no Relatório
  Dim XLT_FILTROINDEXADOR As String
  Dim XLO_COMANDO As New ADODB.Command
  
  With XLO_COMANDO
    .CommandTimeout = 0
    .CommandText = "sp_FATRelResumoFaturamentoMensal"
    .CommandType = adCmdStoredProc
    Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
    'Cria automaticamente todos os parâmetros dentro do objeto Comando
    .Parameters.Refresh
  End With

  Me.MousePointer = vbHourglass

  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Filtro Empresa
  XLO_COMANDO.Parameters(1).Value = PCodEmpresa
  
  'Indexador
  If CboIndexador.BoundText <> "" Then
    XLO_COMANDO.Parameters(2).Value = DatIndexador.Recordset!moed_cd_CodMoeda
    XLT_FILTROINDEXADOR = "Indexador: " & DatIndexador.Recordset!moed_tx_descricao
  Else
    XLO_COMANDO.Parameters(2).Value = 0
    XLT_FILTROINDEXADOR = "Indexador: Real"
  End If
   
  'Filtro Cliente
  If CboCliente.BoundText <> "" Then
    XLO_COMANDO.Parameters(3).Value = CboCliente.BoundText
    XLO_COMANDO.Parameters(4).Value = CboCliente.BoundText
    XLT_FILTROFORNCLI = "Cliente: " & Trim$(CboCliente.Text)
  Else
    XLO_COMANDO.Parameters(3).Value = 0
    XLO_COMANDO.Parameters(4).Value = 999999
    XLT_FILTROFORNCLI = "Cliente: Geral"
  End If
  
  'Filtro de Centro de Custo
  If CboCliente.BoundText <> "" Then
    If CboPcr.BoundText <> "" Then 'IF/ELSE inserido em 06/06/08 - Patrícia
            XLO_COMANDO.Parameters(5).Value = CboPcr.BoundText
            XLO_COMANDO.Parameters(6).Value = CboPcr.BoundText
            XLT_FILTROCENTROCUSTO = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
                " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
    Else
            XLO_COMANDO.Parameters(5).Value = 0
            XLO_COMANDO.Parameters(6).Value = 0
            XLT_FILTROCENTROCUSTO = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
                " - " + DatPcr.Recordset.Fields("cere_tx_descricao")

    End If
   
  Else
    XLO_COMANDO.Parameters(5).Value = 0
    XLO_COMANDO.Parameters(6).Value = 999999
    XLT_FILTROCENTROCUSTO = "Centro de Custo: Geral"
  End If
  
  'Abre os recordsets e verifica se eles possuem dados
  Set XGO_RSRELATORIO = XLO_COMANDO.Execute
  If XGO_RSRELATORIO.EOF Then
      MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
      Me.MousePointer = vbDefault
      Exit Sub
  End If
  Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)

  'Carrega os relatórios
  FrmVisRelatorios.Caption = "Relatório - Resumo de Faturamento Mensal"
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelResumoFaturamentoMensal.rpt")

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Periodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroIndexador").Text = Chr(34) + XLT_FILTROFORNCLI + Chr(34)
    .GetItemByName("FiltroCliente").Text = Chr(34) + XLT_FILTROFORNCLI + Chr(34)
    .GetItemByName("FiltroCentroCusto").Text = Chr(34) + XLT_FILTROCENTROCUSTO + Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  Me.MousePointer = vbDefault

End Sub

Private Sub CmdLimpaPcr_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.Text = ""
End Sub


Private Sub CmdLimparCliente_Click()
  CboCliente.Text = ""
  CboCliente.BoundText = ""
End Sub

Private Sub Form_Load()
  
  subManutencaoJanelasAtivas "I", "FrmRelPagtoRealizar"
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
  subConectarControleDadosNV DatCliente, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
  subConectarControleDadosNV DatIndexador, "SELECT * FROM Moedas ORDER BY moed_tx_Descricao", Estatico
  
  End Sub
  
Private Sub MskPcr_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskPcr_LostFocus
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

Private Sub OptCentrodecusto_Click()
  CboCliente.Enabled = False
  LblNomeFantasia.Enabled = False
  CmdLimparCliente.Enabled = False
  CboPcr.Enabled = True
  LblPcr.Enabled = True
  cmdLimpaPcr.Enabled = True
  MskPcr.Enabled = True
  
End Sub

Private Sub optCliente_Click()
  CboCliente.Enabled = True
  LblNomeFantasia.Enabled = True
  CmdLimparCliente.Enabled = True
  CboPcr.Enabled = False
  LblPcr.Enabled = False
  cmdLimpaPcr.Enabled = False
  MskPcr.Enabled = False
End Sub
