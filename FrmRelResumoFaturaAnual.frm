VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelResumoFaturaPcr 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório Resumo Faturamento por CR"
   ClientHeight    =   2715
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   8355
   Icon            =   "FrmRelResumoFaturaAnual.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2715
   ScaleWidth      =   8355
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraTipo 
      Caption         =   "Tipo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   2040
      TabIndex        =   15
      Top             =   180
      Width           =   6180
      Begin VB.OptionButton OptAmbos 
         Caption         =   "Ambos"
         Height          =   255
         Left            =   4440
         TabIndex        =   18
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton OptSintetico 
         Caption         =   "Sintético"
         Height          =   255
         Left            =   2640
         TabIndex        =   17
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton OptAnalitico 
         Caption         =   "Analítico"
         Height          =   255
         Left            =   720
         TabIndex        =   16
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame FraPrincipal 
      Height          =   2235
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   8205
      Begin VB.Frame Frame1 
         Height          =   795
         Left            =   120
         TabIndex        =   7
         Top             =   720
         Width           =   7965
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmRelResumoFaturaAnual.frx":2AFA
            Height          =   330
            Left            =   2100
            TabIndex        =   8
            Top             =   315
            Width           =   5460
            _ExtentX        =   9631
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
         Begin Threed.SSCommand cmdLimpaPcr 
            Height          =   315
            Left            =   7575
            TabIndex        =   9
            Top             =   315
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelResumoFaturaAnual.frx":2B0F
            Picture         =   "FrmRelResumoFaturaAnual.frx":2B2B
         End
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   1290
            TabIndex        =   10
            Top             =   315
            Width           =   810
            _ExtentX        =   1429
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSAdodcLib.Adodc DatPcr 
            Height          =   330
            Left            =   2520
            Top             =   360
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
         Begin VB.Label LblPcr 
            Alignment       =   1  'Right Justify
            Caption         =   "Centro Custo:"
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
            Left            =   30
            TabIndex        =   11
            Top             =   345
            Width           =   1200
         End
      End
      Begin VB.Frame Frame2 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   555
         Left            =   130
         TabIndex        =   12
         Top             =   180
         Width           =   1695
         Begin MSComCtl2.DTPicker DtpAno 
            Height          =   315
            Left            =   600
            TabIndex        =   13
            Top             =   180
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            _Version        =   393216
            MousePointer    =   1
            OLEDropMode     =   1
            CustomFormat    =   "yyyy"
            Format          =   20709379
            UpDown          =   -1  'True
            CurrentDate     =   37694.3814351852
         End
         Begin VB.Label LblIniEmissao 
            Alignment       =   1  'Right Justify
            Caption         =   "Ano:"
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
            Width           =   375
         End
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   555
         Left            =   120
         TabIndex        =   3
         Top             =   1560
         Width           =   7965
         _Version        =   65536
         _ExtentX        =   14049
         _ExtentY        =   979
         _StockProps     =   14
         Caption         =   "Status"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   225
            Left            =   1080
            TabIndex        =   6
            Top             =   240
            Value           =   1  'Checked
            Width           =   885
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   3000
            TabIndex        =   5
            Top             =   240
            Value           =   1  'Checked
            Width           =   1425
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   5280
            TabIndex        =   4
            Top             =   240
            Value           =   1  'Checked
            Width           =   990
         End
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   7230
      TabIndex        =   1
      Top             =   2280
      Width           =   1075
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   6150
      TabIndex        =   0
      Top             =   2280
      Width           =   1035
   End
End
Attribute VB_Name = "FrmRelResumoFaturaPcr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CboPcr_Change()
    If CboPcr.Text <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
'        If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
'            MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
'            CboPcr.BoundText = MskPcr.Text
'            CboPcr.SetFocus
'            Exit Sub
'        End If

        MskPcr.PromptInclude = False
        MskPcr.Text = CboPcr.BoundText
        MskPcr.PromptInclude = True
    End If
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim XLT_FILTROSTATUS As String          'Filtro do Status que será apresentado no Relatório
    Dim XLT_FILTROFORNCLI As String         'Filtro do Fonrcliente que será apresentado no Relatório
    Dim XLT_FILTROPERIODO As String         'Filtro da Dt Emissão que será apresentado no Relatório
    Dim XLT_FILTROCENTROCUSTO As String     'Filtro do C.Custo que será apresentado no Relatório
    Dim XLT_STATUS As String               'Status Escolhido
    Dim XLT_STATUS2 As String              'Status Escolhido
    Dim XLT_STATUSEXCLUIDO As String       'Status Excluido
    Dim XLT_TITULO As String            'Título enviado para o relatório
    Dim XLO_COMANDO As New ADODB.Command
    Dim XLT_PCR As Integer
    Dim XLT_TITUREL As String
    
    Me.MousePointer = vbHourglass
    
    With XLO_COMANDO
      .CommandTimeout = 0
      .CommandText = "sp_FATRelResumoFaturamentoPcr"
      .CommandType = adCmdStoredProc
       Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
       
       'Cria automaticamente todos os parâmetros dentro do objeto Comando
       .Parameters.Refresh
    End With
    
    'Filtro Empresa
    XLO_COMANDO.Parameters(1).Value = PCodEmpresa
     
    'Filtro do Período
    XLO_COMANDO.Parameters(2).Value = Year(DtpAno.Value)
    XLT_FILTROPERIODO = "Ano: " & Year(DtpAno.Value)
    
    'Filtro Pcr
    If CboPcr.BoundText <> "" Then
        DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
        XLO_COMANDO.Parameters(3).Value = DatPcr.Recordset.Fields("cere_cd_EstrutSM").Value
        XLT_FILTROCENTROCUSTO = "Centro Resultado: " & Trim$(CboPcr.Text)
    Else
        XLO_COMANDO.Parameters(3).Value = ""
        XLT_FILTROCENTROCUSTO = "Centro Resultado: Geral"
    End If
    
    
    'Status
    If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value Then
        XLO_COMANDO.Parameters(4).Value = 1
        XLO_COMANDO.Parameters(5).Value = 1
        XLO_COMANDO.Parameters(6).Value = 1
        XLT_FILTROSTATUS = "Status: Geral"
        XLT_STATUS = "T" 'Todos
    Else
        XLO_COMANDO.Parameters(4).Value = ChkPrevisto.Value
        XLO_COMANDO.Parameters(5).Value = ChkCompromissado.Value
        XLO_COMANDO.Parameters(6).Value = ChkRealizado.Value
        
        If ChkPrevisto.Value = 1 Then
            If ChkCompromissado.Value = 1 Then  'Previsto e Compromissado
                XLT_FILTROSTATUS = "Status: Previsto e Compromissado"
                XLT_TITULO = "a Realizar"
            ElseIf ChkRealizado.Value = 1 Then  'Previsto e Realizado
                XLT_FILTROSTATUS = "Status: Previsto e Realizado"
                XLT_TITULO = "Previsto e Realizado"
            Else
                XLT_FILTROSTATUS = "Status: Previsto"
                XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkCompromissado.Value = 1 Then
            If ChkRealizado.Value = 1 Then   'Compromissado e Realizado
                XLT_FILTROSTATUS = "Status: Compromissado e Realizado"
                XLT_TITULO = "Compromissado e Realizado"
            Else
                XLT_FILTROSTATUS = "Status: Compromissado"
                XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkRealizado.Value = 1 Then
            XLT_FILTROSTATUS = "Status: Realizado"
            XLT_TITULO = "Realizados"
        End If
    End If
    
    If OptSintetico.Value = True Then
       XLO_COMANDO.Parameters(7).Value = "S"
       XLT_TITUREL = " Sintético"
    ElseIf OptAmbos.Value = True Then
       XLO_COMANDO.Parameters(7).Value = "M"
       XLT_TITUREL = " Analítico e Sintético"
    Else
       XLO_COMANDO.Parameters(7).Value = "A"
       XLT_TITUREL = " Analítico"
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
      FrmVisRelatorios.Caption = "Relatório - Resumo de Faturamento por Centro de Custo - Sintético e Analítico"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelResumoFaturamentoPcr.rpt")
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
      .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
      .GetItemByName("CodEmpresa").Text = PCodEmpresa
      .GetItemByName("FiltroCentroCusto").Text = Chr(34) + XLT_FILTROCENTROCUSTO + Chr(34)
      .GetItemByName("Status").Text = Chr(34) & XLT_FILTROSTATUS & Chr(34)
      .GetItemByName("TituRel").Text = Chr(34) & XLT_TITUREL & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault

End Sub

Private Sub cmdLimpaPcr_Click()
    CboPcr.BoundText = 0
    CboPcr.Text = ""
    MskPcr.PromptInclude = False
    MskPcr.Text = ""
    MskPcr.PromptInclude = True
End Sub


Private Sub Form_Load()
  
  subManutencaoJanelasAtivas "I", "FrmRelPagtoRealizar"
  subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
  DtpAno.Value = Format(Date)
  
  End Sub
  
Private Sub MskPcr_KeyPress(KeyAscii As Integer)
  If KeyAscii = 13 Then MskPcr_LostFocus
End Sub

Private Sub MskPcr_LostFocus()
    MskPcr.PromptInclude = False
    If MskPcr.Text <> "" Then
        MskPcr.Mask = pPCRmascara
        MskPcr.PromptInclude = True
        CboPcr.BoundText = Trim(MskPcr.Text)
        If CboPcr.Text = "" Then
            MsgBox "Não existe item do Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
            If MskPcr.Visible = True Then MskPcr.SetFocus
        End If
    End If
    MskPcr.PromptInclude = True
End Sub

Private Sub OptCentrodecusto_Click()
  'CboCliente.Enabled = False
  'LblNomeFantasia.Enabled = False
  'CmdLimparCliente.Enabled = False
  'CboPcr.Enabled = True
  'LblPcr.Enabled = True
  'cmdLimpaPcr.Enabled = True
  'MskPcr.Enabled = True
  
End Sub

Private Sub optCliente_Click()
  'CboCliente.Enabled = True
  'LblNomeFantasia.Enabled = True
  'CmdLimparCliente.Enabled = True
  'CboPcr.Enabled = False
  'LblPcr.Enabled = False
  'cmdLimpaPcr.Enabled = False
  'MskPcr.Enabled = False
End Sub

Private Sub OptAmbos_Click()
    
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico

    CboPcr.Enabled = True
    MskPcr.Enabled = True
    LblPcr.Enabled = True

End Sub

Private Sub OptAnalitico_Click()

    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
    
    CboPcr.Enabled = True
    MskPcr.Enabled = True
    LblPcr.Enabled = True
    
End Sub

Private Sub OptSintetico_Click()
    
    subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'S' ORDER BY cere_cd_estruturado", Estatico
    
    CboPcr.Enabled = True
    MskPcr.Enabled = True
    LblPcr.Enabled = True
    
End Sub
