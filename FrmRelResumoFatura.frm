VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelResumoFaturaCliente 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatório Resumo Fatura por Cliente"
   ClientHeight    =   1965
   ClientLeft      =   1815
   ClientTop       =   2895
   ClientWidth     =   8235
   Icon            =   "FrmRelResumoFatura.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1965
   ScaleWidth      =   8235
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraPrincipal 
      Height          =   1515
      Left            =   120
      TabIndex        =   2
      Top             =   -60
      Width           =   8055
      Begin VB.Frame Frame1 
         Height          =   675
         Left            =   120
         TabIndex        =   7
         Top             =   720
         Width           =   7815
         Begin MSDataListLib.DataCombo CboCliente 
            Bindings        =   "FrmRelResumoFatura.frx":2AFA
            Height          =   315
            Left            =   1380
            TabIndex        =   8
            Top             =   180
            Width           =   5850
            _ExtentX        =   10319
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
            Left            =   7320
            TabIndex        =   9
            Top             =   180
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelResumoFatura.frx":2B13
            Picture         =   "FrmRelResumoFatura.frx":2B2F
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
            TabIndex        =   10
            Top             =   240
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
         Left            =   600
         TabIndex        =   11
         Top             =   120
         Width           =   1815
         Begin MSComCtl2.DTPicker DtpAno 
            Height          =   315
            Left            =   720
            TabIndex        =   12
            Top             =   180
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            _Version        =   393216
            MousePointer    =   1
            OLEDropMode     =   1
            CustomFormat    =   "yyyy"
            Format          =   57999363
            UpDown          =   -1  'True
            CurrentDate     =   37694.3814351852
         End
         Begin VB.Label Label1 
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
            Left            =   240
            TabIndex        =   13
            Top             =   240
            Width           =   375
         End
      End
      Begin Threed.SSFrame FraStatus 
         Height          =   555
         Left            =   2520
         TabIndex        =   3
         Top             =   120
         Width           =   5370
         _Version        =   65536
         _ExtentX        =   9472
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
            Left            =   840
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
            Left            =   2400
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
            Left            =   4200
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
      Left            =   7080
      TabIndex        =   1
      Top             =   1560
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   375
      Left            =   6000
      TabIndex        =   0
      Top             =   1560
      Width           =   1035
   End
End
Attribute VB_Name = "FrmRelResumoFaturaCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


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
    
    With XLO_COMANDO
      .CommandTimeout = 0
      
'      If optCliente.Value = True Then
       .CommandText = "sp_FATRelResumoFaturamentoCliente"
'      Else
'        .CommandText = "sp_FATRelResumoFaturamentoPcrAn"
'      End If
        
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
     
    'Filtro do Período
    XLO_COMANDO.Parameters(2).Value = Year(DtpAno.Value)
    XLT_FILTROPERIODO = "Ano: " & DtpAno.Value
    'Filtro Cliente ou Centro de Custo
'    If optCliente.Value = True Then
      'Se for por cliente
      If CboCliente.BoundText <> "" Then
        XLO_COMANDO.Parameters(3).Value = CboCliente.BoundText
        XLO_COMANDO.Parameters(4).Value = CboCliente.BoundText
        XLT_FILTROFORNCLI = "Cliente: " & Trim$(CboCliente.Text)
      Else
        XLO_COMANDO.Parameters(3).Value = 0
        XLO_COMANDO.Parameters(4).Value = 999999
        XLT_FILTROFORNCLI = "Cliente: Geral"
      End If
'    Else
'      If CboCliente.BoundText <> "" Then
'        XLO_COMANDO.Parameters(3).Value = CboPcr.BoundText
'        XLO_COMANDO.Parameters(4).Value = CboPcr.BoundText
'        XLT_FILTROCENTROCUSTO = "Centro de Custo: " + DatPcr.Recordset.Fields("cere_cd_estruturado") + _
'            " - " + DatPcr.Recordset.Fields("cere_tx_descricao")
'      Else
'        XLO_COMANDO.Parameters(3).Value = 0
'        XLO_COMANDO.Parameters(4).Value = 999999
'        XLT_FILTROCENTROCUSTO = "Centro de Custo: Geral"
'      End If
'    End If
    

    'Status
    If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value Then
        XLO_COMANDO.Parameters(5).Value = 1
        XLO_COMANDO.Parameters(6).Value = 1
        XLO_COMANDO.Parameters(7).Value = 1
        XLT_FILTROSTATUS = "Status: Geral"
        XLT_STATUS = "T" 'Todos
    Else
        XLO_COMANDO.Parameters(5).Value = ChkPrevisto.Value
        XLO_COMANDO.Parameters(6).Value = ChkCompromissado.Value
        XLO_COMANDO.Parameters(7).Value = ChkRealizado.Value
        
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
    
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = XLO_COMANDO.Execute
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Me.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)

    'Carrega os relatórios
'    If OptCentrodecusto.Value = True Then
'      FrmVisRelatorios.Caption = "Relatório - Resumo de Faturamento por Centro de Custo"
'      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelResumoFaturamentoPcr.rpt")
'    Else
      FrmVisRelatorios.Caption = "Relatório - Resumo de Faturamento por Cliente"
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelResumoFaturamentoCliente.rpt")
'    End If

    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO

    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
      .GetItemByName("FiltroPeriodo").Text = Chr(34) & XLT_FILTROPERIODO & Chr(34)
      .GetItemByName("CodEmpresa").Text = PCodEmpresa
      .GetItemByName("FiltroCliente").Text = Chr(34) + XLT_FILTROFORNCLI + Chr(34)
      .GetItemByName("Status").Text = Chr(34) & XLT_FILTROSTATUS & Chr(34)
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault

End Sub



Private Sub CmdLimparCliente_Click()
  CboCliente.Text = ""
  CboCliente.BoundText = ""
End Sub

Private Sub Form_Load()
  
   subManutencaoJanelasAtivas "I", "FrmRelPagtoRealizar"
  ' subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " and cere_tx_tipo = 'A' ORDER BY cere_cd_estruturado", Estatico
   subConectarControleDadosNV DatCliente, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
   DtpAno.Value = Format(Date)
 
  End Sub
  




Private Sub OptCentrodecusto_Click()
  CboCliente.Enabled = False
  LblNomeFantasia.Enabled = False
  CmdLimparCliente.Enabled = False
  
End Sub

Private Sub optCliente_Click()
  CboCliente.Enabled = True
  LblNomeFantasia.Enabled = True
  CmdLimparCliente.Enabled = True
'  CboPcr.Enabled = False
'  LblPcr.Enabled = False
'  cmdLimpaPcr.Enabled = False
'  MskPcr.Enabled = False
End Sub
