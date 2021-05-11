VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelInformeRendimentos 
   Caption         =   "Informe de Rendimentos"
   ClientHeight    =   3765
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6765
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3765
   ScaleWidth      =   6765
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   4320
      TabIndex        =   7
      Top             =   3200
      Width           =   1095
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   5520
      TabIndex        =   6
      Top             =   3200
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Período"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   120
      TabIndex        =   5
      Top             =   240
      Width           =   6495
      Begin MSComCtl2.DTPicker dtpAno 
         Height          =   315
         Left            =   795
         TabIndex        =   8
         Top             =   360
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   556
         _Version        =   393216
         CustomFormat    =   "yyyy"
         Format          =   33357827
         CurrentDate     =   38393.4142476852
      End
      Begin VB.Label Label1 
         Caption         =   "Ano:"
         Height          =   255
         Left            =   360
         TabIndex        =   9
         Top             =   360
         Width           =   375
      End
   End
   Begin VB.Frame FrmFornecedor 
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   6495
      Begin MSMask.MaskEdBox TxtCnpj 
         Height          =   315
         Left            =   795
         TabIndex        =   10
         Top             =   360
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   18
         Mask            =   "##.###.###/####-##"
         PromptChar      =   "_"
      End
      Begin VB.Label LblCNPJ 
         Caption         =   "CNPJ:"
         Height          =   210
         Left            =   240
         TabIndex        =   11
         Top             =   420
         Width           =   525
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Filial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   120
      TabIndex        =   0
      Top             =   2150
      Width           =   6495
      Begin MSDataListLib.DataCombo CboFilial 
         Bindings        =   "FrmRelInformeRendimentos.frx":0000
         DataSource      =   "DatFilial"
         Height          =   315
         Left            =   795
         TabIndex        =   1
         Top             =   360
         Width           =   5070
         _ExtentX        =   8943
         _ExtentY        =   556
         _Version        =   393216
         MatchEntry      =   -1  'True
         Style           =   2
         ListField       =   "fili_tx_descricao"
         BoundColumn     =   "fili_cd_filial"
         Text            =   ""
      End
      Begin Threed.SSCommand CmdLimparFilial 
         Height          =   330
         Left            =   5980
         TabIndex        =   2
         Top             =   360
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelInformeRendimentos.frx":0018
         Picture         =   "FrmRelInformeRendimentos.frx":046A
      End
      Begin VB.Label Label2 
         Caption         =   "Nome:"
         Height          =   210
         Left            =   240
         TabIndex        =   3
         Top             =   350
         Width           =   525
      End
   End
   Begin MSAdodcLib.Adodc DatFilial 
      Height          =   375
      Left            =   2520
      Top             =   3120
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   661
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
      Caption         =   "Adodc2"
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
Attribute VB_Name = "FrmRelInformeRendimentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroCR As String
    Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
    Dim FiltroPeriodo As String
    Dim FiltroCNPJ As String
    Dim XLT_STATUS As String
    Dim FiltroCliente As String
      
    FrmRelExtratoIssFilial.MousePointer = vbHourglass
    XGT_CONJUNCAO = ""
    XGT_SELECAO = ""
    XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamento.tido_tx_sigla = 'NFFS' "

    'Período
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
     "ConsFATSFaturamento.dupl_dt_PagRec >= '01/01/" & Year(dtpAno.Value) & "'" & _
     " AND ConsFATSFaturamento.dupl_dt_PagRec <= '12/31/" & Year(dtpAno.Value) & "'"
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Pagto.: 01/" & Year(dtpAno.Value) & " a 12/" & Year(dtpAno.Value)
  
    'Status
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.nofi_tx_status = 'R'"
    FiltroStatus = "Status: Realizado"
    
    'CNPJ
    If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) > 0 Then
        
        XGT_CONJUNCAO = " AND "
        
        If Len(Trim(Replace(Replace(Replace(Replace(TxtCnpj.Text, ".", ""), "/", ""), "-", ""), "_", ""))) = 14 Then
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.focl_tx_CgcCpf like '%" & TxtCnpj.Text & "%'"
             FiltroCNPJ = "CNPJ: " & TxtCnpj.Text
        Else
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.focl_tx_CgcCpf like '%" & Mid(TxtCnpj.Text, 1, InStr(1, TxtCnpj.Text, "_") - 1) & "%'"
             FiltroCNPJ = "CNPJ: " & Mid(TxtCnpj.Text, 1, InStr(1, TxtCnpj.Text, "_") - 1) & "..."
        End If
    Else
        XLT_FILTROCNPJ = "CNPJ: Geral"
    End If

    If Trim$(CboFilial.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  fili_cd_filial = '" & Trim$(CboFilial.BoundText) & "'"
    End If
    
    'Filtra a empresa Ativa
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATSFaturamento.empr_cd_empresa = " & CStr(PCodEmpresa)

    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")


    'Ordenação
    XGT_SELECAO = XGT_SELECAO + " ORDER BY dupl_dt_PagRec, nofi_nr_documento, focl_tx_CgcCpf"
    
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT DISTINCT focl_tx_RazaoSocial, focl_tx_CgcCpf, nofi_nr_documento, nofi_tx_historico, nofi_tx_status, nofi_vl_valor, focl_cd_FornCli, nofi_nr_fatura, tido_tx_Sigla, " & _
      "nofi_dt_entrada, dupl_dt_PagRec, Mes, MesAno, Ano, deen_vl_valor, focl_tx_Classe, empr_cd_Empresa, focl_tx_Estado, iden_cd_Projeto, nofi_cd_notafiscal, PercISSDevido, iden_tx_descricao, " & _
      "ValorISSDevido, PercISSRetido, ValorISSRetido, PercINSSRetido, ValorINSSRetido, cere_cd_Pcr, cere_cd_Estruturado, cere_tx_Descricao, fili_cd_filial, fili_tx_descricao, cofa_cd_Codigo, cofa_tx_Contrato, cofa_tx_Descricao, LeiISS, " & _
      "ValorPIS, ValorCOFINS, ValorCSLL, ValorIRRF" & _
      " FROM ConsFATSFaturamento WHERE " & XGT_SELECAO)

    If XGO_RSRELATORIO.EOF Then
          MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
          FrmRelFaturamento.MousePointer = vbDefault
       Exit Sub
    End If

    'Carrega os relatórios
    FrmVisRelatorios.Caption = "Informe de Rendimentos - PIS/COFINS/CSLL/IRRF"


    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelInformeRendimentos.rpt")


    'Passa o recordset para o relatório

    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1

    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields

      .GetItemByName("CodEmpresa").Text = PCodEmpresa
      .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
      .GetItemByName("FiltroCNPJ").Text = Chr(34) + FiltroCNPJ + Chr(34)
      .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
      
    If CboFilial.Text <> "" Then
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: " & CboFilial.Text & Chr(34)
    Else
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: Geral" & Chr(34)
    End If


    End With

    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    Me.MousePointer = vbDefault
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.Text = ""
    CboFilial.BoundText = ""
End Sub

Private Sub Form_Load()
    'subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY funcionarios.fili_tx_descricao", Estatico
    subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY fili_tx_descricao", Estatico
    
    dtpAno.Value = Now
End Sub
