VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelFaturamentoCaixa 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Relatorio de Faturamento - Base Caixa"
   ClientHeight    =   6210
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8010
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6210
   ScaleWidth      =   8010
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame3 
      Height          =   615
      Left            =   2760
      TabIndex        =   29
      Top             =   5040
      Width           =   2535
      Begin VB.CheckBox ChkAgrupData 
         Caption         =   "Ordenar por Data de Recebimento"
         Height          =   375
         Left            =   120
         TabIndex        =   30
         Top             =   120
         Width           =   1935
      End
   End
   Begin VB.Frame Frame2 
      Height          =   615
      Left            =   2760
      TabIndex        =   27
      Top             =   4440
      Width           =   2535
      Begin VB.CheckBox ChkAgrupamento 
         Caption         =   "Agrupar por Estado"
         Height          =   375
         Left            =   120
         TabIndex        =   28
         Top             =   120
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      Height          =   1215
      Left            =   120
      TabIndex        =   23
      Top             =   4440
      Width           =   2535
      Begin VB.OptionButton optSintetico 
         Caption         =   "Sintético"
         Enabled         =   0   'False
         Height          =   255
         Left            =   1200
         TabIndex        =   26
         Top             =   720
         Width           =   1095
      End
      Begin VB.OptionButton optAnalitico 
         Caption         =   "Analítico"
         Enabled         =   0   'False
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   720
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.CheckBox chkTotalMes 
         Caption         =   "Exibir Total por mês"
         Height          =   375
         Left            =   360
         TabIndex        =   24
         Top             =   240
         Width           =   1815
      End
   End
   Begin VB.Frame FrmStatus 
      Caption         =   "Status:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      TabIndex        =   9
      Top             =   3680
      Width           =   7575
      Begin VB.CheckBox ChkRealizado 
         Caption         =   "Realizado"
         Height          =   255
         Left            =   5760
         TabIndex        =   12
         Top             =   240
         Width           =   1215
      End
      Begin VB.CheckBox ChkCompromissado 
         Caption         =   "Compromissado"
         Height          =   255
         Left            =   3120
         TabIndex        =   11
         Top             =   240
         Width           =   1575
      End
      Begin VB.CheckBox ChkPrevisto 
         Caption         =   "Previsto"
         Height          =   255
         Left            =   1200
         TabIndex        =   10
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   6820
      TabIndex        =   8
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   5640
      TabIndex        =   7
      Top             =   5760
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   375
      Left            =   2040
      Top             =   6240
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   "DatFornecedor"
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
   Begin VB.Frame FrmPeriodo 
      Caption         =   "Período:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   4575
      Begin MSComCtl2.DTPicker dtPFim 
         Height          =   315
         Left            =   2880
         TabIndex        =   1
         Top             =   240
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   102891521
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtPInicio 
         Height          =   315
         Left            =   840
         TabIndex        =   2
         Top             =   240
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   102891521
         CurrentDate     =   37459
      End
      Begin VB.Label LblDtFim 
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2520
         TabIndex        =   4
         Top             =   240
         Width           =   615
      End
      Begin VB.Label LblDtInicio 
         Caption         =   "Início:"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Width           =   615
      End
   End
   Begin MSDataListLib.DataCombo CboCliente 
      Bindings        =   "FrmRelFaturamentoCaixa.frx":0000
      DataSource      =   "DatFornecedor"
      Height          =   315
      Left            =   1560
      TabIndex        =   5
      Top             =   2760
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "focl_tx_RazaoSocial"
      BoundColumn     =   "focl_cd_forncli"
      Text            =   ""
   End
   Begin Threed.SSCommand CmdLimparCliente 
      Height          =   330
      Left            =   7200
      TabIndex        =   6
      Top             =   2760
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   582
      _StockProps     =   78
      MouseIcon       =   "FrmRelFaturamentoCaixa.frx":001C
      Picture         =   "FrmRelFaturamentoCaixa.frx":046E
   End
   Begin VB.Frame FrmRelFaturamento 
      Height          =   4455
      Left            =   120
      TabIndex        =   13
      Top             =   0
      Width           =   7815
      Begin VB.Frame fraEmpresa 
         Caption         =   "Empresas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1695
         Left            =   120
         TabIndex        =   36
         Top             =   780
         Width           =   7575
         Begin VB.ListBox lsbEmpresas 
            Height          =   960
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   38
            Top             =   550
            Width           =   7365
         End
         Begin VB.CheckBox ChkSelecionarEmpresas 
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   37
            Top             =   240
            Width           =   2415
         End
      End
      Begin VB.Frame FraFiltro 
         Caption         =   "Filtrar por:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   4800
         TabIndex        =   19
         Top             =   120
         Width           =   2895
         Begin VB.OptionButton optCliente 
            Caption         =   "Cliente"
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   240
            Width           =   795
         End
         Begin VB.OptionButton OptCentrodecusto 
            Caption         =   "Centro de Custo"
            Height          =   315
            Left            =   1080
            TabIndex        =   20
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.Frame FrmFornecedor 
         Height          =   1095
         Left            =   120
         TabIndex        =   14
         Top             =   2520
         Width           =   7575
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmRelFaturamentoCaixa.frx":0580
            Height          =   330
            Left            =   2160
            TabIndex        =   15
            Top             =   600
            Width           =   4725
            _ExtentX        =   8334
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
            Left            =   6960
            TabIndex        =   18
            Top             =   600
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelFaturamentoCaixa.frx":0595
            Picture         =   "FrmRelFaturamentoCaixa.frx":05B1
         End
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   1320
            TabIndex        =   22
            Top             =   600
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin VB.Label LblCliente 
            Caption         =   "Cliente:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   600
            TabIndex        =   17
            Top             =   240
            Width           =   735
         End
         Begin VB.Label LblPcr 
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
            Height          =   255
            Left            =   120
            TabIndex        =   16
            Top             =   600
            Width           =   1335
         End
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   330
      Left            =   120
      Top             =   6240
      Visible         =   0   'False
      Width           =   1875
      _ExtentX        =   3307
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
   Begin MSDataListLib.DataCombo CboIdentificador 
      Bindings        =   "FrmRelFaturamentoCaixa.frx":06C3
      Height          =   315
      Left            =   1320
      TabIndex        =   32
      Top             =   5760
      Width           =   3600
      _ExtentX        =   6350
      _ExtentY        =   556
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "iden_tx_descricao"
      BoundColumn     =   "iden_cd_Projeto"
      Text            =   ""
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdLimparIdentif 
      Height          =   315
      Left            =   5040
      TabIndex        =   33
      Top             =   5760
      Width           =   360
      _Version        =   65536
      _ExtentX        =   635
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelFaturamentoCaixa.frx":06E2
      Picture         =   "FrmRelFaturamentoCaixa.frx":0B34
   End
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   4560
      Top             =   6240
      Visible         =   0   'False
      Width           =   2415
      _ExtentX        =   4260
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
      Caption         =   ""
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
   Begin VB.Frame Frame4 
      Height          =   1215
      Left            =   5400
      TabIndex        =   34
      Top             =   4440
      Width           =   2535
      Begin VB.CheckBox ChkDestacarISS 
         Caption         =   "Destacar ISS"
         Height          =   375
         Left            =   120
         TabIndex        =   35
         Top             =   120
         Width           =   1575
      End
   End
   Begin VB.Label LblIdentificador2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Identificador:"
      DataField       =   "c"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   120
      TabIndex        =   31
      Top             =   5820
      Width           =   1185
   End
End
Attribute VB_Name = "FrmRelFaturamentoCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim XLT_FILTROEMPRESA As String

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
'    If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
'        MsgBox "Este item do Centro de Custo não é analítico, logo não pode ser atribuído a uma Nota.", vbCritical + vbOKOnly, "ATENÇÃO"
'        CboPcr.BoundText = MskPcr.Text
'        CboPcr.SetFocus
'        Exit Sub
'    End If
    If DatPcr.Recordset.Fields("cere_tx_tipo") = "A" Then
        MskPcr.Text = CboPcr.BoundText
    Else
        If MskPcr.Text <> "" Then
            MskPcr.Text = ""
        End If
    End If
  End If
  
End Sub
Private Sub ChcAgrupData_Click()
    If ChcAgrupData.Value = 1 Then
        ChkAgrupamento.Value = 0
    Else
        ChkAgrupamento.Value = 1
    End If
End Sub

Private Sub chkTotalMes_Click()
    If chkTotalMes.Value = 1 Then
        optAnalitico.Enabled = True
        optSintetico.Enabled = True
    Else
        optAnalitico.Enabled = False
        optSintetico.Enabled = False
    End If
    DestacarISS
End Sub

Private Sub CmdCancelar_Click()
Unload Me
End Sub

 Private Sub CmdImprimir_Click()
  Dim FiltroForn As String
  Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
  Dim XStatus As String
  Dim XStatus2 As String
  Dim FiltroPeriodo As String
  Dim FiltroPcr As String
  Dim FiltroIdentificador As String
  Dim AgruparMes As String
  Dim XLT_EMPRESASSELECIONADAS As String
  
  If chkTotalMes.Value = 1 Then
      AgruparMes = " 1"
  Else
    AgruparMes = "0"
  End If
  
  FrmRelFaturamento.MousePointer = vbHourglass
  XGT_CONJUNCAO = ""
  XGT_SELECAO = ""
'  XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamento.tido_tx_sigla = 'NFFS' "
    
 'Fornecedor
   If Trim$(CboCliente.Text) <> "" Then
     XGT_SELECAO = " focl_cd_forncli = " & CboCliente.BoundText
     XGT_CONJUNCAO = " AND "
     FiltroForn = "Fornecedor: " & Trim$(CboCliente.Text)
   Else
     FiltroForn = "Fornecedor: Geral"
   End If
   
  'Pcr
   If Trim$(CboPcr.Text) <> "" Then
     If DatPcr.Recordset.Fields("cere_tx_tipo") <> "A" Then
        XGT_SELECAO = "  cere_cd_Estruturado like '" & Trim$(CboPcr.BoundText) & "%'"
     Else
        XGT_SELECAO = "  cere_cd_Estruturado = '" & Trim$(MskPcr.Text) & "'"
     End If
     
     XGT_CONJUNCAO = " AND "
     FiltroPcr = "Centro de Custo: " & Trim$(CboPcr.Text)
   Else
     FiltroPcr = "Centro de Custo: Geral"
   End If
   
   
    If Trim$(CboIdentificador.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  iden_cd_projeto = '" & Trim$(CboIdentificador.BoundText) & "'"
        XGT_CONJUNCAO = " AND "
     
        FiltroIdentificador = "Identificador: " & Trim$(CboIdentificador.Text)
    Else
        FiltroIdentificador = "Identificador: Geral"
    End If
   
   
  
  'Período
   If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
      ' XGT_CONJUNCAO = " AND "
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
         "ConsFATRelatorios.dupl_dt_PagRec >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
         " AND ConsFATRelatorios.dupl_dt_PagRec <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            
       XGT_CONJUNCAO = " AND "
       FiltroPeriodo = "Período: " & Format$(dtPInicio.Value, "dd/mm/yy") & " a " & Format$(dtPFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
       'XGT_CONJUNCAO = " AND "
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
         "ConsFATRelatorios.dupl_dt_PagRec >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
       XGT_CONJUNCAO = " AND "
          FiltroPeriodo = "Período: A partir de " & Format$(dtPInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
      ' XGT_CONJUNCAO = " AND "
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
         "ConsFATRelatorios.dupl_dt_PagRec <= " & FunNuloData(dtPFim.Value, NomeSgbd)
       XGT_CONJUNCAO = " AND "
       FiltroPeriodo = "Período: Até " & Format$(dtPFim.Value, "dd/mm/yy")
    Else
       FiltroPeriodo = "Período: Geral"
    End If
  
    'Status
    If ChkPrevisto.Value = ChkCompromissado.Value And ChkPrevisto.Value = ChkRealizado.Value Then
        FiltroStatus = "Status: Geral"
        XStatus = "T" 'Todos
        '10/02/09 - Patrícia
        If Trim(XGT_SELECAO) <> "" Then
            XGT_CONJUNCAO = " AND "
        End If
        'garantir que notas canceladas não entrem nos relatórios
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFATRelatorios.dupl_tx_status = 'P' " & _
                " OR ConsFATRelatorios.dupl_tx_status = 'C' OR ConsFATRelatorios.dupl_tx_status = 'R')"
    Else
        If ChkPrevisto.Value = 1 Then
            If ChkCompromissado.Value = 1 Then  'Previsto e Compromissado
                XStatus = "P"
                XStatus2 = "C"
                FiltroStatus = "Status: Previsto e Compromissado"
'                XLT_TITULO = "a Realizar"
            ElseIf ChkRealizado.Value = 1 Then  'Previsto e Realizado
                XStatus = "P"
                XStatus2 = "R"
                FiltroStatus = "Status: Previsto e Realizado"
 '               XLT_TITULO = "Previsto e Realizado"
            Else
                XStatus = "P" 'Previsto
                FiltroStatus = "Status: Previsto"
  '              XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkCompromissado.Value = 1 Then
            If ChkRealizado.Value = 1 Then   'Compromissado e Realizado
                XStatus = "C"
                XStatus2 = "R"
                FiltroStatus = "Status: Compromissado e Realizado"
   '             XLT_TITULO = "Compromissado e Realizado"
            Else
                XStatus = "C" 'Compromissado
                FiltroStatus = "Status: Compromissado"
    '            XLT_TITULO = "a Realizar"
            End If
        ElseIf ChkRealizado.Value = 1 Then
            XStatus = "R" 'Realizado
            FiltroStatus = "Status: Realizado"
     '       XLT_TITULO = "Realizados"
        End If
        If XStatus2 <> "" Then 'Foi escolhido dois status
            If XGT_SELECAO <> "" Then
                XGT_CONJUNCAO = " AND "
            End If
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "(ConsFATRelatorios.dupl_tx_status = '" & XStatus & _
                "' OR ConsFATRelatorios.dupl_tx_status = '" & XStatus2 & "')"
        Else
            If XGT_SELECAO <> "" Then
                XGT_CONJUNCAO = " AND "
            End If
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATRelatorios.dupl_tx_status = '" & XStatus & "'"
        End If
    End If
            
  'Filtra a empresa Ativa
  '----------Alteração: 26/08/2016 - Filipe Roger----------
   XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
   XGT_CONJUNCAO = " AND "
   XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATRelatorios.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ") ORDER BY dupl_dt_pagrec"
  '--------------------------------------------------------
  'Abre os recordsets e verifica se eles possuem dados
   Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
      
    If chkTotalMes.Value = 1 And optSintetico.Value = True And ChkAgrupamento.Value = 1 Then
            Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT  focl_tx_estado, DATENAME(MM,nofi_dt_entrada) AS nofi_dt_entrada, " & _
                                                            " SUM(nofi_vl_valor) AS nofi_vl_valor  ,            " & _
                                                            " MONTH(nofi_dt_entrada) as MES                     " & _
                                                            " FROM ConsFATRelatorios                            " & _
                                                            " WHERE " & XGT_SELECAO & " GROUP BY focl_tx_estado, DATENAME(MM,nofi_dt_entrada), MONTH(nofi_dt_entrada)")
  
  
    ElseIf chkTotalMes.Value = 1 And optSintetico.Value = True Then
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT '' AS focl_tx_estado,  DATENAME(MM,nofi_dt_entrada) AS nofi_dt_entrada, " & _
                                                            " SUM(nofi_vl_valor) AS nofi_vl_valor  ,            " & _
                                                            " MONTH(nofi_dt_entrada) as MES                     " & _
                                                            " FROM ConsFATRelatorios                            " & _
                                                            " WHERE " & XGT_SELECAO & "GROUP BY DATENAME(MM,nofi_dt_entrada), MONTH(nofi_dt_entrada)")
    Else
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFATRelatorios WHERE " & XGT_SELECAO)
         XGT_SELECAO = XGT_SELECAO + " ORDER BY dupl_dt_PagRec"
    End If
  
   If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelFaturamento.MousePointer = vbDefault
     Exit Sub
  End If
             
  'Carrega os relatórios
  FrmVisRelatorios.Caption = "Faturamento - Caixa"
  
  If chkTotalMes.Value = 1 And optSintetico.Value = True Then
      Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCaixaEstadoSintetico.rpt")
  ElseIf ChkAgrupamento.Value = 0 Then
      If ChkAgrupData.Value = 1 Then
          Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCaixa_AgrupData.rpt")
      Else
        If ChkDestacarISS.Value = Checked Then
            'Destaca ISS restido
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCaixaISS.rpt")
        ElseIf chkTotalMes.Value = Checked Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCaixaMensal.rpt")
        Else
           Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCaixa.rpt")
        End If
      End If
  Else
        If ChkAgrupData.Value = 1 Then
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCaixaEstado_AgrupData.rpt")
        Else
            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCaixaEstado.rpt")
        End If
  End If
 
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
  
    .GetItemByName("AgruparMes").Text = Chr(34) & AgruparMes & Chr(34)
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    .GetItemByName("FiltroPcr").Text = Chr(34) & FiltroPcr & Chr(34)
    
    'ERRO AQUI - DANIEL COELHO
    '***********************
    ' .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
    '***********************
    '
    '----------Alteração: 26/08/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------
       
       
  End With

  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  Me.MousePointer = vbDefault
  FrmRelFaturamento.MousePointer = vbDefault
End Sub

Private Sub cmdLimpaPcr_Click()
  CboPcr.BoundText = 0
  CboPcr.Text = ""
  MskPcr.Text = ""
End Sub

Private Sub CmdLimpar_Click()
CboFornecedor.Text = ""
End Sub

Private Sub CmdLimparCliente_Click()
    CboCliente.Text = ""
End Sub

Private Sub CmdLimparIdentif_Click()
 CboIdentificador.Text = ""
End Sub

Private Sub Form_Load()

subManutencaoJanelasAtivas "I", "FrmRelFaturamento"
subConectarControleDadosNV DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_RazaoSocial", Estatico
subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico

'----------Alteração: 25/08/2016 - Filipe Roger----------
'subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
  CarregaListaEmpresas
  CarregaFiltros (PCodEmpresa)
'--------------------------------------------------------

CboCliente.Enabled = False
LblCliente.Enabled = False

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
  LblCliente.Enabled = False
  CmdLimparCliente.Enabled = False
  CboPcr.Enabled = True
  LblPcr.Enabled = True
  cmdLimpaPcr.Enabled = True
  MskPcr.Enabled = True
End Sub

Private Sub optCliente_Click()
  
  CboCliente.Enabled = True
  LblCliente.Enabled = True
  CmdLimparCliente.Enabled = True
  CboPcr.Enabled = False
  LblPcr.Enabled = False
  cmdLimpaPcr.Enabled = False
  MskPcr.Enabled = False

End Sub

Private Sub DestacarISS()
    If ChkAgrupamento.Value = Checked Or chkTotalMes.Value = Checked Or ChkAgrupData.Value = Checked Or optSintetico.Value = True Then
        ChkDestacarISS.Enabled = False
        ChkDestacarISS.Value = Unchecked
    Else
        ChkDestacarISS.Enabled = True
    End If
End Sub

Private Sub ChkAgrupamento_Click()
    DestacarISS
End Sub

Private Sub ChkAgrupData_Click()
    DestacarISS
End Sub

Private Sub optAnalitico_Click()
    DestacarISS
End Sub

Private Sub optSintetico_Click()
    DestacarISS
End Sub

Private Sub CarregaListaEmpresas()
    Dim XLO_EMPRESA As ADODB.Recordset
    Dim XLT_SQL As String
    Dim XLI_INDICEEMPRESAATUAL As Integer
    Dim XLI_I As Integer
    
    XLT_SQL = "SELECT Empresas.empr_cd_Empresa, empr_tx_Fantasia, empr_tx_RazaoSocial, empr_tx_CGC " & _
               "FROM Empresas INNER JOIN FuncionarioEmpresa ON FuncionarioEmpresa.empr_cd_empresa = Empresas.empr_cd_empresa " & _
               "WHERE FuncionarioEmpresa.func_cd_operador = " & func_cd_operador & " " & _
               "ORDER BY empr_tx_Fantasia "
  
    SubQOpenRecordset XLO_EMPRESA, XLT_SQL, Estatico
    
    If Not XLO_EMPRESA.EOF Then
       XLI_INDICEEMPRESAATUAL = 0
        XLO_EMPRESA.MoveFirst
        While Not XLO_EMPRESA.EOF
          
          'Adiciona a empresa à lista
          lsbEmpresas.AddItem (XLO_EMPRESA.Fields("empr_cd_Empresa").Value & " - " & XLO_EMPRESA.Fields("empr_tx_Fantasia").Value & " (" & XLO_EMPRESA.Fields("empr_tx_CGC").Value & ")")
          
          'Guarda o indice da empresa atual que foi adiciona na lista
          If XLO_EMPRESA.Fields("empr_cd_Empresa").Value = PCodEmpresa Then
              XLI_INDICEEMPRESAATUAL = XLI_I
          End If
        
          XLI_I = XLI_I + 1
          XLO_EMPRESA.MoveNext
          
        Wend
        
        'Seleciona a empresa atual na lista
        lsbEmpresas.Selected(XLI_INDICEEMPRESAATUAL) = True
        
    End If

  XLO_EMPRESA.Close
  Set XLO_EMPRESA = Nothing
  
End Sub

Public Function BuscaEmpresasSelecionadas() As String
    Dim XLT_CODEMPRESAS As String
    Dim XLI_I As Integer
    
    XLT_CODEMPRESAS = ""
    XLT_FILTROEMPRESA = ""

    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        If lsbEmpresas.Selected(XLI_I) Then
              XLT_CODEMPRESAS = XLT_CODEMPRESAS & RTrim(LTrim(Split(lsbEmpresas.List(XLI_I), "-")(0))) & ", "
              XLT_FILTROEMPRESA = XLT_FILTROEMPRESA & RTrim(Split(lsbEmpresas.List(XLI_I), "(")(0)) & ", "
        End If
            
    Next XLI_I
    
    If XLT_CODEMPRESAS = "" Then
        XLT_CODEMPRESAS = "0"
    Else
        XLT_CODEMPRESAS = Mid(XLT_CODEMPRESAS, 1, Len(XLT_CODEMPRESAS) - 2)
        XLT_FILTROEMPRESA = Mid(XLT_FILTROEMPRESA, 1, Len(XLT_FILTROEMPRESA) - 2)
    End If
    
    BuscaEmpresasSelecionadas = XLT_CODEMPRESAS

End Function

Private Sub lsbEmpresas_Click()

    CarregaFiltros (BuscaEmpresasSelecionadas)
    
End Sub

Private Sub CarregaFiltros(XLT_EMPRESAS As String)
     Dim XLI_I As Integer
     Dim XLI_COUNT As Integer
 
     For XLI_I = 0 To lsbEmpresas.ListCount - 1
         If lsbEmpresas.Selected(XLI_I) Then
            XLI_COUNT = XLI_COUNT + 1
         End If
     Next XLI_I
     
     If XLI_COUNT = 1 Then
        CboPcr.Enabled = True
        MskPcr.Enabled = True
        subConectarControleDadosNV DatPcr, "SELECT * FROM ConsGENCRcombo WHERE empr_cd_empresa = " & PCodEmpresa & " ORDER BY cere_cd_estruturado", Estatico
    Else
        CboPcr.Enabled = False
        MskPcr.Enabled = False
    End If
End Sub

Private Sub ChkSelecionarEmpresas_Click()
    
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I
    
    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
    End If
    
    CboPcr.Enabled = False
    MskPcr.Enabled = False
End Sub
