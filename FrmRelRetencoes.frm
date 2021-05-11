VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelRetencoes 
   Caption         =   "Retenções"
   ClientHeight    =   2565
   ClientLeft      =   3255
   ClientTop       =   2265
   ClientWidth     =   6135
   Icon            =   "FrmRelRetencoes.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2565
   ScaleWidth      =   6135
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período de Retenção"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   660
      Left            =   1012
      TabIndex        =   9
      Top             =   675
      Width           =   4110
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   645
         TabIndex        =   12
         Top             =   255
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   24641537
         CurrentDate     =   37459
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   2580
         TabIndex        =   13
         Top             =   240
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         DateIsNull      =   -1  'True
         Format          =   24641537
         CurrentDate     =   37459
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   300
         Width           =   480
      End
      Begin VB.Label LblFim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   2205
         TabIndex        =   10
         Top             =   300
         Width           =   375
      End
   End
   Begin VB.Frame FraTipoMovimentacao 
      Caption         =   "Tipo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   1905
      TabIndex        =   0
      Top             =   60
      Width           =   2325
      Begin VB.OptionButton OptEntrada 
         Caption         =   "A Receber"
         Height          =   200
         Left            =   135
         TabIndex        =   1
         Top             =   270
         Width           =   1200
      End
      Begin VB.OptionButton OptSaida 
         Caption         =   "A Pagar"
         Height          =   200
         Left            =   1305
         TabIndex        =   2
         Top             =   270
         Value           =   -1  'True
         Width           =   870
      End
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   360
      Left            =   4140
      TabIndex        =   4
      Top             =   2175
      Width           =   960
      _Version        =   65536
      _ExtentX        =   1693
      _ExtentY        =   635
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
      Height          =   360
      Left            =   5160
      TabIndex        =   5
      Top             =   2175
      Width           =   960
      _Version        =   65536
      _ExtentX        =   1693
      _ExtentY        =   635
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
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   375
      Top             =   2235
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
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
   Begin MSDataListLib.DataCombo CboFornecedor 
      Bindings        =   "FrmRelRetencoes.frx":0442
      Height          =   315
      Left            =   1125
      TabIndex        =   3
      Top             =   1770
      Width           =   4665
      _ExtentX        =   8229
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "focl_tx_fantasia"
      BoundColumn     =   "focl_cd_forncli"
      Text            =   "CboFornecedor"
   End
   Begin MSAdodcLib.Adodc DatRetencao 
      Height          =   330
      Left            =   390
      Top             =   2100
      Visible         =   0   'False
      Width           =   2565
      _ExtentX        =   4524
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
      Caption         =   "DatRetencao"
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
   Begin MSDataListLib.DataCombo CboRetencao 
      Bindings        =   "FrmRelRetencoes.frx":045E
      Height          =   315
      Left            =   1125
      TabIndex        =   7
      Top             =   1395
      Width           =   2325
      _ExtentX        =   4101
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "desc_tx_Descricao"
      BoundColumn     =   "desc_cd_Desconto"
      Text            =   "CboRetencao"
   End
   Begin Threed.SSCommand CmdLimparRetencao 
      Height          =   315
      Left            =   3465
      TabIndex        =   14
      Top             =   1395
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelRetencoes.frx":0478
      Picture         =   "FrmRelRetencoes.frx":08CA
   End
   Begin Threed.SSCommand CmdLimparForn 
      Height          =   315
      Left            =   5805
      TabIndex        =   15
      Top             =   1770
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelRetencoes.frx":09DC
      Picture         =   "FrmRelRetencoes.frx":0E2E
   End
   Begin MSMask.MaskEdBox MskNumdocumento 
      Height          =   315
      Left            =   4995
      TabIndex        =   16
      Top             =   1395
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   10
      PromptChar      =   " "
   End
   Begin VB.Label LblDarf 
      Alignment       =   1  'Right Justify
      Caption         =   "Documento:"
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
      Left            =   3690
      TabIndex        =   17
      Top             =   1440
      Width           =   1260
   End
   Begin VB.Label LblTipo 
      Alignment       =   1  'Right Justify
      Caption         =   "Desconto:"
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
      Left            =   105
      TabIndex        =   8
      Top             =   1440
      Width           =   990
   End
   Begin VB.Label LblNomeFantasia 
      Alignment       =   1  'Right Justify
      Caption         =   "Fornecedor:"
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
      Left            =   -15
      TabIndex        =   6
      Top             =   1815
      Width           =   1110
   End
End
Attribute VB_Name = "FrmRelRetencoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
    Dim XTipo As String
    Dim FiltroPeriodo As String
    Dim FiltroFornCli As String
    Dim FiltroEspecie As String
    Dim FiltroDarf As String
 
    FrmRelRetencoes.MousePointer = vbHourglass
    XGT_SELECAO = ""
    XGT_CONJUNCAO = ""
    
    'Período
    If (Not IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINRelRetencoes.dtentrada >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'" & _
                    " AND ConsFINRelRetencoes.dtentrada <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: " & Format$(dtpInicio.Value, "dd/mm/yy") & " a " & Format$(dtpFim.Value, "dd/mm/yy")
    ElseIf (Not IsNull(dtpInicio.Value)) And (IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                    "ConsFINRelRetencoes.dtentrada >= '" & Format(dtpInicio.Value, "mm/dd/yyyy") & "'"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: A partir de " & Format$(dtpInicio.Value, "dd/mm/yy")
    ElseIf (IsNull(dtpInicio.Value)) And (Not IsNull(dtpFim.Value)) Then
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                    "ConsFINRelRetencoes.dtentrada <= '" & Format(dtpFim.Value, "mm/dd/yyyy") & "'"
        XGT_CONJUNCAO = " AND "
        FiltroPeriodo = "Período: Até " & Format$(dtpFim.Value, "dd/mm/yy")
    Else
        FiltroPeriodo = "Período: Geral"
    End If
                
    'Tipo
    If OptSaida.Value = True Then
        XTipo = "S" 'Saida
    Else
        XTipo = "E" 'Entrada
    End If
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + " (ConsFINRelRetencoes.nofi_tx_tipomov) LIKE '" & XTipo & "' "
    XGT_CONJUNCAO = " AND "
    
    'Fornecedor
    If Trim$(CboFornecedor.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRetencoes.focl_cd_forncli = '" & CboFornecedor.BoundText & "'"
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: " & Trim$(CboFornecedor.Text)
        Else
            FiltroFornCli = "Cliente: " & Trim$(CboFornecedor.Text)
        End If
        XGT_CONJUNCAO = " AND "
    Else
        If DatFornecedor.Recordset.Fields("focl_tx_classe") = "F" Then
            FiltroFornCli = "Fornecedor: Geral"
        Else
            FiltroFornCli = "Cliente: Geral"
        End If
    End If
            
    'Espécie
    If Trim$(CboRetencao.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRetencoes.desc_cd_desconto = '" & CboRetencao.BoundText & "'"
        XGT_CONJUNCAO = " AND "
        If DatRetencao.Recordset.Fields("desc_tx_classe") = "D" Then
            FiltroEspecie = "Desconto: " & Trim$(CboRetencao.Text)
        Else
            FiltroEspecie = "Imposto: " & Trim$(CboRetencao.Text)
        End If
    Else
        If DatRetencao.Recordset.Fields("desc_tx_classe") = "D" Then
            FiltroEspecie = "Desconto: Geral"
        Else
            FiltroEspecie = "Imposto: Geral"
        End If
    End If

    If Trim$(MskNumdocumento.Text) <> "" Then
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINRelRetencoes.deen_nr_DarfDam = '" & Right(MskNumdocumento.Text, 7) & "'"
        XGT_CONJUNCAO = " AND "
        FiltroDarf = "Documento: " & Trim$(MskNumdocumento.Text)
    Else
        FiltroDarf = "Documento: Geral"
    End If
            
    'Abre os recordsets e verifica se eles possuem dados
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINRelRetencoes WHERE " & XGT_SELECAO)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelFluxoCaixa.MousePointer = vbDefault
        Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
  
    'Carrega o relatório
    If OptSaida.Value = True Then
        FrmVisRelatorios.Caption = "Retenções (Contas a Pagar)"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRetencoesCPagar.rpt")
    Else
        FrmVisRelatorios.Caption = "Retenções (Contas a Receber)"
        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelRetencoesCReceber.rpt")
    End If
  
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
                
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroPeriodo").Text = Chr(34) + FiltroPeriodo + Chr(34)
        .GetItemByName("FiltroFornecedor").Text = Chr(34) + FiltroFornCli + Chr(34)
        .GetItemByName("FiltroEspecie").Text = Chr(34) + FiltroEspecie + Chr(34)
        .GetItemByName("CodEmpresa").Text = Chr(34) + CStr(PCodEmpresa) + Chr(34)
        If OptSaida.Value = True Then
            .GetItemByName("FiltroDarf").Text = Chr(34) + FiltroDarf + Chr(34)
        End If
    End With
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    FrmRelRetencoes.MousePointer = vbDefault
End Sub

Private Sub CmdLimparForn_Click()
    CboFornecedor.Text = ""
End Sub


Private Sub CmdLimparRetencao_Click()
    CboRetencao.Text = ""
End Sub


Private Sub Form_Activate()
     Set Formulario = FrmRelRetencoes
End Sub

Private Sub Form_Load()
    subManutencaoJanelasAtivas "I", "FrmRelRetencoes"
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'D' ORDER BY desc_tx_Descricao ", Estatico
    'subConectarControleDados DatRetencao, "SELECT * FROM DescontosNF ORDER BY deen_nr_DarfDam ", Estatico
End Sub

Private Sub OptEntrada_Click()
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
    subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'I' ORDER BY desc_tx_Descricao ", Estatico
    LblNomeFantasia.Caption = "Cliente: "
    LblTipo.Caption = "Imposto: "
    CboFornecedor.Text = ""
    CboRetencao.Text = ""
    LblDarf.Enabled = False
    MskNumdocumento.Enabled = False
    MskNumdocumento.Text = ""
    'CboRetencao.Enabled = False
End Sub

Private Sub OptSaida_Click()
    subConectarControleDados DatFornecedor, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'F' ORDER BY focl_tx_fantasia ", Estatico
    subConectarControleDados DatRetencao, "SELECT * FROM DescontosImpostos WHERE desc_tx_classe = 'D' ORDER BY desc_tx_Descricao ", Estatico
    LblNomeFantasia.Caption = "Fornecedor: "
    LblTipo.Caption = "Desconto: "
    CboFornecedor.Text = ""
    CboRetencao.Enabled = True
    LblDarf.Enabled = True
    MskNumdocumento.Enabled = True
End Sub
