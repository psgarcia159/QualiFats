VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmRelNotasCanceladas 
   Caption         =   "Notas Canceladas"
   ClientHeight    =   4260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7365
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4260
   ScaleWidth      =   7365
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Status"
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
      TabIndex        =   17
      Top             =   2750
      Width           =   7095
      Begin VB.ComboBox CboTipoCancelamento 
         Height          =   315
         ItemData        =   "FrmRelNotasCanceladas.frx":0000
         Left            =   960
         List            =   "FrmRelNotasCanceladas.frx":0013
         TabIndex        =   18
         Top             =   340
         Width           =   5535
      End
      Begin Threed.SSCommand SSCommand1 
         Height          =   330
         Left            =   6600
         TabIndex        =   20
         Top             =   2.45745e5
         Width           =   330
         _Version        =   65536
         _ExtentX        =   582
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelNotasCanceladas.frx":007E
         Picture         =   "FrmRelNotasCanceladas.frx":04D0
      End
      Begin Threed.SSCommand CmdStatus 
         Height          =   330
         Left            =   6600
         TabIndex        =   21
         Top             =   340
         Width           =   330
         _Version        =   65536
         _ExtentX        =   582
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelNotasCanceladas.frx":05E2
         Picture         =   "FrmRelNotasCanceladas.frx":0A34
      End
      Begin VB.Label Label2 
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
         Height          =   255
         Left            =   360
         TabIndex        =   19
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   4920
      TabIndex        =   15
      Top             =   3750
      Width           =   1095
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "Cancelar"
      Height          =   375
      Left            =   6120
      TabIndex        =   14
      Top             =   3750
      Width           =   1095
   End
   Begin VB.Frame Frame2 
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
      TabIndex        =   10
      Top             =   1800
      Width           =   7095
      Begin MSDataListLib.DataCombo CboCliente 
         Bindings        =   "FrmRelNotasCanceladas.frx":0B46
         DataSource      =   "DatCliente"
         Height          =   315
         Left            =   960
         TabIndex        =   11
         Top             =   360
         Width           =   5550
         _ExtentX        =   9790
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
         Left            =   6600
         TabIndex        =   12
         Top             =   360
         Width           =   330
         _Version        =   65536
         _ExtentX        =   582
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelNotasCanceladas.frx":0B5F
         Picture         =   "FrmRelNotasCanceladas.frx":0FB1
      End
      Begin VB.Label LblFornecedor 
         Caption         =   "Nome:"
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
         Left            =   240
         TabIndex        =   13
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Período de Entrada"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   7095
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1680
         TabIndex        =   6
         Top             =   315
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   132907011
         CurrentDate     =   37687.732337963
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   4680
         TabIndex        =   7
         Top             =   315
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   132907011
         CurrentDate     =   37687.7326273148
      End
      Begin VB.Label LblFim 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   4200
         TabIndex        =   9
         Top             =   360
         Width           =   375
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   1050
         TabIndex        =   8
         Top             =   360
         Width           =   480
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Período de Emissão"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   7095
      Begin MSComCtl2.DTPicker dtpInicioEmissao 
         Height          =   315
         Left            =   1680
         TabIndex        =   1
         Top             =   300
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   132907011
         CurrentDate     =   37687.732337963
      End
      Begin MSComCtl2.DTPicker dtpFimEmissao 
         Height          =   315
         Left            =   4680
         TabIndex        =   2
         Top             =   300
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         CustomFormat    =   "dd/MM/yy"
         DateIsNull      =   -1  'True
         Format          =   132907011
         CurrentDate     =   37687.7326273148
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "Início:"
         Height          =   255
         Left            =   1050
         TabIndex        =   4
         Top             =   300
         Width           =   480
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         Height          =   255
         Left            =   4200
         TabIndex        =   3
         Top             =   300
         Width           =   375
      End
   End
   Begin MSAdodcLib.Adodc DatCliente 
      Height          =   330
      Left            =   720
      Top             =   3600
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin VB.Label Label1 
      Caption         =   "Nome:"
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
      Left            =   960
      TabIndex        =   16
      Top             =   3000
      Width           =   735
   End
End
Attribute VB_Name = "FrmRelNotasCanceladas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroPeriodo As String
  Dim FiltroCliente As String
  Dim FiltroStatus As String

  FrmRelNotasCanceladas.MousePointer = vbHourglass
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  'Período de entrada da nota
  If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & "" & _
                " AND ConsFINNotasFiscais.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Entrada: " & Format$(dtPInicio.Value, "dd/mm/yy") & " a " & Format$(dtPFim.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtPInicio.Value)) And (IsNull(dtPFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINNotasFiscais.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Entrada: A partir de " & Format$(dtPInicio.Value, "dd/mm/yy")
  ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINNotasFiscais.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Entrada: Até " & Format$(dtPFim.Value, "dd/mm/yy")
  ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) Then
    FiltroPeriodo = "Período Retenção: Geral"
  End If
  
  'Período de emissão da nota
  If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & "" & _
                " AND ConsFINNotasFiscais.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Emissão: " & Format$(dtpInicioEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf (Not IsNull(dtpInicioEmissao.Value)) And (IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINNotasFiscais.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Emissão: A partir de " & Format$(dtpInicioEmissao.Value, "dd/mm/yy")
  ElseIf (IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFINNotasFiscais.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd) & ""
    XGT_CONJUNCAO = " AND "
    FiltroPeriodo = "Período Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
  ElseIf IsNull(dtPInicio.Value) And IsNull(dtPFim.Value) Then
    FiltroPeriodo = "Período Emissão: Geral"
  End If
  
  'Filtro Status
  Select Case CboTipoCancelamento.ListIndex
    Case -1
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.Status IN ('X4','X5','X6','X7','X8')"
    Case 0
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.Status = 'X4'"
    Case 1
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.Status = 'X5'"
    Case 2
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.Status = 'X6'"
    Case 3
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.Status = 'X7'"
    Case 4
       XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFINNotasFiscais.Status = 'X8'"
  End Select
  
  If CboTipoCancelamento.ListIndex > -1 Then
    FiltroStatus = "Status: " & CboTipoCancelamento.Text
  Else
    FiltroStatus = "Status: Todos"
  End If

  'Filtro Cliente
  If CboCliente.Text <> "" Then
    XGT_CONJUNCAO = " AND "
    XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINNotasFiscais.focl_cd_FornCli = " & CboCliente.BoundText
    FiltroCliente = "Cliente: " & CboCliente.Text
  Else
    FiltroCliente = "Cliente: Geral"
  End If
  
  'Filtra a empresa Ativa
   XGT_CONJUNCAO = " AND "
   XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFINNotasFiscais.tido_tx_Sigla = 'NFFS' AND ConsFINNotasFiscais.nofi_tx_tipofatura <> '3' AND ConsFINNotasFiscais.empr_cd_empresa = " & CStr(PCodEmpresa)

  'Abre os recordsets e verifica se eles possuem dados
   Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
       

    'Ordenação
    If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_emissao"
    Else
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_entrada"
    End If
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT * FROM ConsFINNotasFiscais WHERE " & XGT_SELECAO)
    
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelNotasCanceladas.MousePointer = vbDefault
     Exit Sub
    End If
             
  'Carrega os relatórios
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelNotasCanceladas.rpt")
  
  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields
    
    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
    .GetItemByName("FiltroCliente").Text = Chr(34) & FiltroCliente & Chr(34)

  End With

  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  Me.MousePointer = vbDefault
            
End Sub

Private Sub CmdLimparCliente_Click()
     CboCliente.BoundText = 0
     CboCliente.Text = ""
End Sub

Private Sub CmdStatus_Click()
    CboTipoCancelamento.Text = ""
End Sub

Private Sub Form_Load()
    subConectarControleDados DatCliente, "SELECT * FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_fantasia ", Estatico
End Sub
