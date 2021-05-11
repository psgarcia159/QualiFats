VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBoletimMedicao 
   Caption         =   "Relatório de Boletim de Medição"
   ClientHeight    =   2760
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7365
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   7365
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6000
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   4680
      TabIndex        =   6
      Top             =   2280
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc DatDiretor 
      Height          =   375
      Left            =   2760
      Top             =   2300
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
      Caption         =   "Adodc1"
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
   Begin MSAdodcLib.Adodc DatGerente 
      Height          =   375
      Left            =   1320
      Top             =   2300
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
      Caption         =   "Adodc1"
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
   Begin MSAdodcLib.Adodc DatContrato 
      Height          =   375
      Left            =   0
      Top             =   2300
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
      Caption         =   "Adodc1"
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
   Begin MSDataListLib.DataCombo CboGerente 
      Bindings        =   "FrmRelBoletimMedicao.frx":0000
      Height          =   315
      Left            =   960
      TabIndex        =   2
      Top             =   720
      Width           =   5925
      _ExtentX        =   10451
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "func_tx_nome"
      BoundColumn     =   "func_cd_Operador"
      Text            =   ""
   End
   Begin MSDataListLib.DataCombo CboContrato 
      Bindings        =   "FrmRelBoletimMedicao.frx":0019
      Height          =   330
      Left            =   960
      TabIndex        =   0
      Top             =   250
      Width           =   5925
      _ExtentX        =   10451
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "DESCRICAO"
      BoundColumn     =   "cofa_cd_Codigo"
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
   Begin Threed.SSCommand CmdLimparContrato 
      Height          =   315
      Left            =   6960
      TabIndex        =   9
      Top             =   240
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelBoletimMedicao.frx":0033
      Picture         =   "FrmRelBoletimMedicao.frx":004F
   End
   Begin Threed.SSCommand CmdLimparGerente 
      Height          =   315
      Left            =   6960
      TabIndex        =   10
      Top             =   720
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelBoletimMedicao.frx":0161
      Picture         =   "FrmRelBoletimMedicao.frx":017D
   End
   Begin MSDataListLib.DataCombo CboDiretor 
      Bindings        =   "FrmRelBoletimMedicao.frx":028F
      Height          =   315
      Left            =   960
      TabIndex        =   3
      Top             =   1200
      Width           =   5925
      _ExtentX        =   10451
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "func_tx_nome"
      BoundColumn     =   "func_cd_Operador"
      Text            =   ""
   End
   Begin Threed.SSCommand SSCommand1 
      Height          =   315
      Left            =   6960
      TabIndex        =   11
      Top             =   1200
      Width           =   315
      _Version        =   65536
      _ExtentX        =   556
      _ExtentY        =   556
      _StockProps     =   78
      MouseIcon       =   "FrmRelBoletimMedicao.frx":02A8
      Picture         =   "FrmRelBoletimMedicao.frx":02C4
   End
   Begin MSComCtl2.DTPicker dtpEmissao 
      Height          =   315
      Left            =   960
      TabIndex        =   4
      Top             =   1680
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      CheckBox        =   -1  'True
      DateIsNull      =   -1  'True
      Format          =   36634625
      CurrentDate     =   37459
   End
   Begin MSComCtl2.DTPicker dtpCompetencia 
      Height          =   315
      Left            =   3900
      TabIndex        =   5
      Top             =   1680
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      CheckBox        =   -1  'True
      CustomFormat    =   "MM/yyyy"
      DateIsNull      =   -1  'True
      Format          =   36634627
      CurrentDate     =   37459
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Competência:"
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
      Height          =   180
      Left            =   2450
      TabIndex        =   14
      Top             =   1680
      Width           =   1305
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Emissão:"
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
      Height          =   180
      Left            =   0
      TabIndex        =   13
      Top             =   1680
      Width           =   825
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Diretor:"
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
      Height          =   180
      Left            =   0
      TabIndex        =   12
      Top             =   1200
      Width           =   825
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Gerente:"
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
      Height          =   180
      Left            =   0
      TabIndex        =   8
      Top             =   720
      Width           =   825
   End
   Begin VB.Label LblContrato 
      Alignment       =   1  'Right Justify
      Caption         =   "Contrato:"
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
      Height          =   180
      Left            =   0
      TabIndex        =   1
      Top             =   250
      Width           =   825
   End
End
Attribute VB_Name = "FrmRelBoletimMedicao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CmdCancelar_Click()
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Set XGR_RELATORIO = Nothing
    Dim XLO_COMANDO As New ADODB.Command
          
    With XLO_COMANDO
        .CommandText = "sp_SelBoletimMedicao"
        .CommandType = adCmdStoredProc
        Set XLO_COMANDO.ActiveConnection = ConexaoRelatorio
        'Cria automaticamente todos os parâmetros dentro do objeto Comando
        .Parameters.Refresh
    End With
    
    XLO_COMANDO.Parameters(1).Value = PCodEmpresa
     
    If CboContrato.BoundText <> "" Then
        XLO_COMANDO.Parameters(2).Value = CboContrato.BoundText
    End If
    If CboGerente.BoundText <> "" Then
        XLO_COMANDO.Parameters(3).Value = CboGerente.BoundText
    End If
    If CboDiretor.BoundText <> "" Then
        XLO_COMANDO.Parameters(4).Value = CboDiretor.BoundText
    End If
    If DtpEmissao.Value Then
        XLO_COMANDO.Parameters(5).Value = Format(DtpEmissao.Value, "dd/mm/yyyy")
    End If
    If dtpCompetencia.Value Then
        XLO_COMANDO.Parameters(6).Value = Format(dtpCompetencia.Value, "mm/yyyy")
    End If
    
    'Abre o recordset
    Set XGO_RSRELATORIO = XLO_COMANDO.Execute
    If XGO_RSRELATORIO.EOF Then
      MsgBox "Não existem lançamentos para o período escolhido", vbInformation, _
        "Relatório sem dados"
      Exit Sub
    End If
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
    'Carrega o relatório
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelBoletimMedicao.rpt")
    FrmVisRelatorios.Caption = FrmRelBoletimMedicao.Caption
    
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO
    
    With XGR_RELATORIO.FormulaFields
      If (DtpEmissao.Value) Then
          .GetItemByName("Emissao").Text = Chr(34) & "EMISSÃO: " & DtpEmissao.Value & Chr(34)
      End If
      If (dtpCompetencia.Value) Then
          .GetItemByName("Competencia").Text = Chr(34) & "COMPETÊNCIA: " & Month(dtpCompetencia.Value) & "/" & Year(dtpCompetencia.Value) & Chr(34)
      End If
    End With
    
    With FrmVisRelatorios
        .SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
        FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    End With
    
    
End Sub

Private Sub CmdLimparContrato_Click()
    CboContrato.Text = ""
    CboContrato.BoundText = ""
End Sub

Private Sub CmdLimparGerente_Click()
    CboGerente.Text = ""
    CboGerente.BoundText = ""
End Sub


Private Sub Form_Load()
    
    subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE (cofa_dt_fimaditivos >= CAST(FLOOR(CAST(getDate() AS FLOAT)) AS DATETIME) or cofa_dt_fimaditivos is null) AND cofa_dt_inicio IS NOT NULL AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
    
    subConectarControleDadosNV DatGerente, "SELECT DISTINCT Funcionarios.func_cd_Operador, Funcionarios.func_tx_Nome FROM ContratosFATS " & _
                                            "INNER JOIN Funcionarios ON Funcionarios.func_cd_Operador = ContratosFATS.func_cd_operador " & _
                                            "WHERE ContratosFATS.empr_cd_empresa = " & PCodEmpresa & " ORDER BY Funcionarios.func_tx_Nome", Estatico
    
    subConectarControleDadosNV DatDiretor, "SELECT DISTINCT Funcionarios.func_cd_Operador, Funcionarios.func_tx_Nome FROM ContratosFATS " & _
                                            "INNER JOIN Funcionarios ON Funcionarios.func_cd_Operador = ContratosFATS.cofa_cd_diretorResponsavel " & _
                                            "WHERE ContratosFATS.empr_cd_empresa = " & PCodEmpresa & " ORDER BY Funcionarios.func_tx_Nome", Estatico
                                            
    DtpEmissao.Value = Format(Now, "dd/mm/yyyy")
    dtpCompetencia.Value = Month(Now) & "/" & Format(Date, "YYYY")
    
End Sub
