VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmRelStatusContratos 
   Caption         =   "Status dos Contratos"
   ClientHeight    =   1440
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9285
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1440
   ScaleWidth      =   9285
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   6960
      TabIndex        =   1
      Top             =   840
      Width           =   1035
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   8160
      TabIndex        =   2
      Top             =   840
      Width           =   1035
   End
   Begin MSDataListLib.DataCombo CboContrato 
      Bindings        =   "FrmRelStatusContratos.frx":0000
      Height          =   330
      Left            =   1200
      TabIndex        =   0
      Top             =   120
      Width           =   7965
      _ExtentX        =   14049
      _ExtentY        =   582
      _Version        =   393216
      MatchEntry      =   -1  'True
      Style           =   2
      ListField       =   "DESCRICAO"
      BoundColumn     =   "cofa_cd_Codigo"
      Text            =   "CboContrato"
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
   Begin MSAdodcLib.Adodc DatContrato 
      Height          =   330
      Left            =   240
      Top             =   1920
      Visible         =   0   'False
      Width           =   2895
      _ExtentX        =   5106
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
      Caption         =   "DatContrato"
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
   Begin VB.Label LblContrato 
      Alignment       =   1  'Right Justify
      Caption         =   "Contrato:"
      ForeColor       =   &H00000000&
      Height          =   180
      Left            =   120
      TabIndex        =   3
      Top             =   180
      Width           =   825
   End
End
Attribute VB_Name = "FrmRelStatusContratos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdCancelar_Click()
 Unload Me
End Sub

Private Sub CmdImprimir_Click()
     On Error GoTo TrataErro

    Screen.MousePointer = vbHourglass
    
    Dim FiltroStatus As String
    Dim XLT_SQL As String
    
    FiltroStatus = "Relação Geral"
    
            
    If (CboContrato.BoundText <> "") Then
        XLT_SQL = "SELECT * FROM ConsFatsStatusContratos WHERE Codigo = " & CboContrato.BoundText & " AND  Empresa = " & CStr(PCodEmpresa) & "  ORDER BY Inicio ASC"
    Else
        XLT_SQL = "SELECT * FROM ConsFatsStatusContratos WHERE Empresa = " & CStr(PCodEmpresa) & "  ORDER BY Inicio ASC"
    End If
    
    
      'Abre o recordset e verifica se existem dados.
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL)
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    FrmVisRelatorios.Caption = "Status dos Contratos"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelStatusContratos.rpt")
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
    End With
    
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    Screen.MousePointer = vbDefault
    
    Exit Sub
        
TrataErro:
    Screen.MousePointer = vbDefault
End Sub

Private Sub Form_Load()
    subConectarControleDadosNV DatContrato, "SELECT * FROM ConsFATContratosFats WHERE (cofa_dt_fimaditivos >= CAST(FLOOR(CAST(getDate() AS FLOAT)) AS DATETIME) or cofa_dt_fimaditivos is null) AND cofa_dt_inicio IS NOT NULL AND empr_cd_empresa = " & PCodEmpresa & " ORDER BY descricao ", Estatico
End Sub
