VERSION 5.00
Begin VB.Form FrmRelRelacaoContratos 
   Caption         =   "Relação de Contratos"
   ClientHeight    =   1605
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6165
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1605
   ScaleWidth      =   6165
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   4920
      TabIndex        =   5
      Top             =   1080
      Width           =   1035
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir..."
      Height          =   375
      Left            =   3720
      TabIndex        =   4
      Top             =   1080
      Width           =   1035
   End
   Begin VB.Frame FraPeriodo 
      Caption         =   "Status dos Contratos"
      BeginProperty Font 
         Name            =   "Tahoma"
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
      Top             =   120
      Width           =   5895
      Begin VB.OptionButton optAmbos 
         Caption         =   "Ambos"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optInativos 
         Caption         =   "Inativos"
         Height          =   255
         Left            =   4560
         TabIndex        =   2
         Top             =   360
         Width           =   975
      End
      Begin VB.OptionButton optAtivos 
         Caption         =   "Ativos"
         Height          =   255
         Left            =   2280
         TabIndex        =   1
         Top             =   360
         Width           =   1455
      End
   End
End
Attribute VB_Name = "FrmRelRelacaoContratos"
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
    
        
    XLT_SQL = "SELECT " & _
        "ContratosFATS.cofa_tx_Contrato Contrato, " & _
        "ContratosFATS.cofa_tx_Proposta Proposta, " & _
        "ContratosFATS.cofa_tx_Descricao Servico, " & _
        "FornClientes.focl_tx_RazaoSocial AS Cliente, " & _
        "CentroResultados.cere_tx_Descricao CR, " & _
        "ContratosFATS.cofa_vl_ISS ISS, " & _
        "ContratosFATS.cofa_tx_LeiISSItem LeiISSItem, " & _
        "ContratosFATS.cofa_tx_LeiISSSubItem LeiISSSubItem " & _
    "FROM " & _
    "ContratosFATS " & _
    "INNER JOIN  FornClientes ON FornClientes.focl_cd_FornCli = ContratosFATS.focl_cd_forncli " & _
    "LEFT JOIN PlCCustoFornCli ON PlCCustoFornCli.focl_cd_FornCli =  FornClientes.focl_cd_FornCli AND  ContratosFATS.empr_cd_Empresa = PlCCustoFornCli.empr_cd_Empresa " & _
    "LEFT JOIN CentroResultados ON CentroResultados.cere_cd_Pcr = PlCCustoFornCli.cere_cd_Pcr "

    XGT_SELECAO = "ContratosFATS.empr_cd_empresa = " & CStr(PCodEmpresa)
    If (optAtivos.Value = True) Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ContratosFATS.cofa_dt_fim IS NULL"
        FiltroStatus = "Contratos Ativos"
    ElseIf (optInativos.Value = True) Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "NOT ContratosFATS.cofa_dt_fim IS NULL"
        FiltroStatus = "Contratos Inativos"
    End If
    
      'Abre o recordset e verifica se existem dados.
    Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & CStr(PCodEmpresa))
    Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XLT_SQL & " WHERE " & XGT_SELECAO & " ORDER BY ContratosFATS.cofa_dt_inicio")
    If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Screen.MousePointer = vbDefault
        Exit Sub
    End If
    
    FrmVisRelatorios.Caption = "Relação de Contratos"
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelListagemContratos.rpt")
    'Passa o recordset para o relatório
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
    End With
    
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    Screen.MousePointer = vbDefault
    
    Exit Sub
        
TrataErro:
    Screen.MousePointer = vbDefault

End Sub

