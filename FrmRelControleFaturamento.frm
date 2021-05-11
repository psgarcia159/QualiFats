VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelControleFaturamento 
   Caption         =   "Controle de Faturamento"
   ClientHeight    =   9375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8175
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9375
   ScaleWidth      =   8175
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrmRelFaturamento 
      Height          =   8655
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   7935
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
         Height          =   1700
         Left            =   240
         TabIndex        =   16
         Top             =   1080
         Width           =   7455
         Begin VB.ListBox lsbEmpresas 
            Height          =   960
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   18
            Top             =   550
            Width           =   7200
         End
         Begin VB.CheckBox ChkSelecionarEmpresas 
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   17
            Top             =   240
            Width           =   2415
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Emissão"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   7455
         Begin MSComCtl2.DTPicker dtpInicioEmissao 
            Height          =   315
            Left            =   1200
            TabIndex        =   14
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            DateIsNull      =   -1  'True
            Format          =   102891523
            CurrentDate     =   37459
         End
         Begin VB.Label Label2 
            Caption         =   "Mês:"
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
            Left            =   600
            TabIndex        =   15
            Top             =   280
            Width           =   615
         End
      End
      Begin VB.CommandButton CmdLimparTodos 
         Caption         =   "Limpar Todos"
         Height          =   375
         Left            =   1620
         TabIndex        =   9
         Top             =   8160
         Width           =   1275
      End
      Begin VB.CommandButton CmdMarcarTodos 
         Caption         =   "Marcar Todos"
         Height          =   375
         Left            =   240
         TabIndex        =   8
         Top             =   8160
         Width           =   1275
      End
      Begin VB.ListBox lsbCR 
         Height          =   3885
         Left            =   240
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   4200
         Width           =   7455
      End
      Begin Threed.SSCommand CmdLimparIdentif 
         Height          =   315
         Left            =   7320
         TabIndex        =   3
         Top             =   2955
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   556
         _StockProps     =   78
         MouseIcon       =   "FrmRelControleFaturamento.frx":0000
         Picture         =   "FrmRelControleFaturamento.frx":0452
      End
      Begin MSDataListLib.DataCombo CboIdentificador 
         Bindings        =   "FrmRelControleFaturamento.frx":0564
         Height          =   315
         Left            =   1440
         TabIndex        =   4
         Top             =   2955
         Width           =   5760
         _ExtentX        =   10160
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
      Begin MSAdodcLib.Adodc DatCR 
         Height          =   330
         Left            =   4680
         Top             =   8160
         Visible         =   0   'False
         Width           =   1995
         _ExtentX        =   3519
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
         Caption         =   "DatCR"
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
      Begin MSDataListLib.DataCombo CboFilial 
         Bindings        =   "FrmRelControleFaturamento.frx":0583
         DataSource      =   "DatFilial"
         Height          =   315
         Left            =   1440
         TabIndex        =   11
         Top             =   3465
         Width           =   5775
         _ExtentX        =   10186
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
         Left            =   7320
         TabIndex        =   12
         Top             =   3465
         Width           =   360
         _Version        =   65536
         _ExtentX        =   635
         _ExtentY        =   582
         _StockProps     =   78
         MouseIcon       =   "FrmRelControleFaturamento.frx":059B
         Picture         =   "FrmRelControleFaturamento.frx":09ED
      End
      Begin VB.Label Label1 
         Caption         =   "Filial:"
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
         Left            =   915
         TabIndex        =   10
         Top             =   3465
         Width           =   495
      End
      Begin VB.Label Label5 
         Caption         =   "Centro de Resultado:"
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
         Left            =   240
         TabIndex        =   7
         Top             =   3960
         Width           =   2415
      End
      Begin VB.Label Label4 
         Caption         =   "Identificador:"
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
         TabIndex        =   5
         Top             =   2955
         Width           =   1095
      End
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      Height          =   375
      Left            =   5400
      TabIndex        =   1
      Top             =   8880
      Width           =   1275
   End
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      Height          =   375
      Left            =   6780
      TabIndex        =   0
      Top             =   8880
      Width           =   1275
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   375
      Left            =   3600
      Top             =   9000
      Visible         =   0   'False
      Width           =   1455
      _ExtentX        =   2566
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
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   600
      Top             =   9120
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
   Begin MSAdodcLib.Adodc DatFilial 
      Height          =   375
      Left            =   3000
      Top             =   9120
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
Attribute VB_Name = "FrmRelControleFaturamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub CboFilial_Change()
    Dim ResCR As ADODB.Recordset
    Dim XLI_I As Integer
    
    If CboFilial.Text <> "" Then
    
        DatFilial.Recordset.Bookmark = CboFilial.SelectedItem
        
        'Busca os Centros de Resultados para a filial selecionada
        SubQOpenRecordset ResCR, "SELECT cere_cd_estruturado, empr_cd_Empresa FROM CentroResultados WHERE fili_cd_filial = '" & CboFilial.BoundText & "'", Dinamico
        
        'Remover seleções
        If lsbCR.SelCount > 0 Then
            DatCR.Recordset.MoveFirst
            For XLI_I = 0 To lsbCR.ListCount - 1
                lsbCR.Selected(XLI_I) = False
            Next XLI_I
        End If
        
        If Not ResCR.EOF Then
            
            ResCR.MoveFirst
    
            While Not ResCR.EOF
    
                DatCR.Recordset.MoveFirst
                For XLI_I = 0 To lsbCR.ListCount - 1
                       
                    'Seleciona os Centros de Resultados da Filial
                    If ResCR!cere_cd_Estruturado = RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) And DatCR.Recordset!empr_cd_Empresa = DatFilial.Recordset.Fields("empr_cd_Empresa") Then
                         lsbCR.Selected(XLI_I) = True
                    End If
                    
                    DatCR.Recordset.MoveNext
                    
                Next XLI_I
              
              ResCR.MoveNext
              
            Wend
        
        End If
    
        ResCR.Close
        
    End If
    
End Sub

Private Sub CmdCancelar_Click()
    Unload Me
End Sub

Private Sub CmdImprimir_Click()
  Dim FiltroCR As String
  Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
  Dim FiltroPeriodo As String
  Dim FiltroPeriodoPagamento As String
  Dim FiltroIdentificador As String
  Dim XLT_FILTRO As String
  Dim XLT_CR As String
  Dim XLI_I As Integer
  Dim XGO_RSISS As ADODB.Recordset
  Dim XLT_EMPRESASSELECIONADAS As String
    
    FrmRelControleFaturamento.MousePointer = vbHourglass

    DatCR.Recordset.MoveFirst
    For XLI_I = 0 To lsbCR.ListCount - 1
        If lsbCR.Selected(XLI_I) Then
              XLT_CR = XLT_CR & RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) & ";"
              FiltroCR = FiltroCR & RTrim(LTrim(Split(lsbCR.List(XLI_I), "-")(0))) & ", "
              If lsbCR.SelCount = 1 Then
                 DatCR.Recordset.Move (XLI_I)
              End If
        End If
            
    Next XLI_I
 
    If (XLT_CR <> "") Then
        FiltroCR = Mid(FiltroCR, 1, Len(FiltroCR) - 2)
    Else
        FiltroCR = "Geral"
    End If

    If Trim$(CboIdentificador.Text) <> "" Then
        FiltroIdentificador = "Identificador: " & Trim$(CboIdentificador.Text)
    Else
        FiltroIdentificador = "Identificador: Geral"
    End If
    
   FiltroPeriodo = "Emissão: " & Format$(dtpInicioEmissao.Value, "MM/YYYY")
   FiltroStatus = "Status: Compromissado e Realizado"
    
  'Abre os recordsets e verifica se eles possuem dados
   Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")

  '----------Alteração: 26/08/2016 - Filipe Roger----------
   XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
   XGT_SQL = "EXEC sp_controlefaturamento @empresa = '" & XLT_EMPRESASSELECIONADAS & "', @mes = '" & Format$(dtpInicioEmissao.Value, "MM/DD/YYYY") & "', @crs = " & IIf(XLT_CR <> "", "'" & XLT_CR & "'", "Null") & "," & _
           "@identificador = " & IIf(CboIdentificador.Text <> "", CboIdentificador.BoundText, "null") & ", @filial = " & IIf(CboFilial.Text <> "", CboFilial.BoundText, "null")
  '--------------------------------------------------------
   Set XGO_RSRELATORIO = ConexaoRelatorio.Execute(XGT_SQL)
   
   XGT_SQL = ""
  
   If XGO_RSRELATORIO.EOF Then
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        FrmRelFaturamento.MousePointer = vbDefault
        Me.MousePointer = vbDefault
     Exit Sub
  End If
             
  FrmVisRelatorios.Caption = "Controle de Faturamento"
  
  'Carrega os relatórios
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelControleFaturamento.rpt")

  'Passa o recordset para o relatório
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa os Relatórios
  With XGR_RELATORIO.FormulaFields

    .GetItemByName("CodEmpresa").Text = PCodEmpresa
    .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
    .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)

    If FiltroCR <> "" Then
        .GetItemByName("FiltroCR").Text = Chr(34) + "Centro de Resultado: " & IIf(Len(FiltroCR) > 50, Mid(FiltroCR, 1, 48) & "...", FiltroCR) & Chr(34)
    Else
        .GetItemByName("FiltroCR").Text = Chr(34) + "Centro de Resultado: Geral" & Chr(34)
    End If

    If CboFilial.Text <> "" Then
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: " & CboFilial.Text & Chr(34)
    Else
        .GetItemByName("FiltroFilial").Text = Chr(34) & "Filial: Geral" & Chr(34)
    End If
    
    '----------Alteração: 25/08/2016 - Filipe Roger----------
    .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
    '--------------------------------------------------------

  End With

  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSRELATORIO, "ADO"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
  Me.MousePointer = vbDefault
End Sub

Private Sub CmdLimparFilial_Click()
    CboFilial.BoundText = 0
    CboFilial.Text = ""
End Sub

Private Sub CmdMarcarTodos_Click()
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        lsbCR.Selected(XLI_I) = True
    Next XLI_I
    CboFilial.BoundText = 0
    CboFilial.Text = ""
End Sub

Private Sub CmdLimparTodos_Click()
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbCR.ListCount - 1
        lsbCR.Selected(XLI_I) = False
    Next XLI_I

End Sub

Private Sub Form_Load()
    
    dtpInicioEmissao.Value = CDate("01/" & Format(Now, "MM/yyyy"))
    
    '----------Alteração: 26/08/2016 - Filipe Roger----------
    'subConectarControleDadosNV DatCR, "SELECT cere_cd_pcr, cere_cd_Estruturado, cere_tx_Descricao, cere_cd_estrutsm FROM CentroResultados WHERE cere_tx_Tipo = 'A' AND empr_cd_Empresa = " & PCodEmpresa & " ORDER BY cere_cd_Estruturado", Estatico
    'subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa = " & CStr(PCodEmpresa) & "  ORDER BY fili_tx_descricao", Estatico
    CarregaListaEmpresas
    CarregaCR (PCodEmpresa)
    CarregaFilial (PCodEmpresa)
    '--------------------------------------------------------

'    If Not DatCR.Recordset.EOF Then
'
'        DatCR.Recordset.MoveFirst
'        While Not DatCR.Recordset.EOF
'
'          lsbCR.AddItem (DatCR.Recordset("cere_cd_Estruturado") & " - " & DatCR.Recordset("cere_tx_Descricao"))
'
'          DatCR.Recordset.MoveNext
'        Wend
'    End If
    
    subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico
    
End Sub

Private Sub CmdLimparIdentif_Click()
 CboIdentificador.Text = ""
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

    CarregaCR (BuscaEmpresasSelecionadas)
    CarregaFilial (BuscaEmpresasSelecionadas)
    
End Sub

Private Sub CarregaCR(XLT_EMPRESAS As String)
    Dim XLI_I As Integer

    subConectarControleDadosNV DatCR, "SELECT empr_cd_Empresa, cere_cd_pcr, cere_cd_Estruturado, cere_tx_Descricao, cere_cd_estrutsm FROM CentroResultados WHERE cere_tx_Tipo = 'A' AND empr_cd_Empresa IN (" & XLT_EMPRESAS & ") ORDER BY cere_cd_Estruturado", Estatico
    
    lsbCR.Clear
    If Not DatCR.Recordset.EOF Then
        DatCR.Recordset.MoveFirst
        While Not DatCR.Recordset.EOF
            lsbCR.AddItem (DatCR.Recordset("cere_cd_Estruturado") & " - " & DatCR.Recordset("cere_tx_Descricao") & " (E: " & DatCR.Recordset("empr_cd_Empresa") & ")")
            DatCR.Recordset.MoveNext
        Wend
    End If

End Sub

Private Sub CarregaFilial(XLT_EMPRESAS As String)

    subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ")  ORDER BY fili_tx_descricao", Estatico

End Sub

Private Sub ChkSelecionarEmpresas_Click()
    
    Dim XLI_I As Integer
    For XLI_I = 0 To lsbEmpresas.ListCount - 1
        lsbEmpresas.Selected(XLI_I) = ChkSelecionarEmpresas.Value
    Next XLI_I
    
    If ChkSelecionarEmpresas.Value = 1 Then
        ChkSelecionarEmpresas.Caption = "Remover seleção"
        CarregaCR (BuscaEmpresasSelecionadas)
    Else
        ChkSelecionarEmpresas.Caption = "Selecionar todas"
        CarregaCR ("0")
    End If
    
End Sub

