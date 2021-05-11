VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Begin VB.Form FrmImporta 
   Caption         =   "Importação de dados do MFIN para o QUALIFIN"
   ClientHeight    =   3030
   ClientLeft      =   2205
   ClientTop       =   3000
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3030
   ScaleWidth      =   6585
   Begin Threed.SSPanel PanEmpresas 
      Height          =   1740
      Left            =   600
      TabIndex        =   3
      Top             =   510
      Visible         =   0   'False
      Width           =   5385
      _Version        =   65536
      _ExtentX        =   9499
      _ExtentY        =   3069
      _StockProps     =   15
      BackColor       =   12640511
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CommandButton CmdProcuraBD 
         Caption         =   "&Procura"
         Height          =   270
         Left            =   3240
         TabIndex        =   9
         Top             =   1365
         Width           =   1005
      End
      Begin VB.CommandButton CmdContinua 
         Caption         =   "Continuar"
         Enabled         =   0   'False
         Height          =   270
         Left            =   4290
         TabIndex        =   6
         Top             =   1365
         Width           =   1005
      End
      Begin MSDataListLib.DataCombo CboEmpresas 
         Bindings        =   "FrmImporta.frx":0000
         Height          =   315
         Left            =   1350
         TabIndex        =   4
         Top             =   390
         Width           =   3960
         _ExtentX        =   6985
         _ExtentY        =   556
         _Version        =   393216
         Style           =   2
         ListField       =   "empr_tx_fantasia"
         BoundColumn     =   "empr_cd_empresa"
         Text            =   "CboEmpresas"
      End
      Begin MSAdodcLib.Adodc DatEmpresas 
         Height          =   330
         Left            =   135
         Top             =   1350
         Visible         =   0   'False
         Width           =   1515
         _ExtentX        =   2672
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
         Caption         =   "DatEmpresas"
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
      Begin Threed.SSPanel TxtArquivoBD 
         DataField       =   "RaizBanco"
         DataSource      =   "DataPadroes"
         Height          =   375
         Left            =   1350
         TabIndex        =   7
         Top             =   870
         Width           =   3945
         _Version        =   65536
         _ExtentX        =   6959
         _ExtentY        =   661
         _StockProps     =   15
         BackColor       =   12640511
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BorderWidth     =   1
         BevelOuter      =   1
         BevelInner      =   1
         Alignment       =   1
      End
      Begin MSComDlg.CommonDialog DlgAbrirFigura 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin MSMask.MaskEdBox MskPlanoC 
         Height          =   285
         Left            =   3495
         TabIndex        =   10
         Top             =   45
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskPcr 
         Height          =   285
         Left            =   0
         TabIndex        =   11
         Top             =   0
         Visible         =   0   'False
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   503
         _Version        =   393216
         MaxLength       =   8
         Mask            =   "99.99.99"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskCep 
         Height          =   315
         Left            =   0
         TabIndex        =   12
         Top             =   0
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##.###-###"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskTelefone 
         Height          =   315
         Left            =   0
         TabIndex        =   13
         Top             =   0
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   15
         Mask            =   "(####)####-####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox TxtCgc 
         Height          =   315
         Left            =   0
         TabIndex        =   14
         Top             =   0
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   19
         PromptChar      =   "_"
      End
      Begin VB.Label Label19 
         BackColor       =   &H00C0E0FF&
         Caption         =   "Nome Arquivo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   60
         TabIndex        =   8
         Top             =   915
         Width           =   1290
      End
      Begin VB.Label LblEmpresas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         Caption         =   "Empresas:"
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
         Left            =   390
         TabIndex        =   5
         Top             =   435
         Width           =   915
      End
   End
   Begin Threed.SSPanel PanMensagem 
      Height          =   690
      Left            =   1485
      TabIndex        =   2
      Top             =   900
      Width           =   3585
      _Version        =   65536
      _ExtentX        =   6324
      _ExtentY        =   1217
      _StockProps     =   15
      Caption         =   "Importando Banco de Dados"
      ForeColor       =   12582912
      BackColor       =   12632256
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
   Begin VB.CommandButton CmdConfirmar 
      Caption         =   "Confirmar"
      Height          =   345
      Left            =   1665
      TabIndex        =   1
      Top             =   2595
      Width           =   1335
   End
   Begin VB.CommandButton CmdDesistir 
      Caption         =   "Desistir"
      Height          =   345
      Left            =   3435
      TabIndex        =   0
      Top             =   2595
      Width           =   1335
   End
End
Attribute VB_Name = "FrmImporta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim RsetFonte As Object       'Recordset temporário com a tabela a ser exportada
Dim BancoSADE As Object
Dim xCodigo1 As Long           'Código para relacionar documentos
Dim xCodigo2 As Long           'Código para relacionar documentos

Dim Campos As New XArray
Dim Campos2 As New XArray
Dim CamposForn As New XArray
Dim CamposCliente As New XArray
Dim CamposBanco As New XArray
Dim CamposDesc As New XArray
Dim CamposImp As New XArray
Dim CamposDescAcresc As New XArray
Dim CamposTipoDoc As New XArray
Dim CamposDistrib As New XArray
Dim CamposDupl As New XArray
Dim CamposNF As New XArray
Dim CamposNFE As New XArray

Dim XCodEmpresa As Integer
Dim XLT_EMPRESAS As String 'Concatena o código das empresas que já foram importadas

Sub subGravaVetorQualifin(Tabela As String, CamposTabela As String, Tipos As Variant, QtdCampos As Byte, Colunas As Variant, Complemento As String, Vetor As XArray)
    Dim Valores As String
    Dim x As Integer, y As Integer
    'Tabela - nome da tabela onde serão inseridos os registros do grid
    'CamposTabela - string simples com os campos na respectiva ordem do grid
    
    'Tipos - vetor simples com os respectivos tipos de dados das colunas do grid
    'N: Número; D: Data; T: Texto
    
    'QtdCampos - quantidade de colunas do grid que serão gravadas
    'Colunas - vetor simples com o índice das respectivas colunas que serão gravadas
    'Complemento - Valores de campos fixos que deseje gravar e não existe no grid para evitar
    'repetição Ex.: Todos os campos possuem o mesmo código de serviço
    
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    If Vetor(0, 0) <> Empty Then
        If Complemento <> "" Then
            Complemento = ", " & Complemento
        End If
        
        For x = 0 To Vetor.UpperBound(1)
            Valores = ""
            For y = 0 To QtdCampos - 1
                If Valores <> "" Then
                    If Tipos(y) = "N" Then
                        Valores = Valores & ", " & Str(Vetor(x, Colunas(y)))
                    ElseIf Tipos(y) = "T" Then
                        Valores = Valores & ", '" & Vetor(x, Colunas(y)) & "'"
                    ElseIf Tipos(y) = "D" Then
                        Valores = Valores & "," & FunNuloData(Vetor(x, Colunas(y)), NomeSgbd) & ""
                    End If
                Else
                    If Tipos(y) = "N" Then
                        Valores = Str(Vetor(x, Colunas(y)))
                    ElseIf Tipos(y) = "T" Then
                        Valores = "'" & Vetor(x, Colunas(y)) & "'"
                    ElseIf Tipos(y) = "D" Then
                        Valores = "" & FunNuloData(Vetor(x, Colunas(y)), NomeSgbd) & ""
                    End If
                End If
            Next
    
            Conexao.Execute "INSERT INTO " & Tabela & " (" & CamposTabela & ") VALUES (" & Valores & Complemento & ")"
        Next
    End If
End Sub


Private Sub CmdConfirmar_Click()
    Dim ResPadrao As Object
    Dim y As Integer
    Dim x As Integer
       
    ConexaoMfin.Provider = "Microsoft.Jet.OLEDB.4.0"
    ConexaoMfin.Open App.Path & "\mfin.mdb", "admin", ""
         
      'Abre tabela de TipMoeda do Mfin
      PanMensagem.Caption = "Importando Indexadores"
      subQOpenRecordset2 ResPadrao, "SELECT * FROM TipMoeda", Estatico
      Campos.ReDim 0, 0, 0, 5
      While Not ResPadrao.EOF
          subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Nome, ResPadrao!simbolo, ResPadrao!Tipo), Campos, 3
          ResPadrao.MoveNext
      Wend
      ResPadrao.Close

      'Insere tabela de Moedas do Qualifin
      For x = 0 To Campos.UpperBound(1)
          SubQOpenRecordset ResPadrao, "SELECT * FROM Moedas WHERE moed_cd_codmoeda= -1", Dinamico
          ResPadrao.AddNew

          ResPadrao!moed_tx_descricao = Campos(x, 1)
          ResPadrao!moed_tx_simbolo = Campos(x, 2)
          ResPadrao!moed_tx_indexacao = Campos(x, 3)
                   
          ResPadrao.Update
          subSetaVal Campos, x, 4, ResPadrao!moed_cd_codmoeda
          ResPadrao.Close
      Next

      'Abre tabela de TipMoeda do Mfin
      PanMensagem.Caption = "Importando Cotações"
      x = 0
      y = 0
      Campos2.ReDim 0, 0, 0, 3
      For x = 0 To Campos.UpperBound(1)
          subQOpenRecordset2 ResPadrao, "SELECT * FROM Moeda where codigo = '" & Campos(x, 0) & "'", Estatico
          While Not ResPadrao.EOF
              '*subInsereRegistroCampos Array(Campos(x, 4), ResPadrao!Data, ResPadrao!Taxa), Campos2, 2
              'Gravar tabela Cotacoes do Qualifin
              If Not IsNull(ResPadrao!Data) And Not IsNull(ResPadrao!Taxa) Then
                  Sql = "INSERT INTO CotacoesMoedas(moed_cd_CodMoeda,cota_dt_DataCotacao,cota_vl_Valor)" & _
                        " VALUES (" & Campos(x, 4) & "," & FunNuloData(ResPadrao!Data, NomeSgbd) & "," & FunTrataFloat(ResPadrao!Taxa) & ")"
                  Conexao.Execute Sql
              End If
              
              ResPadrao.MoveNext
          Wend
          ResPadrao.Close
      Next
      
      'Gravação do Históricos
      PanMensagem.Caption = "Importando Históricos"
      subQOpenRecordset2 ResPadrao, "SELECT * FROM Historic", Estatico
   
      While Not ResPadrao.EOF
          Sql = "INSERT INTO Historicos(hist_tx_descricao)" & _
                  " VALUES ('" & ResPadrao!Descricao & "')"
          Conexao.Execute Sql
          ResPadrao.MoveNext
      Wend
      ResPadrao.Close
      
      'Abre Tabela de Tipo_doc do Mfin
      PanMensagem.Caption = "Importando Tipo de Documentos"
      subQOpenRecordset2 ResPadrao, "SELECT * FROM Tipo_Doc", Estatico
      CamposTipoDoc.ReDim 0, 0, 0, 5
      'Tipo Documento - Jogar os dados no vetor, pois serão utilizados por outras tabelas
      While Not ResPadrao.EOF
          subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Tipo, ResPadrao!Descricao, ResPadrao!duplicata), CamposTipoDoc, 3
          ResPadrao.MoveNext
      Wend
      ResPadrao.Close
      
      For x = 0 To CamposTipoDoc.UpperBound(1)
          'Grava o Tipo Documento no Qualifin
          Dim Sigla As String
          
          Sigla = ""
          Select Case CamposTipoDoc(x, 0)
              Case "01"
                  Sigla = "NF" 'Nota Fiscal
              Case "02"
                  Sigla = "NFF" 'Nota Fiscal Fatura
              Case "03"
                  Sigla = "NFS" 'Nota Fiscal Serviço
              Case "04"
                  Sigla = "NFFS" 'Nota Fiscal Fatura Serviço
              Case "06"
                  Sigla = "RA" 'Recibo de Adiantamento
              Case "08"
                  Sigla = "NFCF" 'Nota Fiscal Conhecimento Frete
              Case "10"
                  Sigla = "TB" 'Transferência Bancária
              Case "13"
                  Sigla = "NFDE" 'Nota Fiscal Devolução
              Case "14"
                  Sigla = "DAM" 'Dam
              Case "15"
                  Sigla = "DARF" 'Darf
              Case "17"
                  Sigla = "PC" 'Prestação de Contas
              Case "18"
                  Sigla = "DEV" 'Devolução
              Case "19"
                  Sigla = "REST" 'Restituição
              Case "23"
                  Sigla = "NP" 'Nota Promissória
          End Select

          If Sigla = "" Then
              SubQOpenRecordset ResPadrao, "SELECT * FROM TipoDocumentos WHERE tido_cd_tipodoc= -1", Dinamico
              ResPadrao.AddNew
          
              'ResPadrao!tido_tx_sigla = CamposTipoDoc(x, 1)
              ResPadrao!tido_tx_descricao = CamposTipoDoc(x, 2)
              If CamposTipoDoc(x, 3) = "X" Then ResPadrao!tido_tx_duplicata = "1"
                          
              ResPadrao.Update
          Else
              SubQOpenRecordset ResPadrao, "SELECT * FROM TipoDocumentos WHERE tido_tx_sigla='" & Sigla & "'", Dinamico
          End If
          
          subSetaVal CamposTipoDoc, x, 4, ResPadrao!tido_cd_tipodoc
          ResPadrao.Close
      Next

      ConexaoMfin.Close
      
      'Abre um painel para a escolha da empresa
      PanEmpresas.Visible = True
      subConectarControleDadosNV DatEmpresas, "SELECT * FROM Empresas", Estatico
  
End Sub

Sub subInsereRegistroCampos(VetorCampos As Variant, Vetor As XArray, Tamanho As Integer)  'Carrega o vetores
    Dim Cont As Integer
    Dim x As Integer
    
    'Insere um regitro no vetor
    
    'VetorCampos - vetor simples com os valores a inserir na respectiva ordem do grid
    'Vetor - vetor que será preenchido
    'Grid - grid que será preenchido
    
    If Vetor.UpperBound(1) <> 0 Or Vetor(0, 0) <> Empty Then
        Vetor.Insert 1, Vetor.UpperBound(1) + 1
    End If
    Cont = Vetor.UpperBound(1)
    For x = 0 To Tamanho
        subSetaVal Vetor, Cont, x, FunNulo(VetorCampos(x))
    Next
'    With Grid
'        .ReBind
'    End With
End Sub
    
Private Sub CmdContinua_Click()
    Dim ResPadrao As Object
    Dim XLO_QUALIFIN As Object
    Dim x As Integer, xNumFat As Long, y As Integer, j As Integer
    Dim XCodNovo As String, XCCorrente As String, XBForn As String
    Dim XcodEstrut As String, XConta As String, XConcilia As String
    Dim Pcr As String, ContaRecDesp As String, Xnatureza As String
    Dim ContaCusto As String, ContaProvAdiant As String
    Dim CodIss As Integer, CodIrrf As Integer, XDesc As Integer
    Dim TipoDoc As Integer, codforn As Long
    Dim Distribuir As String, TipoFatura As String
    Dim achei As Boolean
    Dim XLI_TAMNIVEL As Integer     'Tamanho do nível do cód. estruturado
    Dim XLT_NATUREZACONT As String  'Natureza Contábil
    Dim XLI_NIVELPCR As Integer     'Nivel do Pcr
    Dim XLI_X As Integer            'Auxiliar da definição do Nivel do Pcr
    Dim XLB_IMPORTOU As Boolean     'Indica se já importou alguma empresa
    Dim XLT_SQL As String           'Prepara select
    Dim XLI_DESCACRESC As Integer
    Dim XLL_CODDUPL As Long         'Código da duplicata para gravar no desc acresc
    Dim XLI_EMPRESATEMP As Integer
    
    PanEmpresas.Visible = False
    
    XCodEmpresa = CboEmpresas.BoundText
    
    'Gravação do Plano de Contas
    PanMensagem.Caption = "Importando Plano de Contas"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Conta", Estatico
    
    While Not ResPadrao.EOF
        'xUltCR = Trim(Str(funPegaUltimo("ulti_cd_planoccr")))
        If XCodNovo = "" Then
            XCodNovo = Trim(Str(FunPegaUltimo("ulti_cd_planoccr")))
        Else
            XCodNovo = XCodNovo + 1
        End If
        
        If Not IsNull(ResPadrao!rec_des) Then
            Xnatureza = ResPadrao!rec_des
        Else
            Xnatureza = "N"
        End If
        'XcodEstrut = Format$(ResPadrao!cod_estrut, pPlanoCmascara)
        MskPlanoC.PromptInclude = False
        MskPlanoC.Text = ResPadrao!cod_estrut
        MskPlanoC.PromptInclude = True
        
        XLI_TAMNIVEL = FunTamanhoNivel(MskPlanoC.Text, ResPadrao!grau)
        Select Case Mid(MskPlanoC.Text, 1, 1)
            Case "1"
                XLT_NATUREZACONT = 1
            Case "2"
                XLT_NATUREZACONT = 2
        End Select
        
        Select Case Xnatureza
            Case "R"
                XLT_NATUREZACONT = 3
            Case "D"
                XLT_NATUREZACONT = 4
        End Select
        
        Sql = "INSERT INTO PlanoContas(plco_cd_conta,plco_cd_codreduzido,plco_cd_estruturado," & _
                "plco_tx_tipo,plco_cd_ultnivel,plco_tx_recdesp,plco_tx_desccontabil," & _
                "empr_cd_empresa,plco_nr_TamNivel,natu_cd_Natureza,plco_cd_EstrutSM)" & _
                " VALUES ('" & XCodNovo & "','" & ResPadrao!cod_reduz & "','" & MskPlanoC.Text & "'," & _
                "'" & ResPadrao!Tipo & "','" & ResPadrao!grau & "','" & Xnatureza & "','" & FunTrataString(ResPadrao!Descricao) & "'," & _
                "" & XCodEmpresa & "," & XLI_TAMNIVEL & "," & XLT_NATUREZACONT & ",'" & ResPadrao!cod_estrut & "')"
        Conexao.Execute Sql
        
        ResPadrao.MoveNext
    Wend
    Call subGuardaUltimo("ulti_cd_planoccr", CLng(XCodNovo))
    ResPadrao.Close

    'Gravação dos Centros de Custos
    PanMensagem.Caption = "Importando Centro de Custos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM PCR", Estatico
    XCodNovo = ""
    
    While Not ResPadrao.EOF
        If XCodNovo = "" Then
            XCodNovo = Trim(Str(FunPegaUltimo("ulti_cd_pcr")))
        Else
            XCodNovo = XCodNovo + 1
        End If
        
        MskPcr.PromptInclude = False
        MskPcr.Text = ResPadrao!cod_pcr
        MskPcr.PromptInclude = True
        
        XLI_X = 1
        XLI_NIVELPCR = 1 'Se não existir ao menos um ponto, o nível será 1
        While XLI_X <= (Len(MskPcr.Text) + 1)
            If Mid(MskPcr.Text, XLI_X, 1) = "." Then
                XLI_NIVELPCR = XLI_NIVELPCR + 1
            End If
            XLI_X = XLI_X + 1
        Wend
      
        XLI_TAMNIVEL = FunTamanhoNivel(MskPcr.Text, XLI_NIVELPCR)
                                        
        Sql = "INSERT INTO CentroResultados(cere_cd_pcr,cere_cd_estruturado,cere_tx_descricao," & _
                "cere_tx_responsavel,cere_tx_endereco,cere_cd_ultnivel,cere_tx_tipo,cere_cd_ControleImp," & _
                "empr_cd_empresa,cere_bl_AlmoxCentral,cere_bl_ContrAlmoxarifado,cere_nr_TamNivel,cere_cd_EstrutSM)" & _
                " VALUES (" & CStr(XCodNovo) & ",'" & MskPcr.Text & "','" & FunTrataString(FunNulo(ResPadrao!Descricao)) & "'," & _
                "'" & FunNulo(ResPadrao!responsav) & "','" & FunNulo(ResPadrao!endereco) & "'," & XLI_NIVELPCR & ",'A','" & ResPadrao!cod_pcr & "'," & _
                "" & XCodEmpresa & ",'N','N'," & XLI_TAMNIVEL & ",'" & ResPadrao!cod_pcr & "')"
        Conexao.Execute Sql
        
        ResPadrao.MoveNext
    Wend
    Call subGuardaUltimo("ulti_cd_pcr", CLng(XCodNovo))
    ResPadrao.Close

    'GravaBancos e preenche vetor de Conta Corrente
    PanMensagem.Caption = "Importando Bancos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco", Estatico
    CamposBanco.ReDim 0, 0, 0, 6
            
    While Not ResPadrao.EOF
        '**Sql = "INSERT INTO Bancos(banc_cd_codigo,banc_tx_descricao,banc_vl_linvalor,banc_vl_colvalor,banc_vl_linext,banc_vl_colext,banc_vl_linnom,banc_vl_colnom,banc_vl_lindata,banc_vl_coldata)" & _
                " VALUES (" & CInt(ResPadrao!codban) & ",'" & ResPadrao!Banco & "'," & ResPadrao!lval & "," & ResPadrao!colval & "," & ResPadrao!lext & "," & ResPadrao!colext & "," & ResPadrao!lnomi & "," & ResPadrao!colnomi & "," & ResPadrao!ldata & "," & ResPadrao!coldata & ")"
        '**Conexao.Execute Sql
        'No banco do Mfin pode existir contas diferente para o mesmo banco na mesma tabela
        SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM Bancos WHERE banc_cd_codigo= " & CInt(ResPadrao!codban) & "", Dinamico
        If XLO_QUALIFIN.EOF Then
            XLO_QUALIFIN.AddNew
        
            XLO_QUALIFIN!banc_cd_codigo = CInt(ResPadrao!codban)
            XLO_QUALIFIN!banc_tx_descricao = ResPadrao!Banco
            XLO_QUALIFIN!banc_vl_linvalor = ResPadrao!lval
            XLO_QUALIFIN!banc_vl_colvalor = ResPadrao!colval
            XLO_QUALIFIN!banc_vl_linext = ResPadrao!lext
            XLO_QUALIFIN!banc_vl_colext = ResPadrao!colext
            XLO_QUALIFIN!banc_vl_linnom = ResPadrao!lnomi
            XLO_QUALIFIN!banc_vl_colnom = ResPadrao!colnomi
            XLO_QUALIFIN!banc_vl_lindata = ResPadrao!ldata
            XLO_QUALIFIN!banc_vl_coldata = ResPadrao!coldata
                        
            XLO_QUALIFIN.Update
        End If
        XLO_QUALIFIN.Close
        
        'Cria um vetor com os dados das Contas Corretes
        'subInsereRegistroCampos Array(ResPadrao!codbanc, ResPadrao!Banco, ResPadrao!lval, ResPadrao!colval, ResPadrao!lext, ResPadrao!colext, ResPadrao!lnomi, ResPadrao!colnomi, ResPadrao!ldata, ResPadrao!coldata, ResPadrao!numage, ResPadrao!agencia, ResPadrao!conta_ban, ResPadrao!conta), Campos, 13
        subInsereRegistroCampos Array(ResPadrao!codban, ResPadrao!numage, ResPadrao!agencia, ResPadrao!conta_ban, ResPadrao!conta, ResPadrao!numban), CamposBanco, 5

        ResPadrao.MoveNext
    Wend
    ResPadrao.Close

    'Grava tabela de ContasCorrente do Qualifin
    PanMensagem.Caption = "Importando Contas Corrente"
    For x = 0 To CamposBanco.UpperBound(1)
        'Pega a conta contabil da conta corrente
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposBanco(x, 4) & "'", Estatico
        XConta = ResPadrao!plco_cd_conta
        ResPadrao.Close
        
        SubQOpenRecordset ResPadrao, "SELECT * FROM ContasCorrente WHERE coco_cd_codigo= -1", Dinamico
        ResPadrao.AddNew

        ResPadrao!banc_cd_codigo = CamposBanco(x, 0)
        ResPadrao!coco_cd_agencia = CamposBanco(x, 1)
        ResPadrao!coco_nm_agencia = CamposBanco(x, 2)
        ResPadrao!coco_tx_conta = CamposBanco(x, 3)
        ResPadrao!plco_cd_conta = XConta
        ResPadrao!empr_cd_empresa = XCodEmpresa
                                         
        ResPadrao.Update
        subSetaVal CamposBanco, x, 6, ResPadrao!coco_cd_codigo
        ResPadrao.MoveNext
    Next
    ResPadrao.Close

    'Grava os dados de ChequesCancelados e Versos Cheques
    PanMensagem.Caption = "Importando Cheques Cancelados"
    For x = 0 To CamposBanco.UpperBound(1)
        subQOpenRecordset2 ResPadrao, "SELECT * FROM CheqCanc where numban = '" & CamposBanco(x, 5) & "'", Estatico
        While Not ResPadrao.EOF
            Sql = "INSERT INTO ChequesCancelados(coco_cd_codigo,chca_tx_numcheque,chca_dt_emissao,chca_vl_valor)" & _
                  " VALUES (" & CamposBanco(x, 6) & ",'" & ResPadrao!num_cheque & "'," & FunNuloData(ResPadrao!Dt_Emissao, NomeSgbd) & "," & FunTrataFloat(ResPadrao!Valor) & ")"
            Conexao.Execute Sql
            
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close
        
        subQOpenRecordset2 ResPadrao, "SELECT * FROM VersoChq where numban = '" & CamposBanco(x, 5) & "'", Estatico
        While Not ResPadrao.EOF
            'No Mfin é possível encontrar registros duplicados nessa tabela
            SubQOpenRecordset XLO_QUALIFIN, "SELECT * FROM VersoCheques WHERE coco_cd_codigo=" & CamposBanco(x, 6) & " AND vech_tx_numcheque='" & ResPadrao!num_cheque & "'", Dinamico
            If XLO_QUALIFIN.EOF Then
                XLO_QUALIFIN.AddNew
            
                XLO_QUALIFIN!coco_cd_codigo = CamposBanco(x, 6)
                XLO_QUALIFIN!vech_tx_numcheque = ResPadrao!num_cheque
                XLO_QUALIFIN!vech_tx_descricaonominal = FunNulo(ResPadrao!Nominal)
                XLO_QUALIFIN!vech_tx_descricaoverso = FunNulo(ResPadrao!Verso)
                            
                XLO_QUALIFIN.Update
            End If
            XLO_QUALIFIN.Close
                 
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close
    Next

    'Abre Tabela de Desconto do Mfin
    PanMensagem.Caption = "Importando Descontos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Desconto", Estatico
    CamposDesc.ReDim 0, 0, 0, 5
    'Descontos - Jogar os dados no vetor, pois serão utilizados por outras tabelas
    While Not ResPadrao.EOF
        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Descricao, ResPadrao!Tipo, ResPadrao!conta_imp, ResPadrao!Cod_ativ), CamposDesc, 4
       
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    For x = 0 To CamposDesc.UpperBound(1)
        'Pega a conta contabil do Desconto
        ContaRecDesp = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposDesc(x, 3) & "'", Estatico
        If Not ResPadrao.EOF Then
            ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
        End If
        ResPadrao.Close
                 
        'Grava o Desconto no Qualifin
        'Verificar se o registro já existe no QualiAdmFin
        XLT_SQL = "SELECT (SELECT desc_cd_desconto FROM DescontosImpostos WHERE " & _
                "desc_tx_descricao = '" & CamposDesc(x, 1) & "' AND desc_tx_classe = 'D') as CODIGO "
                    
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If IsNull(ResPadrao!Codigo) Then
            ResPadrao.Close
            SubQOpenRecordset ResPadrao, "SELECT * FROM DescontosImpostos WHERE desc_cd_desconto= -1", Dinamico
            ResPadrao.AddNew
    
            ResPadrao!desc_tx_descricao = CamposDesc(x, 1)
            ResPadrao!desc_tx_tipo = CamposDesc(x, 2)
            ResPadrao!desc_tx_classe = "D"
            ResPadrao!desc_nr_atividade = CamposDesc(x, 4)
            If CamposDesc(x, 2) = "ISS" Then
                ResPadrao!desc_tx_DiaRecolhimento = 5
                ResPadrao!desc_tx_TipoBase = "1"
            ElseIf CamposDesc(x, 2) = "IRRF" Then
                ResPadrao!desc_tx_TipoBase = "2"
            End If
            
            ResPadrao.Update
            subSetaVal CamposDesc, x, 5, ResPadrao!desc_cd_desconto
        Else
            subSetaVal CamposDesc, x, 5, ResPadrao!Codigo
        End If
        ResPadrao.Close
        
        If CamposDesc(x, 2) = "ISS" Then
            CodIss = CamposDesc(x, 5)
        ElseIf CamposDesc(x, 2) = "IRRF" Then
            CodIrrf = CamposDesc(x, 5)
        End If
        
        'Grava Tabela PlcDescontosImpostos
        Sql = "INSERT INTO PlcDescontosImpostos (desc_cd_desconto,empr_cd_empresa,plco_cd_Conta) " & _
              "VALUES (" & CamposDesc(x, 5) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "')"

        Conexao.Execute Sql
    Next

    'Abre Tabela de Imposto do Mfin
    PanMensagem.Caption = "Importando Impostos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Imposto", Estatico
    Cont = ResPadrao.RecordCount
    CamposImp.ReDim 0, 0, 0, 6
    'Impostos - Jogar os dados no vetor, pois serão utilizados por outras tabelas
    While Not ResPadrao.EOF
        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Descricao, ResPadrao!Taxa, ResPadrao!conta, ResPadrao!Dia, ResPadrao!Fonte), CamposImp, 5
        
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    For x = 0 To CamposImp.UpperBound(1)
        'Pega a conta contabil do Desconto
        ContaRecDesp = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposImp(x, 3) & "'", Estatico
        If Not ResPadrao.EOF Then
            ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
        End If
        ResPadrao.Close
                 
        'Grava o Imposto no Qualifin
        'Verificar se o registro já existe no QualiAdmFin
        XLT_SQL = "SELECT (SELECT desc_cd_desconto FROM DescontosImpostos WHERE " & _
                "desc_tx_descricao = '" & CamposImp(x, 1) & "' AND desc_tx_classe = 'I') as CODIGO "
                    
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If IsNull(ResPadrao!Codigo) Then
            ResPadrao.Close
            SubQOpenRecordset ResPadrao, "SELECT * FROM DescontosImpostos WHERE desc_cd_desconto= -1", Dinamico
            ResPadrao.AddNew
            
            ResPadrao!desc_tx_descricao = CamposImp(x, 1)
            ResPadrao!desc_vl_taxa = CamposImp(x, 2)
            ResPadrao!desc_tx_classe = "I"
            ResPadrao!desc_tx_DiaRecolhimento = CamposImp(x, 4)
            If CamposImp(x, 5) = "X" Then
                ResPadrao!desc_tx_fonte = "S"
            End If
            
            ResPadrao.Update
            subSetaVal CamposImp, x, 6, ResPadrao!desc_cd_desconto
        Else
            subSetaVal CamposImp, x, 6, ResPadrao!Codigo
        End If
        ResPadrao.Close
        
        'Grava Tabela PlcDescontosImpostos
        Sql = "INSERT INTO PlcDescontosImpostos (desc_cd_desconto,empr_cd_empresa,plco_cd_Conta) " & _
              "VALUES (" & CamposImp(x, 6) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "')"

        Conexao.Execute Sql
    Next
    
    'Abre Tabela de DescontosAcrescimos do Mfin
    PanMensagem.Caption = "Importando Descontos/Acréscimos"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM DescAcre", Estatico
    Cont = ResPadrao.RecordCount
    CamposDescAcresc.ReDim 0, 0, 0, 5
    'DescontosAcrescimos - Jogar os dados no vetor, pois serão utilizados por outras tabelas
    While Not ResPadrao.EOF
        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!Descricao, ResPadrao!Taxa, ResPadrao!conta, ResPadrao!Tipo), CamposDescAcresc, 4
        
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    For x = 0 To CamposDescAcresc.UpperBound(1)
        'Pega a conta contabil do Desconto
        ContaRecDesp = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposDescAcresc(x, 3) & "'", Estatico
        If Not ResPadrao.EOF Then
            ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
        End If
        ResPadrao.Close
                 
        'Grava o Desconto no Qualifin
        'Verificar se o registro já existe no QualiAdmFin
        XLT_SQL = "SELECT (SELECT deac_cd_descacresc FROM DescontosAcrescimos WHERE " & _
                "deac_tx_descricao = '" & CamposDescAcresc(x, 1) & "' AND deac_tx_tipo = '" & CamposDescAcresc(x, 4) & "') as CODIGO "
                    
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If IsNull(ResPadrao!Codigo) Then
            ResPadrao.Close
        
            SubQOpenRecordset ResPadrao, "SELECT * FROM DescontosAcrescimos WHERE deac_cd_descacresc= -1", Dinamico
            ResPadrao.AddNew
        
            ResPadrao!deac_tx_descricao = CamposDescAcresc(x, 1)
            If CamposDescAcresc(x, 2) <> "" Then
                ResPadrao!deac_vl_taxa = FunTrataFloat(CamposDescAcresc(x, 2))
            End If
            ResPadrao!deac_tx_tipo = CamposDescAcresc(x, 4)
                    
            ResPadrao.Update
            subSetaVal CamposDescAcresc, x, 5, ResPadrao!deac_cd_descacresc
        Else
            subSetaVal CamposDescAcresc, x, 5, ResPadrao!Codigo
        End If
        ResPadrao.Close

        'Grava Tabela PlcDescontosAcrescimos
        Sql = "INSERT INTO PlcDescontosAcrescimos (deac_cd_descacresc,empr_cd_empresa,plco_cd_Conta) " & _
              "VALUES (" & CamposDescAcresc(x, 5) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "')"

        Conexao.Execute Sql
    Next

    'Fornecedor - Jogar os dados no vetor, pois serão utilizados por outras tabelas
    PanMensagem.Caption = "Importando Fornecedores"
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Forneced", Estatico
    CamposForn.ReDim 0, 0, 0, 28
            
    While Not ResPadrao.EOF
        subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!FANTASIA, ResPadrao!razao, ResPadrao!endereco, ResPadrao!Cidade, ResPadrao!estado, ResPadrao!cep, ResPadrao!fone, _
        ResPadrao!fax, ResPadrao!CGC, ResPadrao!inscricao, ResPadrao!contatoc, ResPadrao!contatof, ResPadrao!tipo_pag, ResPadrao!Tipo, ResPadrao!iss, ResPadrao!irrf, _
        ResPadrao!numban, ResPadrao!Banco, ResPadrao!numage, ResPadrao!agencia, ResPadrao!conta_ban, ResPadrao!Credito, ResPadrao!conta_cus, ResPadrao!conta_adia, ResPadrao!cr, ResPadrao!Celular, ResPadrao!icm), CamposForn, 27
       
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    'Adiciona ao vetor os fornecedores cadastrados diretamente em DocEnt
    subQOpenRecordset2 ResPadrao, "SELECT * FROM DocEnt", Estatico
    While Not ResPadrao.EOF
        If IsNull(ResPadrao!cod_forn) Then
            'FOR para verificar se o nome já existe no vetor
            For x = 0 To CamposForn.UpperBound(1)
                If ResPadrao!fornecedor <> CamposForn(x, 2) Then
                    achei = False
                Else
                    achei = True
                    x = CamposForn.UpperBound(1)
                End If
            Next
            If Not achei Then
                subInsereRegistroCampos Array(ResPadrao!cod_forn, ResPadrao!fornecedor, ResPadrao!fornecedor), CamposForn, 2
            End If
        End If
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    'Grava tabela de FornClientes do Qualifin
    For x = 0 To CamposForn.UpperBound(1)
        'Pega a conta contabil do Fornecedor
        ContaRecDesp = ""
        ContaCusto = ""
        ContaProvAdiant = ""
        Pcr = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta,plco_cd_codreduzido FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposForn(x, 22) & "' or plco_cd_codreduzido='" & CamposForn(x, 23) & "' or plco_cd_codreduzido='" & CamposForn(x, 24) & "'", Estatico
        While Not ResPadrao.EOF
            If ResPadrao!plco_cd_codreduzido = CamposForn(x, 22) Then
               ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
            ElseIf ResPadrao!plco_cd_codreduzido = CamposForn(x, 23) Then
               ContaCusto = FunNulo(ResPadrao!plco_cd_conta)
            ElseIf ResPadrao!plco_cd_codreduzido = CamposForn(x, 24) Then
               ContaProvAdiant = FunNulo(ResPadrao!plco_cd_conta)
            End If
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close
        
        'Pega CR do Fornecedor
        SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & CamposForn(x, 25) & "'", Estatico
        If Not ResPadrao.EOF Then
            Pcr = FunNulo(ResPadrao!cere_cd_pcr)
        End If
        ResPadrao.Close
        
        'Grava o Fornecedor no Qualifin
        'Verificar se o registro já existe no QualiAdmFin
        XLT_SQL = "SELECT (SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_cgccpf = '" & CamposForn(x, 9) & "' and focl_tx_classe = 'F') as CGC," & _
                    "(SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_RazaoSocial = '" & FunTrataString(CamposForn(x, 2)) & "' and focl_tx_classe = 'F') as RAZAOSOCIAL," & _
                    "(SELECT focl_cd_forncli FROM fornclientes WHERE focl_tx_Fantasia = '" & FunTrataString((Mid(CamposForn(x, 1), 1, 20))) & "' and focl_tx_classe = 'F') as FANTASIA"
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If IsNull(ResPadrao!CGC) And IsNull(ResPadrao!RAZAOSOCIAL) And IsNull(ResPadrao!FANTASIA) Then
            ResPadrao.Close
            SubQOpenRecordset ResPadrao, "SELECT * FROM FornClientes WHERE focl_cd_forncli= -1", Dinamico
            ResPadrao.AddNew
    
            ResPadrao!focl_tx_classe = "F"
            ResPadrao!focl_tx_fantasia = (Mid(CamposForn(x, 1), 1, 20))
            ResPadrao!focl_tx_RazaoSocial = CamposForn(x, 2)
            ResPadrao!focl_tx_endereco = CamposForn(x, 3)
            ResPadrao!focl_tx_cidade = CamposForn(x, 4)
            ResPadrao!focl_tx_estado = CamposForn(x, 5)
            ResPadrao!focl_tx_cep = CamposForn(x, 6)
            ResPadrao!focl_tx_fone = CamposForn(x, 7)
            ResPadrao!focl_tx_fax = CamposForn(x, 8)
            ResPadrao!focl_tx_iestadual = CamposForn(x, 10)
            ResPadrao!focl_tx_contatoCom = CamposForn(x, 11)
            ResPadrao!focl_tx_ContatoFin = CamposForn(x, 12)
            If CamposForn(x, 13) <> "" Then
                ResPadrao!focl_tx_TipoPag = CamposForn(x, 13)
            End If
            
            If CamposForn(x, 14) = "2" Or Len(CamposForn(x, 9)) = 11 Then
                'Len(CamposForn(x, 9)) = 11 solicitado por Newton por existirem muitas p. fisicas cadastrado como juridica
                ResPadrao!focl_tx_tipo = "F"
                ResPadrao!focl_tx_cgccpf = Mid(CamposForn(x, 9), 1, 3) + "." + Mid(CamposForn(x, 9), 4, 3) + "." + Mid(CamposForn(x, 9), 7, 3) + "-" + Right(CamposForn(x, 9), 2)
            ElseIf CamposForn(x, 14) = "1" Or CamposForn(x, 14) = "" Then
                ResPadrao!focl_tx_tipo = "J"
                ResPadrao!focl_tx_cgccpf = Mid(CamposForn(x, 9), 1, 2) + "." + Mid(CamposForn(x, 9), 3, 3) + "." + Mid(CamposForn(x, 9), 6, 3) + "/" + Mid(CamposForn(x, 9), 9, 4) + "-" + Right(CamposForn(x, 9), 2)
            Else
                ResPadrao!focl_tx_tipo = "3"
                ResPadrao!focl_tx_cgccpf = Mid(CamposForn(x, 9), 1, 2) + "." + Mid(CamposForn(x, 9), 3, 3) + "." + Mid(CamposForn(x, 9), 6, 3) + "/" + Mid(CamposForn(x, 9), 9, 4) + "-" + Right(CamposForn(x, 9), 2)
            End If
            ResPadrao!focl_tx_Celular = CamposForn(x, 26)
            ResPadrao!focl_vl_Icms = CamposForn(x, 27)
        
            ResPadrao.Update
            subSetaVal CamposForn, x, 26, ResPadrao!focl_cd_forncli
            
            'Grava ISS Tabela DesImpForn
            If CamposForn(x, 15) <> "" And CamposForn(x, 15) > 0 And CodIss > 0 Then
                Sql = "INSERT INTO DesImpForn (focl_cd_forncli, desc_cd_desconto,desi_vl_percentual) " & _
                      "VALUES (" & CamposForn(x, 26) & "," & CodIss & "," & CamposForn(x, 15) & ")"
    
                Conexao.Execute Sql
            End If
        
            'Grava IRRF Tabela DesImpForn
            If CamposForn(x, 16) <> "" And CamposForn(x, 16) > 0 And CodIrrf > 0 Then
                Sql = "INSERT INTO DesImpForn (focl_cd_forncli, desc_cd_desconto,desi_vl_percentual) " & _
                      "VALUES (" & CamposForn(x, 26) & "," & CodIrrf & "," & FunTrataFloat(CamposForn(x, 15)) & ")"
    
                Conexao.Execute Sql
            End If
        ElseIf Not IsNull(ResPadrao!CGC) Then
            subSetaVal CamposForn, x, 26, ResPadrao!CGC
        ElseIf Not IsNull(ResPadrao!RAZAOSOCIAL) Then
            subSetaVal CamposForn, x, 26, ResPadrao!RAZAOSOCIAL
        ElseIf Not IsNull(ResPadrao!FANTASIA) Then
            subSetaVal CamposForn, x, 26, ResPadrao!FANTASIA
        End If
        ResPadrao.Close
        
        'Grava Tabela PlcCustosFornCli
        'Sql = "INSERT INTO PlccustoForncli (focl_cd_forncli, empr_cd_empresa,plco_cd_ContaRecDesp,plco_cd_ContaCusto,plco_cd_contaprovadiant,cere_cd_pcr) " & _
              "VALUES (" & CamposForn(x, 26) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "','" & FunNulo(ContaCusto) & "','" & FunNulo(ContaProvAdiant) & "','" & FunNulo(Pcr) & "')"
        'Conexao.Execute Sql
        'Verificar se já foi cadastrado
        XLT_SQL = "SELECT * FROM PlccustoForncli WHERE focl_cd_forncli=" & CamposForn(x, 26) & " AND empr_cd_empresa =" & XCodEmpresa & ""
        SubQOpenRecordset ResPadrao, XLT_SQL, Estatico
        If ResPadrao.EOF Then
            ResPadrao.AddNew
            ResPadrao!focl_cd_forncli = CamposForn(x, 26)
            ResPadrao!empr_cd_empresa = XCodEmpresa
            ResPadrao!plco_cd_ContaRecDesp = FunNulo(ContaRecDesp)
            ResPadrao!plco_cd_ContaCusto = FunNulo(ContaCusto)
            ResPadrao!plco_cd_contaprovadiant = FunNulo(ContaProvAdiant)
            ResPadrao!cere_cd_pcr = FunNulo(Pcr)
        End If
        ResPadrao.Update
        ResPadrao.Close
                      
        'Grava os dados do Banco do Fornecedor
        'subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco where codban = '" & CamposBanco(x, 0) & "'", Estatico
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco where codban = '" & CamposForn(x, 17) & "'", Estatico
        If CamposForn(x, 17) <> Empty Then
            'subQOpenRecordset2 ResPadrao, "SELECT * FROM Banco where numban = '" & CamposForn(x, 17) & "'", Estatico
            SubQOpenRecordset ResPadrao, "SELECT * FROM Bancos where banc_cd_codigo = '" & CamposForn(x, 17) & "'", Estatico
            If ResPadrao.EOF Then
                'Gravar os dados em Bancos
                Sql = "INSERT INTO Bancos(banc_cd_codigo,banc_tx_descricao)" & _
                      " VALUES (" & CamposForn(x, 17) & ",'" & CamposForn(x, 18) & "')"
                Conexao.Execute Sql
            End If
            'Gravar os dados em Banco Fornecedor
            Sql = "INSERT INTO BancoFornecedor(focl_cd_forncli,banc_cd_codigo,bafo_cd_agencia,bafo_nm_agencia,bafo_nr_conta,bafo_tx_padrao)" & _
                  " VALUES (" & CamposForn(x, 26) & "," & CamposForn(x, 17) & ",'" & CamposForn(x, 19) & "','" & CamposForn(x, 20) & "','" & CamposForn(x, 21) & "','S')"
            Conexao.Execute Sql

            ResPadrao.Close
        End If
    Next
    
    'Clientes - Jogar os dados no vetor, pois serão utilizados por outras tabelas
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Cliente", Estatico
    Cont = ResPadrao.RecordCount
    CamposCliente.ReDim 0, 0, 0, 15
            
    While Not ResPadrao.EOF
        'If Not XGB_PCAPI Then 'Não possui o CAPI
        '    subInsereRegistroCampos Array(ResPadrao!Codigo, ResPadrao!fantasia, ResPadrao!razao, ResPadrao!endereco, ResPadrao!Cidade, ResPadrao!estado, ResPadrao!cep, ResPadrao!fone, _
            ResPadrao!fax, ResPadrao!CGC, ResPadrao!inscricao, ResPadrao!Tipo, ResPadrao!conta, ResPadrao!conta_cus, ResPadrao!cr), CamposCliente, 14
        'Else
            subInsereRegistroCampos Array(ResPadrao!CODI_CLIE, Mid(ResPadrao!CLIE_APTO, 1, 20), ResPadrao!CLIE_APTO, ResPadrao!ENCO_APTO, ResPadrao!MUCO_APTO, ResPadrao!ESCO_APTO, _
            ResPadrao!CECO_APTO, ResPadrao!FOCO_APTO, ResPadrao!FOCO_APTO, ResPadrao!CPCL_APTO, "", ResPadrao!Tipo, "", "", ""), CamposCliente, 14
        'End If
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    'Adiciona ao vetor os Clientes cadastrados diretamente em DocSai
    subQOpenRecordset2 ResPadrao, "SELECT * FROM DocSai", Estatico
    While Not ResPadrao.EOF
        If IsNull(ResPadrao!cod_forn) Then
            For x = 0 To CamposCliente.UpperBound(1)
                If ResPadrao!fornecedor <> CamposCliente(x, 2) Then
                    achei = False
                Else
                    achei = True
                    x = CamposCliente.UpperBound(1)
                End If
            Next
            If Not achei Then
                subInsereRegistroCampos Array(ResPadrao!cod_forn, ResPadrao!fornecedor, ResPadrao!fornecedor), CamposCliente, 2
            End If
        End If
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    'Clientes
    PanMensagem.Caption = "Importando Clientes"
    For x = 0 To CamposCliente.UpperBound(1)
        'Pega a conta contabil do Cliente
        ContaRecDesp = ""
        ContaCusto = ""
        Pcr = ""
        SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta, plco_cd_codreduzido FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposCliente(x, 12) & "' or plco_cd_codreduzido='" & CamposCliente(x, 13) & "'", Estatico
        While Not ResPadrao.EOF
            If ResPadrao!plco_cd_codreduzido = CamposCliente(x, 12) Then
               ContaRecDesp = FunNulo(ResPadrao!plco_cd_conta)
            ElseIf ResPadrao!plco_cd_codreduzido = CamposCliente(x, 13) Then
               ContaCusto = FunNulo(ResPadrao!plco_cd_conta)
            End If
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close
        
        'Pega CR do Cliente
        SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & CamposCliente(x, 14) & "'", Estatico
        If Not ResPadrao.EOF Then
            Pcr = FunNulo(ResPadrao!cere_cd_pcr)
        End If
        ResPadrao.Close
        
        'Grava o Cliente no Qualifin
        SubQOpenRecordset ResPadrao, "SELECT * FROM FornClientes WHERE focl_cd_forncli= -1", Dinamico
        ResPadrao.AddNew


        ResPadrao!focl_tx_classe = "C"
        ResPadrao!focl_tx_fantasia = Mid(CamposCliente(x, 1), 1, 20)
        ResPadrao!focl_tx_RazaoSocial = CamposCliente(x, 2)
        ResPadrao!focl_tx_endereco = CamposCliente(x, 3)
        ResPadrao!focl_tx_cidade = CamposCliente(x, 4)
        ResPadrao!focl_tx_estado = CamposCliente(x, 5)
        ResPadrao!focl_tx_cep = CamposCliente(x, 6)
        ResPadrao!focl_tx_fone = CamposCliente(x, 7)
        ResPadrao!focl_tx_fax = CamposCliente(x, 8)
        ResPadrao!focl_tx_iestadual = CamposCliente(x, 10)
                    
        If CamposCliente(x, 11) = "2" Or Len(CamposCliente(x, 9)) = 11 Then
            'Len(CamposCliente(x, 9)) = 11 solicitado por Newton por existirem muitas p. fisicas cadastrado como juridica
            ResPadrao!focl_tx_tipo = "F"
            ResPadrao!focl_tx_cgccpf = Mid(CamposCliente(x, 9), 1, 3) + "." + Mid(CamposCliente(x, 9), 4, 3) + "." + Mid(CamposCliente(x, 9), 7, 3) + "-" + Right(CamposCliente(x, 9), 2)
        ElseIf CamposCliente(x, 11) = "1" Or CamposCliente(x, 11) = "" Then
            ResPadrao!focl_tx_tipo = "J"
            ResPadrao!focl_tx_cgccpf = Mid(CamposCliente(x, 9), 1, 2) + "." + Mid(CamposCliente(x, 9), 3, 3) + "." + Mid(CamposCliente(x, 9), 6, 3) + "/" + Mid(CamposCliente(x, 9), 9, 4) + "-" + Right(CamposCliente(x, 9), 2)
        End If
        
        ResPadrao.Update
        subSetaVal CamposCliente, x, 15, ResPadrao!focl_cd_forncli
        ResPadrao.MoveNext
        
        'Grava Tabela PlcCustosFornCli
        Sql = "INSERT INTO PlccustoForncli (focl_cd_forncli, empr_cd_empresa,plco_cd_ContaRecDesp,plco_cd_ContaCusto,cere_cd_pcr) " & _
              "VALUES (" & CamposCliente(x, 15) & "," & XCodEmpresa & ",'" & FunNulo(ContaRecDesp) & "','" & FunNulo(ContaCusto) & "','" & FunNulo(Pcr) & "')"

        Conexao.Execute Sql
    Next
    ResPadrao.Close

    '**********MOVIMENTAÇÃO************
    PanMensagem.Caption = "Importando Movimentação"

    CamposNF.ReDim 0, 0, 0, 16
    
    'CONTAS A RECEBER
    subQOpenRecordset2 ResPadrao, "SELECT * FROM Docsai", Estatico

    While Not ResPadrao.EOF
        For x = 0 To CamposTipoDoc.UpperBound(1)
            If ResPadrao!tipo_doc = CamposTipoDoc(x, 0) Then
                TipoDoc = CamposTipoDoc(x, 4)
                x = CamposTipoDoc.UpperBound(1)
            End If
        Next
        
        For x = 0 To CamposCliente.UpperBound(1)
            If ResPadrao!cod_forn = CamposCliente(x, 0) Or ResPadrao!fornecedor = CamposCliente(x, 2) Then
               codforn = CamposCliente(x, 15)
               x = CamposCliente.UpperBound(1)
            End If
        Next
            
        subInsereRegistroCampos Array(ResPadrao!Fatura, TipoDoc, ResPadrao!Status, codforn, ResPadrao!num_doc, ResPadrao!serie, _
        ResPadrao!Dt_entrada, ResPadrao!Dt_Emissao, ResPadrao!historico, ResPadrao!val_doc, ResPadrao!contabil, ResPadrao!Estorno, _
        ResPadrao!recibo, ResPadrao!cr, ResPadrao!conta), CamposNF, 14
        
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    'Grava tabela de NotasFiscais do Qualifin
    For x = 0 To CamposNF.UpperBound(1)
        CamposDistrib.ReDim 0, 0, 0, 5
        CamposDupl.ReDim 0, 0, 0, 15
        'subsubQOpenRecordset2 ResPadrao, "SELECT * FROM Distribu where num_doc = '" & CamposNF(x, 4) & "' and D_C = 'C'", Estatico
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Distribu where fatura = '" & CamposNF(x, 0) & "' and D_C = 'C'", Estatico
                            
        If ResPadrao.RecordCount > 1 Then
            Distribuir = "S"
        Else
            Distribuir = "N"
        End If
        
        If ResPadrao.EOF Then 'Implementado
            subInsereRegistroCampos Array(CamposNF(x, 0), CamposNF(x, 4), CamposNF(x, 13), CamposNF(x, 14), CamposNF(x, 9)), CamposDistrib, 4
        Else
            While Not ResPadrao.EOF
                subInsereRegistroCampos Array(ResPadrao!Fatura, ResPadrao!num_doc, ResPadrao!cr, ResPadrao!conta, ResPadrao!Valor), CamposDistrib, 4
                ResPadrao.MoveNext
            Wend
        End If
        ResPadrao.Close
        
        For y = 0 To CamposDistrib.UpperBound(1)
            SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposDistrib(y, 3) & "'", Estatico
            If Not ResPadrao.EOF Then
                subSetaVal CamposDistrib, y, 3, FunNulo(ResPadrao!plco_cd_conta)
            End If
            ResPadrao.Close
        Next
        
        For y = 0 To CamposDistrib.UpperBound(1)
            SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & CamposDistrib(y, 2) & "'", Estatico
            If Not ResPadrao.EOF Then
                subSetaVal CamposDistrib, y, 2, FunNulo(ResPadrao!cere_cd_pcr)
            End If
            ResPadrao.Close
        Next
                    
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Duplicat where mid(duplicata,1,6) = '" & CamposNF(x, 0) & "' and D_C = 'C'", Estatico
        If ResPadrao.EOF Then 'Não possui Duplicatas
            TipoFatura = 4
        ElseIf ResPadrao.RecordCount = 1 Then
            TipoFatura = 1
        ElseIf ResPadrao.RecordCount > 1 Then
            TipoFatura = 2
        End If
        
        While Not ResPadrao.EOF
            For y = 0 To CamposBanco.UpperBound(1)
                If CamposBanco(y, 5) = ResPadrao!banpag Then
                    XCCorrente = CamposBanco(y, 6)
                    y = CamposBanco.UpperBound(1)
                End If
            Next
            
            If ResPadrao!concilia = "#" Then
                XConcilia = ResPadrao!dt_pagto
            Else
                XConcilia = ""
            End If
            'gravar o código do Banco do Fornecedor
            If ResPadrao!tipo_pag = "3" Or ResPadrao!tipo_pag = "4" Or ResPadrao!tipo_pag = "5" Then
                For y = 0 To CamposForn.UpperBound(1)
                    If CamposForn(x, 4) = ResPadrao!cod_forn Then
                        XCCorrente = CamposForn(x, 5)
                    End If
                Next
            Else
                XBForn = ""
            End If
            subInsereRegistroCampos Array(Mid(ResPadrao!duplicata, 1, 6), Mid(ResPadrao!duplicata, 7, 1), _
            ResPadrao!descacre, ResPadrao!D_C, ResPadrao!Status, ResPadrao!dt_vencto, ResPadrao!dt_PP, ResPadrao!Valor, _
            XCCorrente, ResPadrao!tipo_pag, ResPadrao!dt_pagto, ResPadrao!doc_pag, ResPadrao!contabil, XConcilia, ResPadrao!Estorno), CamposDupl, 14
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close

        If TipoFatura <> 4 Then
            xNumFat = FunPegaGuardaUltimo("F")
        Else
            xNumFat = 0
        End If

        SubQOpenRecordset ResPadrao, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResPadrao.AddNew
        
        ResPadrao!tido_cd_tipodoc = CamposNF(x, 1)
        If CamposNF(x, 2) = "0" Then
            ResPadrao!nofi_tx_status = "P"
        ElseIf CamposNF(x, 2) = "1" Then
            ResPadrao!nofi_tx_status = "C"
        ElseIf CamposNF(x, 2) = "2" Then
            ResPadrao!nofi_tx_status = "R"
        End If
        ResPadrao!focl_cd_forncli = CamposNF(x, 3)
        ResPadrao!nofi_nr_documento = Trim(Mid(CamposNF(x, 4), 1, 14))
        ResPadrao!nofi_tx_serie = CamposNF(x, 5)
        ResPadrao!nofi_dt_entrada = CamposNF(x, 6)
        If CamposNF(x, 7) <> "" Then ResPadrao!nofi_dt_emissao = CamposNF(x, 7)
        ResPadrao!nofi_tx_historico = CamposNF(x, 8)
        ResPadrao!nofi_vl_valor = CamposNF(x, 9)
        If CamposNF(x, 10) = "#" Then ResPadrao!nofi_tx_contabil = "S"
        If CamposNF(x, 11) = "#" Then ResPadrao!nofi_tx_estorno = "S"
        ResPadrao!nofi_tx_controle = Trim(Mid(CamposNF(x, 12), 1, 14))
        ResPadrao!nofi_tx_tipomov = "E"
        ResPadrao!nofi_tx_distribuir = Distribuir
        ResPadrao!nofi_tx_tipofatura = TipoFatura
        ResPadrao!nofi_nr_fatura = xNumFat
        ResPadrao!empr_cd_empresa = XCodEmpresa
        
        ResPadrao.Update
        'subSetaVal CamposNF, x, 13, ResPadrao!nofi_cd_notafiscal
        'subSetaVal CamposNF, x, 14, ResPadrao!nofi_nr_fatura
        subSetaVal CamposNF, x, 15, ResPadrao!nofi_cd_notafiscal
        subSetaVal CamposNF, x, 16, ResPadrao!nofi_nr_fatura
        ResPadrao.Close
        
        'Grava Tabela Distribuição
        If CamposDistrib(0, 0) <> Empty Then
            For y = 0 To CamposDistrib.UpperBound(1)
                Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                        " VALUES ('" & CamposDistrib(y, 2) & "','" & CamposDistrib(y, 3) & "'," & FunTrataFloat(CamposDistrib(y, 4)) & "," & CamposNF(x, 15) & ")"
                Conexao.Execute Sql
            Next
        End If
        
        'Grava Tabela DescontosNF
        subQOpenRecordset2 ResPadrao, "SELECT * FROM DescFat where fatura = '" & CamposNF(x, 0) & "' and D_C = 'C'", Estatico

        While Not ResPadrao.EOF
            For y = 0 To CamposDesc.UpperBound(1)
                'If CamposDesc(y, 4) = ResPadrao!Codigo Then
                If CamposDesc(y, 0) = ResPadrao!Codigo Then
                    XDesc = CamposDesc(y, 5)
                    y = CamposDesc.UpperBound(1)
                End If
            Next
            Sql = "INSERT INTO DescontosNF(desc_cd desconto,deen_dt prevrecolhimento,deen_dt_recolhimento,deen_nr_darfdam,deen_vl_valor,deen_nr_fatura)" & _
                    " VALUES (" & XDesc & "," & FunNuloData(ResPadrao!dt_prevrec, NomeSgbd) & "," & FunNuloData(ResPadrao!dt_recolhe, NomeSgbd) & ",'" & ResPadrao!darf_dam & "'," & FunTrataFloat(ResPadrao!Valor) & "," & CamposNF(x, 16) & ")"
            Conexao.Execute Sql
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close
        
        'Grava Tabela de Duplicatas
        If CamposDupl(0, 0) <> Empty Then
            For y = 0 To CamposDupl.UpperBound(1)
                If CamposDupl(y, 2) = "" Then 'Se preenchido é um descacresc
                    SubQOpenRecordset ResPadrao, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata= -1", Dinamico
                    ResPadrao.AddNew
                        
                    ResPadrao!dupl_nr_duplicata = CamposDupl(y, 1)
                    ResPadrao!dupl_tx_debcred = CamposDupl(y, 3)
                    If CamposDupl(y, 4) = "0" Then
                        ResPadrao!dupl_tx_status = "P"
                    ElseIf CamposDupl(y, 4) = "1" Then
                        ResPadrao!dupl_tx_status = "C"
                    ElseIf CamposDupl(y, 4) = "2" Then
                        ResPadrao!dupl_tx_status = "R"
                        ResPadrao!dupl_dt_pagrec = CamposDupl(y, 10)
                        If CamposDupl(y, 11) <> "" Then
                            ResPadrao!dupl_tx_DocPagRec = CamposDupl(y, 11)
                        Else
                            ResPadrao!dupl_tx_DocPagRec = Format(CStr(FunPegaGuardaUltimo("PR")), "A00000")
                        End If
                    End If
                    ResPadrao!dupl_dt_vencimento = CamposDupl(y, 5)
                    If CamposDupl(y, 6) <> "" Then
                        ResPadrao!dupl_dt_ProcPagamento = CamposDupl(y, 6)
                    End If
                    If CamposDupl(y, 14) = "#" Or CamposDupl(y, 14) = "X" Then 'Estorno
                        ResPadrao!dupl_tx_Estorno = "S"
                    End If
                    ResPadrao!dupl_vl_valor = CamposDupl(y, 7)
                    If CamposDupl(y, 8) <> "" Then ResPadrao!coco_cd_codigo = CamposDupl(y, 8)
                    ResPadrao!dupl_tx_TipoPagRec = CamposDupl(y, 9)
                    If CamposDupl(y, 12) = "#" Then ResPadrao!dupl_tx_exportacontabilidade = "S"
                    If CamposDupl(y, 13) = "1" Then
                        ResPadrao!dupl_dt_concilia = CamposDupl(y, 10)
                    End If
                    ResPadrao!dupl_nr_fatura = CamposNF(x, 16)
                    
                    ResPadrao.Update
                    'subSetaVal CamposDupl, y, 13, ResPadrao!dupl_cd_duplicata
                    subSetaVal CamposDupl, y, 15, ResPadrao!dupl_cd_duplicata
                    XLL_CODDUPL = ResPadrao!dupl_cd_duplicata
                    
                    '****CONTABILIDADE****
                    If ResPadrao!dupl_tx_status = "R" Then
                        XLI_EMPRESATEMP = PCodEmpresa
                        DatEmpresas.Recordset.Bookmark = CboEmpresas.SelectedItem
                        PCodEmpresa = DatEmpresas.Recordset.Fields!empr_cd_empresa
                        SubContabilizarParcela ResPadrao!dupl_cd_duplicata, ResPadrao!dupl_dt_pagrec, False
                        PCodEmpresa = XLI_EMPRESATEMP
                    End If
                    '*********************
                    ResPadrao.Close
                Else
                    'Gravar a Tabela DuplDescAcresc
                    For j = 0 To CamposDescAcresc.UpperBound(1)
                        If CamposDescAcresc(j, 0) = CamposDupl(y, 2) Then
                            XLI_DESCACRESC = CamposDescAcresc(j, 5)
                            j = CamposDescAcresc.UpperBound(1)
                        End If
                    Next
                    
                    Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                            " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(CamposDupl(y, 7)) & ")"
                    Conexao.Execute Sql
                End If
            Next
        End If
                                
        'Limpar Vetores
        If CamposDistrib(0, 0) <> Empty Then
            For y = 0 To CamposDupl.UpperBound(1)
                CamposDistrib.Clear
            Next
        End If

        If CamposDupl(0, 0) <> Empty Then
            For y = 0 To CamposDupl.UpperBound(1)
                CamposDupl.Clear
            Next
        End If
    Next
    
    'CONTAS A PAGAR
    CamposNFE.ReDim 0, 0, 0, 16
    
    subQOpenRecordset2 ResPadrao, "SELECT * FROM DocEnt", Estatico

    While Not ResPadrao.EOF
        For x = 0 To CamposTipoDoc.UpperBound(1)
            If ResPadrao!tipo_doc = CamposTipoDoc(x, 0) Then
                TipoDoc = CamposTipoDoc(x, 4)
                x = CamposTipoDoc.UpperBound(1)
            End If
        Next
        
        For x = 0 To CamposForn.UpperBound(1)
            If ResPadrao!cod_forn = CamposForn(x, 0) Or ResPadrao!fornecedor = CamposForn(x, 2) Then
               codforn = CamposForn(x, 26)
               x = CamposForn.UpperBound(1)
            End If
        Next
            
        subInsereRegistroCampos Array(ResPadrao!Fatura, TipoDoc, ResPadrao!Status, codforn, ResPadrao!num_doc, ResPadrao!serie, _
        ResPadrao!Dt_entrada, ResPadrao!Dt_Emissao, ResPadrao!historico, ResPadrao!val_doc, ResPadrao!contabil, ResPadrao!Estorno, _
        ResPadrao!recibo, ResPadrao!cr, ResPadrao!conta), CamposNFE, 14
        
        ResPadrao.MoveNext
    Wend
    ResPadrao.Close
    
    'Grava Entradas tabela de NotasFiscais do Qualifin
    For x = 0 To CamposNFE.UpperBound(1)
        CamposDistrib.ReDim 0, 0, 0, 5
        CamposDupl.ReDim 0, 0, 0, 16
                    
        'subsubQOpenRecordset2 ResPadrao, "SELECT * FROM Distribu where num_doc = '" & CamposNFE(x, 4) & "' and D_C = 'D'", Estatico
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Distribu where fatura = '" & CamposNFE(x, 0) & "' and D_C = 'D'", Estatico
                            
        If ResPadrao.RecordCount > 1 Then
            Distribuir = "S"
        Else
            Distribuir = "N"
        End If
        
        If ResPadrao.EOF Then 'Implementado
            subInsereRegistroCampos Array(CamposNFE(x, 0), CamposNFE(x, 4), CamposNFE(x, 13), CamposNFE(x, 14), CamposNFE(x, 9)), CamposDistrib, 4
        Else
            While Not ResPadrao.EOF
                subInsereRegistroCampos Array(ResPadrao!Fatura, ResPadrao!num_doc, ResPadrao!cr, ResPadrao!conta, ResPadrao!Valor), CamposDistrib, 4
                ResPadrao.MoveNext
            Wend
        End If
        
        ResPadrao.Close

        For y = 0 To CamposDistrib.UpperBound(1)
            SubQOpenRecordset ResPadrao, "SELECT plco_cd_conta FROM PlanoContas WHERE plco_cd_codreduzido='" & CamposDistrib(y, 3) & "'", Estatico
            If Not ResPadrao.EOF Then
                subSetaVal CamposDistrib, y, 3, FunNulo(ResPadrao!plco_cd_conta)
            End If
            ResPadrao.Close
        Next
        
        For y = 0 To CamposDistrib.UpperBound(1)
            SubQOpenRecordset ResPadrao, "SELECT cere_cd_pcr FROM CentroResultados WHERE cere_cd_controleImp='" & CamposDistrib(y, 2) & "'", Estatico
            If Not ResPadrao.EOF Then
                subSetaVal CamposDistrib, y, 2, FunNulo(ResPadrao!cere_cd_pcr)
            End If
            ResPadrao.Close
        Next
        
        subQOpenRecordset2 ResPadrao, "SELECT * FROM Duplicat where mid(duplicata,1,6) = '" & CamposNFE(x, 0) & "' and D_C = 'D'", Estatico
        If ResPadrao.EOF Then 'Não possui Duplicatas
            TipoFatura = 4
        ElseIf ResPadrao.RecordCount = 1 Then
            TipoFatura = 1
        ElseIf ResPadrao.RecordCount > 1 Then
            TipoFatura = 2
        End If
        
        While Not ResPadrao.EOF
            For y = 0 To CamposBanco.UpperBound(1)
                If CamposBanco(y, 5) = ResPadrao!banpag Then
                    XCCorrente = CamposBanco(y, 6)
                    y = CamposBanco.UpperBound(1)
                End If
            Next
            
            If ResPadrao!concilia = "#" Then
                XConcilia = ResPadrao!dt_pagto
            Else
                XConcilia = ""
            End If
            'gravar o código do Banco do Fornecedor
            If ResPadrao!tipo_pag = "3" Or ResPadrao!tipo_pag = "4" Or ResPadrao!tipo_pag = "5" Then
                For y = 0 To CamposForn.UpperBound(1)
                    If CamposForn(x, 4) = ResPadrao!cod_forn Then
                        XCCorrente = CamposForn(x, 5)
                    End If
                Next
            Else
                XBForn = ""
            End If
            subInsereRegistroCampos Array(Mid(ResPadrao!duplicata, 1, 6), Mid(ResPadrao!duplicata, 7, 1), ResPadrao!descacre, ResPadrao!D_C, ResPadrao!Status, ResPadrao!dt_vencto, ResPadrao!dt_PP, ResPadrao!Valor, _
            XCCorrente, ResPadrao!tipo_pag, ResPadrao!dt_pagto, ResPadrao!doc_pag, ResPadrao!contabil, XConcilia, ResPadrao!Estorno), CamposDupl, 14
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close

        If TipoFatura <> 4 Then
            xNumFat = FunPegaGuardaUltimo("F")
        Else
            xNumFat = 0
        End If

        SubQOpenRecordset ResPadrao, "SELECT * FROM NotasFiscais WHERE nofi_cd_notafiscal= -1", Dinamico
        ResPadrao.AddNew
        
        ResPadrao!tido_cd_tipodoc = CamposNFE(x, 1)
        If CamposNFE(x, 2) = "0" Then
            ResPadrao!nofi_tx_status = "P"
        ElseIf CamposNFE(x, 2) = "1" Then
            ResPadrao!nofi_tx_status = "C"
        ElseIf CamposNFE(x, 2) = "2" Then
            ResPadrao!nofi_tx_status = "R"
        End If
        ResPadrao!focl_cd_forncli = CamposNFE(x, 3)
        ResPadrao!nofi_nr_documento = Trim(Mid(CamposNFE(x, 4), 1, 14))
        ResPadrao!nofi_tx_serie = CamposNFE(x, 5)
        ResPadrao!nofi_dt_entrada = CamposNFE(x, 6)
        If CamposNFE(x, 7) <> "" Then ResPadrao!nofi_dt_emissao = CamposNFE(x, 7)
        ResPadrao!nofi_tx_historico = CamposNFE(x, 8)
        ResPadrao!nofi_vl_valor = CamposNFE(x, 9)
        If CamposNFE(x, 10) = "#" Then ResPadrao!nofi_tx_contabil = "S"
        If CamposNFE(x, 11) = "#" Then ResPadrao!nofi_tx_estorno = "S"
        ResPadrao!nofi_tx_controle = Trim(Mid(CamposNFE(x, 12), 1, 14))
        ResPadrao!nofi_tx_tipomov = "S"
        ResPadrao!nofi_tx_distribuir = Distribuir
        ResPadrao!nofi_tx_tipofatura = TipoFatura
        ResPadrao!nofi_nr_fatura = xNumFat
        ResPadrao!empr_cd_empresa = XCodEmpresa
        
        ResPadrao.Update
        'subSetaVal CamposNFE, x, 13, ResPadrao!nofi_cd_notafiscal
        'subSetaVal CamposNFE, x, 14, ResPadrao!nofi_nr_fatura
        subSetaVal CamposNFE, x, 15, ResPadrao!nofi_cd_notafiscal
        subSetaVal CamposNFE, x, 16, ResPadrao!nofi_nr_fatura
        ResPadrao.Close
        
        'Grava Tabela Distribuição
        If CamposDistrib(0, 0) <> Empty Then
            For y = 0 To CamposDistrib.UpperBound(1)
                Sql = "INSERT INTO Distribuicao(cere_cd_pcr,plco_cd_conta,dist_vl_valor,nofi_cd_notafiscal)" & _
                        " VALUES ('" & CamposDistrib(y, 2) & "','" & CamposDistrib(y, 3) & "'," & FunTrataFloat(CamposDistrib(y, 4)) & "," & CamposNFE(x, 15) & ")"
                Conexao.Execute Sql
            Next
        End If
                    
        'Grava Tabela DescontosNF
        subQOpenRecordset2 ResPadrao, "SELECT * FROM DescFat where fatura = '" & CamposNFE(x, 0) & "' and D_C = 'D'", Estatico
        While Not ResPadrao.EOF
            For y = 0 To CamposDesc.UpperBound(1)
                'If CamposDesc(y, 4) = ResPadrao!Codigo Then
                If CamposDesc(y, 0) = ResPadrao!Codigo Then
                    XDesc = CamposDesc(y, 5)
                    y = CamposDesc.UpperBound(1)
                End If
            Next
            'Sql = "INSERT INTO DescontosNF(desc_cd_desconto,deen_dt_prevrecolhimento,deen_dt_recolhimento,deen_nr_darfdam,deen_vl_valor,deen_nr_fatura)" & _
                    " VALUES (" & XDesc & "," & FunNuloData(ResPadrao!dt_prevrec, NomeSgbd) & "," & FunNuloData(ResPadrao!dt_recolhe, NomeSgbd) & ",'" & ResPadrao!darf_dam & "'," & FunTrataFloat(ResPadrao!Valor) & "," & CamposNFE(x, 13) & ")"
            Sql = "INSERT INTO DescontosNF(desc_cd_desconto,deen_dt_prevrecolhimento,deen_dt_recolhimento,deen_nr_darfdam,deen_vl_valor,deen_nr_fatura)" & _
                    " VALUES (" & XDesc & "," & FunNuloData(ResPadrao!dt_prevrec, NomeSgbd) & "," & FunNuloData(ResPadrao!dt_recolhe, NomeSgbd) & ",'" & ResPadrao!darf_dam & "'," & FunTrataFloat(ResPadrao!Valor) & "," & CamposNFE(x, 16) & ")"
            Conexao.Execute Sql
            ResPadrao.MoveNext
        Wend
        ResPadrao.Close

        'Grava Tabela de Duplicatas
        If CamposDupl(0, 0) <> Empty Then
            For y = 0 To CamposDupl.UpperBound(1)
                If CamposDupl(y, 2) = "" Then 'Se preenchido é um descacresc
                    SubQOpenRecordset ResPadrao, "SELECT * FROM Duplicatas WHERE dupl_cd_duplicata= -1", Dinamico
                    ResPadrao.AddNew
                        
                    ResPadrao!dupl_nr_duplicata = CamposDupl(y, 1)
                    ResPadrao!dupl_tx_debcred = CamposDupl(y, 3)
                    If CamposDupl(y, 4) = "0" Then
                        ResPadrao!dupl_tx_status = "P"
                    ElseIf CamposDupl(y, 4) = "1" Then
                        ResPadrao!dupl_tx_status = "C"
                    ElseIf CamposDupl(y, 4) = "2" Then
                        ResPadrao!dupl_tx_status = "R"
                    End If
                    ResPadrao!dupl_dt_vencimento = CamposDupl(y, 5)
                    If CamposDupl(y, 6) <> "" Then
                        ResPadrao!dupl_dt_ProcPagamento = CamposDupl(y, 6)
                    End If
                    If CamposDupl(y, 14) = "#" Or CamposDupl(y, 14) = "X" Then 'Estorno
                        ResPadrao!dupl_vl_valor = CamposDupl(y, 7)
                        ResPadrao!dupl_tx_Estorno = "S"
                    Else
                        ResPadrao!dupl_vl_valor = (CDbl(CamposDupl(y, 7)) * -1)
                    End If
                    If CamposDupl(y, 8) <> "" Then ResPadrao!coco_cd_codigo = CamposDupl(y, 8)
                    ResPadrao!dupl_tx_TipoPagRec = CamposDupl(y, 9)
                    If CamposDupl(y, 10) <> "" Then
                        ResPadrao!dupl_dt_pagrec = CamposDupl(y, 10)
                    End If
                    ResPadrao!dupl_tx_DocPagRec = CamposDupl(y, 11)
                    If CamposDupl(y, 12) = "#" Then ResPadrao!dupl_tx_exportacontabilidade = "S"
                    If CamposDupl(y, 13) = "1" Then
                        ResPadrao!dupl_dt_concilia = CamposDupl(y, 10)
                    End If
                    ResPadrao!dupl_nr_fatura = CamposNFE(x, 16)
                    
                    ResPadrao.Update
                    'subSetaVal CamposDupl, y, 13, ResPadrao!dupl_cd_duplicata
                    subSetaVal CamposDupl, y, 15, ResPadrao!dupl_cd_duplicata
                    XLL_CODDUPL = ResPadrao!dupl_cd_duplicata
                    
                    '****CONTABILIDADE****
                    If ResPadrao!dupl_tx_status = "R" Then
                        XLI_EMPRESATEMP = PCodEmpresa
                        DatEmpresas.Recordset.Bookmark = CboEmpresas.SelectedItem
                        PCodEmpresa = DatEmpresas.Recordset.Fields!empr_cd_empresa
                        SubContabilizarParcela ResPadrao!dupl_cd_duplicata, ResPadrao!dupl_dt_pagrec, False
                        PCodEmpresa = XLI_EMPRESATEMP
                    End If
                    '*********************
                    ResPadrao.Close
                Else
                    'Gravar a Tabela DuplDescAcresc
                    For j = 0 To CamposDescAcresc.UpperBound(1)
                        If CamposDescAcresc(j, 0) = CamposDupl(y, 2) Then
                            XLI_DESCACRESC = CamposDescAcresc(j, 5)
                            j = CamposDescAcresc.UpperBound(1)
                        End If
                    Next
                    
                    Sql = "INSERT INTO DuplDescAcresc(dupl_cd_Duplicata,deac_cd_DescAcresc,dude_vl_DescAcresc)" & _
                            " VALUES (" & XLL_CODDUPL & "," & XLI_DESCACRESC & "," & FunTrataFloat(CamposDupl(y, 7)) & ")"
                    Conexao.Execute Sql
                End If
            Next
        End If
             
        'Limpar Vetores
        If CamposDistrib(0, 0) <> Empty Then
            For y = 0 To CamposDupl.UpperBound(1)
                CamposDistrib.Clear
            Next
        End If

        If CamposDupl(0, 0) <> Empty Then
            For y = 0 To CamposDupl.UpperBound(1)
                CamposDupl.Clear
            Next
        End If
    Next
    PanMensagem.Caption = "Importação Realizada com Sucesso!"
    
    'Recarrega combo de empresas excluindo a que já foi importada
    If XLT_EMPRESAS = "" Then
        XLT_EMPRESAS = "empr_cd_empresa <> " & DatEmpresas.Recordset.Fields!empr_cd_empresa
    Else
        XLT_EMPRESAS = XLT_EMPRESAS & " or empr_cd_empresa <> " & DatEmpresas.Recordset.Fields!empr_cd_empresa
    End If
    subConectarControleDadosNV DatEmpresas, "SELECT * FROM Empresas WHERE " & XLT_EMPRESAS, Estatico
    PanEmpresas.Visible = True
    'XLB_IMPORTOU
    
    CamposForn.Clear
    CamposCliente.Clear
    CamposBanco.Clear
    CamposDesc.Clear
    CamposImp.Clear
    CamposDescAcresc.Clear
    CamposDistrib.Clear
    CamposDupl.Clear
    CamposNF.Clear
    CamposNFE.Clear
    
    CmdDesistir.Caption = "&Sair"
End Sub

Private Sub CmdDesistir_Click()
    Unload Me
End Sub



Private Sub CmdProcuraBD_Click()
    Dim GuardaCaminho As String
    DlgAbrirFigura.Action = 1
    GuardaCaminho = TxtArquivoBD.Caption
    If DlgAbrirFigura.FileName <> "" Then
        GuardaCaminho = DlgAbrirFigura.FileName
    End If
        
    'If UCase$(Mid(GuardaCaminho, (Len(GuardaCaminho) - 11), 12)) = "QUALIFIN.MDB" Then
        TxtArquivoBD.Caption = GuardaCaminho
    'End If

    ConexaoMfin.Provider = "Microsoft.Jet.OLEDB.4.0"
    'ConexaoMfin.Open App.Path & "\mfin.mdb", "admin", ""
    ConexaoMfin.Open GuardaCaminho, "admin", ""

    CmdContinua.Enabled = True
End Sub





Private Sub Form_Load()
    MskPlanoC.Mask = ""
    MskPlanoC.Text = ""
    MskPlanoC.Mask = pPlanoCmascara
    
    MskPcr.Mask = ""
    MskPcr.Text = ""
    MskPcr.Mask = pPCRmascara

End Sub








