VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelFaturamentoNew 
   Caption         =   "Novo Relatorio de Faturamento - Base Competência"
   ClientHeight    =   10995
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   10995
   ScaleWidth      =   9600
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrmRelFaturamento 
      Height          =   10455
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9495
      Begin VB.Frame FrmFornecedor 
         Height          =   1815
         Left            =   120
         TabIndex        =   54
         Top             =   2100
         Width           =   9255
         Begin MSDataListLib.DataCombo CboFornecedor 
            Bindings        =   "FrmRelFaturamentoNew.frx":0000
            DataSource      =   "DatFornecedor"
            Height          =   315
            Left            =   1440
            TabIndex        =   55
            Top             =   240
            Width           =   7350
            _ExtentX        =   12965
            _ExtentY        =   556
            _Version        =   393216
            MatchEntry      =   -1  'True
            Style           =   2
            ListField       =   "focl_tx_RazaoSocial"
            BoundColumn     =   "focl_cd_FornCli"
            Text            =   ""
         End
         Begin Threed.SSCommand CmdLimpar 
            Height          =   330
            Left            =   8880
            TabIndex        =   56
            Top             =   240
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelFaturamentoNew.frx":001C
            Picture         =   "FrmRelFaturamentoNew.frx":046E
         End
         Begin MSDataListLib.DataCombo CboPcr 
            Bindings        =   "FrmRelFaturamentoNew.frx":0580
            Height          =   330
            Left            =   2400
            TabIndex        =   57
            Top             =   1320
            Width           =   6390
            _ExtentX        =   11271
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
            Left            =   8880
            TabIndex        =   58
            Top             =   1320
            Width           =   315
            _Version        =   65536
            _ExtentX        =   556
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelFaturamentoNew.frx":0595
            Picture         =   "FrmRelFaturamentoNew.frx":05B1
         End
         Begin MSMask.MaskEdBox MskPcr 
            Height          =   330
            Left            =   1440
            TabIndex        =   59
            Top             =   1320
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   20
            PromptChar      =   " "
         End
         Begin MSMask.MaskEdBox mskRaizCNPJ 
            Height          =   330
            Left            =   1440
            TabIndex        =   60
            Top             =   720
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   10
            Mask            =   "##.###.###"
            PromptChar      =   " "
         End
         Begin VB.Label LblFornecedor 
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
            TabIndex        =   63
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
            TabIndex        =   62
            Top             =   1320
            Width           =   1335
         End
         Begin VB.Label lblRaizCNPJ 
            Caption         =   "Raiz do CNPJ:"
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
            Left            =   120
            TabIndex        =   61
            Top             =   720
            Width           =   1335
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Pagamento"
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
         Left            =   120
         TabIndex        =   49
         Top             =   1335
         Width           =   4575
         Begin MSComCtl2.DTPicker DtpFimPagamento 
            Height          =   315
            Left            =   2880
            TabIndex        =   50
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   101318657
            CurrentDate     =   37459
         End
         Begin MSComCtl2.DTPicker DtpInicioPagamento 
            Height          =   315
            Left            =   720
            TabIndex        =   51
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   211877889
            CurrentDate     =   37459
         End
         Begin VB.Label Label2 
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2400
            TabIndex        =   53
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label3 
            Caption         =   "Início:"
            Height          =   255
            Left            =   120
            TabIndex        =   52
            Top             =   240
            Width           =   615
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
         Height          =   735
         Left            =   4800
         TabIndex        =   46
         Top             =   1335
         Width           =   4575
         Begin VB.OptionButton optCliente 
            Caption         =   "Cliente"
            Height          =   255
            Left            =   750
            TabIndex        =   48
            Top             =   240
            Width           =   795
         End
         Begin VB.OptionButton OptCentrodecusto 
            Caption         =   "Centro de Custo"
            Height          =   315
            Left            =   2880
            TabIndex        =   47
            Top             =   240
            Value           =   -1  'True
            Width           =   1455
         End
      End
      Begin VB.Frame Frame6 
         Height          =   615
         Left            =   6360
         TabIndex        =   44
         Top             =   7080
         Width           =   3015
         Begin VB.CheckBox chkAgruparCentroCusto 
            Caption         =   "Agrupar por Centro de Custo"
            Height          =   375
            Left            =   120
            TabIndex        =   45
            Top             =   120
            Width           =   2655
         End
      End
      Begin VB.Frame FrameOrdem 
         Caption         =   "Ordenar Por"
         Enabled         =   0   'False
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
         Left            =   120
         TabIndex        =   41
         Top             =   9105
         Width           =   9255
         Begin VB.OptionButton optOrdCodEstruturado 
            Caption         =   "Código Estruturado do Centro de Custo"
            Enabled         =   0   'False
            Height          =   195
            Left            =   5400
            TabIndex        =   43
            Top             =   300
            Width           =   3375
         End
         Begin VB.OptionButton optOrdDescricaoCR 
            Caption         =   "Descrição do Centro de Custo"
            Enabled         =   0   'False
            Height          =   195
            Left            =   1320
            TabIndex        =   42
            Top             =   360
            Value           =   -1  'True
            Width           =   2655
         End
      End
      Begin VB.Frame Frame7 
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
         Height          =   1095
         Left            =   4800
         TabIndex        =   35
         Top             =   120
         Width           =   4575
         Begin VB.CheckBox ChkApenaValorBruto 
            Caption         =   "Apenas Valor Bruto"
            Height          =   255
            Left            =   720
            TabIndex        =   36
            Top             =   720
            Width           =   1935
         End
         Begin MSComCtl2.DTPicker dtpFimEmissao 
            Height          =   315
            Left            =   2880
            TabIndex        =   37
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   101122049
            CurrentDate     =   37459
         End
         Begin MSComCtl2.DTPicker dtpInicioEmissao 
            Height          =   315
            Left            =   720
            TabIndex        =   38
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   101122049
            CurrentDate     =   37459
         End
         Begin VB.Label Label4 
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2400
            TabIndex        =   40
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Início:"
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   240
            Width           =   615
         End
      End
      Begin VB.Frame Frame8 
         Height          =   1250
         Left            =   120
         TabIndex        =   28
         Top             =   7755
         Width           =   9255
         Begin MSDataListLib.DataCombo CboFilial 
            Bindings        =   "FrmRelFaturamentoNew.frx":06C3
            DataSource      =   "DatFilial"
            Height          =   315
            Left            =   1320
            TabIndex        =   29
            Top             =   240
            Width           =   7320
            _ExtentX        =   12912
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
            Left            =   8760
            TabIndex        =   30
            Top             =   240
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   582
            _StockProps     =   78
            MouseIcon       =   "FrmRelFaturamentoNew.frx":06DB
            Picture         =   "FrmRelFaturamentoNew.frx":0B2D
         End
         Begin Threed.SSCommand CmdLimparIdentif 
            Height          =   315
            Left            =   8760
            TabIndex        =   31
            Top             =   735
            Width           =   360
            _Version        =   65536
            _ExtentX        =   635
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelFaturamentoNew.frx":0C3F
            Picture         =   "FrmRelFaturamentoNew.frx":1091
         End
         Begin MSDataListLib.DataCombo CboIdentificador 
            Bindings        =   "FrmRelFaturamentoNew.frx":11A3
            Height          =   315
            Left            =   1320
            TabIndex        =   32
            Top             =   720
            Width           =   7320
            _ExtentX        =   12912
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
         Begin VB.Label Label6 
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
            Height          =   380
            Left            =   720
            TabIndex        =   34
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label1 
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
            Left            =   120
            TabIndex        =   33
            Top             =   720
            Width           =   1095
         End
      End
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
         Left            =   120
         TabIndex        =   25
         Top             =   3960
         Width           =   9270
         Begin VB.ListBox lsbEmpresas 
            Height          =   960
            Left            =   120
            Style           =   1  'Checkbox
            TabIndex        =   27
            Top             =   550
            Width           =   9045
         End
         Begin VB.CheckBox ChkSelecionarEmpresas 
            Caption         =   "Selecionar todas"
            Height          =   255
            Left            =   160
            TabIndex        =   26
            Top             =   240
            Width           =   2415
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Tipo de Contrato:"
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
         Left            =   5640
         TabIndex        =   23
         Top             =   5640
         Width           =   3735
         Begin VB.ComboBox CboTipoContrato 
            Height          =   315
            ItemData        =   "FrmRelFaturamentoNew.frx":11C2
            Left            =   120
            List            =   "FrmRelFaturamentoNew.frx":11D8
            Style           =   2  'Dropdown List
            TabIndex        =   24
            Top             =   240
            Width           =   3375
         End
      End
      Begin VB.Frame FrmPeriodo 
         Caption         =   "Competência"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   120
         TabIndex        =   18
         Top             =   120
         Width           =   4575
         Begin MSComCtl2.DTPicker dtPFim 
            Height          =   315
            Left            =   2880
            TabIndex        =   19
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   101253121
            CurrentDate     =   37459
         End
         Begin MSComCtl2.DTPicker dtPInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   20
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            DateIsNull      =   -1  'True
            Format          =   211222529
            CurrentDate     =   37459
         End
         Begin VB.Label LblDtFim 
            Caption         =   "Fim:"
            Height          =   255
            Left            =   2400
            TabIndex        =   22
            Top             =   240
            Width           =   615
         End
         Begin VB.Label LblDtInicio 
            Caption         =   "Início:"
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   240
            Width           =   615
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
         Left            =   120
         TabIndex        =   13
         Top             =   5760
         Width           =   5415
         Begin VB.CheckBox ChkCancelado 
            Caption         =   "Cancelado"
            Height          =   255
            Left            =   4080
            TabIndex        =   17
            Top             =   240
            Width           =   1095
         End
         Begin VB.CheckBox ChkRealizado 
            Caption         =   "Realizado"
            Height          =   255
            Left            =   2880
            TabIndex        =   16
            Top             =   240
            Width           =   1215
         End
         Begin VB.CheckBox ChkCompromissado 
            Caption         =   "Compromissado"
            Height          =   255
            Left            =   1200
            TabIndex        =   15
            Top             =   240
            Width           =   1575
         End
         Begin VB.CheckBox ChkPrevisto 
            Caption         =   "Previsto"
            Height          =   255
            Left            =   120
            TabIndex        =   14
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame1 
         Height          =   1215
         Left            =   120
         TabIndex        =   9
         Top             =   6480
         Width           =   3015
         Begin VB.CheckBox chkTotalMes 
            Caption         =   "Exibir Total por mês"
            Height          =   375
            Left            =   360
            TabIndex        =   12
            Top             =   240
            Width           =   1815
         End
         Begin VB.OptionButton optAnalitico 
            Caption         =   "Analítico"
            Height          =   195
            Left            =   360
            TabIndex        =   11
            Top             =   720
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton optSintetico 
            Caption         =   "Sintético"
            Height          =   255
            Left            =   1800
            TabIndex        =   10
            Top             =   720
            Width           =   1095
         End
      End
      Begin VB.Frame Frame2 
         Height          =   615
         Left            =   3240
         TabIndex        =   7
         Top             =   6480
         Width           =   3015
         Begin VB.CheckBox ChkAgrupamento 
            Caption         =   "Agrupar por Estado"
            Height          =   375
            Left            =   120
            TabIndex        =   8
            Top             =   120
            Width           =   1815
         End
      End
      Begin VB.Frame Frame3 
         Height          =   615
         Left            =   3240
         TabIndex        =   5
         Top             =   7080
         Width           =   3015
         Begin VB.CheckBox ChkAgrupData 
            Caption         =   "Ordenar por Data de Recebimento"
            Height          =   375
            Left            =   120
            TabIndex        =   6
            Top             =   120
            Width           =   2775
         End
      End
      Begin VB.Frame Frame5 
         Height          =   615
         Left            =   6360
         TabIndex        =   3
         Top             =   6480
         Width           =   3015
         Begin VB.CheckBox ChkDestacarISS 
            Caption         =   "Destacar ISS"
            Height          =   375
            Left            =   120
            TabIndex        =   4
            Top             =   120
            Width           =   1250
         End
      End
      Begin VB.CommandButton CmdImprimir 
         Caption         =   "&Imprimir"
         Height          =   375
         Left            =   6960
         TabIndex        =   2
         Top             =   9960
         Width           =   1095
      End
      Begin VB.CommandButton CmdCancelar 
         Caption         =   "&Cancelar"
         Height          =   375
         Left            =   8280
         TabIndex        =   1
         Top             =   9960
         Width           =   1095
      End
   End
   Begin MSAdodcLib.Adodc DatPcr 
      Height          =   375
      Left            =   5760
      Top             =   10560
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
   Begin MSAdodcLib.Adodc DatFornecedor 
      Height          =   330
      Left            =   480
      Top             =   10560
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
   Begin MSAdodcLib.Adodc DatIdentificador 
      Height          =   330
      Left            =   3000
      Top             =   10560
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
      Left            =   6720
      Top             =   10560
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
Attribute VB_Name = "FrmRelFaturamentoNew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XLT_FILTROEMPRESA As String

Private Sub ChecarCampos()
    If ChkAgrupamento.Value = Checked Or chkTotalMes.Value = Checked Or ChkAgrupData.Value = Checked Then
        ChkDestacarISS.Enabled = False
        ChkDestacarISS.Value = Unchecked
        chkAgruparCentroCusto.Enabled = False
        chkAgruparCentroCusto.Value = Unchecked
    ElseIf optSintetico.Value = True Then
        ChkDestacarISS.Enabled = False
        ChkDestacarISS.Value = Unchecked
        chkAgruparCentroCusto.Enabled = True
    Else
        If chkAgruparCentroCusto.Value = Checked Then
            ChkDestacarISS.Enabled = False
        ElseIf ChkDestacarISS.Value = Checked Then
             chkAgruparCentroCusto.Enabled = False
        Else
            ChkDestacarISS.Enabled = True
            chkAgruparCentroCusto.Enabled = True
        End If
    End If
End Sub

Private Sub ChkAgrupamento_Click()
    ChecarCampos
End Sub

Private Sub chkAgruparCentroCusto_Click()
    ChecarCampos
    If (chkAgruparCentroCusto.Value = 1) Then
        FrameOrdem.Enabled = True
        optOrdCodEstruturado.Enabled = True
        optOrdDescricaoCR.Enabled = True
    Else
        FrameOrdem.Enabled = False
        optOrdCodEstruturado.Enabled = False
        optOrdDescricaoCR.Enabled = False
    End If
    
End Sub

Private Sub ChkAgrupData_Click()
    ChecarCampos
End Sub

Private Sub ChkDestacarISS_Click()
    ChecarCampos
End Sub

Private Sub chkTotalMes_Click()
    ChecarCampos
End Sub

Private Sub MaskEdBox1_Change()

End Sub

Private Sub optAnalitico_Click()
    ChecarCampos
End Sub

Private Sub optSintetico_Click()
    ChecarCampos
End Sub

Private Sub CmdCancelar_Click()
Unload Me
End Sub

Private Sub CmdImprimir_Click()
    Dim FiltroForn As String
    Dim FiltroStatus As String  'Armazenar filtro do status p/ relatório
    Dim FiltroPeriodo As String
    Dim FiltroTContrato As String
    Dim FiltroRCNPJ As String
    Dim FiltroIdentificador As String
    Dim FiltroPeriodoPagamento As String
    Dim XLI_STATUS As Integer
    Dim XLT_FILTRO As String
    Dim XLT_STATUS As String
    Dim FiltroFilial As String
    Dim XLT_EMPRESASSELECIONADAS As String
    
    Dim CrystalReports As Boolean ' Variavel vai controlar se a emissão do relatório sera pelo crystal reports  ou em grid/excel
    
    FrmRelFaturamento.MousePointer = vbHourglass
    XGT_CONJUNCAO = ""
    XGT_SELECAO = ""
    
    CrystalReports = True ' Emitir relatorio pelo CrystalReport
    
    Dim tipoRelatorio As String
    
    ' ********** A depender dos filtros decidir a View a ser exibida *************************************
    If (ChkAgrupamento.Value = 1) Then
        If (optSintetico.Value = True) Then
            If (chkTotalMes.Value = 1) Then
                If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoSinteticoEstado.rpt")
                Else
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompSinteticoEstado.rpt")
                End If
            Else
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompEstadoSintetico.rpt")
            End If
        Else
            If (chkTotalMes.Value = 1) Then
                If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoMensalEstado_AgrupData.rpt")
                Else
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompMensalEstado_AgrupData.rpt")
                End If
            Else
                If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoEstado.rpt")
                Else
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompEstado.rpt")
                End If
            End If
        End If
    Else
        If (optSintetico.Value = True) Then
            If (chkTotalMes.Value = 1) Then
                If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoSintetico_AgrupData.rpt")
                Else
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompSintetico_AgrupData.rpt")
                End If
            ElseIf chkAgruparCentroCusto.Value = Checked Then
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompCentroCustoSintetico.rpt")
            Else
                Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompSintetico.rpt")
            End If
        Else
            If (chkTotalMes.Value = 1) Then
                If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoMensal.rpt")
                Else
                    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompMensal.rpt")
                End If
            Else
                If ChkDestacarISS.Value = Unchecked And chkAgruparCentroCusto.Value = Unchecked Then
                    If IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) Then
                        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoComp.rpt")
                        tipoRelatorio = "RelFaturamentoComp"
                        CrystalReports = False ' Emissão de relatorio por Grid / Excel
                    Else
                        If ChkApenaValorBruto.Value = 0 Then
                            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissao.rpt")
                            tipoRelatorio = "RelFaturamentoEmissao"
                            CrystalReports = False ' Emissão de relatorio por Grid / Excel
                        Else
                            Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoBruto.rpt")
                        End If
                    End If
                ElseIf ChkDestacarISS.Value = Checked Then
                    If Not IsNull(dtpInicioEmissao.Value) And Not IsNull(dtpFimEmissao.Value) Then
                        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoISS.rpt")
                    Else
                        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompISS.rpt")
                    End If
                ElseIf chkAgruparCentroCusto.Value = Checked Then
                    If Not IsNull(dtpInicioEmissao.Value) And Not IsNull(dtpFimEmissao.Value) Then
                        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoEmissaoCentroCusto.rpt")
                    Else
                        Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path + "\Relatorios\RelFaturamentoCompCentroCusto.rpt")
                    End If
                End If
            End If
        End If
    End If
    ' ******************************************************************************************************
  
    If CrystalReports Then
        XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamento.tido_tx_sigla = 'NFFS' "
    Else
        XGT_SELECAO = "focl_tx_Classe = 'C' AND ConsFATSFaturamentoDetalhado.tido_tx_sigla = 'NFFS' "
    End If
    
    ' ***************************** Fornecedor ************************************************************
      If Trim$(CboFornecedor.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_cd_forncli = " & CboFornecedor.BoundText
        FiltroForn = "Fornecedor: " & Trim$(CboFornecedor.Text)
      Else
        FiltroForn = "Fornecedor: Geral"
      End If
    ' *****************************************************************************************************
      
      
    ' ******************************* Centro de Custo *****************************************************
     If Trim$(CboPcr.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cere_cd_Estruturado = '" & CboPcr.BoundText & "'"
        FiltroForn = "Centro de Custo: " & Trim$(CboPcr.Text)
      Else
        FiltroForn = "Centro de Custo: Geral"
      End If
    ' *****************************************************************************************************
    
    
    ' ********************** Identificador ****************************************************************
    If Trim$(CboIdentificador.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "  iden_cd_projeto = '" & Trim$(CboIdentificador.BoundText) & "'"
        FiltroIdentificador = "Identificador: " & Trim$(CboIdentificador.Text)
    Else
        FiltroIdentificador = "Identificador: Geral"
    End If
    FrmGridRelatorio.lblFiltro04 = FiltroIdentificador
    ' ****************************************************************************************************
    
    
    If CrystalReports Then ' StringSelect com campos da consulta anterior
        '  *********************** Período *********************************************************************
        If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
           XGT_CONJUNCAO = " AND "
           XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
              "ConsFATSFaturamento.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
              " AND ConsFATSFaturamento.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: " & Format$(dtPInicio.Value, "dd/mm/yy") & " a " & Format$(dtPFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: A partir de " & Format$(dtPInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: Até " & Format$(dtPFim.Value, "dd/mm/yy")
        ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) And IsNull(DtpInicioPagamento.Value) And IsNull(DtpFimPagamento.Value) Then
            FiltroPeriodo = "Comp.: Geral"
        End If
        If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
           XGT_CONJUNCAO = " AND "
           XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & _
             " AND ConsFATSFaturamento.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão: " & Format$(dtpInicioEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão: A partir de " & Format$(dtpInicioEmissao.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamento.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        ElseIf IsNull(dtPInicio.Value) And IsNull(dtPFim.Value) And IsNull(DtpInicioPagamento.Value) And IsNull(DtpFimPagamento.Value) Then
            FiltroPeriodo = "Emissão: Geral"
        End If
        ' *********************************************************************************************************
        
        
        
        ' ************************ Período de Pagamento ***********************************************************
        If (Not IsNull(DtpInicioPagamento.Value)) And (Not IsNull(DtpFimPagamento.Value)) Then
            XGT_CONJUNCAO = " AND ("
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFATSFaturamento.dupl_dt_pagrec >= " & FunNuloData(DtpInicioPagamento.Value, NomeSgbd) & _
                " AND ConsFATSFaturamento.dupl_dt_pagrec <= " & FunNuloData(DtpFimPagamento.Value, NomeSgbd)
            If (ChkCompromissado.Value = 1) Then
                XGT_SELECAO = XGT_SELECAO & " OR ConsFATSFaturamento.dupl_dt_pagrec IS NULL) "
            Else
                XGT_SELECAO = XGT_SELECAO & " ) "
            End If
            XGT_CONJUNCAO = " AND "
            FiltroPeriodoPagamento = "Pagamento: " & Format$(DtpInicioPagamento.Value, "dd/mm/yy") & " a " & Format$(DtpFimPagamento.Value, "dd/mm/yy")
        ElseIf (Not IsNull(DtpInicioPagamento.Value) And IsNull(DtpFimPagamento.Value)) Then
            XGT_CONJUNCAO = " AND ("
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFATSFaturamento.dupl_dt_pagrec >= " & FunNuloData(DtpInicioPagamento.Value, NomeSgbd)
            If (ChkCompromissado.Value = 1) Then
                XGT_SELECAO = XGT_SELECAO & " OR ConsFATSFaturamento.dupl_dt_pagrec IS NULL) "
            Else
                XGT_SELECAO = XGT_SELECAO & " ) "
            End If
            XGT_CONJUNCAO = " AND "
            FiltroPeriodoPagamento = "Pagamento: A partir de " & Format$(DtpInicioPagamento.Value, "dd/mm/yy")
        ElseIf (IsNull(DtpInicioPagamento.Value)) And (Not IsNull(DtpFimPagamento.Value)) Then
            XGT_CONJUNCAO = " AND ( "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFATSFaturamento.dupl_dt_pagrec <= " & FunNuloData(DtpFimPagamento.Value, NomeSgbd)
            If (ChkCompromissado.Value = 1) Then
                XGT_SELECAO = XGT_SELECAO & " OR ConsFATSFaturamento.dupl_dt_pagrec IS NULL) "
            Else
                XGT_SELECAO = XGT_SELECAO & " ) "
            End If
            XGT_CONJUNCAO = " AND "
            FiltroPeriodoPagamento = "Pagamento: Até " & Format$(DtpFimPagamento.Value, "dd/mm/yy")
        ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) And IsNull(dtPInicio.Value) And IsNull(dtPFim.Value) Then
            FiltroPeriodoPagamento = "Pagamento: Geral"
        End If
        If (FiltroPeriodoPagamento <> "") Then
            If FiltroPeriodo = "" Then
                FrmGridRelatorio.lblFiltro02 = FiltroPeriodo & FiltroPeriodoPagamento & Chr(34)
            Else
                FrmGridRelatorio.lblFiltro02 = FiltroPeriodo & " - " & FiltroPeriodoPagamento & Chr(34)
            End If
        Else
            FrmGridRelatorio.lblFiltro02 = FiltroPeriodo
        End If
        ' ****************************************************************************************************************
        
       
        
        '  ********************** Status ***************************
         XLI_STATUS = 0
         XLT_FILTRO = ""
         XLT_STATUS = ""
         If ChkPrevisto.Value = 1 Then XLI_STATUS = XLI_STATUS + 1
         If ChkCompromissado.Value = 1 Then XLI_STATUS = XLI_STATUS + 2
         If ChkRealizado.Value = 1 Then XLI_STATUS = XLI_STATUS + 4
         If ChkCancelado.Value = 1 Then XLI_STATUS = XLI_STATUS + 8
         'Tipo do Status: Cancelado
         If (XLI_STATUS And 8) = 8 Then
             XLT_FILTRO = XLT_FILTRO + "'X4', 'X5', 'Z', 'X8', "
             XLI_STATUS = XLI_STATUS - 8
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Cancelado"
             Else
                 XLT_STATUS = XLT_STATUS & ", Cancelado"
             End If
         End If
         'Tipo do Status: Realizado
         If (XLI_STATUS And 4) = 4 Then
             XLT_FILTRO = XLT_FILTRO + "'R', "
             XLI_STATUS = XLI_STATUS - 4
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Realizado"
             Else
                 XLT_STATUS = XLT_STATUS & ", Realizado"
             End If
         End If
         'Tipo do Status: Compromissado
         If (XLI_STATUS And 2) = 2 Then
             XLT_FILTRO = XLT_FILTRO + "'C', "
             XLI_STATUS = XLI_STATUS - 2
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Compromissado"
             Else
                 XLT_STATUS = XLT_STATUS & ", Compromissado"
             End If
         End If
         'Tipo do Status: Previsto
         If (XLI_STATUS And 1) = 1 Then
             XLT_FILTRO = XLT_FILTRO + "'P', "
             XLI_STATUS = XLI_STATUS - 1
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Previsto"
             Else
                 XLT_STATUS = XLT_STATUS & ", Previsto "
             End If
         End If
         XLI_STATUS = 0
         If ChkPrevisto.Value = 1 Then XLI_STATUS = XLI_STATUS + 1
         If ChkCompromissado.Value = 1 Then XLI_STATUS = XLI_STATUS + 2
         If ChkRealizado.Value = 1 Then XLI_STATUS = XLI_STATUS + 4
         If ChkCancelado.Value = 1 Then XLI_STATUS = XLI_STATUS + 8
         If (XLI_STATUS > 0) Then
             XLT_STATUS = Mid(XLT_STATUS, 3)
             XLT_FILTRO = Mid(XLT_FILTRO, 1, Len(XLT_FILTRO) - 2)
             XGT_CONJUNCAO = " AND "
             XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.nofi_tx_status in (" & XLT_FILTRO & ")"
             FiltroStatus = "Status: " & XLT_STATUS
         Else
             FiltroStatus = "Status: Geral"
         End If
         FrmGridRelatorio.lblFiltro01.Caption = FiltroStatus
         ' *******************************************************************************************************
         
         
         ' *************************** Filial ********************************************************************
         If CboFilial.Text <> "" Then
             XGT_CONJUNCAO = " AND "
             XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamento.fili_cd_filial = " & CboFilial.BoundText
             FiltroFilial = "Filial: " & CboFilial.Text
         Else
             FiltroFilial = "Filial: Geral"
         End If
         FrmGridRelatorio.lblFiltro03 = FiltroFilial
         ' *******************************************************************************************************
              
              
        'Filtra a empresa Ativa
        '----------Alteração: 25/08/2016 - Filipe Roger----------
        XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATSFaturamento.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
        '--------------------------------------------------------
        
       
    Else ' StringSelect com campos da consulta pela Veiw de detalhamento
        
        '  *********************** Período *********************************************************************
        If (Not IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
           XGT_CONJUNCAO = " AND "
           XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
              "ConsFATSFaturamentoDetalhado.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd) & _
              " AND ConsFATSFaturamentoDetalhado.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: " & Format$(dtPInicio.Value, "dd/mm/yy") & " a " & Format$(dtPFim.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtPInicio.Value) And IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoDetalhado.nofi_dt_entrada >= " & FunNuloData(dtPInicio.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: A partir de " & Format$(dtPInicio.Value, "dd/mm/yy")
        ElseIf (IsNull(dtPInicio.Value)) And (Not IsNull(dtPFim.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoDetalhado.nofi_dt_entrada <= " & FunNuloData(dtPFim.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Comp.: Até " & Format$(dtPFim.Value, "dd/mm/yy")
        ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) And IsNull(DtpInicioPagamento.Value) And IsNull(DtpFimPagamento.Value) Then
            FiltroPeriodo = "Comp.: Geral"
        End If
        If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
           XGT_CONJUNCAO = " AND "
           XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoDetalhado.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd) & _
             " AND ConsFATSFaturamentoDetalhado.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão: " & Format$(dtpInicioEmissao.Value, "dd/mm/yy") & " a " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        ElseIf (Not IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoDetalhado.nofi_dt_emissao >= " & FunNuloData(dtpInicioEmissao.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão: A partir de " & Format$(dtpInicioEmissao.Value, "dd/mm/yy")
        ElseIf (IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
             "ConsFATSFaturamentoDetalhado.nofi_dt_emissao <= " & FunNuloData(dtpFimEmissao.Value, NomeSgbd)
            XGT_CONJUNCAO = " AND "
            FiltroPeriodo = "Emissão: Até " & Format$(dtpFimEmissao.Value, "dd/mm/yy")
        ElseIf IsNull(dtPInicio.Value) And IsNull(dtPFim.Value) And IsNull(DtpInicioPagamento.Value) And IsNull(DtpFimPagamento.Value) Then
            FiltroPeriodo = "Emissão: Geral"
        End If
        ' *********************************************************************************************************
        
        
        
        ' ************************ Período de Pagamento ***********************************************************
        If (Not IsNull(DtpInicioPagamento.Value)) And (Not IsNull(DtpFimPagamento.Value)) Then
            XGT_CONJUNCAO = " AND ("
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFATSFaturamentoDetalhado.dupl_dt_pagrec >= " & FunNuloData(DtpInicioPagamento.Value, NomeSgbd) & _
                " AND ConsFATSFaturamentoDetalhado.dupl_dt_pagrec <= " & FunNuloData(DtpFimPagamento.Value, NomeSgbd)
            If (ChkCompromissado.Value = 1) Then
                XGT_SELECAO = XGT_SELECAO & " OR ConsFATSFaturamentoDetalhado.dupl_dt_pagrec IS NULL) "
            Else
                XGT_SELECAO = XGT_SELECAO & " ) "
            End If
            XGT_CONJUNCAO = " AND "
            FiltroPeriodoPagamento = "Pagamento: " & Format$(DtpInicioPagamento.Value, "dd/mm/yy") & " a " & Format$(DtpFimPagamento.Value, "dd/mm/yy")
        ElseIf (Not IsNull(DtpInicioPagamento.Value) And IsNull(DtpFimPagamento.Value)) Then
            XGT_CONJUNCAO = " AND ("
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFATSFaturamentoDetalhado.dupl_dt_pagrec >= " & FunNuloData(DtpInicioPagamento.Value, NomeSgbd)
            If (ChkCompromissado.Value = 1) Then
                XGT_SELECAO = XGT_SELECAO & " OR ConsFATSFaturamentoDetalhado.dupl_dt_pagrec IS NULL) "
            Else
                XGT_SELECAO = XGT_SELECAO & " ) "
            End If
            XGT_CONJUNCAO = " AND "
            FiltroPeriodoPagamento = "Pagamento: A partir de " & Format$(DtpInicioPagamento.Value, "dd/mm/yy")
        ElseIf (IsNull(DtpInicioPagamento.Value)) And (Not IsNull(DtpFimPagamento.Value)) Then
            XGT_CONJUNCAO = " AND ( "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
                "ConsFATSFaturamentoDetalhado.dupl_dt_pagrec <= " & FunNuloData(DtpFimPagamento.Value, NomeSgbd)
            If (ChkCompromissado.Value = 1) Then
                XGT_SELECAO = XGT_SELECAO & " OR ConsFATSFaturamentoDetalhado.dupl_dt_pagrec IS NULL) "
            Else
                XGT_SELECAO = XGT_SELECAO & " ) "
            End If
            XGT_CONJUNCAO = " AND "
            FiltroPeriodoPagamento = "Pagamento: Até " & Format$(DtpFimPagamento.Value, "dd/mm/yy")
        ElseIf IsNull(dtpInicioEmissao.Value) And IsNull(dtpFimEmissao.Value) And IsNull(dtPInicio.Value) And IsNull(dtPFim.Value) Then
            FiltroPeriodoPagamento = "Pagamento: Geral"
        End If
        If (FiltroPeriodoPagamento <> "") Then
            If FiltroPeriodo = "" Then
                FrmGridRelatorio.lblFiltro02 = FiltroPeriodo & FiltroPeriodoPagamento & Chr(34)
            Else
                FrmGridRelatorio.lblFiltro02 = FiltroPeriodo & " - " & FiltroPeriodoPagamento & Chr(34)
            End If
            
        Else
            FrmGridRelatorio.lblFiltro02 = FiltroPeriodo
        End If
        ' ****************************************************************************************************************
        
        
        '  ********************** Status ***************************
         XLI_STATUS = 0
         XLT_FILTRO = ""
         XLT_STATUS = ""
         If ChkPrevisto.Value = 1 Then XLI_STATUS = XLI_STATUS + 1
         If ChkCompromissado.Value = 1 Then XLI_STATUS = XLI_STATUS + 2
         If ChkRealizado.Value = 1 Then XLI_STATUS = XLI_STATUS + 4
         If ChkCancelado.Value = 1 Then XLI_STATUS = XLI_STATUS + 8
         'Tipo do Status: Cancelado
         If (XLI_STATUS And 8) = 8 Then
             XLT_FILTRO = XLT_FILTRO + "'X4', 'X5', 'Z', 'X8', "
             XLI_STATUS = XLI_STATUS - 8
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Cancelado"
             Else
                 XLT_STATUS = XLT_STATUS & ", Cancelado"
             End If
         End If
         'Tipo do Status: Realizado
         If (XLI_STATUS And 4) = 4 Then
             XLT_FILTRO = XLT_FILTRO + "'R', "
             XLI_STATUS = XLI_STATUS - 4
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Realizado"
             Else
                 XLT_STATUS = XLT_STATUS & ", Realizado"
             End If
         End If
         'Tipo do Status: Compromissado
         If (XLI_STATUS And 2) = 2 Then
             XLT_FILTRO = XLT_FILTRO + "'C', "
             XLI_STATUS = XLI_STATUS - 2
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Compromissado"
             Else
                 XLT_STATUS = XLT_STATUS & ", Compromissado"
             End If
         End If
         'Tipo do Status: Previsto
         If (XLI_STATUS And 1) = 1 Then
             XLT_FILTRO = XLT_FILTRO + "'P', "
             XLI_STATUS = XLI_STATUS - 1
             If XLI_STATUS = 0 Then
                 XLT_STATUS = XLT_STATUS & " e Previsto"
             Else
                 XLT_STATUS = XLT_STATUS & ", Previsto "
             End If
         End If
         XLI_STATUS = 0
         If ChkPrevisto.Value = 1 Then XLI_STATUS = XLI_STATUS + 1
         If ChkCompromissado.Value = 1 Then XLI_STATUS = XLI_STATUS + 2
         If ChkRealizado.Value = 1 Then XLI_STATUS = XLI_STATUS + 4
         If ChkCancelado.Value = 1 Then XLI_STATUS = XLI_STATUS + 8
         If (XLI_STATUS > 0) Then
             XLT_STATUS = Mid(XLT_STATUS, 3)
             XLT_FILTRO = Mid(XLT_FILTRO, 1, Len(XLT_FILTRO) - 2)
             XGT_CONJUNCAO = " AND "
             XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamentoDetalhado.nofi_tx_status in (" & XLT_FILTRO & ")"
             FiltroStatus = "Status: " & XLT_STATUS
         Else
             FiltroStatus = "Status: Geral"
         End If
         FrmGridRelatorio.lblFiltro01.Caption = FiltroStatus
         ' *******************************************************************************************************
         
         
         ' *************************** Filial ********************************************************************
         If CboFilial.Text <> "" Then
             XGT_CONJUNCAO = " AND "
             XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "ConsFATSFaturamentoDetalhado.fili_cd_filial = " & CboFilial.BoundText
             FiltroFilial = "Filial: " & CboFilial.Text
         Else
             FiltroFilial = "Filial: Geral"
         End If
         FrmGridRelatorio.lblFiltro03 = FiltroFilial
         ' *******************************************************************************************************
              
              
        'Filtra a empresa Ativa
        '----------Alteração: 25/08/2016 - Filipe Roger----------
        XLT_EMPRESASSELECIONADAS = BuscaEmpresasSelecionadas
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO + XGT_CONJUNCAO + "ConsFATSFaturamentoDetalhado.empr_cd_empresa IN (" & XLT_EMPRESASSELECIONADAS & ")"
        '--------------------------------------------------------
        
    End If
  
    'RAIZ CNPJ
    '------------Alteração: 22/08/2019 - Matheus Wagner ------
    If Not Trim$(CboFornecedor.Text) <> "" Then
        If (Len(Trim(mskRaizCNPJ)) = 10) Then
            XGT_CONJUNCAO = " AND "
            XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "focl_tx_CgcCpf LIKE '%" & mskRaizCNPJ.Text & "%'"
            FiltroRCNPJ = "Raiz CNPJ: " & mskRaizCNPJ.Text
        Else
            FiltroRCNPJ = "Raiz CNPJ: Geral"
        End If
    End If
  
    ' TIPO DE CONTRATO
    '------------Alteração: 22/08/2019 - Matheus Wagner ------
    If Trim$(CboTipoContrato.Text) <> "" Then
        XGT_CONJUNCAO = " AND "
        XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "cofa_tx_tipoContrato = '" & CboTipoContrato.Text & "'"
        FiltroTContrato = "Tipo Contrato: " & CboTipoContrato.Text
    Else
        FiltroTContrato = "Tipo Contrato: Geral"
    End If
   
   'Abre os recordsets e verifica se eles possuem dados
   Set XGO_RSCABECALHO = ConexaoRelatorio.Execute("SELECT * FROM Empresas")
    
       

    'Ordenação
    If (Not IsNull(dtpInicioEmissao.Value)) And (Not IsNull(dtpFimEmissao.Value)) Then
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_emissao"
    Else
        XGT_SELECAO = XGT_SELECAO + " ORDER BY nofi_dt_entrada"
    End If
    
    'Carrega os relatórios
    FrmGridRelatorio.Caption = "Faturamento"
    FrmGridRelatorio.lblTitulo.Caption = "RELATÓRIO DE FATURAMENTO"

    If CrystalReports Then
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT DISTINCT * FROM ConsFATSFaturamento WHERE " & XGT_SELECAO)
    Else
        '                                                               1               2              3                 4               5                   6                   7                  8               9              10              11              12                 13               14               15               16                  17                18                  19           20                 21             22             23             24                25              26              27              28             29
        Set XGO_RSRELATORIO = ConexaoRelatorio.Execute("SELECT DISTINCT bome_nr_numero, MesAnoMedicao, nofi_nr_documento,nofi_dt_entrada,focl_tx_RazaoSocial,cere_cd_Estruturado,nofi_tx_historico, nofi_tx_status, nofi_vl_valor, ValorISSRetido, ValorPISRetido, ValorCOFINSRetido, ValorIRRFRetido, ValorCSLLRetido, ValorINSSRetido, TotalValoresRetidos,ValorOUTROSRetido,ValorGARANTIADevido,ValorLiquido,dupl_dt_vencimento,dupl_dt_pagrec,ValorISSDevido,ValorPISDevido,ValorCOFINSDevido,ValorIRRFDevido,ValorCSLLDevido,ValorINSSDevido,ReceitaLiquida,nofi_dt_emissao FROM ConsFATSFaturamentoDetalhado WHERE " & XGT_SELECAO)
    End If


    ' Passa o recordset para o relatório
      
    XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
    
    'Ativa os Relatórios
    With XGR_RELATORIO.FormulaFields
        .GetItemByName("CodEmpresa").Text = PCodEmpresa
        .GetItemByName("FiltroStatus").Text = Chr(34) & FiltroStatus & Chr(34)
    
        If (FiltroPeriodoPagamento <> "") Then
            .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & " - " & FiltroPeriodoPagamento & Chr(34)
        Else
            .GetItemByName("FiltroPeriodo").Text = Chr(34) & FiltroPeriodo & Chr(34)
        End If
    
         If (optAnalitico.Value = True) Then
            .GetItemByName("FiltroIdentificador").Text = Chr(34) + FiltroIdentificador + Chr(34)
        End If
    
        If (chkAgruparCentroCusto.Value = 1 And optOrdCodEstruturado.Value = True) Then
             .GetItemByName("Ordem").Text = Chr(34) + "1" + Chr(34)
        ElseIf (chkAgruparCentroCusto.Value = 1 And optOrdDescricaoCR.Value = True) Then
            .GetItemByName("Ordem").Text = Chr(34) + "2" + Chr(34)
        End If
    
        .GetItemByName("FiltroFilial").Text = Chr(34) & FiltroFilial & Chr(34)
    
        '----------Alteração: 25/08/2016 - Filipe Roger----------
        .GetItemByName("FiltroEmpresa").Text = Chr(34) & "Empresas: " & XLT_FILTROEMPRESA & Chr(34)
        '--------------------------------------------------------
    
    End With
      
    If XGO_RSRELATORIO.EOF Then
        Me.MousePointer = vbDefault
        FrmRelFaturamentoNew.MousePointer = vbDefault
        MsgBox "O relatório não possui registros para serem visualizados", vbInformation, "Relatório sem dados"
        Exit Sub
    End If
    If CrystalReports Then
        Me.MousePointer = vbDefault
        FrmRelFaturamentoNew.MousePointer = vbDefault
        MsgBox "Layout de relatório ainda não implementado", vbInformation, "Aviso"
        Exit Sub
    Else
        Me.MousePointer = vbDefault
        FrmRelFaturamentoNew.MousePointer = vbDefault
        FrmGridRelatorio.SubGridDataSource_Subrelatorios XGO_RSRELATORIO, tipoRelatorio
    End If
    
  LimpaTela
End Sub

Private Sub LimpaTela()
    FrmRelFaturamentoNew.MousePointer = vbDefault
    CboFornecedor.Text = ""
    CboIdentificador.Text = ""
    CboPcr.Text = ""
    CboFilial.Text = ""
End Sub
Private Sub CmdLimpar_Click()
    CboFornecedor.Text = ""
End Sub

Private Sub CmdLimparIdentif_Click()
    CboIdentificador.Text = ""
End Sub

Private Sub Form_Load()

subManutencaoJanelasAtivas "I", "FrmRelFaturamento"
subConectarControleDadosNV DatFornecedor, "SELECT FornClientes.*,  SUBSTRING(focl_tx_CgcCpf, 1,10) AS CGCRAIZ FROM FornClientes WHERE focl_tx_classe = 'C' ORDER BY focl_tx_RazaoSocial", Estatico
subConectarControleDadosNV DatIdentificador, "SELECT * FROM Identificadores ORDER BY iden_tx_descricao", Estatico

'----------Alteração: 25/08/2016 - Filipe Roger----------
  CarregaListaEmpresas
  CarregaFiltros (PCodEmpresa)
'--------------------------------------------------------
  
CboFornecedor.Enabled = False
LblFornecedor.Enabled = False
CmdLimpar.Enabled = False
mskRaizCNPJ.Visible = True
mskRaizCNPJ.Enabled = False
lblRaizCNPJ.Enabled = False

' inicialização apenas para acelerar construção do relatório
'dtpInicioEmissao.Value = "01/04/2021"
'dtpFimEmissao.Value = "05/04/2021"
'ChkRealizado.Value = Checked


End Sub

Private Sub OptCentrodecusto_Click()
  
  CboFornecedor.Enabled = False
  mskRaizCNPJ.Visible = True
  mskRaizCNPJ.Enabled = False
  lblRaizCNPJ.Enabled = False
  LblFornecedor.Enabled = False
  CmdLimpar.Enabled = False
  CboPcr.Enabled = True
  LblPcr.Enabled = True
  cmdLimpaPcr.Enabled = True
  MskPcr.Enabled = True
End Sub

Private Sub optCliente_Click()
  
  CboFornecedor.Enabled = True
  LblFornecedor.Enabled = True
  lblRaizCNPJ.Enabled = True
  mskRaizCNPJ.Visible = True
  mskRaizCNPJ.Enabled = True
  CmdLimpar.Enabled = True
  CboPcr.Enabled = False
  LblPcr.Enabled = False
  cmdLimpaPcr.Enabled = False
  MskPcr.Enabled = False

End Sub

Private Sub MskCGC_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then MskPcr_LostFocus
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

Private Sub CboPcr_Change()
  If CboPcr.Text <> "" Then
    DatPcr.Recordset.Bookmark = CboPcr.SelectedItem
    If DatPcr.Recordset.Fields("cere_tx_tipo") = "A" Then
        MskPcr.Text = CboPcr.BoundText
    Else
        If MskPcr.Text <> "" Then
            MskPcr.Text = ""
        End If
    End If
  End If
  
End Sub

Private Sub cmdLimpaPcr_Click()
  CboPcr.BoundText = 0
  CboPcr.Text = ""
  MskPcr.Mask = ""
  MskPcr.Text = ""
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
        CboFilial.Enabled = True
        subConectarControleDadosNV DatPcr, "SELECT CentroResultados.*, LEFT(cere_tx_Descricao + SPACE(40), 40) + ' - ' + cere_cd_Estruturado AS DESCCOMBO FROM CentroResultados WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ") ORDER BY cere_cd_estruturado", Estatico
        subConectarControleDadosNV DatFilial, "SELECT * FROM Filiais WHERE empr_cd_empresa IN (" & XLT_EMPRESAS & ")  ORDER BY fili_tx_descricao", Estatico

    Else
        CboPcr.Enabled = False
        MskPcr.Enabled = False
        CboFilial.Enabled = False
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
    CboFilial.Enabled = False
End Sub

Private Sub TxtCgc_KeyPress(KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then
        KeyAscii = 13
    End If
    
    
    
End Sub


